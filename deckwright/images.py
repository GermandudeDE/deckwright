"""The picture pipeline: find, fetch, cache, cover-crop.

An agent should be able to say ``{"query": "wind turbines", "source":
"wikimedia"}`` and get a slide-ready file. This module turns that into a local
image path, using:

- Wikimedia Commons search (open, no key, libre-licensed files);
- Pexels search (free tier, needs ``PEXELS_API_KEY``);
- a local folder scanned by filename keywords (for a user's own photos);
- a direct ``path`` or ``url``.

Everything is cached under ``~/.deckwright/cache`` and every picture is
cover-cropped to the exact target aspect with Pillow, so a slide never shows a
stretched or letterboxed image.
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
import time
import urllib.parse
import urllib.request
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageOps

USER_AGENT = "Deckwright/0.1 (open-source agent pptx builder; contact: local)"
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
CACHE_DIR = Path.home() / ".deckwright" / "cache"
SEARCH_CACHE_DIR = CACHE_DIR / "search"
CROP_DIR = Path.home() / ".deckwright" / "crops"
SEARCH_CACHE_TTL_S = 24 * 60 * 60
SEARCH_CACHE_MAX_FILES = 512

# Process-local memo for repeated checks within a build. Nothing is persisted,
# so first use in a new process still validates the bytes with Pillow.
_VALIDATION_MEMO: set[tuple[str, int, int]] = set()

class ImageError(RuntimeError):
    """Raised with a message an agent can act on."""


# --------------------------------------------------------------------------- #
# Searching
# --------------------------------------------------------------------------- #

def search_wikimedia(query: str, limit: int = 8, want_width: int = 1600) -> list[dict]:
    """Search Wikimedia Commons for bitmap files matching *query*."""
    params = {
        "action": "query", "format": "json", "generator": "search",
        "gsrsearch": f"filetype:bitmap {query}", "gsrnamespace": "6",
        "gsrlimit": str(max(limit, 8)), "prop": "imageinfo",
        "iiprop": "url|size|mime|extmetadata", "iiurlwidth": str(want_width),
    }
    url = ("https://commons.wikimedia.org/w/api.php?" + urllib.parse.urlencode(params))
    data = _get_json(url)
    pages = (data.get("query") or {}).get("pages") or {}
    hits = []
    for page in sorted(pages.values(), key=lambda p: p.get("index", 99)):
        for info in page.get("imageinfo", []):
            if info.get("mime") not in ("image/jpeg", "image/png"):
                continue
            if (info.get("width") or 0) < 600:
                continue
            ext_meta = info.get("extmetadata") or {}
            hits.append({
                "title": page.get("title", ""),
                "url": _clean_url(info.get("thumburl") or info.get("url")),
                "width": info.get("width"), "height": info.get("height"),
                "license": (ext_meta.get("LicenseShortName", {}).get("value", "") or "")[:60],
                "artist": _strip_html(ext_meta.get("Artist", {}).get("value", "") or ""),
                "source": "wikimedia",
            })
            if len(hits) >= limit:
                break
    if not hits:
        raise ImageError(
            f"Wikimedia Commons returned no usable bitmap for {query!r}. "
            "Try broader words, or use source 'pexels' or a local folder.")
    return hits


def search_pexels(query: str, limit: int = 8) -> list[dict]:
    """Search Pexels. Requires the PEXELS_API_KEY environment variable."""
    key = os.environ.get("PEXELS_API_KEY")
    if not key:
        raise ImageError(
            "source 'pexels' needs PEXELS_API_KEY in the environment. "
            "Free key: https://www.pexels.com/api/ — or use source 'wikimedia'.")
    # Preview asks for six hits while resolve needs eight. Normalize the
    # provider request (not the returned preview) so both share one cache key.
    request_limit = max(limit, 8)
    url = ("https://api.pexels.com/v1/search?" +
           urllib.parse.urlencode({"query": query, "per_page": str(request_limit)}))
    req = urllib.request.Request(url, headers={"Authorization": key, "User-Agent": USER_AGENT})
    data = _get_json(req)
    hits = []
    for p in data.get("photos", [])[:limit]:
        hits.append({
            "title": p.get("alt") or query,
            "url": (p.get("src") or {}).get("large2x") or (p.get("src") or {}).get("large"),
            "width": p.get("width"), "height": p.get("height"),
            "license": "Pexels License",
            "artist": p.get("photographer", ""),
            "source": "pexels",
        })
    if not hits:
        raise ImageError(f"Pexels returned no photos for {query!r}.")
    return hits


def search_local(query: str, folder: str | Path) -> list[dict]:
    """Rank files in *folder* by keyword overlap with *query*."""
    folder = Path(folder)
    if not folder.is_dir():
        raise ImageError(f"Image folder not found: {folder}")
    qwords = _words(query)
    scored = []
    for p in folder.iterdir():
        if p.suffix.lower() not in IMAGE_EXTS:
            continue
        overlap = len(qwords & _words(p.stem))
        if overlap:
            scored.append((overlap, p))
    if not scored:
        raise ImageError(
            f"No image in {folder} matches keywords {query!r}. "
            f"Files available: {[p.name for p in folder.iterdir()][:20]}")
    scored.sort(key=lambda t: -t[0])
    return [{"title": p.name, "url": str(p.resolve()), "width": None, "height": None,
             "license": "user-supplied", "artist": "", "source": "local", "path": str(p.resolve())}
            for _, p in scored]


# --------------------------------------------------------------------------- #
# Resolution: spec dict -> local file path
# --------------------------------------------------------------------------- #

def resolve(spec: str | dict, pick: int = 0) -> tuple[Path, dict]:
    """Resolve an image spec to a local file path.

    A spec is either a path string or a dict with one of:
      ``{"path": "photos/turbine.jpg"}``
      ``{"url": "https://..."}``
      ``{"query": "wind turbines", "source": "wikimedia"|"pexels"|"local",
         "folder": "photos" (local only), "pick": 0-based hit index}``

    Returns ``(local_path, hit_info)``; hit info carries license/artist for
    attribution. ``pick`` lets a caller flip through search results.
    """
    if isinstance(spec, str):
        spec = {"path": spec} if "/" in spec or "\\" in spec else {"query": spec}
    if not isinstance(spec, dict):
        raise ImageError(f"Image spec must be a string or dict, got {type(spec).__name__}.")

    if "path" in spec:
        path = Path(spec["path"])
        if not path.is_file():
            raise ImageError(f"Image file not found: {path}")
        return path, {"title": path.name, "license": "user-supplied",
                      "artist": "", "source": "local"}

    if "url" in spec:
        return download(spec["url"]), {"title": spec["url"].rsplit("/", 1)[-1],
                                      "license": "as published at source",
                                      "artist": "", "source": "url"}

    query = spec.get("query")
    if not query:
        raise ImageError(
            "Image spec needs one of 'path', 'url', or 'query'. "
            f"Got keys: {sorted(spec)}.")

    source = (spec.get("source") or "wikimedia").lower()
    try:
        idx = int(spec.get("pick", pick))
    except (TypeError, ValueError):
        raise ImageError(
            f"'pick' must be an integer hit index, got {spec.get('pick')!r}.")
    if source == "wikimedia":
        hits = search_wikimedia(query, limit=max(idx + 1, 8))
    elif source == "pexels":
        hits = search_pexels(query, limit=max(idx + 1, 8))
    elif source == "local":
        folder = spec.get("folder") or "."
        hits = search_local(query, folder)
    else:
        raise ImageError(f"Unknown image source {source!r}. "
                         "Use 'wikimedia', 'pexels', 'local', or a 'path'/'url'.")

    if idx < 0 or idx >= len(hits):
        raise ImageError(
            f"pick={idx} is out of range: search for {query!r} on {source} "
            f"returned {len(hits)} hits (valid: 0-{len(hits) - 1}).")
    hit = hits[idx]
    if source == "local":
        return Path(hit["path"]), hit
    return download(hit["url"]), hit


def download(url: str, timeout: int = 25) -> Path:
    """Download *url* into the cache and return its path."""
    if url.startswith("file:"):
        # urlparse drops any ?query/#fragment the old url[5:] kept
        return Path(urllib.request.url2pathname(
            urllib.parse.urlsplit(url).path))
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    clean_url = _clean_url(url)
    digest = hashlib.md5(clean_url.encode("utf-8")).hexdigest()[:14]
    suffix = Path(urllib.parse.urlsplit(clean_url).path).suffix or ".jpg"
    dest = CACHE_DIR / f"{digest}{suffix}"
    if dest.exists() and dest.stat().st_size > 0:
        # verify cached bytes too: a truncated or poisoned entry must not
        # reach a slide, and _verify_image removes it so we re-fetch
        try:
            _verify_image(dest)
            return dest
        except ImageError:
            pass
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        _fetch_to(req, dest, timeout)
    except Exception as exc:  # noqa: BLE001 - agent-facing message
        raise ImageError(f"Could not download image {url[:120]}...: {exc}") from exc
    _verify_image(dest)
    return dest


# --------------------------------------------------------------------------- #
# Cover-crop
# --------------------------------------------------------------------------- #

def cover_crop(path: str | Path, target_w_in: float, target_h_in: float,
               px_per_in: int = 150, centering=(0.5, 0.5)) -> Path:
    """Return an image cropped to exactly the target aspect ratio.

    Faces and horizons survive because the crop is centered (or shifted via
    *centering*); nothing is ever stretched.
    """
    path = Path(path)
    tw, th = int(target_w_in * px_per_in), int(target_h_in * px_per_in)
    if tw <= 0 or th <= 0:
        raise ImageError(
            f"Image target must be a positive size: got {target_w_in}in x "
            f"{target_h_in}in at {px_per_in} ppi ({tw}x{th}px).")
    # the cache key must cover every input that changes the pixels: both
    # centering axes (Y was ignored) and the source file (two photos sharing
    # a stem used to collide on one cached crop)
    src = hashlib.md5(str(path.resolve()).encode()).hexdigest()[:8]
    cx_, cy_ = int(centering[0] * 100), int(centering[1] * 100)
    out_name = f"{path.stem}_{src}_{tw}x{th}_c{cx_}-{cy_}.jpg"
    out = CROP_DIR / out_name
    if out.exists():
        try:
            _verify_image(out)
            return out
        except ImageError:
            pass  # _verify_image removed the bad file; fall through and re-crop
    CROP_DIR.mkdir(parents=True, exist_ok=True)
    try:
        with Image.open(path) as img:
            img = ImageOps.exif_transpose(img).convert("RGB")
            fitted = ImageOps.fit(img, (tw, th), method=Image.Resampling.LANCZOS,
                                  centering=centering)
            fitted.save(out, "JPEG", quality=88)
    except Exception as exc:  # noqa: BLE001
        raise ImageError(f"Could not process image {path}: {exc}") from exc
    return out


def treat_image(path: str | Path, treatment: str, theme) -> Path:
    """Return a cached rounded, feathered, duotone or gradient image derivative.

    Charts never use this path.  Only raster pictures are finished, and the
    source crop remains untouched.  Cache keys include source identity, size,
    treatment and theme colors so one theme cannot poison another's derivative.
    """
    treatment = str(treatment or "none").strip().lower()
    if treatment == "none":
        return Path(path)
    if treatment not in {"rounded", "soft", "duotone", "gradient"}:
        raise ImageError(f"Unknown image treatment {treatment!r}. Valid: none, "
                         "rounded, soft, duotone, gradient.")
    path = Path(path)
    stat = path.stat()
    colors = (theme.bg_alt, theme.accent, theme.accent2)
    key = hashlib.sha256((str(path.resolve()) + f"|{stat.st_size}|"
                          f"{stat.st_mtime_ns}|{treatment}|{colors}").encode()).hexdigest()[:20]
    suffix = ".png" if treatment in {"rounded", "soft"} else ".jpg"
    out = CROP_DIR / f"treatment_{key}{suffix}"
    if out.exists():
        try:
            _verify_image(out)
            return out
        except ImageError:
            pass
    CROP_DIR.mkdir(parents=True, exist_ok=True)
    temp = out.with_suffix(out.suffix + ".tmp")
    try:
        with Image.open(path) as source:
            img = ImageOps.exif_transpose(source).convert("RGBA")
            if treatment in {"rounded", "soft"}:
                mask = Image.new("L", img.size, 0)
                draw = ImageDraw.Draw(mask)
                radius = max(8, round(min(img.size) * .075))
                draw.rounded_rectangle((0, 0, img.width - 1, img.height - 1),
                                       radius=radius, fill=255)
                if treatment == "soft":
                    mask = mask.filter(ImageFilter.GaussianBlur(
                        max(3, round(min(img.size) * .035))))
                img.putalpha(mask)
                img.save(temp, "PNG")
            else:
                rgb_img = img.convert("RGB")
                gray = ImageOps.autocontrast(ImageOps.grayscale(rgb_img))
                if treatment == "duotone":
                    finished = ImageOps.colorize(gray, black=colors[0],
                                                 mid=colors[2], white=colors[1])
                else:
                    a = tuple(int(colors[1][i:i + 2], 16) for i in (1, 3, 5))
                    b = tuple(int(colors[2][i:i + 2], 16) for i in (1, 3, 5))
                    dark = tuple(int(colors[0][i:i + 2], 16) for i in (1, 3, 5))
                    strip = Image.new("RGB", (256, 1))
                    strip.putdata([tuple(round(u + (v - u) * i / 255)
                                         for u, v in zip(a, b)) for i in range(256)])
                    ramp = strip.resize(rgb_img.size)
                    finished = Image.composite(ramp, Image.new("RGB", rgb_img.size, dark),
                                               gray)
                finished.save(temp, "JPEG", quality=90)
        temp.replace(out)
        _verify_image(out)
        return out
    except Exception as exc:  # noqa: BLE001 - agent-facing image error
        temp.unlink(missing_ok=True)
        raise ImageError(f"Could not apply image treatment {treatment!r}: {exc}") from exc


# --------------------------------------------------------------------------- #
# Internals
# --------------------------------------------------------------------------- #

def _search_cache_key(req) -> str:
    # The authorization header changes Pexels results/account limits, so it
    # participates in the key without ever being written to disk.
    auth = req.get_header("Authorization") or ""
    raw = f"{req.full_url}\n{auth}".encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:24]


def _read_search_cache(key: str) -> dict | None:
    path = SEARCH_CACHE_DIR / f"{key}.json"
    try:
        if not path.is_file():
            return None
        payload = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(payload, dict):
            raise ValueError("cache root is not an object")
        saved = payload.get("saved_at")
        data = payload.get("data")
        if isinstance(saved, bool) or not isinstance(saved, (int, float)):
            raise ValueError("invalid timestamp")
        if not math.isfinite(saved) or time.time() - saved > SEARCH_CACHE_TTL_S:
            path.unlink(missing_ok=True)
            return None
        if not isinstance(data, dict):
            raise ValueError("cached response is not an object")
        return data
    except (OSError, ValueError, TypeError, json.JSONDecodeError):
        path.unlink(missing_ok=True)
        return None


def _write_search_cache(key: str, data: dict) -> None:
    try:
        SEARCH_CACHE_DIR.mkdir(parents=True, exist_ok=True)
        path = SEARCH_CACHE_DIR / f"{key}.json"
        temp = path.with_suffix(".tmp")
        temp.write_text(json.dumps({"saved_at": time.time(), "data": data},
                                   ensure_ascii=False), encoding="utf-8")
        temp.replace(path)
        files = sorted(SEARCH_CACHE_DIR.glob("*.json"),
                       key=lambda p: p.stat().st_mtime, reverse=True)
        for stale in files[SEARCH_CACHE_MAX_FILES:]:
            stale.unlink(missing_ok=True)
    except OSError:
        # Cache failure must never break an otherwise valid image search.
        pass


def _get_json(url_or_req) -> dict:
    if isinstance(url_or_req, str):
        req = urllib.request.Request(url_or_req, headers={"User-Agent": USER_AGENT})
    else:
        req = url_or_req
    cache_key = _search_cache_key(req)
    cached = _read_search_cache(cache_key)
    if cached is not None:
        return cached
    last = None
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=25) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            if not isinstance(data, dict):
                raise ImageError("Image service returned a non-object JSON response.")
            if not data.get("error"):
                _write_search_cache(cache_key, data)
            return data
        except urllib.error.HTTPError as exc:
            last = exc
            if exc.code in (429, 503) and attempt < 3:
                time.sleep(_retry_after(exc, attempt))
                continue
            raise ImageError(f"HTTP {exc.code} from image service "
                             f"{req.full_url[:80]}: {exc.reason}") from exc
        except ImageError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise ImageError(f"Image service request failed: {exc}") from exc
    raise ImageError(f"Image service kept refusing (429/503): {last}")


def _fetch_to(req, dest: Path, timeout: int) -> None:
    """Fetch *req* to *dest* with retry/backoff on 429/503."""
    last = None
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp, open(dest, "wb") as out:
                out.write(resp.read())
            return
        except urllib.error.HTTPError as exc:
            last = exc
            if exc.code in (429, 503) and attempt < 3:
                dest.unlink(missing_ok=True)
                time.sleep(_retry_after(exc, attempt))
                continue
            raise
    raise last


def _retry_after(exc, attempt: int) -> float:
    try:
        header = exc.headers.get("Retry-After") or exc.headers.get("retry-after")
        return min(max(float(header), 1.5 * (attempt + 1)), 20.0)
    except (TypeError, ValueError):
        return 1.5 * (attempt + 1)


def _clean_url(url: str) -> str:
    """Strip tracking params (utm_*) wherever they sit in the query."""
    parts = urllib.parse.urlsplit(str(url))
    if not parts.query:
        return str(url)
    kept = [(k, v) for k, v in
            urllib.parse.parse_qsl(parts.query, keep_blank_values=True)
            if not k.lower().startswith("utm_")]
    return urllib.parse.urlunsplit(
        (parts.scheme, parts.netloc, parts.path,
         urllib.parse.urlencode(kept), parts.fragment))


def _verify_image(path: Path) -> None:
    path = Path(path)
    key = None
    try:
        stat = path.stat()
        key = (os.path.abspath(path), stat.st_size, stat.st_mtime_ns)
        if key in _VALIDATION_MEMO:
            return
        with Image.open(path) as img:
            img.verify()
    except Exception as exc:  # noqa: BLE001
        if key is not None:
            _VALIDATION_MEMO.discard(key)
        path.unlink(missing_ok=True)
        raise ImageError(f"Downloaded file is not a valid image ({path.name}): {exc}") from exc
    _VALIDATION_MEMO.add(key)


def _words(text: str) -> set[str]:
    return set(re.findall(r"[a-z0-9]+", str(text).lower()))


def _strip_html(raw: str) -> str:
    text = re.sub(r"<[^>]+>", "", raw)
    return re.sub(r"\s+", " ", text).strip()[:80]
