"""Offline country selection and map-frame rendering for Deckwright."""

from __future__ import annotations

from functools import lru_cache
import hashlib
from io import BytesIO
import json
import math
import os
from pathlib import Path
import re
import tempfile

from PIL import Image, ImageDraw

_DATA_PATH = Path(__file__).with_name("data") / "world_countries.json"
PROJECTIONS = ("flat", "globe")
CAMERA_MODES = ("overview", "pan", "zoom")
HIGHLIGHT_MODES = ("morph", "fade", "trail")
_ALIASES = {
    "usa": "USA", "us": "USA", "united states": "USA", "america": "USA",
    "uk": "GBR", "britain": "GBR", "great britain": "GBR",
    "uae": "ARE", "south korea": "KOR", "north korea": "PRK",
    "russia": "RUS", "czech republic": "CZE", "ivory coast": "CIV",
    "cote d ivoire": "CIV", "drc": "COD", "democratic republic of the congo": "COD",
    "republic of the congo": "COG", "congo brazzaville": "COG",
    "congo kinshasa": "COD", "east timor": "TLS", "burma": "MMR",
    "swaziland": "SWZ", "eswatini": "SWZ", "cape verde": "CPV",
    "the netherlands": "NLD", "vatican": "VAT", "palestine": "PSE",
}


class MapError(ValueError):
    """A map selection or option that the user can correct."""


def _norm(value: str) -> str:
    text = re.sub(r"[^a-z0-9]+", " ", str(value).casefold()).strip()
    return re.sub(r"\s+", " ", text)


@lru_cache(maxsize=1)
def _data() -> dict:
    payload = json.loads(_DATA_PATH.read_text(encoding="utf-8"))
    for country in payload["countries"]:
        for key in ("iso2", "iso3"):
            if country.get(key) in ("", "-99"):
                country[key] = ""
    return payload


@lru_cache(maxsize=1)
def _indexes():
    countries = _data()["countries"]
    by_key = {}
    for country in countries:
        for key in (country["name"], country["long_name"], country["iso2"], country["iso3"]):
            if key:
                by_key[_norm(key)] = country
    for alias, iso3 in _ALIASES.items():
        country = next((c for c in countries if c["iso3"] == iso3), None)
        if country is not None:
            by_key[_norm(alias)] = country
    regions = {}
    for country in countries:
        seen_keys = set()
        for kind, value in (("continent", country["continent"]),
                            ("subregion", country["subregion"]),
                            ("un_region", country["region_un"])):
            key = _norm(value)
            if value and key not in seen_keys:
                regions.setdefault(key, {"name": value, "kind": kind,
                                          "countries": []})["countries"].append(country)
                seen_keys.add(key)
    regions.setdefault(_norm("world"), {"name": "World", "kind": "world",
                                         "countries": list(countries)})
    return countries, by_key, regions


def country_catalog() -> list[dict]:
    """Bounded country metadata without geometry."""
    return [{"name": c["name"], "long_name": c["long_name"], "iso2": c["iso2"],
             "iso3": c["iso3"], "continent": c["continent"],
             "subregion": c["subregion"]} for c in _indexes()[0]]


def region_catalog() -> list[dict]:
    """Available groups such as Africa, Europe, subregions and World."""
    return [{"name": row["name"], "kind": row["kind"], "count": len(row["countries"])}
            for row in sorted(_indexes()[2].values(), key=lambda r: r["name"].casefold())]


def map_catalog(compact: bool = True) -> dict:
    """Bounded map contract; full mode adds geometry-free country metadata."""
    result = {
        "projections": list(PROJECTIONS),
        "camera_modes": list(CAMERA_MODES),
        "highlight_modes": list(HIGHLIGHT_MODES),
        "regions": region_catalog(),
        "country_count": len(_indexes()[0]),
        "defaults": normalize_map_options(),
        "limits": {"zoom": [1, 6], "duration_ms": [100, 5000], "max_stops": 200},
        "selection": {
            "countries": "Country names, ISO2/ISO3 codes, or objects with country/region, label, detail, group and color.",
            "regions": "Continent, subregion, UN region or World names; expanded alphabetically unless group=true.",
            "group": "Set group=true on a region object to highlight the whole region in one stop.",
        },
        "source": _data()["source"],
        "license": _data()["license"],
    }
    if not compact:
        result["countries"] = country_catalog()
    return result


def _unknown(value: str, path: str) -> MapError:
    from difflib import get_close_matches
    countries, by_key, regions = _indexes()
    choices = sorted(set(by_key) | set(regions))
    close = get_close_matches(_norm(value), choices, n=5, cutoff=.45)
    hint = f" Did you mean: {', '.join(close)}?" if close else ""
    raise MapError(f"{path}: unknown country or region {value!r}.{hint} "
                   "Use a country name, ISO code, or a region from map_catalog().")


def _lookup(value: str, path: str):
    countries, by_key, regions = _indexes()
    key = _norm(value)
    if key in by_key:
        return "country", by_key[key]
    if key in regions:
        return "region", regions[key]
    return _unknown(value, path)


def expand_selection(countries=None, regions=None, *, path="countries",
                     max_stops: int = 200) -> list[dict]:
    """Resolve countries/regions into ordered, geometry-bearing stops."""
    if countries is None and regions is None:
        raise MapError(f"{path}: provide at least one country or region.")
    if isinstance(max_stops, bool) or not isinstance(max_stops, int) or max_stops < 1:
        raise MapError("max_stops must be a positive whole number.")
    if countries is not None and not isinstance(countries, (list, tuple)):
        raise MapError(f"{path}: must be a list.")
    if regions is not None and not isinstance(regions, (list, tuple)):
        raise MapError("regions: must be a list.")
    raw = []
    for i, item in enumerate(countries or []):
        raw.append((item, f"{path}[{i}]"))
    for i, item in enumerate(regions or []):
        raw.append((item, f"regions[{i}]"))
    stops, seen = [], set()

    def add_country(country, label, detail, item_path, color=None):
        key = country["iso3"] or country["name"]
        if key in seen:
            return
        seen.add(key)
        stops.append({"countries": [country], "label": label or country["name"],
                      "detail": detail or "", "color": color, "source": item_path})

    def add_region(region, label, detail, item_path, group, color=None):
        members = sorted(region["countries"], key=lambda c: c["name"].casefold())
        if group:
            key = f"region:{_norm(region['name'])}"
            if key not in seen:
                seen.add(key)
                seen.update(country["iso3"] or country["name"] for country in members)
                stops.append({"countries": members, "label": label or region["name"],
                              "detail": detail or f"{len(members)} countries",
                              "region_name": region["name"],
                              "color": color, "source": item_path})
            return
        for country in members:
            add_country(country, "", "", item_path, color)

    for item, item_path in raw:
        if isinstance(item, str):
            if not item.strip():
                raise MapError(f"{item_path}: cannot be empty.")
            kind, value = _lookup(item.strip(), item_path)
            if kind == "country":
                add_country(value, "", "", item_path)
            else:
                add_region(value, "", "", item_path, False)
            continue
        if not isinstance(item, dict):
            raise MapError(f"{item_path}: must be a country/region string or object.")
        unknown = set(item) - {"country", "region", "label", "detail", "group", "color"}
        if unknown:
            raise MapError(f"{item_path}: unknown key(s) {sorted(unknown)}. Valid: "
                           "country, region, label, detail, group, color.")
        has_country, has_region = "country" in item, "region" in item
        if has_country == has_region:
            raise MapError(f"{item_path}: provide exactly one of 'country' or 'region'.")
        label = item.get("label", "")
        detail = item.get("detail", "")
        if not isinstance(label, str) or not isinstance(detail, str):
            raise MapError(f"{item_path}: label and detail must be strings.")
        color = item.get("color")
        if color is not None and (not isinstance(color, str) or
                                  not re.fullmatch(r"#[0-9A-Fa-f]{6}", color)):
            raise MapError(f"{item_path}.color: must be a #RRGGBB hex color.")
        color = color.upper() if isinstance(color, str) else None
        if has_country and "group" in item:
            raise MapError(f"{item_path}.group: only valid with 'region'.")
        if has_country:
            if not isinstance(item["country"], str):
                raise MapError(f"{item_path}.country: must be a string.")
            kind, value = _lookup(item["country"], item_path + ".country")
            if kind != "country":
                raise MapError(f"{item_path}.country: use 'region' for {value['name']!r}.")
            add_country(value, label, detail, item_path, color)
        else:
            if not isinstance(item["region"], str):
                raise MapError(f"{item_path}.region: must be a string.")
            kind, value = _lookup(item["region"], item_path + ".region")
            if kind != "region":
                raise MapError(f"{item_path}.region: use 'country' for {value['name']!r}.")
            group = item.get("group", False)
            if type(group) is not bool:
                raise MapError(f"{item_path}.group: must be true or false.")
            add_region(value, label, detail, item_path, group, color)
    if not 1 <= len(stops) <= max_stops:
        raise MapError(f"{path}: selection expands to {len(stops)} stops; "
                       f"valid count is 1-{max_stops}.")
    return stops


def _rgb(value):
    if isinstance(value, (tuple, list)):
        return tuple(value)
    value = value.lstrip("#")
    return tuple(int(value[i:i + 2], 16) for i in (0, 2, 4))


def _mix(a, b, amount: float):
    a = _rgb(a) if isinstance(a, str) else a
    b = _rgb(b) if isinstance(b, str) else b
    return tuple(round(x + (y - x) * amount) for x, y in zip(a, b))

_CACHE_LIMIT = 256


def _cache_dir() -> Path:
    path = Path.home() / ".deckwright" / "maps"
    path.mkdir(parents=True, exist_ok=True)
    return path


def _prune_cache(directory: Path) -> None:
    """Bound successful cache writes; pruning failure never breaks a build."""
    try:
        files = [p for p in directory.glob("*.png")
                 if p.name.startswith(("map_", "highlight_"))]
        excess = len(files) - _CACHE_LIMIT
        if excess <= 0:
            return
        files.sort(key=lambda p: (p.stat().st_mtime_ns, p.name))
        for path in files[:excess]:
            path.unlink(missing_ok=True)
    except OSError:
        pass


def _atomic_save(image: Image.Image, path: Path) -> Path:
    temp = None
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(prefix=path.stem + "-", suffix=".tmp",
                                         dir=path.parent, delete=False) as handle:
            temp = Path(handle.name)
        image.save(temp, "PNG", optimize=True)
        os.replace(temp, path)
        return path
    except OSError:
        if temp is not None:
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                pass
        raise


def _save_cached(image: Image.Image, key: str) -> Path | BytesIO:
    try:
        directory = _cache_dir()
        path = directory / f"{key}.png"
        if path.exists():
            try:
                with Image.open(path) as check:
                    check.verify()
                return path
            except Exception:
                try:
                    path.unlink(missing_ok=True)
                except OSError:
                    pass
        _atomic_save(image, path)
        _prune_cache(directory)
        return path
    except OSError:
        # A read-only home directory must not prevent an otherwise valid deck.
        try:
            fallback = Path(tempfile.gettempdir()) / "deckwright-maps"
            return _atomic_save(image, fallback / f"{key}.png")
        except OSError:
            stream = BytesIO()
            image.save(stream, "PNG", optimize=True)
            stream.seek(0)
            return stream


def _unwrap_ring(ring):
    out = []
    previous = None
    for lon, lat in ring:
        lon = float(lon)
        if previous is not None:
            while lon - previous > 180:
                lon -= 360
            while lon - previous < -180:
                lon += 360
        out.append((lon, float(lat)))
        previous = lon
    return out


def _draw_polygon(draw, polygon, project, fill, outline, width=2, hole_fill=None):
    for ring_index, ring in enumerate(polygon):
        points = [project(lon, lat) for lon, lat in _unwrap_ring(ring)]
        if len(points) < 3:
            continue
        draw.polygon(points, fill=fill if ring_index == 0 else (hole_fill or fill))
        draw.line(points + [points[0]], fill=outline, width=width, joint="curve")


@lru_cache(maxsize=8)
def _flat_world(land: str, ocean: str, border: str) -> Image.Image:
    width, height = 3600, 1800
    image = Image.new("RGB", (width, height), _rgb(ocean))
    draw = ImageDraw.Draw(image)
    land_rgb, border_rgb = _rgb(land), _rgb(border)

    def project(lon, lat):
        return (lon + 180) / 360 * width, (90 - lat) / 180 * height

    for country in _indexes()[0]:
        for polygon in country["geometry"]:
            _draw_polygon(draw, polygon, project, land_rgb, border_rgb, 2, _rgb(ocean))
    return image


def _crop_wrap(image: Image.Image, left: float, top: float,
               width: float, height: float, size, ocean):
    out = Image.new("RGB", size, _rgb(ocean))
    world_w, world_h = image.size
    left %= world_w
    x0, y0 = math.floor(left), math.floor(top)
    x1, y1 = math.ceil(left + width), math.ceil(top + height)
    for shift in (-world_w, 0, world_w):
        sx0, sy0 = max(x0, shift), max(y0, 0)
        sx1, sy1 = min(x1, shift + world_w), min(y1, world_h)
        if sx1 <= sx0 or sy1 <= sy0:
            continue
        crop = image.crop((sx0 - shift, sy0, sx1 - shift, sy1))
        dx = round((sx0 - left) / width * size[0])
        dy = round((sy0 - top) / height * size[1])
        dw = max(1, round(crop.width / width * size[0]))
        dh = max(1, round(crop.height / height * size[1]))
        out.paste(crop.resize((dw, dh), Image.Resampling.LANCZOS), (dx, dy))
    return out


def _center(stops):
    points = [c["label"] for stop in stops for c in stop["countries"]]
    if not points:
        return 0.0, 0.0
    # Circular mean avoids sending dateline-spanning groups through Greenwich.
    x = sum(math.cos(math.radians(p[0])) for p in points)
    y = sum(math.sin(math.radians(p[0])) for p in points)
    lon = math.degrees(math.atan2(y, x))
    lat = sum(p[1] for p in points) / len(points)
    return ((lon + 180) % 360) - 180, max(-85, min(85, lat))


def _flat_projector(center_lon, center_lat, zoom, size):
    width, height = size
    if zoom <= 1.05:
        scale = width / 360
        offset_y = (height - 180 * scale) / 2
        return lambda lon, lat: ((lon + 180) * scale,
                                 offset_y + (90 - lat) * scale)
    span_lon = 360 / zoom
    span_lat = span_lon * height / width
    left, top = center_lon - span_lon / 2, center_lat + span_lat / 2

    def project(lon, lat):
        while lon - center_lon > 180:
            lon -= 360
        while lon - center_lon < -180:
            lon += 360
        return ((lon - left) / span_lon * width,
                (top - lat) / span_lat * height)
    return project


def _sphere(lon, lat):
    lon, lat = math.radians(lon), math.radians(lat)
    return (math.cos(lat) * math.cos(lon),
            math.cos(lat) * math.sin(lon), math.sin(lat))


def _clip_globe_ring(ring, center_vector):
    points = [_sphere(lon, lat) for lon, lat in ring]
    if not points:
        return []
    out = []
    previous = points[-1]
    previous_inside = sum(a * b for a, b in zip(previous, center_vector)) >= 0
    for current in points:
        current_inside = sum(a * b for a, b in zip(current, center_vector)) >= 0
        if current_inside != previous_inside:
            d0 = sum(a * b for a, b in zip(previous, center_vector))
            d1 = sum(a * b for a, b in zip(current, center_vector))
            t = d0 / (d0 - d1)
            cross = tuple(a + (b - a) * t for a, b in zip(previous, current))
            length = math.sqrt(sum(v * v for v in cross)) or 1
            out.append(tuple(v / length for v in cross))
        if current_inside:
            out.append(current)
        previous, previous_inside = current, current_inside
    return out


def _globe_projector(center_lon, center_lat, radius, size):
    width, height = size
    cx, cy = width * .5, height * .47
    lon0, lat0 = math.radians(center_lon), math.radians(center_lat)
    center_vector = _sphere(center_lon, center_lat)

    def project_vector(vector):
        x, y, z = vector
        # Orthographic screen axes: east is horizontal, north is vertical.
        sx = -math.sin(lon0) * x + math.cos(lon0) * y
        sy = -math.sin(lat0) * math.cos(lon0) * x - \
             math.sin(lat0) * math.sin(lon0) * y + math.cos(lat0) * z
        return cx + radius * sx, cy - radius * sy

    def project(lon, lat):
        return project_vector(_sphere(lon, lat))
    return project, project_vector, center_vector, (cx, cy, radius)


def _close_globe_ring(points, horizon):
    """Replace a horizon chord with the visible circular limb arc."""
    if horizon is None or len(points) < 3:
        return points
    cx, cy, radius = horizon
    first, last = points[0], points[-1]
    if abs(math.hypot(first[0] - cx, first[1] - cy) - radius) > 2 or \
            abs(math.hypot(last[0] - cx, last[1] - cy) - radius) > 2:
        return points
    start = math.atan2(last[1] - cy, last[0] - cx)
    end = math.atan2(first[1] - cy, first[0] - cx)
    delta = (end - start + math.pi) % (2 * math.pi) - math.pi
    steps = max(1, math.ceil(abs(delta) / (math.pi / 24)))
    arc = [(cx + radius * math.cos(start + delta * i / steps),
            cy + radius * math.sin(start + delta * i / steps))
           for i in range(1, steps + 1)]
    return points + arc


def _draw_globe_polygon(draw, polygon, project_vector, center_vector,
                        fill, outline, width=2, hole_fill=None, horizon=None):
    for ring_index, ring in enumerate(polygon):
        clipped = _clip_globe_ring(ring, center_vector)
        points = [project_vector(v) for v in clipped]
        if len(points) < 3:
            continue
        points = _close_globe_ring(points, horizon)
        draw.polygon(points, fill=fill if ring_index == 0 else (hole_fill or fill))
        draw.line(points + [points[0]], fill=outline, width=width, joint="curve")


def _globe_grid(draw, project_vector, center_vector, color, width=1):
    for lat in range(-60, 61, 30):
        segment = []
        for lon in range(-180, 181, 4):
            vector = _sphere(lon, lat)
            visible = sum(a * b for a, b in zip(vector, center_vector)) >= 0
            point = project_vector(vector) if visible else None
            if point is None:
                if len(segment) > 1:
                    draw.line(segment, fill=color, width=width)
                segment = []
            else:
                segment.append(point)
        if len(segment) > 1:
            draw.line(segment, fill=color, width=width)
    for lon in range(-180, 180, 30):
        segment = []
        for lat in range(-90, 91, 3):
            vector = _sphere(lon, lat)
            visible = sum(a * b for a, b in zip(vector, center_vector)) >= 0
            point = project_vector(vector) if visible else None
            if point is None:
                if len(segment) > 1:
                    draw.line(segment, fill=color, width=width)
                segment = []
            else:
                segment.append(point)
        if len(segment) > 1:
            draw.line(segment, fill=color, width=width)


def _globe_base(center_lon, center_lat, radius, size, land, ocean, border):
    image = Image.new("RGB", size, _rgb(ocean))
    draw = ImageDraw.Draw(image)
    project, project_vector, center_vector, (cx, cy, r) = \
        _globe_projector(center_lon, center_lat, radius, size)
    draw.ellipse((cx - r, cy - r, cx + r, cy + r),
                 fill=_rgb(_mix(ocean, land, .08)), outline=_rgb(border), width=2)
    _globe_grid(draw, project_vector, center_vector, _rgb(_mix(ocean, border, .24)))
    for country in _indexes()[0]:
        for polygon in country["geometry"]:
            _draw_globe_polygon(draw, polygon, project_vector, center_vector,
                                _rgb(land), _rgb(border), 2,
                                _rgb(_mix(ocean, land, .08)), horizon=(cx, cy, r))
    return image


def normalize_map_options(options: dict | None = None) -> dict:
    """Validate map behavior without rendering or touching the network."""
    options = {} if options is None else options
    if not isinstance(options, dict):
        raise MapError("map options must be an object.")
    allowed = {"projection", "camera", "zoom", "highlight_mode", "highlight_color",
               "land_color", "ocean_color", "border_color", "duration_ms",
               "advance_on_click", "show_labels"}
    unknown = set(options) - allowed
    if unknown:
        raise MapError(f"unknown map option(s) {sorted(unknown)}. Valid: {sorted(allowed)}.")
    result = {"projection": "flat", "camera": "pan", "zoom": 2.0,
              "highlight_mode": "morph", "highlight_color": "#22C55E",
              "land_color": None, "ocean_color": None, "border_color": None,
              "duration_ms": 1100, "advance_on_click": True, "show_labels": True}
    result.update(options)
    for key, choices in (("projection", PROJECTIONS), ("camera", CAMERA_MODES),
                         ("highlight_mode", HIGHLIGHT_MODES)):
        value = str(result[key]).strip().lower()
        if value not in choices:
            raise MapError(f"{key} must be one of {list(choices)}; got {result[key]!r}.")
        result[key] = value
    zoom = result["zoom"]
    if isinstance(zoom, bool) or not isinstance(zoom, (int, float)) or \
            not 1 <= zoom <= 6:
        raise MapError("zoom must be a finite number between 1 and 6.")
    result["zoom"] = float(zoom)
    duration = result["duration_ms"]
    if isinstance(duration, bool) or not isinstance(duration, (int, float)) or \
            not 100 <= duration <= 5000 or int(duration) != duration:
        raise MapError("duration_ms must be a whole number between 100 and 5000.")
    result["duration_ms"] = int(duration)
    for key in ("advance_on_click", "show_labels"):
        if type(result[key]) is not bool:
            raise MapError(f"{key} must be true or false.")
    for key in ("highlight_color", "land_color", "ocean_color", "border_color"):
        value = result[key]
        if value is not None and (not isinstance(value, str) or
                                  not re.fullmatch(r"#[0-9A-Fa-f]{6}", value)):
            raise MapError(f"{key} must be a #RRGGBB hex color or null.")
        result[key] = value.upper() if isinstance(value, str) else None
    return result


def _highlight_overlay(stops, projection, projector, globe_data, size):
    overlay = Image.new("RGBA", size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    for stop, color, strength in stops:
        fill = _rgb(color) + (round(255 * strength),)
        outline = _rgb(_mix(color, "#FFFFFF", .28)) + (round(255 * strength),)
        hole = (0, 0, 0, 0)
        for country in stop["countries"]:
            for polygon in country["geometry"]:
                if projection == "globe":
                    _draw_globe_polygon(draw, polygon, globe_data[0], globe_data[1],
                                        fill, outline, 3, hole, globe_data[2])
                else:
                    _draw_polygon(draw, polygon, projector, fill, outline, 3, hole)
    return overlay


def render_map_frame(stop: dict, previous: list[dict] | None = None, *,
                     options: dict | None = None, theme=None,
                     size=(1600, 900)) -> tuple[Path | BytesIO, Path | BytesIO | None]:
    """Render one cached map frame and optional separate highlight overlay."""
    if not isinstance(stop, dict) or not stop.get("countries"):
        raise MapError("stop must be an object with at least one country.")
    if previous is not None and not isinstance(previous, (list, tuple)):
        raise MapError("previous must be a list of stops or null.")
    if not isinstance(size, (tuple, list)) or len(size) != 2 or any(
            isinstance(v, bool) or not isinstance(v, int) or not 64 <= v <= 4096
            for v in size):
        raise MapError("size must be two whole pixel dimensions between 64 and 4096.")
    size = (size[0], size[1])
    opt = normalize_map_options(options)
    land = opt["land_color"] or (theme.tint if theme else "#D8E2E8")
    ocean = opt["ocean_color"] or (theme.bg_alt if theme else "#F4F7FA")
    border = opt["border_color"] or (theme.ink_soft if theme else "#718096")
    projection, camera = opt["projection"], opt["camera"]
    center_lon, center_lat = (0.0, 0.0) if camera == "overview" else _center([stop])
    zoom = 1.0 if camera == "overview" else min(
        6.0, opt["zoom"] * (1.35 if camera == "zoom" else 1.0))
    if projection == "flat":
        world = _flat_world(land, ocean, border)
        if zoom <= 1.05:
            scale = size[0] / world.width
            resized = world.resize((size[0], round(world.height * scale)),
                                   Image.Resampling.LANCZOS)
            base = Image.new("RGB", size, _rgb(ocean))
            base.paste(resized, (0, (size[1] - resized.height) // 2))
        else:
            span_lon = 360 / zoom
            span_lat = span_lon * size[1] / size[0]
            left = (center_lon - span_lon / 2 + 180) / 360 * world.width
            top = (90 - (center_lat + span_lat / 2)) / 180 * world.height
            crop_w = span_lon / 360 * world.width
            crop_h = span_lat / 180 * world.height
            base = _crop_wrap(world, left, top, crop_w, crop_h, size, ocean)
        projector = _flat_projector(center_lon, center_lat, zoom, size)
        globe_data = None
    else:
        radius = min(size) * .43 * min(1.35, math.sqrt(zoom))
        base = _globe_base(center_lon, center_lat, radius, size, land, ocean, border)
        projector, project_vector, center_vector, horizon = \
            _globe_projector(center_lon, center_lat, radius, size)
        globe_data = (project_vector, center_vector, horizon)
    mode = opt["highlight_mode"]
    current_color = stop.get("color") or opt["highlight_color"]
    if mode == "fade":
        layers = [(stop, current_color, 1.0)]
    elif mode == "trail":
        layers = [(old, old.get("color") or opt["highlight_color"], .48)
                  for old in (previous or [])]
        layers.append((stop, current_color, 1.0))
    else:
        layers = [(stop, current_color, 1.0)]
    overlay = _highlight_overlay(layers, projection, projector, globe_data, size)
    key_payload = {
        "v": 6, "size": size, "projection": projection, "camera": camera,
        "zoom": zoom, "center": [center_lon, center_lat], "land": land,
        "ocean": ocean, "border": border, "mode": mode,
        "layers": [[[c["iso3"] for c in stop["countries"]], color, strength]
                   for stop, color, strength in layers],
    }
    digest = hashlib.sha256(json.dumps(key_payload, sort_keys=True).encode()).hexdigest()[:24]
    if mode == "fade":
        return _save_cached(base, f"map_{digest}"), _save_cached(overlay, f"highlight_{digest}")
    combined = Image.alpha_composite(base.convert("RGBA"), overlay).convert("RGB")
    return _save_cached(combined, f"map_{digest}"), None
