"""Portable slide rendering and visual-QA manifests for Deckwright decks.

The public entry point is :func:`render_deck`.  It uses a dedicated PowerPoint
COM instance when one is available, falls back to LibreOffice + ``pdftoppm``,
and writes per-slide PNGs, optional labeled contact sheets and a deterministic
``render_manifest.json`` into the output directory.

No function in this module performs network I/O.
"""

from __future__ import annotations

import atexit
import contextlib
import json
import math
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Iterator, Mapping, Sequence

from pptx import Presentation

__all__ = [
    "RenderError",
    "render_deck",
    "render_powerpoint",
    "render_libreoffice",
    "font_warnings",
    "FORWARDED_ENV_VARS",
    "get_soffice_env",
    "run_soffice",
]

# Fonts whose metrics/substitution vary enough across render hosts that a
# visual comparison against a reference is unreliable (pptx skill QA list).
QA_UNRELIABLE_FONTS = frozenset({
    "Georgia",
    "Trebuchet MS",
    "Impact",
    "Arial Black",
    "Garamond",
    "Consolas",
    "Palatino Linotype",
    "Calibri Light",
    "Aptos",
    "Aptos Display",
})
_QA_FONT_KEYS = frozenset(font.casefold() for font in QA_UNRELIABLE_FONTS)
CONTACT_COLS = 3
CONTACT_ROWS = 4
SLIDES_PER_SHEET = CONTACT_COLS * CONTACT_ROWS

_SETUP_GUIDANCE = (
    "Install PowerPoint with pywin32, or install LibreOffice (soffice) and "
    "Poppler (pdftoppm) and make sure both are on PATH; then retry with "
    "backend='auto', 'powerpoint' or 'libreoffice'."
)

# LibreOffice inherits only these variables from the caller.  The environment
# is allowlisted rather than copied so API keys/tokens exported for the agent
# never reach a converter subprocess.  Mirrors the public pptx skill's
# office/soffice.py hardening.
FORWARDED_ENV_VARS = (
    "PATH", "HOME", "LD_LIBRARY_PATH", "TMPDIR", "TMP", "TEMP",
    "LANG", "LANGUAGE", "LC_ALL", "LC_CTYPE", "LC_NUMERIC", "LC_TIME",
    "XDG_RUNTIME_DIR", "XDG_CACHE_HOME", "XDG_CONFIG_HOME", "XDG_DATA_HOME",
    "DISPLAY", "XAUTHORITY", "WAYLAND_DISPLAY", "USER", "LOGNAME",
    "SYSTEMROOT", "WINDIR", "COMSPEC", "PATHEXT", "SYSTEMDRIVE",
    "APPDATA", "LOCALAPPDATA", "USERPROFILE",
    "PROGRAMFILES", "PROGRAMFILES(X86)", "PROGRAMDATA",
)


class RenderError(RuntimeError):
    """Raised when no renderer is available or a render backend fails."""


def render_deck(
    path,
    out_dir,
    *,
    backend: str = "auto",
    width: int = 1600,
    contact_sheet: bool = True,
    clean: bool = True,
) -> dict:
    """Render ``path`` into ``out_dir`` and return the JSON-safe manifest.

    ``backend`` is ``auto``, ``powerpoint`` or ``libreoffice``.  ``auto`` tries
    PowerPoint COM first and falls back to LibreOffice/PDF/pdftoppm.  All file
    names in the manifest are relative to ``out_dir`` so the output is stable
    across machines; only ``elapsed_seconds`` varies between runs.
    """
    started = time.perf_counter()
    if backend not in {"auto", "powerpoint", "libreoffice"}:
        raise RenderError(
            f"unknown backend {backend!r}; expected auto, powerpoint or libreoffice"
        )
    width = int(width)
    if width < 1:
        raise RenderError(f"width must be positive, got {width}")

    source = Path(path).expanduser().resolve()
    if not source.is_file():
        raise RenderError(f"deck not found: {source}")
    target = Path(out_dir).expanduser().resolve()

    chosen: str | None = None
    failures: list[str] = []
    if backend in {"auto", "powerpoint"} and _powerpoint_available():
        chosen = "powerpoint"
    elif backend in {"auto", "libreoffice"} and _libreoffice_available():
        chosen = "libreoffice"
    elif backend == "auto":
        raise RenderError("No rendering backend is available. " + _SETUP_GUIDANCE)
    elif backend == "powerpoint":
        raise RenderError("PowerPoint COM backend is unavailable. " + _SETUP_GUIDANCE)
    else:
        raise RenderError(
            "LibreOffice/pdftoppm backend is unavailable. " + _SETUP_GUIDANCE
        )

    target.mkdir(parents=True, exist_ok=True)
    if clean:
        _clean_stale(target)

    expected_slides, (slide_width, slide_height) = _deck_info(source)
    height = height_for_width(width, slide_width, slide_height)
    warnings = font_warnings(source)

    produced: list[Path] = []
    if chosen in {"powerpoint", "libreoffice"}:
        try:
            if chosen == "powerpoint":
                produced = _render_powerpoint(source, target, width)
            else:
                produced = _render_libreoffice(source, target, width)
        except Exception as exc:  # auto mode falls through to the portable backend
            if chosen == "libreoffice" or backend != "auto":
                if chosen == "libreoffice":
                    raise RenderError(
                        f"LibreOffice rendering failed: {exc}. " + _SETUP_GUIDANCE
                    ) from exc
                raise
            failures.append(f"PowerPoint export failed: {exc}")
            chosen = None
    if chosen is None:
        if not _libreoffice_available():
            detail = " ".join(failures)
            raise RenderError(
                "No usable rendering backend: PowerPoint failed and "
                "LibreOffice/pdftoppm is unavailable. " + _SETUP_GUIDANCE
                + (" " + detail if detail else "")
            )
        try:
            produced = _render_libreoffice(source, target, width)
            chosen = "libreoffice"
        except Exception as exc:
            raise RenderError(
                f"LibreOffice rendering failed: {exc}. " + _SETUP_GUIDANCE
            ) from exc

    rendered_files = [_relative(path_, target) for path_ in produced]
    if len(produced) != expected_slides:
        warnings.append(
            f"renderer produced {len(produced)} slide images for a "
            f"{expected_slides}-slide deck"
        )

    sheets: list[str] = []
    if contact_sheet:
        sheets, sheet_warnings = make_contact_sheets(produced, target, width, height)
        warnings.extend(sheet_warnings)

    manifest = {
        "backend": chosen,
        "slide_count": len(produced),
        "width": width,
        "height": height,
        "dimensions": {"width": width, "height": height},
        "rendered_files": rendered_files,
        "contact_sheets": sheets,
        "warnings": sorted(set(warnings)),
        "elapsed_seconds": round(time.perf_counter() - started, 3),
    }
    (target / "render_manifest.json").write_text(
        json.dumps(manifest, indent=2, sort_keys=True) + "\n", encoding="utf-8"
    )
    return manifest


def height_for_width(
    width: int, slide_width: int | None = None, slide_height: int | None = None
) -> int:
    """Return the export height; use the deck's aspect ratio, else exact 16:9."""
    if slide_width and slide_height:
        return max(1, int(round(width * slide_height / slide_width)))
    return max(1, int(round(width * 9 / 16)))


# ---------------------------------------------------------------------------
# Backends
# ---------------------------------------------------------------------------

def _powerpoint_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
    except ImportError:
        return False
    return True


def _libreoffice_paths() -> tuple[str, ...]:
    roots = [
        os.environ.get("ProgramFiles", ""),
        os.environ.get("ProgramFiles(x86)", ""),
    ]
    paths: list[str] = []
    for root in roots:
        if root:
            paths.extend([
                str(Path(root) / "LibreOffice" / "program" / "soffice.exe"),
                str(Path(root) / "poppler" / "bin" / "pdftoppm.exe"),
            ])
    return tuple(paths)


def _find_executable(names: Sequence[str]) -> str | None:
    for name in names:
        found = shutil.which(name)
        if found:
            return found
    for candidate in _libreoffice_paths():
        if Path(candidate).is_file() and any(
            Path(candidate).name.lower() == name.lower() for name in names
        ):
            return candidate
    return None


def _libreoffice_available() -> bool:
    return bool(
        _find_executable(("soffice", "libreoffice"))
        and _find_executable(("pdftoppm",))
    )


def render_powerpoint(path: Path, out_dir: Path, width: int) -> list[Path]:
    """Export every slide via a dedicated, read-only PowerPoint COM instance."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RenderError(
            "PowerPoint backend requires pywin32 on Windows. " + _SETUP_GUIDANCE
        ) from exc

    pythoncom.CoInitialize()
    app = None
    pres = None
    try:
        try:
            app = win32com.client.DispatchEx("PowerPoint.Application")
        except Exception as exc:
            raise RenderError(f"PowerPoint COM DispatchEx failed: {exc}") from exc
        pres = app.Presentations.Open(
            str(Path(path).resolve()), ReadOnly=True, Untitled=False, WithWindow=False
        )
        height = height_for_width(
            width, pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
        )
        produced: list[Path] = []
        for number in range(1, int(pres.Slides.Count) + 1):
            dest = out_dir / f"slide{number:02d}.png"
            pres.Slides(number).Export(str(dest), "PNG", width, height)
            produced.append(dest)
        return produced
    finally:
        # A failing export must never leave a hidden PowerPoint process behind.
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _filtered_environment() -> dict[str, str]:
    """Return an allowlisted copy of ``os.environ`` without caller secrets."""
    return {
        name: os.environ[name]
        for name in FORWARDED_ENV_VARS
        if name in os.environ
    }


def get_soffice_env() -> dict[str, str]:
    """Environment for converter subprocesses: no inherited credentials.

    ``SAL_USE_VCLPLUGIN=svp`` avoids a display dependency.  In sandboxes where
    AF_UNIX sockets are blocked, an LD_PRELOAD shim is compiled into an
    unpredictable 0700 directory and used for this process only.  Hosts without
    a compiler simply run without the shim rather than failing the conversion.
    """
    env = _filtered_environment()
    env["SAL_USE_VCLPLUGIN"] = "svp"
    if _needs_shim():
        try:
            env["LD_PRELOAD"] = str(_ensure_shim())
        except (OSError, subprocess.SubprocessError, RenderError):
            pass
    return env


def _needs_shim() -> bool:
    """True when the host blocks local AF_UNIX sockets."""
    family = getattr(socket, "AF_UNIX", None)
    if family is None:
        return False
    try:
        probe = socket.socket(family, socket.SOCK_STREAM)
        probe.close()
    except OSError:
        return True
    return False


_shim_so: Path | None = None


def _ensure_shim() -> Path:
    """Build (once) the AF_UNIX fallback shim in a private temporary directory."""
    global _shim_so
    if _shim_so is not None and _shim_so.exists():
        return _shim_so
    shim_dir = Path(tempfile.mkdtemp(prefix="lo-shim-"))
    atexit.register(shutil.rmtree, shim_dir, True)
    source = shim_dir / "lo_socket_shim.c"
    shared = shim_dir / "lo_socket_shim.so"
    source.write_text(_SHIM_SOURCE, encoding="utf-8")
    compiler = shutil.which("gcc") or "gcc"
    try:
        subprocess.run(
            [compiler, "-shared", "-fPIC", "-o", str(shared), str(source), "-ldl"],
            check=True, capture_output=True, env=_filtered_environment(),
        )
    except (OSError, subprocess.SubprocessError) as exc:
        raise RenderError(f"cannot build AF_UNIX shim: {exc}") from exc
    source.unlink()
    _shim_so = shared
    return shared


def _soffice_profile_argument(profile_dir: Path) -> str:
    """Return the ``-env:UserInstallation`` argument for a private profile."""
    return f"-env:UserInstallation={Path(profile_dir).resolve().as_uri()}"


def run_soffice(
    args: Sequence[str],
    *,
    executable: str | None = None,
    profile_dir: Path | None = None,
    what: str = "LibreOffice PDF conversion",
    **kwargs,
) -> subprocess.CompletedProcess:
    """Run soffice with an isolated profile and a secret-filtered environment.

    ``profile_dir`` may be supplied by callers that already own a temporary
    directory; otherwise a private profile is created and removed for the
    duration of this call.
    """
    arguments = [str(argument) for argument in args]
    with contextlib.ExitStack() as stack:
        if profile_dir is None:
            profile_dir = Path(stack.enter_context(
                tempfile.TemporaryDirectory(
                    prefix="lo_profile_", ignore_cleanup_errors=True
                )
            ))
        profile_dir = Path(profile_dir).resolve()
        profile_dir.mkdir(parents=True, exist_ok=True)
        if not any(
            argument.startswith("-env:UserInstallation") for argument in arguments
        ):
            arguments = [_soffice_profile_argument(profile_dir), *arguments]
        command = [
            executable or _find_executable(("soffice", "libreoffice")) or "soffice",
            *arguments,
        ]
        return _run(command, what=what, env=get_soffice_env(), **kwargs)


# Compiled once per process, never cached at a predictable shared path.  An
# earlier revision used /tmp/lo_socket_shim.so, which let a local user pre-plant
# a shared object that would then be LD_PRELOADed into every soffice run.
_SHIM_SOURCE = r"""
#define _GNU_SOURCE
#include <dlfcn.h>
#include <errno.h>
#include <signal.h>
#include <stdio.h>
#include <stdlib.h>
#include <sys/socket.h>
#include <unistd.h>

static int (*real_socket)(int, int, int);
static int (*real_socketpair)(int, int, int, int[2]);
static int (*real_listen)(int, int);
static int (*real_accept)(int, struct sockaddr *, socklen_t *);
static int (*real_close)(int);
static int (*real_read)(int, void *, size_t);

/* Per-FD bookkeeping (FDs >= 1024 are passed through unshimmed). */
static int is_shimmed[1024];
static int peer_of[1024];
static int wake_r[1024];            /* accept() blocks reading this */
static int wake_w[1024];            /* close()  writes to this      */
static int listener_fd = -1;        /* FD that received listen()    */

__attribute__((constructor))
static void init(void) {
    real_socket     = dlsym(RTLD_NEXT, "socket");
    real_socketpair = dlsym(RTLD_NEXT, "socketpair");
    real_listen     = dlsym(RTLD_NEXT, "listen");
    real_accept     = dlsym(RTLD_NEXT, "accept");
    real_close      = dlsym(RTLD_NEXT, "close");
    real_read       = dlsym(RTLD_NEXT, "read");
    for (int i = 0; i < 1024; i++) {
        peer_of[i] = -1;
        wake_r[i]  = -1;
        wake_w[i]  = -1;
    }
}

/* ---- socket ---------------------------------------------------------- */
int socket(int domain, int type, int protocol) {
    if (domain == AF_UNIX) {
        int fd = real_socket(domain, type, protocol);
        if (fd >= 0) return fd;
        /* socket(AF_UNIX) blocked - fall back to socketpair(). */
        int sv[2];
        if (real_socketpair(domain, type, protocol, sv) == 0) {
            if (sv[0] >= 0 && sv[0] < 1024) {
                is_shimmed[sv[0]] = 1;
                peer_of[sv[0]]    = sv[1];
                int wp[2];
                if (pipe(wp) == 0) {
                    wake_r[sv[0]] = wp[0];
                    wake_w[sv[0]] = wp[1];
                }
            }
            return sv[0];
        }
        errno = EPERM;
        return -1;
    }
    return real_socket(domain, type, protocol);
}

/* ---- listen ---------------------------------------------------------- */
int listen(int sockfd, int backlog) {
    if (sockfd >= 0 && sockfd < 1024 && is_shimmed[sockfd]) {
        listener_fd = sockfd;
        return 0;
    }
    return real_listen(sockfd, backlog);
}

/* ---- accept ---------------------------------------------------------- */
int accept(int sockfd, struct sockaddr *addr, socklen_t *addrlen) {
    if (sockfd >= 0 && sockfd < 1024 && is_shimmed[sockfd]) {
        /* Block until close() writes to the wake pipe. */
        if (wake_r[sockfd] >= 0) {
            char buf;
            real_read(wake_r[sockfd], &buf, 1);
        }
        errno = ECONNABORTED;
        return -1;
    }
    return real_accept(sockfd, addr, addrlen);
}

/* ---- close ----------------------------------------------------------- */
int close(int fd) {
    if (fd >= 0 && fd < 1024 && is_shimmed[fd]) {
        int was_listener = (fd == listener_fd);
        is_shimmed[fd] = 0;

        if (wake_w[fd] >= 0) {              /* unblock accept() */
            char c = 0;
            write(wake_w[fd], &c, 1);
            real_close(wake_w[fd]);
            wake_w[fd] = -1;
        }
        if (wake_r[fd] >= 0) { real_close(wake_r[fd]); wake_r[fd]  = -1; }
        if (peer_of[fd] >= 0) { real_close(peer_of[fd]); peer_of[fd] = -1; }

        if (was_listener)
            _exit(0);                        /* conversion done - exit */
    }
    return real_close(fd);
}
"""


def render_libreoffice(path: Path, out_dir: Path, width: int) -> list[Path]:
    """Convert with headless LibreOffice to PDF, then rasterize with pdftoppm."""
    soffice = _find_executable(("soffice", "libreoffice"))
    pdftoppm = _find_executable(("pdftoppm",))
    if not soffice or not pdftoppm:
        raise RenderError(
            "LibreOffice backend needs soffice and pdftoppm. " + _SETUP_GUIDANCE
        )
    expected, (slide_width, slide_height) = _deck_info(Path(path))
    height = height_for_width(width, slide_width, slide_height)
    dpi = max(1, int(round(width * 914400 / slide_width)))

    with tempfile.TemporaryDirectory(prefix=".deckwright-", dir=out_dir) as scratch:
        pdf_dir = Path(scratch)
        run_soffice(
            [
                "--headless", "--norestore", "--invisible",
                "--convert-to", "pdf", "--outdir", str(pdf_dir), str(path),
            ],
            executable=soffice,
            profile_dir=pdf_dir / "user-profile",
        )
        pdfs = sorted(pdf_dir.glob("*.pdf"))
        if len(pdfs) != 1:
            raise RenderError(
                f"expected one PDF from LibreOffice, found {len(pdfs)}"
            )
        produced: list[Path] = []
        for number in range(1, expected + 1):
            dest = out_dir / f"slide{number:02d}.png"
            _run(
                [
                    pdftoppm, "-png", "-r", str(dpi), "-f", str(number),
                    "-l", str(number), "-singlefile", str(pdfs[0]),
                    str(dest.with_suffix("")),
                ],
                what=f"pdftoppm page {number}",
            )
            _normalize_png(dest, width, height)
            produced.append(dest)
        return produced


def _run(
    command: Sequence[str],
    *,
    what: str,
    env: Mapping[str, str] | None = None,
    **kwargs,
) -> subprocess.CompletedProcess:
    options = {
        "capture_output": True, "text": True, "timeout": 300, "check": False,
    }
    options.update(kwargs)
    environment = _filtered_environment() if env is None else dict(env)
    try:
        result = subprocess.run(list(command), env=environment, **options)
    except (OSError, subprocess.SubprocessError) as exc:
        raise RenderError(f"{what} failed: {exc}") from exc
    if result.returncode != 0:
        detail = (result.stderr or result.stdout or "").strip().splitlines()
        tail = detail[-1] if detail else f"exit code {result.returncode}"
        raise RenderError(f"{what} failed: {tail[:300]}")
    return result


def _normalize_png(path: Path, width: int, height: int) -> None:
    from PIL import Image

    with Image.open(path) as image:
        if image.size == (width, height):
            return
        resized = image.convert("RGB").resize((width, height), Image.Resampling.LANCZOS)
        resized.save(path, format="PNG")


# ---------------------------------------------------------------------------
# Deck inspection and contact sheets
# ---------------------------------------------------------------------------

def _deck_info(path: Path) -> tuple[int, tuple[int, int]]:
    try:
        presentation = Presentation(str(path))
        return len(presentation.slides), (
            int(presentation.slide_width), int(presentation.slide_height)
        )
    except Exception as exc:
        raise RenderError(f"cannot read deck {path.name}: {exc}") from exc


def _iter_font_names(shape) -> Iterator[str]:
    children = getattr(shape, "shapes", None)
    if children is not None:
        for child in children:
            yield from _iter_font_names(child)
    if getattr(shape, "has_text_frame", False):
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.font.name:
                    yield str(run.font.name)
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                yield from _iter_font_names_from_frame(cell.text_frame)
    if getattr(shape, "has_chart", False):
        name = getattr(getattr(shape.chart, "font", None), "name", None)
        if name:
            yield str(name)


def _iter_font_names_from_frame(text_frame) -> Iterator[str]:
    for paragraph in text_frame.paragraphs:
        for run in paragraph.runs:
            if run.font.name:
                yield str(run.font.name)


def font_warnings(path) -> list[str]:
    """Return sorted, unique warnings for explicitly used unreliable fonts."""
    found: dict[str, str] = {}
    try:
        presentation = Presentation(str(Path(path).resolve()))
        for slide in presentation.slides:
            for shape in slide.shapes:
                for name in _iter_font_names(shape):
                    cleaned = name.strip().strip("\"'")
                    key = cleaned.casefold()
                    if key in _QA_FONT_KEYS:
                        found.setdefault(key, cleaned)
    except Exception as exc:
        return [f"font inspection failed: {str(exc)[:200]}"]
    return [
        f"QA-unreliable font {name!r} may be substituted by the render host"
        for _, name in sorted(found.items())
    ]


def _relative(path: Path, base: Path) -> str:
    try:
        return path.resolve().relative_to(base).as_posix()
    except ValueError:
        return Path(path).name


def _clean_stale(out_dir: Path) -> None:
    for pattern in ("slide*.png", "contact_sheet*.png"):
        for stale in out_dir.glob(pattern):
            if stale.is_file():
                stale.unlink()


def _resampling_filter():
    from PIL import Image

    return getattr(Image, "Resampling", Image).LANCZOS


def make_contact_sheets(
    files: Sequence[Path], out_dir: Path, width: int, height: int
) -> tuple[list[str], list[str]]:
    """Write labeled 3x4 contact sheets; return their names and any warnings."""
    if not files:
        return [], []
    from PIL import Image, ImageDraw, ImageFont

    thumb_w = max(80, min(320, width // 4))
    thumb_h = max(45, int(round(thumb_w * height / width)))
    pad = 10
    label_h = 22
    header_h = 30
    cell_w = thumb_w + 2 * pad
    cell_h = thumb_h + label_h + 2 * pad
    sheet_w = CONTACT_COLS * cell_w + pad
    font = ImageFont.load_default()
    filter_ = _resampling_filter()
    sheets: list[str] = []
    warnings: list[str] = []

    for start in range(0, len(files), SLIDES_PER_SHEET):
        chunk = files[start:start + SLIDES_PER_SHEET]
        rows = math.ceil(len(chunk) / CONTACT_COLS)
        sheet = Image.new("RGB", (sheet_w, header_h + rows * cell_h + pad), (24, 28, 32))
        draw = ImageDraw.Draw(sheet)
        sheet_number = start // SLIDES_PER_SHEET + 1
        draw.text(
            (pad, 9),
            f"Contact sheet {sheet_number}: slides {start + 1}-{start + len(chunk)}",
            fill=(238, 242, 246), font=font,
        )
        for offset, source in enumerate(chunk):
            row, column = divmod(offset, CONTACT_COLS)
            x = pad + column * cell_w
            y = header_h + row * cell_h
            slide_number = start + offset + 1
            draw.rectangle((x, y, x + thumb_w, y + label_h), fill=(12, 16, 20))
            draw.text(
                (x + 4, y + 5), f"Slide {slide_number:02d}",
                fill=(238, 242, 246), font=font,
            )
            try:
                with Image.open(source) as original:
                    thumb = original.convert("RGB").resize(
                        (thumb_w, thumb_h), filter_
                    )
                sheet.paste(thumb, (x, y + label_h))
            except OSError:
                draw.rectangle(
                    (x, y + label_h, x + thumb_w, y + label_h + thumb_h),
                    outline=(180, 70, 70), fill=(40, 32, 32),
                )
                warnings.append(f"unreadable slide image: {Path(source).name}")
        name = f"contact_sheet_{sheet_number:02d}.png"
        sheet.save(out_dir / name, format="PNG")
        sheets.append(name)
    return sheets, warnings

# Dispatch wrappers: patching either the public backend function or its private
# dispatch wrapper is enough to replace the renderer in tests.
def _render_powerpoint(path, out_dir, width):
    return render_powerpoint(path, out_dir, width)


def _render_libreoffice(path, out_dir, width):
    return render_libreoffice(path, out_dir, width)
