"""
DocuHalo - Document Tools + Media Downloader + History
=========================================================
Modern desktop app (PySide6) with a top navigation bar and three pages:

  1. Documents  - PDF -> Word / Excel / PowerPoint / Images / Text, Office -> PDF, Images -> PDF,
                  Merge, Split, Compress, Sign, Protect and Unlock PDFs
  2. Media      - yt-dlp downloader with quality selection (video resolution,
                  audio format and bitrate), playlist support and cancel
  3. History    - everything you converted or downloaded, with "Open folder"

Install:
    pip install PySide6 pdf2docx pymupdf yt-dlp openpyxl python-pptx

Optional (Office -> PDF):
    LibreOffice (free)  OR  Microsoft Word + `pip install docx2pdf` (.docx only)

Run:
    python toolbox_app.py
"""

from __future__ import annotations

import atexit
import json
import logging
import logging.handlers
import platform
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time

from datetime import datetime
from pathlib import Path

def resource_path(filename: str) -> str:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
    return str(base / filename)

from urllib.parse import parse_qs, urlparse

from PySide6.QtGui import QImage, QImageReader
from PySide6.QtWidgets import QSlider

from PySide6.QtCore import (QAbstractAnimation, QBuffer, QIODevice, QEasingCurve, QPoint, QPointF, QPropertyAnimation, QRect,
                            QRectF, QSize, QSizeF, Qt, QTimer, QVariantAnimation, Signal, Slot)
from PySide6.QtGui import QPageLayout, QColor, QFont, QFontMetrics, QImage, QPainter, QPainterPath, QPalette, QPen, QPixmap, QIcon, QTransform, QKeySequence, QShortcut, QLinearGradient, QRadialGradient
from PySide6.QtWidgets import (QAbstractButton, QAbstractItemView, QDialog, QListView, QListWidget,
                               QListWidgetItem, QApplication, QButtonGroup, QCheckBox, QComboBox,
                               QFileDialog, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit,
                               QMainWindow, QProgressBar, QPushButton, QScrollArea, QSizePolicy,
                               QStackedWidget, QStyledItemDelegate, QVBoxLayout, QWidget)

from logo import logo_pixmap

CONTENT_W = 860                                   # width of the centered column
DEFAULT_FOLDER = str(Path.home() / "Downloads")
ANSI_RE = re.compile(r"\x1b\[[0-9;]*m")           # colour codes in yt-dlp errors


# --------------------------------------------------------------------------- #
# Small helpers (no GUI)
# --------------------------------------------------------------------------- #
class Store:
    """Tiny JSON settings file. Writes are batched so clicking around never touches the disk."""

    PATH = Path.home() / ".toolbox_app.json"

    def __init__(self):
        try:
            self.data = json.loads(self.PATH.read_text(encoding="utf-8"))
        except Exception:                          # noqa: BLE001
            self.data = {}
        self._timer = None
        self._lock = threading.Lock()
        atexit.register(self.flush)

    def get(self, key, default=None):
        return self.data.get(key, default)

    def set(self, key, value):
        self.data[key] = value
        with self._lock:
            if self._timer is None:                # save once, shortly after the last change
                self._timer = threading.Timer(0.8, self.flush)
                self._timer.daemon = True
                self._timer.start()

    def flush(self):
        with self._lock:
            self._timer = None
        for _ in range(3):
            try:
                self.PATH.write_text(json.dumps(self.data, indent=2), encoding="utf-8")
                return
            except RuntimeError:                   # dict changed mid-write: try again
                continue
            except Exception:                      # noqa: BLE001
                return


APP_VERSION = "0.9.3"
# The programmer publishes a small JSON file somewhere on the web and puts its address here, e.g.
#   {"version": "0.9.1", "url": "https://example.com/DocuHalo-0.9.1.exe", "notes": "Fixes ..."}
# "Check for app updates" in Settings (and a quiet check once a day) compares it with APP_VERSION.
UPDATE_URL = "https://raw.githubusercontent.com/Jaycute21/converter/main/version.json"


def version_tuple(text) -> tuple:
    """'0.9.1' -> (0, 9, 1);  '1.2.10' -> (1, 2, 10).  Raises ValueError if there are no numbers."""
    numbers = re.findall(r"\d+", (str(text).split() or [""])[0])
    if not numbers:
        raise ValueError(f"'{text}' is not a version number.")
    return tuple(int(n) for n in numbers)
LOG_FILE = Path.home() / ".docuhalo.log"
log = logging.getLogger("docuhalo")


def setup_logging():
    """Errors go to a small log file (about 300 KB, then it starts over) so problems can be traced."""
    try:
        handler = logging.handlers.RotatingFileHandler(LOG_FILE, maxBytes=300_000, backupCount=1, encoding="utf-8")
    except OSError:
        return
    handler.setFormatter(logging.Formatter("%(asctime)s  %(levelname)s  %(message)s"))
    log.setLevel(logging.INFO)
    log.propagate = False                           # keep our messages out of the other libraries' output
    log.addHandler(handler)
    log.info("DocuHalo %s started (Python %s, %s)", APP_VERSION, platform.python_version(), platform.platform())

    def crashed(kind, value, trace):
        log.error("Uncaught error", exc_info=(kind, value, trace))
        sys.__excepthook__(kind, value, trace)
    sys.excepthook = crashed
    threading.excepthook = lambda a: log.error("Uncaught error in a thread", exc_info=(a.exc_type, a.exc_value, a.exc_traceback))


def log_error(what, exc):
    log.error("%s: %s", what, exc, exc_info=exc)    # the full traceback goes in the file


def package_version(name):
    if name == "yt-dlp" and YTDLP_ACTIVE:
        return YTDLP_ACTIVE
    from importlib import metadata
    try:
        return metadata.version(name)
    except metadata.PackageNotFoundError:
        return "not installed"


def diagnostics() -> str:
    """Everything useful for a bug report, ready to paste."""
    lines = [f"DocuHalo {APP_VERSION}", f"Python {platform.python_version()} on {platform.platform()}",
             f"PySide6 {package_version('PySide6')}, PyMuPDF {package_version('PyMuPDF')}, "
             f"yt-dlp {package_version('yt-dlp')}",
             f"FFmpeg: {'found' if ffmpeg_available() else 'missing'}, Tesseract: "
             f"{'found' if find_tesseract() else 'missing'}, LibreOffice: {'found' if find_soffice() else 'missing'}",
             "", "Recent log:"]
    try:
        lines += LOG_FILE.read_text(encoding="utf-8", errors="replace").splitlines()[-60:]
    except OSError:
        lines.append("(no log yet)")
    return "\n".join(lines)


# Tools DocuHalo sets up by itself the first time they are needed (no admin rights, no terminal).
TOOLS_DIR = Path(os.environ.get("LOCALAPPDATA") or (Path.home() / ".local" / "share")) / "DocuHalo" / "tools"
FFMPEG_URL = "https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip"
YTDLP_DIR = TOOLS_DIR.parent / "yt-dlp"             # a newer downloader saved by "Update downloader"
YTDLP_ACTIVE = ""                                   # its version, when one is in use


def _ver_tuple(text):
    return tuple(int(x) for x in re.findall(r"\d+", text or ""))


def use_updated_ytdlp():
    """Put a newer yt-dlp (saved by 'Update downloader') in front of the one inside the app.
    yt-dlp is plain Python, so a downloaded wheel file can be imported as it is. This runs before
    anything imports yt_dlp. A newer DocuHalo with a newer built-in yt-dlp wins automatically."""
    global YTDLP_ACTIVE
    try:
        wheels = sorted(YTDLP_DIR.glob("yt_dlp-*.whl"), key=lambda p: _ver_tuple(p.name.split("-")[1]), reverse=True)
        if not wheels:
            return
        version = wheels[0].name.split("-")[1]
        if _ver_tuple(version) > _ver_tuple(package_version("yt-dlp")):
            sys.path.insert(0, str(wheels[0]))
            YTDLP_ACTIVE = version
    except Exception:                               # noqa: BLE001
        pass


use_updated_ytdlp()


def _saved_ytdlp():
    wheels = sorted(YTDLP_DIR.glob("yt_dlp-*.whl"), key=lambda p: _ver_tuple(p.name.split("-")[1]), reverse=True)
    return wheels[0] if wheels else None


def fetch_latest_ytdlp():
    """Save the newest yt-dlp from PyPI if it is newer than the one in use. Returns its version, or '' when
    already up to date. Raises when the update server can't be reached."""
    import hashlib
    raw = fetch_bytes("https://pypi.org/pypi/yt-dlp/json", timeout=20)
    if not raw:
        raise RuntimeError("Could not reach the update server.")
    meta = json.loads(raw)
    latest = meta["info"]["version"]
    saved = _saved_ytdlp()
    have = max(_ver_tuple(package_version("yt-dlp")), _ver_tuple(saved.name.split("-")[1]) if saved else ())
    if _ver_tuple(latest) <= have:
        return ""
    wheel = next(u for u in meta["urls"] if u["packagetype"] == "bdist_wheel")
    data = fetch_bytes(wheel["url"], timeout=120)
    if not data or hashlib.sha256(data).hexdigest() != wheel["digests"]["sha256"]:
        raise RuntimeError("The download was incomplete.")
    YTDLP_DIR.mkdir(parents=True, exist_ok=True)
    target = YTDLP_DIR / wheel["filename"]
    part = target.with_suffix(".part")
    part.write_bytes(data)
    part.replace(target)
    for old in YTDLP_DIR.glob("yt_dlp-*.whl"):
        if old != target:
            old.unlink(missing_ok=True)
    return latest


def activate_ytdlp_wheel():
    """Start using the newest saved yt-dlp right now, no restart. Only call it when no download or link check
    is running, because the old copy is dropped from memory. Returns True when it switched."""
    global YTDLP_ACTIVE
    import importlib
    saved = _saved_ytdlp()
    if not saved:
        return False
    version = saved.name.split("-")[1]
    if _ver_tuple(version) <= _ver_tuple(package_version("yt-dlp")):
        return False
    sys.path.insert(0, str(saved))
    for name in [n for n in sys.modules if n == "yt_dlp" or n.startswith("yt_dlp.")]:
        del sys.modules[name]
    importlib.invalidate_caches()
    YTDLP_ACTIVE = version
    return True


_last_heal = None                                   # when a download last tried to repair itself


def find_ffmpeg() -> str | None:
    """Bundled FFmpeg first, then the one DocuHalo downloaded itself, then one installed on the PC."""
    for folder in (Path(resource_path("")), TOOLS_DIR / "ffmpeg"):
        candidate = folder / "ffmpeg.exe"
        if candidate.is_file() and (folder / "ffprobe.exe").is_file():
            return str(candidate)
    return shutil.which("ffmpeg")


def download_ffmpeg(progress) -> None:
    """Download FFmpeg (Gyan essentials build) into TOOLS_DIR. progress(fraction or None, text)."""
    import urllib.request
    import zipfile
    dest = TOOLS_DIR / "ffmpeg"
    dest.mkdir(parents=True, exist_ok=True)
    tmp = Path(tempfile.gettempdir()) / "docuhalo_ffmpeg.zip"
    try:
        req = urllib.request.Request(FFMPEG_URL, headers={"User-Agent": "DocuHalo"})
        with urllib.request.urlopen(req, timeout=30) as resp, open(tmp, "wb") as out:
            total, done = int(resp.headers.get("Content-Length") or 0), 0
            while True:
                chunk = resp.read(1 << 20)
                if not chunk:
                    break
                out.write(chunk)
                done += len(chunk)
                progress(done / total * 0.92 if total else None,
                         "One-time setup: downloading the audio & video converter...\n"
                         + (f"{done >> 20} MB of {total >> 20} MB ({int(done / total * 100)}%). "
                            "DocuHalo keeps it, so this happens only once." if total else f"{done >> 20} MB downloaded."))
        progress(0.95, "Almost done: unpacking the converter...")
        with zipfile.ZipFile(tmp) as z:
            for info in z.infolist():
                name = Path(info.filename).name.lower()
                if name in ("ffmpeg.exe", "ffprobe.exe"):
                    part = dest / (name + ".part")
                    with z.open(info) as src, open(part, "wb") as target:
                        shutil.copyfileobj(src, target)
                    os.replace(part, dest / name)
    finally:
        tmp.unlink(missing_ok=True)
    if not ((dest / "ffmpeg.exe").is_file() and (dest / "ffprobe.exe").is_file()):
        raise RuntimeError("The download did not contain FFmpeg.")


def winget_install(package_id: str) -> str:
    """Install a program with winget. Returns '' on success or a short reason."""
    winget = shutil.which("winget") if sys.platform == "win32" else None
    if not winget:
        return "winget was not found on this PC."
    try:
        proc = subprocess.run(
            [winget, "install", "--id", package_id, "-e", "--silent",
             "--accept-package-agreements", "--accept-source-agreements"],
            capture_output=True, text=True, errors="replace", timeout=1800,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception as exc:                        # noqa: BLE001
        return str(exc)
    return "" if proc.returncode == 0 else ((proc.stdout or "") + (proc.stderr or "")).strip()[-300:] or "The install did not finish."


def ffmpeg_available() -> bool:
    return find_ffmpeg() is not None


def find_soffice() -> str | None:
    """Locate LibreOffice's command-line converter."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    for candidate in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                      r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                      "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if Path(candidate).exists():
            return candidate
    return None


def find_tesseract() -> str | None:
    """Locate the free Tesseract OCR program (used for scanned PDFs)."""
    # the copy bundled inside the .exe comes first (folder "tesseract" with its tessdata)
    bundled = Path(resource_path("tesseract")) / "tesseract.exe"
    if bundled.is_file():
        tessdata = bundled.parent / "tessdata"
        if tessdata.is_dir():
            os.environ["TESSDATA_PREFIX"] = str(tessdata)   # child processes inherit this
        return str(bundled)
    found = shutil.which("tesseract")
    if found:
        return found
    for root in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"),
                 os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs")):
        if root:
            candidate = Path(root) / "Tesseract-OCR" / "tesseract.exe"
            if candidate.exists():
                return str(candidate)
    return None


def run_ocr(image: Path, tesseract: str) -> str:
    """Read the text in a picture file."""
    proc = subprocess.run([tesseract, str(image), "stdout", "-l", "eng"], capture_output=True,
                          timeout=300, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if proc.returncode != 0:
        raise RuntimeError("OCR failed. " + proc.stderr.decode("utf-8", "replace").strip())
    return proc.stdout.decode("utf-8", "replace").strip()


def ocr_page(page, tesseract: str) -> str:
    with tempfile.TemporaryDirectory() as tmp:
        image = Path(tmp) / "page.png"
        page.get_pixmap(dpi=300).save(str(image))
        return run_ocr(image, tesseract)


def ocr_image(src: Path, tesseract: str) -> str:
    with tempfile.TemporaryDirectory() as tmp:       # a plain name avoids trouble with unusual characters
        image = Path(tmp) / f"image{src.suffix.lower()}"
        shutil.copyfile(src, image)
        return run_ocr(image, tesseract)


def is_valid_url(url: str) -> bool:
    parsed = urlparse(url.strip())
    return parsed.scheme in ("http", "https") and bool(parsed.netloc)


def looks_like_playlist(url: str) -> bool:
    parsed = urlparse(url)
    return "list" in parse_qs(parsed.query) or "/playlist" in parsed.path


def open_path(path: str) -> None:
    """Open a folder (or file) with the system's default handler."""
    try:
        if sys.platform == "win32":
            os.startfile(path)                     # noqa: S606
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:                              # noqa: BLE001
        pass


def unique_path(path: Path) -> Path:
    """Never overwrite: 'report.pdf' -> 'report (1).pdf' if it already exists."""
    if not path.exists():
        return path
    i = 1
    while True:
        candidate = path.with_name(f"{path.stem} ({i}){path.suffix}")
        if not candidate.exists():
            return candidate
        i += 1


def print_pdf(parent, path: Path) -> None:
    """Open DocuHalo's own print window (preview + printer, copies and pages) for a PDF."""
    dialog = PrintDialog(parent, path)              # raises ValueError for a password-protected PDF
    dialog.exec()
    dialog.deleteLater()


def safe_name(name: str, default: str) -> str:
    name = re.sub(r'[<>:"/\\|?*]', "_", name.strip())
    return name or default


def fmt_size(n: float) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} GB"


def fmt_duration(seconds) -> str:
    if not seconds:
        return ""
    seconds = int(seconds)
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m}:{s:02d}"


def parse_page_ranges(text: str, total: int) -> list[int]:
    """'1-3, 5, 8-' -> zero-based page indexes. Empty text means all pages."""
    text = text.strip()
    if not text:
        return list(range(total))
    pages: list[int] = []
    for part in text.split(","):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(\d*)\s*-\s*(\d*)", part)
        if m and (m.group(1) or m.group(2)):
            start = int(m.group(1)) if m.group(1) else 1
            end = int(m.group(2)) if m.group(2) else total
        elif part.isdigit():
            start = end = int(part)
        else:
            raise ValueError(f"Invalid page range: '{part}'. Use something like 1-3, 5, 8-10.")
        if start < 1 or end > total or start > end:
            raise ValueError(f"'{part}' is outside this PDF's pages (1-{total}).")
        pages.extend(range(start - 1, end))
    if not pages:
        raise ValueError("No pages selected.")
    return pages


def import_pymupdf():
    try:
        import pymupdf as fitz                     # new name
    except ImportError:
        import fitz                                # old name
    return fitz


def open_pdf(fitz, path: Path):
    doc = fitz.open(str(path))
    if doc.needs_pass:
        doc.close()
        raise ValueError(f"'{path.name}' is password-protected. Use the 'Unlock PDF' tool first.")
    return doc


NO_OFFICE_MSG = ("No Office converter found. Office \u2192 PDF needs LibreOffice (free). "
                 "Click \"Install LibreOffice\" below, or get it from libreoffice.org. "
                 "For .docx files only, Microsoft Word with: pip install docx2pdf also works.")


# --------------------------------------------------------------------------- #
# Document operations (run in worker threads, no GUI calls here)
# Each takes (job, report) and returns (result_path, summary_text).
#   job    = {"files": [Path], "out_dir": Path, "opts": {...}}
#   report = callable(fraction_or_None, text)
# --------------------------------------------------------------------------- #
class _Pdf2DocxProgress(logging.Handler):
    """pdf2docx has no callback, but it logs '[2/4] ...' and '(3/10) Page 3'."""

    STAGE_RE = re.compile(r"\[(\d+)/(\d+)\]")
    PAGE_RE = re.compile(r"\((\d+)/(\d+)\)")

    def __init__(self, report):
        super().__init__(level=logging.INFO)
        self.report, self.stage, self.stages = report, 0, 4

    def emit(self, record):
        try:
            msg = record.getMessage()
            stage = self.STAGE_RE.search(msg)
            if stage:
                self.stage, self.stages = int(stage.group(1)), int(stage.group(2))
            page = self.PAGE_RE.search(msg)
            if page and self.stage:
                done, total = int(page.group(1)), int(page.group(2))
                frac = (self.stage - 1 + done / max(total, 1)) / max(self.stages, 1)
                self.report(frac, f"Converting... page {done} of {total}")
        except Exception:                          # noqa: BLE001
            pass


def parse_clock(text):
    """'90', '1:30' or '1:02:03.5' -> seconds. Empty -> None."""
    text = text.strip()
    if not text:
        return None
    if not re.fullmatch(r"\d+(\.\d+)?|\d+(:\d+){1,2}(\.\d+)?", text):
        raise ValueError(f"'{text}' isn't a time. Use something like 90, 1:30 or 1:02:03.")
    seconds = 0.0
    for part in text.split(":"):
        seconds = seconds * 60 + float(part)
    return seconds


def draw_page_marks(fitz, page, index: int, total: int, o: dict) -> None:
    """Page number, header and footer on one page; two of them never print on top of each other."""
    size, margin = o["size"], 30
    last = o["start"] + total - 1
    pattern = {"1": "{n}", "Page 1": "Page {n}", "1 of 10": "{n} of {last}",
               "Page 1 of 10": "Page {n} of {last}"}.get(o["format"])

    def plain(text):                                # the built-in font only knows Western letters
        return text.encode("latin-1", "replace").decode("latin-1")

    w, h = page.rect.width, page.rect.height
    wanted = []                                     # (text, band, align)
    if o["header"]:
        wanted.append((plain(o["header"]), "Top", o["header_align"].lower()))
    if o["footer"]:
        wanted.append((plain(o["footer"]), "Bottom", o["footer_align"].lower()))
    if pattern and not (o["skip_first"] and index == 0):
        band, _, align = o["pos"].partition(" ")
        wanted.append((pattern.format(n=o["start"] + index, last=last), band, align))
    placed = []                                     # (band, left, right, level)
    for text, band, align in wanted:
        length = fitz.get_text_length(text, fontname="helv", fontsize=size)
        x = margin if align == "left" else (w - margin - length if align == "right" else (w - length) / 2)
        level = 0
        while any(b == band and lv == level and x < r and x + length > l for b, l, r, lv in placed):
            level += 1                              # something is already there: use the next line
        placed.append((band, x, x + length, level))
        y = margin + size + level * (size + 4) if band == "Top" else h - margin - level * (size + 4)
        page.insert_text(fitz.Point(x, y), text, fontname="helv", fontsize=size, color=(0.25, 0.25, 0.25))


def number_pdf_file(path: Path, o: dict) -> None:
    """Add page numbers (and header/footer) to a finished PDF, in place."""
    fitz = import_pymupdf()
    doc = open_pdf(fitz, path)
    temp = path.with_name(path.stem + ".numbering.tmp")
    try:
        for i, page in enumerate(doc):
            if page.rotation and hasattr(page, "remove_rotation"):
                page.remove_rotation()              # so "top" and "bottom" match what you see
            draw_page_marks(fitz, page, i, doc.page_count, o)
        doc.save(str(temp), garbage=3, deflate=True)
    finally:
        doc.close()
    os.replace(temp, path)


class MarksPanel:
    """Page numbers, plus an optional header and footer.
    full=True is the whole set (Watermark tool); full=False is the small "add page numbers" choice
    on Merge, Images -> PDF and Office -> PDF."""
    NONE = "No page numbers"
    FORMATS = ["Page 1 of 10", "1 of 10", "Page 1", "1"]
    POSITIONS = ["Bottom center", "Bottom right", "Bottom left", "Top center", "Top right", "Top left"]

    def __init__(self, full: bool, on_change):
        from PySide6.QtWidgets import QSpinBox
        self.full = full
        self.format = combo(self.FORMATS + ([self.NONE] if full else []))
        if full:
            self.format.setCurrentText(self.NONE)
        self.pos = PositionPicker(self.POSITIONS)
        self.skip = CheckBox("Don't number the first page (for a cover)")
        changed = [self.format.currentTextChanged, self.pos.currentTextChanged, self.skip.toggled]
        if full:
            self.start = Stepper(1, 9999)
            self.size = Segmented(["Small", "Medium", "Large"])
            self.size.set_value("Medium")
            self.header = line_edit("e.g. your company or the report title")
            self.footer = line_edit("e.g. CONFIDENTIAL")
            self.header_align = Segmented(["Left", "Center", "Right"])
            self.header_align.set_value("Center")
            self.footer_align = Segmented(["Left", "Center", "Right"])
            self.footer_align.set_value("Left")
            header_row = boxed(QHBoxLayout, stacked("HEADER  ·  top of every page", self.header),
                               stacked("ALIGN", self.header_align), spacing=16)
            footer_row = boxed(QHBoxLayout, stacked("FOOTER  ·  bottom of every page", self.footer),
                               stacked("ALIGN", self.footer_align), spacing=16)
            header_row.layout().setStretch(0, 1)
            footer_row.layout().setStretch(0, 1)
            left = boxed(QVBoxLayout, stacked("STYLE", self.format),
                         boxed(QHBoxLayout, stacked("START AT", self.start), stacked("SIZE", self.size), 1, spacing=20),
                         self.skip, 1, spacing=12)
            self.numbers_box = boxed(QHBoxLayout, left, stacked("POSITION", self.pos), spacing=28)
            self.numbers_box.layout().setStretch(0, 1)
            self.hf_box = boxed(QVBoxLayout, header_row, footer_row, spacing=12)
            self.frame = self.numbers_box
            changed += [self.header.textChanged, self.footer.textChanged]
        else:
            self.enable = CheckBox("Add page numbers to the finished PDF")
            for w in (self.format, self.pos, self.skip):
                w.setEnabled(False)
            self.enable.toggled.connect(lambda on: [w.setEnabled(on) for w in (self.format, self.pos, self.skip)])
            left = boxed(QVBoxLayout, stacked("LOOKS LIKE", self.format), self.skip, 1, spacing=12)
            row = boxed(QHBoxLayout, left, stacked("POSITION", self.pos), spacing=28)
            row.layout().setStretch(0, 1)
            self.frame = boxed(QVBoxLayout, self.enable, row, spacing=14)
            changed.append(self.enable.toggled)
        for signal in changed:
            signal.connect(lambda *_a: on_change())

    def options(self):
        """What to add, or None when nothing is chosen."""
        header = footer = ""
        if self.full:
            header, footer = self.header.text().strip(), self.footer.text().strip()
            if self.format.currentText() == self.NONE and not (header or footer):
                return None
        elif not self.enable.isChecked():
            return None
        return {"format": self.format.currentText(), "pos": self.pos.currentText(),
                "start": self.start.value() if self.full else 1, "skip_first": self.skip.isChecked(),
                "size": {"Small": 9, "Medium": 11, "Large": 14}[self.size.currentText()] if self.full else 11,
                "header": header, "footer": footer,
                "header_align": self.header_align.currentText() if self.full else "Center",
                "footer_align": self.footer_align.currentText() if self.full else "Left"}


class DocOps:
    @staticmethod
    def pdf2word(job, report):
        from pdf2docx import Converter
        src = job["files"][0]
        out = unique_path(job["out_dir"] / f"{src.stem}.docx")
        report(None, "Converting to Word...")
        handler, root = _Pdf2DocxProgress(report), logging.getLogger()
        old_level = root.level
        root.addHandler(handler)
        root.setLevel(logging.INFO)
        try:
            cv = Converter(str(src))
            try:
                cv.convert(str(out))
            finally:
                cv.close()
        finally:
            root.removeHandler(handler)
            root.setLevel(old_level)
        return out, f"Done! Saved to:\n{out}"

    @staticmethod
    def pdf2xlsx(job, report):
        """Every table found in the PDF goes onto its own sheet."""
        from openpyxl import Workbook
        from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
        number = re.compile(r"-?(0|[1-9]\d{0,2}(,\d{3})+|[1-9]\d*)(\.\d+)?")
        src = job["files"][0]
        doc = open_pdf(import_pymupdf(), src)
        book = Workbook()
        book.remove(book.active)
        try:
            total = doc.page_count
            for i, page in enumerate(doc):
                report(i / total, f"Looking for tables on page {i + 1} of {total}...")
                tables = page.find_tables().tables or page.find_tables(strategy="text").tables
                for j, table in enumerate(tables):
                    sheet = book.create_sheet(f"Page {i + 1} table {j + 1}")
                    for r, row in enumerate(table.extract(), 1):
                        for c, value in enumerate(row, 1):
                            text = ILLEGAL_CHARACTERS_RE.sub("", value or "").strip()
                            cell = sheet.cell(r, c)
                            # real numbers can be summed; leading zeros and long IDs stay as text
                            if number.fullmatch(text) and len(re.sub(r"\D", "", text)) <= 15:
                                plain = text.replace(",", "")
                                cell.value = float(plain) if "." in plain else int(plain)
                            elif text:
                                cell.value = text
                                cell.data_type = "s"        # never run PDF text as a formula
                    for column in sheet.columns:
                        longest = max(len(str(cell.value or "")) for cell in column)
                        sheet.column_dimensions[column[0].column_letter].width = min(max(longest + 2, 8), 60)
        finally:
            doc.close()
        if not book.worksheets:
            raise ValueError("No tables were found in this PDF. Scanned pages can't be read this way.")
        out = unique_path(job["out_dir"] / f"{src.stem}.xlsx")
        book.save(str(out))
        return out, f"Done! {len(book.worksheets)} table(s) saved to:\n{out}"

    @staticmethod
    def pdf2ppt(job, report):
        """One slide per page, each page placed as a picture so it looks exactly like the PDF."""
        from io import BytesIO
        from pptx import Presentation
        src = job["files"][0]
        doc = open_pdf(import_pymupdf(), src)
        deck = Presentation()
        try:
            total = doc.page_count
            first = doc[0].rect                         # slides take the first page's shape
            fit = min(1.0, 56 * 72 / max(first.width, first.height))
            grow = max(1.0, 72 / (min(first.width, first.height) * fit))
            deck.slide_width = int(first.width * fit * grow * 12700)
            deck.slide_height = int(first.height * fit * grow * 12700)
            for i, page in enumerate(doc):
                report(i / total, f"Making slide {i + 1} of {total}...")
                picture = BytesIO(page.get_pixmap(dpi=150).tobytes("png"))
                scale = min(deck.slide_width / page.rect.width, deck.slide_height / page.rect.height)
                width, height = int(page.rect.width * scale), int(page.rect.height * scale)
                slide = deck.slides.add_slide(deck.slide_layouts[6])      # blank layout
                slide.shapes.add_picture(picture, (deck.slide_width - width) // 2,
                                         (deck.slide_height - height) // 2, width, height)
        finally:
            doc.close()
        out = unique_path(job["out_dir"] / f"{src.stem}.pptx")
        deck.save(str(out))
        return out, f"Done! {total} slides saved to:\n{out}"

    @staticmethod
    def sign(job, report):
        fitz = import_pymupdf()
        src, opts = job["files"][0], job["opts"]
        out = unique_path(job["out_dir"] / f"{src.stem}_signed.pdf")
        report(None, "Adding your signature...")
        doc = open_pdf(fitz, src)
        try:
            for number, marks in opts["marks"].items():
                page = doc[number]
                wide, tall = page.rect.width, page.rect.height      # as shown on screen
                for x, y, w, h in marks:
                    spot = fitz.Rect(x * wide, y * tall, (x + w) * wide, (y + h) * tall)
                    page.insert_image(spot * page.derotation_matrix, stream=opts["signature"],
                                      rotate=page.rotation)
            doc.save(str(out), garbage=3, deflate=True)
        finally:
            doc.close()
        return out, f"Done! Signed copy saved to:\n{out}"

    @staticmethod
    def pdf2img(job, report):
        fitz = import_pymupdf()
        src, opts = job["files"][0], job["opts"]
        doc = open_pdf(fitz, src)
        try:
            folder = unique_path(job["out_dir"] / f"{src.stem}_images")
            folder.mkdir(parents=True)
            fmt, dpi, total = opts["img_fmt"].lower(), int(opts["dpi"]), doc.page_count
            for i, page in enumerate(doc):
                pix = page.get_pixmap(dpi=dpi)
                pix.save(str(folder / f"{src.stem}_page_{i + 1:03d}.{fmt}"))
                report((i + 1) / total, f"Rendering page {i + 1} of {total}...")
        finally:
            doc.close()
        return folder, f"Done! {total} images saved to:\n{folder}"

    @staticmethod
    def pdf2txt(job, report):
        src = job["files"][0]
        tesseract = find_tesseract()
        if src.suffix.lower() in IMG_EXTS:          # a photo or screenshot: OCR it directly
            if not tesseract:
                raise ValueError("Reading text from images needs Tesseract:\n"
                                 "winget install UB-Mannheim.TesseractOCR")
            report(None, "Reading the image with OCR...")
            text = ocr_image(src, tesseract)
            if not text:
                raise ValueError("No readable text was found in this image.")
            out = unique_path(job["out_dir"] / f"{src.stem}.txt")
            out.write_text(text, encoding="utf-8")
            return out, f"Done! Text read with OCR and saved to:\n{out}"
        fitz = import_pymupdf()
        doc = open_pdf(fitz, src)
        try:
            total, chunks, scanned, skipped = doc.page_count, [], 0, 0
            for i, page in enumerate(doc):
                text = page.get_text()
                if not text.strip():                # no real text: probably a scan
                    if tesseract:
                        report(i / total, f"Scanned page: running OCR on {i + 1} of {total}...")
                        text = ocr_page(page, tesseract)
                        scanned += 1
                    else:
                        skipped += 1
                chunks.append(text)
                report((i + 1) / total, f"Reading page {i + 1} of {total}...")
        finally:
            doc.close()
        text = "\n\n".join(chunks)
        how = ("Install Tesseract to read scanned pages:\n"
               "winget install UB-Mannheim.TesseractOCR")
        if not text.strip():
            if skipped:
                raise ValueError(f"This PDF is scanned images, so it needs OCR. {how}")
            raise ValueError("No readable text was found in this PDF.")
        out = unique_path(job["out_dir"] / f"{src.stem}.txt")
        out.write_text(text, encoding="utf-8")
        note = f"\n{scanned} scanned page(s) read with OCR." if scanned else ""
        if skipped:
            note = f"\n{skipped} page(s) had no text and were skipped. {how}"
        return out, f"Done! Text saved to:\n{out}{note}"

    @staticmethod
    def imgtools(job, report):
        """Resize, change the format and shrink pictures. Uses Qt, so nothing extra to install."""
        src, opts = job["files"][0], job["opts"]
        wanted, from_svg = opts["fmt"], src.suffix.lower() == ".svg"
        if from_svg and wanted == "SVG":
            raise ValueError("This file is already an SVG. Choose PNG, JPG or WEBP to turn it into a picture.")
        if from_svg:
            try:
                from PySide6.QtSvg import QSvgRenderer
            except ImportError:
                raise ValueError("This copy of Qt can't open SVG files (the QtSvg module is missing).") from None
            drawing = QSvgRenderer(str(src))
            if not drawing.isValid() or drawing.defaultSize().isEmpty():
                raise ValueError("This SVG could not be opened, or it has no size.")
            base = drawing.defaultSize()
            grow = max(1.0, 1024 / max(base.width(), base.height()))      # small drawings stay sharp
            image = QImage(max(1, round(base.width() * grow)), max(1, round(base.height() * grow)),
                           QImage.Format.Format_ARGB32)
            image.fill(Qt.GlobalColor.transparent)
            painter = QPainter(image)
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            drawing.render(painter)
            painter.end()
        else:
            reader = QImageReader(str(src))
            reader.setAutoTransform(True)                       # honours the phone's "rotate" flag
            image = reader.read()
            if image.isNull():
                raise ValueError(f"This picture could not be opened. {reader.errorString()}")
        report(None, "Converting...")
        size = opts["size"]
        if size.endswith("%"):
            k = int(size[:-1]) / 100
            image = image.scaled(max(1, int(image.width() * k)), max(1, int(image.height() * k)),
                                 Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        elif size.startswith("Max"):
            limit = int(re.search(r"\d+", size).group())
            if max(image.width(), image.height()) > limit:  # only ever shrink
                image = image.scaled(limit, limit, Qt.AspectRatioMode.KeepAspectRatio,
                                     Qt.TransformationMode.SmoothTransformation)
        names = {".jpg": "jpeg", ".jpeg": "jpeg", ".png": "png", ".bmp": "bmp", ".tif": "tiff", ".tiff": "tiff",
                 ".webp": "webp"}
        if wanted == "SVG":                                 # the picture goes inside an SVG file
            import base64
            out = unique_path(job["out_dir"] / f"{src.stem}.svg")
            w, h = image.width(), image.height()
            data = base64.b64encode(png_bytes(image)).decode("ascii")
            out.write_text(
                f'<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
                f'width="{w}" height="{h}" viewBox="0 0 {w} {h}">\n'
                f'  <image width="{w}" height="{h}" href="data:image/png;base64,{data}" '
                f'xlink:href="data:image/png;base64,{data}"/>\n</svg>\n', encoding="utf-8")
            return out, (f"Done! {fmt_size(src.stat().st_size)} → {fmt_size(out.stat().st_size)}\n{out}\n"
                         "The picture is placed inside the SVG. It is not redrawn as vector shapes.")
        if wanted == "Keep original":
            suffix = ".png" if from_svg else src.suffix.lower()    # an SVG becomes a PNG picture
        else:
            suffix = "." + wanted.lower()
        kind = names[suffix]
        if kind == "jpeg" and image.hasAlphaChannel():      # JPG has no see-through: put it on white
            flat = QImage(image.size(), QImage.Format.Format_RGB32)
            flat.fill(Qt.GlobalColor.white)
            painter = QPainter(flat)
            painter.drawImage(0, 0, image)
            painter.end()
            image = flat
        out = unique_path(job["out_dir"] / f"{src.stem}{'.jpg' if suffix == '.jpeg' else suffix}")
        if not image.save(str(out), kind, opts["quality"] if kind in ("jpeg", "webp") else -1):
            out.unlink(missing_ok=True)
            raise ValueError(f"Could not save as {kind.upper()}. This copy of Qt may not support it.")
        return out, f"Done! {fmt_size(src.stat().st_size)} → {fmt_size(out.stat().st_size)}\n{out}"

    @staticmethod
    def mediaconv(job, report):
        """Audio and video conversion with FFmpeg: to MP3, M4A or MP4, with an optional start and end."""
        src, opts = job["files"][0], job["opts"]
        ffmpeg = find_ffmpeg()
        if not ffmpeg:
            raise ValueError("This needs FFmpeg:\nwinget install Gyan.FFmpeg")
        kind = opts["fmt"]
        if kind == "MP4" and src.suffix.lower() in AUDIO_EXTS:
            raise ValueError("This file has no video, so it can't become an MP4. Choose MP3 or M4A.")
        crf, audio_rate = {"Smaller file": ("28", "128k"), "Balanced": ("23", "160k"),
                           "Best quality": ("18", "192k")}.get(opts.get("quality", "Balanced"), ("23", "160k"))
        codec = {"MP3": ["-vn", "-c:a", "libmp3lame", "-q:a", "2"],
                 "M4A": ["-vn", "-c:a", "aac", "-b:a", "192k"],
                 "MP4": ["-c:v", "libx264", "-preset", "medium", "-crf", crf, "-c:a", "aac", "-b:a", audio_rate,
                         "-movflags", "+faststart"]}[kind]
        start, end = opts["start"], opts["end"]
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        probe = subprocess.run([ffmpeg, "-hide_banner", "-i", str(src)], capture_output=True, text=True,
                               errors="replace", creationflags=flags).stderr
        m = re.search(r"Duration: (\d+):(\d+):(\d+(?:\.\d+)?)", probe)
        length = int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3]) if m else None
        clip = None if end is None else end - (start or 0)
        if clip is None and length is not None:
            clip = length - (start or 0)
        trimmed = start is not None or end is not None
        out = unique_path(job["out_dir"] / f"{src.stem}{'_clip' if trimmed else ''}.{kind.lower()}")
        cmd = [ffmpeg, "-y", "-hide_banner", "-loglevel", "error", "-progress", "pipe:1", "-nostats", "-i", str(src)]
        if start:
            cmd += ["-ss", str(start)]
        if end is not None:
            cmd += ["-t", str(clip)]
        proc = subprocess.Popen(cmd + codec + [str(out)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                text=True, errors="replace", creationflags=flags)
        problems = []
        for line in proc.stdout:
            if job["stop"].is_set():
                proc.terminate()
                proc.wait()
                out.unlink(missing_ok=True)
                raise ValueError("Cancelled.")
            line = line.strip()
            if line.startswith("out_time_ms="):
                try:
                    done = int(line.split("=")[1]) / 1_000_000
                except ValueError:
                    continue
                report(min(0.99, done / clip) if clip else None, f"Converting... {int(done)}s done")
            elif line and "=" not in line.split(" ")[0]:
                problems.append(line)
        if proc.wait() != 0:
            out.unlink(missing_ok=True)
            raise RuntimeError("FFmpeg could not convert this file. " + " ".join(problems[-3:]))
        return out, f"Done! Saved to:\n{out}"

    @staticmethod
    def ocr(job, report):
        """Scanned pages get an invisible text layer, so they can be searched and copied."""
        src = job["files"][0]
        tesseract = find_tesseract()
        if not tesseract:
            raise ValueError("Making a PDF searchable needs Tesseract:\nwinget install UB-Mannheim.TesseractOCR")
        fitz = import_pymupdf()
        doc = open_pdf(fitz, src)
        result, read, parts = fitz.open(), 0, []
        try:
            total = doc.page_count
            with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
                for i, page in enumerate(doc):
                    report(i / total, f"Reading page {i + 1} of {total}...")
                    if page.get_text().strip():                 # already has text: keep the page as it is
                        result.insert_pdf(doc, from_page=i, to_page=i)
                        continue
                    picture = Path(tmp) / f"page{i}.jpg"
                    picture.write_bytes(page.get_pixmap(dpi=300).tobytes("jpg", jpg_quality=80))
                    base = Path(tmp) / f"page{i}"
                    proc = subprocess.run([tesseract, str(picture), str(base), "-l", "eng", "pdf"],
                                          capture_output=True, timeout=300,
                                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                    if proc.returncode != 0 or not base.with_suffix(".pdf").exists():
                        raise RuntimeError("OCR failed. " + proc.stderr.decode("utf-8", "replace").strip())
                    # read it into memory, so Windows has no file left open when the folder is cleared
                    part = fitz.open(stream=base.with_suffix(".pdf").read_bytes(), filetype="pdf")
                    parts.append(part)
                    fresh = result.new_page(width=page.rect.width, height=page.rect.height)
                    fresh.show_pdf_page(fresh.rect, part, 0)    # scaled to the original page size
                    read += 1
            if not read:
                raise ValueError("This PDF already has searchable text, so nothing needed to be changed.")
            out = unique_path(job["out_dir"] / f"{src.stem}_searchable.pdf")
            result.save(str(out), garbage=3, deflate=True)
        finally:
            for part in parts:
                part.close()
            doc.close()
            result.close()
        return out, f"Done! {read} scanned page(s) made searchable:\n{out}"

    @staticmethod
    def office2pdf(job, report):
        src = job["files"][0]
        out = unique_path(job["out_dir"] / f"{src.stem}.pdf")
        soffice = find_soffice()
        if soffice:
            report(None, "Converting with LibreOffice...")
            with tempfile.TemporaryDirectory() as tmp:
                proc = subprocess.run(
                    [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(src)],
                    capture_output=True, text=True, timeout=600,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                produced = Path(tmp) / f"{src.stem}.pdf"
                if not produced.exists():
                    raise RuntimeError("LibreOffice could not convert this file. " + (proc.stderr or "").strip())
                shutil.move(str(produced), str(out))
            return out, f"Done! Saved to:\n{out}"
        if src.suffix.lower() in (".docx", ".doc"):
            try:
                from docx2pdf import convert
            except ImportError:
                raise RuntimeError(NO_OFFICE_MSG) from None
            report(None, "Converting with Microsoft Word...")
            convert(str(src), str(out))
            if not out.exists():
                raise RuntimeError("Microsoft Word could not convert this file.")
            return out, f"Done! Saved to:\n{out}"
        raise RuntimeError(NO_OFFICE_MSG)

    @staticmethod
    def img2pdf(job, report):
        fitz = import_pymupdf()
        files, opts = job["files"], job["opts"]
        out = unique_path(job["out_dir"] / opts["out_name"])
        doc = fitz.open()
        try:
            for i, img_path in enumerate(files):
                try:
                    if opts["page_size"] == "A4":
                        page = doc.new_page(width=595, height=842)
                        margin = 24
                        box = fitz.Rect(margin, margin, 595 - margin, 842 - margin)
                        page.insert_image(box, filename=str(img_path), keep_proportion=True)
                    else:
                        img = fitz.open(str(img_path))
                        pdf_bytes = img.convert_to_pdf()
                        img.close()
                        part = fitz.open("pdf", pdf_bytes)
                        doc.insert_pdf(part)
                        part.close()
                except Exception as exc:           # noqa: BLE001
                    raise ValueError(f"Could not read image '{img_path.name}': {exc}") from None
                report((i + 1) / len(files), f"Adding image {i + 1} of {len(files)}...")
            doc.save(str(out), garbage=3, deflate=True)
        finally:
            doc.close()
        return out, f"Done! {len(files)} images combined into:\n{out}"

    @staticmethod
    def merge(job, report):
        fitz = import_pymupdf()
        files = job["files"]
        out = unique_path(job["out_dir"] / job["opts"]["out_name"])
        merged, pages = fitz.open(), 0
        try:
            for i, pdf in enumerate(files):
                part = open_pdf(fitz, pdf)
                pages += part.page_count
                merged.insert_pdf(part)
                part.close()
                report((i + 1) / len(files), f"Merging file {i + 1} of {len(files)}...")
            merged.save(str(out), garbage=3, deflate=True)
        finally:
            merged.close()
        return out, f"Done! Merged {len(files)} PDFs ({pages} pages) into:\n{out}"

    @staticmethod
    def split(job, report):
        fitz = import_pymupdf()
        src, opts = job["files"][0], job["opts"]
        doc = open_pdf(fitz, src)
        try:
            pages = parse_page_ranges(opts["pages"], doc.page_count)
            if opts["separate"]:
                folder = unique_path(job["out_dir"] / f"{src.stem}_pages")
                folder.mkdir(parents=True)
                for i, p in enumerate(pages):
                    part = fitz.open()
                    part.insert_pdf(doc, from_page=p, to_page=p)
                    part.save(str(folder / f"{src.stem}_page_{p + 1:03d}.pdf"))
                    part.close()
                    report((i + 1) / len(pages), f"Saving page {p + 1}...")
                return folder, f"Done! {len(pages)} single-page PDFs saved to:\n{folder}"
            out = unique_path(job["out_dir"] / f"{src.stem}_extract.pdf")
            part = fitz.open()
            for i, p in enumerate(pages):
                part.insert_pdf(doc, from_page=p, to_page=p)
                report((i + 1) / len(pages), f"Extracting page {p + 1}...")
            part.save(str(out), garbage=3, deflate=True)
            part.close()
            return out, f"Done! {len(pages)} pages saved to:\n{out}"
        finally:
            doc.close()

    @staticmethod
    def watermark(job, report):
        fitz = import_pymupdf()
        src, opts = job["files"][0], job["opts"]
        text, marks = opts["text"], opts.get("marks")
        doc = open_pdf(fitz, src)
        try:
            out = unique_path(job["out_dir"] / f"{src.stem}_stamped.pdf")
            total = doc.page_count
            chosen = stamp_pages(opts["pages_mode"], opts["pages_text"], total) if opts.get("custom") else None
            for i, page in enumerate(doc):
                if page.rotation and hasattr(page, "remove_rotation"):
                    page.remove_rotation()          # so "bottom" and "diagonal" match what you see
                w, h = page.rect.width, page.rect.height
                if opts.get("custom") and (chosen is None or i in chosen):
                    for item in opts["items"]:
                        x, y, bw, bh = item["rect"]
                        page.insert_image(fitz.Rect(x * w, y * h, (x + bw) * w, (y + bh) * h),
                                          stream=item["data"], keep_proportion=True)
                if text:
                    unit = fitz.get_text_length(text, fontname="hebo", fontsize=1)
                    size = min(150, 0.7 * (w * w + h * h) ** 0.5 / max(unit, 0.1))
                    centre = fitz.Point(w / 2, h / 2)
                    page.insert_text(fitz.Point(centre.x - unit * size / 2, centre.y + size * 0.35), text,
                                     fontname="hebo", fontsize=size, color=(0.5, 0.5, 0.5),
                                     fill_opacity=opts["opacity"], morph=(centre, fitz.Matrix(45)))
                if opts.get("logo"):
                    data, ratio = opts["logo"], opts["logo_ratio"]     # ratio = height / width
                    where = opts["logo_pos"]
                    lw = w * opts["logo_width"] * (2.5 if where == "Center" else 1)
                    lw = min(lw, w * 0.9, h * 0.6 / ratio)
                    lh, gap = lw * ratio, 24
                    x = (w - lw) / 2 if where == "Center" else gap if "left" in where else w - lw - gap
                    y = (h - lh) / 2 if where == "Center" else gap if "Top" in where else h - lh - gap
                    page.insert_image(fitz.Rect(x, y, x + lw, y + lh), stream=data, keep_proportion=True)
                if marks:
                    draw_page_marks(fitz, page, i, total, marks)
                report((i + 1) / total, f"Stamping page {i + 1} of {total}...")
            doc.save(str(out), garbage=3, deflate=True)
        finally:
            doc.close()
        return out, f"Done! Saved to:\n{out}"

    @staticmethod
    def organize(job, report):
        """opts["pages"] is the new order: [(original page index, extra rotation), ...]."""
        fitz = import_pymupdf()
        src, pages = job["files"][0], job["opts"]["pages"]
        doc = open_pdf(fitz, src)
        try:
            out = unique_path(job["out_dir"] / f"{src.stem}_organized.pdf")
            new = fitz.open()
            for i, (index, turn) in enumerate(pages):
                new.insert_pdf(doc, from_page=index, to_page=index)
                page = new[-1]
                page.set_rotation((page.rotation + turn) % 360)
                report((i + 1) / len(pages), f"Saving page {i + 1} of {len(pages)}...")
            new.save(str(out), garbage=3, deflate=True)
            new.close()
        finally:
            doc.close()
        return out, f"Done! {len(pages)} pages saved to:\n{out}"

    @staticmethod
    def compress(job, report):
        fitz = import_pymupdf()
        src, level = job["files"][0], job["opts"]["level"]
        out = unique_path(job["out_dir"] / f"{src.stem}_compressed.pdf")
        doc = open_pdf(fitz, src)
        try:
            report(None, "Compressing...")
            if level != "Light" and hasattr(doc, "rewrite_images"):
                dpi, quality = {"Balanced": (150, 70), "Strong": (96, 50)}[level]
                try:
                    doc.rewrite_images(dpi_threshold=dpi + 50, dpi_target=dpi, quality=quality)
                except Exception:                  # noqa: BLE001 - older PyMuPDF: skip image step
                    pass
            doc.save(str(out), garbage=4, deflate=True, deflate_images=True,
                     deflate_fonts=True, clean=True)
        finally:
            doc.close()
        before, after = src.stat().st_size, out.stat().st_size
        if after >= before:
            return out, (f"Saved to:\n{out}\nThis PDF was already well optimized "
                         f"({fmt_size(before)} -> {fmt_size(after)}).")
        return out, (f"Done! {fmt_size(before)} -> {fmt_size(after)} "
                     f"({(1 - after / before) * 100:.0f}% smaller).\nSaved to:\n{out}")

    @staticmethod
    def protect(job, report):
        fitz = import_pymupdf()
        src, pw = job["files"][0], job["opts"]["password"]
        out = unique_path(job["out_dir"] / f"{src.stem}_protected.pdf")
        doc = open_pdf(fitz, src)
        try:
            report(None, "Encrypting...")
            doc.save(str(out), encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=pw, owner_pw=pw)
        finally:
            doc.close()
        return out, f"Done! Password-protected copy saved to:\n{out}"

    @staticmethod
    def unlock(job, report):
        fitz = import_pymupdf()
        src, pw = job["files"][0], job["opts"]["password"]
        out = unique_path(job["out_dir"] / f"{src.stem}_unlocked.pdf")
        doc = fitz.open(str(src))
        try:
            if not doc.needs_pass:
                raise ValueError(f"'{src.name}' isn't password-protected, so there is nothing to unlock. "
                                 "No file was created.")
            if not doc.authenticate(pw):
                raise ValueError("Wrong password.")
            report(None, "Removing password...")
            doc.save(str(out), encryption=fitz.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
        finally:
            doc.close()
        return out, f"Done! Unlocked copy saved to:\n{out}"

PDF_TYPES = [("PDF files", "*.pdf")]
IMG_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff")
IMG_VIEW_EXTS = IMG_EXTS + (".webp", ".svg")              # pictures the app can show
IMG_TOOL_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".svg")
AUDIO_EXTS = (".mp3", ".m4a", ".wav", ".flac", ".ogg", ".aac", ".opus", ".wma")
MEDIA_EXTS = (".mp4", ".mkv", ".mov", ".avi", ".webm", ".flv", ".wmv", ".m4v") + AUDIO_EXTS
OFFICE_EXTS = (".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".odt", ".ods", ".odp", ".rtf", ".txt")


def _types(label, exts):
    return [(label, " ".join(f"*{e}" for e in exts)), ("All files", "*.*")]


TOOLS = [
    dict(key="pdf2word", icon="W", title="PDF → Word", tag="Editable .docx",
         action="Convert to Word", label="PDF FILE", accepts="a PDF file",
         desc="Turn a PDF into an editable Word (.docx) file. Works best with text-based PDFs.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="pdf2xlsx", icon="X", title="PDF → Excel", tag="Tables to .xlsx",
         action="Convert to Excel", label="PDF FILE", accepts="a PDF file",
         desc="Pull the tables out of a PDF into an Excel file, one sheet per table. Not for scanned pages.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="pdf2ppt", icon="P", title="PDF → PPT", tag="Pages to slides",
         action="Convert to PowerPoint", label="PDF FILE", accepts="a PDF file",
         desc="Turn each page into a PowerPoint slide. Pages are pictures, so their text can't be edited.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="pdf2img", icon="▣", title="PDF → Images", tag="One per page",
         action="Export images", label="PDF FILE", accepts="a PDF file",
         desc="Save every page of a PDF as a PNG or JPG image.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="pdf2txt", icon="T", title="Extract Text", tag="PDF or image",
         action="Extract text", label="PDF FILE", accepts="a PDF file",
         desc="Get the text from PDFs, photos or screenshots into a .txt file. Images and scans need Tesseract.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="ocr", icon="S", title="Make Searchable", tag="OCR scanned PDF",
         action="Make searchable", label="PDF FILE", accepts="a PDF file",
         desc="Turn a scanned PDF into one where you can search and copy the text. Needs Tesseract.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="imgtools", icon="I", title="Image Tools", tag="Resize, convert, shrink",
         action="Convert images", label="IMAGES", accepts="image files",
         desc="Make pictures smaller, change their size, or switch between JPG, PNG, WEBP and SVG.",
         exts=IMG_TOOL_EXTS, types=_types("Images", IMG_TOOL_EXTS)),
    dict(key="mediaconv", icon="M", title="Audio & Video", tag="To MP3, cut a clip",
         action="Convert", label="AUDIO OR VIDEO", accepts="audio or video files",
         desc="Turn a video into MP3, convert between formats, or cut out a clip.",
         exts=MEDIA_EXTS, types=_types("Audio and video", MEDIA_EXTS)),
    dict(key="office2pdf", icon="O", title="Office → PDF", tag="Word, Excel, PPT",
         action="Convert to PDF", label="DOCUMENT", accepts="a Word, Excel, PowerPoint or text file",
         desc="Word, Excel, PowerPoint, OpenDocument, RTF or text to PDF. "
              "Needs LibreOffice (free) or Microsoft Word installed.",
         exts=OFFICE_EXTS, types=_types("Office documents", OFFICE_EXTS)),
    dict(key="img2pdf", icon="▤", title="Images → PDF", tag="Combine pictures",
         action="Create PDF", label="IMAGES (in page order)", accepts="image files",
         desc="Combine one or more images into a single PDF.",
         exts=IMG_EXTS, types=_types("Images", IMG_EXTS), multi=True, default_name="images.pdf"),
    dict(key="watermark", icon="◈", title="Watermark & Numbers", tag="Logo, text, page numbers",
         action="Apply to PDF", label="PDF FILE", accepts="a PDF file",
         desc="Stamp your logo or text such as DRAFT on every page, and add page numbers, a header and a footer.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="sign", icon="S", title="Sign PDF", tag="Add signature",
         action="Open signing window", label="PDF FILE", accepts="a PDF file",
         desc="Draw or upload your signature, then click where it goes on the page.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="merge", icon="⊕", title="Merge PDFs", tag="Join into one",
         action="Merge PDFs", label="PDF FILES (in merge order)", accepts="PDF files",
         desc="Join several PDFs into one. Use the arrows to set the order.",
         exts=(".pdf",), types=PDF_TYPES, multi=True, default_name="merged.pdf"),
    dict(key="split", icon="✂", title="Split PDF", tag="Extract pages",
         action="Split PDF", label="PDF FILE", accepts="a PDF file",
         desc="Extract chosen pages into a new PDF, or save each page as its own file.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="organize", icon="▦", title="Organize Pages", tag="Reorder, rotate",
         action="Open page organizer", label="PDF FILE", accepts="a PDF file",
         desc="See every page, then reorder, rotate or delete pages and save a new copy.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="compress", icon="⇊", title="Compress PDF", tag="Make it smaller",
         action="Compress PDF", label="PDF FILE", accepts="a PDF file",
         desc="Make a PDF smaller. Higher levels also shrink embedded images.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="protect", icon="✱", title="Protect PDF", tag="Add a password",
         action="Protect PDF", label="PDF FILE", accepts="a PDF file",
         desc="Add a password (AES-256) so the PDF can't be opened without it.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="unlock", icon="✓", title="Unlock PDF", tag="Remove password",
         action="Unlock PDF", label="PDF FILE", accepts="a PDF file",
         desc="Remove the password from a PDF you have the password for.",
         exts=(".pdf",), types=PDF_TYPES),
]
TOOL_BY_KEY = {t["key"]: t for t in TOOLS}

# which tool to suggest first when a file is dropped on the wrong one
SUGGEST_ORDER = ["office2pdf", "img2pdf", "imgtools", "mediaconv", "compress", "pdf2word", "merge", "watermark",
                 "split", "pdf2txt", "pdf2img", "pdf2xlsx", "pdf2ppt", "protect", "sign"]
KIND_WORDS = {".pdf": "PDF", ".doc": "Word file", ".docx": "Word file", ".xls": "Excel file", ".xlsx": "Excel file",
              ".ppt": "PowerPoint file", ".pptx": "PowerPoint file", ".jpg": "picture", ".jpeg": "picture",
              ".png": "picture", ".webp": "picture", ".gif": "picture", ".bmp": "picture", ".svg": "picture",
              ".mp3": "audio file", ".wav": "audio file", ".m4a": "audio file", ".mp4": "video", ".mkv": "video",
              ".mov": "video", ".avi": "video"}


def friendly_error(exc):
    """Turn a technical error into plain words. Returns (message, fix) where fix is
    'unlock', 'retry', 'folder', 'open' or None: the button to offer."""
    text = (str(exc) or type(exc).__name__).strip()
    low = text.lower()
    if re.search(r"encrypt|decrypt|password|authenticat|needs pass", low):
        return "This PDF is locked with a password, so DocuHalo can't open it yet.", "unlock"
    if isinstance(exc, PermissionError) or re.search(r"permission denied|used by another process|being used", low):
        return ("DocuHalo can't use this file or folder right now. It may be open in another program. "
                "Close it, then try again."), "retry"
    if getattr(exc, "errno", None) == 28 or "no space left" in low:
        return "There isn't enough free space to save the result. Free some space or choose another folder.", "folder"
    if re.search(r"getaddrinfo|timed out|urlopen|network is unreachable|connection (refused|reset|aborted)", low):
        return "There is no internet connection, or it is too slow. Check it, then try again.", "retry"
    if isinstance(exc, (ValueError, RuntimeError)) and not re.search(r"cannot open|failed to open|filedataerror|no objects|broken|damaged|not a pdf|corrupt", low):
        return text, None                           # the app's own message is already in plain words
    if re.search(r"not a pdf|broken|damaged|no objects found|cannot open|failed to open|filedataerror|corrupt|eof", low):
        return ("This file looks damaged, or it isn't a real file of this type. "
                "Try opening it on its own first to check it works."), "open"
    return f"Something went wrong with this file.\nDetails: {text[:300]}", "retry"


def friendly_download_error(text):
    """Plain-words reason for a failed download: 'headline\nadvice', or '' when we don't recognise it."""
    low = text.lower()
    if "facebook" in low and re.search(r"no video found|cannot parse|unable to extract|login|logged.in|cookies", low):
        return ("This Facebook video can't be downloaded.\n"
                "Open the link in a private browser window. If it doesn't play without logging in, "
                "DocuHalo can't get it either.")
    rules = [
        (r"\b403\b|forbidden",
         "The website refused to send this video (error 403).\n"
         "DocuHalo already checked for a newer downloader. If this keeps happening, "
         "the website is blocking this video. Try again later."),
        (r"no video found|there is no video|no video formats",
         "No video was found at this link.\nMake sure the post has a video that anyone can watch without logging in."),
        (r"sign in|log in|login required|private video|members.only|confirm your age|age.restricted",
         "This video needs you to sign in.\nDocuHalo can only download videos that anyone can watch."),
        (r"429|too many requests",
         "The website is busy.\nIt is limiting requests right now. Wait a few minutes, then try again."),
        (r"unsupported url",
         "This link isn't supported.\nMake sure you copied the whole link of one video."),
        (r"video unavailable|has been removed|not available|http error 404|does not exist",
         "This video is not available.\nIt may have been removed or made private."),
        (r"getaddrinfo|timed out|network is unreachable|urlopen|connection (refused|reset|aborted)",
         "No internet connection.\nCheck your connection, then try again."),
        (r"no space left",
         "Not enough free space.\nFree some space or choose another folder."),
    ]
    for pattern, message in rules:
        if re.search(pattern, low):
            return message
    return ""
TOOL_BY_KEY["pdf2txt"].update(exts=(".pdf",) + IMG_EXTS, accepts="a PDF or image",
                              types=_types("PDFs and images", (".pdf",) + IMG_EXTS))
# These convert many files in one go: each file gets its own result.
BATCH_TOOLS = ("watermark", "pdf2word", "pdf2xlsx", "pdf2ppt", "pdf2img", "pdf2txt", "ocr", "office2pdf", "compress",
               "imgtools", "mediaconv")
for _key in BATCH_TOOLS:
    TOOL_BY_KEY[_key].update(multi=True, batch=True,
                             label={"office2pdf": "DOCUMENTS", "pdf2txt": "PDFs OR IMAGES", "imgtools": "IMAGES",
                                    "mediaconv": "AUDIO OR VIDEO"}.get(_key, "PDF FILES"))
TOOL_GROUPS = [("CONVERT FROM PDF", ["pdf2word", "pdf2xlsx", "pdf2ppt", "pdf2img", "pdf2txt", "ocr"]),
               ("CONVERT TO PDF", ["office2pdf", "img2pdf"]),
               ("IMAGES & MEDIA", ["imgtools", "mediaconv"]),
               ("STAMP", ["watermark", "sign"]),
               ("ORGANIZE", ["merge", "split", "compress", "organize"]),
               ("SECURE", ["protect", "unlock"])]

LEVEL_HINTS = {
    "Light": "Lossless cleanup only. Safest, but the smallest savings.",
    "Balanced": "Good quality and noticeably smaller. Best for most files.",
    "Strong": "Smallest size. Images may look a little softer.",
}


def clean_path(text: str) -> str:
    """Accept paths pasted from Explorer's 'Copy as path' (which adds quotes)."""
    return text.strip().strip('"').strip("'").strip()

def fetch_bytes(url: str, timeout: int = 8) -> bytes | None:
    """Download a small file (a thumbnail). Returns None on any failure."""
    try:
        import urllib.request
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:      # noqa: S310
            return resp.read()
    except Exception:                              # noqa: BLE001
        return None


# --------------------------------------------------------------------------- #
# Theme: one palette + one stylesheet. Switching theme swaps both at once.
# --------------------------------------------------------------------------- #
THEMES = {
    "light": dict(bg="#eef3fc", nav="#ffffff", card="#ffffff", input="#f4f7fe", border="#d8e1f3",
                  hover="#eaf1fd", text="#0b1430", muted="#5d6a8a", soft="#e8f0ff",
                  warn_bg="#fff6e0", warn_border="#f0d9a8", ok_bg="#e6f8f0", ok_border="#aee3c8",
                  err_bg="#fdecee", err_border="#f5c2c8"),
    "dark": dict(bg="#070b16", nav="#0b1122", card="#0f172b", input="#0a1020", border="#223052",
                 hover="#16213d", text="#eef4ff", muted="#8fa0c4", soft="#13264a",
                 warn_bg="#2a2314", warn_border="#5a4a1f", ok_bg="#0c2a22", ok_border="#1c5a44",
                 err_bg="#2b131c", err_border="#63273a"),
}
ACCENT, ACCENT_HOVER, GREEN, RED, PINK = "#6366f1", "#4f46e5", "#22a861", "#e5484d", "#db2777"
C = dict(THEMES["dark"])          # the colours in use right now
STYLE = ""                        # the finished stylesheet for those colours

QSS = """
QWidget {{ color: {text}; font-size: 14px; }}
#nav {{ background: {nav}; border-bottom: 1px solid {border}; }}
#brand {{ letter-spacing: 1px; }}
#card {{ background: {card}; border: 1px solid {border}; border-radius: 22px; }}
#panel {{ background: {input}; border: 1px solid {border}; border-radius: 12px; }}
#desc {{ background: {soft}; border-radius: 12px; }}
#toast {{ background: {card}; border: 1px solid {accent2}; border-radius: 16px; }}
#banner {{ background: {warn_bg}; border: 1px solid {warn_border}; border-radius: 12px; }}
#status {{ background: {input}; border: 1px solid {border}; border-radius: 12px; }}
#status[kind="ok"] {{ background: {ok_bg}; border-color: {ok_border}; }}
#status[kind="err"] {{ background: {err_bg}; border-color: {err_border}; }}
#title {{ font-size: 30px; font-weight: bold; }}
#brand {{ font-size: 19px; font-weight: bold; }}
#logo {{ background: {accent}; color: white; border-radius: 10px; font-size: 18px; font-weight: bold; }}
#bold {{ font-weight: bold; font-size: 15px; }}
#muted {{ color: {muted}; }}
#field {{ color: {muted}; font-size: 12px; font-weight: bold; letter-spacing: 0.6px; }}
QLabel[tone="ok"] {{ color: {green}; }}
QLabel[tone="err"] {{ color: {red}; }}
QLineEdit, QComboBox {{ background: {input}; border: 1px solid {border}; border-radius: 12px;
    padding: 0 12px; min-height: 42px; selection-background-color: {accent}; }}
QLineEdit:focus, QComboBox:focus {{ border-color: {accent}; }}
QComboBox:disabled {{ color: {muted}; }}
QComboBox {{ combobox-popup: 0; padding-right: 36px; }}
QComboBox:hover {{ border-color: {accent}; }}
QComboBox::drop-down {{ border: none; background: transparent; width: 36px; }}
QComboBox::down-arrow {{ image: none; width: 0; height: 0; }}
QComboBox QFrame {{ background: transparent; border: none; }}
QComboBox QAbstractItemView {{ background: {card}; border: 1px solid {border}; border-radius: 12px;
    padding: 6px; outline: none; }}
QComboBox QAbstractItemView::item {{ min-height: 34px; padding: 0 10px; border-radius: 8px; color: {text}; }}
QComboBox QAbstractItemView::item:selected {{ background: {accent}; color: white; }}
QPushButton {{ background: transparent; border: 1px solid {border}; border-radius: 12px;
    padding: 0 18px; min-height: 38px; }}
QPushButton:disabled {{ color: {muted}; }}
QPushButton#accent, QPushButton#primary {{ background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 {accent2}, stop:1 {accent}); color: white; border: none; font-weight: bold; }}
QPushButton#primary {{ font-size: 15px; min-width: 220px; min-height: 50px; border-radius: 14px; letter-spacing: 0.4px; }}
QPushButton#primary:disabled {{ background: {border}; color: {muted}; }}
QPushButton#tall {{ min-height: 48px; }}
QPushButton#link {{ border: none; color: {accent}; font-weight: bold; padding: 0 4px; text-align: left; }}
QPushButton#tab {{ border: none; color: {muted}; font-weight: bold; min-height: 38px; min-width: 0; padding: 0 18px; }}
QPushButton#quiet {{ color: {muted}; font-weight: bold; min-height: 34px; padding: 0 16px; }}
QPushButton#quiet:hover {{ color: {text}; border-color: {accent}; }}
QPushButton#tab:hover {{ color: {text}; }}
QPushButton#tab:checked {{ color: {text}; background: {soft}; }}
QPushButton#seg {{ border: none; font-weight: bold; font-size: 13px; min-height: 36px; }}
QPushButton#seg:checked {{ background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 {accent2}, stop:1 {accent}); color: white; }}
QProgressBar {{ background: {border}; border: none; border-radius: 4px; max-height: 8px; min-height: 8px; }}
QProgressBar::chunk {{ background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 {accent2}, stop:1 {accent}); border-radius: 4px; }}
QProgressBar[done="true"]::chunk {{ background: {green}; }}
QListWidget {{ background: {input}; border: 1px solid {border}; border-radius: 12px; outline: none; }}
QListWidget::item {{ padding: 8px; border-radius: 8px; color: {text}; }}
QListWidget::item:selected {{ background: {soft}; border: 2px solid {accent}; }}
QScrollBar:vertical {{ background: transparent; width: 12px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: {border}; border-radius: 4px; min-height: 40px; }}
QScrollBar:horizontal {{ background: transparent; height: 12px; margin: 2px; }}
QScrollBar::handle:horizontal {{ background: {border}; border-radius: 4px; min-width: 40px; }}
QScrollBar::handle:vertical:hover, QScrollBar::handle:horizontal:hover {{ background: {muted}; }}
QSlider::groove:horizontal {{ height: 6px; background: {border}; border-radius: 3px; }}
QSlider::sub-page:horizontal {{ background: {accent}; border-radius: 3px; }}
QSlider::handle:horizontal {{ background: white; border: 2px solid {accent}; width: 14px; height: 14px;
    margin: -6px 0; border-radius: 9px; }}
QToolTip {{ background: {card}; color: {text}; border: 1px solid {border}; padding: 6px 8px; }}
QSlider {{ min-height: 28px; }}
#sect {{ background: {card}; border: 1px solid {border}; border-radius: 16px; }}
#badge {{ background: {soft}; border-radius: 10px; }}
#sectTitle {{ font-size: 15px; font-weight: bold; }}
#hint {{ color: {muted}; font-size: 13px; }}
#rule {{ background: {border}; min-height: 1px; max-height: 1px; border: none; }}
#howto {{ background: {input}; border: 1px solid {border}; border-radius: 16px; }}
#stepnum {{ background: {accent}; color: white; border-radius: 11px; font-weight: bold; font-size: 12px; }}
#pager {{ background: {input}; border: 1px solid {border}; border-radius: 22px; }}
QPushButton#navbtn {{ background: {card}; border: 1px solid {border}; border-radius: 17px; padding: 0;
    min-width: 34px; max-width: 34px; min-height: 34px; max-height: 34px; font-size: 24px; font-weight: bold; padding-bottom: 3px; }}
QPushButton#navbtn:hover {{ border-color: {accent}; color: {accent}; background: {soft}; }}
QPushButton#navbtn:disabled {{ background: transparent; border-color: transparent; color: {border}; }}
#stepper {{ background: {input}; border: 1px solid {border}; border-radius: 12px; }}
#stepper QSpinBox, #stepper QLineEdit {{ background: transparent; border: none; min-height: 0; padding: 0;
    selection-background-color: transparent; selection-color: {text}; }}
QPushButton#step {{ border: none; border-radius: 10px; padding: 0; min-width: 30px; max-width: 30px;
    min-height: 30px; max-height: 30px; font-size: 17px; font-weight: bold; color: {muted}; }}
QPushButton#step:hover {{ background: {soft}; color: {accent}; }}
QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {{ background: none; height: 0; }}
"""


ACCENTS = {"Cyan": "#0e7490", "Indigo": "#6366f1", "Blue": "#2563eb", "Teal": "#0d9488",
           "Green": "#16a34a", "Orange": "#ea580c", "Pink": "#db2777"}


def is_dark(mode: str) -> bool:
    """mode is "light", "dark" or "system" (follow Windows)."""
    if mode != "system":
        return mode == "dark"
    hints = QApplication.instance().styleHints()
    if hasattr(hints, "unsetColorScheme"):
        hints.unsetColorScheme()
    return hasattr(hints, "colorScheme") and hints.colorScheme() == Qt.ColorScheme.Dark


def accent_glow() -> str:
    """The second gradient color: the accent nudged along the colour wheel, so every accent
    (orange, teal, pink...) gets a clean gradient with readable white text, never a muddy one."""
    h, s, l, _a = QColor(ACCENT).getHslF()
    if h < 0:                                       # a grey accent has no hue to shift
        return mix(ACCENT, "#ffffff", 0.25).name()
    return QColor.fromHslF((h - 0.045) % 1.0, s, max(0.40, l - 0.02)).name()


def apply_theme(dark: bool, accent: str, follow_system: bool = False):
    global ACCENT, ACCENT_HOVER, STYLE
    ACCENT = accent
    ACCENT_HOVER = QColor(accent).darker(115).name()
    C.clear()
    C.update(THEMES["dark" if dark else "light"])
    C["soft"] = mix(C["card"], accent, 0.14).name()
    app = QApplication.instance()
    hints = app.styleHints()
    if not follow_system and hasattr(hints, "setColorScheme"):   # Qt 6.8+: Windows title bar too
        wanted = Qt.ColorScheme.Dark if dark else Qt.ColorScheme.Light
        if hints.colorScheme() != wanted:
            hints.setColorScheme(wanted)
    pal = QPalette()
    for role, key in (("Window", "bg"), ("Base", "input"), ("Button", "card"), ("Text", "text"),
                      ("WindowText", "text"), ("ButtonText", "text"), ("PlaceholderText", "muted")):
        pal.setColor(getattr(QPalette.ColorRole, role), QColor(C[key]))
    pal.setColor(QPalette.ColorRole.Highlight, QColor(ACCENT))
    app.setPalette(pal)
    STYLE = QSS.format(accent2=accent_glow(), accent=ACCENT, accent_hover=ACCENT_HOVER, green=GREEN, red=RED, **C)


def mix(a, b, t: float) -> QColor:
    a, b = QColor(a), QColor(b)
    return QColor(*(round(x + (y - x) * t) for x, y in zip(a.getRgb(), b.getRgb())))


def restyle(widget, prop: str, value):
    """Change a property used by the stylesheet and repaint that widget only."""
    widget.setProperty(prop, value)
    widget.style().unpolish(widget)
    widget.style().polish(widget)


# --------------------------------------------------------------------------- #
# Widget helpers
# --------------------------------------------------------------------------- #
def label(text="", name="", wrap=False):
    w = QLabel(text)
    w.setTextFormat(Qt.TextFormat.PlainText)       # file names / video titles are never HTML
    w.setObjectName(name)
    w.setWordWrap(wrap)
    return w


def button(text, slot=None, name="", width=0):
    w = Button(text)
    w.setObjectName(name)
    w.setCursor(Qt.CursorShape.PointingHandCursor)
    w.setAutoDefault(False)
    if width:
        w.setMinimumWidth(width)
    if slot:
        w.clicked.connect(lambda _checked=False: slot())
    return w


def line_edit(placeholder="", password=False):
    w = QLineEdit()
    w.setPlaceholderText(placeholder)
    if password:
        w.setEchoMode(QLineEdit.EchoMode.Password)
    return w


def combo(values):
    w = ComboBox()
    w.addItems(values)
    w.setMinimumWidth(200)
    return w


def boxed(layout_cls, *widgets, spacing=8, name="", margins=(0, 0, 0, 0)):
    """A widget holding `widgets` in a layout. An int in the list adds stretch."""
    frame = QFrame()
    frame.setObjectName(name)
    lay = layout_cls(frame)
    lay.setContentsMargins(*margins)
    lay.setSpacing(spacing)
    for w in widgets:
        lay.addStretch(w) if isinstance(w, int) else lay.addWidget(w)
    return frame


def stacked(title, widget):
    return boxed(QVBoxLayout, label(title, "field"), widget, 1, spacing=6)


def path_block(title, edit, browse):
    row = boxed(QHBoxLayout, edit, button("Browse", browse, width=68), spacing=10)
    return boxed(QVBoxLayout, label(title, "field"), row, spacing=6)


def clear_layout(layout):
    while layout.count():
        item = layout.takeAt(0)
        if item.widget():
            item.widget().hide()
            item.widget().deleteLater()


# Icons drawn on a 24x24 grid: each entry is a list of lines through the given points.
def _page():
    return [[(6, 3), (14, 3), (19, 8), (19, 21), (6, 21), (6, 3)], [(14, 3), (14, 8), (19, 8)]]


ICON_LINES = {
    "sign": [[(3, 16), (7, 9), (9, 10), (7, 16), (11, 12), (12, 15), (15, 13), (17, 15), (21, 13)],
             [(3, 20), (21, 20)]],
    "watermark": [[(12, 3), (18, 11), (19, 15), (17, 19), (12, 21), (7, 19), (5, 15), (6, 11), (12, 3)],
                  [(9, 15), (10, 17), (12, 18)]],
    "organize": [[(4, 4), (10, 4), (10, 10), (4, 10), (4, 4)], [(14, 4), (20, 4), (20, 10), (14, 10), (14, 4)],
                 [(4, 14), (10, 14), (10, 20), (4, 20), (4, 14)], [(14, 14), (20, 14), (20, 20), (14, 20), (14, 14)]],
    "upload": [[(12, 16), (12, 4)], [(7, 9), (12, 4), (17, 9)], [(4, 15), (4, 20), (20, 20), (20, 15)]],
    "pdf2word": _page() + [[(8.5, 12), (10.5, 17.5), (12.5, 13), (14.5, 17.5), (16.5, 12)]],
    "pdf2img": [[(3, 17), (9, 11), (14, 16), (17, 13), (21, 17)]],
    "ocr": _page() + [[(10, 11), (13, 11), (14.5, 13), (13, 15), (10, 15), (8.5, 13), (10, 11)], [(13.5, 15), (16, 18)]],
    "pdf2xlsx": _page() + [[(8, 11), (16, 11), (16, 18), (8, 18), (8, 11)], [(8, 14.5), (16, 14.5)],
                          [(12, 11), (12, 18)]],
    "pdf2ppt": _page() + [[(9, 18), (9, 11), (14, 11), (15.5, 12.5), (14, 14.5), (9, 14.5)]],
    "pdf2txt": _page() + [[(9, 12), (16, 12)], [(9, 15), (16, 15)], [(9, 18), (13, 18)]],
    "office2pdf": _page() + [[(9, 15), (16, 15)], [(13, 12), (16, 15), (13, 18)]],
    "img2pdf": [[(7, 7), (7, 3), (21, 3), (21, 17), (17, 17)], [(4, 19), (8, 14), (11, 17), (13, 15), (16, 18)]],
    "merge": [[(5, 3), (5, 7), (12, 13), (19, 7), (19, 3)], [(12, 13), (12, 21)], [(8, 17), (12, 21), (16, 17)]],
    "split": [[(8.5, 15.5), (19, 4)], [(15.5, 15.5), (5, 4)]],
    "imgtools": [[(4, 5), (20, 5), (20, 19), (4, 19), (4, 5)], [(4, 16), (9, 11), (13, 15), (16, 12), (20, 16)]],
    "mediaconv": [[(8, 5), (8, 19), (19, 12), (8, 5)]],
    "compress": [[(4, 12), (20, 12)], [(12, 2), (12, 8)], [(8.5, 5), (12, 8.5), (15.5, 5)],
                 [(12, 22), (12, 16)], [(8.5, 19), (12, 15.5), (15.5, 19)]],
    "protect": [[(12, 14), (12, 17)]],
    "unlock": [[(12, 14), (12, 17)]],
}


ICON_LINES.update({
    "text": [[(5, 5), (19, 5)], [(12, 5), (12, 19)], [(9, 19), (15, 19)]],
    "hash": [[(9, 4), (7, 20)], [(17, 4), (15, 20)], [(4, 9), (20, 9)], [(3, 15), (19, 15)]],
    "header": [[(4, 4), (20, 4), (20, 20), (4, 20), (4, 4)], [(4, 9), (20, 9)]],
    "move": [[(12, 3), (12, 21)], [(3, 12), (21, 12)], [(9, 6), (12, 3), (15, 6)], [(9, 18), (12, 21), (15, 18)],
             [(6, 9), (3, 12), (6, 15)], [(18, 9), (21, 12), (18, 15)]],
    "bulb": [[(9, 17), (9, 15), (7, 13), (6, 10), (7, 6), (10, 4), (14, 4), (17, 6), (18, 10), (17, 13), (15, 15),
              (15, 17), (9, 17)], [(10, 20.5), (14, 20.5)]],
})


def draw_icon(p, key, rect, color):
    p.save()
    p.translate(rect.x(), rect.y())
    p.scale(rect.width() / 24, rect.height() / 24)
    p.setPen(QPen(color, 1.8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
    p.setBrush(Qt.BrushStyle.NoBrush)
    for line in ICON_LINES.get(key, []):          # an unknown icon draws nothing instead of breaking the button
        for start, end in zip(line, line[1:]):
            p.drawLine(QPointF(*start), QPointF(*end))
    if key == "pdf2img":
        p.drawRoundedRect(QRectF(3, 4, 18, 16), 2.5, 2.5)
        p.drawEllipse(QPointF(8.5, 9), 1.5, 1.5)
    elif key == "img2pdf":
        p.drawRoundedRect(QRectF(3, 7, 14, 14), 2, 2)
    elif key == "split":
        p.drawEllipse(QPointF(6.5, 17.5), 3, 3)
        p.drawEllipse(QPointF(17.5, 17.5), 3, 3)
    elif key in ("protect", "unlock"):
        p.drawRoundedRect(QRectF(5, 10, 14, 11), 2.5, 2.5)
        if key == "protect":                        # closed shackle
            p.drawArc(QRectF(8, 3, 8, 9), 0, 180 * 16)
            p.drawLine(QPointF(8, 7.5), QPointF(8, 10))
            p.drawLine(QPointF(16, 7.5), QPointF(16, 10))
        else:                                       # open shackle
            p.drawArc(QRectF(8, 2, 8, 9), 0, 180 * 16)
            p.drawLine(QPointF(8, 6.5), QPointF(8, 10))
    p.restore()


class DropZone(QAbstractButton):
    """Dashed "drop files here" area. Clicking it opens the file picker."""

    def __init__(self):
        super().__init__()
        self.title, self.over = "", False
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.setFixedHeight(116)
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def set_title(self, title):
        self.title = title
        self.update()

    def set_over(self, over):
        self.over = over
        self.update()

    def paintEvent(self, event):
        hot = self.over or self.underMouse()
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(QPen(QColor(ACCENT if hot else C["border"]), 2, Qt.PenStyle.DashLine))
        p.setBrush(QColor(C["soft"] if hot else C["input"]))
        p.drawRoundedRect(QRectF(self.rect()).adjusted(1, 1, -1, -1), 16, 16)
        mid = self.width() / 2
        halo = QColor(ACCENT)
        halo.setAlpha(60 if hot else 38)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(halo)
        p.drawEllipse(QPointF(mid, 34), 21, 21)
        draw_icon(p, "upload", QRectF(mid - 11, 23, 22, 22), QColor(ACCENT))
        font = p.font()
        font.setPixelSize(15)
        font.setBold(True)
        p.setFont(font)
        p.setPen(QColor(C["text"]))
        p.drawText(QRectF(0, 60, self.width(), 24), Qt.AlignmentFlag.AlignCenter, self.title)
        font.setPixelSize(12)
        font.setBold(False)
        p.setFont(font)
        p.setPen(QColor(C["muted"]))
        p.drawText(QRectF(0, 84, self.width(), 20), Qt.AlignmentFlag.AlignCenter,
                   "or click to browse   ·   Ctrl+V to paste")


# label and colour drawn on the icon of each file type
FILE_KINDS = {
    ".pdf": ("PDF", "#e5484d"),
    ".doc": ("DOC", "#2563eb"), ".docx": ("DOC", "#2563eb"), ".odt": ("DOC", "#2563eb"), ".rtf": ("DOC", "#2563eb"),
    ".xls": ("XLS", "#16a34a"), ".xlsx": ("XLS", "#16a34a"), ".ods": ("XLS", "#16a34a"),
    ".ppt": ("PPT", "#ea580c"), ".pptx": ("PPT", "#ea580c"), ".odp": ("PPT", "#ea580c"),
    ".txt": ("TXT", "#6b7280"),
    **{e: ("VID", "#7c3aed") for e in (".mp4", ".mkv", ".mov", ".avi", ".webm", ".flv", ".wmv", ".m4v")},
    **{e: ("AUD", "#db2777") for e in (".mp3", ".m4a", ".wav", ".flac", ".ogg", ".aac", ".opus", ".wma")},
}


class FileBadge(QAbstractButton):
    """A small picture of the file: the image itself, or an icon for its type. Click to view it."""

    def __init__(self, width=44, height=52):
        super().__init__()
        self.path, self.thumb = Path(), None
        self.siblings: list[Path] = []               # other files to page through
        self.setFixedSize(width, height)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.clicked.connect(lambda _c=False: self._view())

    def _view(self):
        view_file(self.window(), self.path, self.siblings)

    def set_path(self, path: Path):
        self.path, self.thumb = path, None
        self.setToolTip(f"View {path.name}")
        if path.suffix.lower() in IMG_VIEW_EXTS:
            pixmap = QPixmap(str(path))
            if not pixmap.isNull():
                self.thumb = pixmap.scaled(self.width() * 2, self.height() * 2,
                                           Qt.AspectRatioMode.KeepAspectRatio,
                                           Qt.TransformationMode.SmoothTransformation)
        self.update()

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        w, h = self.width(), self.height()
        if self.thumb is not None:
            tw, th = self.thumb.width(), self.thumb.height()
            fit = min(w / max(tw, 1), h / max(th, 1))
            box = QRectF((w - tw * fit) / 2, (h - th * fit) / 2, tw * fit, th * fit)
            p.drawPixmap(box, self.thumb, QRectF(0, 0, tw, th))
            return
        text, color = FILE_KINDS.get(self.path.suffix.lower(), ("FILE", "#6b7280"))
        fold = w * 0.3
        page = QPainterPath()
        page.moveTo(w * 0.12, 1)
        page.lineTo(w * 0.88 - fold, 1)
        page.lineTo(w * 0.88, 1 + fold)
        page.lineTo(w * 0.88, h - 1)
        page.lineTo(w * 0.12, h - 1)
        page.closeSubpath()
        p.setPen(QPen(QColor("#c3c8d4"), 1.2))
        p.setBrush(QColor("#ffffff"))
        p.drawPath(page)
        p.drawLine(QPointF(w * 0.88 - fold, 1), QPointF(w * 0.88 - fold, 1 + fold))
        p.drawLine(QPointF(w * 0.88 - fold, 1 + fold), QPointF(w * 0.88, 1 + fold))
        band = QRectF(0, h * 0.48, w, h * 0.32)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(color))
        p.drawRoundedRect(band, 3, 3)
        font = p.font()
        font.setPixelSize(max(8, round(h * 0.2)))
        font.setBold(True)
        p.setFont(font)
        p.setPen(QColor("white"))
        p.drawText(band, Qt.AlignmentFlag.AlignCenter, text)


def view_file(window, path, siblings=()):
    """Images and PDFs open inside the app; other types need their own program."""
    ext = path.suffix.lower()
    try:
        if ext in IMG_VIEW_EXTS:
            images = [f for f in siblings if f.suffix.lower() in IMG_VIEW_EXTS]
            if path not in images:
                images = [path]
            viewer = ImageViewer(window, images, images.index(path))
        elif ext == ".pdf":
            doc = open_pdf(import_pymupdf(), path)
            pages = [(i, 0) for i in range(doc.page_count)]
            doc.close()
            viewer = PageViewer(window, path, pages, 0)
        else:
            return open_path(str(path))
    except Exception as exc:                    # noqa: BLE001
        return window.toast.popup(False, f"Could not show this file: {exc}")
    viewer.exec()
    viewer.deleteLater()


class Toast(QFrame):
    """Small notification that slides into the bottom-right corner of the window."""

    def __init__(self, window):
        super().__init__(window)
        self.setObjectName("toast")
        self.setFixedWidth(340)
        self.path = ""                               # the finished file, or its folder
        self.title = label("", "bold", wrap=True)
        self.body = label("", "muted", wrap=True)
        self.open_btn = button("Open file", self._open, "accent")
        close = button("Dismiss", self.hide)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.addWidget(self.title)
        lay.addWidget(self.body)
        lay.addWidget(boxed(QHBoxLayout, self.open_btn, close, 1))
        self.anim = QPropertyAnimation(self, b"pos", self)
        self.anim.setDuration(260)
        self.anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self.timer = QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self.hide)
        self.hide()

    def _open(self):
        self.hide()
        if Path(self.path).is_file():
            view_file(self.parentWidget(), Path(self.path))
        else:
            open_path(self.path)

    def _corner(self):
        return QPoint(self.parentWidget().width() - self.width() - 28,
                      self.parentWidget().height() - self.height() - 24)

    def popup(self, ok, body, path="", title=""):
        self.path = path
        self.title.setText(title or ("✓  Done!" if ok else "!  Something went wrong"))
        restyle(self.title, "tone", "ok" if ok else "err")
        self.body.setText(body if len(body) <= 160 else body[:157] + "...")
        self.open_btn.setVisible(bool(path))
        self.open_btn.setText("Open file" if path and Path(path).is_file() else "Open folder")
        self.show()
        self.adjustSize()
        self.raise_()
        end = self._corner()
        self.anim.stop()
        self.anim.setStartValue(end + QPoint(self.width() + 28, 0))
        self.anim.setEndValue(end)
        self.anim.start()
        self.timer.start(6000)

    def reposition(self):
        if self.isVisible():
            self.anim.stop()
            self.move(self._corner())

    def enterEvent(self, event):
        self.timer.stop()                            # stays while the mouse is on it

    def leaveEvent(self, event):
        self.timer.start(3000)


class CheckBox(QCheckBox):
    """Rounded checkbox drawn by us: accent fill and a white tick that draws itself in."""

    def __init__(self, text):
        super().__init__(text)
        self.t = 0.0
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumHeight(28)
        self.anim = QVariantAnimation(self)
        self.anim.setDuration(180)
        self.anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self.anim.valueChanged.connect(self._step)
        self.toggled.connect(self._animate)

    def _animate(self, checked):
        self.anim.stop()
        self.anim.setStartValue(self.t)
        self.anim.setEndValue(1.0 if checked else 0.0)
        self.anim.start()

    def _step(self, v):
        self.t = float(v)
        self.update()

    def sizeHint(self):
        return QSize(self.fontMetrics().horizontalAdvance(self.text()) + 36, 28)

    def hitButton(self, pos):
        return self.rect().contains(pos)

    def paintEvent(self, event):
        t = self.t
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        top = (self.height() - 22) / 2
        edge = ACCENT if self.underMouse() or self.hasFocus() else C["muted"]
        p.setPen(QPen(mix(edge, ACCENT, t), 2))
        p.setBrush(mix(C["input"], ACCENT, t))
        p.drawRoundedRect(QRectF(1, top + 1, 20, 20), 6, 6)
        if t > 0:
            p.setPen(QPen(QColor("white"), 2.4, Qt.PenStyle.SolidLine,
                          Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            a, b, c = QPointF(6, top + 11.5), QPointF(9.5, top + 15), QPointF(16, top + 8)
            first, second = min(1.0, t * 2), max(0.0, t * 2 - 1)
            p.drawLine(a, a + (b - a) * first)
            if second:
                p.drawLine(b, b + (c - b) * second)
        p.setPen(QColor(C["text"]))
        p.drawText(QRectF(32, 0, self.width() - 32, self.height()),
                   Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, self.text())


class ComboBox(QComboBox):
    """Dropdown with a clean chevron and a rounded list that opens just below the box."""

    def __init__(self):
        super().__init__()
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setItemDelegate(QStyledItemDelegate(self))      # lets the stylesheet style each row
        self.setMaxVisibleItems(10)
        popup = self.view().window()
        popup.setWindowFlags(Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint
                             | Qt.WindowType.NoDropShadowWindowHint)
        popup.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)

    def showPopup(self):
        super().showPopup()
        popup = self.view().window()
        below = self.mapToGlobal(QPoint(0, self.height() + 6))
        if below.y() + popup.height() > self.screen().availableGeometry().bottom():
            below = self.mapToGlobal(QPoint(0, -popup.height() - 6))      # no room: open upwards
        popup.move(below)

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(QPen(QColor(C["muted"]), 2, Qt.PenStyle.SolidLine,
                      Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        x, y = self.width() - 20, self.height() / 2
        up = -1 if self.view().isVisible() else 1
        p.drawLine(QPointF(x - 5, y - 2.5 * up), QPointF(x, y + 2.5 * up))
        p.drawLine(QPointF(x, y + 2.5 * up), QPointF(x + 5, y - 2.5 * up))


class Button(QPushButton):
    """Push button with a quick hover fade and a ripple that starts the instant you press."""

    def __init__(self, text):
        super().__init__(text)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)   # reachable with Tab, but a click doesn't leave a ring
        self.glow = 0.0
        self.ripple = 1.0                            # 1 = finished
        self.origin = QPointF()
        self.hover_anim = QVariantAnimation(self)
        self.hover_anim.setDuration(110)
        self.hover_anim.valueChanged.connect(lambda v: self._set("glow", v))
        self.ripple_anim = QVariantAnimation(self)
        self.ripple_anim.setDuration(320)
        self.ripple_anim.setStartValue(0.0)
        self.ripple_anim.setEndValue(1.0)
        self.ripple_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self.ripple_anim.valueChanged.connect(lambda v: self._set("ripple", v))

    def _set(self, name, value):
        setattr(self, name, float(value))
        self.update()

    def _fade(self, target):
        self.hover_anim.stop()
        self.hover_anim.setStartValue(self.glow)
        self.hover_anim.setEndValue(target)
        self.hover_anim.start()

    def enterEvent(self, event):
        super().enterEvent(event)
        self._fade(1.0)

    def leaveEvent(self, event):
        super().leaveEvent(event)
        self._fade(0.0)

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self.origin = event.position()
            self.ripple = 0.0
            self.ripple_anim.stop()
            self.ripple_anim.start()
        super().mousePressEvent(event)

    def paintEvent(self, event):
        super().paintEvent(event)
        filled = self.objectName() in ("accent", "primary") or (self.objectName() == "seg" and self.isChecked())
        if self.hasFocus():                          # keyboard focus ring
            ring = QPainter(self)
            ring.setRenderHint(QPainter.RenderHint.Antialiasing)
            ring.setPen(QPen(QColor(C["text"] if filled else ACCENT), 2))
            ring.setBrush(Qt.BrushStyle.NoBrush)
            ring.drawRoundedRect(QRectF(self.rect()).adjusted(1.5, 1.5, -1.5, -1.5),
                                 min(12, self.height() / 2), min(12, self.height() / 2))
            ring.end()
        if not self.isEnabled() or (self.glow <= 0 and self.ripple >= 1 and not self.isDown()):
            return
        tint = QColor("#ffffff" if filled else C["text"])
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        shape = QPainterPath()
        radius = min(12, self.height() / 2)
        shape.addRoundedRect(QRectF(self.rect()), radius, radius)
        p.setClipPath(shape)
        p.setPen(Qt.PenStyle.NoPen)
        tint.setAlpha(round(24 * self.glow) + (26 if self.isDown() else 0))
        p.fillPath(shape, tint)
        if self.ripple < 1:
            tint.setAlpha(round(60 * (1 - self.ripple)))
            p.setBrush(tint)
            reach = 8 + self.ripple * self.width()
            p.drawEllipse(self.origin, reach, reach)


class Segmented(QFrame):
    changed = Signal(str)

    def __init__(self, values):
        super().__init__()
        self.setObjectName("panel")
        self.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Fixed)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(3, 3, 3, 3)
        lay.setSpacing(3)
        self.group = QButtonGroup(self)
        for i, value in enumerate(values):
            b = button(value, name="seg")
            b.setCheckable(True)
            b.setChecked(i == 0)
            self.group.addButton(b)
            lay.addWidget(b)
        self.group.buttonClicked.connect(lambda b: self.changed.emit(b.text()))

    def value(self):
        return self.group.checkedButton().text()

    def set_value(self, value):
        for b in self.group.buttons():
            b.setChecked(b.text() == value)

    # The same names a drop-down has, so a Segmented can stand in for a combo box.
    @property
    def currentTextChanged(self):
        return self.changed

    def currentText(self):
        return self.value()

    def setCurrentText(self, value):
        self.set_value(value)

    def setCurrentIndex(self, index):
        self.group.buttons()[index].setChecked(True)


class BadgeIcon(QWidget):
    """A soft rounded square with one of our line icons inside."""

    def __init__(self, key, size=36):
        super().__init__()
        self.key = key
        self.setFixedSize(size, size)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(C["soft"]))
        p.drawRoundedRect(self.rect(), 11, 11)
        draw_icon(p, self.key, QRectF(self.rect()).adjusted(8, 8, -8, -8), QColor(ACCENT))


class PositionPicker(QWidget):
    """A tiny page with dots. Click the dot where the logo or number should go."""
    changed = Signal(str)
    SPOTS = {"Top left": (0, 0), "Top center": (0.5, 0), "Top right": (1, 0), "Center": (0.5, 0.5),
             "Bottom left": (0, 1), "Bottom center": (0.5, 1), "Bottom right": (1, 1)}
    PAGE_H = 124

    def __init__(self, choices):
        super().__init__()
        self.choices, self.index, self.hover = list(choices), 0, -1
        self.setFixedSize(104, self.PAGE_H + 24)
        self.setMouseTracking(True)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)

    @property
    def currentTextChanged(self):
        return self.changed

    def currentText(self):
        return self.choices[self.index]

    def currentIndex(self):
        return self.index

    def setCurrentIndex(self, index):
        if 0 <= index < len(self.choices) and index != self.index:
            self.index = index
            self.update()
            self.changed.emit(self.currentText())

    def setCurrentText(self, text):
        if text in self.choices:
            self.setCurrentIndex(self.choices.index(text))

    def _page(self):
        return QRectF(1, 1, self.width() - 2, self.PAGE_H - 2)

    def _spot(self, name):
        fx, fy = self.SPOTS[name]
        area = self._page().adjusted(15, 15, -15, -15)
        return QPointF(area.left() + fx * area.width(), area.top() + fy * area.height())

    def _nearest(self, pos):
        best, where = 22.0, -1
        for i, name in enumerate(self.choices):
            d = (self._spot(name) - pos).manhattanLength()
            if d < best:
                best, where = d, i
        return where

    def mouseMoveEvent(self, event):
        hover = self._nearest(event.position())
        if hover != self.hover:
            self.hover = hover
            self.setToolTip(self.choices[hover] if hover >= 0 else "")
            self.update()

    def leaveEvent(self, event):
        self.hover = -1
        self.update()

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton and self.isEnabled():
            hit = self._nearest(event.position())
            if hit >= 0:
                self.setCurrentIndex(hit)

    def keyPressEvent(self, event):
        step = {Qt.Key.Key_Left: -1, Qt.Key.Key_Up: -1, Qt.Key.Key_Right: 1, Qt.Key.Key_Down: 1}.get(event.key())
        if step:
            self.setCurrentIndex((self.index + step) % len(self.choices))
        else:
            super().keyPressEvent(event)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setOpacity(1.0 if self.isEnabled() else 0.4)
        page = self._page()
        p.setPen(QPen(QColor(C["border"]), 1.5))
        p.setBrush(QColor(C["input"]))
        p.drawRoundedRect(page, 10, 10)
        p.setPen(QPen(QColor(C["border"]), 3, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        for fy, fw in ((0.30, 0.62), (0.38, 0.5), (0.62, 0.56), (0.70, 0.4)):      # pretend text lines
            y, x = page.top() + page.height() * fy, page.left() + page.width() * 0.2
            p.drawLine(QPointF(x, y), QPointF(x + page.width() * fw, y))
        for i, name in enumerate(self.choices):
            c = self._spot(name)
            if i == self.index:
                glow = QColor(ACCENT)
                glow.setAlpha(55)
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(glow)
                p.drawEllipse(c, 13, 13)
                p.setBrush(QColor(ACCENT))
                p.drawEllipse(c, 8, 8)
                p.setBrush(QColor("white"))
                p.drawEllipse(c, 3, 3)
            else:
                hot = i == self.hover and self.isEnabled()
                p.setPen(QPen(QColor(ACCENT if hot else C["muted"]), 1.6))
                p.setBrush(QColor(C["card"]))
                p.drawEllipse(c, 6, 6)
        p.setOpacity(1.0 if self.isEnabled() else 0.4)
        p.setPen(QColor(C["muted"]))
        p.drawText(QRectF(0, self.PAGE_H + 2, self.width(), 20), Qt.AlignmentFlag.AlignCenter, self.currentText())


class Stepper(QFrame):
    """A number box with round - and + buttons (replaces the tiny default spin box)."""

    def __init__(self, low, high, value=1):
        super().__init__()
        from PySide6.QtWidgets import QSpinBox
        self.setObjectName("stepper")
        self.setFixedHeight(44)
        self.spin = QSpinBox()
        self.spin.setRange(low, high)
        self.spin.setValue(value)
        self.spin.setButtonSymbols(QSpinBox.ButtonSymbols.NoButtons)
        self.spin.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.spin.setFixedWidth(56)
        self.spin.setFocusPolicy(Qt.FocusPolicy.ClickFocus)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 0, 6, 0)
        lay.setSpacing(2)
        lay.addWidget(button("\u2212", lambda: self._step(-1), "step"))
        lay.addWidget(self.spin)
        lay.addWidget(button("+", lambda: self._step(1), "step"))

    def _step(self, n):
        self.spin.stepBy(n)
        self.spin.lineEdit().deselect()             # stepping must not leave the number highlighted

    def value(self):
        return self.spin.value()

    def setValue(self, value):
        self.spin.setValue(value)


def nav_button(glyph, tip, slot):
    """Round arrow button for stepping through pages."""
    b = button(glyph, slot, "navbtn")
    b.setToolTip(tip)
    return b


def pager(prev, count, nxt):
    """One pill that holds  (<)  Page 3 of 12  (>)."""
    count.setAlignment(Qt.AlignmentFlag.AlignCenter)
    count.setMinimumWidth(120)
    return boxed(QHBoxLayout, prev, count, nxt, name="pager", spacing=4, margins=(5, 4, 5, 4))


def section(icon, title, hint, *widgets, right=None):
    """A bordered card: round icon, a title, one line of help, then the controls."""
    hint_label = hint if isinstance(hint, QLabel) else label(hint, "hint", wrap=True)
    if isinstance(hint, QLabel):
        hint_label.setObjectName("hint")
        hint_label.setWordWrap(True)
    head = boxed(QHBoxLayout, BadgeIcon(icon), boxed(QVBoxLayout, label(title, "sectTitle"), hint_label, spacing=1),
                 *([1, right] if right else []), spacing=12)
    head.layout().setStretch(1, 1)
    return boxed(QVBoxLayout, head, *widgets, name="sect", spacing=14, margins=(18, 16, 18, 18))


def rule():
    line = QFrame()
    line.setObjectName("rule")
    return line


class Tile(QAbstractButton):
    """Tool card. Colours are read while painting, so a theme change can never leave it stale."""

    def __init__(self, icon, title, tag):
        super().__init__()
        self.icon_key, self.title, self.tag = icon, title, tag
        self.hover_t = self.active_t = 0.0
        self.setFixedHeight(54)
        self.setMinimumWidth(112)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.hover_anim = self._animation("hover_t")
        self.active_anim = self._animation("active_t")

    def _animation(self, attr):
        anim = QVariantAnimation(self)
        anim.setDuration(100)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        def step(v):
            setattr(self, attr, float(v))
            self.update()
        anim.valueChanged.connect(step)
        return anim

    def _go(self, anim, start, end):
        anim.stop()
        anim.setStartValue(start)
        anim.setEndValue(end)
        anim.start()

    def enterEvent(self, event):
        self._go(self.hover_anim, self.hover_t, 1.0)

    def leaveEvent(self, event):
        self._go(self.hover_anim, self.hover_t, 0.0)

    def mousePressEvent(self, event):
        super().mousePressEvent(event)
        self.update()                               # shrink right away

    def set_active(self, active):
        self._go(self.active_anim, self.active_t, 1.0 if active else 0.0)

    def paintEvent(self, event):
        h, a = self.hover_t, self.active_t
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        if self.isDown():                            # pressed: shrink a little
            p.translate(self.width() / 2, self.height() / 2)
            p.scale(0.965, 0.95)
            p.translate(-self.width() / 2, -self.height() / 2)
        shape = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        glow = accent_glow()
        base = mix(C["card"], C["hover"], h)
        fill = QLinearGradient(shape.topLeft(), shape.bottomRight())
        fill.setColorAt(0.0, mix(base, glow, a))
        fill.setColorAt(1.0, mix(base, ACCENT, a))
        if h > 0:                                    # halo around the edge
            halo = QColor(glow)
            halo.setAlpha(round(70 * h))
            p.setPen(QPen(halo, 3))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRoundedRect(shape, 14, 14)
        p.setPen(QPen(mix(mix(C["border"], glow, h), glow, a), 1))
        p.setBrush(fill)
        p.drawRoundedRect(shape, 14, 14)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(mix(C["soft"], mix(ACCENT, "#ffffff", 0.2), a))
        p.drawEllipse(QRectF(9, 12, 30, 30))

        font = p.font()

        def text(rect, value, color, size, bold=False):
            font.setPixelSize(size)
            font.setBold(bold)
            while font.pixelSize() > 9 and QFontMetrics(font).horizontalAdvance(value) > rect.width():
                font.setPixelSize(font.pixelSize() - 1)
            p.setFont(font)
            p.setPen(color)
            p.drawText(rect, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, value)

        draw_icon(p, self.icon_key, QRectF(14 - h, 17 - h, 20 + 2 * h, 20 + 2 * h), mix(ACCENT, "#ffffff", a))
        wide = self.width() - 48
        text(QRectF(44, 10, wide, 18), self.title, mix(C["text"], "#ffffff", a), 12, True)
        text(QRectF(44, 29, wide, 16), self.tag, mix(C["muted"], "#e3e5ff", a), 10)


class Fader(QWidget):
    """A picture of the old theme laid over the window, faded out to reveal the new one."""

    def __init__(self, window, done):
        super().__init__(window)
        self.pixmap, self.opacity = window.grab(), 1.0
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.setGeometry(window.rect())
        self.anim = QVariantAnimation(self)
        self.anim.setStartValue(1.0)
        self.anim.setEndValue(0.0)
        self.anim.setDuration(160)
        self.anim.setEasingCurve(QEasingCurve.Type.InOutQuad)
        self.anim.valueChanged.connect(self._step)
        self.anim.finished.connect(self.deleteLater)
        self.anim.finished.connect(done)
        self.show()
        self.raise_()

    def _step(self, v):
        self.opacity = float(v)
        self.update()

    def paintEvent(self, event):
        p = QPainter(self)
        p.setOpacity(self.opacity)
        p.drawPixmap(0, 0, self.pixmap)


class SmoothScroll(QScrollArea):
    """Mouse wheel glides instead of jumping. Touchpads keep their native scrolling."""

    def __init__(self):
        super().__init__()
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self.anim = QPropertyAnimation(self.verticalScrollBar(), b"value", self)
        self.anim.setDuration(220)
        self.anim.setEasingCurve(QEasingCurve.Type.OutCubic)

    def wheelEvent(self, event):
        if not event.pixelDelta().isNull() or not event.angleDelta().y():
            return super().wheelEvent(event)
        bar = self.verticalScrollBar()
        running = self.anim.state() == QAbstractAnimation.State.Running
        start = self.anim.endValue() if running else bar.value()
        goal = start - round(event.angleDelta().y() / 120 * 100)
        self.anim.stop()
        self.anim.setStartValue(bar.value())
        self.anim.setEndValue(max(bar.minimum(), min(bar.maximum(), goal)))
        self.anim.start()
        event.accept()


# --------------------------------------------------------------------------- #
# Base page
# --------------------------------------------------------------------------- #
class BasePage(SmoothScroll):
    KIND = ""
    MAX_W = CONTENT_W                               # pages can widen or narrow their column
    posted = Signal(object, object)                 # worker threads -> UI thread

    def __init__(self, app, title, subtitle):
        super().__init__()
        self.app = app
        self.result_dir = self.result_path = self._primary_text = ""
        self.cancel_btn = None
        self.busy = False
        self.posted.connect(self._run_posted)

        body = QWidget()
        outer = QHBoxLayout(body)
        self.outer = outer
        outer.setContentsMargins(20, 16, 20, 20)
        column = QWidget()
        self.column = column
        column.setMaximumWidth(self.MAX_W)
        col = QVBoxLayout(column)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(0)
        outer.addStretch(1)
        outer.addWidget(column, 100)
        outer.addStretch(1)

        self.title_label = label(title, "title")
        self.subtitle_label = label(subtitle, "muted", wrap=True)
        self.subtitle_label.setVisible(bool(subtitle))
        col.addWidget(self.title_label)
        col.addWidget(self.subtitle_label)
        col.addSpacing(14)
        self.top = QVBoxLayout()
        col.addLayout(self.top)
        card = QFrame()
        card.setObjectName("card")
        self.inner = QVBoxLayout(card)
        self.inner.setContentsMargins(24, 18, 24, 18)
        self.inner.setSpacing(12)
        col.addWidget(card)
        col.addStretch(1)

        self.setWidget(body)
        self.viewport().setAutoFillBackground(False)
        body.setAutoFillBackground(False)

    def ui(self, fn, *args):
        self.posted.emit(fn, args)

    @Slot(object, object)
    def _run_posted(self, fn, args):
        fn(*args)

    # -- footer: action button(s), progress bar, status message --
    def build_footer(self, primary_text, primary_cmd, cancel_cmd=None):
        self._primary_text = primary_text
        self.primary_btn = button(primary_text, primary_cmd, "primary")
        self.openfile_btn = button("Open file", lambda: open_path(self.result_path), "tall")
        self.open_btn = button("Open folder", lambda: open_path(self.result_dir), "tall")
        self.print_btn = button("Print", self._print_result, "tall")    # only for finished PDFs
        self.print_btn.hide()
        self.again_btn = button("Do another", self._do_another, "tall")
        self.fix_btn = button("Try again", self._do_fix, "accent")
        self._fix_kind = None
        widgets = [self.primary_btn]
        if cancel_cmd:
            self.cancel_btn = button("Cancel", cancel_cmd, "tall")
            widgets.append(self.cancel_btn)
        self.inner.addWidget(boxed(QHBoxLayout, *widgets, self.fix_btn, self.openfile_btn, self.print_btn, self.open_btn, self.again_btn, 1,
                                   spacing=10))
        self.need_label = label("", "muted", wrap=True)     # says what's still missing
        self.need_label.hide()
        self.inner.addWidget(self.need_label)

        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.bar_anim = QPropertyAnimation(self.progress, b"value", self)
        self.bar_anim.setDuration(220)
        self.inner.addWidget(self.progress)

        self.status_icon = label("", "bold")
        self.status_label = label("", wrap=True)
        self.status_box = boxed(QHBoxLayout, self.status_icon, self.status_label,
                                name="status", spacing=10, margins=(14, 12, 14, 12))
        self.status_box.layout().setStretch(1, 1)
        self.inner.addWidget(self.status_box)
        self.install_btn = button("Install LibreOffice", self._install_libreoffice, "accent")
        self.install_btn.hide()                     # shown only when Office -> PDF has no converter
        self.inner.addWidget(boxed(QHBoxLayout, self.install_btn, 1))
        self.reset_footer()

    def missing_input(self) -> str:
        """What the user still has to do before the main button works ('' = ready)."""
        return ""

    def refresh_ready(self):
        need = self.missing_input()
        self.need_label.setText(f"⚠  {need}" if need else "")
        self.need_label.setVisible(bool(need))
        if not self.busy:                           # a running job keeps the button off
            self.primary_btn.setEnabled(not need)

    def reset_footer(self):
        for w in (self.progress, self.status_box, self.open_btn, self.openfile_btn, self.cancel_btn,
                  getattr(self, "install_btn", None), getattr(self, "print_btn", None),
                  getattr(self, "again_btn", None), getattr(self, "fix_btn", None)):
            if w:
                w.hide()

    def set_primary_text(self, text):
        self._primary_text = text
        if not self.busy:
            self.primary_btn.setText(text)

    def set_status(self, text, kind=""):
        icon, color = {"ok": ("✓", GREEN), "err": ("!", RED)}.get(kind, ("●", ACCENT))
        self.status_icon.setText(icon)
        self.status_icon.setStyleSheet(f"color: {color};")
        self.status_label.setText(text)
        restyle(self.status_box, "kind", kind)
        self.status_box.show()

    def begin_busy(self, text):
        self.busy = True
        self.primary_btn.setEnabled(False)
        self.primary_btn.setText("Working...")
        self.open_btn.hide()
        self.openfile_btn.hide()
        self.print_btn.hide()
        self.install_btn.hide()
        if self.cancel_btn:
            self.cancel_btn.show()
        restyle(self.progress, "done", False)
        self.bar_anim.stop()
        self.progress.setRange(0, 0)               # range 0-0 = animated "busy" bar
        self.progress.show()
        self.set_status(text)

    def apply_progress(self, fraction, text):
        """fraction None = unknown (animate), otherwise 0..1."""
        if fraction is None:
            self.progress.setRange(0, 0)
        else:
            self._set_bar(fraction)
        if text:
            self.set_status(text)

    def _set_bar(self, fraction):
        self.bar_anim.stop()
        if self.progress.maximum() == 0:
            self.progress.setRange(0, 1000)
            self.progress.setValue(0)
        self.bar_anim.setStartValue(self.progress.value())
        self.bar_anim.setEndValue(round(max(0.0, min(1.0, fraction)) * 1000))
        self.bar_anim.start()

    FIX_TEXT = {"unlock": "Unlock this PDF", "retry": "Try again", "folder": "Choose another folder",
                "open": "Open the file"}

    def _do_another(self):
        """After a finished job: clear the page so the next one starts fresh."""
        self.reset_footer()
        self.clear_inputs()
        self.refresh_ready()

    def clear_inputs(self):
        pass

    def _do_fix(self):
        kind, self._fix_kind = self._fix_kind, None
        self.fix_btn.hide()
        inputs = getattr(self, "_last_inputs", [])
        if kind == "retry":
            self._start()
        elif kind == "folder":
            self.browse_folder(self.out_edit)
            self.set_status("Now click the button again to save there.")
        elif kind == "open" and inputs:
            open_path(str(inputs[0]))
        elif kind == "unlock" and inputs:
            self.select_tool("unlock")
            self._take_files([Path(p) for p in inputs][:1])
            self.set_status("Type the PDF's password below, then click Unlock PDF.")

    @staticmethod
    def _size_line(result):
        """'1.8 MB' for a file, '12 files, 4.1 MB' for a folder of results."""
        try:
            if result.is_dir():
                n = sum(1 for f in result.iterdir() if f.is_file())
                return f"{n} file{'s' if n != 1 else ''}, {fmt_size(result_size(result))}"
            return fmt_size(result.stat().st_size)
        except OSError:
            return ""

    def finish(self, ok, message, result=None, title="", fix=None):
        if ok and result is not None and not re.search(r"\b(KB|MB|GB|bytes)\b", message):
            size = self._size_line(Path(result))
            if size:
                message += f"\nSize: {size}"
        self.busy = False
        self.primary_btn.setText(self._primary_text)
        self.refresh_ready()
        if self.cancel_btn:
            self.cancel_btn.hide()
        if ok:
            restyle(self.progress, "done", True)
            self._set_bar(1)
        else:
            self.progress.hide()
        self.set_status(message, "ok" if ok else "err")
        self._fix_kind = None if ok else fix
        self.fix_btn.setVisible(bool(fix) and not ok)
        if fix and not ok:
            self.fix_btn.setText(self.FIX_TEXT[fix])
        self.again_btn.setVisible(ok)
        self.install_btn.setVisible(not ok and "No Office converter found" in message and not find_soffice())
        self.app.toast.popup(ok, (title or "Finished") if ok else message,
                             str(result) if ok and result is not None else "")
        if ok and result is not None:
            folder = result if result.is_dir() else result.parent
            self.result_dir, self.result_path = str(folder), str(result)
            self.open_btn.show()
            self.openfile_btn.setVisible(result.is_file())
            self.print_btn.setVisible(result.is_file() and result.suffix.lower() == ".pdf")
            self.app.record(self.KIND, title, folder, result)

    def _print_result(self):
        path = Path(self.result_path)
        try:
            print_pdf(self.window(), path)
        except Exception as exc:                    # noqa: BLE001
            self.set_status(f"Could not open the print window ({exc}). The PDF was opened instead: "
                            "press Ctrl+P there to print.", "err")
            open_path(str(path))

    # -- one-click LibreOffice install (Office -> PDF needs it) --
    def _install_libreoffice(self):
        self.install_btn.setEnabled(False)
        self.install_btn.setText("Installing...")
        self.primary_btn.setEnabled(False)
        self.set_status("Installing LibreOffice. Windows may ask for permission: please click Yes. "
                        "This can take a few minutes...")
        threading.Thread(target=self._install_worker, daemon=True).start()

    def _install_worker(self):
        error = winget_install("TheDocumentFoundation.LibreOffice")
        if find_soffice():
            error = ""                              # winget may report an error even though it worked
        self.ui(self._install_done, not error, error)

    def _install_done(self, ok, error):
        self.install_btn.setEnabled(True)
        self.install_btn.setText("Install LibreOffice")
        self.refresh_ready()
        if ok:
            self.install_btn.hide()
            self.set_status("LibreOffice is installed. Click Convert to try again.", "ok")
            self.app.toast.popup(True, "LibreOffice is installed.")
        else:
            self.set_status("LibreOffice could not be installed automatically.\n"
                            f"{error}\nThe download page has been opened: install it, then try again.", "err")
            import webbrowser
            webbrowser.open("https://www.libreoffice.org/download/download-libreoffice/")

    # -- tools that set themselves up the first time they are needed --
    TOOLS_SETUP = {"ffmpeg": ("FFmpeg", lambda: ffmpeg_available()),
                   "tesseract": ("Tesseract (text reader)", lambda: bool(find_tesseract()))}

    def ensure_tool(self, name, then, required=True):
        """Run then() now if the tool is there, else set it up first and then run it. No clicks needed."""
        title, present = self.TOOLS_SETUP[name]
        if present():
            return then()
        self._setup_then, self._setup_required = then, required
        if name == "ffmpeg":
            self.begin_busy("One-time setup: getting the audio & video converter (about 110 MB). "
                            "DocuHalo keeps it, so this happens only once.")
        else:
            self.begin_busy("Setting up Tesseract for the first time. Windows may ask for permission: "
                            "please click Yes. This takes a minute or two...")
        if self.cancel_btn:
            self.cancel_btn.hide()
        threading.Thread(target=self._setup_worker, args=(name,), daemon=True).start()

    def _setup_worker(self, name):
        error = ""
        try:
            if name == "ffmpeg":
                download_ffmpeg(lambda fraction, text: self.ui(self.apply_progress, fraction, text))
            else:
                error = winget_install("UB-Mannheim.TesseractOCR")
                if find_tesseract():
                    error = ""
            if not error and not self.TOOLS_SETUP[name][1]():
                error = "The setup did not finish."
        except Exception as exc:                    # noqa: BLE001
            error = str(exc) or type(exc).__name__
        self.ui(self._setup_done, name, error)

    def _setup_done(self, name, error):
        self.busy = False
        self.progress.hide()
        self.primary_btn.setText(self._primary_text)
        self.refresh_ready()
        then, required = self._setup_then, self._setup_required
        if not error:
            return then()                           # carry on with what the person asked for
        if not required:
            return then()                           # e.g. video download: works without, just lower quality
        title = self.TOOLS_SETUP[name][0]
        if name == "ffmpeg":
            self.finish(False, "The audio & video converter could not be downloaded. "
                               f"Check your internet connection and try again.\n{error}")
        else:
            self.finish(False, f"{title} could not be set up automatically.\n{error}\n"
                               "The download page has been opened: install it, then try again.")
            import webbrowser
            webbrowser.open("https://github.com/UB-Mannheim/tesseract/wiki")

    def browse_folder(self, edit):
        path = QFileDialog.getExistingDirectory(self, "Select output folder", edit.text())
        if path:
            edit.setText(str(Path(path)))


# --------------------------------------------------------------------------- #
# Page 1: Documents
# --------------------------------------------------------------------------- #
def load_logo(path, opacity):
    """Read a picture and return (PNG bytes, height/width), faded to `opacity`. None if unreadable."""
    image = QImage(path)
    if image.isNull():
        return None
    if max(image.width(), image.height()) > 1200:    # keeps the PDF small
        image = image.scaled(1200, 1200, Qt.AspectRatioMode.KeepAspectRatio,
                             Qt.TransformationMode.SmoothTransformation)
    faded = QImage(image.size(), QImage.Format.Format_ARGB32)
    faded.fill(Qt.GlobalColor.transparent)
    painter = QPainter(faded)
    painter.setOpacity(opacity)
    painter.drawImage(0, 0, image)
    painter.end()
    buffer = QBuffer()
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    faded.save(buffer, "PNG")
    return bytes(buffer.data()), faded.height() / faded.width()


STAMP_COLORS = {"Gray": "#808080", "Black": "#000000", "Red": "#d32f2f", "Blue": "#1d4ed8"}
STAMP_ANGLES = {"Diagonal": 45, "Straight": 0}
STAMP_PUT_ON = ["All pages", "First page", "Last page", "Pages..."]


def png_bytes(image):
    buffer = QBuffer()
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(buffer, "PNG")
    return bytes(buffer.data())


def faded(image, opacity):
    """A copy of the picture at the given opacity (0 to 1)."""
    out = QImage(image.size(), QImage.Format.Format_ARGB32)
    out.fill(Qt.GlobalColor.transparent)
    p = QPainter(out)
    p.setOpacity(opacity)
    p.drawImage(0, 0, image)
    p.end()
    return out


def text_image(text, color, angle):
    """The words as a picture in solid ink, tilted `angle` degrees upward and trimmed to fit."""
    def outline(size):
        font = QFont("Arial")
        font.setBold(True)
        font.setPixelSize(size)
        path = QPainterPath()
        path.addText(0, 0, font, text)
        return path
    size = 220
    path = outline(size)
    if path.boundingRect().width() > 3000:               # very long text: keep the picture a sane size
        path = outline(max(20, int(size * 3000 / path.boundingRect().width())))
    box = path.boundingRect()
    turn = QTransform()
    turn.rotate(-angle)
    turn.translate(-box.center().x(), -box.center().y())
    path = turn.map(path)
    box = path.boundingRect()
    pad = 6
    image = QImage(int(box.width()) + 2 * pad, int(box.height()) + 2 * pad, QImage.Format.Format_ARGB32)
    image.fill(Qt.GlobalColor.transparent)
    p = QPainter(image)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.translate(pad - box.left(), pad - box.top())
    p.fillPath(path, QColor(color))
    p.end()
    return image


def stamp_pages(mode, text, total):
    """Which pages (zero-based) a hand-placed stamp goes on. None means every page."""
    if mode == "First page":
        return {0}
    if mode == "Last page":
        return {total - 1}
    if mode == "Pages...":
        if not text.strip():
            raise ValueError("Type the pages first, for example 2-5, 8.")
        return set(parse_page_ranges(text, total))
    return None


def file_filter(tool):
    return ";;".join(f"{name} ({pattern})" for name, pattern in tool["types"])


class Dialog(QDialog):
    """All pop-up windows start from this, so they share the app's buttons, scroll bars and colours."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setStyleSheet(STYLE)
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)


class PageViewer(Dialog):
    """One page at a time, large enough to read. Shows the organizer's order and rotation."""

    def __init__(self, parent, path, pages, start):
        super().__init__(parent)
        self.setWindowTitle(f"View - {path.name}")
        self.resize(820, 720)
        self.pages, self.index = pages, start       # pages: [(original page, rotation), ...]
        fitz = self.fitz = import_pymupdf()
        self.doc = open_pdf(fitz, path)
        self.finished.connect(lambda _r: self.doc.close())

        self.page_label = QLabel()
        self.page_label.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll.setWidget(self.page_label)

        self.prev_btn = nav_button("‹", "Previous page", lambda: self._go(-1))
        self.next_btn = nav_button("›", "Next page", lambda: self._go(1))
        self.count = label("", "muted")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(12)
        lay.addWidget(self.scroll, 1)
        lay.addWidget(boxed(QHBoxLayout, pager(self.prev_btn, self.count, self.next_btn), 1,
                            button("Close", self.reject, "accent"), spacing=10))
        QShortcut(QKeySequence(Qt.Key.Key_Left), self, lambda: self._go(-1))
        QShortcut(QKeySequence(Qt.Key.Key_Right), self, lambda: self._go(1))

    def _go(self, step):
        if 0 <= self.index + step < len(self.pages):
            self.index += step
            self._render()
            self.scroll.verticalScrollBar().setValue(0)

    def _render(self):
        number, turn = self.pages[self.index]
        page = self.doc[number]
        across = page.rect.height if turn % 180 else page.rect.width
        ratio = self.devicePixelRatioF()
        zoom = max(200, self.scroll.viewport().width() - 16) * ratio / across
        pix = page.get_pixmap(matrix=self.fitz.Matrix(zoom, zoom).prerotate(turn))
        pixmap = QPixmap()
        pixmap.loadFromData(pix.tobytes("png"))
        pixmap.setDevicePixelRatio(ratio)
        self.page_label.setPixmap(pixmap)
        self.count.setText(f"{self.index + 1} of {len(self.pages)}")
        self.prev_btn.setEnabled(self.index > 0)
        self.next_btn.setEnabled(self.index < len(self.pages) - 1)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._render()


class ImageViewer(Dialog):
    """Shows the images in the list, scaled to fit the window."""

    def __init__(self, parent, paths, start):
        super().__init__(parent)
        self.resize(900, 700)
        self.paths, self.index = paths, start

        self.picture = QLabel()
        self.picture.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.picture.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Ignored)
        self.prev_btn = nav_button("‹", "Previous page", lambda: self._go(-1))
        self.next_btn = nav_button("›", "Next page", lambda: self._go(1))
        self.count = label("", "muted")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(12)
        lay.addWidget(self.picture, 1)
        lay.addWidget(boxed(QHBoxLayout, pager(self.prev_btn, self.count, self.next_btn), 1,
                            button("Close", self.reject, "accent"), spacing=10))
        QShortcut(QKeySequence(Qt.Key.Key_Left), self, lambda: self._go(-1))
        QShortcut(QKeySequence(Qt.Key.Key_Right), self, lambda: self._go(1))

    def _go(self, step):
        if 0 <= self.index + step < len(self.paths):
            self.index += step
            self._render()

    def _render(self):
        path = self.paths[self.index]
        self.setWindowTitle(f"View - {path.name}")
        pixmap = QPixmap(str(path))
        if pixmap.isNull():
            self.picture.setText("This image could not be opened.")
        else:
            ratio = self.devicePixelRatioF()
            room = self.picture.size() * ratio
            if pixmap.width() > room.width() or pixmap.height() > room.height():
                pixmap = pixmap.scaled(room, Qt.AspectRatioMode.KeepAspectRatio,
                                       Qt.TransformationMode.SmoothTransformation)
            pixmap.setDevicePixelRatio(ratio)
            self.picture.setPixmap(pixmap)
        self.count.setText(f"{self.index + 1} of {len(self.paths)}")
        self.prev_btn.setEnabled(self.index > 0)
        self.next_btn.setEnabled(self.index < len(self.paths) - 1)

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self._render)          # after the layout has its real size

    def resizeEvent(self, event):
        super().resizeEvent(event)
        QTimer.singleShot(0, self._render)


class PrintDialog(Dialog):
    """Print window made for DocuHalo: a preview of the pages on the left, printer choices on the right.
    (The Windows print window says "This app doesn't support print preview" for apps like this one.)"""

    def __init__(self, parent, path):
        super().__init__(parent)
        from PySide6.QtPrintSupport import QPrinterInfo
        from PySide6.QtWidgets import QSpinBox
        self.path = path
        fitz = self.fitz = import_pymupdf()
        self.doc = fitz.open(str(path))
        if self.doc.needs_pass:
            self.doc.close()
            raise ValueError("This PDF is password protected.")
        self.total, self.index = self.doc.page_count, 0
        self.finished.connect(lambda _r: self.doc.close())
        self.setWindowTitle(f"Print - {path.name}")
        self.resize(980, 700)

        # left: the page, one at a time
        self.page_label = QLabel()
        self.page_label.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll.setWidget(self.page_label)
        self.prev_btn = nav_button("‹", "Previous page", lambda: self._go(-1))
        self.next_btn = nav_button("›", "Next page", lambda: self._go(1))
        self.count = label("", "muted")
        left = boxed(QVBoxLayout, self.scroll, boxed(QHBoxLayout, 1, pager(self.prev_btn, self.count, self.next_btn), 1,
                                                     spacing=10), spacing=10)

        # right: the choices
        self.printers = QPrinterInfo.availablePrinterNames()
        # "Save as PDF" is handled by DocuHalo itself. Windows' own PDF printer opens a separate save window
        # with an empty file name, which looks broken, so PDF-type printers are routed here too.
        self.printer_box = combo([self.SAVE_PDF] + self.printers)
        if QPrinterInfo.defaultPrinterName() in self.printers and not self._pdf_printer(QPrinterInfo.defaultPrinterName()):
            self.printer_box.setCurrentText(QPrinterInfo.defaultPrinterName())
        self.copies = QSpinBox()
        self.copies.setRange(1, 99)
        self.pages_mode = combo(["All pages", "Current page", "Page range"])
        self.range_edit = line_edit("e.g. 1-3, 5")
        self.range_edit.hide()
        self.pages_mode.currentTextChanged.connect(lambda t: self.range_edit.setVisible(t == "Page range"))
        self.orient = combo(["Portrait", "Landscape"])
        first = self.doc[0].rect
        if first.width > first.height:
            self.orient.setCurrentText("Landscape")
        self.note = label("", "muted", wrap=True)
        self.print_btn = button("Print", self._print, "accent")
        right = boxed(QVBoxLayout, label("PRINTER", "field"), self.printer_box,
                      label("COPIES", "field"), self.copies,
                      label("PAGES", "field"), self.pages_mode, self.range_edit,
                      label("ORIENTATION", "field"), self.orient,
                      self.note, 1,
                      boxed(QHBoxLayout, button("Cancel", self.reject), 1, self.print_btn, spacing=10),
                      spacing=8)
        holder = QWidget()
        holder.setFixedWidth(290)
        holder_lay = QVBoxLayout(holder)
        holder_lay.setContentsMargins(0, 0, 0, 0)
        holder_lay.addWidget(right)

        lay = QHBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(18)
        lay.addWidget(left, 1)
        lay.addWidget(holder)
        QShortcut(QKeySequence(Qt.Key.Key_Left), self, lambda: self._go(-1))
        QShortcut(QKeySequence(Qt.Key.Key_Right), self, lambda: self._go(1))
        self.printer_box.currentTextChanged.connect(lambda _t: self._sync_target())
        self._sync_target()

    SAVE_PDF = "Save as PDF file"

    @classmethod
    def _pdf_printer(cls, name):
        return name == cls.SAVE_PDF or bool(re.search(r"pdf|xps|onenote", name, re.I))

    def _sync_target(self):
        """A PDF target keeps the pages as they are: no paper size or orientation to choose."""
        to_pdf = self._pdf_printer(self.printer_box.currentText())
        self.print_btn.setText("Save PDF" if to_pdf else "Print")
        self.orient.setEnabled(not to_pdf)
        has_real = any(not self._pdf_printer(p) for p in self.printers)
        self.note.setText("Saves the pages you chose as a new PDF file. You pick the name and the folder."
                          if to_pdf else "")
        if not has_real and not self.printers:
            self.note.setText(self.note.text() + "\nNo printer was found. Add one in Windows Settings → "
                              "Printers & scanners to print on paper.")

    def _save_pdf(self, pages):
        """Write the chosen pages (and copies) to a new PDF, using our own save window."""
        start = Path(self.path).parent / f"{Path(self.path).stem}_printed.pdf"
        file, _ = QFileDialog.getSaveFileName(self, "Save PDF as", str(start), "PDF (*.pdf)")
        if not file:
            return                                  # cancelled: stay here
        if not file.lower().endswith(".pdf"):
            file += ".pdf"
        out = self.fitz.open()
        try:
            for _ in range(self.copies.value()):
                for number in pages:
                    out.insert_pdf(self.doc, from_page=number, to_page=number)
            out.save(file)
        except Exception as exc:                    # noqa: BLE001
            log_error("save pdf from print window", exc)
            message, _fix = friendly_error(exc)
            return self.note.setText(f"Could not save: {message}")
        finally:
            out.close()
        parent = self.parent()
        if getattr(parent, "toast", None):
            parent.toast.popup(True, f"{len(pages) * self.copies.value()} page(s) saved.", file, "Saved as PDF")
        self.accept()

    def _go(self, step):
        if 0 <= self.index + step < self.total:
            self.index += step
            self._render()
            self.scroll.verticalScrollBar().setValue(0)

    def _render(self):
        page = self.doc[self.index]
        ratio = self.devicePixelRatioF()
        zoom = max(200, self.scroll.viewport().width() - 16) * ratio / page.rect.width
        pix = page.get_pixmap(matrix=self.fitz.Matrix(zoom, zoom))
        pixmap = QPixmap()
        pixmap.loadFromData(pix.tobytes("png"))
        pixmap.setDevicePixelRatio(ratio)
        self.page_label.setPixmap(pixmap)
        self.count.setText(f"Page {self.index + 1} of {self.total}")
        self.prev_btn.setEnabled(self.index > 0)
        self.next_btn.setEnabled(self.index < self.total - 1)

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self._render)          # after the layout has its real size

    def resizeEvent(self, event):
        super().resizeEvent(event)
        QTimer.singleShot(0, self._render)

    def _wanted_pages(self) -> list[int]:
        mode = self.pages_mode.currentText()
        if mode == "Current page":
            return [self.index]
        if mode == "Page range":
            return parse_page_ranges(self.range_edit.text(), self.total)
        return list(range(self.total))

    def _print(self):
        from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
        try:
            pages = self._wanted_pages()
        except ValueError as exc:
            return self.note.setText(str(exc))
        self.note.setText("")
        if self._pdf_printer(self.printer_box.currentText()):
            return self._save_pdf(pages)
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        painter = None
        try:
            printer = QPrinter(QPrinterInfo.printerInfo(self.printer_box.currentText()),
                               QPrinter.PrinterMode.HighResolution)
            printer.setDocName(self.path.name)
            printer.setCopyCount(self.copies.value())
            printer.setPageOrientation(QPageLayout.Orientation.Landscape if self.orient.currentText() == "Landscape"
                                       else QPageLayout.Orientation.Portrait)
            painter = QPainter(printer)
            if not painter.isActive():
                raise RuntimeError("The printer could not be started.")
            dpi = min(printer.resolution(), 300)            # sharp enough, and light on memory
            area = printer.pageRect(QPrinter.Unit.DevicePixel).toRect()
            for n, number in enumerate(pages):
                if n:
                    printer.newPage()
                pix = self.doc[number].get_pixmap(matrix=self.fitz.Matrix(dpi / 72, dpi / 72), alpha=False)
                image = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()
                fit = image.size().scaled(area.size(), Qt.AspectRatioMode.KeepAspectRatio)
                painter.drawImage(QRect(area.x() + (area.width() - fit.width()) // 2,
                                        area.y() + (area.height() - fit.height()) // 2,
                                        fit.width(), fit.height()), image)
        except Exception as exc:                    # noqa: BLE001
            return self.note.setText(f"Could not print: {exc}")
        finally:
            if painter is not None and painter.isActive():
                painter.end()
            QApplication.restoreOverrideCursor()
        self.accept()


SIGNATURE_FILE = Path.home() / ".toolbox_signature.png"


class SignaturePad(QWidget):
    """A white box you draw in with the mouse. The result has a transparent background.
    Every stroke is remembered, so drawing can be undone and redone."""
    changed = Signal()                              # a stroke ended, or undo / redo / clear / new ink

    def __init__(self):
        super().__init__()
        self.setFixedSize(520, 180)
        self.setCursor(Qt.CursorShape.CrossCursor)
        self.color = QColor("#000000")
        self.strokes, self.undo_stack, self.redo_stack, self.current = [], [], [], None
        self._render()

    def _pen(self):
        return QPen(self.color, 5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)

    def _grow(self, point):
        dot = QRect(point.toPoint() - QPoint(5, 5), point.toPoint() + QPoint(5, 5))
        self.ink = self.ink.united(dot)

    def _render(self):
        """Draw every stroke again (after undo, redo, clear or a change of ink)."""
        self.image = QImage(1040, 360, QImage.Format.Format_ARGB32)    # 2x, so it stays sharp
        self.image.fill(Qt.GlobalColor.transparent)
        self.ink = QRect()
        p = QPainter(self.image)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(self._pen())
        for stroke in self.strokes:
            for a, b in zip(stroke, stroke[1:] or stroke):             # a single point still draws a dot
                p.drawLine(a, b)
            for point in stroke:
                self._grow(point)
        p.end()
        self.update()

    def _draw(self, a, b):
        p = QPainter(self.image)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(self._pen())
        p.drawLine(a, b)
        p.end()
        self._grow(a)
        self._grow(b)
        self.update()

    def _push(self):
        self.undo_stack.append(list(self.strokes))
        self.redo_stack.clear()

    def set_ink(self, color):
        self.color = QColor(color)
        self._render()
        self.changed.emit()

    def clear(self):
        if self.strokes:
            self._push()
            self.strokes = []
            self._render()
            self.changed.emit()

    def undo(self):
        if self.undo_stack:
            self.redo_stack.append(list(self.strokes))
            self.strokes = self.undo_stack.pop()
            self._render()
            self.changed.emit()

    def redo(self):
        if self.redo_stack:
            self.undo_stack.append(list(self.strokes))
            self.strokes = self.redo_stack.pop()
            self._render()
            self.changed.emit()

    def mousePressEvent(self, event):
        if event.button() != Qt.MouseButton.LeftButton:
            return
        self._push()
        point = event.position() * 2
        self.current = [point]
        self.strokes.append(self.current)
        self._draw(point, point)

    def mouseMoveEvent(self, event):
        if self.current is None:
            return
        point = event.position() * 2
        self._draw(self.current[-1], point)
        self.current.append(point)

    def mouseReleaseEvent(self, event):
        if self.current is not None:
            self.current = None
            self.changed.emit()

    def result(self):
        return None if self.ink.isNull() else self.image.copy(self.ink.intersected(self.image.rect()))

    def paintEvent(self, event):
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#ffffff"))
        p.setPen(QColor("#c5c9d6"))
        p.drawRect(self.rect().adjusted(0, 0, -1, -1))
        p.drawLine(30, 140, 490, 140)
        p.drawImage(self.rect(), self.image)


def signature_from_file(path):
    """Loads a photo or scan of a signature and makes its white paper see-through."""
    image = QImage(str(path))
    if image.isNull():
        return None
    if image.width() > 800:
        image = image.scaledToWidth(800, Qt.TransformationMode.SmoothTransformation)
    image = image.convertToFormat(QImage.Format.Format_ARGB32)
    ink, kept = QRect(), 0
    for y in range(image.height()):
        for x in range(image.width()):
            colour = image.pixelColor(x, y)
            if colour.alpha() < 20 or colour.lightness() > 180:
                image.setPixelColor(x, y, QColor(0, 0, 0, 0))
            else:
                ink = ink.united(QRect(x, y, 1, 1))
                kept += 1
    if ink.isNull() or kept > 0.45 * ink.width() * ink.height():    # thin pen lines never fill that much
        return None                                                  # so it is a photo or texture, not a signature
    return image.copy(ink)


class SignPage(QWidget):
    """Shows one page. Click to place the signature, drag to move it."""

    def __init__(self, dialog):
        super().__init__()
        self.dialog, self.pixmap, self.grab_at = dialog, QPixmap(), None
        self.drag_corner = None                     # (on_right, on_bottom) while resizing from a corner
        self.kill_hover = False                     # pointer is over the delete button
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.ClickFocus)   # so Delete works after clicking the page
        self.setMinimumSize(440, 420)

    def page_rect(self):
        if self.pixmap.isNull():
            return QRectF()
        k = min(self.width() / self.pixmap.width(), self.height() / self.pixmap.height())
        w, h = self.pixmap.width() * k, self.pixmap.height() * k
        return QRectF((self.width() - w) / 2, (self.height() - h) / 2, w, h)

    def box(self, mark):
        page = self.page_rect()
        x, y, w, h = mark
        return QRectF(page.x() + x * page.width(), page.y() + y * page.height(),
                      w * page.width(), h * page.height())

    HANDLE = 6                                      # half-size of a corner handle, in pixels

    def delete_rect(self):
        """The round X badge just outside the top-right corner of the selected signature."""
        d = self.dialog
        if d.selected is None or d.selected >= len(d.marks.get(d.index, [])) or d.signature is None:
            return None
        box = self.box(d.marks[d.index][d.selected])
        rect = QRectF(box.right() + 3, box.top() - 25, 20, 20)
        if rect.top() < 2:                                          # no room above: bottom-right instead
            rect.moveTop(box.bottom() + 5)
        rect.moveLeft(min(rect.left(), self.width() - rect.width() - 2))
        return rect

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            self.dialog._remove()
        else:
            super().keyPressEvent(event)

    def corner_at(self, at):
        """Which corner handle of the selected signature is under the pointer, if any."""
        d = self.dialog
        if d.selected is None or d.selected >= len(d.marks.get(d.index, [])):
            return None
        box = self.box(d.marks[d.index][d.selected])
        for right in (False, True):
            for bottom in (False, True):
                corner = QPointF(box.right() if right else box.left(), box.bottom() if bottom else box.top())
                if abs(at.x() - corner.x()) <= self.HANDLE + 3 and abs(at.y() - corner.y()) <= self.HANDLE + 3:
                    return right, bottom
        return None

    def _resize_to(self, at):
        """Scale the selected signature by dragging a corner; the opposite corner stays put."""
        d, page = self.dialog, self.page_rect()
        mark = d.marks[d.index][d.selected]
        right, bottom = self.drag_corner
        box = self.box(mark)
        ax = box.left() if right else box.right()           # the fixed corner
        ay = box.top() if bottom else box.bottom()
        ratio = box.height() / box.width()
        room_x = (page.right() - ax) if right else (ax - page.left())
        room_y = (page.bottom() - ay) if bottom else (ay - page.top())
        width = (at.x() - ax) if right else (ax - at.x())
        width = max(24.0, min(width, room_x, room_y / ratio))
        height = width * ratio
        left, top = (ax if right else ax - width), (ay if bottom else ay - height)
        mark[:] = [(left - page.x()) / page.width(), (top - page.y()) / page.height(),
                   width / page.width(), height / page.height()]
        d._sync(d.index, mark)
        d.size_slider.blockSignals(True)                      # keep the slider in step, quietly
        d.size_slider.setValue(round(max(10, min(60, mark[2] * 100))))
        d.size_slider.blockSignals(False)
        self.update()

    def mousePressEvent(self, event):
        d, at, page = self.dialog, event.position(), self.page_rect()
        if d.signature is None:
            return d.hint.setText("First, draw your signature or choose an image (step 1).")
        self.setFocus()
        kill = self.delete_rect()
        if kill is not None and kill.contains(at):
            return d._remove()
        corner = self.corner_at(at)
        if corner is not None:
            self.drag_corner = corner
            return
        marks = d.marks.setdefault(d.index, [])
        hit = next((i for i in reversed(range(len(marks))) if self.box(marks[i]).contains(at)), None)
        if hit is None and d.selected is not None:      # like Canva: clicking empty space only deselects
            d.selected = None
            return d.changed()
        d.selected = hit
        fresh = None
        if d.selected is None:
            if not page.contains(at):
                return
            w, h = d.mark_size()
            marks.append([(at.x() - page.x()) / page.width() - w / 2,
                          (at.y() - page.y()) / page.height() - h / 2, w, h])
            d.selected = len(marks) - 1
            fresh = marks[-1]
        self.grab_at = at - self.box(marks[d.selected]).topLeft()
        self.mouseMoveEvent(event)
        d.changed()
        if fresh is not None:
            d._after_place(fresh)                   # also puts it on the other pages the user picked

    def mouseMoveEvent(self, event):
        d, page = self.dialog, self.page_rect()
        if self.drag_corner is not None:
            return self._resize_to(event.position())
        if self.grab_at is None:                                   # just hovering: show a resize cursor
            corner = self.corner_at(event.position())
            kill = self.delete_rect()
            over = kill is not None and kill.contains(event.position())
            if over != self.kill_hover:
                self.kill_hover = over
                self.update()
            if over:
                return self.setCursor(Qt.CursorShape.PointingHandCursor)
            self.setCursor(Qt.CursorShape.ArrowCursor if corner is None else
                           Qt.CursorShape.SizeFDiagCursor if corner[0] == corner[1] else
                           Qt.CursorShape.SizeBDiagCursor)
            return
        if d.selected is None:
            return
        mark = d.marks[d.index][d.selected]
        corner = event.position() - self.grab_at - page.topLeft()
        mark[0] = max(0.0, min(1 - mark[2], corner.x() / page.width()))   # stays on the page
        mark[1] = max(0.0, min(1 - mark[3], corner.y() / page.height()))
        d._sync(d.index, mark)
        self.update()

    def mouseReleaseEvent(self, event):
        self.grab_at = self.drag_corner = None

    def leaveEvent(self, event):
        if self.kill_hover:
            self.kill_hover = False
            self.update()
        super().leaveEvent(event)

    def paintEvent(self, event):
        d, p = self.dialog, QPainter(self)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.drawPixmap(self.page_rect(), self.pixmap, QRectF(self.pixmap.rect()))
        if d.signature is None:                                    # nothing to show until there is a signature
            return
        for i, mark in enumerate(d.marks.get(d.index, [])):
            box = self.box(mark)
            p.drawImage(box, d.signature)
            if i == d.selected:
                p.setPen(QPen(QColor(ACCENT), 2))                  # solid outline, round white handles
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.drawRect(box)
                p.setPen(QPen(QColor(ACCENT), 2))
                p.setBrush(QColor("white"))
                for corner in (box.topLeft(), box.topRight(), box.bottomLeft(), box.bottomRight()):
                    p.drawEllipse(corner, float(self.HANDLE), float(self.HANDLE))
                bar = self.delete_rect()
                if bar is not None:
                    self._paint_close(p, bar)

    def _paint_close(self, p, bar):
        """A dark round badge with a white X; it turns red when the pointer is over it."""
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(0, 0, 0, 40))
        p.drawEllipse(bar.adjusted(-1, 1, 1, 3))                    # soft shadow
        p.setBrush(QColor("#e5484d" if self.kill_hover else "#2f3136"))
        p.drawEllipse(bar)
        p.setPen(QPen(QColor("white"), 1.8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        c = bar.center()
        p.drawLine(QPointF(c.x() - 3.5, c.y() - 3.5), QPointF(c.x() + 3.5, c.y() + 3.5))
        p.drawLine(QPointF(c.x() - 3.5, c.y() + 3.5), QPointF(c.x() + 3.5, c.y() - 3.5))


class ImagePreview(QAbstractButton):
    """Shows the picture chosen as a signature. Clicking it opens the file picker."""

    def __init__(self):
        super().__init__()
        self.image = None
        self.setFixedSize(520, 180)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)

    def set_image(self, image):
        self.image = image
        self.update()

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.fillRect(self.rect(), QColor("#ffffff"))
        p.setPen(QColor(ACCENT if self.underMouse() else "#c5c9d6"))
        p.drawRect(self.rect().adjusted(0, 0, -1, -1))
        if self.image is not None:
            room = QRectF(self.rect()).adjusted(28, 22, -28, -22)
            size = QSizeF(self.image.size()).scaled(room.size(), Qt.AspectRatioMode.KeepAspectRatio)
            p.drawImage(QRectF(room.center().x() - size.width() / 2, room.center().y() - size.height() / 2,
                               size.width(), size.height()), self.image)
            return
        font = p.font()
        font.setPixelSize(15)
        font.setBold(True)
        p.setFont(font)
        p.setPen(QColor("#374151"))
        p.drawText(QRectF(0, 56, self.width(), 24), Qt.AlignmentFlag.AlignCenter, "No image yet")
        font.setPixelSize(12)
        font.setBold(False)
        p.setFont(font)
        p.setPen(QColor("#6b7280"))
        p.drawText(QRectF(0, 84, self.width(), 20), Qt.AlignmentFlag.AlignCenter,
                   "Click here to choose a picture of your signature")


class SignDialog(Dialog):
    def __init__(self, parent, path):
        super().__init__(parent)
        self.setWindowTitle(f"Sign - {path.name}")
        screen = (self.screen() or QApplication.primaryScreen()).availableGeometry()
        self.resize(min(1260, screen.width() - 60), min(820, screen.height() - 80))
        fitz = import_pymupdf()
        self.doc = open_pdf(fitz, path)
        self.finished.connect(lambda _r: self.doc.close())
        self.index, self.selected, self.marks = 0, None, {}     # page -> [[x, y, w, h]] as fractions
        self.signature = None                                   # the one in use: the drawing or the picture
        self.sig_draw = self.sig_image = None
        self.source = "Draw"
        self.groups = []                                        # signatures placed on several pages move together
        self.PLACE_CHOICES = ["This page only", "All pages", "Last page", "First page", "Pages..."]
        self.place_mode = "This page only"

        self.hint = label("", "muted", wrap=True)
        self.hint.setMinimumHeight(40)
        self.pad = SignaturePad()
        self.undo_btn = button("Undo", self.pad.undo)
        self.redo_btn = button("Redo", self.pad.redo)
        for keys, action in (("Ctrl+Z", self.pad.undo), ("Ctrl+Y", self.pad.redo), ("Ctrl+Shift+Z", self.pad.redo)):
            QShortcut(QKeySequence(keys), self, action)
        self.canvas = SignPage(self)
        self.size_slider = QSlider(Qt.Orientation.Horizontal)
        self.size_slider.setRange(10, 60)                       # % of the page width
        self.size_slider.setValue(25)
        self.size_slider.valueChanged.connect(self._resize_mark)
        self.prev_btn = nav_button("‹", "Previous page", lambda: self._go(-1))
        self.next_btn = nav_button("›", "Next page", lambda: self._go(1))
        self.count = label("", "muted")
        self.save_btn = button("Save signed PDF", self.accept, "accent")
        QShortcut(QKeySequence(Qt.Key.Key_PageUp), self, lambda: self._go(-1))
        QShortcut(QKeySequence(Qt.Key.Key_PageDown), self, lambda: self._go(1))

        self.place_box = combo(self.PLACE_CHOICES)
        self.place_box.setMinimumWidth(200)
        self.range_edit = line_edit("Pages, e.g. 2-5, 8  then press Enter")
        self.range_edit.hide()
        self.place_box.activated.connect(self._on_place_choice)    # picking an item applies it at once
        self.range_edit.returnPressed.connect(self._apply_place_mode)
        copy_row = boxed(QHBoxLayout, self.place_box, self.range_edit, 1)
        copy_row.layout().setStretch(1, 1)

        # left: the three steps.  right: the page, as large as the window allows.
        left_box = QFrame()
        left_box.setFixedWidth(540)
        left = QVBoxLayout(left_box)
        left.setContentsMargins(0, 0, 0, 0)
        left.setSpacing(10)
        self.source_tabs = Segmented(["Draw", "Image"])
        self.source_tabs.changed.connect(self._set_source)
        left.addWidget(boxed(QHBoxLayout, label("1   YOUR SIGNATURE", "field"), 1, self.source_tabs))
        self.ink_dots = {}
        ink_row = [self.undo_btn, self.redo_btn, button("Clear", self.pad.clear), 1, label("INK", "field")]
        for name, color in (("Black", "#000000"), ("Blue", "#1d4ed8")):
            dot = ColorDot(color, name)
            dot.setFixedSize(28, 28)
            dot.clicked.connect(lambda _c=False, c=color: self._set_ink(c))
            self.ink_dots[color] = dot
            ink_row.append(dot)
        self._set_ink("#000000")
        draw_page = QWidget()
        dl = QVBoxLayout(draw_page)
        dl.setContentsMargins(0, 0, 0, 0)
        dl.setSpacing(10)
        dl.addWidget(self.pad)
        dl.addWidget(boxed(QHBoxLayout, *ink_row, spacing=6))
        self.preview = ImagePreview()
        self.preview.clicked.connect(self._choose_image)
        image_page = QWidget()
        il = QVBoxLayout(image_page)
        il.setContentsMargins(0, 0, 0, 0)
        il.setSpacing(10)
        il.addWidget(self.preview)
        il.addWidget(boxed(QHBoxLayout, button("Choose image...", self._choose_image), 1))
        il.addWidget(label("Dark ink on plain white paper works best. The paper is made see-through for you.",
                           "muted", wrap=True))
        il.addStretch(1)
        self.stack = QStackedWidget()
        self.stack.addWidget(draw_page)
        self.stack.addWidget(image_page)
        left.addWidget(self.stack)
        left.addSpacing(10)
        left.addWidget(label("2   PLACE IT ON THE PAGE", "field"))
        left.addWidget(self.hint)
        size_row = boxed(QHBoxLayout, label("SIZE", "field"), self.size_slider,
                         button("Remove", self._remove))
        size_row.layout().setStretch(1, 1)
        left.addWidget(size_row)
        left.addSpacing(6)
        left.addWidget(label("PLACE ON", "field"))
        left.addWidget(copy_row)
        left.addStretch(1)

        right = QVBoxLayout()
        right.setSpacing(8)
        right.addWidget(self.canvas, 1)
        right.addWidget(boxed(QHBoxLayout, 1, pager(self.prev_btn, self.count, self.next_btn), 1))

        cols = QHBoxLayout()
        cols.setSpacing(24)
        cols.addWidget(left_box)
        cols.addLayout(right, 1)
        lay = QVBoxLayout(self)
        lay.setSpacing(12)
        lay.addLayout(cols, 1)
        lay.addWidget(boxed(QHBoxLayout, label("3   SAVE WHEN YOU'RE DONE", "field"), 1,
                            button("Cancel", self.reject), self.save_btn))
        if SIGNATURE_FILE.is_file():                            # last signature used: shown on the Image tab
            saved = QImage(str(SIGNATURE_FILE))
            if not saved.isNull():
                self.sig_image, self.source = saved, "Image"
                self.preview.set_image(saved)
                self.source_tabs.set_value("Image")
                self.stack.setCurrentIndex(1)
                self.signature = saved
        self.pad.changed.connect(self._pad_changed)             # connected last, so building the window stays quiet
        self.undo_btn.setEnabled(False)
        self.redo_btn.setEnabled(False)
        self._go(0)

    def _set_ink(self, color):
        self.pad.set_ink(color)
        for c, dot in self.ink_dots.items():
            dot.set_chosen(c == color)

    def _apply_signature(self):
        """The signature in use is whatever the chosen tab holds (Draw or Image), never both."""
        self.signature = self.sig_draw if self.source == "Draw" else self.sig_image
        if self.signature is None:
            self.selected = None
        else:
            self.signature.save(str(SIGNATURE_FILE), "PNG")     # remembered for next time
            for page, marks in self.marks.items():
                for mark in marks:
                    mark[2], mark[3] = self._fit(mark[2], page)
        self.changed()

    def _set_source(self, value):
        self.source = value
        self.stack.setCurrentIndex(0 if value == "Draw" else 1)
        self._apply_signature()

    def _pad_changed(self):
        """Every finished stroke (and undo / redo / clear / new ink) updates the drawing straight away."""
        self.undo_btn.setEnabled(bool(self.pad.undo_stack))
        self.redo_btn.setEnabled(bool(self.pad.redo_stack))
        self.sig_draw = self.pad.result()
        if self.source == "Draw":
            self._apply_signature()

    def _choose_image(self):
        name, _ = QFileDialog.getOpenFileName(self, "Signature image", "", "Images (*.png *.jpg *.jpeg *.bmp)")
        if not name:
            return
        image = signature_from_file(name)
        if image is None:
            return self.hint.setText("That doesn't look like a signature. Use dark ink on plain white paper.")
        self.sig_image = image
        self.preview.set_image(image)
        self.source_tabs.set_value("Image")
        self.source = "Image"
        self.stack.setCurrentIndex(1)
        self._apply_signature()

    def _fit(self, width, index=None):
        page = self.doc[self.index if index is None else index].rect
        if self.signature is None:
            return width, width * 0.35
        height = width * page.width * self.signature.height() / self.signature.width() / page.height
        return (width, height) if height <= 1 else (width / height, 1.0)

    def mark_size(self):
        return self._fit(self.size_slider.value() / 100)

    def _resize_mark(self, _value):
        if self.selected is not None:
            mark = self.marks[self.index][self.selected]
            mark[2], mark[3] = self.mark_size()
            self._sync(self.index, mark)
            self.canvas.update()

    # A signature placed on several pages is one linked group: move or resize one and the rest follow.
    def _group_of(self, page, mark):
        return next((g for g in self.groups if any(p == page and m is mark for p, m in g)), None)

    def _sync(self, page, mark):
        group = self._group_of(page, mark)
        for p, m in (group or []):
            if m is not mark:
                w, h = self._fit(mark[2], p)
                m[:] = [max(0.0, min(1 - w, mark[0])), max(0.0, min(1 - h, mark[1])), w, h]

    def _link_to(self, mark, targets):
        group = self._group_of(self.index, mark)
        if group is None:
            group = [(self.index, mark)]
            self.groups.append(group)
        have = {p for p, _ in group}
        for t in targets:
            if t not in have:
                copy = [0.0, 0.0, 0.0, 0.0]
                self.marks.setdefault(t, []).append(copy)
                group.append((t, copy))
        self._sync(self.index, mark)

    def _unlink(self, mark):
        """Take the copies on other pages away; this page keeps its signature."""
        group = self._group_of(self.index, mark)
        if group is not None:
            for p, m in group:
                if m is not mark:
                    self.marks[p] = [x for x in self.marks.get(p, []) if x is not m]
            self.groups.remove(group)

    def _remove(self):
        """Remove the selected signature from this page only."""
        if self.selected is None:
            return
        mark = self.marks[self.index].pop(self.selected)
        group = self._group_of(self.index, mark)
        if group is not None:
            group[:] = [(p, m) for p, m in group if m is not mark]
            if len(group) < 2:
                self.groups.remove(group)
        self.selected = None
        self.changed()
        if group is not None:
            self.hint.setText("Removed from this page only. Choose \"This page only\" to take it off the other pages too.")

    def _targets(self, mode):
        total = self.doc.page_count
        if mode == "All pages":
            return list(range(total))
        if mode == "Last page":
            return [total - 1]
        if mode == "First page":
            return [0]
        if not self.range_edit.text().strip():
            raise ValueError("Type the pages first, for example 2-5, 8.")
        return parse_page_ranges(self.range_edit.text(), total)

    def _place_targets(self):
        """The other pages that the Place on choice covers."""
        return [t for t in dict.fromkeys(self._targets(self.place_mode)) if t != self.index]

    def _on_place_choice(self, index):
        self.place_mode = self.PLACE_CHOICES[index]
        if self.place_mode == "Pages...":           # needs the page numbers first
            self.range_edit.show()
            self.range_edit.setFocus()
            return self.hint.setText("Type the pages (for example 2-5, 8) and press Enter.")
        self.range_edit.hide()
        self._apply_place_mode()

    def _apply_place_mode(self):
        """Make the signatures on this page appear on the pages chosen, and keep them linked."""
        here, mode = self.marks.get(self.index, []), self.place_mode
        if not here:
            return self.hint.setText(f"Now click the page to place it. It will go on: {mode.lower()}.")
        try:
            targets = [] if mode == "This page only" else self._place_targets()
        except ValueError as exc:
            return self.hint.setText(str(exc))
        for mark in ([here[self.selected]] if self.selected is not None else list(here)):
            self._unlink(mark)
            if targets:
                self._link_to(mark, targets)
        self.changed()
        self.hint.setText("Now only on this page." if mode == "This page only" else
                          f"On {len(targets) + 1} pages. Move or resize it here and the others follow."
                          if targets else "That is the page you're already on.")

    def _after_place(self, mark):
        """A new signature was just placed: also put it on the other pages that are chosen."""
        if self.place_mode == "This page only":
            return
        try:
            targets = self._place_targets()
        except ValueError as exc:
            return self.hint.setText(str(exc))
        if targets:
            self._link_to(mark, targets)
            self.canvas.update()
            self.hint.setText(f"Placed on {len(targets) + 1} pages. Move or resize it here and the others follow.")

    def _go(self, step):
        self.index = max(0, min(self.doc.page_count - 1, self.index + step))
        self.selected = None
        pix = self.doc[self.index].get_pixmap(dpi=150)
        self.canvas.pixmap.loadFromData(pix.tobytes("png"))
        self.changed()

    def changed(self):
        total = sum(len(m) for m in self.marks.values())
        self.count.setText(f"Page {self.index + 1} of {self.doc.page_count}")
        self.prev_btn.setEnabled(self.index > 0)
        self.next_btn.setEnabled(self.index < self.doc.page_count - 1)
        self.save_btn.setEnabled(total > 0 and self.signature is not None)
        self.hint.setText(
            ("Draw your signature in the box." if self.source == "Draw" else "Choose an image of your signature.")
            if self.signature is None else
            "Click the page to place your signature. Drag it to move, drag a corner to resize, "
            "or click the X (or press Delete) to remove it.")
        self.canvas.update()

    def options(self):
        data = QBuffer()
        data.open(QIODevice.OpenModeFlag.WriteOnly)
        self.signature.save(data, "PNG")
        return {"signature": bytes(data.data()), "marks": {i: m for i, m in self.marks.items() if m}}


class StampCanvas(QWidget):
    """One page. Drag a stamp to move it; drag a corner of the chosen one to resize it."""
    HANDLE = 6

    def __init__(self, dialog):
        super().__init__()
        self.dialog, self.pixmap = dialog, QPixmap()
        self.grab_at = self.drag_corner = None
        self.setMouseTracking(True)
        self.setMinimumSize(420, 420)

    def page_rect(self):
        if self.pixmap.isNull():
            return QRectF()
        k = min(self.width() / self.pixmap.width(), self.height() / self.pixmap.height())
        w, h = self.pixmap.width() * k, self.pixmap.height() * k
        return QRectF((self.width() - w) / 2, (self.height() - h) / 2, w, h)

    def box(self, rect):
        page = self.page_rect()
        x, y, w, h = rect
        return QRectF(page.x() + x * page.width(), page.y() + y * page.height(), w * page.width(), h * page.height())

    def corner_at(self, at):
        item = self.dialog.current()
        if item is None:
            return None
        box = self.box(item["rect"])
        for right in (False, True):
            for bottom in (False, True):
                corner = QPointF(box.right() if right else box.left(), box.bottom() if bottom else box.top())
                if abs(at.x() - corner.x()) <= self.HANDLE + 3 and abs(at.y() - corner.y()) <= self.HANDLE + 3:
                    return right, bottom
        return None

    def item_at(self, at):
        """The stamp under the pointer: one whose ink is there first, else one whose frame is."""
        items = self.dialog.items
        for i in reversed(range(len(items))):
            box, image = self.box(items[i]["rect"]), items[i]["image"]
            if box.contains(at) and box.width() > 0:
                x = int((at.x() - box.x()) / box.width() * image.width())
                y = int((at.y() - box.y()) / box.height() * image.height())
                if 0 <= x < image.width() and 0 <= y < image.height() and image.pixelColor(x, y).alpha() > 16:
                    return i
        return next((i for i in reversed(range(len(items))) if self.box(items[i]["rect"]).contains(at)), None)

    def _resize_to(self, at):
        """Scale the chosen stamp from a corner; the opposite corner stays put."""
        page, item = self.page_rect(), self.dialog.current()
        right, bottom = self.drag_corner
        box = self.box(item["rect"])
        ax = box.left() if right else box.right()
        ay = box.top() if bottom else box.bottom()
        ratio = box.height() / box.width()
        room_x = (page.right() - ax) if right else (ax - page.left())
        room_y = (page.bottom() - ay) if bottom else (ay - page.top())
        width = (at.x() - ax) if right else (ax - at.x())
        width = max(24.0, min(width, room_x, room_y / ratio))
        height = width * ratio
        left, top = (ax if right else ax - width), (ay if bottom else ay - height)
        item["rect"][:] = [(left - page.x()) / page.width(), (top - page.y()) / page.height(),
                           width / page.width(), height / page.height()]
        self.update()

    def mousePressEvent(self, event):
        d, at = self.dialog, event.position()
        corner = self.corner_at(at)
        if corner is not None:
            self.drag_corner = corner
            return
        d.select(self.item_at(at))
        if d.selected is not None:
            self.grab_at = at - self.box(d.items[d.selected]["rect"]).topLeft()

    def mouseMoveEvent(self, event):
        d, page, at = self.dialog, self.page_rect(), event.position()
        if self.drag_corner is not None:
            return self._resize_to(at)
        if self.grab_at is None:                                    # hovering: show what a click would do
            corner = self.corner_at(at)
            if corner is not None:
                return self.setCursor(Qt.CursorShape.SizeFDiagCursor if corner[0] == corner[1]
                                      else Qt.CursorShape.SizeBDiagCursor)
            return self.setCursor(Qt.CursorShape.SizeAllCursor if self.item_at(at) is not None
                                  else Qt.CursorShape.ArrowCursor)
        rect = d.items[d.selected]["rect"]
        corner = at - self.grab_at - page.topLeft()
        rect[0] = max(0.0, min(1 - rect[2], corner.x() / page.width()))     # stays on the page
        rect[1] = max(0.0, min(1 - rect[3], corner.y() / page.height()))
        self.update()

    def mouseReleaseEvent(self, event):
        self.grab_at = self.drag_corner = None

    def paintEvent(self, event):
        d, p = self.dialog, QPainter(self)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        p.drawPixmap(self.page_rect(), self.pixmap, QRectF(self.pixmap.rect()))
        for i, item in enumerate(d.items):
            box = self.box(item["rect"])
            p.setOpacity(item["opacity"])
            p.drawImage(box, item["image"])
            p.setOpacity(1.0)
            if i == d.selected:
                p.setPen(QPen(QColor(ACCENT), 2))
                p.setBrush(Qt.BrushStyle.NoBrush)
                p.drawRect(box)
                p.setBrush(QColor("white"))
                for corner in (box.topLeft(), box.topRight(), box.bottomLeft(), box.bottomRight()):
                    p.drawEllipse(corner, float(self.HANDLE), float(self.HANDLE))


class StampDialog(Dialog):
    """Put a logo and / or text exactly where you want it on the page, and choose how see-through it is."""

    def __init__(self, parent, path, logo, text, start, quick):
        """logo: a QImage or None.  text: the words ('' for none).  start: the last hand placement or None.
        quick: the Position / Size / Strength options, used for the first placement."""
        super().__init__(parent)
        self.setWindowTitle(f"Place the stamp - {path.name}")
        screen = (self.screen() or QApplication.primaryScreen()).availableGeometry()
        self.resize(min(1100, screen.width() - 60), min(780, screen.height() - 80))
        fitz = import_pymupdf()
        self.doc = open_pdf(fitz, path)
        self.finished.connect(lambda _r: self.doc.close())
        self.index, self.selected, self.items, self.text = 0, None, [], text
        self.canvas = StampCanvas(self)
        self.hint = label("Drag a stamp to move it. Click it, then drag a corner to resize it.", "muted", wrap=True)
        start = start or {}

        left_box = QFrame()
        left_box.setFixedWidth(340)
        left = QVBoxLayout(left_box)
        left.setContentsMargins(0, 0, 0, 0)
        left.setSpacing(12)
        left.addWidget(self.hint)
        if logo is not None:
            saved = start.get("logo") or {}
            item = {"kind": "logo", "image": logo, "opacity": saved.get("opacity", quick["logo_opacity"]),
                    "rect": list(saved["rect"]) if saved.get("rect") else self._logo_rect(logo, quick)}
            self.items.append(item)
            left.addWidget(boxed(QVBoxLayout, label("LOGO", "field"), self._opacity_row(item),
                                 name="desc", spacing=10, margins=(16, 14, 16, 16)))
        if text:
            saved = start.get("text") or {}
            self.angle_box, self.color_box = combo(list(STAMP_ANGLES)), combo(list(STAMP_COLORS))
            self.angle_box.setCurrentText(saved.get("angle", "Diagonal"))
            self.color_box.setCurrentText(saved.get("color", "Gray"))
            image = text_image(text, STAMP_COLORS[self.color_box.currentText()], STAMP_ANGLES[self.angle_box.currentText()])
            item = {"kind": "text", "image": image, "opacity": saved.get("opacity", quick["text_opacity"]), "rect": [0, 0, 0, 0]}
            self.items.append(item)
            if saved.get("rect"):
                item["rect"] = list(saved["rect"])
            else:
                self._place(item, 0.5, 0.5, 0.8 if self.angle_box.currentText() == "Diagonal" else 0.6)
            self.text_item = item
            for box in (self.angle_box, self.color_box):
                box.setMinimumWidth(120)
                box.currentTextChanged.connect(lambda _v: self._restyle_text())
            look = boxed(QHBoxLayout, stacked("ANGLE", self.angle_box), stacked("COLOR", self.color_box), spacing=12)
            left.addWidget(boxed(QVBoxLayout, label("TEXT", "field"), self._opacity_row(item), look,
                                 name="desc", spacing=10, margins=(16, 14, 16, 16)))
        self.put_box = combo(STAMP_PUT_ON)
        self.put_box.setMinimumWidth(120)
        self.put_box.setCurrentText(start.get("pages", "All pages"))
        self.range_edit = line_edit("Pages, e.g. 2-5, 8")
        self.range_edit.setText(start.get("range", ""))
        self.range_edit.setVisible(self.put_box.currentText() == "Pages...")
        self.put_box.currentTextChanged.connect(lambda v: self.range_edit.setVisible(v == "Pages..."))
        left.addWidget(boxed(QVBoxLayout, label("PUT ON", "field"), self.put_box, self.range_edit,
                             name="desc", spacing=10, margins=(16, 14, 16, 16)))
        left.addStretch(1)

        self.count = label("", "muted")
        self.prev_btn = nav_button("‹", "Previous page", lambda: self._go(-1))
        self.next_btn = nav_button("›", "Next page", lambda: self._go(1))
        right = QVBoxLayout()
        right.setSpacing(8)
        right.addWidget(self.canvas, 1)
        right.addWidget(boxed(QHBoxLayout, 1, pager(self.prev_btn, self.count, self.next_btn), 1))
        cols = QHBoxLayout()
        cols.setSpacing(24)
        cols.addWidget(left_box)
        cols.addLayout(right, 1)
        lay = QVBoxLayout(self)
        lay.setSpacing(12)
        lay.addLayout(cols, 1)
        lay.addWidget(boxed(QHBoxLayout, 1, button("Cancel", self.reject),
                            button("Use this placement", self._done, "accent")))
        self.selected = 0 if self.items else None
        self._go(0)

    # -- geometry (all rectangles are fractions of the page: x, y, width, height) --
    def _logo_rect(self, logo, quick):
        page = self.doc[0].rect
        ratio, where = logo.height() / logo.width(), quick["logo_pos"]
        width = page.width * quick["logo_width"] * (2.5 if where == "Center" else 1)
        width = min(width, page.width * 0.9, page.height * 0.6 / ratio)
        height, gap = width * ratio, 24
        x = (page.width - width) / 2 if where == "Center" else gap if "left" in where else page.width - width - gap
        y = (page.height - height) / 2 if where == "Center" else gap if "Top" in where else page.height - height - gap
        return [x / page.width, y / page.height, width / page.width, height / page.height]

    def _place(self, item, cx, cy, width):
        """Give the stamp this width (as a fraction of the page) around this centre, keeping its shape."""
        page = self.doc[0].rect
        ratio = item["image"].height() / item["image"].width()
        height = width * page.width * ratio / page.height
        if height > 1:
            width, height = width / height, 1.0
        item["rect"] = [max(0.0, min(1 - width, cx - width / 2)), max(0.0, min(1 - height, cy - height / 2)), width, height]

    def _restyle_text(self):
        item = self.text_item
        x, y, w, h = item["rect"]
        item["image"] = text_image(self.text, STAMP_COLORS[self.color_box.currentText()],
                                   STAMP_ANGLES[self.angle_box.currentText()])
        self._place(item, x + w / 2, y + h / 2, w)
        self.canvas.update()

    def _opacity_row(self, item):
        slider = QSlider(Qt.Orientation.Horizontal)
        slider.setRange(5, 100)
        slider.setValue(round(item["opacity"] * 100))
        value = label(f"{slider.value()}%", "muted")
        value.setFixedWidth(44)

        def changed(v):
            item["opacity"] = v / 100
            value.setText(f"{v}%")
            self.canvas.update()
        slider.valueChanged.connect(changed)
        row = boxed(QHBoxLayout, label("OPACITY", "field"), slider, value)
        row.layout().setStretch(1, 1)
        return row

    # -- pages --
    def current(self):
        return self.items[self.selected] if self.selected is not None else None

    def select(self, index):
        self.selected = index
        self.canvas.update()

    def _go(self, step):
        self.index = max(0, min(self.doc.page_count - 1, self.index + step))
        pix = self.doc[self.index].get_pixmap(dpi=150)
        self.canvas.pixmap.loadFromData(pix.tobytes("png"))
        self.count.setText(f"Page {self.index + 1} of {self.doc.page_count}  (preview)")
        self.prev_btn.setEnabled(self.index > 0)
        self.next_btn.setEnabled(self.index < self.doc.page_count - 1)
        self.canvas.update()

    def _done(self):
        try:
            stamp_pages(self.put_box.currentText(), self.range_edit.text(), self.doc.page_count)
        except ValueError as exc:
            return self.hint.setText(str(exc))
        self.accept()

    def state(self):
        """What the main window keeps: where each stamp is, how see-through, and which pages."""
        out = {"pages": self.put_box.currentText(), "range": self.range_edit.text(), "logo": None, "text": None}
        for item in self.items:
            entry = {"rect": list(item["rect"]), "opacity": item["opacity"]}
            if item["kind"] == "text":
                entry.update(angle=self.angle_box.currentText(), color=self.color_box.currentText())
            out[item["kind"]] = entry
        return out


class PageOrganizer(Dialog):
    """Thumbnails of every page: drag to reorder, or rotate / delete the selected ones."""
    thumb = Signal(int, bytes)
    loaded = Signal(str)                            # empty string = success, else the error

    def __init__(self, parent, path):
        super().__init__(parent)
        self.setWindowTitle(f"Organize pages - {path.name}")
        self.resize(900, 640)
        self.path, self.closed = path, threading.Event()

        self.list = QListWidget()
        self.list.setFlow(QListView.Flow.LeftToRight)
        self.list.setWrapping(True)
        self.list.setResizeMode(QListView.ResizeMode.Adjust)
        self.list.setSpacing(8)
        self.list.setIconSize(QSize(130, 170))
        self.list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.list.setDragDropMode(QAbstractItemView.DragDropMode.InternalMove)
        self.list.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.list.itemDoubleClicked.connect(self._view)

        self.hint = label("Loading pages...", "muted")
        self.save_btn = button("Save new PDF", self.accept, "accent")
        self.save_btn.setEnabled(False)
        tools = boxed(QHBoxLayout,
                      button("View page", lambda: self._view(self.list.currentItem())),
                      button("← Move", lambda: self._move(-1)), button("Move →", lambda: self._move(1)),
                      button("Rotate left", lambda: self._rotate(-90)),
                      button("Rotate right", lambda: self._rotate(90)),
                      button("Delete", self._delete), 1,
                      button("Cancel", self.reject), self.save_btn)
        lay = QVBoxLayout(self)
        lay.addWidget(self.hint)
        lay.addWidget(self.list, 1)
        lay.addWidget(tools)

        self.thumb.connect(self._add)
        self.loaded.connect(self._loaded)
        self.finished.connect(lambda _r: self.closed.set())
        threading.Thread(target=self._load, daemon=True).start()

    def _load(self):
        try:
            fitz = import_pymupdf()
            doc = open_pdf(fitz, self.path)
            try:
                for i, page in enumerate(doc):
                    if self.closed.is_set():
                        return
                    zoom = 170 / max(page.rect.width, page.rect.height)
                    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
                    self.thumb.emit(i, pix.tobytes("png"))
            finally:
                doc.close()
            self.loaded.emit("")
        except Exception as exc:                    # noqa: BLE001
            try:
                self.loaded.emit(str(exc))
            except RuntimeError:                    # window already gone
                pass

    def _add(self, index, data):
        pixmap = QPixmap()
        pixmap.loadFromData(data)
        item = QListWidgetItem(QIcon(pixmap), f"Page {index + 1}")
        item.setData(Qt.ItemDataRole.UserRole, (index, 0))
        item.setData(Qt.ItemDataRole.UserRole + 1, pixmap)
        item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsDropEnabled)   # never drop one page "into" another
        item.setSizeHint(QSize(220, 186))           # room for "Page 10" when selected
        self.list.addItem(item)

    def _loaded(self, error):
        if error:
            self.hint.setText(f"Could not open this PDF: {error}")
        else:
            self.hint.setText("Double-click a page to read it. Drag to reorder, or select pages to rotate or delete.")
            self.save_btn.setEnabled(self.list.count() > 0)

    def _view(self, item):
        if item is None:                            # nothing clicked yet: start at the top
            item = self.list.item(0)
        if item is None:
            return
        try:
            viewer = PageViewer(self, self.path, self.pages(), self.list.row(item))
        except Exception as exc:                    # noqa: BLE001
            return self.hint.setText(f"Could not show this page: {exc}")
        viewer.exec()
        viewer.deleteLater()

    def _rotate(self, degrees):
        for item in self.list.selectedItems():
            index, turn = item.data(Qt.ItemDataRole.UserRole)
            turn = (turn + degrees) % 360
            item.setData(Qt.ItemDataRole.UserRole, (index, turn))
            original = item.data(Qt.ItemDataRole.UserRole + 1)
            item.setIcon(QIcon(original.transformed(QTransform().rotate(turn))))

    def _delete(self):
        chosen = self.list.selectedItems()
        if len(chosen) >= self.list.count() and chosen:
            self.hint.setText("A PDF needs at least one page.")
            return
        for item in chosen:
            self.list.takeItem(self.list.row(item))

    def _move(self, step):
        rows = sorted((self.list.row(i) for i in self.list.selectedItems()), reverse=step > 0)
        if not rows or not 0 <= rows[0] + step < self.list.count():
            return
        for row in rows:
            item = self.list.takeItem(row)
            self.list.insertItem(row + step, item)
            item.setSelected(True)

    def pages(self):
        return [self.list.item(i).data(Qt.ItemDataRole.UserRole) for i in range(self.list.count())]


class NavItem(Tile):
    """Slim sidebar row: icon + tool name. Same animation and colours as Tile."""

    def __init__(self, icon, title, tag):
        super().__init__(icon, title, tag)
        self.setFixedHeight(34)
        self.setMinimumWidth(0)
        self.setToolTip(tag)

    def paintEvent(self, event):
        a = self.active_t
        fading = self.hover_anim.state() == QAbstractAnimation.State.Running
        h = self.hover_t if (self.underMouse() or fading) else 0.0   # never stays stuck on
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        shape = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        glow = accent_glow()
        if a > 0.01 or h > 0.01:
            base = mix(C["card"], C["hover"], h)
            fill = QLinearGradient(shape.topLeft(), shape.bottomRight())
            fill.setColorAt(0.0, mix(base, glow, a))
            fill.setColorAt(1.0, mix(base, ACCENT, a))
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(fill)
            p.drawRoundedRect(shape, 10, 10)
        draw_icon(p, self.icon_key, QRectF(12, 8, 18, 18), mix(ACCENT, "#ffffff", a))
        font = p.font()
        font.setPixelSize(13)
        font.setBold(a > 0.5)
        p.setFont(font)
        p.setPen(mix(C["text"], "#ffffff", a))
        label_rect = QRectF(40, 0, self.width() - 48, self.height())
        shown = QFontMetrics(font).elidedText(self.title, Qt.TextElideMode.ElideRight, int(label_rect.width()))
        p.drawText(label_rect, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, shown)


class DocumentsPage(BasePage):
    KIND = "Document"

    def __init__(self, app):
        super().__init__(app, "Document Tools", "")
        self.tool = None
        self.files: list[Path] = []
        self.tour_preview = False                   # while a tool tour runs, show the options even with no file
        self.tour_parts = {}
        self.tour_btn = button("▶  Show me how", self._start_tool_tour, "quiet")
        self.tour_btn.setToolTip("A short guided tour of this tool")
        self.top.addWidget(boxed(QHBoxLayout, 1, self.tour_btn))
        self.top.addSpacing(8)
        self.suggest_text = label("", wrap=True)
        row_box = boxed(QHBoxLayout, spacing=10, margins=(0, 0, 0, 0))
        self.suggest_row = row_box.layout()
        self.suggest_box = boxed(QVBoxLayout, self.suggest_text, row_box, name="banner",
                                 spacing=10, margins=(18, 14, 18, 14))
        self.suggest_box.hide()
        self.top.addWidget(self.suggest_box)
        self.top.addSpacing(8)
        self._build_picker()
        self._build_inputs()
        self.stop = threading.Event()
        self.build_footer("Convert", self._start, cancel_cmd=self._cancel_batch)
        self.info_timer = QTimer(self)
        self.info_timer.setSingleShot(True)
        self.info_timer.setInterval(250)
        self.info_timer.timeout.connect(self._update_file_info)
        self.single_edit.textChanged.connect(lambda _t: self.info_timer.start())
        self.single_edit.textChanged.connect(lambda _t: self.refresh_ready())
        self.setAcceptDrops(True)
        self.viewport().setAcceptDrops(True)
        for edit in self.findChildren(QLineEdit):   # let file drops reach the page
            edit.setAcceptDrops(False)
        QShortcut(QKeySequence(QKeySequence.StandardKey.Paste), self, self._paste_files)
        start = app.store.get("last_tool", "pdf2word")
        self.select_tool(start if start in TOOL_BY_KEY else "pdf2word")

    def _build_picker(self):
        """Tools live in a left sidebar (grouped) that stays put while the page scrolls."""
        side = self.side = QFrame(self.viewport())          # child of the viewport, so it doesn't scroll
        side.setObjectName("card")
        side.setFixedWidth(220)
        lay = QVBoxLayout(side)
        lay.setContentsMargins(10, 12, 6, 12)
        lay.setSpacing(8)
        inner = self.side_inner = QWidget()
        inner.setObjectName("navinner")
        il = QVBoxLayout(inner)
        il.setContentsMargins(0, 0, 4, 0)
        il.setSpacing(2)
        self.tiles = {}
        self._nav_groups = []                       # (header label, [(key, item)])
        for name, keys in TOOL_GROUPS:
            head = label(name, "field")
            head.setContentsMargins(6, 0, 0, 0)
            il.addSpacing(6)
            il.addWidget(head)
            rows = []
            for key in keys:
                t = TOOL_BY_KEY[key]
                item = NavItem(key, t["title"], t["tag"])
                item.clicked.connect(lambda _c=False, k=key: self.select_tool(k))
                il.addWidget(item)
                self.tiles[key] = item
                rows.append((key, item))
            self._nav_groups.append((head, rows))
        il.addStretch(1)
        scroll = QScrollArea()                      # only scrolls on a very short window
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setWidget(inner)
        scroll.setStyleSheet("QScrollArea { background: transparent; border: none; } "
                             "#navinner { background: transparent; }")
        lay.addWidget(scroll, 1)
        # full-width layout: drop the side stretches; an empty gap keeps room for the sidebar
        for i in reversed(range(self.outer.count())):
            if self.outer.itemAt(i).spacerItem() is not None:
                self.outer.takeAt(i)
        self.column.setMaximumWidth(16777215)
        gap = QWidget()
        gap.setFixedWidth(220)
        self.outer.insertWidget(0, gap, 0, Qt.AlignmentFlag.AlignTop)
        self.outer.setSpacing(24)
        side.show()
        self._place_side()

    def _place_side(self):
        side = getattr(self, "side", None)
        if side is None:
            return
        want = 12 + self.side_inner.sizeHint().height() + 12 + 28      # a little slack: no needless scrollbar
        side.setGeometry(20, 16, 220, int(max(240, min(want, self.viewport().height() - 32))))
        side.raise_()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._place_side()

    def showEvent(self, event):
        super().showEvent(event)
        self._place_side()

    def _build_inputs(self):
        # single file
        self.single_edit = line_edit()              # holds the chosen path, never shown
        self.single_edit.setParent(self)
        self.single_edit.hide()
        self.single_label = label("PDF FILE", "field")
        self.remove_btn = button("✕", self._clear_single)
        self.remove_btn.setToolTip("Remove this file")
        self.remove_btn.setFixedWidth(46)
        self.remove_btn.setMinimumHeight(42)
        self.remove_btn.hide()
        self.single_edit.textChanged.connect(lambda t: self.remove_btn.setVisible(bool(t.strip())))
        self.file_info = label("", wrap=True)
        self.file_badge = FileBadge()
        self.file_badge.hide()
        self.info_row = boxed(QHBoxLayout, self.file_badge, self.file_info, self.remove_btn, spacing=10)
        self.info_row.layout().setStretch(1, 1)
        self.hint_btn = button("", self._switch_to_hint, "link")
        self.hint_key = ""
        self.drop_zone = DropZone()
        self.drop_zone.clicked.connect(lambda _c=False: self._browse_single())
        self.single_box = boxed(QVBoxLayout, self.single_label, self.drop_zone,
                                self.info_row, self.hint_btn, spacing=8)
        self.inner.addWidget(self.single_box)

        # multiple files
        self.multi_label = label("FILES", "field")
        self.clear_btn = button("Clear all", self._clear_files)
        self.add_btn = button("+ Add files", self._add_files, "accent")
        head = boxed(QHBoxLayout, self.multi_label, 1, self.clear_btn, self.add_btn)
        files_holder = QWidget()
        self.files_layout = QVBoxLayout(files_holder)
        self.files_layout.setContentsMargins(0, 0, 0, 0)
        self.files_layout.setSpacing(6)
        self.multi_box = boxed(QVBoxLayout, head, files_holder, spacing=8)
        self.inner.addWidget(self.multi_box)

        # per-tool options
        self.opts = {}
        self.img_fmt = Segmented(["PNG", "JPG"])
        self.dpi = combo(["72 dpi (screen)", "150 dpi (good)", "200 dpi", "300 dpi (print)"])
        self.dpi.setCurrentIndex(1)
        self.opts["pdf2img"] = boxed(QHBoxLayout, stacked("IMAGE FORMAT", self.img_fmt),
                                     stacked("RESOLUTION", self.dpi), 1, spacing=26)
        self.pagesize = combo(["Fit to image", "A4"])
        self.img_name, self.merge_name = line_edit(), line_edit()
        self.auto_names = {"img2pdf": "", "merge": ""}   # last name filled in by the app
        self.number_after = {key: MarksPanel(False, lambda: None) for key in ("img2pdf", "merge", "office2pdf")}

        def numbering(key):
            return section("hash", "Page numbers", "Optional: number the pages of the finished PDF.",
                           self.number_after[key].frame)
        self.opts["img2pdf"] = boxed(QVBoxLayout, boxed(QHBoxLayout, stacked("PAGE SIZE", self.pagesize),
                                                       stacked("OUTPUT FILE NAME", self.img_name), spacing=26),
                                     numbering("img2pdf"), spacing=14)
        self.opts["merge"] = boxed(QVBoxLayout, stacked("OUTPUT FILE NAME", self.merge_name),
                                   numbering("merge"), spacing=14)
        self.opts["office2pdf"] = numbering("office2pdf")

        self.pages_label = label("", "field", wrap=True)
        self.pages_edit = line_edit("e.g.  1-3, 5, 8-")
        self.separate = CheckBox("Save every selected page as a separate PDF")
        self.opts["split"] = boxed(QVBoxLayout, self.pages_label, self.pages_edit, self.separate, spacing=8)

        self.level = Segmented(list(LEVEL_HINTS))
        self.level.set_value("Balanced")
        self.level_hint = label(LEVEL_HINTS["Balanced"], "muted", wrap=True)
        self.level.changed.connect(lambda v: self.level_hint.setText(LEVEL_HINTS[v]))
        self.opts["compress"] = boxed(QVBoxLayout, label("COMPRESSION LEVEL", "field"),
                                      self.level, self.level_hint, spacing=6)

        self.im_size = combo(["Original size", "75%", "50%", "25%", "Max 1920 px", "Max 1280 px", "Max 800 px"])
        self.im_fmt = combo(["Keep original", "JPG", "PNG", "WEBP", "SVG"])
        self.im_quality = combo(["High (90)", "Good (80)", "Small file (60)"])
        self.im_quality.setCurrentIndex(1)
        self.opts["imgtools"] = boxed(QVBoxLayout, boxed(QHBoxLayout, stacked("SIZE", self.im_size),
                                                         stacked("FORMAT", self.im_fmt),
                                                         stacked("QUALITY", self.im_quality), 1, spacing=26),
                                      label("PNG is lossless, so quality only changes JPG and WEBP. Pictures are never made bigger. "
                                            "SVG files can be opened and turned into pictures. Choosing SVG "
                                            "places your picture inside an SVG file; it is not redrawn as "
                                            "vector shapes.", "muted", wrap=True), spacing=10)
        self.mc_fmt = combo(["MP3 (audio)", "M4A (audio)", "MP4 (video, re-compressed)"])
        self.mc_start, self.mc_end = line_edit("e.g. 0:30"), line_edit("e.g. 1:45")
        self.mc_quality = combo(["Smaller file", "Balanced", "Best quality"])
        self.mc_quality.setCurrentText("Balanced")
        self.mc_quality_box = stacked("VIDEO QUALITY", self.mc_quality)
        self.mc_hint = label("", "muted", wrap=True)
        self.mc_fmt.currentTextChanged.connect(lambda _t: self._sync_mediaconv())
        self.opts["mediaconv"] = boxed(QVBoxLayout, boxed(QHBoxLayout, stacked("CONVERT TO", self.mc_fmt),
                                                          stacked("START (optional)", self.mc_start),
                                                          stacked("END (optional)", self.mc_end),
                                                          self.mc_quality_box, 1, spacing=26),
                                       self.mc_hint, spacing=10)
        self._sync_mediaconv()

        self.mark_text = line_edit("e.g. DRAFT or CONFIDENTIAL")
        self.mark_strength = Segmented(["Light", "Medium", "Strong"])
        self.mark_strength.set_value("Medium")
        self.marks_full = MarksPanel(True, lambda: self.refresh_ready())
        mark_row = boxed(QHBoxLayout, stacked("WORDING", self.mark_text),
                         stacked("STRENGTH", self.mark_strength), spacing=16)
        mark_row.layout().setStretch(0, 1)
        self.logo_edit = line_edit("No logo chosen")
        self.logo_edit.setReadOnly(True)
        self.logo_edit.setText(self.app.store.get("logo_path", ""))
        logo_row = boxed(QHBoxLayout, self.logo_edit, nav_button("✕", "Remove logo", lambda: self._set_logo("")),
                         button("Choose logo", self._pick_logo, "accent"), spacing=10)
        self.logo_pos = PositionPicker(["Top right", "Top left", "Bottom right", "Bottom left", "Center"])
        self.logo_size = Segmented(["Small", "Medium", "Large"])
        self.logo_size.set_value("Medium")
        place_row = boxed(QHBoxLayout, stacked("POSITION", self.logo_pos), stacked("SIZE", self.logo_size), 1,
                          spacing=32)
        logo_panel = section("pdf2img", "Logo", "Put your logo on every page.", logo_row, place_row)
        text_panel = section("text", "Text watermark", "A word such as DRAFT or CONFIDENTIAL on every page.", mark_row)
        number_panel = section("hash", "Page numbers", "Number every page. Skip the cover if you like.",
                               self.marks_full.numbers_box)
        hf_panel = section("header", "Header & footer", "Repeat a line of text at the top or bottom of every page.",
                           self.marks_full.hf_box)
        self.stamp = None                                       # placement made by hand (see StampDialog)
        self.stamp_note = label("", "hint", wrap=True)
        self.stamp_reset = button("Reset", self._reset_stamp)
        self.stamp_btn = button("Place on page", self._place_stamp, "accent", 170)
        self.stamp_btn.setMinimumHeight(44)
        hand_row = section("move", "Place it yourself", self.stamp_note, right=boxed(
            QHBoxLayout, self.stamp_reset, self.stamp_btn, spacing=10))
        self.tour_parts = {"logo": logo_panel, "text": text_panel, "hand": hand_row, "numbers": number_panel,
                           "headfoot": hf_panel}
        self.opts["watermark"] = boxed(QVBoxLayout, label("Pick at least one. You can mix them all.", "muted"),
                                       logo_panel, text_panel, hand_row, number_panel, hf_panel, spacing=12)
        for signal in (self.mark_text.textChanged, self.logo_edit.textChanged):
            signal.connect(lambda *_a: self.refresh_ready())    # the button follows what is chosen
        for signal in (self.mark_text.textChanged, self.logo_edit.textChanged):
            signal.connect(lambda *_a: self._reset_stamp())     # a new logo or new words need a new placement
        self._sync_stamp_ui()

        self.pw, self.pw2 = line_edit(password=True), line_edit(password=True)
        self.unlock_pw = line_edit("Type the password you use to open this PDF", password=True)
        show = CheckBox("Show password")
        show.toggled.connect(self._toggle_pw)
        pair = boxed(QHBoxLayout, stacked("PASSWORD", self.pw), stacked("REPEAT PASSWORD", self.pw2), spacing=26)
        self.opts["protect"] = boxed(QVBoxLayout, pair, show, spacing=10)
        self.opts["unlock"] = stacked("CURRENT PASSWORD", self.unlock_pw)
        for frame in self.opts.values():
            frame.hide()
            self.inner.addWidget(frame)

        self.out_edit = line_edit()
        self.out_edit.setText(self.app.store.get("default_folder") or self.app.store.get("doc_out", DEFAULT_FOLDER))
        self.inner.addWidget(path_block("SAVE TO FOLDER", self.out_edit,
                                        lambda: self.browse_folder(self.out_edit)))
        self.name_edit = line_edit("File name")
        self._name_for = None                       # which file the box was last filled in for
        self.name_block = stacked("FILE NAME  ·  change it if you want a different name", self.name_edit)
        self.inner.addWidget(self.name_block)

    NAME_FREE = ("merge", "img2pdf", "pdf2img")      # these already name their result, or make many files

    def _custom_name(self, key, files):
        """The name the person typed, if it applies to this job (one file, one result file)."""
        if key in self.NAME_FREE or len(files) != 1:
            return ""
        text = self.name_edit.text().strip()
        return "" if text == files[0].stem else text   # unchanged = keep the normal name

    def _only_file(self):
        """The one file that is selected, or None (nothing chosen yet, or several files)."""
        if self.tool.get("multi"):
            return self.files[0] if len(self.files) == 1 else None
        raw = clean_path(self.single_edit.text())
        return Path(raw) if raw and Path(raw).is_file() else None

    def _sync_name_block(self):
        one = self._only_file() if not self._missing_file() else None
        show = (one is not None or self.tour_preview) and self.tool["key"] not in self.NAME_FREE
        self.name_block.setVisible(show)
        current = str(one) if one else None
        if current != self._name_for:               # a different file: start from its own name
            self._name_for = current
            self.name_edit.setText(one.stem if one else "")

    def _sync_mediaconv(self):
        """The video quality choice only matters for MP4, so it only shows then."""
        video = self.mc_fmt.currentText().startswith("MP4")
        self.mc_quality_box.setVisible(video)
        self.mc_hint.setText("MP4 re-encodes the video, so the new file can be smaller or larger than the "
                             "original. Leave start and end empty to convert the whole file." if video else
                             "Leave start and end empty to convert the whole file.")

    def select_tool(self, key):
        if self.tool and key == self.tool["key"]:
            return
        tool = self.tool = TOOL_BY_KEY[key]
        self.suggest_box.hide()
        self.app.store.set("last_tool", key)
        if hasattr(self, "name_edit"):
            self.name_edit.clear()                  # a name typed for one tool should not follow to the next
            self._name_for = None
        self.setUpdatesEnabled(False)               # one repaint for the whole change
        for k, tile in self.tiles.items():
            tile.set_active(k == key)
        self.title_label.setText(tool["title"])
        self.subtitle_label.setText(tool["desc"])
        self.subtitle_label.show()
        multi = bool(tool.get("multi"))
        self.single_box.setVisible(not multi)
        self.multi_box.setVisible(multi)
        for edit in (self.pw, self.pw2, self.unlock_pw):
            edit.clear()
        self.pages_label.setText("PAGES TO EXTRACT  ·  e.g. 1-3, 5, 8-   (empty = all pages)")
        self.reset_footer()
        self.set_primary_text(tool["action"])
        if multi:
            self.files = [f for f in self.files if f.suffix.lower() in tool["exts"]]
            self._render_files()
        else:
            self.single_label.setText(tool["label"])
            self.drop_zone.set_title(f"Drop {tool['accepts'].split(',')[0]} here"
                                     if key != "office2pdf" else "Drop a document here")
            self._update_file_info()
        self.refresh_ready()
        self.setUpdatesEnabled(True)

    def missing_input(self) -> str:
        need = self._missing_file()
        if not need and self.tool["key"] == "watermark" and not (
                self.mark_text.text().strip() or self.logo_edit.text().strip() or self.marks_full.options()):
            return "First, add a logo, text, page numbers, a header or a footer."
        return need

    def _missing_file(self) -> str:
        tool = self.tool
        if tool.get("multi"):
            if not self.files:
                return "First, add a file."
            if tool["key"] == "merge" and len(self.files) < 2:
                return "Add at least two PDFs to merge."
            return ""
        text = clean_path(self.single_edit.text())
        if not text:
            return "First, choose a file."
        path = Path(text)
        if not path.is_file() or path.suffix.lower() not in tool["exts"]:
            return f"First, choose {tool['accepts']}."
        return ""

    def _start_tool_tour(self):
        self.app.start_tour(self.tool["key"])

    def clear_inputs(self):
        if self.tool.get("multi"):
            self.files.clear()
            self._render_files()
        else:
            self._clear_single()
        if hasattr(self, "name_edit"):
            self.name_edit.clear()
        self.suggest_box.hide()

    # -- a file dropped on the wrong tool: offer the right one --
    def _suggest_tool(self, paths):
        suffix = paths[0].suffix.lower()
        current = self.tool["key"]
        keys = [k for k in SUGGEST_ORDER if k != current and suffix in TOOL_BY_KEY[k].get("exts", ())]
        keys += [t["key"] for t in TOOLS if t["key"] != current and t["key"] not in keys
                 and suffix in t.get("exts", ())]
        keys = keys[:3]
        if not keys:
            return False
        kind = KIND_WORDS.get(suffix, f"{suffix.lstrip('.').upper()} file")
        article = "an" if kind[0] in "AEIOU" else "a"
        clear_layout(self.suggest_row)
        self.suggest_text.setText(f"That looks like {article} {kind}, and {self.tool['title']} can't use it. "
                                  "Do you want one of these tools instead?")
        for k in keys:
            self.suggest_row.addWidget(button(TOOL_BY_KEY[k]["title"],
                                              lambda _c=False, k=k, p=list(paths): self._switch_and_take(k, p),
                                              "accent"))
        self.suggest_row.addWidget(button("No thanks", self.suggest_box.hide))
        self.suggest_row.addStretch(1)
        self.suggest_box.show()
        return True

    def _switch_and_take(self, key, paths):
        self.suggest_box.hide()
        self.select_tool(key)
        self._take_files(paths)

    def tool_tour(self, key):
        """(widgets to light up, note) for each step of a guided tour of one document tool."""
        tool = TOOL_BY_KEY[key]
        texts, tip = TUTORIALS.get(key, ([], ""))
        skip = ("save folder", "file name", "print")
        mid = [t for t in texts[1:-1] if not any(s in t.lower() for s in skip)]

        def block(widget):
            return lambda: [widget.parentWidget().parentWidget()]
        add = (lambda: [self.multi_box if self.tool.get("multi") else self.single_box],
               (texts[0] if texts else "Add your file here.") + " You can also drag a file in or press Ctrl+V.")
        folder = (block(self.out_edit), "Your finished file is saved in this folder.")
        name = (lambda: [self.name_block], "Want a different file name? Type it here. Leave it to keep the original.")
        go = (lambda: [self.primary_btn], (texts[-1] if texts else "Click this to start."))
        if key == "watermark":
            p = self.tour_parts
            middle = [
                (lambda: [p["logo"]], "Logo: choose a picture, click a dot on the little page for where it goes, "
                                      "then pick a size."),
                (lambda: [p["text"]], "Text: type a word such as DRAFT and choose how strong it looks."),
                (lambda: [p["hand"]], "Want full control? Place on page lets you drag, resize and fade it by hand."),
                (lambda: [p["numbers"]], "Page numbers: pick the style and the spot. Tick Don't number the first "
                                         "page for a cover."),
                (lambda: [p["headfoot"]], "A header or footer line repeats at the top or bottom of every page."),
            ]
        elif key in self.opts:
            middle = [(lambda: [self.opts.get(key)], " ".join(mid + ([tip] if tip else [])) or "Choose your options here.")]
        else:
            middle = []
            if mid or tip:
                go = (go[0], " ".join(mid + [go[1]] + ([tip] if tip else [])))
        return [(lambda: [self.tiles[key]], tool["desc"]), add, *middle, folder, name, go]

    def refresh_ready(self):
        super().refresh_ready()
        ready = not self._missing_file() or self.tour_preview      # options appear once there's a file
        for key, frame in self.opts.items():
            frame.setVisible(ready and key == self.tool["key"])
        self._sync_name_block()

    # -- drag and drop (anywhere on the Documents page) --
    def dragEnterEvent(self, event):
        if any(u.isLocalFile() for u in event.mimeData().urls()):
            event.acceptProposedAction()
            self.drop_zone.set_over(True)

    def dragMoveEvent(self, event):
        event.acceptProposedAction()

    def dragLeaveEvent(self, event):
        self.drop_zone.set_over(False)

    def dropEvent(self, event):
        self.drop_zone.set_over(False)
        paths = [Path(u.toLocalFile()) for u in event.mimeData().urls() if u.isLocalFile()]
        paths = [p for p in paths if p.is_file()]
        if not paths:
            return self.set_status("Drop files, not folders.", "err")
        event.acceptProposedAction()
        self._take_files(paths)

    def _paste_files(self):
        """Ctrl+V: accepts copied files, file paths, or a picture such as a screenshot."""
        data = QApplication.clipboard().mimeData()
        paths = [Path(u.toLocalFile()) for u in data.urls() if u.isLocalFile()]
        if not paths and data.hasImage():           # screenshot or "Copy image"
            if ".png" not in self.tool["exts"]:
                return self.set_status(f"You pasted a picture, but {self.tool['title']} needs "
                                       f"{self.tool['accepts']}. Use Images → PDF or Extract Text.", "err")
            folder = Path(tempfile.mkdtemp(prefix="toolbox_paste_"))
            atexit.register(shutil.rmtree, folder, ignore_errors=True)
            picture = folder / f"Pasted image {datetime.now():%Y-%m-%d %H%M%S}.png"
            if not QApplication.clipboard().image().save(str(picture), "PNG"):
                return self.set_status("That picture could not be pasted.", "err")
            paths = [picture]
        if not paths:
            paths = [Path(clean_path(line)) for line in data.text().splitlines() if clean_path(line)]
        paths = [p for p in paths if p.is_file()]
        if not paths:
            return self.set_status("Nothing to paste. Copy a file, its path or a picture first.", "err")
        if not self.busy:
            self.reset_footer()
        self._take_files(paths)

    def _take_files(self, paths):
        self.suggest_box.hide()
        if not self.tool.get("multi"):
            exts = self.tool.get("exts")
            if exts and paths[0].suffix.lower() not in exts and self._suggest_tool(paths):
                return
            self.single_edit.setText(str(paths[0]))
            return self._update_file_info()
        good = [p for p in paths if p.suffix.lower() in self.tool["exts"]]
        if not good and self._suggest_tool(paths):
            return
        self.files += [p for p in good if p not in self.files]
        self._render_files()
        if len(good) < len(paths):
            self.set_status(f"Skipped {len(paths) - len(good)} file(s) that {self.tool['title']} "
                            f"can't use. It needs {self.tool['accepts']}.", "err")

    def _toggle_pw(self, show):
        mode = QLineEdit.EchoMode.Normal if show else QLineEdit.EchoMode.Password
        for edit in (self.pw, self.pw2, self.unlock_pw):
            edit.setEchoMode(mode)

    def _clear_single(self):
        self.single_edit.clear()
        self.info_timer.stop()
        self._update_file_info()                    # hides the green line and any hint
        self.pages_label.setText("PAGES TO EXTRACT  ·  e.g. 1-3, 5, 8-   (empty = all pages)")
        self.pages_edit.clear()
        if not self.busy:                           # not while a job is running
            self.reset_footer()

    def _sync_stamp_ui(self):
        by_hand = self.stamp is not None
        for widget in (self.logo_pos, self.logo_size, self.mark_strength):
            widget.setEnabled(not by_hand)
        self.stamp_note.setText("✓ Placed by hand. Position, Size and Strength above are off." if by_hand
                                else "Drag your logo or text on the page, resize it and set how see-through it is.")
        self.stamp_btn.setText("Edit placement" if by_hand else "Place on page")
        self.stamp_reset.setVisible(by_hand)

    def _reset_stamp(self):
        if self.stamp is not None:
            self.stamp = None
            self._sync_stamp_ui()

    def _place_stamp(self):
        if not self.files:
            return self.set_status("Add a PDF first.", "err")
        text, logo_path = self.mark_text.text().strip(), self.logo_edit.text().strip()
        if not (text or logo_path):
            return self.set_status("Add a logo or some text first, then place it.", "err")
        logo = None
        if logo_path:
            logo = QImage(logo_path)
            if logo.isNull():
                return self.set_status("That logo could not be opened. Choose a PNG or JPG.", "err")
            if max(logo.width(), logo.height()) > 800:
                logo = logo.scaled(800, 800, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        strength = {"Light": 0.15, "Medium": 0.3, "Strong": 0.5}[self.mark_strength.currentText()]
        where = self.logo_pos.currentText()
        quick = {"logo_pos": where, "logo_opacity": strength if where == "Center" else 1.0, "text_opacity": strength,
                 "logo_width": {"Small": 0.12, "Medium": 0.2, "Large": 0.3}[self.logo_size.currentText()]}
        try:
            dialog = StampDialog(self, self.files[0], logo, text, self.stamp, quick)
        except Exception as exc:                    # noqa: BLE001
            return self.set_status(f"Could not open this PDF: {exc}", "err")
        if dialog.exec():
            self.stamp = dialog.state()
            self._sync_stamp_ui()
        dialog.deleteLater()

    def _set_logo(self, path):
        self.logo_edit.setText(path)
        self.app.store.set("logo_path", path)       # remembered for next time

    def _pick_logo(self):
        path, _ = QFileDialog.getOpenFileName(self, "Choose your logo", "",
                                              "Images (*.png *.jpg *.jpeg *.bmp)")
        if path:
            self._set_logo(str(Path(path)))

    def _switch_to_hint(self):
        self.select_tool(self.hint_key)

    def _show_info(self, text="", tone=""):
        self.file_info.setText(text)
        restyle(self.file_info, "tone", tone)
        self.file_info.setVisible(bool(text))
        self.info_row.setVisible(bool(text))        # an empty row would still take up space
        self.file_badge.setVisible(tone == "ok")
        self.drop_zone.setVisible(tone != "ok")

    def _update_file_info(self):
        self.hint_btn.hide()
        if self.tool.get("multi"):
            return
        text = clean_path(self.single_edit.text())
        if not text:
            return self._show_info()
        path = Path(text)
        if not path.is_file():
            return self._show_info("File not found. Please choose it again.", "err")
        ext = path.suffix.lower()
        if ext not in self.tool["exts"]:
            self._show_info(f"'{path.name}' is a {ext.lstrip('.').upper() or 'unknown'} file, "
                            f"but {self.tool['title']} needs {self.tool['accepts']}.", "err")
            better = [t for t in TOOLS if ext in t["exts"]] if ext != ".pdf" else []
            if better:
                self.hint_key = better[0]["key"]
                self.hint_btn.setText(f"Switch to {better[0]['title']} →")
                self.hint_btn.show()
            return
        size = fmt_size(path.stat().st_size)
        self.file_badge.set_path(path)
        self._show_info(f"✓  {path.name}   ·   {size}", "ok")
        if ext == ".pdf":                           # count pages off the UI thread
            threading.Thread(target=self._count_pages, args=(path, size), daemon=True).start()

    def _count_pages(self, path, size):
        try:
            fitz = import_pymupdf()
            doc = fitz.open(str(path))
            locked, pages = doc.needs_pass, (None if doc.needs_pass else doc.page_count)
            doc.close()
        except Exception:                          # noqa: BLE001
            return
        self.ui(self._apply_pages, path, size, pages, locked)

    def _apply_pages(self, path, size, pages, locked):
        current = clean_path(self.single_edit.text())
        if self.tool.get("multi") or not current or Path(current) != path:
            return
        extra = "password-protected" if locked else f"{pages} page{'s' if pages != 1 else ''}"
        self._show_info(f"✓  {path.name}   ·   {size}   ·   {extra}", "ok")
        if self.tool["key"] == "split" and pages:
            self.pages_label.setText(f"PAGES TO EXTRACT  ·  this PDF has {pages} pages.  "
                                     "e.g. 1-3, 5, 8-   (empty = all)")

    def _browse_single(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select a file", "", file_filter(self.tool))
        if path:
            self.single_edit.setText(str(Path(path)))
            self._update_file_info()

    def _add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "Select files", "", file_filter(self.tool))
        for p in paths:
            if Path(p) not in self.files:
                self.files.append(Path(p))
        self._render_files()

    def _clear_files(self):
        self.files.clear()
        self._render_files()

    def _move(self, index, delta):
        new = index + delta
        if 0 <= new < len(self.files):
            self.files[index], self.files[new] = self.files[new], self.files[index]
            self._render_files()

    def _remove(self, index):
        del self.files[index]
        self._render_files()

    def _suggest_name(self):
        """Name the output after the first file, unless the user typed their own."""
        key = self.tool["key"]
        if key not in self.auto_names:
            return
        edit = self.merge_name if key == "merge" else self.img_name
        if edit.text().strip() not in ("", self.auto_names[key]):
            return
        name = self.tool["default_name"]
        if self.files:
            name = f"{self.files[0].stem}{'_merged' if key == 'merge' else ''}.pdf"
        self.auto_names[key] = name
        edit.setText(name)

    def _render_files(self):
        self._suggest_name()
        self.refresh_ready()
        clear_layout(self.files_layout)
        title = self.tool.get("label", "FILES")
        self.clear_btn.setVisible(bool(self.files))
        self.add_btn.setVisible(bool(self.files))     # empty list: the drop area does this
        if not self.files:
            self.multi_label.setText(title)
            zone = DropZone()
            kind = {"img2pdf": "images", "office2pdf": "documents", "pdf2txt": "PDFs or images",
                    "imgtools": "images", "mediaconv": "audio or video files"}.get(self.tool["key"], "PDF files")
            zone.set_title(f"Drop {kind} here")
            zone.clicked.connect(lambda _c=False: self._add_files())
            self.files_layout.addWidget(zone)
            return
        self.multi_label.setText(f"{title}   ·   {len(self.files)} added")
        for i, path in enumerate(self.files):
            name = path.name if len(path.name) <= 62 else path.name[:59] + "..."
            try:
                size = fmt_size(path.stat().st_size)
            except OSError:
                size = "missing"
            up = button("↑", lambda i=i: self._move(i, -1))
            down = button("↓", lambda i=i: self._move(i, 1))
            up.setEnabled(i > 0)
            down.setEnabled(i < len(self.files) - 1)
            badge = FileBadge(32, 38)
            badge.set_path(path)
            badge.siblings = list(self.files)
            view = [button("View", lambda p=path: self._view_image(p))] if path.suffix.lower() in IMG_VIEW_EXTS else []
            self.files_layout.addWidget(boxed(
                QHBoxLayout, label(str(i + 1), "muted"), badge, label(name), 1, label(size, "muted"),
                *view, up, down, button("✕", lambda i=i: self._remove(i)),
                name="panel", margins=(12, 6, 8, 6)))

    def _view_image(self, path):
        images = [f for f in self.files if f.suffix.lower() in IMG_VIEW_EXTS]
        viewer = ImageViewer(self, images, images.index(path))
        viewer.exec()
        viewer.deleteLater()

    def _start(self):
        """Set up FFmpeg / Tesseract by itself first if this tool needs it, then run the job."""
        key = self.tool["key"]
        try:
            paths = list(self.files) if self.tool.get("multi") else [Path(clean_path(self.single_edit.text()))]
        except Exception:                           # noqa: BLE001
            paths = []
        if key == "mediaconv":
            return self.ensure_tool("ffmpeg", self._run_start)
        if key == "ocr" or (key == "pdf2txt" and any(f.suffix.lower() in IMG_EXTS for f in paths)):
            return self.ensure_tool("tesseract", self._run_start)
        self._run_start()

    def _run_start(self):
        tool, key = self.tool, self.tool["key"]
        out_text = clean_path(self.out_edit.text())
        out_dir = Path(out_text)
        if tool.get("multi"):
            files = list(self.files)
            if not files:
                return self.set_status("Please add at least one file first (drop it, click the box, or press Ctrl+V).", "err")
            if key == "merge" and len(files) < 2:
                return self.set_status("Add at least two PDFs to merge.", "err")
            missing = [f.name for f in files if not f.is_file()]
            if missing:
                return self.set_status(f"File not found: {missing[0]}", "err")
        else:
            raw = clean_path(self.single_edit.text())
            if not raw:
                return self.set_status("Please choose a file first (drop it, click the box, or press Ctrl+V).", "err")
            src = Path(raw)
            if not src.is_file():
                return self.set_status("That file could not be found. Please choose it again.", "err")
            if src.suffix.lower() not in tool["exts"]:
                return self.set_status(f"{tool['title']} needs {tool['accepts']}. "
                                       f"'{src.name}' is a different type of file.", "err")
            files = [src]
        if not out_text or not out_dir.is_dir():
            return self.set_status("Please select a valid output folder.", "err")

        opts = {}
        if key == "pdf2img":
            opts = {"img_fmt": self.img_fmt.value(), "dpi": self.dpi.currentText().split()[0]}
        elif key in ("img2pdf", "merge"):
            edit = self.merge_name if key == "merge" else self.img_name
            name = safe_name(edit.text(), tool["default_name"])
            if not name.lower().endswith(".pdf"):
                name += ".pdf"
            opts = {"out_name": name, "page_size": self.pagesize.currentText()}
        elif key == "split":
            opts = {"pages": self.pages_edit.text(), "separate": self.separate.isChecked()}
        elif key == "watermark":
            text = self.mark_text.text().strip()
            logo_path = self.logo_edit.text().strip()
            marks = self.marks_full.options()
            if not (text or logo_path or marks):
                return self.set_status("Choose a logo, type watermark text, or set up page numbers, a header or a footer.", "err")
            opts = {"text": text, "marks": marks,
                    "opacity": {"Light": 0.15, "Medium": 0.3, "Strong": 0.5}[self.mark_strength.currentText()]}
            if logo_path:
                where = self.logo_pos.currentText()
                # corner logos stay solid; a centred one is faded so the page stays readable
                logo = load_logo(logo_path, opts["opacity"] if where == "Center" else 1.0)
                if not logo:
                    return self.set_status("That logo could not be opened. Choose a PNG or JPG.", "err")
                opts.update(logo=logo[0], logo_ratio=logo[1], logo_pos=where,
                            logo_width={"Small": 0.12, "Medium": 0.2, "Large": 0.3}[self.logo_size.currentText()])
            if self.stamp:                          # placed by hand: pictures with their own spot and opacity
                items = []
                if logo_path and self.stamp.get("logo"):
                    mine = self.stamp["logo"]
                    got = load_logo(logo_path, mine["opacity"])
                    if not got:
                        return self.set_status("That logo could not be opened. Choose a PNG or JPG.", "err")
                    items.append({"data": got[0], "rect": mine["rect"]})
                if text and self.stamp.get("text"):
                    mine = self.stamp["text"]
                    ink = text_image(text, STAMP_COLORS[mine["color"]], STAMP_ANGLES[mine["angle"]])
                    items.append({"data": png_bytes(faded(ink, mine["opacity"])), "rect": mine["rect"]})
                opts.pop("logo", None)
                opts.update(custom=True, items=items, text="", pages_mode=self.stamp["pages"],
                            pages_text=self.stamp["range"])
        elif key == "compress":
            opts = {"level": self.level.value()}
        elif key == "imgtools":
            opts = {"size": self.im_size.currentText(), "fmt": self.im_fmt.currentText(),
                    "quality": int(re.search(r"\d+", self.im_quality.currentText()).group())}
        elif key == "mediaconv":
            try:
                start, end = parse_clock(self.mc_start.text()), parse_clock(self.mc_end.text())
            except ValueError as exc:
                return self.set_status(str(exc), "err")
            if start is not None and end is not None and end <= start:
                return self.set_status("The end time must be after the start time.", "err")
            opts = {"fmt": self.mc_fmt.currentText().split()[0], "start": start, "end": end,
                    "quality": self.mc_quality.currentText()}
        elif key == "protect":
            if not self.pw.text():
                return self.set_status("Please enter a password.", "err")
            if self.pw.text() != self.pw2.text():
                return self.set_status("The two passwords don't match.", "err")
            opts = {"password": self.pw.text()}
        elif key == "unlock":
            opts = {"password": self.unlock_pw.text()}

        if key == "organize":
            dialog = PageOrganizer(self, files[0])
            accepted = dialog.exec()
            opts = {"pages": dialog.pages()} if accepted else {}
            dialog.deleteLater()
            if not accepted:
                return

        if key == "sign":
            try:
                dialog = SignDialog(self, files[0])
            except Exception as exc:                # noqa: BLE001
                return self.set_status(f"Could not open this PDF: {exc}", "err")
            accepted = dialog.exec()
            opts = dialog.options() if accepted else {}
            dialog.deleteLater()
            if not accepted:
                return

        self.app.store.set("doc_out", str(out_dir))
        job = {"files": files, "out_dir": out_dir, "opts": opts, "stop": self.stop,
               "rename": self._custom_name(key, files),
               "marks": self.number_after[key].options() if key in self.number_after else None}
        name = files[0].name if len(files) == 1 else f"{len(files)} files"
        self.begin_busy("Working...")
        self.stop.clear()
        self.cancel_btn.setEnabled(True)
        self.cancel_btn.setVisible((bool(tool.get("batch")) and len(files) > 1) or key == "mediaconv")
        if tool.get("batch") and len(files) > 1:
            threading.Thread(target=self._batch_worker, args=(tool, job), daemon=True).start()
            return
        threading.Thread(target=self._worker, args=(key, job, f"{tool['title']}: {name}"), daemon=True).start()

    def _cancel_batch(self):
        self.stop.set()
        self.cancel_btn.setEnabled(False)
        self.set_status("Cancelling... the current file will finish first.")

    def _batch_worker(self, tool, job):
        """Convert the files one by one. A file that fails doesn't stop the others."""
        files, total = job["files"], len(job["files"])
        done, failed = [], []
        for i, src in enumerate(files):
            if self.stop.is_set():
                break
            prefix = f"[{i + 1}/{total}] {src.name}"
            self.ui(self.apply_progress, i / total, prefix)

            def report(frac, text, i=i, prefix=prefix):
                if self.stop.is_set():              # keep the "Cancelling..." message
                    return
                overall = None if frac is None else (i + frac) / total
                self.ui(self.apply_progress, overall, f"{prefix}\n{text}")
            try:
                result, _summary = getattr(DocOps, tool["key"])(dict(job, files=[src]), report)
                self._number_result(job, result)
                done.append((src, result))
            except Exception as exc:                # noqa: BLE001
                log_error(f"{tool['key']} failed on {src.name}", exc)
                failed.append(f"{src.name}: {exc}")
        self.ui(self._batch_done, tool["title"], job["out_dir"], done, failed, total - len(done) - len(failed))

    def _batch_done(self, title, out_dir, done, failed, skipped=0):
        for src, result in done:
            self.app.record(self.KIND, f"{title}: {src.name}", result.parent if result.is_file() else result,
                            result)
        message = f"Converted {len(done)} of {len(done) + len(failed) + skipped} files."
        if skipped:
            message = f"Cancelled. {message} {skipped} not started."
        if done:
            message += f"\nSaved to: {out_dir}"
        if failed:
            message += "\n\nFailed:\n" + "\n".join(failed[:8])
            if len(failed) > 8:
                message += f"\n...and {len(failed) - 8} more"
        self.finish(bool(done), message)
        if done:
            self.result_dir = str(out_dir)
            self.open_btn.show()
            self.app.toast.popup(True, f"Converted {len(done)} files, {len(failed)} failed.",
                                 str(done[0][1] if len(done) == 1 else out_dir))

    @staticmethod
    def _number_result(job, result):
        """"Add page numbers" ticked on Merge / Images -> PDF / Office -> PDF: number the finished PDF."""
        if job.get("marks") and result is not None and Path(result).suffix.lower() == ".pdf" and Path(result).is_file():
            number_pdf_file(Path(result), job["marks"])

    @staticmethod
    def _apply_name(result: Path, summary: str, wanted: str):
        """Give the finished file the name the person chose (never overwriting another file)."""
        stem = safe_name(wanted, result.stem)
        if stem.lower().endswith(result.suffix.lower()):
            stem = stem[:-len(result.suffix)] or result.stem
        new = unique_path(result.with_name(stem + result.suffix))
        if new != result:
            result.rename(new)
            summary = summary.replace(str(result), str(new)).replace(result.name, new.name)
        return new, summary

    def _worker(self, key, job, title):
        report = lambda frac, text: self.ui(self.apply_progress, frac, text)   # noqa: E731
        self._last_inputs = list(job.get("files") or [])
        try:
            result, summary = getattr(DocOps, key)(job, report)
            self._number_result(job, result)
            if job.get("rename") and result is not None and Path(result).is_file():
                result, summary = self._apply_name(Path(result), summary, job["rename"])
            self.ui(self.finish, True, summary, result, title)
        except ImportError as exc:
            name = getattr(exc, "name", "") or "a required package"
            pkg = {"fitz": "pymupdf", "pptx": "python-pptx"}.get(name, name)
            self.ui(self.finish, False, f"Missing package '{name}'. Run: pip install {pkg}")
        except Exception as exc:                   # noqa: BLE001
            log_error(f"{key} failed", exc)
            message, fix = friendly_error(exc)
            self.ui(self.finish, False, message, None, "", fix)


# --------------------------------------------------------------------------- #
# Page 2: Media Downloader
# --------------------------------------------------------------------------- #
class QueueItem(QFrame):
    """One link in the download queue, with its own progress bar."""

    def __init__(self, settings, on_remove):
        super().__init__()
        self.setObjectName("panel")
        self.settings, self.state = settings, "waiting"
        self.path = ""
        self.cancel = threading.Event()
        self.last_emit = 0.0
        self.name = label(settings["url"], "bold", wrap=True)
        self.name.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.info = label("Waiting...", "muted", wrap=True)
        self.bar = QProgressBar()
        self.bar.setTextVisible(False)
        self.bar.setRange(0, 1000)
        self.open_btn = button("Open file", self._open)
        self.open_btn.hide()
        self.retry_btn = button("Try again", lambda: None)
        self.retry_btn.hide()
        self.remove_btn = button("✕", lambda: on_remove(self))
        self.remove_btn.setToolTip("Cancel this download")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 10, 10, 12)
        self.update_btn = button("Update downloader", lambda: None)
        self.update_btn.hide()
        head = boxed(QHBoxLayout, self.name, self.open_btn, self.update_btn, self.retry_btn, self.remove_btn)
        head.layout().setStretch(0, 1)
        for w in (head, self.info, self.bar):
            lay.addWidget(w)

    def _open(self):
        if self.path and Path(self.path).is_file():
            view_file(self.window(), Path(self.path))
        else:
            open_path(str(self.settings["out_dir"]))


class MediaPage(BasePage):
    KIND = "Media"
    tour_preview = False                            # while a tour runs, show rows that wait for a link
    MAX_W = 16777215
    VIDEO, AUDIO = "Video (MP4)", "Audio only"
    DEFAULT_VIDEO_QUALITIES = ["Best available", "2160p · 4K", "1440p · 2K", "1080p · Full HD",
                               "720p · HD", "480p", "360p", "240p"]
    QUALITY_NAMES = {2160: "2160p · 4K", 1440: "1440p · 2K", 1080: "1080p · Full HD", 720: "720p · HD"}
    AUDIO_FORMATS = ["MP3 · works everywhere", "M4A · better quality", "WAV · lossless, large"]
    AUDIO_BITRATES = ["320 kbps · best", "256 kbps", "192 kbps · recommended",
                      "128 kbps · smaller", "96 kbps · smallest"]
    SUB_LANGS = {"English": "en.*", "Filipino / Tagalog": "tl,fil", "Spanish": "es.*", "French": "fr.*",
                 "German": "de.*", "Portuguese": "pt.*", "Indonesian": "id", "Japanese": "ja", "Korean": "ko",
                 "Chinese": "zh.*", "Hindi": "hi", "Arabic": "ar", "Russian": "ru"}
    SUB_HOW = ["Separate .srt file", "Put inside the video"]

    def __init__(self, app):
        super().__init__(app, "Media Downloader",
                         "Paste a link, pick video or audio, and choose the quality you want.")
        self.queue: list[QueueItem] = []
        self.lookups = {}                           # (url, whole playlist) -> (ok, text, thumb, qualities)
        self.looking = set()
        self.cards_by_link = {}                     # url -> (result shown, card, quality box)
        self.choice = {}                            # quality picked on each card
        self.slots = threading.Semaphore(3)         # at most three lookups at once
        self._is_list = False
        if not ffmpeg_available():
            text = label("ℹ  The first time you download, DocuHalo gets a small helper by itself (FFmpeg, about "
                         "110 MB). It makes audio files and the best video quality possible. It happens only once "
                         "and you don't need to do anything.", wrap=True)
            self.top.addWidget(boxed(QVBoxLayout, text, name="banner", margins=(18, 14, 18, 14)))
            self.top.addSpacing(16)
        self.clip_link = None
        self.top.addWidget(boxed(QHBoxLayout, 1, button("▶  Show me how", self._start_tour, "quiet")))
        self.top.addSpacing(8)
        self._build_form()
        self.build_footer("Download", self._start)
        self.refresh_ready()
        QApplication.clipboard().dataChanged.connect(self._on_clipboard)
        self.queue_head = boxed(QHBoxLayout, label("DOWNLOAD QUEUE", "field"), 1,
                                button("Clear finished", self._clear_finished))
        self.queue_head.hide()
        self.inner.addWidget(self.queue_head)
        holder = QWidget()
        self.queue_layout = QVBoxLayout(holder)
        self.queue_layout.setContentsMargins(0, 0, 0, 0)
        self.inner.addWidget(holder)

    def _build_form(self):
        self.check_timer = QTimer(self)             # waits until you stop typing
        self.check_timer.setSingleShot(True)
        self.check_timer.setInterval(600)
        self.check_timer.timeout.connect(self._check)
        self.clip_label = label("", wrap=False)
        self.clip_banner = boxed(QHBoxLayout, self.clip_label, 1,
                                 button("Add link", self._add_clip_link, "accent"),
                                 button("✕", self._dismiss_clip),
                                 name="banner", spacing=10, margins=(16, 8, 10, 8))
        self.clip_banner.hide()
        self.inner.addWidget(self.clip_banner)
        self.url_edit = line_edit("Paste one or more links here")
        self.url_edit.setMinimumHeight(54)
        self.url_edit.returnPressed.connect(self._retry)
        self.url_edit.textChanged.connect(lambda _t: self._on_url_changed())
        clear = button("✕", self._clear_link)
        clear.setToolTip("Remove this link")
        clear.setFixedWidth(46)
        clear.setMinimumHeight(42)
        clear.hide()
        self.url_edit.textChanged.connect(lambda t: clear.setVisible(bool(t.strip())))
        row = boxed(QHBoxLayout, self.url_edit, clear, button("Paste", self._paste, "accent", 90),
                    spacing=10)
        self.inner.addWidget(boxed(QVBoxLayout, label("VIDEO OR PLAYLIST LINKS  ·  separate several with spaces", "field"), row, spacing=6))

        cards = QWidget()                           # one card per link
        self.cards = QVBoxLayout(cards)
        self.cards.setContentsMargins(0, 0, 0, 0)
        self.cards.setSpacing(8)
        cards.hide()
        self.cards_box = cards
        self.inner.addWidget(cards)

        self.mode = Segmented([self.VIDEO, self.AUDIO])
        self.mode.changed.connect(self._on_mode)
        self.afmt = combo(self.AUDIO_FORMATS)
        self.afmt.currentTextChanged.connect(lambda v: self._on_audio_format(v))
        self.abit = combo(self.AUDIO_BITRATES)
        self.abit.setCurrentIndex(2)
        self.afmt_stack = stacked("AUDIO FORMAT", self.afmt)
        self.abit_stack = stacked("AUDIO QUALITY", self.abit)
        self.inner.addWidget(boxed(QHBoxLayout, stacked("DOWNLOAD AS", self.mode),
                                   self.afmt_stack, self.abit_stack, 1, spacing=22))

        self.playlist_check = CheckBox("Download the whole playlist, not just one video")
        self.playlist_check.hide()
        self.playlist_check.toggled.connect(lambda _on: self._on_url_changed())
        self.inner.addWidget(self.playlist_check)

        # audio: put the picture and song details inside the file
        self.cover_check = CheckBox("Add cover art, title and artist to the audio file")
        self.cover_check.setChecked(True)
        self.cover_check.hide()
        self.inner.addWidget(self.cover_check)

        # video: subtitles
        self.subs_check = CheckBox("Download subtitles")
        self.subs_check.setToolTip("Shown only when this video has subtitles. Words drawn on the picture are not subtitles.")
        self.sub_info = {}                          # link -> languages that video really has (None: not known)
        self.sub_map = dict(self.SUB_LANGS)         # what the language box shows -> which subtitles to ask for
        self.subs_lang = combo(list(self.SUB_LANGS))
        self.subs_how = combo(self.SUB_HOW)
        self.subs_available = False
        self.subs_check.toggled.connect(lambda on: (self.subs_lang.setEnabled(on), self.subs_how.setEnabled(on)))
        self.subs_lang.setEnabled(False)
        self.subs_how.setEnabled(False)
        self.subs_row = boxed(QHBoxLayout, self.subs_check, self.subs_lang, self.subs_how, 1, spacing=14)
        self.subs_row.hide()
        self.inner.addWidget(self.subs_row)

        self.watch_check = CheckBox("Offer to add links I copy")
        self.watch_check.setChecked(bool(self.app.store.get("watch_clipboard", True)))
        self.watch_check.toggled.connect(lambda on: self.app.store.set("watch_clipboard", bool(on)))
        self.inner.addWidget(self.watch_check)

        self.out_edit = line_edit()
        self.out_edit.setText(self.app.store.get("default_folder") or self.app.store.get("media_out", DEFAULT_FOLDER))
        self.inner.addWidget(path_block("SAVE TO FOLDER", self.out_edit,
                                        lambda: self.browse_folder(self.out_edit)))

    def missing_input(self) -> str:
        links = self.url_edit.text().split()
        if not links:
            return "First, paste a link."
        if not all(is_valid_url(u) for u in links):
            return "That doesn't look like a link. It should start with http:// or https://"
        if not all("." in urlparse(u).netloc.strip(".") for u in links):
            return "That doesn't look like a real link."
        keys = [self._key(u) for u in links]
        if any(k not in self.lookups for k in keys):
            return "Checking, please wait..."
        if not all(self.lookups[k][0] for k in keys):
            return "A link couldn't be read. Remove it (✕), or press Enter to retry."
        return ""

    def _key(self, url):
        """What a lookup is stored under: the whole-playlist choice only counts for a single link."""
        single = len(self.url_edit.text().split()) == 1
        return url, single and self.playlist_check.isChecked() and looks_like_playlist(url)

    def _links(self):
        """The distinct links in the box that are complete enough to look up."""
        return [u for u in dict.fromkeys(self.url_edit.text().split())
                if is_valid_url(u) and "." in urlparse(u).netloc.strip(".")]

    def refresh_ready(self):
        super().refresh_ready()
        ready = not self.missing_input()            # quality choices appear once there's a link
        video = self.mode.value() == self.VIDEO
        prev = self.tour_preview                    # a tour shows the rows that normally wait for a link
        audio_rows = (ready and not video) or prev in ("all", "audio")
        self.afmt_stack.setVisible(audio_rows)
        self.abit_stack.setVisible(audio_rows)
        self.cover_check.setVisible(audio_rows)
        self._refresh_subs()
        self.subs_row.setVisible((ready and video and self.subs_available) or prev in ("all", "video"))

    def _sub_options(self, info) -> dict:
        """Languages this video really offers: {name: (what to ask for, real / auto)}.
        Machine translations are left out on purpose: sites often refuse them (HTTP 429) and they are the least accurate."""
        real = {c for c in (info.get("subtitles") or {}) if c != "live_chat"}
        auto = set(info.get("automatic_captions") or {})
        spoken = {c[:-5] for c in auto if c.endswith("-orig")}  # what the video itself says, written out ("tl-orig" -> "tl")

        def has(pattern, codes):
            return any(re.fullmatch(p, c) for p in pattern.split(",") for c in codes)
        found = {}
        for name, pattern in self.SUB_LANGS.items():
            if has(pattern, real):
                found[name] = (pattern, "real")
            elif has(pattern, spoken):
                found[name] = (pattern, "auto")             # machine translations are left out on purpose:
        for code in sorted(real):                           # real subtitles in other languages
            if not any(has(p, [code]) for p in self.SUB_LANGS.values()):
                found[code] = (re.escape(code), "real")
        return found

    def _refresh_subs(self):
        """Offer subtitles only when every chosen video really has them; otherwise the option stays hidden."""
        links = self._links()
        known = [self.sub_info.get(u) for u in links]
        if not links or any(k is None for k in known):
            offers = {}                             # not looked up yet, a playlist, or no subtitles: nothing to offer
        else:
            names = set.intersection(*[set(k) for k in known])
            offers = {n: (known[0][n][0], "auto" if any(k[n][1] == "auto" for k in known) else "real")
                      for n in names}
        mapping = {f"{n}{'  (automatic)' if kind == 'auto' else ''}": pattern
                   for n, (pattern, kind) in sorted(offers.items())}
        if list(mapping) != list(self.sub_map):
            keep = self.subs_lang.currentText().split("  (")[0]
            self.sub_map = mapping
            self.subs_lang.blockSignals(True)
            self.subs_lang.clear()
            self.subs_lang.addItems(list(mapping))
            wanted = [i for i, t in enumerate(mapping) if t.split("  (")[0] == keep]
            self.subs_lang.setCurrentIndex(wanted[0] if wanted else 0)
            self.subs_lang.blockSignals(False)
        self.subs_available = bool(mapping)
        if not self.subs_available:
            self.subs_check.setChecked(False)       # a tick from an earlier video must not follow to this one

    def _on_audio_format(self, value):
        wav = value.startswith("WAV")
        self.abit.setEnabled(not wav)
        self.cover_check.setEnabled(not wav)        # WAV files cannot carry a picture
        if wav:
            self.cover_check.setToolTip("WAV files cannot hold cover art. Choose MP3 or M4A.")
        else:
            self.cover_check.setToolTip("")

    # -- copied links: offer to add them --
    def _on_clipboard(self):
        if not self.watch_check.isChecked():
            return
        text = QApplication.clipboard().text().strip()
        if not text or len(text) > 600 or len(text.split()) != 1:
            return
        if not is_valid_url(text) or "." not in urlparse(text).netloc.strip("."):
            return
        if text in self.url_edit.text().split():
            return
        self.clip_link = text
        shown = text if len(text) <= 70 else text[:67] + "..."
        self.clip_label.setText(f"🔗  Link copied:  {shown}")
        self.clip_banner.show()

    def _dismiss_clip(self):
        self.clip_link = None
        self.clip_banner.hide()

    def _add_clip_link(self):
        link, self.clip_link = self.clip_link, None
        self.clip_banner.hide()
        if link:
            self._add_links([link])

    def _add_links(self, links):
        current = self.url_edit.text().split()
        if all(is_valid_url(u) for u in current + links):
            links = list(dict.fromkeys(current + links))    # add to the list, keep what's there
        self.url_edit.setText(" ".join(links))
        self._retry()

    def _clear_link(self):
        self.url_edit.clear()                       # also removes the cards
        self.status_box.hide()
        self.url_edit.setFocus()

    def _paste(self):
        text = QApplication.clipboard().text().strip()
        if not text:
            return self.set_status("Your clipboard is empty. Copy a video link first.", "err")
        self._add_links(text.split())

    def _on_url_changed(self):
        self.refresh_ready()
        if self.clip_link and self.clip_link in self.url_edit.text().split():
            self._dismiss_clip()
        url = self.url_edit.text().strip()
        is_list = is_valid_url(url) and looks_like_playlist(url)
        if is_list != self._is_list:
            self._is_list = is_list
            self.playlist_check.setVisible(is_list)
            self.playlist_check.setChecked(is_list and "/playlist" in urlparse(url).path)
        self._sync_cards()
        self.check_timer.stop()
        if self._links():                           # look new links up once typing pauses
            self.check_timer.start()

    def _on_mode(self, value):
        self.refresh_ready()
        self._sync_cards()                          # quality dropdowns are for video only
        seen = self.app.store.get("tours_seen", [])
        if value == self.AUDIO and "media-audio" not in seen and self.app.tour is None:
            QTimer.singleShot(250, lambda: self.app.start_tour("media-audio"))   # first time: show the audio options

    def _start_tour(self):
        self.app.start_tour("media-audio" if self.mode.value() == self.AUDIO else "media-video")

    def tour_steps(self, audio):
        """(widgets to light up, note) for a tour of the Video or the Audio only choice."""
        def block(widget):
            return lambda: [widget.parentWidget().parentWidget()]
        link = (block(self.url_edit), "Paste your video or playlist link here, or click Paste.")
        folder = (block(self.out_edit), "Your download is saved in this folder.")
        go = (lambda: [self.primary_btn], "Click Download. It turns on after you add a valid link.")
        if audio:
            return [link,
                    (lambda: [self.mode.parentWidget()],
                     "Audio only is on. It saves just the sound. Click Video (MP4) to get the picture too."),
                    (lambda: [self.afmt_stack], "Choose the audio format, such as MP3 or M4A."),
                    (lambda: [self.abit_stack], "Choose the audio quality. Higher sounds better but makes a bigger file."),
                    (lambda: [self.cover_check],
                     "Put the cover picture, title and artist inside the file. WAV files cannot hold a picture."),
                    folder, go]
        return [link,
                (lambda: [self.watch_check],
                 "Copy a link anywhere and DocuHalo offers to add it. Untick this if you don't want that."),
                (lambda: [self.mode.parentWidget()],
                 "Video (MP4) is on. Click Audio only if you just want the sound, for music or podcasts."),
                (lambda: [self.subs_row],
                 "When the video has subtitles, tick here to download them and choose the language."),
                folder, go]

    def _retry(self):
        """Enter or Paste: look again, including the links that failed last time."""
        self.lookups = {k: r for k, r in self.lookups.items() if r[0]}
        self._check()

    def _check(self):
        self.check_timer.stop()
        for url in self._links():
            key = self._key(url)
            if key not in self.lookups and key not in self.looking:
                self.looking.add(key)
                threading.Thread(target=self._lookup_worker, args=(key,), daemon=True).start()
        self._sync_cards()
        self.refresh_ready()

    def _lookup_worker(self, key):
        url, playlist = key
        with self.slots:
            try:
                import yt_dlp
                opts = {"quiet": True, "no_warnings": True, "skip_download": True,
                        "noplaylist": not playlist, "extract_flat": "in_playlist"}
                with yt_dlp.YoutubeDL(opts) as ydl:
                    info = ydl.extract_info(url, download=False)
                if not info:
                    raise ValueError("Nothing found at this link.")
                thumb = fetch_bytes(info["thumbnail"]) if info.get("thumbnail") else None
                self.ui(self._on_lookup, key, info, None, thumb)
            except ImportError:
                self.ui(self._on_lookup, key, None, "yt-dlp is not installed. Run: pip install yt-dlp", None)
            except Exception as exc:                # noqa: BLE001
                log.info("could not read %s: %s", url, exc)
                self.ui(self._on_lookup, key, None, ANSI_RE.sub("", str(exc)).strip(), None)

    def _on_lookup(self, key, info, error, thumb_bytes):
        self.looking.discard(key)
        if info is None:
            friendly = friendly_download_error(error)
            self.lookups[key] = (False, (f"{friendly}\n{key[0]}\nDetails: {error[:160]}" if friendly else
                                         f"Could not read this link.\n{key[0]}\n{error[:160]}\n"
                                         "If it's a real link, update the downloader in Settings."), None, [])
        else:
            title = info.get("title") or "Untitled"
            self.sub_info[key[0]] = None if info.get("_type") == "playlist" else self._sub_options(info)
            if info.get("_type") == "playlist":     # videos differ: offer the standard maximums
                meta = f"Playlist  ·  {len(info.get('entries') or [])} videos"
                qualities = self.DEFAULT_VIDEO_QUALITIES
            else:
                who = info.get("uploader") or info.get("channel") or ""
                meta = "  ·  ".join(x for x in (who, fmt_duration(info.get("duration"))) if x)
                qualities = self._qualities(info)
            self.lookups[key] = (True, f"{title}\n{meta}" if meta else title,
                                 self._make_thumb(thumb_bytes), qualities)
        self._sync_cards()
        self.refresh_ready()

    def _sync_cards(self):
        """Adds, updates or removes only the cards that changed, so the rest stay put."""
        wanted = {}
        for url in self._links():
            key = self._key(url)
            if key in self.lookups or key in self.looking or url in self.cards_by_link:
                wanted[url] = self.lookups.get(key)
        self.setUpdatesEnabled(False)
        for url in list(self.cards_by_link):
            if url not in wanted or self.cards_by_link[url][0] is not wanted[url]:
                card = self.cards_by_link.pop(url)[1]
                self.cards.removeWidget(card)
                card.hide()
                card.deleteLater()
        for i, (url, result) in enumerate(wanted.items()):
            if url not in self.cards_by_link:
                self.cards_by_link[url] = (result, *self._make_card(url, result))
            _, card, box = self.cards_by_link[url]
            if self.cards.indexOf(card) != i:
                self.cards.insertWidget(i, card)
            if box is not None:
                box.setVisible(self.mode.value() == self.VIDEO)
        self.cards_box.setVisible(bool(wanted))
        self.setUpdatesEnabled(True)

    def _make_card(self, url, result):
        ok, text, image, qualities = result or (True, f"Looking up this link...\n{url}", None, [])
        thumb = label("▶" if ok else "!", "muted")
        thumb.setFixedSize(*((128, 72) if ok else (40, 40)))
        thumb.setAlignment(Qt.AlignmentFlag.AlignCenter)
        if image is not None:
            thumb.setPixmap(image)
        if ok:
            info = label(text, "bold", wrap=True)
        else:                                       # the plain-words reason first, the technical part small below
            head, _, rest = text.partition("\n")
            advice, _, rest = rest.partition("\n")
            info = boxed(QVBoxLayout, label(head, "bold", wrap=True), label(advice, wrap=True),
                         label(rest, "hint", wrap=True), spacing=4, margins=(0, 0, 0, 0))
            restyle(info.layout().itemAt(0).widget(), "tone", "err")
        box = None
        if qualities:
            box = combo(qualities)
            box.setFixedWidth(260)
            if self.choice.get(url) in qualities:
                box.setCurrentText(self.choice[url])
            box.currentTextChanged.connect(lambda v, u=url: self.choice.__setitem__(u, v))
        card = boxed(QHBoxLayout, thumb, info, *([box] if box else []),
                     button("✕", lambda u=url: self._drop_link(u)),
                     name="panel", spacing=14, margins=(14, 10, 14, 10))
        card.layout().setStretch(1, 1)
        return card, box

    def _drop_link(self, url):
        self.url_edit.setText(" ".join(u for u in self.url_edit.text().split() if u != url))

    def _make_thumb(self, data):
        pixmap = QPixmap()
        if not data or not pixmap.loadFromData(data):
            return None
        pixmap = pixmap.scaled(256, 144, Qt.AspectRatioMode.KeepAspectRatioByExpanding,
                               Qt.TransformationMode.SmoothTransformation)
        pixmap = pixmap.copy((pixmap.width() - 256) // 2, (pixmap.height() - 144) // 2, 256, 144)
        pixmap.setDevicePixelRatio(2)
        return pixmap

    def _qualities(self, info):
        """Quality choices, each with its estimated download size, e.g. '1080p · Full HD · ~85.3 MB'."""
        duration = info.get("duration") or 0
        formats = info.get("formats", [])

        def size_of(f):
            n = f.get("filesize") or f.get("filesize_approx")
            if not n and duration and f.get("tbr"):
                n = f["tbr"] * 1000 / 8 * duration       # no size given: work it out from the bitrate
            return n or 0
        audio = max((size_of(f) for f in formats if f.get("vcodec") in (None, "none")
                     and f.get("acodec") not in (None, "none")), default=0)
        sizes = {}
        for f in formats:
            if not f.get("height") or f.get("vcodec") in (None, "none"):
                continue
            h = min(f["height"], f.get("width") or f["height"])
            n = size_of(f)
            if n and f.get("acodec") in (None, "none"):
                n += audio                               # a video-only stream gets the sound added
            sizes[h] = max(sizes.get(h, 0), n)

        def named(text, n):
            return f"{text} · ~{fmt_size(n)}" if n else text
        best = max(sizes.values(), default=0)
        return [named("Best available", best)] + [named(self.QUALITY_NAMES.get(h, f"{h}p"), sizes[h])
                                                  for h in sorted(sizes, reverse=True)]

    def _start(self):
        # audio needs FFmpeg; video is better with it but works without if the setup fails
        audio = self.mode.value() == self.AUDIO
        embed = self.subs_check.isChecked() and self.subs_how.currentText() == self.SUB_HOW[1]
        self.ensure_tool("ffmpeg", self._run_start, required=audio or embed)

    def _run_start(self):
        links = self.url_edit.text().split()
        out_text = clean_path(self.out_edit.text())
        out_dir = Path(out_text)
        audio = self.mode.value() == self.AUDIO
        if not links:
            return self.set_status("Paste a video link first.", "err")
        bad = [u for u in links if not is_valid_url(u)]
        if bad:
            return self.set_status(f"This doesn't look like a link: {bad[0]}", "err")
        if not out_text or not out_dir.is_dir():
            return self.set_status("Please select a valid output folder.", "err")
        for url in links:
            picked = self.choice.get(url, "")
            m = re.match(r"(\d+)p", picked)
            item = QueueItem({
                "url": url, "out_dir": out_dir, "audio": audio,
                "height": int(m.group(1)) if m else None,
                "codec": self.afmt.currentText().split()[0].lower(),
                "bitrate": self.abit.currentText().split()[0],
                "playlist": self.playlist_check.isChecked() and looks_like_playlist(url),
                "cover": audio and self.cover_check.isChecked() and self.cover_check.isEnabled(),
                "subs": ({"lang": self.sub_map.get(self.subs_lang.currentText(), "en.*"),
                          "embed": self.subs_how.currentText() == self.SUB_HOW[1]}
                         if (not audio and self.subs_check.isChecked()) else None),
            }, self._remove_item)
            item.retry_btn.clicked.connect(lambda _c=False, i=item: self._retry_item(i))
            item.update_btn.clicked.connect(lambda _c=False: self.app.pages["settings"]._update_downloader())
            self.queue.append(item)
            self.queue_layout.addWidget(item)
        self.app.store.set("media_out", str(out_dir))
        self.queue_head.show()
        self.url_edit.clear()
        self.set_status(f"Added {len(links)} link{'s' if len(links) != 1 else ''} to the queue.")
        self._next()

    def _next(self):
        """Downloads run one at a time, in the order they were added."""
        if any(i.state == "running" for i in self.queue):
            return
        item = next((i for i in self.queue if i.state == "waiting"), None)
        if item:
            if not self.looking:
                activate_ytdlp_wheel()              # a downloader update that arrived earlier starts being used now
            item.state = "running"
            item.info.setText("Starting download...")
            item.bar.setRange(0, 0)
            threading.Thread(target=self._worker, args=(item,), daemon=True).start()

    def idle(self):
        """No download and no link check is running (safe moment to switch to a newer downloader)."""
        return not self.looking and not any(i.state == "running" for i in self.queue)

    def _retry_item(self, item):
        """Start a failed or cancelled download again."""
        if item.state != "done":
            return
        item.cancel.clear()
        item.state = "waiting"
        item.info.setText("Waiting...")
        item.bar.setRange(0, 1000)
        item.bar.setValue(0)
        item.bar.setVisible(True)
        restyle(item.bar, "done", False)
        item.retry_btn.hide()
        item.update_btn.hide()
        item.remove_btn.setToolTip("Cancel this download")
        self._next()

    def _remove_item(self, item):
        if item.state == "running":                 # first click cancels, the worker reports back
            item.cancel.set()
            item.info.setText("Cancelling...")
            return
        self.queue.remove(item)
        item.hide()
        item.deleteLater()
        self.queue_head.setVisible(bool(self.queue))

    def _clear_finished(self):
        for item in [i for i in self.queue if i.state == "done"]:
            self._remove_item(item)

    def _item_progress(self, item, fraction, text, title=""):
        if item not in self.queue or item.state != "running":
            return
        if title:
            item.name.setText(title)
        if fraction is None:
            item.bar.setRange(0, 0)
        else:
            item.bar.setRange(0, 1000)
            item.bar.setValue(round(max(0.0, min(1.0, fraction)) * 1000))
        item.info.setText(text)

    def _item_done(self, item, ok, message, title, path):
        item.state, item.path = "done", path
        item.bar.setRange(0, 1000)
        item.bar.setValue(1000 if ok else 0)
        item.bar.setVisible(ok)
        restyle(item.bar, "done", ok)
        item.info.setText(message)
        item.open_btn.setVisible(ok)
        item.retry_btn.setVisible(not ok)
        item.update_btn.setVisible(not ok and bool(re.search(r"update (the )?downloader", message, re.I)))
        item.remove_btn.setToolTip("Remove from the list")
        if title:
            item.name.setText(title)
        folder = str(item.settings["out_dir"])
        if ok:
            self.app.record(self.KIND, title, folder, Path(path) if path else None)
        saved = path if path and Path(path).is_file() else folder
        item.open_btn.setText("Open file" if saved != folder else "Open folder")
        self.app.toast.popup(ok, title if ok else "\n".join(message.split("\n")[:2]), saved if ok else "")
        self._next()

    # yt-dlp hooks run in the worker thread -> only talk to the UI via self.ui
    def _progress_hook(self, item, yt, d: dict):
        if item.cancel.is_set():
            raise yt.utils.DownloadCancelled()
        info = d.get("info_dict") or {}
        idx, n = info.get("playlist_index"), info.get("n_entries") or info.get("playlist_count")
        prefix = f"[{idx}/{n}] " if idx and n else ""
        title = info.get("title") or ""
        kind = "video" if info.get("vcodec") not in (None, "none") else "audio"
        if d.get("status") == "downloading":
            now = time.monotonic()
            total = d.get("total_bytes") or d.get("total_bytes_estimate")
            if now - item.last_emit < 0.15 or not total:
                return
            item.last_emit = now
            frac = d.get("downloaded_bytes", 0) / total
            speed, eta = d.get("speed"), d.get("eta")
            speed_txt = f"  ·  {speed / 1_048_576:.1f} MB/s" if speed else ""
            eta_txt = ""
            if eta is not None:
                eta_txt = f"  ·  about {int(eta)} sec left" if eta < 60 else f"  ·  about {int(eta // 60) + 1} min left"
            size_txt = f"  ·  {fmt_size(d.get('downloaded_bytes', 0))} of {fmt_size(total)}"
            overall = ((idx - 1) + frac) / n if idx and n else frac
            self.ui(self._item_progress, item, overall,
                    f"{prefix}Downloading {kind}... {frac:.0%}{size_txt}{speed_txt}{eta_txt}", title)
        elif d.get("status") == "finished":
            self.ui(self._item_progress, item, None, f"{prefix}Downloaded {kind} stream. Finishing...", title)

    def _postprocess_hook(self, item, d: dict):
        if d.get("status") != "started":
            return
        name = d.get("postprocessor", "")
        if name == "Merger":
            self.ui(self._item_progress, item, None, "Merging video and audio with FFmpeg...")
        elif name == "ExtractAudio":
            self.ui(self._item_progress, item, None, "Converting audio with FFmpeg...")

    def _build_opts(self, s: dict, item, yt, cover: bool = True) -> dict:
        has_ffmpeg, h = ffmpeg_available(), s["height"]
        out_dir = s["out_dir"]
        # a chosen video quality goes into the name, so 144p and 720p of the same video are two files
        # and the second one is not skipped as "already downloaded"
        tag = f" [{h}p]" if h and not s["audio"] else ""
        if s["playlist"]:
            template = str(out_dir / "%(playlist_title).80s" / f"%(playlist_index)03d - %(title).100s{tag}.%(ext)s")
        else:
            template = str(out_dir / f"%(title).100s{tag}.%(ext)s")   # long titles (hashtags...) would break Windows paths
        opts = {
            "outtmpl": template,
            "overwrites": bool(s["audio"]),         # audio: a new bitrate or cover replaces the old file, not skipped
            "windowsfilenames": True,               # no characters Windows refuses in a name
            "trim_file_name": 120,                  # and never longer than Windows allows
            "noplaylist": not s["playlist"],
            "progress_hooks": [lambda d: self._progress_hook(item, yt, d)],
            "postprocessor_hooks": [lambda d: self._postprocess_hook(item, d)],
            "quiet": True, "no_warnings": True, "retries": 3,
        }
        if s.get("safe_mode"):                      # second try after "403 Forbidden": small pieces, another player
            opts.update(http_chunk_size=10 * 1024 * 1024, concurrent_fragment_downloads=1, retries=10,
                        fragment_retries=10,
                        extractor_args={"youtube": {"player_client": ["mweb", "web_safari", "tv"]}})
        ff = find_ffmpeg()
        if ff:
            # folder holding ffmpeg.exe and ffprobe.exe, so yt-dlp finds both
            opts["ffmpeg_location"] = str(Path(ff).parent)
        if s["audio"]:
            opts["format"] = "bestaudio/best"
            post = {"key": "FFmpegExtractAudio", "preferredcodec": s["codec"]}
            if s["codec"] != "wav":
                post["preferredquality"] = s["bitrate"]
            chain = [post, {"key": "FFmpegMetadata", "add_metadata": True}]
            if cover and s.get("cover") and s["codec"] in ("mp3", "m4a"):
                opts["writethumbnail"] = True       # the picture goes inside the file, no separate image is kept
                chain.insert(0, {"key": "FFmpegThumbnailsConvertor", "format": "jpg", "when": "before_dl"})
                chain.append({"key": "EmbedThumbnail"})
            opts["postprocessors"] = chain
        elif has_ffmpeg:
            opts["format"] = "bestvideo[ext=mp4]+bestaudio[ext=m4a]/bestvideo+bestaudio/best"
            opts["merge_output_format"] = "mp4"
        else:
            opts["format"] = "best[ext=mp4]/best"
        if "tiktok.com" in urlparse(s["url"]).netloc.lower():
            # TikTok lists the post's music as a separate "audio" file, without the voice.
            # The combined file carries the video's real sound, so use that for video and audio.
            opts["format"] = "best[vcodec!=none][acodec!=none]/best[format_id!=audio]/best"
        if h and not s["audio"]:
            opts["format_sort"] = [f"res:{h}"]      # res = short side, works for tall videos too
        subs = s.get("subs")
        if subs and not s["audio"]:
            opts.update(writesubtitles=True, subtitleslangs=subs["lang"].split(","), subtitlesformat="srt/best",
                        sleep_interval_subtitles=2)     # a short pause between subtitle requests avoids "429 Too Many Requests"
            if subs["lang"] != "all":
                opts["writeautomaticsub"] = True    # also take the automatic captions when there are no real ones
            if has_ffmpeg:
                post = opts.setdefault("postprocessors", [])
                post.append({"key": "FFmpegSubtitlesConvertor", "format": "srt", "when": "before_dl"})
                if subs["embed"]:
                    post.append({"key": "FFmpegEmbedSubtitle"})
        return opts

    def _worker(self, item):
        s = item.settings
        try:
            import yt_dlp
        except ImportError:
            return self.ui(self._item_done, item, False, "yt-dlp is not installed. Run: pip install yt-dlp",
                           "", "")
        has_ffmpeg = ffmpeg_available()
        try:
            if item.cancel.is_set():
                raise yt_dlp.utils.DownloadCancelled()
            note_cover = ""

            def run(settings, cover=True):
                with yt_dlp.YoutubeDL(self._build_opts(settings, item, yt_dlp, cover)) as ydl:
                    return ydl.extract_info(settings["url"], download=True) or {}
            used = s
            try:
                info = run(s)
            except Exception as exc:               # noqa: BLE001
                text = str(exc)
                if item.cancel.is_set():
                    raise
                if s.get("cover") and re.search(r"thumbnail|mutagen|atomicparsley", text, re.I):
                    # the picture could not be put in (e.g. the tool for M4A is missing): keep the audio anyway
                    info = run(s, cover=False)
                    note_cover = "  (cover art could not be added)"
                elif s.get("subs") and re.search(r"subtitle", text, re.I):
                    # the site refused the subtitles (e.g. HTTP 429 Too Many Requests): never lose the video for it
                    used = dict(s, subs=None)
                    info = run(used)
                    note_cover = "  (subtitles could not be downloaded: the website is limiting requests, try again later)"
                elif re.search(r"\b403\b|forbidden", text, re.I) and not s.get("safe_mode"):
                    # the site refused the first try (an expired link is common): ask again, more gently
                    self.ui(self._item_progress, item, None, "The website refused the first try. Trying another way...")
                    used = dict(s, safe_mode=True)
                    info = run(used)
                else:
                    raise
            title = info.get("title") or "media"
            if used.get("subs") and not s["audio"] and not s["playlist"]:
                got = info.get("requested_subtitles") or {}
                note_cover += (f"  (subtitles saved: {', '.join(got)})" if got
                               else "  (this video has no subtitles to download)")
            files = info.get("requested_downloads") or []
            path = files[0].get("filepath", "") if files else ""     # empty for playlists
            note = "" if (s["audio"] or has_ffmpeg) else "  (FFmpeg not found, quality may be lower)"
            size_line = ""
            try:
                if path and Path(path).is_file():
                    size_line = f"\nFile size: {fmt_size(Path(path).stat().st_size)}"
            except OSError:
                pass
            self.ui(self._item_done, item, True, f"Saved to {s['out_dir']}{size_line}{note}{note_cover}", title, path)
        except Exception as exc:                   # noqa: BLE001
            if not item.cancel.is_set():
                log_error(f"download failed for {s['url']}", exc)
            global _last_heal
            if (not item.cancel.is_set() and not getattr(item, "healed", False) and not self.looking
                    and (_last_heal is None or time.monotonic() - _last_heal > 600)
                    and re.search(r"\b403\b|forbidden|unable to extract|requested format is not available|nsig",
                                  str(exc), re.I)):
                # most often the downloader is out of date: get the newest one and try once more
                item.healed = True
                _last_heal = time.monotonic()
                self.ui(self._item_progress, item, None, "Checking for a newer downloader and trying once more...")
                try:
                    fetch_latest_ytdlp()
                except Exception:                  # noqa: BLE001
                    pass                            # offline: nothing to update, fail normally below
                if activate_ytdlp_wheel():
                    return self._worker(item)
            clean = ANSI_RE.sub('', str(exc)).strip()
            friendly = friendly_download_error(clean)
            message = ("Download cancelled. Click Try again to start it again, or ✕ to remove it." if item.cancel.is_set()
                       else (f"{friendly}\nDetails: {clean[:200]}" if friendly
                             else f"Download failed: {clean}\n"
                                  "If this keeps happening, update the downloader in Settings."))
            self.ui(self._item_done, item, False, message, "", "")


# --------------------------------------------------------------------------- #
# Page 3: History
# --------------------------------------------------------------------------- #
def result_size(path: Path) -> int:
    try:
        if path.is_file():
            return path.stat().st_size
        return sum(f.stat().st_size for f in path.iterdir() if f.is_file())
    except OSError:
        return 0


class ColorDot(QAbstractButton):
    """Round accent-colour swatch with a ring and tick when chosen."""

    def __init__(self, color, name):
        super().__init__()
        self.color, self.chosen = QColor(color), False
        self.setFixedSize(36, 36)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setToolTip(name)

    def set_chosen(self, on):
        self.chosen = on
        self.update()

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        full = QRectF(self.rect())
        if self.chosen:
            p.setPen(QPen(QColor(C["text"]), 2))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawEllipse(full.adjusted(2, 2, -2, -2))
        inset = 7 if self.chosen else (3 if self.underMouse() else 5)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(self.color)
        p.drawEllipse(full.adjusted(inset, inset, -inset, -inset))
        if self.chosen:
            p.setPen(QPen(QColor("white"), 2.2 * (self.width() / 36), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
            k = self.width() / 36                   # tick scales with the dot
            p.drawPolyline([QPointF(12.5 * k, 18.5 * k), QPointF(16 * k, 22 * k), QPointF(23.5 * k, 14 * k)])


class HistoryPage(BasePage):
    MAX_W = 16777215
    PAGE = 25

    def __init__(self, app):
        super().__init__(app, "History", "Your recent conversions and downloads.")
        self.top.addWidget(boxed(QHBoxLayout, 1, button("▶  Show me how", lambda: app.start_tour(), "quiet")))
        self.top.addSpacing(8)
        self.search = line_edit("Search by name...")
        self.search.setClearButtonEnabled(True)
        self.limit = self.PAGE                      # how many rows are showing
        self.search.textChanged.connect(lambda _t: self._new_query())
        self.inner.addWidget(self.search)
        self.filter = Segmented(["All", "Document", "Media"])
        self.filter.changed.connect(lambda _v: self._new_query())
        self.clear_btn = button("Clear history", self._clear)
        self.confirm_timer = QTimer(self)
        self.confirm_timer.setSingleShot(True)
        self.confirm_timer.setInterval(3000)
        self.confirm_timer.timeout.connect(lambda: self.clear_btn.setText("Clear history"))
        self.inner.addWidget(boxed(QHBoxLayout, self.filter, 1, self.clear_btn))
        holder = QWidget()
        self.list_layout = QVBoxLayout(holder)
        self.list_layout.setContentsMargins(0, 0, 0, 0)
        self.inner.addWidget(holder)

    def _new_query(self):
        self.limit = self.PAGE                      # a new search or filter starts from the top
        self.refresh()

    def _clear(self):
        if self.clear_btn.text() == "Clear history":        # first click only asks
            self.clear_btn.setText("Click again to delete all")
            return self.confirm_timer.start()
        self.confirm_timer.stop()
        self.clear_btn.setText("Clear history")
        self.app.store.set("history", [])
        self.refresh()

    def _remove(self, item):
        self.app.store.set("history", [i for i in self.app.store.get("history", []) if i is not item])
        self.refresh()

    def refresh(self):
        clear_layout(self.list_layout)
        items = self.app.store.get("history", [])
        wanted, query = self.filter.value(), self.search.text().strip().lower()
        if wanted != "All":
            items = [i for i in items if i.get("kind") == wanted]
        if query:
            items = [i for i in items if query in i.get("title", "").lower()]
        if not items:
            empty = label("No matches." if query else
                          "Nothing here yet.\nFinished conversions and downloads will show up here.", "muted")
            empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.list_layout.addWidget(boxed(QVBoxLayout, empty, name="panel", margins=(12, 28, 12, 28)))
            return
        from datetime import timedelta

        def small(text, slot, width=0):
            b = button(text, slot)
            b.setFixedHeight(30)
            if width:
                b.setFixedWidth(width)
            b.setStyleSheet("QPushButton { min-height: 0; min-width: 0; padding: 0 12px; font-size: 12px; }")
            return b

        today, group = datetime.now().date(), None
        for item in items[:self.limit]:
            kind = item.get("kind", "")
            try:
                moment = datetime.fromisoformat(item.get("time", ""))
                when = moment.strftime("%b %d, %H:%M")
                day = moment.date()
                name = "Today" if day == today else "Yesterday" if day == today - timedelta(days=1) else "Earlier"
            except ValueError:
                when, name = "", "Earlier"
            if name != group:                        # a small heading whenever the day-group changes
                group = name
                head = label(name.upper(), "field")
                head.setContentsMargins(4, 6 if self.list_layout.count() else 0, 0, 0)
                self.list_layout.addWidget(head)
            badge = label(kind)
            badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
            badge.setFixedSize(72, 22)
            badge.setStyleSheet(f"background: {PINK if kind == 'Media' else ACCENT}; color: white; "
                                "border-radius: 7px; font-size: 11px; font-weight: bold;")
            title = label(item.get("title", ""), "bold", wrap=True)
            title.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
            size = fmt_size(item["size"]) if item.get("size") else ""
            text = boxed(QVBoxLayout, title, label("  ·  ".join(x for x in (when, size) if x), "muted"),
                         spacing=1)
            path, folder = item.get("path", ""), item.get("folder", "")
            open_file = small("Open file", lambda p=path: view_file(self.app, Path(p)))
            open_file.setEnabled(bool(path) and Path(path).is_file())
            open_dir = small("Open folder", lambda p=folder: open_path(p))
            open_dir.setEnabled(bool(folder) and Path(folder).exists())
            remove = small("✕", lambda i=item: self._remove(i), 30)
            remove.setToolTip("Remove from history (your file is kept)")
            row = boxed(QHBoxLayout, badge, text, open_file, open_dir, remove, name="panel",
                        spacing=8, margins=(12, 7, 8, 7))
            row.layout().setStretch(1, 1)
            self.list_layout.addWidget(row)
        if len(items) > self.limit:
            more = button(f"Show more ({len(items) - self.limit} left)", self._show_more)
            self.list_layout.addWidget(more, 0, Qt.AlignmentFlag.AlignHCenter)

    def _show_more(self):
        self.limit += self.PAGE
        self.refresh()


# --------------------------------------------------------------------------- #
# Page 4: Settings
# --------------------------------------------------------------------------- #
class SettingsPage(BasePage):
    MAX_W = 16777215
    MODES = {"Light": "light", "Dark": "dark", "Follow Windows": "system"}

    def __init__(self, app):
        super().__init__(app, "Settings", "Changes are saved automatically.")
        self.top.addWidget(boxed(QHBoxLayout, 1, button("▶  Show me how", lambda: app.start_tour(), "quiet")))
        self.top.addSpacing(8)
        self.inner.setSpacing(10)
        self.inner.addWidget(label("Saving", "bold"))
        self.folder = line_edit()
        self.folder.setReadOnly(True)
        self.folder.setText(app.store.get("default_folder") or DEFAULT_FOLDER)
        self.inner.addWidget(path_block("DEFAULT SAVE FOLDER", self.folder, self._pick_folder))
        self.inner.addWidget(label("Used by both Documents and Media Downloader.", "muted"))
        self.inner.addWidget(boxed(QHBoxLayout, button("Open default folder", self._open_folder), 1))
        self.inner.addSpacing(16)
        self.inner.addWidget(label("Appearance", "bold"))
        self.theme = Segmented(list(self.MODES))
        self.theme.changed.connect(lambda v: app.set_theme(mode=self.MODES[v]))
        self.inner.addWidget(stacked("THEME", self.theme))
        self.swatches = {}
        dots = []
        for name, color in ACCENTS.items():
            dot = ColorDot(color, name)
            dot.clicked.connect(lambda _c=False, c=color: app.set_theme(accent=c))
            self.swatches[color] = dot
            dots.append(dot)
        self.inner.addWidget(stacked("ACCENT COLOR", boxed(QHBoxLayout, *dots, 1, spacing=6)))
        self.inner.addSpacing(16)
        self.inner.addWidget(label("Help", "bold"))
        self.tours_btn = button("Show the tours again", self._show_tours)
        self.inner.addWidget(boxed(QHBoxLayout, self.tours_btn, 1))
        self.inner.addSpacing(16)
        self.inner.addWidget(label("About and support", "bold"))
        self.versions = label("", "muted", wrap=True)
        self.inner.addWidget(self.versions)
        self.check_btn = button("Check for app updates", self._check_app_update)
        self.get_btn = button("Install new version", self._install_update, "accent")
        self.get_btn.hide()
        self.new_link = ""
        self.update_btn = button("Update downloader", self._update_downloader)
        self.auto_box = CheckBox("Keep the downloader up to date automatically (recommended)")
        self.auto_box.setChecked(bool(self.app.store.get("auto_ytdlp", True)))
        self.auto_box.toggled.connect(lambda on: self.app.store.set("auto_ytdlp", bool(on)))
        self.inner.addWidget(self.auto_box)
        self.inner.addWidget(boxed(QHBoxLayout, self.check_btn, self.get_btn, self.update_btn, 1))
        self.update_note = label("", "muted", wrap=True)
        self.inner.addWidget(self.update_note)
        self.install_bar = QProgressBar()
        self.install_bar.setTextVisible(False)
        self.install_bar.setRange(0, 1000)
        self.install_bar.hide()
        self.inner.addWidget(self.install_bar)
        self.inner.addWidget(label("DocuHalo keeps the downloader up to date by itself. "
                                   "Click Update downloader to check right now.", "muted", wrap=True))
        self._show_versions()
        self.sync()

    def sync(self):
        """Show what is currently selected."""
        mode = self.app.store.get("theme", "dark")
        self.theme.set_value(next((k for k, v in self.MODES.items() if v == mode), "Dark"))
        chosen = self.app.store.get("accent", ACCENTS["Indigo"])
        for color, dot in self.swatches.items():
            dot.set_chosen(color == chosen)

    def _open_folder(self):
        folder = Path(self.folder.text())
        folder.mkdir(parents=True, exist_ok=True)
        open_path(str(folder))

    def _show_versions(self):
        self.versions.setText(f"DocuHalo {APP_VERSION}   ·   downloader (yt-dlp) {package_version('yt-dlp')}")

    def _note(self, text, tone=""):
        self.update_note.setText(text)
        restyle(self.update_note, "tone", tone)

    def _update_downloader(self):
        self.update_btn.setEnabled(False)
        self.update_btn.setText("Updating...")
        self._note("Checking for a newer version. This can take a minute.")
        self.app.toast.popup(True, "Checking for a newer downloader. This can take a minute.", title="Updating...")
        threading.Thread(target=self._update_worker_file, daemon=True).start()

    def _update_worker_file(self):
        try:
            new = fetch_latest_ytdlp()
            self.ui(self._update_done, bool(new), "")
        except Exception as exc:                    # noqa: BLE001
            log_error("updating yt-dlp (file)", exc)
            self.ui(self._update_done, False, str(exc))

    def auto_update_downloader(self):
        """Every 12 hours, quietly: keep the downloader (yt-dlp) up to date so downloads don't break."""
        if not self.app.store.get("auto_ytdlp", True):
            return
        if time.time() - float(self.app.store.get("ytdlp_checked", 0) or 0) < 12 * 3600:
            return
        self.app.store.set("ytdlp_checked", time.time())
        threading.Thread(target=self._auto_update_worker, daemon=True).start()

    def _auto_update_worker(self):
        try:
            new = fetch_latest_ytdlp()
        except Exception as exc:                    # noqa: BLE001
            log_error("automatic downloader update", exc)
            return
        if new:
            self.ui(self._auto_update_done, new)

    def _auto_update_done(self, version):
        if self.app.pages["media"].idle() and activate_ytdlp_wheel():
            self._show_versions()
            self.app.toast.popup(True, f"The downloader was updated to {version} automatically.", title="Up to date")
        # otherwise it is switched on right before the next download starts

    def _update_worker(self):
        try:
            proc = subprocess.run([sys.executable, "-m", "pip", "install", "--upgrade", "yt-dlp"],
                                  capture_output=True, text=True, timeout=300,
                                  creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            output = (proc.stdout or "") + (proc.stderr or "")
            if proc.returncode != 0:
                raise RuntimeError(output.strip().splitlines()[-1] if output.strip() else "pip failed")
            self.ui(self._update_done, "Successfully installed" in output, "")
        except Exception as exc:                    # noqa: BLE001
            log_error("updating yt-dlp", exc)
            self.ui(self._update_done, False, str(exc))

    def _update_done(self, changed, error):
        self.update_btn.setEnabled(True)
        self.update_btn.setText("Update downloader")
        self._show_versions()
        if error:
            text, ok = f"Could not update: {error}\nCheck your internet connection and try again.", False
        elif changed:
            ready = self.app.pages["media"].idle() and activate_ytdlp_wheel()
            self._show_versions()
            text, ok = (("Updated and ready. You can try the download again now." if ready else
                         "Updated. It will be used for your next download."), True)
        else:
            text, ok = "Already up to date.", True
        self._note(text, "ok" if ok else "err")
        self.app.toast.popup(ok, text, title="Downloader" if ok else "")

    # -- app updates: compares this version with the JSON file the programmer publishes (UPDATE_URL) --
    def _check_app_update(self, silent=False):
        if not UPDATE_URL:
            if not silent:
                self._note("Update checking isn't set up in this version yet.", "err")
            return
        if not silent:
            self.check_btn.setEnabled(False)
            self.check_btn.setText("Checking...")
            self._note("Looking for a newer version of DocuHalo...")
        threading.Thread(target=self._app_update_worker, args=(silent,), daemon=True).start()

    def auto_check(self):
        """Once a day, quietly. Says something only when a newer version exists."""
        today = datetime.now().date().isoformat()
        if UPDATE_URL and self.app.store.get("last_update_check") != today:
            self.app.store.set("last_update_check", today)
            self._check_app_update(silent=True)

    def _app_update_worker(self, silent):
        try:
            raw = fetch_bytes(UPDATE_URL, timeout=10)
            if raw is None:
                raise RuntimeError("could not reach the update address")
            info = json.loads(raw.decode("utf-8"))
            latest = str(info["version"]).strip()
            version_tuple(latest)                                   # must look like a version
            link = str(info.get("url", "")).strip()
            if link and not is_valid_url(link):
                link = ""                                           # only ever open real web links
            self.ui(self._app_update_done, latest, link, str(info.get("notes", "")).strip()[:300], "", silent)
        except Exception as exc:                    # noqa: BLE001
            log_error("checking for app updates", exc)
            self.ui(self._app_update_done, "", "", "", str(exc), silent)

    def _app_update_done(self, latest, link, notes, error, silent):
        self.check_btn.setEnabled(True)
        self.check_btn.setText("Check for app updates")
        if error:
            if not silent:
                self._note(f"Could not check for updates: {error}\nCheck your internet connection and try again.",
                           "err")
            return
        if version_tuple(latest) > version_tuple(APP_VERSION):
            self.new_link = link
            self.get_btn.setText(f"Install version {latest}")
            self.get_btn.setEnabled(True)
            self.get_btn.setVisible(bool(link))
            self._note(f"A new version of DocuHalo is available: {latest} (you have {APP_VERSION})."
                       + (f"\n{notes}" if notes else ""), "ok")
            if silent:
                self.app.toast.popup(True, f"DocuHalo {latest} is available. Open Settings to get it.",
                                     title="Update available")
        else:
            self.get_btn.hide()
            if not silent:
                self._note("DocuHalo is up to date.", "ok")

    def _open_update_page(self):
        """Fallback: open the download link in the browser."""
        if is_valid_url(self.new_link):
            import webbrowser
            webbrowser.open(self.new_link)

    # -- one-click install: download the DocuHalo installer and run it silently; it closes this copy,
    #    replaces the files and starts the new version --
    def _install_update(self):
        if not is_valid_url(self.new_link):
            return
        if sys.platform != "win32" or not getattr(sys, "frozen", False):     # running from source
            self._note("DocuHalo can only install itself from the .exe, so the download page was opened.")
            self._open_update_page()
            return
        self.get_btn.setEnabled(False)
        self.check_btn.setEnabled(False)
        self.install_bar.setRange(0, 1000)
        self.install_bar.setValue(0)
        self.install_bar.show()
        self._note("Downloading the new version...")
        threading.Thread(target=self._install_worker, args=(self.new_link,), daemon=True).start()

    def _install_worker(self, link):
        try:
            import urllib.request
            folder = Path(tempfile.gettempdir()) / "DocuHalo_update"
            folder.mkdir(parents=True, exist_ok=True)
            setup = folder / "DocuHalo-Setup.exe"
            part = folder / "DocuHalo-Setup.exe.part"
            req = urllib.request.Request(link, headers={"User-Agent": "Mozilla/5.0"})
            done, last = 0, 0.0
            with urllib.request.urlopen(req, timeout=30) as resp, open(part, "wb") as out:     # noqa: S310
                total = int(resp.headers.get("Content-Length") or 0)
                while True:
                    chunk = resp.read(1 << 20)
                    if not chunk:
                        break
                    out.write(chunk)
                    done += len(chunk)
                    if time.time() - last > 0.15:
                        last = time.time()
                        self.ui(self._install_progress, done, total)
            with open(part, "rb") as check:
                head = check.read(2)
            if (total and done != total) or done < (5 << 20) or head != b"MZ":
                raise RuntimeError("The download was incomplete or is not a program file.")
            os.replace(part, setup)
            self._run_installer(setup)
            self.ui(self._install_progress, done, done)
            self.ui(self._install_restart)
        except Exception as exc:                    # noqa: BLE001
            log_error("installing the app update", exc)
            self.ui(self._install_failed, str(exc))

    def _install_progress(self, done, total):
        if total:
            self.install_bar.setValue(int(done * 1000 / total))
            self._note(f"Downloading the new version... {done >> 20} MB of {total >> 20} MB")
        else:
            self.install_bar.setRange(0, 0)
            self._note(f"Downloading the new version... {done >> 20} MB")

    @staticmethod
    def _run_installer(setup):
        """Start the installer on its own. It closes DocuHalo, swaps in the new files and reopens the app."""
        # the new copy must not inherit this one's PyInstaller settings, or it would try to reuse our temp folder
        env = {k: v for k, v in os.environ.items() if not k.startswith(("_PYI", "_MEIPASS2"))}
        env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
        flags = 0x00000008 | 0x00000200             # detached, own process group (survives this app closing)
        subprocess.Popen([str(setup), "/SILENT", "/SUPPRESSMSGBOXES", "/NORESTART",
                          "/CLOSEAPPLICATIONS"],
                         env=env, creationflags=flags, close_fds=True,
                         stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

    def _install_restart(self):
        self._note("Installing... DocuHalo will close and reopen by itself.", "ok")
        QTimer.singleShot(800, QApplication.quit)
        QTimer.singleShot(5000, lambda: os._exit(0))        # in case something keeps the app open

    def _install_failed(self, error):
        self.install_bar.hide()
        self.install_bar.setRange(0, 1000)
        self.get_btn.setEnabled(True)
        self.check_btn.setEnabled(True)
        self._note(f"The update could not be installed: {error}\nYou can try again, or download it by hand "
                   "from the page that was just opened.", "err")
        self._open_update_page()

    def _show_tours(self):
        self.app.store.set("tours_seen", [])
        self.app.store.set("tour_done", False)
        self.app.start_tour()

    def _pick_folder(self):
        path = QFileDialog.getExistingDirectory(self, "Default save folder", self.folder.text())
        if not path:
            return
        path = str(Path(path))
        self.folder.setText(path)
        for key in ("default_folder", "doc_out", "media_out"):
            self.app.store.set(key, path)
        for key in ("docs", "media"):
            self.app.pages[key].out_edit.setText(path)


# --------------------------------------------------------------------------- #
# Main window
# --------------------------------------------------------------------------- #
# --------------------------------------------------------------------------- #
# Tutorial
# --------------------------------------------------------------------------- #
# Each entry: the steps for one tool, then an optional tip.
TUTORIALS = {
    "pdf2word": (["Click + Add files, drop PDFs on the window, or press Ctrl+V.",
                  "Check the save folder.", "Click Convert to Word."],
                 "Works best with PDFs whose text you can select."),
    "ocr": (["Add your scanned PDFs.", "Check the save folder.", "Click Make searchable."],
            "Pages that already have text are kept as they are. Reads English text and needs Tesseract installed."),
    "pdf2xlsx": (["Add your PDF files.", "Check the save folder.", "Click Convert to Excel."],
                 "Best for PDFs with tables. Check the result, as columns may split. Scanned pages can't be read."),
    "pdf2ppt": (["Add your PDF files.", "Check the save folder.", "Click Convert to PowerPoint."],
                "Each page becomes a picture, so the text can't be edited."),
    "pdf2img": (["Add your PDF files.", "Choose PNG or JPG and the resolution.", "Click Export images."],
                "150 dpi is good for most uses. Use 300 dpi for printing."),
    "pdf2txt": (["Add PDFs, photos or screenshots.", "Check the save folder.", "Click Extract text."],
                "Images and scanned pages need Tesseract installed."),
    "office2pdf": (["Add Word, Excel, PowerPoint or text files.", "Check the save folder.",
                    "Tick Add page numbers if you want the PDF numbered. Choose the look and the position, "
                    "and tick Don't number the first page if it is a cover.", "Click Convert to PDF."],
                   "Needs LibreOffice or Microsoft Word installed. If it is missing, click Install LibreOffice."),
    "img2pdf": (["Add your images.", "Use the arrows to put them in page order.",
                 "Choose the page size and file name.",
                 "Tick Add page numbers if you want the pages numbered.", "Click Create PDF."], ""),
    "watermark": (["Add your PDF files.",
                   "Pick at least one: a logo, text, page numbers, a header or a footer.",
                   "Logo: click a dot on the little page to choose where it goes, then pick a size. "
                   "Text: type the wording and choose how strong it looks.",
                   "Want full control? Click Place on page to drag, resize and fade it by hand.",
                   "Page numbers: pick the style and the spot. Tick Don't number the first page for a cover.",
                   "Click Apply to PDF."],
                  "In Place on page, drag a corner to resize. Opacity sets how see-through it is. "
                  "A header or footer text still shows on the first page."),
    "sign": (["Choose a PDF, then click Open signing window.",
              "Draw your signature, or click Image to use a picture.",
              "Click the page where it goes. Drag it to move it, or drag a corner to resize it.",
              "Click Save signed PDF."],
             "Use Place on to sign several pages at once. Your last signature is remembered."),
    "merge": (["Add at least two PDFs.", "Use the arrows to set the order.",
               "Type the output file name.",
               "Tick Add page numbers to number the whole merged PDF from 1.", "Click Merge PDFs."], ""),
    "split": (["Choose a PDF.", "Type the pages you want, such as 1-3, 5, 8- (empty means all).",
               "Tick the box if you want one file per page.", "Click Split PDF."], ""),
    "imgtools": (["Add your pictures.", "Choose a size, a format and the quality.", "Click Convert images."],
                 "PNG is lossless, so quality only changes JPG and WEBP. Pictures are never made bigger. "
                 "An SVG you add becomes a PNG unless you pick another format."),
    "mediaconv": (["Add your audio or video files.", "Choose MP3, M4A or MP4.",
                   "To cut a clip, type a start and end such as 0:30 and 1:45.", "Click Convert."],
                  "The first time, DocuHalo downloads the converter it needs (about 110 MB, once). Long videos take a while, and you can cancel."),
    "compress": (["Add your PDF files.", "Pick a compression level.", "Click Compress PDF."],
                 "Higher levels make smaller files but lower image quality."),
    "organize": (["Choose a PDF, then click Open page organizer.",
                  "Drag pages or use the Move, Rotate and Delete buttons.", "Click Save new PDF."], ""),
    "protect": (["Choose a PDF.", "Type a password twice.", "Click Protect PDF."],
                "Keep the password safe. You need it to open the file."),
    "unlock": (["Choose a PDF.", "Type its current password.", "Click Unlock PDF."],
               "You need to know the password."),
    "media": (["Open the Media Downloader tab.",
               "Paste one or more links. Or copy a link anywhere and click Add link when DocuHalo offers it.",
               "Choose video or audio, and the quality.",
               "Audio: leave Add cover art ticked to put the picture, title and artist inside the file.",
               "Video: if the video has subtitles, a Download subtitles option appears. Pick a language, and choose a separate .srt file or subtitles inside the video.",
               "Choose the save folder, then start the download."],
              "Cover art works for MP3 and M4A, not WAV. The first download also gets a small helper by itself (once). "
              "Only download content you're allowed to."),
}


class TutorialDialog(Dialog):
    """Topics on the left, numbered steps for the chosen one on the right."""

    def __init__(self, parent, start):
        super().__init__(parent)
        self.setWindowTitle("How to use DocuHalo")
        self.resize(780, 640)
        self.keys = list(TUTORIALS)
        self.topics = QListWidget()
        self.topics.addItems([TOOL_BY_KEY[k]["title"] if k in TOOL_BY_KEY else "Media Downloader"
                              for k in self.keys])
        self.topics.setFixedWidth(220)
        self.heading = label("", "title", wrap=True)
        self.steps = label("", wrap=True)
        self.tip = label("", "muted", wrap=True)
        self.back_btn = nav_button("‹", "Previous topic", lambda: self._go(-1))
        self.next_btn = nav_button("›", "Next topic", lambda: self._go(1))
        self.count = label("", "muted")
        page = boxed(QVBoxLayout, self.heading, self.steps, self.tip, 1, spacing=16,
                     margins=(16, 4, 8, 4))
        body = boxed(QHBoxLayout, self.topics, page)
        body.layout().setStretch(1, 1)
        lay = QVBoxLayout(self)
        lay.addWidget(body, 1)
        lay.addWidget(boxed(QHBoxLayout, pager(self.back_btn, self.count, self.next_btn), 1,
                            button("Replay tour", self._replay),
                            button("Close", self.accept, "accent")))
        self.topics.currentRowChanged.connect(self._show)
        self.topics.setCurrentRow(self.keys.index(start) if start in self.keys else 0)

    def _replay(self):
        window = self.parent()
        self.accept()
        QTimer.singleShot(0, window.start_tour)

    def _go(self, step):
        self.topics.setCurrentRow(self.topics.currentRow() + step)

    NO_NAME_BOX = ("merge", "img2pdf", "pdf2img", "sign", "organize", "media")      # they name the file another way
    MAKES_PDF = ("office2pdf", "img2pdf", "merge", "watermark", "sign", "compress", "organize", "protect",
                 "unlock", "split")

    def _show(self, row):
        key = self.keys[row]
        steps, tip = tutorial_steps(key)
        self.count.setText(f"{row + 1} of {len(self.keys)}")
        self.heading.setText(self.topics.item(row).text())
        self.steps.setText("\n\n".join(f"{n}.  {text}" for n, text in enumerate(steps, 1)))
        self.tip.setText(f"Tip: {tip}" if tip else "")
        self.back_btn.setEnabled(row > 0)
        self.next_btn.setEnabled(row < len(self.keys) - 1)


def tutorial_steps(key):
    """The numbered steps for one tool (shared by the How to use window and the card on each tool page)."""
    steps, tip = TUTORIALS[key]
    steps = list(steps)
    if key not in TutorialDialog.NO_NAME_BOX:
        steps.insert(len(steps) - 1, "With one file added, you can type a new name in the FILE NAME box.")
    if key in TutorialDialog.MAKES_PDF:
        steps.append("When it is done, click Print to preview the pages and print the PDF.")
    return steps, tip


TAB_INFO = {
    "docs": "The Documents tab converts, merges, splits, signs and protects your files.",
    "media": "The Media Downloader tab saves video or audio from a link.",
    "history": "The History tab lists your recent conversions and downloads.",
    "settings": "The Settings tab changes your save folder, theme and accent color.",
}


def underline_style() -> str:
    return ("border-radius: 1px; background: qlineargradient(x1:0, y1:0, x2:1, y2:0, "
            f"stop:0 {accent_glow()}, stop:1 {ACCENT});")


class Backdrop(QWidget):
    """Window background with two soft glows, painted in the current colors."""

    def paintEvent(self, event):
        p = QPainter(self)
        p.fillRect(self.rect(), QColor(C["bg"]))
        for x, y, color in ((0.0, 0.15, accent_glow()), (1.0, 0.9, ACCENT)):
            center = QPointF(self.width() * x, self.height() * y)
            glow = QRadialGradient(center, self.width() * 0.5)
            tint = QColor(color)
            tint.setAlpha(22)
            glow.setColorAt(0.0, tint)
            tint.setAlpha(0)
            glow.setColorAt(1.0, tint)
            p.fillRect(self.rect(), glow)


class Tour(QWidget):
    """First-visit guide for each tab: dims the window and lights up one part at a time."""

    def __init__(self, window, tool=None):
        super().__init__(window)
        self.window_, self.index, self.hole, self.tool_key = window, 0, QRect(), tool
        self.key = window.current
        self.page = window.pages[self.key]
        self.setStyleSheet(STYLE)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.bubble = QFrame(self)
        self.bubble.setObjectName("toast")
        self.bubble.setFixedWidth(340)
        self.count = label("", "field")
        self.text = label("", "bold", wrap=True)
        self.back_btn = button("Back", lambda: self._go(self.index - 1))
        self.next_btn = button("Next", lambda: self._go(self.index + 1), "accent")
        lay = QVBoxLayout(self.bubble)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(10)
        lay.addWidget(self.count)
        lay.addWidget(self.text)
        lay.addWidget(boxed(QHBoxLayout, button("Skip", self.finish), 1, self.back_btn, self.next_btn))
        about = (lambda: [window.tabs[self.key]], TAB_INFO[self.key])     # first: what is this tab?
        last = (lambda: [window.help_btn], "Need help later? Click How to use.")
        if self.key in ("docs", "media"):           # show options that normally wait for a file or a link
            self.page.tour_preview = (tool.split("-")[1] if tool and tool.startswith("media-")
                                      else "all" if self.key == "media" else True)
            self.page.refresh_ready()
        if tool and self.key == "docs":             # a tour of one document tool
            self.steps = [*self.page.tool_tour(tool), last]
        elif tool:                                  # a tour of Video or Audio only
            self.steps = [*self.page.tour_steps(tool == "media-audio"), last]
        else:
            self.steps = [about, *self._steps(self.key, self.page), last]
        self.setGeometry(window.rect())
        self.show()
        self.raise_()
        self.setFocus()
        self._go(0)

    def _steps(self, key, page):
        """(widgets to light up, note) for each step of one tab."""
        def block(widget):                          # a field together with its title
            return lambda: [widget.parentWidget().parentWidget()]

        if key == "media":
            return [
                (block(page.url_edit), "Paste your video or playlist link here, or click Paste."),
                (lambda: [page.watch_check],
                 "Copy a link anywhere and DocuHalo offers to add it. Untick this if you don't want that."),
                (block(page.mode), "Choose video or audio only."),
                (lambda: [page.afmt_stack, page.abit_stack],
                 "Audio only: choose the format and the quality here."),
                (lambda: [page.cover_check], "Audio: put the cover picture, title and artist inside the file."),
                (lambda: [page.subs_row], "Video: when the video has subtitles, tick here to download them and choose the language."),
                (block(page.out_edit), "Your download is saved in this folder."),
                (lambda: [page.primary_btn], "Click Download. It turns on after you add a valid link."),
            ]
        if key == "history":
            return [
                (lambda: [page.search], "Type a name to find a past conversion or download."),
                (lambda: [page.filter.parentWidget()],
                 "Show All, Document or Media. Clear history empties the list."),
                (lambda: [page.list_layout.itemAt(0).widget()],
                 "Your recent work appears here. You can open the file or its folder. "
                 "The ✕ removes it from the list only, not your file."),
            ]
        if key == "settings":
            return [
                (block(page.folder), "Choose where your files are saved by default."),
                (lambda: [page.theme.parentWidget()], "Pick Light, Dark or Follow Windows."),
                (lambda: [next(iter(page.swatches.values())).parentWidget().parentWidget()],
                 "Pick the color of the buttons and highlights."),
                (lambda: [page.tours_btn], "Click here any time to see the guides again."),
                (lambda: [page.versions], "This shows your DocuHalo version and the downloader version."),
                (lambda: [page.check_btn], "Check for app updates. If there is a new version, a Download button appears."),
                (lambda: [page.auto_box], "Leave this on: DocuHalo updates the downloader by itself, so downloads keep working."),
                (lambda: [page.update_btn], "Click here to check for a newer downloader right now."),
            ]
        return [
            (lambda: list(page.tiles.values()), "Pick what you want to do."),
            (lambda: [page.multi_box if page.tool.get("multi") else page.single_box],
             "Add your file here: use the button or box, drag a file in, or press Ctrl+V."),
            (lambda: [page.opts.get(page.tool["key"])],
             "More choices for this tool appear here, such as page numbers or quality."),
            (block(page.out_edit), "Your finished file is saved in this folder."),
            (lambda: [page.name_block], "Want a different file name? Change it here. Leave it to keep the original."),
            (lambda: [page.primary_btn], "Click this to start."),
        ]

    def _targets(self, index):
        """The parts of the window a step lights up that are on screen right now."""
        return [w for w in self.steps[index][0]() if w is not None and w.isVisible()]

    def _go(self, index):
        step = 1 if index >= self.index else -1
        while 0 <= index < len(self.steps) and not self._targets(index):
            index += step                           # e.g. the file name box only shows once a file is added
        if index >= len(self.steps):
            return self.finish()
        self.index = max(0, index)
        widgets, text = self.steps[self.index]
        self.count.setText(f"STEP {self.index + 1} OF {len(self.steps)}")
        self.text.setText(text)
        self.back_btn.setVisible(self.index > 0)
        self.next_btn.setText("Done" if self.index == len(self.steps) - 1 else "Next")
        targets = self._targets(self.index)
        if self.index == 0:
            self.page.verticalScrollBar().setValue(0)
        elif self.page.widget() is not None and self.page.widget().isAncestorOf(targets[0]):
            self.page.ensureWidgetVisible(targets[0], 0, 180)     # leave room for the note
        QTimer.singleShot(30, self.place)           # after the scroll has happened

    def place(self):
        """Move the light and the note to the current target."""
        hole = QRect()
        for w in self._targets(self.index):
            hole = hole.united(QRect(w.mapTo(self.window_, QPoint(0, 0)), w.size()))
        self.hole = hole.adjusted(-8, -8, 8, 8)
        height = self.bubble.layout().totalHeightForWidth(340)
        self.bubble.setFixedHeight(height)
        x = max(12, min(self.hole.center().x() - 170, self.width() - 352))
        y = self.hole.bottom() + 12                 # below the target, or above if no room
        if y + height > self.height() - 12:
            y = self.hole.top() - height - 12
        y = max(12, min(y, self.height() - height - 12))
        self.bubble.move(x, y)
        self.update()

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        shade, light = QPainterPath(), QPainterPath()
        shade.addRect(QRectF(self.rect()))
        light.addRoundedRect(QRectF(self.hole), 14, 14)
        p.fillPath(shade.subtracted(light), QColor(0, 0, 0, 165))
        p.setPen(QPen(QColor(ACCENT), 3))
        p.drawPath(light)

    def mousePressEvent(self, event):
        event.accept()                              # nothing behind can be clicked

    def keyPressEvent(self, event):
        if event.key() == Qt.Key.Key_Escape:
            self.finish()

    def finish(self):
        if self.key in ("docs", "media"):
            self.page.tour_preview = False
            self.page.refresh_ready()
        if not self.tool_key or self.tool_key.startswith("media-"):
            seen = self.window_.store.get("tours_seen", [])
            self.window_.store.set("tours_seen", sorted({*seen, self.tool_key or self.key}))
        self.window_.tour = None
        self.page.verticalScrollBar().setValue(0)
        self.hide()
        self.deleteLater()


class App(QMainWindow):
    def __init__(self):
        super().__init__()
        self.store = Store()
        self.fading = True                          # no theme changes while building
        mode = self.store.get("theme", "dark")
        self.dark = is_dark(mode)
        apply_theme(self.dark, self.store.get("accent", ACCENTS["Indigo"]), mode == "system")
        self.setWindowTitle("DocuHalo")
        self.resize(1100, 860)
        self.setMinimumSize(960, 680)

        root = Backdrop()
        self.setCentralWidget(root)
        lay = QVBoxLayout(root)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        logo = self.logo = label()
        logo.setFixedSize(40, 40)
        logo.setScaledContents(True)
        self._paint_logo()
        tabs = []
        self.tabs = {}
        for key, text in (("docs", "Documents"), ("media", "Media Downloader"), ("history", "History"), ("settings", "Settings")):
            tab = button(text, lambda k=key: self.show_page(k), "tab")
            tab.setCheckable(True)
            tab.setToolTip(TAB_INFO[key])           # shown when the mouse rests on the tab
            self.tabs[key] = tab
            tabs.append(tab)
        help_btn = self.help_btn = button("?  How to use", self.show_tutorial, "quiet")
        self.nav = boxed(QHBoxLayout, logo, label("DocuHalo", "brand"), *tabs, 1, help_btn,
                         name="nav", spacing=10, margins=(28, 0, 14, 0))
        self.nav.layout().insertSpacing(2, 26)
        self.nav.setFixedHeight(66)
        lay.addWidget(self.nav)

        self.underline = QFrame(self.nav)
        self.underline.setStyleSheet(underline_style())
        self.line_anim = QPropertyAnimation(self.underline, b"geometry", self)
        self.line_anim.setDuration(150)
        self.line_anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        self.stack = QStackedWidget()
        lay.addWidget(self.stack)
        self.pages = {"docs": DocumentsPage(self), "media": MediaPage(self), "history": HistoryPage(self),
                      "settings": SettingsPage(self)}
        for page in self.pages.values():
            self.stack.addWidget(page)
        self.toast = Toast(self)
        self.tour = None
        for number, key in enumerate(self.tabs, 1):         # Ctrl+1 ... Ctrl+4
            QShortcut(QKeySequence(f"Ctrl+{number}"), self, lambda k=key: self.show_page(k))
            self.tabs[key].setToolTip(f"{TAB_INFO[key]}  (Ctrl+{number})")
        start = self.store.get("last_page")
        self.current = None
        for part in (self.nav, self.toast, *self.pages.values()):
            self._style(part)
        self.show_page(start if start in self.pages else "docs")
        self.fading = False
        hints = QApplication.instance().styleHints()
        if hasattr(hints, "colorSchemeChanged"):
            hints.colorSchemeChanged.connect(lambda _s: self._windows_theme_changed())
        QTimer.singleShot(4000, self.pages["settings"].auto_check)
        QTimer.singleShot(9000, self.pages["settings"].auto_update_downloader)

    def _paint_logo(self):
        """Header logo, window and taskbar icon all follow the accent color."""
        self.logo.setPixmap(logo_pixmap(ACCENT))
        icon = QIcon(logo_pixmap(ACCENT))
        QApplication.instance().setWindowIcon(icon)
        self.setWindowIcon(icon)

    def show_tutorial(self):
        """Opens on the tool you're using now."""
        start = "media" if self.current == "media" else self.pages["docs"].tool["key"]
        TutorialDialog(self, start).exec()

    def start_tour(self, tool=None):
        if tool and tool.startswith("media-"):
            self.show_page("media")
        elif tool:                                  # a tour of one document tool runs on the Documents tab
            self.show_page("docs")
        if self.tour is None:
            self.tour = Tour(self, tool)

    def maybe_tour(self):
        """Start the current tab's tour the first time that tab is opened."""
        seen = set(self.store.get("tours_seen", []))
        if self.store.get("tour_done"):             # saw the Documents tour in the earlier version
            seen.add("docs")
        if self.isVisible() and self.current not in seen:
            self.start_tour()

    def show_page(self, key):
        self.tabs[key].setChecked(True)
        for k, tab in self.tabs.items():
            tab.setChecked(k == key)
        if key == self.current:
            return
        first, self.current = self.current is None, key
        self._style(self.pages[key])                # in case it still has the old colours
        if key == "history":
            self.pages[key].refresh()
        self.stack.setCurrentWidget(self.pages[key])
        self.store.set("last_page", key)
        QTimer.singleShot(0, lambda: self._move_underline(not first))
        QTimer.singleShot(300, self.maybe_tour)

    def _move_underline(self, animate):
        tab = self.tabs[self.current]
        goal = QRect(tab.x(), self.nav.height() - 3, tab.width(), 3)
        self.line_anim.stop()
        if animate:
            self.line_anim.setStartValue(self.underline.geometry())
            self.line_anim.setEndValue(goal)
            self.line_anim.start()
        else:
            self.underline.setGeometry(goal)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "toast"):
            self.toast.reposition()
        if getattr(self, "tour", None):
            self.tour.setGeometry(self.rect())
            QTimer.singleShot(30, lambda: self.tour and self.tour.place())

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, lambda: self._move_underline(False))
        QTimer.singleShot(400, self.maybe_tour)

    def _style(self, widget):
        """Give one part of the window the current stylesheet, only if it doesn't have it yet."""
        if widget.styleSheet() != STYLE:
            widget.setStyleSheet(STYLE)

    def set_theme(self, mode=None, accent=None):
        if self.fading:                             # ignore clicks during the cross-fade
            return self.pages["settings"].sync()
        self.fading = True
        # wait one frame so the button you pressed is drawn before the work starts
        QTimer.singleShot(15, lambda: self._switch_theme(mode, accent))

    def _switch_theme(self, mode, accent):
        fader = Fader(self, self._fade_done)        # 1. keep a picture of the old look on top
        if mode:
            self.store.set("theme", mode)
        if accent:
            self.store.set("accent", accent)
        mode = self.store.get("theme", "dark")
        dark = is_dark(mode)
        apply_theme(dark, self.store.get("accent", ACCENTS["Indigo"]), mode == "system")
        for part in (self.nav, self.toast, self.pages[self.current]):   # 2. only what's visible
            self._style(part)
        if dark != self.dark:
            self.dark = dark
        self.underline.setStyleSheet(underline_style())
        self._paint_logo()
        self.pages["settings"].sync()
        if self.current == "history":
            self.pages["history"].refresh()
        fader.anim.start()                          # 3. fade the picture away

    def _windows_theme_changed(self):
        if not self.fading and self.store.get("theme") == "system" and is_dark("system") != self.dark:
            self.set_theme()

    def _fade_done(self):
        self.fading = False
        QTimer.singleShot(30, self._style_hidden)

    def _style_hidden(self):
        """Restyle the other pages one at a time, after the animation, so nothing stutters."""
        if self.fading:
            return
        for page in self.pages.values():
            if page.styleSheet() != STYLE:
                page.setStyleSheet(STYLE)
                return QTimer.singleShot(30, self._style_hidden)

    def record(self, kind, title, folder, result=None):
        items = self.store.get("history", [])
        items.insert(0, {"kind": kind, "title": title, "folder": str(folder),
                         "path": str(result) if result and result.is_file() else "",
                         "size": result_size(result) if result else 0,
                         "time": datetime.now().isoformat(timespec="seconds")})
        self.store.set("history", items[:50])
        if self.current == "history":
            self.pages["history"].refresh()


if __name__ == "__main__":
    # A windowed .exe has no console, so give libraries that print somewhere to write.
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    if sys.platform == "win32":                     # show our own icon on the taskbar
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("DocuHalo.App")
    setup_logging()
    qt = QApplication(sys.argv)
    # inside the .exe, bundled files are unpacked to sys._MEIPASS
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
    icon = next((base / n for n in ("docuhalo.ico", "toolbox.ico") if (base / n).exists()), None)
    if icon:
        qt.setWindowIcon(QIcon(str(icon)))
    qt.setStyle("Fusion")
    window = App()
    window.show()
    sys.exit(qt.exec())