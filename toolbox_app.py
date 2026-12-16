"""
Toolbox - Document Tools + Media Downloader + History
=========================================================
Modern desktop app (CustomTkinter) with a top navigation bar and three pages:

  1. Documents  - PDF -> Word / Images / Text, Office -> PDF, Images -> PDF,
                  Merge, Split, Compress, Protect and Unlock PDFs
  2. Media      - yt-dlp downloader with quality selection (video resolution,
                  audio format and bitrate), playlist support and cancel
  3. History    - everything you converted or downloaded, with "Open folder"

Install:
    pip install customtkinter pdf2docx pymupdf yt-dlp

Optional (Office -> PDF):
    LibreOffice (free)  OR  Microsoft Word + `pip install docx2pdf` (.docx only)

Run:
    python toolbox_app.py
"""

from __future__ import annotations

import atexit
import json
import logging
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tkinter
import tkinter.font
from datetime import datetime
from pathlib import Path
from tkinter import filedialog
from urllib.parse import parse_qs, urlparse

import customtkinter as ctk

ctk.set_default_color_theme("blue")

# --------------------------------------------------------------------------- #
# Design tokens: (light, dark) tuples so everything follows the theme switch
# --------------------------------------------------------------------------- #
BG = ("#f4f5f9", "#0e1016")
NAV_BG = ("#ffffff", "#141720")
CARD = ("#ffffff", "#171a23")
INPUT = ("#f1f3f8", "#0e1016")
BORDER = ("#e2e5ee", "#272b38")
HOVER = ("#e9ecf5", "#222634")
TEXT = ("#111827", "#f3f4f6")
MUTED = ("#6b7280", "#9ca3af")
WARN_BG = ("#fff6e0", "#2a2314")
WARN_BORDER = ("#f0d9a8", "#5a4a1f")
ACCENT = "#6366f1"
ACCENT_HOVER = "#4f46e5"
GREEN = "#22a861"
RED = "#e5484d"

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


def ffmpeg_available() -> bool:
    return shutil.which("ffmpeg") is not None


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


NO_OFFICE_MSG = ("No Office converter found. Install LibreOffice (free, libreoffice.org) - or, "
                 "for .docx files only, install Microsoft Word and run: pip install docx2pdf")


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
        fitz = import_pymupdf()
        src = job["files"][0]
        doc = open_pdf(fitz, src)
        try:
            total, chunks = doc.page_count, []
            for i, page in enumerate(doc):
                chunks.append(page.get_text())
                report((i + 1) / total, f"Reading page {i + 1} of {total}...")
        finally:
            doc.close()
        text = "\n\n".join(chunks)
        if not text.strip():
            raise ValueError("No text found. This PDF is probably scanned images (it would need OCR).")
        out = unique_path(job["out_dir"] / f"{src.stem}.txt")
        out.write_text(text, encoding="utf-8")
        return out, f"Done! Text saved to:\n{out}"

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
            was_locked = doc.needs_pass
            if was_locked and not doc.authenticate(pw):
                raise ValueError("Wrong password.")
            report(None, "Removing password...")
            doc.save(str(out), encryption=fitz.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
        finally:
            doc.close()
        note = "" if was_locked else "\n(This PDF had no password; a clean copy was saved.)"
        return out, f"Done! Unlocked copy saved to:\n{out}{note}"


# --------------------------------------------------------------------------- #
# Extra design tokens used by the redesigned UI
# --------------------------------------------------------------------------- #
ACCENT_SOFT = ("#eef0ff", "#1c2040")
OK_BG = ("#e8f7ef", "#12261c")
OK_BORDER = ("#b8e6cc", "#1f4a34")
ERR_BG = ("#fdecec", "#2a1517")
ERR_BORDER = ("#f5c2c4", "#5a2328")
PINK = "#db2777"

# Set to False if the app ever feels slow on your PC: every animation is skipped.
ANIMATIONS = True

THEMED: list = []          # custom canvas widgets that must repaint on theme change


def col(value):
    """Resolve a (light, dark) colour token to a single colour for the current theme."""
    if isinstance(value, (tuple, list)):
        return value[1] if ctk.get_appearance_mode() == "Dark" else value[0]
    return value


def hex_mix(a: str, b: str, t: float) -> str:
    """Blend two #rrggbb colours (t = 0..1)."""
    a, b = a.lstrip("#"), b.lstrip("#")
    out = []
    for i in (0, 2, 4):
        x, y = int(a[i:i + 2], 16), int(b[i:i + 2], 16)
        out.append(round(x + (y - x) * t))
    return "#%02x%02x%02x" % tuple(out)


def ease_out(t: float) -> float:
    return 1 - (1 - t) ** 3


def ease_in_out(t: float) -> float:
    return t * t * (3 - 2 * t)


def dpi_scale(widget) -> float:
    """The same scale factor CustomTkinter uses, so our canvas widgets match the rest of the UI."""
    try:
        from customtkinter.windows.widgets.scaling.scaling_tracker import ScalingTracker
        return max(0.5, float(ScalingTracker.get_widget_scaling(widget)))
    except Exception:                              # noqa: BLE001
        pass
    try:
        return max(1.0, widget.winfo_fpixels("1i") / 96)
    except Exception:                              # noqa: BLE001
        return 1.0


def rounded_points(x1, y1, x2, y2, r):
    return [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
            x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]


class Tween:
    """Time-based animation: fn(progress 0..1) is called for `ms` milliseconds.
    Time-based means a slow frame drops a step instead of slowing the whole animation."""

    def __init__(self, widget):
        self.w, self.job = widget, None

    def run(self, ms: int, fn, done=None, easing=ease_out):
        self.cancel()
        if not ANIMATIONS:                          # animations off: jump straight to the end
            fn(1.0)
            if done:
                done()
            return
        t0 = time.perf_counter()

        def step():
            t = min(1.0, (time.perf_counter() - t0) * 1000 / ms)
            fn(easing(t))
            if t < 1.0:
                self.job = self.w.after(25, step)
            else:
                self.job = None
                if done:
                    done()
        step()

    def cancel(self):
        if self.job is not None:
            try:
                self.w.after_cancel(self.job)
            except Exception:                      # noqa: BLE001
                pass
            self.job = None


# --------------------------------------------------------------------------- #
# Reusable widgets
# --------------------------------------------------------------------------- #
class Segmented(ctk.CTkFrame):
    """Pill-style toggle with readable text in both light and dark mode."""

    def __init__(self, master, values, variable, command=None):
        super().__init__(master, fg_color=INPUT, corner_radius=12,
                         border_width=1, border_color=BORDER)
        self.var, self.command, self.buttons = variable, command, {}
        for i, value in enumerate(values):
            btn = ctk.CTkButton(self, text=value, height=36, corner_radius=9,
                                font=ctk.CTkFont(size=13, weight="bold"),
                                command=lambda v=value: self.select(v))
            btn.grid(row=0, column=i, padx=(4 if i == 0 else 2, 4 if i == len(values) - 1 else 2), pady=4)
            self.buttons[value] = btn
        self._refresh()

    def select(self, value):
        self.var.set(value)
        self._refresh()
        if self.command:
            self.command(value)

    def _refresh(self):
        current = self.var.get()
        for value, btn in self.buttons.items():
            if value == current:
                btn.configure(fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white")
            else:
                btn.configure(fg_color="transparent", hover_color=HOVER, text_color=TEXT)


class NavTab(ctk.CTkFrame):
    """Nav item. The sliding underline is drawn once by the App, not per tab."""

    def __init__(self, master, text: str, command):
        super().__init__(master, fg_color="transparent")
        self.btn = ctk.CTkButton(self, text=text, command=command, height=38, corner_radius=8,
                                 fg_color="transparent", hover_color=HOVER, text_color=MUTED,
                                 font=ctk.CTkFont(size=14, weight="bold"))
        self.btn.pack(padx=6, pady=(12, 0))

    def set_active(self, active: bool):
        self.btn.configure(text_color=TEXT if active else MUTED)


class Tile(tkinter.Canvas):
    """Tool card drawn on ONE canvas (fast hover, no stale label backgrounds),
    with a smooth colour transition on hover / select."""

    def __init__(self, master, glyph: str, title: str, subtitle: str, command):
        super().__init__(master, width=1, highlightthickness=0, bd=0, cursor="hand2")
        self.command, self.active, self.hover = command, False, False
        self.s = dpi_scale(self)
        self.configure(height=round(94 * self.s))
        self.family = ctk.CTkFont().cget("family")  # same typeface as the rest of the app
        self._texts = {}
        f = self._font                              # negative size = pixels
        s = self.s
        self.bg_item = self.create_polygon(0, 0, 1, 0, 1, 1, smooth=True, splinesteps=12, width=1)
        self.badge = self.create_oval(14 * s, 14 * s, 44 * s, 44 * s, width=0)
        self.glyph = self.create_text(29 * s, 29 * s, text=glyph, font=f(14, "bold"))
        self.title = self.create_text(14 * s, 61 * s, text=title, anchor="w", font=f(13, "bold"))
        self.sub = self.create_text(14 * s, 79 * s, text=subtitle, anchor="w", font=f(11))
        self._texts = {self.title: (title, 13, "bold"), self.sub: (subtitle, 11, "normal")}
        self._fit_w = 0
        self._tween = Tween(self)
        self.configure(bg=col(BG))
        self._cur = self._target()
        self._paint(self._cur)
        self.bind("<Configure>", self._layout)
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<Button-1>", lambda _e: self.command())
        THEMED.append(self)

    def _font(self, size, weight="normal"):
        return (self.family, -round(size * self.s), weight)

    def _layout(self, event):
        r, w, h = 12 * self.s, event.width - 1, event.height - 1
        self.coords(self.bg_item, *rounded_points(1, 1, w, h, r))
        if abs(event.width - self._fit_w) > 4:      # re-fit text only when the width really changed
            self._fit_w = event.width
            avail = event.width - 26 * self.s
            for item, (text, size, weight) in self._texts.items():
                while size > 8:
                    try:
                        px = tkinter.font.Font(root=self, font=self._font(size, weight)).measure(text)
                    except Exception:              # noqa: BLE001
                        break
                    if px <= avail:
                        break
                    size -= 0.5
                self.itemconfigure(item, font=self._font(size, weight))

    def _target(self) -> dict:
        if self.active:
            return dict(fill=ACCENT, line=ACCENT, title="#ffffff", sub="#e3e5ff",
                        badge="#8183f4", glyph="#ffffff")
        if self.hover:
            return dict(fill=col(HOVER), line=ACCENT, title=col(TEXT), sub=col(MUTED),
                        badge=col(ACCENT_SOFT), glyph=ACCENT)
        return dict(fill=col(CARD), line=col(BORDER), title=col(TEXT), sub=col(MUTED),
                    badge=col(ACCENT_SOFT), glyph=ACCENT)

    def _paint(self, c: dict):
        self.itemconfigure(self.bg_item, fill=c["fill"], outline=c["line"])
        self.itemconfigure(self.badge, fill=c["badge"])
        self.itemconfigure(self.glyph, fill=c["glyph"])
        self.itemconfigure(self.title, fill=c["title"])
        self.itemconfigure(self.sub, fill=c["sub"])

    def _go(self):
        start, target = dict(self._cur), self._target()

        def step(p):
            self._cur = {k: hex_mix(start[k], target[k], p) for k in target}
            self._paint(self._cur)
        self._tween.run(150, step)

    def _set_hover(self, value: bool):
        if self.hover != value:
            self.hover = value
            self._go()

    def set_active(self, active: bool):
        if self.active != active:
            self.active = active
            self._go()

    def refresh_colors(self):
        self._tween.cancel()
        self.configure(bg=col(BG))
        self._cur = self._target()
        self._paint(self._cur)


class ProgressBar(tkinter.Canvas):
    """Light progress bar: eased fill for known progress, a gliding highlight for unknown."""

    def __init__(self, master, bg_token=CARD):
        super().__init__(master, width=1, highlightthickness=0, bd=0)
        self.s = dpi_scale(self)
        self.h = max(6, round(8 * self.s))
        self.configure(height=self.h)
        self.bg_token, self.color_token = bg_token, ACCENT
        self.value = self.shown = 0.0
        self.spinning, self._job, self._bar_w = False, None, 1
        self._tween = Tween(self)
        self.track = self.create_line(0, 0, 0, 0, width=self.h, capstyle="round")
        self.fill = self.create_line(0, 0, 0, 0, width=self.h, capstyle="round", state="hidden")
        self.bind("<Configure>", self._on_size)
        self.refresh_colors()
        THEMED.append(self)

    def _on_size(self, e):
        self._bar_w = max(e.width, 2 * self.h)
        self._draw()

    def _draw(self, phase: float = 0.0):
        r, w = self.h / 2, self._bar_w
        self.coords(self.track, r, r, max(r + 1, w - r), r)
        if self.spinning:
            seg = w * 0.3
            x = -seg + (w + seg) * phase
            x1, x2 = max(r, x), min(w - r, x + seg)
            if x2 - x1 > 1:
                self.coords(self.fill, x1, r, x2, r)
                self.itemconfigure(self.fill, state="normal")
            else:
                self.itemconfigure(self.fill, state="hidden")
        elif self.shown <= 0.003:
            self.itemconfigure(self.fill, state="hidden")
        else:
            self.coords(self.fill, r, r, max(r + 0.5, r + (w - 2 * r) * self.shown), r)
            self.itemconfigure(self.fill, state="normal")

    def set(self, value: float, animate: bool = True):
        self.stop_spin()
        self.value = max(0.0, min(1.0, value))
        start = self.shown
        if not animate or self.value == 0 or abs(self.value - start) < 0.01:
            self._tween.cancel()
            self.shown = self.value
            return self._draw()

        def step(p):
            self.shown = start + (self.value - start) * p
            self._draw()
        self._tween.run(220, step)

    def set_color(self, token):
        self.color_token = token
        self.itemconfigure(self.fill, fill=col(token))

    def spin(self):
        if self.spinning:
            return
        self._tween.cancel()
        self.spinning = True
        self._loop()

    def _loop(self):
        if not self.spinning:
            return
        self._draw((time.perf_counter() * 0.8) % 1.0)
        self._job = self.after(20, self._loop)

    def stop_spin(self):
        if self.spinning:
            self.spinning = False
            if self._job:
                try:
                    self.after_cancel(self._job)
                except Exception:                  # noqa: BLE001
                    pass
            self._job = None
            self._draw()

    def refresh_colors(self):
        self.configure(bg=col(self.bg_token))
        self.itemconfigure(self.track, fill=col(BORDER))
        self.itemconfigure(self.fill, fill=col(self.color_token))


# --------------------------------------------------------------------------- #
# Base page: scrollable body, header, card, footer, thread-safe UI updates
# --------------------------------------------------------------------------- #
class BasePage(ctk.CTkFrame):
    KIND = ""

    def __init__(self, master, app, title: str, subtitle: str):
        super().__init__(master, fg_color="transparent")
        self.app = app
        self._queue: queue.Queue = queue.Queue()
        self._spinning = False
        self._primary_text = ""
        self.result_dir = ""
        self.result_path = ""
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)

        self.body = ctk.CTkScrollableFrame(self, fg_color="transparent")
        self.body.grid(row=0, column=0, sticky="nsew")
        self.body.columnconfigure(0, weight=1)
        self.body.columnconfigure(1, weight=0, minsize=CONTENT_W)
        self.body.columnconfigure(2, weight=1)

        header = ctk.CTkFrame(self.body, fg_color="transparent")
        header.grid(row=0, column=1, sticky="ew", pady=(34, 18))
        ctk.CTkLabel(header, text=title, text_color=TEXT, anchor="w",
                     font=ctk.CTkFont(size=32, weight="bold")).pack(anchor="w")
        ctk.CTkLabel(header, text=subtitle, text_color=MUTED, anchor="w", justify="left",
                     wraplength=CONTENT_W, font=ctk.CTkFont(size=15)).pack(anchor="w", pady=(4, 0))

        self.top = ctk.CTkFrame(self.body, fg_color="transparent", height=0)   # optional area above the card
        self.top.grid(row=1, column=1, sticky="ew")
        self.top.columnconfigure(0, weight=1)

        card = ctk.CTkFrame(self.body, corner_radius=18, fg_color=CARD,
                            border_width=1, border_color=BORDER)
        card.grid(row=2, column=1, sticky="ew", pady=(0, 40))
        card.columnconfigure(0, weight=1)
        self.inner = ctk.CTkFrame(card, fg_color="transparent")
        self.inner.grid(row=0, column=0, sticky="ew", padx=30, pady=30)
        self.inner.columnconfigure(0, weight=1)

        self._poll_queue()

    # -- thread-safe UI plumbing: workers call self.ui(fn, *args) --
    def ui(self, fn, *args):
        self._queue.put((fn, args))

    def _poll_queue(self):
        items = []
        try:
            while True:
                items.append(self._queue.get_nowait())
        except queue.Empty:
            pass
        # Progress updates can arrive dozens of times per second: only the newest one matters.
        last = max((i for i, (fn, _a) in enumerate(items) if fn == self.apply_progress), default=-1)
        for i, (fn, args) in enumerate(items):
            if fn == self.apply_progress and i != last:
                continue
            fn(*args)
        self.after(80, self._poll_queue)

    # -- widget factories --
    def field_label(self, parent, row: int, text: str, columnspan: int = 2):
        label = ctk.CTkLabel(parent, text=text, text_color=MUTED, anchor="w",
                             font=ctk.CTkFont(size=13, weight="bold"))
        label.grid(row=row, column=0, columnspan=columnspan, sticky="w", pady=(0, 6))
        return label

    def make_entry(self, parent, var, placeholder: str = "", show: str | None = None, width: int = 140):
        return ctk.CTkEntry(parent, textvariable=var, width=width, height=44, corner_radius=10,
                            fg_color=INPUT, border_color=BORDER, text_color=TEXT,
                            placeholder_text=placeholder, show=show)

    def secondary_button(self, parent, text, command, width=100, height=44):
        return ctk.CTkButton(parent, text=text, width=width, height=height, corner_radius=10,
                             fg_color="transparent", border_width=1, border_color=BORDER,
                             text_color=TEXT, hover_color=HOVER, command=command)

    def link_button(self, parent, text, command):
        return ctk.CTkButton(parent, text=text, height=28, width=10, corner_radius=8, anchor="w",
                             fg_color="transparent", hover_color=HOVER, text_color=ACCENT,
                             font=ctk.CTkFont(size=13, weight="bold"), command=command)

    def make_menu(self, parent, var, values, command=None, width=190):
        return ctk.CTkOptionMenu(parent, variable=var, values=values, command=command,
                                 width=width, height=40, corner_radius=10,
                                 fg_color=INPUT, button_color=BORDER, button_hover_color=HOVER,
                                 text_color=TEXT, dropdown_fg_color=CARD,
                                 dropdown_text_color=TEXT, dropdown_hover_color=HOVER)

    def make_check(self, parent, text, var, command=None):
        return ctk.CTkCheckBox(parent, text=text, variable=var, text_color=TEXT, command=command,
                               fg_color=ACCENT, hover_color=ACCENT_HOVER, border_color=MUTED)

    def stack(self, parent, label: str, column: int):
        """A small 'LABEL over widget' column; returns the frame (widget goes in row 1)."""
        box = ctk.CTkFrame(parent, fg_color="transparent")
        box.grid(row=0, column=column, sticky="w", padx=(0, 26), pady=(0, 18))
        self.field_label(box, 0, label, columnspan=1)
        return box

    def make_path_block(self, parent, label, var, command, placeholder=""):
        box = ctk.CTkFrame(parent, fg_color="transparent")
        box.columnconfigure(0, weight=1)
        self.field_label(box, 0, label)
        self.make_entry(box, var, placeholder).grid(row=1, column=0, sticky="ew", padx=(0, 10))
        self.secondary_button(box, "Browse", command).grid(row=1, column=1)
        return box

    # -- footer: action button(s), progress bar, status message --
    def build_footer(self, row: int, primary_text: str, primary_cmd, cancel_cmd=None):
        actions = ctk.CTkFrame(self.inner, fg_color="transparent")
        actions.grid(row=row, column=0, sticky="w", pady=(6, 16))
        self._primary_text = primary_text

        self.primary_btn = ctk.CTkButton(
            actions, text=primary_text, height=50, width=220, corner_radius=12,
            fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white",
            font=ctk.CTkFont(size=16, weight="bold"), command=primary_cmd)
        self.primary_btn.grid(row=0, column=0)

        self.cancel_btn = None
        if cancel_cmd:
            self.cancel_btn = self.secondary_button(actions, "Cancel", cancel_cmd, width=110, height=50)
            self.cancel_btn.grid(row=0, column=1, padx=(10, 0))
            self.cancel_btn.grid_remove()

        self.openfile_btn = self.secondary_button(
            actions, "Open file", lambda: open_path(self.result_path), width=110, height=50)
        self.openfile_btn.grid(row=0, column=2, padx=(10, 0))
        self.openfile_btn.grid_remove()

        self.open_btn = self.secondary_button(
            actions, "Open folder", lambda: open_path(self.result_dir), width=130, height=50)
        self.open_btn.grid(row=0, column=3, padx=(10, 0))
        self.open_btn.grid_remove()

        self.progress = ProgressBar(self.inner)
        self.progress.grid(row=row + 1, column=0, sticky="ew", pady=(0, 12))
        self.progress.grid_remove()

        self.status_box = ctk.CTkFrame(self.inner, corner_radius=12, border_width=1,
                                       fg_color=INPUT, border_color=BORDER)
        self.status_box.grid(row=row + 2, column=0, sticky="ew")
        self.status_box.columnconfigure(1, weight=1)
        self.status_icon = ctk.CTkLabel(self.status_box, text="", width=26, text_color=MUTED,
                                        font=ctk.CTkFont(size=16, weight="bold"))
        self.status_icon.grid(row=0, column=0, sticky="n", padx=(14, 2), pady=12)
        self.status_label = ctk.CTkLabel(self.status_box, text="", text_color=TEXT, anchor="w",
                                         justify="left", wraplength=CONTENT_W - 170)
        self.status_label.grid(row=0, column=1, sticky="w", padx=(0, 14), pady=12)
        self.status_box.grid_remove()

    def reset_footer(self):
        """Back to the idle look: no bar, no message, no result buttons."""
        self.unspin()
        self.progress.set(0, animate=False)
        self.progress.grid_remove()
        self._status_key = None
        self.status_box.grid_remove()
        self.open_btn.grid_remove()
        self.openfile_btn.grid_remove()

    def set_primary_text(self, text: str):
        self._primary_text = text
        self.primary_btn.configure(text=text)

    def set_status(self, text: str, kind: str | None = None):
        if getattr(self, "_status_key", None) == (text, kind):
            return                                  # nothing changed: skip the redraw
        self._status_key = (text, kind)
        bg, border, color, icon = {
            "ok": (OK_BG, OK_BORDER, GREEN, "✓"),
            "err": (ERR_BG, ERR_BORDER, RED, "!"),
        }.get(kind, (INPUT, BORDER, MUTED, "●"))
        self.status_box.configure(fg_color=bg, border_color=border)
        self.status_icon.configure(text=icon, text_color=color)
        self.status_label.configure(text=text)
        self.status_box.grid()

    def begin_busy(self, text: str):
        self.primary_btn.configure(state="disabled", text="Working...")
        self.open_btn.grid_remove()
        self.openfile_btn.grid_remove()
        if self.cancel_btn:
            self.cancel_btn.grid()
        self.progress.set_color(ACCENT)
        self.progress.set(0, animate=False)
        self.progress.grid()
        self.set_status(text)

    def spin(self):
        """Animated bar for steps whose progress can't be measured."""
        if not self._spinning:
            self._spinning = True
            self.progress.spin()

    def unspin(self):
        if self._spinning:
            self._spinning = False
            self.progress.stop_spin()

    def apply_progress(self, fraction, text):
        """fraction None = unknown (animate), otherwise 0..1."""
        if fraction is None:
            self.spin()
        else:
            self.unspin()
            self.progress.set(max(0.0, min(1.0, fraction)))
        if text:
            self.set_status(text)

    def finish(self, ok: bool, message: str, result: Path | None = None, title: str = ""):
        """End of a job (called on the UI thread)."""
        self.unspin()
        self.primary_btn.configure(state="normal", text=self._primary_text)
        if self.cancel_btn:
            self.cancel_btn.grid_remove()
        if ok:
            self.progress.set_color(GREEN)
            self.progress.set(1)
        else:
            self.progress.grid_remove()
        self.set_status(message, "ok" if ok else "err")
        if ok and result is not None:
            folder = result if result.is_dir() else result.parent
            self.result_dir = str(folder)
            self.result_path = str(result)
            self.open_btn.grid()
            if result.is_file():
                self.openfile_btn.grid()
            self.app.record(self.KIND, title, folder)


# --------------------------------------------------------------------------- #
# Page 1: Documents
# --------------------------------------------------------------------------- #
PDF_TYPES = [("PDF files", "*.pdf")]
IMG_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff")
OFFICE_EXTS = (".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".odt", ".ods", ".odp", ".rtf", ".txt")


def _types(label, exts):
    return [(label, " ".join(f"*{e}" for e in exts)), ("All files", "*.*")]


TOOLS = [
    dict(key="pdf2word", icon="W", title="PDF → Word", tag="Editable .docx",
         action="Convert to Word", label="PDF FILE", accepts="a PDF file",
         desc="Turn a PDF into an editable Word (.docx) file. Works best with text-based PDFs.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="pdf2img", icon="▣", title="PDF → Images", tag="One image per page",
         action="Export images", label="PDF FILE", accepts="a PDF file",
         desc="Save every page of a PDF as a PNG or JPG image.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="pdf2txt", icon="T", title="PDF → Text", tag="Plain .txt file",
         action="Extract text", label="PDF FILE", accepts="a PDF file",
         desc="Pull all the text out of a PDF into a .txt file.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="office2pdf", icon="O", title="Office → PDF", tag="Word, Excel, PPT",
         action="Convert to PDF", label="DOCUMENT", accepts="a Word, Excel, PowerPoint or text file",
         desc="Word, Excel, PowerPoint, OpenDocument, RTF or text to PDF. "
              "Needs LibreOffice (free) or Microsoft Word installed.",
         exts=OFFICE_EXTS, types=_types("Office documents", OFFICE_EXTS)),
    dict(key="img2pdf", icon="▤", title="Images → PDF", tag="Combine pictures",
         action="Create PDF", label="IMAGES (in page order)", accepts="image files",
         desc="Combine one or more images into a single PDF.",
         exts=IMG_EXTS, types=_types("Images", IMG_EXTS), multi=True, default_name="images.pdf"),
    dict(key="merge", icon="⊕", title="Merge PDFs", tag="Join into one",
         action="Merge PDFs", label="PDF FILES (in merge order)", accepts="PDF files",
         desc="Join several PDFs into one. Use the arrows to set the order.",
         exts=(".pdf",), types=PDF_TYPES, multi=True, default_name="merged.pdf"),
    dict(key="split", icon="✂", title="Split PDF", tag="Extract pages",
         action="Split PDF", label="PDF FILE", accepts="a PDF file",
         desc="Extract chosen pages into a new PDF, or save each page as its own file.",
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
TOOL_GROUPS = [("CONVERT", ["pdf2word", "pdf2img", "pdf2txt", "office2pdf", "img2pdf"]),
               ("ORGANIZE", ["merge", "split", "compress"]),
               ("SECURE", ["protect", "unlock"])]

LEVEL_HINTS = {
    "Light": "Lossless cleanup only. Safest, but the smallest savings.",
    "Balanced": "Good quality and noticeably smaller. Best for most files.",
    "Strong": "Smallest size. Images may look a little softer.",
}


def clean_path(text: str) -> str:
    """Accept paths pasted from Explorer's 'Copy as path' (which adds quotes)."""
    return text.strip().strip('"').strip("'").strip()


class DocumentsPage(BasePage):
    KIND = "Document"

    def __init__(self, master, app):
        super().__init__(master, app, "Document Tools",
                         "Convert, merge, split, compress and protect your files. "
                         "Everything runs on your computer.")
        store = app.store
        self.tool = TOOLS[0]
        self.files: list[Path] = []
        self._info_job = None
        self.single_var = ctk.StringVar()
        self.out_var = ctk.StringVar(value=store.get("doc_out", DEFAULT_FOLDER))
        self.img_fmt_var = ctk.StringVar(value="PNG")
        self.dpi_var = ctk.StringVar(value="150 dpi (good)")
        self.pagesize_var = ctk.StringVar(value="Fit to image")
        self.outname_var = ctk.StringVar()
        self.pages_var = ctk.StringVar()
        self.separate_var = ctk.BooleanVar(value=False)
        self.level_var = ctk.StringVar(value="Balanced")
        self.pw_var = ctk.StringVar()
        self.pw2_var = ctk.StringVar()
        self.show_pw_var = ctk.BooleanVar(value=False)
        self.pw_entries: list[ctk.CTkEntry] = []
        self._ready = False

        self._build_picker()
        self._build_inputs()
        self.build_footer(4, "Convert", self._start)
        self.single_var.trace_add("write", lambda *_: self._schedule_info())
        start = store.get("last_tool", "pdf2word")
        self.select_tool(start if start in TOOL_BY_KEY else "pdf2word")

    # ---------------- UI construction ---------------- #
    def _build_picker(self):
        """Grouped tool tiles: Convert / Organize / Secure."""
        grid = ctk.CTkFrame(self.top, fg_color="transparent")
        grid.grid(row=0, column=0, sticky="ew")
        grid.columnconfigure(tuple(range(5)), weight=1, uniform="tile")
        self.tiles: dict[str, Tile] = {}

        def group_label(row, col, span, text):
            ctk.CTkLabel(grid, text=text, text_color=MUTED, anchor="w",
                         font=ctk.CTkFont(size=12, weight="bold")
                         ).grid(row=row, column=col, columnspan=span, sticky="w", padx=6, pady=(10, 2))

        def place(keys, row, col0):
            for i, key in enumerate(keys):
                t = TOOL_BY_KEY[key]
                tile = Tile(grid, t["icon"], t["title"], t["tag"], lambda k=key: self.select_tool(k))
                tile.grid(row=row, column=col0 + i, sticky="nsew", padx=4, pady=4)
                self.tiles[key] = tile

        (_, convert), (_, organize), (_, secure) = TOOL_GROUPS
        group_label(0, 0, 5, "CONVERT")
        place(convert, 1, 0)
        group_label(2, 0, 3, "ORGANIZE")
        group_label(2, 3, 2, "SECURE")
        place(organize, 3, 0)
        place(secure, 3, 3)

        # Description panel for the selected tool
        self.desc_box = ctk.CTkFrame(self.top, fg_color=ACCENT_SOFT, corner_radius=12)
        self.desc_box.grid(row=1, column=0, sticky="ew", padx=4, pady=(14, 18))
        self.desc_title = ctk.CTkLabel(self.desc_box, text="", anchor="w", text_color=TEXT,
                                       font=ctk.CTkFont(size=15, weight="bold"))
        self.desc_title.pack(anchor="w", padx=16, pady=(12, 0))
        self.desc_label = ctk.CTkLabel(self.desc_box, text="", text_color=MUTED, anchor="w",
                                       justify="left", wraplength=CONTENT_W - 60,
                                       font=ctk.CTkFont(size=14))
        self.desc_label.pack(anchor="w", padx=16, pady=(2, 12))

    def _build_inputs(self):
        inner = self.inner

        # Row 0: single file input (+ live file summary and wrong-type hint)
        self.single_box = ctk.CTkFrame(inner, fg_color="transparent")
        self.single_box.grid(row=0, column=0, sticky="ew", pady=(0, 18))
        self.single_box.columnconfigure(0, weight=1)
        self.single_label = self.field_label(self.single_box, 0, "PDF FILE")
        self.make_entry(self.single_box, self.single_var, "Choose a file, or paste its path here"
                        ).grid(row=1, column=0, sticky="ew", padx=(0, 10))
        ctk.CTkButton(self.single_box, text="Browse", width=100, height=44, corner_radius=10,
                      fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white",
                      font=ctk.CTkFont(size=14, weight="bold"), command=self._browse_single
                      ).grid(row=1, column=1)
        self.file_info = ctk.CTkLabel(self.single_box, text="", anchor="w", justify="left",
                                      wraplength=CONTENT_W - 80, text_color=MUTED)
        self.file_info.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        self.file_info.grid_remove()                # only takes space when it has something to say
        self.hint_btn = self.link_button(self.single_box, "", lambda: None)
        self.hint_btn.grid(row=3, column=0, columnspan=2, sticky="w")
        self.hint_btn.grid_remove()

        # Row 1: multi file list
        self.multi_box = ctk.CTkFrame(inner, fg_color="transparent")
        self.multi_box.grid(row=1, column=0, sticky="ew", pady=(0, 18))
        self.multi_box.columnconfigure(0, weight=1)
        head = ctk.CTkFrame(self.multi_box, fg_color="transparent")
        head.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        head.columnconfigure(0, weight=1)
        self.multi_label = ctk.CTkLabel(head, text="FILES", text_color=MUTED, anchor="w",
                                        font=ctk.CTkFont(size=13, weight="bold"))
        self.multi_label.grid(row=0, column=0, sticky="w")
        self.clear_btn = self.secondary_button(head, "Clear all", self._clear_files, width=90, height=34)
        self.clear_btn.grid(row=0, column=1, padx=(0, 8))
        ctk.CTkButton(head, text="+ Add files", width=110, height=34, corner_radius=10,
                      fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white",
                      font=ctk.CTkFont(size=13, weight="bold"), command=self._add_files
                      ).grid(row=0, column=2)
        self.files_frame = ctk.CTkFrame(self.multi_box, fg_color="transparent")
        self.files_frame.grid(row=1, column=0, sticky="ew")
        self.files_frame.columnconfigure(0, weight=1)

        # Row 2: per-tool options (all stacked in one cell, one visible at a time)
        self.opt_container = ctk.CTkFrame(inner, fg_color="transparent", height=0)
        self.opt_container.grid(row=2, column=0, sticky="ew")
        self.opt_container.columnconfigure(0, weight=1)
        self.opts: dict[str, ctk.CTkFrame] = {}

        def new_opt(name):
            frame = ctk.CTkFrame(self.opt_container, fg_color="transparent")
            frame.grid(row=0, column=0, sticky="ew")
            frame.grid_remove()
            self.opts[name] = frame
            return frame

        f = new_opt("pdf2img")
        Segmented(self.stack(f, "IMAGE FORMAT", 0), ["PNG", "JPG"], self.img_fmt_var
                  ).grid(row=1, column=0)
        self.make_menu(self.stack(f, "RESOLUTION", 1), self.dpi_var,
                       ["72 dpi (screen)", "150 dpi (good)", "200 dpi", "300 dpi (print)"]
                       ).grid(row=1, column=0)

        f = new_opt("img2pdf")
        s = self.stack(f, "PAGE SIZE", 0)
        self.make_menu(s, self.pagesize_var, ["Fit to image", "A4"]).grid(row=1, column=0)
        s = self.stack(f, "OUTPUT FILE NAME", 1)
        self.make_entry(s, self.outname_var, width=300).grid(row=1, column=0)

        f = new_opt("merge")
        s = self.stack(f, "OUTPUT FILE NAME", 0)
        self.make_entry(s, self.outname_var, width=300).grid(row=1, column=0)

        f = new_opt("split")
        f.columnconfigure(0, weight=1)
        self.pages_label = self.field_label(f, 0, "PAGES TO EXTRACT  ·  e.g. 1-3, 5, 8-   (empty = all pages)")
        self.make_entry(f, self.pages_var, "e.g.  1-3, 5, 8-").grid(row=1, column=0, sticky="ew")
        self.make_check(f, "Save every selected page as a separate PDF", self.separate_var
                        ).grid(row=2, column=0, sticky="w", pady=(12, 18))

        f = new_opt("compress")
        Segmented(self.stack(f, "COMPRESSION LEVEL", 0), list(LEVEL_HINTS), self.level_var,
                  command=self._on_level).grid(row=1, column=0)
        self.level_hint = ctk.CTkLabel(f, text="", text_color=MUTED, anchor="w", justify="left",
                                       wraplength=380)
        self.level_hint.grid(row=0, column=1, sticky="sw", pady=(0, 28))

        f = new_opt("protect")
        s = self.stack(f, "PASSWORD", 0)
        e = self.make_entry(s, self.pw_var, show="•", width=260)
        e.grid(row=1, column=0)
        self.pw_entries.append(e)
        s = self.stack(f, "REPEAT PASSWORD", 1)
        e = self.make_entry(s, self.pw2_var, show="•", width=260)
        e.grid(row=1, column=0)
        self.pw_entries.append(e)
        self.make_check(f, "Show password", self.show_pw_var, self._toggle_pw
                        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 18))

        f = new_opt("unlock")
        s = self.stack(f, "CURRENT PASSWORD", 0)
        e = self.make_entry(s, self.pw_var, show="•", width=300)
        e.grid(row=1, column=0)
        self.pw_entries.append(e)
        ctk.CTkLabel(f, text="Leave empty if the PDF has no password.", text_color=MUTED, anchor="w"
                     ).grid(row=0, column=1, sticky="sw", pady=(0, 28))

        # Row 3: output folder
        self.make_path_block(inner, "SAVE TO FOLDER", self.out_var, self._browse_out
                             ).grid(row=3, column=0, sticky="ew", pady=(0, 18))

    # ---------------- tool selection ---------------- #
    def select_tool(self, key: str):
        """Switch tool, touching only the widgets that actually change (keeps it smooth)."""
        if self._ready and key == self.tool["key"]:
            return
        prev, tool = self.tool, TOOL_BY_KEY[key]
        first, self.tool = not self._ready, tool
        self.app.store.set("last_tool", key)

        for k, tile in self.tiles.items():          # Tile.set_active ignores unchanged ones
            tile.set_active(k == key)
        self.desc_title.configure(text=tool["title"])
        self.desc_label.configure(text=tool["desc"])
        self.set_primary_text(tool["action"])

        if tool.get("multi"):
            if first or not prev.get("multi"):
                self.single_box.grid_remove()
                self.multi_box.grid()
            self.files = [f for f in self.files if f.suffix.lower() in tool["exts"]]
            self.outname_var.set(tool["default_name"])
            self._render_files()
        else:
            if first or prev.get("multi"):
                self.multi_box.grid_remove()
                self.single_box.grid()
            self.single_label.configure(text=tool["label"])
            self._update_file_info()

        # Options: hide the old panel, show the new one. With no panel, hide the whole
        # container so it takes no space (no height hacks needed).
        if prev["key"] in self.opts and not first:
            self.opts[prev["key"]].grid_remove()
        if key in self.opts:
            self.opts[key].grid()
            self.opt_container.grid()
        else:
            self.opt_container.grid_remove()
        if key == "compress":
            self._on_level(self.level_var.get())
        if key in ("protect", "unlock") or prev["key"] in ("protect", "unlock"):
            self.pw_var.set("")
            self.pw2_var.set("")
        self.reset_footer()
        self._ready = True

    def _on_level(self, value):
        self.level_hint.configure(text=LEVEL_HINTS.get(value, ""))

    def _toggle_pw(self):
        for entry in self.pw_entries:
            entry.configure(show="" if self.show_pw_var.get() else "•")

    # ---------------- single-file feedback ---------------- #
    def _schedule_info(self):
        if self._info_job:
            self.after_cancel(self._info_job)
        self._info_job = self.after(250, self._update_file_info)

    def _show_info(self, text: str = "", text_color=MUTED):
        if text:
            self.file_info.configure(text=text, text_color=text_color)
            self.file_info.grid()
        else:
            self.file_info.grid_remove()

    def _update_file_info(self):
        self._info_job = None
        self.hint_btn.grid_remove()
        if self.tool.get("multi"):
            return
        text = clean_path(self.single_var.get())
        if not text:
            self._show_info(text="", text_color=MUTED)
            return
        path = Path(text)
        if not path.is_file():
            self._show_info(text="File not found. Check the path or use Browse.", text_color=RED)
            return
        ext = path.suffix.lower()
        if ext not in self.tool["exts"]:
            self._show_info(
                text=f"'{path.name}' is a {ext.lstrip('.').upper() or 'unknown'} file, "
                     f"but {self.tool['title']} needs {self.tool['accepts']}.", text_color=RED)
            better = [t for t in TOOLS if ext in t["exts"]] if ext != ".pdf" else []
            if better:
                t = better[0]
                self.hint_btn.configure(text=f"Switch to {t['title']} →",
                                        command=lambda k=t["key"]: self.select_tool(k))
                self.hint_btn.grid()
            return
        size = fmt_size(path.stat().st_size)
        self._show_info(text=f"✓  {path.name}   ·   {size}", text_color=GREEN)
        if ext == ".pdf":                           # count pages off the UI thread (big PDFs are slow)
            threading.Thread(target=self._count_pages, args=(path, size), daemon=True).start()

    def _count_pages(self, path: Path, size: str):
        try:
            fitz = import_pymupdf()
            doc = fitz.open(str(path))
            locked, pages = doc.needs_pass, (None if doc.needs_pass else doc.page_count)
            doc.close()
        except Exception:                          # noqa: BLE001
            return
        self.ui(self._apply_pages, path, size, pages, locked)

    def _apply_pages(self, path: Path, size: str, pages, locked: bool):
        current = clean_path(self.single_var.get())
        if self.tool.get("multi") or not current or Path(current) != path:
            return                                  # the user picked something else meanwhile
        extra = "password-protected" if locked else f"{pages} page{'s' if pages != 1 else ''}"
        self._show_info(text=f"✓  {path.name}   ·   {size}   ·   {extra}", text_color=GREEN)
        if self.tool["key"] == "split" and pages:
            self.pages_label.configure(text=f"PAGES TO EXTRACT  ·  this PDF has {pages} pages.  e.g. 1-3, 5, 8-   (empty = all)")

    # ---------------- file pickers ---------------- #
    def _browse_single(self):
        path = filedialog.askopenfilename(title="Select a file", filetypes=self.tool["types"])
        if path:
            self.single_var.set(path)
            self._update_file_info()

    def _browse_out(self):
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self.out_var.set(path)

    def _add_files(self):
        paths = filedialog.askopenfilenames(title="Select files", filetypes=self.tool["types"])
        for p in paths:
            path = Path(p)
            if path not in self.files:
                self.files.append(path)
        self._render_files()

    def _clear_files(self):
        self.files.clear()
        self._render_files()

    def _move(self, index: int, delta: int):
        new = index + delta
        if 0 <= new < len(self.files):
            self.files[index], self.files[new] = self.files[new], self.files[index]
            self._render_files()

    def _remove(self, index: int):
        del self.files[index]
        self._render_files()

    def _render_files(self):
        for child in self.files_frame.winfo_children():
            child.destroy()
        label = self.tool.get("label", "FILES")
        if not self.files:
            self.multi_label.configure(text=label)
            self.clear_btn.grid_remove()
            empty = ctk.CTkFrame(self.files_frame, fg_color=INPUT, corner_radius=12,
                                 border_width=1, border_color=BORDER)
            empty.grid(row=0, column=0, sticky="ew")
            ctk.CTkLabel(empty, text="No files yet.  Click “+ Add files” to choose some.",
                         text_color=MUTED).pack(pady=22)
            return
        self.clear_btn.grid()
        self.multi_label.configure(text=f"{label}   ·   {len(self.files)} added")
        last = len(self.files) - 1
        for i, path in enumerate(self.files):
            row = ctk.CTkFrame(self.files_frame, fg_color=INPUT, corner_radius=10)
            row.grid(row=i, column=0, sticky="ew", pady=3)
            row.columnconfigure(1, weight=1)
            name = path.name if len(path.name) <= 62 else path.name[:59] + "..."
            try:
                size = fmt_size(path.stat().st_size)
            except OSError:
                size = "missing"
            ctk.CTkLabel(row, text=str(i + 1), width=30, text_color=MUTED
                         ).grid(row=0, column=0, padx=(8, 0), pady=7)
            ctk.CTkLabel(row, text=name, anchor="w", text_color=TEXT
                         ).grid(row=0, column=1, sticky="w", padx=6)
            ctk.CTkLabel(row, text=size, text_color=MUTED, font=ctk.CTkFont(size=12)
                         ).grid(row=0, column=2, padx=(6, 10))
            buttons = (("↑", lambda i=i: self._move(i, -1), i == 0),
                       ("↓", lambda i=i: self._move(i, 1), i == last),
                       ("✕", lambda i=i: self._remove(i), False))
            for col, (txt, cmd, disabled) in enumerate(buttons):
                ctk.CTkButton(row, text=txt, width=32, height=28, corner_radius=8,
                              fg_color="transparent", hover_color=HOVER, text_color=TEXT,
                              text_color_disabled=BORDER,
                              state="disabled" if disabled else "normal",
                              command=cmd).grid(row=0, column=3 + col, padx=(0, 6 if col == 2 else 0))

    # ---------------- run ---------------- #
    def _start(self):
        tool, key = self.tool, self.tool["key"]
        out_dir = Path(clean_path(self.out_var.get()))

        # Inputs
        if tool.get("multi"):
            files = list(self.files)
            if not files:
                return self.set_status("Please add at least one file first (click “+ Add files”).", "err")
            if key == "merge" and len(files) < 2:
                return self.set_status("Add at least two PDFs to merge.", "err")
            missing = [f.name for f in files if not f.is_file()]
            if missing:
                return self.set_status(f"File not found: {missing[0]}", "err")
        else:
            raw = clean_path(self.single_var.get())
            if not raw:
                return self.set_status("Please choose a file first (click Browse).", "err")
            src = Path(raw)
            if not src.is_file():
                return self.set_status("That file could not be found. Check the path or use Browse.", "err")
            if src.suffix.lower() not in tool["exts"]:
                return self.set_status(f"{tool['title']} needs {tool['accepts']}. "
                                       f"'{src.name}' is a different type of file.", "err")
            files = [src]
        if not out_dir.is_dir():
            return self.set_status("Please select a valid output folder.", "err")

        # Options
        opts: dict = {}
        if key == "pdf2img":
            opts = {"img_fmt": self.img_fmt_var.get(), "dpi": self.dpi_var.get().split()[0]}
        elif key in ("img2pdf", "merge"):
            name = safe_name(self.outname_var.get(), tool["default_name"])
            if not name.lower().endswith(".pdf"):
                name += ".pdf"
            opts = {"out_name": name, "page_size": self.pagesize_var.get()}
        elif key == "split":
            opts = {"pages": self.pages_var.get(), "separate": self.separate_var.get()}
        elif key == "compress":
            opts = {"level": self.level_var.get()}
        elif key == "protect":
            if not self.pw_var.get():
                return self.set_status("Please enter a password.", "err")
            if self.pw_var.get() != self.pw2_var.get():
                return self.set_status("The two passwords don't match.", "err")
            opts = {"password": self.pw_var.get()}
        elif key == "unlock":
            opts = {"password": self.pw_var.get()}

        self.app.store.set("doc_out", str(out_dir))
        job = {"files": files, "out_dir": out_dir, "opts": opts}
        title = files[0].name if len(files) == 1 else f"{len(files)} files"
        self.begin_busy("Working...")
        self.spin()
        threading.Thread(target=self._worker, args=(key, job, f"{tool['title']}: {title}"),
                         daemon=True).start()

    def _worker(self, key: str, job: dict, title: str):
        report = lambda frac, text: self.ui(self.apply_progress, frac, text)   # noqa: E731
        try:
            result, summary = getattr(DocOps, key)(job, report)
            self.ui(self.finish, True, summary, result, title)
        except ImportError as exc:
            name = getattr(exc, "name", "") or "a required package"
            pkg = {"fitz": "pymupdf", "pymupdf": "pymupdf"}.get(name, name)
            self.ui(self.finish, False, f"Missing package '{name}'. Run: pip install {pkg}")
        except Exception as exc:                   # noqa: BLE001
            self.ui(self.finish, False, f"Failed: {exc}")


# --------------------------------------------------------------------------- #
# Page 2: Media Downloader
# --------------------------------------------------------------------------- #
def fetch_bytes(url: str, timeout: int = 8) -> bytes | None:
    """Download a small file (a thumbnail). Returns None on any failure."""
    try:
        import urllib.request
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:      # noqa: S310
            return resp.read()
    except Exception:                              # noqa: BLE001
        return None


class MediaPage(BasePage):
    KIND = "Media"
    VIDEO, AUDIO = "Video (MP4)", "Audio only"
    DEFAULT_VIDEO_QUALITIES = ["Best available", "2160p · 4K", "1440p · 2K", "1080p · Full HD",
                               "720p · HD", "480p", "360p", "240p"]
    QUALITY_NAMES = {2160: "2160p · 4K", 1440: "1440p · 2K", 1080: "1080p · Full HD", 720: "720p · HD"}
    AUDIO_FORMATS = ["MP3 · works everywhere", "M4A · better quality", "WAV · lossless, large"]
    AUDIO_BITRATES = ["320 kbps · best", "256 kbps", "192 kbps · recommended",
                      "128 kbps · smaller", "96 kbps · smallest"]

    def __init__(self, master, app):
        super().__init__(master, app, "Media Downloader",
                         "Paste a link, pick video or audio, and choose the quality you want.")
        self.url_var = ctk.StringVar()
        self.out_var = ctk.StringVar(value=app.store.get("media_out", DEFAULT_FOLDER))
        self.mode_var = ctk.StringVar(value=self.VIDEO)
        self.vq_var = ctk.StringVar(value="Best available")
        self.afmt_var = ctk.StringVar(value=self.AUDIO_FORMATS[0])
        self.abit_var = ctk.StringVar(value="192 kbps · recommended")
        self.playlist_var = ctk.BooleanVar(value=False)
        self._cancel = threading.Event()
        self._yt = None
        self._checked_url = ""
        self._thumb_ref = None
        self._is_list = False
        self._preview_on = False
        self._custom_q = False
        self._last_emit = 0.0

        self._build_banner()
        self._build_form()
        self.build_footer(6, "Download", self._start, cancel_cmd=self._on_cancel)
        self._on_mode(self.VIDEO)
        self.url_var.trace_add("write", lambda *_: self._on_url_changed())

    def _build_banner(self):
        if ffmpeg_available():
            return
        banner = ctk.CTkFrame(self.top, fg_color=WARN_BG, corner_radius=12,
                              border_width=1, border_color=WARN_BORDER)
        banner.grid(row=0, column=0, sticky="ew", pady=(0, 16))
        ctk.CTkLabel(banner, anchor="w", justify="left", text_color=TEXT, wraplength=CONTENT_W - 60,
                     text="⚠  FFmpeg was not found. Audio conversion is unavailable and video quality "
                          "will be limited. Install it with:  winget install ffmpeg  "
                          "(then restart this app).").pack(padx=18, pady=14, anchor="w")

    def _build_form(self):
        inner = self.inner

        # Row 0-1: link
        self.field_label(inner, 0, "VIDEO OR PLAYLIST LINK  ·  paste it below (https://...)")
        row = ctk.CTkFrame(inner, fg_color="transparent")
        row.grid(row=1, column=0, sticky="ew")
        row.columnconfigure(0, weight=1)
        self.url_entry = self.make_entry(row, self.url_var, "Paste a link here (https://...)")
        self.url_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.url_entry.bind("<Return>", lambda _e: self._check())
        ctk.CTkButton(row, text="Paste", width=90, height=44, corner_radius=10,
                      fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white",
                      font=ctk.CTkFont(size=14, weight="bold"), command=self._paste
                      ).grid(row=0, column=1, padx=(0, 10))
        self.check_btn = self.secondary_button(row, "Check link", self._check, width=110)
        self.check_btn.grid(row=0, column=2)

        # Row 2: preview card (hidden until a link has been checked)
        self.preview = ctk.CTkFrame(inner, fg_color=INPUT, corner_radius=14,
                                    border_width=1, border_color=BORDER)
        self.preview.grid(row=2, column=0, sticky="ew", pady=(14, 0))
        self.preview.columnconfigure(1, weight=1)
        self.thumb = ctk.CTkLabel(self.preview, text="▶", width=128, height=72, corner_radius=8,
                                  fg_color=BORDER, text_color=MUTED, font=ctk.CTkFont(size=24))
        self.thumb.grid(row=0, column=0, padx=14, pady=14)
        self.info_label = ctk.CTkLabel(self.preview, text="", text_color=TEXT, anchor="w",
                                       justify="left", wraplength=CONTENT_W - 260,
                                       font=ctk.CTkFont(size=14, weight="bold"))
        self.info_label.grid(row=0, column=1, sticky="w", padx=(0, 14))
        self.preview.grid_remove()

        # Row 3: format / quality
        opts = ctk.CTkFrame(inner, fg_color="transparent")
        opts.grid(row=3, column=0, sticky="ew", pady=(18, 0))
        Segmented(self.stack(opts, "DOWNLOAD AS", 0), [self.VIDEO, self.AUDIO], self.mode_var,
                  command=self._on_mode).grid(row=1, column=0)
        self.vq_stack = self.stack(opts, "VIDEO QUALITY", 1)
        self.vq_menu = self.make_menu(self.vq_stack, self.vq_var, self.DEFAULT_VIDEO_QUALITIES, width=200)
        self.vq_menu.grid(row=1, column=0)
        self.afmt_stack = self.stack(opts, "AUDIO FORMAT", 1)
        self.make_menu(self.afmt_stack, self.afmt_var, self.AUDIO_FORMATS, command=self._on_afmt,
                       width=220).grid(row=1, column=0)
        self.abit_stack = self.stack(opts, "AUDIO QUALITY", 2)
        self.abit_menu = self.make_menu(self.abit_stack, self.abit_var, self.AUDIO_BITRATES, width=200)
        self.abit_menu.grid(row=1, column=0)

        # Row 4: playlist option (only shown for playlist links)
        self.playlist_check = self.make_check(inner, "Download the whole playlist, not just one video",
                                              self.playlist_var)
        self.playlist_check.grid(row=4, column=0, sticky="w", pady=(0, 18))
        self.playlist_check.grid_remove()

        # Row 5: output folder
        self.make_path_block(inner, "SAVE TO FOLDER", self.out_var, self._browse_out
                             ).grid(row=5, column=0, sticky="ew", pady=(0, 18))

    # ---------------- small UI handlers ---------------- #
    def _browse_out(self):
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self.out_var.set(path)

    def _paste(self):
        try:
            text = self.clipboard_get().strip()
        except tkinter.TclError:
            return self.set_status("Your clipboard is empty. Copy a video link first.", "err")
        if text:
            self.url_var.set(text)
            if is_valid_url(text):
                self._check()
            else:
                self.set_status("That doesn't look like a link. It should start with http:// or https://", "err")

    def _on_url_changed(self):
        url = self.url_var.get().strip()
        is_list = is_valid_url(url) and looks_like_playlist(url)
        if is_list != self._is_list:                # only touch the layout when something changed
            self._is_list = is_list
            if is_list:
                self.playlist_check.grid()
                if "/playlist" in urlparse(url).path:
                    self.playlist_var.set(True)
            else:
                self.playlist_check.grid_remove()
                self.playlist_var.set(False)
        if url != self._checked_url:                # link edited -> old preview is stale
            if self._preview_on:
                self.preview.grid_remove()
                self._preview_on = False
            if self._custom_q:
                self.vq_menu.configure(values=self.DEFAULT_VIDEO_QUALITIES)
                self._custom_q = False

    def _on_mode(self, value):
        video = value == self.VIDEO
        for stack, show in ((self.vq_stack, video), (self.afmt_stack, not video),
                            (self.abit_stack, not video)):
            stack.grid() if show else stack.grid_remove()

    def _on_afmt(self, value):
        self.abit_menu.configure(state="disabled" if value.startswith("WAV") else "normal")

    def _on_cancel(self):
        self._cancel.set()
        self.set_status("Cancelling...")

    def _show_preview(self, text: str, color=TEXT, image=None, icon="▶"):
        self.info_label.configure(text=text, text_color=color)
        if image is not None:
            self._thumb_ref = image
            self.thumb.configure(image=image, text="")
        else:
            self._thumb_ref = None
            self.thumb.configure(image=None, text=icon)
        self.preview.grid()
        self._preview_on = True

    # ---------------- link check ---------------- #
    def _check(self):
        url = self.url_var.get().strip()
        if not url:
            return self.set_status("Paste a video link first.", "err")
        if not is_valid_url(url):
            return self.set_status("That doesn't look like a link. It should start with http:// or https://", "err")
        self.status_box.grid_remove()
        self.check_btn.configure(state="disabled", text="Checking...")
        self._checked_url = url
        self._show_preview("Looking up this link...", MUTED, icon="…")
        playlist = self.playlist_var.get() and looks_like_playlist(url)
        threading.Thread(target=self._check_worker, args=(url, playlist), daemon=True).start()

    def _check_worker(self, url: str, playlist: bool):
        try:
            import yt_dlp
        except ImportError:
            return self.ui(self._on_info, url, None, "yt-dlp is not installed. Run: pip install yt-dlp", None)
        opts = {"quiet": True, "no_warnings": True, "skip_download": True}
        if playlist:
            opts.update(noplaylist=False, extract_flat="in_playlist")
        else:
            opts["noplaylist"] = True
        try:
            with yt_dlp.YoutubeDL(opts) as ydl:
                info = ydl.extract_info(url, download=False)
            thumb = fetch_bytes(info["thumbnail"]) if info and info.get("thumbnail") else None
            self.ui(self._on_info, url, info, None, thumb)
        except Exception as exc:                   # noqa: BLE001
            self.ui(self._on_info, url, None, ANSI_RE.sub("", str(exc)).strip(), None)

    def _make_thumb(self, data: bytes | None):
        if not data:
            return None
        try:
            import io
            from PIL import Image, ImageOps
            img = ImageOps.fit(Image.open(io.BytesIO(data)).convert("RGB"), (256, 144))
            return ctk.CTkImage(light_image=img, dark_image=img, size=(128, 72))
        except Exception:                          # noqa: BLE001
            return None

    def _on_info(self, url, info, error, thumb_bytes):
        if url != self.url_var.get().strip():
            return                                  # the link changed while we were looking
        self.check_btn.configure(state="normal", text="Check link")
        if error or not info:
            return self._show_preview(f"Could not read this link.\n{error}", RED, icon="!")
        title = info.get("title") or "Untitled"
        if info.get("_type") == "playlist":
            count = len(info.get("entries") or [])
            self.playlist_check.configure(text=f"Download the whole playlist  ({count} videos)")
            return self._show_preview(f"{title}\nPlaylist  ·  {count} videos", icon="☰")
        who = info.get("uploader") or info.get("channel") or ""
        dur = fmt_duration(info.get("duration"))
        meta = "  ·  ".join(x for x in (who, dur) if x)
        self._show_preview(f"{title}\n{meta}" if meta else title, image=self._make_thumb(thumb_bytes))
        heights = sorted({f["height"] for f in info.get("formats", [])
                          if f.get("height") and f.get("vcodec") not in (None, "none")}, reverse=True)
        if heights:
            self.vq_menu.configure(values=["Best available"] +
                                   [self.QUALITY_NAMES.get(h, f"{h}p") for h in heights])
            self.vq_var.set("Best available")
            self._custom_q = True

    # ---------------- download ---------------- #
    def _start(self):
        url = self.url_var.get().strip()
        out_dir = Path(clean_path(self.out_var.get()))
        audio = self.mode_var.get() == self.AUDIO

        if not url:
            return self.set_status("Paste a video link first.", "err")
        if not is_valid_url(url):
            return self.set_status("That doesn't look like a link. It should start with http:// or https://", "err")
        if not out_dir.is_dir():
            return self.set_status("Please select a valid output folder.", "err")
        if audio and not ffmpeg_available():
            return self.set_status("FFmpeg is required for audio conversion.\n"
                                   "Install it with:  winget install ffmpeg  then restart the app.", "err")

        settings = {
            "url": url, "out_dir": out_dir, "audio": audio,
            "height": self._height(self.vq_var.get()),
            "codec": self.afmt_var.get().split()[0].lower(),
            "bitrate": self.abit_var.get().split()[0],
            "playlist": self.playlist_var.get() and looks_like_playlist(url),
        }
        self.app.store.set("media_out", str(out_dir))
        self._cancel.clear()
        self.begin_busy("Starting download...")
        threading.Thread(target=self._worker, args=(settings,), daemon=True).start()

    @staticmethod
    def _height(label: str):
        m = re.match(r"(\d+)p", label)
        return int(m.group(1)) if m else None

    # yt-dlp hooks run in the worker thread -> only talk to the UI via self.ui
    def _progress_hook(self, d: dict):
        if self._cancel.is_set():
            raise self._yt.utils.DownloadCancelled()
        info = d.get("info_dict") or {}
        idx, n = info.get("playlist_index"), info.get("n_entries") or info.get("playlist_count")
        prefix = f"[{idx}/{n}] " if idx and n else ""
        kind = "video" if info.get("vcodec") not in (None, "none") else "audio"

        if d.get("status") == "downloading":
            now = time.monotonic()
            if now - self._last_emit < 0.15:        # the UI only needs ~6 updates a second
                return
            self._last_emit = now
            total = d.get("total_bytes") or d.get("total_bytes_estimate")
            if total:
                frac = d.get("downloaded_bytes", 0) / total
                speed = d.get("speed")
                speed_txt = f" at {speed / 1_048_576:.1f} MB/s" if speed else ""
                overall = ((idx - 1) + frac) / n if idx and n else frac
                self.ui(self.apply_progress, overall, f"{prefix}Downloading {kind}... {frac:.0%}{speed_txt}")
        elif d.get("status") == "finished":
            self.ui(self.apply_progress, None, f"{prefix}Downloaded {kind} stream. Finishing...")

    def _postprocess_hook(self, d: dict):
        if d.get("status") != "started":
            return
        name = d.get("postprocessor", "")
        if name == "Merger":
            self.ui(self.apply_progress, None, "Merging video and audio with FFmpeg...")
        elif name == "ExtractAudio":
            self.ui(self.apply_progress, None, "Converting audio with FFmpeg...")

    def _build_opts(self, s: dict) -> dict:
        has_ffmpeg, h = ffmpeg_available(), s["height"]
        out_dir = s["out_dir"]
        if s["playlist"]:
            template = str(out_dir / "%(playlist_title)s" / "%(playlist_index)03d - %(title)s.%(ext)s")
        else:
            template = str(out_dir / "%(title)s.%(ext)s")
        opts = {
            "outtmpl": template,
            "noplaylist": not s["playlist"],
            "progress_hooks": [self._progress_hook],
            "postprocessor_hooks": [self._postprocess_hook],
            "quiet": True, "no_warnings": True, "retries": 3,
        }
        if s["audio"]:
            opts["format"] = "bestaudio/best"
            post = {"key": "FFmpegExtractAudio", "preferredcodec": s["codec"]}
            if s["codec"] != "wav":
                post["preferredquality"] = s["bitrate"]
            opts["postprocessors"] = [post, {"key": "FFmpegMetadata", "add_metadata": True}]
        elif has_ffmpeg:
            cap = f"[height<={h}]" if h else ""
            opts["format"] = (f"bestvideo{cap}[ext=mp4]+bestaudio[ext=m4a]/"
                              f"bestvideo{cap}+bestaudio/best{cap}/best")
            opts["merge_output_format"] = "mp4"
        else:
            cap = f"[height<={h}]" if h else ""
            opts["format"] = f"best{cap}[ext=mp4]/best{cap}/best"
        return opts

    def _worker(self, s: dict):
        try:
            import yt_dlp
        except ImportError:
            return self.ui(self.finish, False, "yt-dlp is not installed. Run: pip install yt-dlp")
        self._yt = yt_dlp
        has_ffmpeg = ffmpeg_available()
        try:
            with yt_dlp.YoutubeDL(self._build_opts(s)) as ydl:
                info = ydl.extract_info(s["url"], download=True)
            title = (info or {}).get("title", "media")
            note = "" if (s["audio"] or has_ffmpeg) else \
                "\n(FFmpeg not found - used a single-file format, quality may be lower.)"
            self.ui(self.finish, True, f"Done! '{title}' saved to:\n{s['out_dir']}{note}",
                    s["out_dir"], title)
        except Exception as exc:                   # noqa: BLE001
            if self._cancel.is_set():
                self.ui(self.finish, False, "Download cancelled.")
            else:
                self.ui(self.finish, False, f"Download failed: {ANSI_RE.sub('', str(exc)).strip()}")


# --------------------------------------------------------------------------- #
# Page 3: History
# --------------------------------------------------------------------------- #
class HistoryPage(BasePage):
    def __init__(self, master, app):
        super().__init__(master, app, "History", "Your recent conversions and downloads.")
        self.filter_var = ctk.StringVar(value="All")
        bar = ctk.CTkFrame(self.inner, fg_color="transparent")
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        bar.columnconfigure(1, weight=1)
        Segmented(bar, ["All", "Document", "Media"], self.filter_var, command=self.refresh
                  ).grid(row=0, column=0, sticky="w")
        self.secondary_button(bar, "Clear history", self._clear, width=120, height=40
                              ).grid(row=0, column=2)
        self.list_frame = ctk.CTkFrame(self.inner, fg_color="transparent")
        self.list_frame.grid(row=1, column=0, sticky="ew")
        self.list_frame.columnconfigure(0, weight=1)
        self.refresh()

    def _clear(self):
        self.app.store.set("history", [])
        self.refresh()

    def refresh(self, *_):
        self.app.history_dirty = False
        for child in self.list_frame.winfo_children():
            child.destroy()
        items = self.app.store.get("history", [])
        wanted = self.filter_var.get()
        if wanted != "All":
            items = [i for i in items if i.get("kind") == wanted]
        if not items:
            empty = ctk.CTkFrame(self.list_frame, fg_color=INPUT, corner_radius=12,
                                 border_width=1, border_color=BORDER)
            empty.grid(row=0, column=0, sticky="ew")
            ctk.CTkLabel(empty, text="Nothing here yet.\nFinished conversions and downloads will show up here.",
                         text_color=MUTED, justify="center").pack(pady=28)
            return
        for i, item in enumerate(items[:25]):
            row = ctk.CTkFrame(self.list_frame, fg_color=INPUT, corner_radius=12)
            row.grid(row=i, column=0, sticky="ew", pady=4)
            row.columnconfigure(1, weight=1)
            kind = item.get("kind", "")
            ctk.CTkLabel(row, text=kind, width=84, height=24, corner_radius=8,
                         fg_color=PINK if kind == "Media" else ACCENT, text_color="white",
                         font=ctk.CTkFont(size=12, weight="bold")
                         ).grid(row=0, column=0, padx=14, pady=14)
            title = item.get("title", "")
            title = title if len(title) <= 64 else title[:61] + "..."
            try:
                when = datetime.fromisoformat(item.get("time", "")).strftime("%b %d, %H:%M")
            except ValueError:
                when = ""
            text = ctk.CTkFrame(row, fg_color="transparent")
            text.grid(row=0, column=1, sticky="w")
            ctk.CTkLabel(text, text=title, anchor="w", text_color=TEXT,
                         font=ctk.CTkFont(size=14, weight="bold")).pack(anchor="w")
            ctk.CTkLabel(text, text=when, anchor="w", text_color=MUTED,
                         font=ctk.CTkFont(size=12)).pack(anchor="w")
            folder = item.get("folder", "")
            exists = bool(folder) and Path(folder).exists()
            btn = self.secondary_button(row, "Open folder" if exists else "Folder moved",
                                        lambda p=folder: open_path(p), width=110, height=34)
            if not exists:
                btn.configure(state="disabled")
            btn.grid(row=0, column=2, padx=14)


# --------------------------------------------------------------------------- #
# Main window
# --------------------------------------------------------------------------- #
class App(ctk.CTk):
    PAGE_CLASSES = {"docs": DocumentsPage, "media": MediaPage, "history": HistoryPage}

    def __init__(self):
        self.store = Store()
        dark = self.store.get("theme", "dark") != "light"
        ctk.set_appearance_mode("Dark" if dark else "Light")
        super().__init__()
        self.title("Toolbox")
        self.geometry("1100x860")
        self.minsize(960, 680)
        self.configure(fg_color=BG)
        self.history_dirty = True
        self.pages: dict[str, BasePage] = {}
        self.current: str | None = None
        self._page_tween = Tween(self)
        self._line_tween = Tween(self)

        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self._build_navbar(dark)
        ctk.CTkFrame(self, height=1, corner_radius=0, fg_color=BORDER).grid(row=1, column=0, sticky="ew")

        self.container = ctk.CTkFrame(self, fg_color="transparent")
        self.container.grid(row=2, column=0, sticky="nsew")

        start = self.store.get("last_page")
        self.show_page(start if start in self.PAGE_CLASSES else "docs", animate=False)
        # Build the other pages a moment later so start-up is quick and clicks stay smooth.
        for delay, key in ((700, "media"), (1300, "history")):
            self.after(delay, lambda k=key: self.get_page(k))

    def get_page(self, key: str):
        if key not in self.pages:
            self.pages[key] = self.PAGE_CLASSES[key](self.container, self)
        return self.pages[key]

    def _build_navbar(self, dark: bool):
        nav = ctk.CTkFrame(self, height=66, corner_radius=0, fg_color=NAV_BG)
        nav.grid(row=0, column=0, sticky="ew")
        nav.grid_propagate(False)
        nav.columnconfigure(2, weight=1)
        nav.rowconfigure(0, weight=1)

        brand = ctk.CTkFrame(nav, fg_color="transparent")
        brand.grid(row=0, column=0, padx=(28, 36), sticky="w")
        ctk.CTkLabel(brand, text="T", width=34, height=34, corner_radius=10, fg_color=ACCENT,
                     text_color="white", font=ctk.CTkFont(size=18, weight="bold")).pack(side="left")
        ctk.CTkLabel(brand, text="Toolbox", text_color=TEXT,
                     font=ctk.CTkFont(size=19, weight="bold")).pack(side="left", padx=(10, 0))

        self.tabs_frame = ctk.CTkFrame(nav, fg_color="transparent")
        self.tabs_frame.grid(row=0, column=1, sticky="ns")
        self.tabs = {}
        for key, label in (("docs", "Documents"), ("media", "Media Downloader"), ("history", "History")):
            tab = NavTab(self.tabs_frame, label, command=lambda k=key: self.show_page(k))
            tab.pack(side="left", fill="y", padx=2)
            self.tabs[key] = tab
        # One underline that glides between tabs (a plain Frame: cheapest thing to move)
        self.underline = tkinter.Frame(self.tabs_frame, height=3, bg=ACCENT)
        self._line_x, self._line_w = 0.0, 0.0

        self.theme_switch = ctk.CTkSwitch(nav, text="Dark mode", text_color=MUTED,
                                          progress_color=ACCENT, command=self._toggle_theme)
        self.theme_switch.grid(row=0, column=3, padx=28)
        if dark:
            self.theme_switch.select()
        else:
            self.theme_switch.deselect()

    def _toggle_theme(self):
        dark = bool(self.theme_switch.get())
        ctk.set_appearance_mode("Dark" if dark else "Light")
        for w in THEMED:                            # repaint our canvas-drawn widgets
            w.refresh_colors()
        self.store.set("theme", "dark" if dark else "light")

    def _move_underline(self, key: str, animate: bool = True):
        tab = self.tabs[key]
        self.update_idletasks()
        x, w = tab.winfo_x() + 14, max(10, tab.winfo_width() - 28)
        if w <= 10 and tab.winfo_width() <= 1:     # window not laid out yet: try again shortly
            return self.after(60, lambda: self._move_underline(key, animate))
        x0, w0 = self._line_x, self._line_w

        def place(px, pw):
            self._line_x, self._line_w = px, pw
            self.underline.place(x=round(px), rely=1.0, y=-3, width=round(pw), height=3)
        if not animate or w0 <= 0:
            return place(x, w)
        self._line_tween.run(230, lambda p: place(x0 + (x - x0) * p, w0 + (w - w0) * p),
                             easing=ease_in_out)

    def show_page(self, key: str, animate: bool = True):
        if key == self.current:
            return
        page = self.get_page(key)
        for k, p in self.pages.items():
            if k != key:
                p.place_forget()
        for k, tab in self.tabs.items():
            tab.set_active(k == key)
        self._move_underline(key, animate and self.current is not None)
        self.current = key
        self.store.set("last_page", key)
        if key == "history" and self.history_dirty:
            page.refresh()
        # No slide animation: moving a whole page makes Windows repaint every widget in it.
        page.place(x=0, y=0, relwidth=1, relheight=1)

    def record(self, kind: str, title: str, folder):
        """Add a finished job to the history list (the History page redraws when next opened)."""
        items = self.store.get("history", [])
        items.insert(0, {"kind": kind, "title": title, "folder": str(folder),
                         "time": datetime.now().isoformat(timespec="seconds")})
        self.store.set("history", items[:50])
        self.history_dirty = True


if __name__ == "__main__":
    App().mainloop()