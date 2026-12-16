"""
Toolbox Pro - Document Tools + Media Downloader + History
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
    python toolbox_app_pro.py
"""

from __future__ import annotations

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
import tkinter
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
    """Tiny JSON settings file: theme, last folders, last tool, history."""

    PATH = Path.home() / ".toolbox_app.json"

    def __init__(self):
        try:
            self.data = json.loads(self.PATH.read_text(encoding="utf-8"))
        except Exception:                          # noqa: BLE001
            self.data = {}

    def get(self, key, default=None):
        return self.data.get(key, default)

    def set(self, key, value):
        self.data[key] = value
        try:
            self.PATH.write_text(json.dumps(self.data, indent=2), encoding="utf-8")
        except Exception:                          # noqa: BLE001
            pass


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
    """Website-style nav item: text button with an accent underline when active."""

    def __init__(self, master, text: str, command):
        super().__init__(master, fg_color="transparent")
        self.rowconfigure(0, weight=1)
        self.btn = ctk.CTkButton(self, text=text, command=command, height=38, corner_radius=8,
                                 fg_color="transparent", hover_color=HOVER, text_color=MUTED,
                                 font=ctk.CTkFont(size=14, weight="bold"))
        self.btn.grid(row=0, column=0, padx=6)
        self.underline = ctk.CTkFrame(self, height=3, corner_radius=0, fg_color="transparent")
        self.underline.grid(row=1, column=0, sticky="ew", padx=14)

    def set_active(self, active: bool):
        self.btn.configure(text_color=TEXT if active else MUTED)
        self.underline.configure(fg_color=ACCENT if active else "transparent")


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
        self.result_dir = ""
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
        try:
            while True:
                fn, args = self._queue.get_nowait()
                fn(*args)
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    # -- widget factories --
    def field_label(self, parent, row: int, text: str, columnspan: int = 2):
        ctk.CTkLabel(parent, text=text, text_color=MUTED, anchor="w",
                     font=ctk.CTkFont(size=13, weight="bold")
                     ).grid(row=row, column=0, columnspan=columnspan, sticky="w", pady=(0, 6))

    def make_entry(self, parent, var, placeholder: str = "", show: str | None = None, width: int = 140):
        return ctk.CTkEntry(parent, textvariable=var, width=width, height=44, corner_radius=10,
                            fg_color=INPUT, border_color=BORDER, text_color=TEXT,
                            placeholder_text=placeholder, show=show)

    def secondary_button(self, parent, text, command, width=100, height=44):
        return ctk.CTkButton(parent, text=text, width=width, height=height, corner_radius=10,
                             fg_color="transparent", border_width=1, border_color=BORDER,
                             text_color=TEXT, hover_color=HOVER, command=command)

    def make_menu(self, parent, var, values, command=None, width=190):
        return ctk.CTkOptionMenu(parent, variable=var, values=values, command=command,
                                 width=width, height=40, corner_radius=10,
                                 fg_color=INPUT, button_color=BORDER, button_hover_color=HOVER,
                                 text_color=TEXT, dropdown_fg_color=CARD,
                                 dropdown_text_color=TEXT, dropdown_hover_color=HOVER)

    def make_check(self, parent, text, var):
        return ctk.CTkCheckBox(parent, text=text, variable=var, text_color=TEXT,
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

    # -- footer: action button(s), progress bar, status text --
    def build_footer(self, row: int, primary_text: str, primary_cmd, cancel_cmd=None):
        actions = ctk.CTkFrame(self.inner, fg_color="transparent")
        actions.grid(row=row, column=0, sticky="w", pady=(6, 18))

        self.primary_btn = ctk.CTkButton(
            actions, text=primary_text, height=46, width=200, corner_radius=12,
            fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white",
            font=ctk.CTkFont(size=15, weight="bold"), command=primary_cmd)
        self.primary_btn.grid(row=0, column=0)

        self.cancel_btn = None
        if cancel_cmd:
            self.cancel_btn = self.secondary_button(actions, "Cancel", cancel_cmd, width=110, height=46)
            self.cancel_btn.grid(row=0, column=1, padx=(10, 0))
            self.cancel_btn.grid_remove()

        self.open_btn = self.secondary_button(
            actions, "Open folder", lambda: open_path(self.result_dir), width=130, height=46)
        self.open_btn.grid(row=0, column=2, padx=(10, 0))
        self.open_btn.grid_remove()

        self.progress = ctk.CTkProgressBar(self.inner, height=8, corner_radius=4,
                                           fg_color=BORDER, progress_color=ACCENT)
        self.progress.grid(row=row + 1, column=0, sticky="ew", pady=(0, 10))
        self.progress.set(0)

        self.status_label = ctk.CTkLabel(self.inner, text="Ready.", text_color=MUTED, anchor="w",
                                         justify="left", wraplength=CONTENT_W - 120)
        self.status_label.grid(row=row + 2, column=0, sticky="w")

    def set_status(self, text: str, kind: str | None = None):
        color = {"ok": GREEN, "err": RED}.get(kind, MUTED)
        self.status_label.configure(text=text, text_color=color)

    def begin_busy(self, text: str):
        self.primary_btn.configure(state="disabled")
        self.open_btn.grid_remove()
        if self.cancel_btn:
            self.cancel_btn.grid()
        self.progress.set(0)
        self.set_status(text)

    def spin(self):
        """Animated bar for steps whose progress can't be measured."""
        if not self._spinning:
            self._spinning = True
            self.progress.configure(mode="indeterminate")
            self.progress.start()

    def unspin(self):
        if self._spinning:
            self._spinning = False
            self.progress.stop()
            self.progress.configure(mode="determinate")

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
        self.progress.set(1 if ok else 0)
        self.primary_btn.configure(state="normal")
        if self.cancel_btn:
            self.cancel_btn.grid_remove()
        self.set_status(message, "ok" if ok else "err")
        if ok and result is not None:
            folder = result if result.is_dir() else result.parent
            self.result_dir = str(folder)
            self.open_btn.grid()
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
    dict(key="pdf2word", title="PDF → Word", action="Convert to Word", label="PDF FILE",
         desc="Turn a PDF into an editable Word (.docx) file. Works best with text-based PDFs.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="pdf2img", title="PDF → Images", action="Export images", label="PDF FILE",
         desc="Save every page of a PDF as a PNG or JPG image.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="pdf2txt", title="PDF → Text", action="Extract text", label="PDF FILE",
         desc="Pull all the text out of a PDF into a .txt file.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="office2pdf", title="Office → PDF", action="Convert to PDF", label="DOCUMENT",
         desc="Word, Excel, PowerPoint, OpenDocument, RTF or text to PDF. "
              "Needs LibreOffice (free) or Microsoft Word installed.",
         exts=OFFICE_EXTS, types=_types("Office documents", OFFICE_EXTS)),
    dict(key="img2pdf", title="Images → PDF", action="Create PDF", label="IMAGES (in page order)",
         desc="Combine one or more images into a single PDF.",
         exts=IMG_EXTS, types=_types("Images", IMG_EXTS), multi=True, default_name="images.pdf"),
    dict(key="merge", title="Merge PDFs", action="Merge PDFs", label="PDF FILES (in merge order)",
         desc="Join several PDFs into one. Use the arrows to set the order.",
         exts=(".pdf",), types=PDF_TYPES, multi=True, default_name="merged.pdf"),
    dict(key="split", title="Split PDF", action="Split PDF", label="PDF FILE",
         desc="Extract chosen pages into a new PDF, or save each page as its own file.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="compress", title="Compress PDF", action="Compress PDF", label="PDF FILE",
         desc="Make a PDF smaller. Higher levels also shrink embedded images.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="protect", title="Protect PDF", action="Protect PDF", label="PDF FILE",
         desc="Add a password (AES-256) so the PDF can't be opened without it.",
         exts=(".pdf",), types=PDF_TYPES),
    dict(key="unlock", title="Unlock PDF", action="Unlock PDF", label="PDF FILE",
         desc="Remove the password from a PDF you have the password for.",
         exts=(".pdf",), types=PDF_TYPES),
]
TOOL_BY_KEY = {t["key"]: t for t in TOOLS}


class DocumentsPage(BasePage):
    KIND = "Document"

    def __init__(self, master, app):
        super().__init__(master, app, "Document Tools",
                         "Convert, merge, split, compress and protect your files. "
                         "Everything runs on your computer.")
        store = app.store
        self.tool = TOOLS[0]
        self.files: list[Path] = []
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

        self._build_picker()
        self._build_inputs()
        self.build_footer(4, "Convert", self._start)
        start = store.get("last_tool", "pdf2word")
        self.select_tool(start if start in TOOL_BY_KEY else "pdf2word")

    # ---------------- UI construction ---------------- #
    def _build_picker(self):
        grid = ctk.CTkFrame(self.top, fg_color="transparent")
        grid.grid(row=0, column=0, sticky="ew")
        grid.columnconfigure(tuple(range(5)), weight=1, uniform="chip")
        self.chips = {}
        for i, tool in enumerate(TOOLS):
            chip = ctk.CTkButton(grid, text=tool["title"], height=46, corner_radius=12,
                                 border_width=1, font=ctk.CTkFont(size=13, weight="bold"),
                                 command=lambda k=tool["key"]: self.select_tool(k))
            chip.grid(row=i // 5, column=i % 5, sticky="ew", padx=4, pady=4)
            self.chips[tool["key"]] = chip
        self.desc_label = ctk.CTkLabel(self.top, text="", text_color=MUTED, anchor="w",
                                       justify="left", wraplength=CONTENT_W,
                                       font=ctk.CTkFont(size=14))
        self.desc_label.grid(row=1, column=0, sticky="w", padx=6, pady=(8, 16))

    def _build_inputs(self):
        inner = self.inner

        # Row 0: single file input
        self.single_box = self.make_path_block(inner, "PDF FILE", self.single_var, self._browse_single)
        self.single_box.grid(row=0, column=0, sticky="ew", pady=(0, 18))
        self.single_label = self.single_box.winfo_children()[0]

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
        self.secondary_button(head, "Clear all", self._clear_files, width=90, height=34
                              ).grid(row=0, column=1, padx=(0, 8))
        self.secondary_button(head, "+ Add files", self._add_files, width=110, height=34
                              ).grid(row=0, column=2)
        self.files_frame = ctk.CTkFrame(self.multi_box, fg_color="transparent")
        self.files_frame.grid(row=1, column=0, sticky="ew")
        self.files_frame.columnconfigure(0, weight=1)

        # Row 2: output folder
        self.make_path_block(inner, "OUTPUT FOLDER", self.out_var, self._browse_out
                             ).grid(row=2, column=0, sticky="ew", pady=(0, 18))

        # Row 3: per-tool options (all stacked in one cell, one visible at a time)
        self.opt_container = ctk.CTkFrame(inner, fg_color="transparent", height=0)
        self.opt_container.grid(row=3, column=0, sticky="ew")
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
        self.field_label(f, 0, "PAGES (leave empty for all)  e.g. 1-3, 5, 8-")
        self.make_entry(f, self.pages_var, "All pages").grid(row=1, column=0, sticky="ew")
        self.make_check(f, "Save every selected page as a separate PDF", self.separate_var
                        ).grid(row=2, column=0, sticky="w", pady=(12, 18))

        f = new_opt("compress")
        Segmented(self.stack(f, "COMPRESSION LEVEL", 0), ["Light", "Balanced", "Strong"],
                  self.level_var).grid(row=1, column=0)
        ctk.CTkLabel(f, text="Light = lossless cleanup.  Balanced / Strong = also reduce image quality.",
                     text_color=MUTED, anchor="w").grid(row=1, column=1, sticky="w", pady=(0, 18))

        f = new_opt("protect")
        s = self.stack(f, "PASSWORD", 0)
        self.make_entry(s, self.pw_var, show="•", width=260).grid(row=1, column=0)
        s = self.stack(f, "REPEAT PASSWORD", 1)
        self.make_entry(s, self.pw2_var, show="•", width=260).grid(row=1, column=0)

        f = new_opt("unlock")
        s = self.stack(f, "CURRENT PASSWORD", 0)
        self.make_entry(s, self.pw_var, show="•", width=300).grid(row=1, column=0)

    # ---------------- tool selection ---------------- #
    def select_tool(self, key: str):
        tool = TOOL_BY_KEY[key]
        self.tool = tool
        self.app.store.set("last_tool", key)

        for k, chip in self.chips.items():
            if k == key:
                chip.configure(fg_color=ACCENT, hover_color=ACCENT_HOVER,
                               border_color=ACCENT, text_color="white")
            else:
                chip.configure(fg_color=CARD, hover_color=HOVER,
                               border_color=BORDER, text_color=TEXT)
        self.desc_label.configure(text=tool["desc"])
        self.primary_btn.configure(text=tool["action"])

        if tool.get("multi"):
            self.single_box.grid_remove()
            self.multi_box.grid()
            self.multi_label.configure(text=tool["label"])
            self.files = [f for f in self.files if f.suffix.lower() in tool["exts"]]
            self.outname_var.set(tool["default_name"])
            self._render_files()
        else:
            self.multi_box.grid_remove()
            self.single_box.grid()
            self.single_label.configure(text=tool["label"])
            current = self.single_var.get().strip()
            if current and Path(current).suffix.lower() not in tool["exts"]:
                self.single_var.set("")

        for name, frame in self.opts.items():
            frame.grid() if name == key else frame.grid_remove()
        # Tk keeps a container's old size once all its children are hidden, so reset it
        # (children still decide the size whenever one is visible).
        self.opt_container.configure(height=1)

        self.progress.set(0)
        self.set_status("Ready.")
        self.open_btn.grid_remove()

    # ---------------- file pickers ---------------- #
    def _browse_single(self):
        path = filedialog.askopenfilename(title="Select a file", filetypes=self.tool["types"])
        if path:
            self.single_var.set(path)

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
        if not self.files:
            ctk.CTkLabel(self.files_frame, text="No files added yet. Click '+ Add files'.",
                         text_color=MUTED, anchor="w").grid(row=0, column=0, sticky="w", pady=6)
            return
        for i, path in enumerate(self.files):
            row = ctk.CTkFrame(self.files_frame, fg_color=INPUT, corner_radius=10)
            row.grid(row=i, column=0, sticky="ew", pady=3)
            row.columnconfigure(1, weight=1)
            name = path.name if len(path.name) <= 70 else path.name[:67] + "..."
            ctk.CTkLabel(row, text=str(i + 1), width=30, text_color=MUTED
                         ).grid(row=0, column=0, padx=(8, 0), pady=7)
            ctk.CTkLabel(row, text=name, anchor="w", text_color=TEXT
                         ).grid(row=0, column=1, sticky="w", padx=6)
            for col, (txt, cmd) in enumerate((("↑", lambda i=i: self._move(i, -1)),
                                              ("↓", lambda i=i: self._move(i, 1)),
                                              ("✕", lambda i=i: self._remove(i)))):
                ctk.CTkButton(row, text=txt, width=32, height=28, corner_radius=8,
                              fg_color="transparent", hover_color=HOVER, text_color=TEXT,
                              command=cmd).grid(row=0, column=2 + col, padx=(0, 6 if col == 2 else 0))

    # ---------------- run ---------------- #
    def _start(self):
        tool, key = self.tool, self.tool["key"]
        out_dir = Path(self.out_var.get().strip())

        # Inputs
        if tool.get("multi"):
            files = list(self.files)
            if not files:
                return self.set_status("Please add at least one file.", "err")
            if key == "merge" and len(files) < 2:
                return self.set_status("Add at least two PDFs to merge.", "err")
            missing = [f.name for f in files if not f.is_file()]
            if missing:
                return self.set_status(f"File not found: {missing[0]}", "err")
        else:
            src = Path(self.single_var.get().strip())
            if not src.is_file() or src.suffix.lower() not in tool["exts"]:
                return self.set_status(f"Please select a valid file ({', '.join(tool['exts'][:4])}...).", "err")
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
class MediaPage(BasePage):
    KIND = "Media"
    VIDEO, AUDIO = "Video (MP4)", "Audio only"
    DEFAULT_VIDEO_QUALITIES = ["Best available", "2160p (4K)", "1440p", "1080p",
                               "720p", "480p", "360p", "240p"]
    AUDIO_FORMATS = ["MP3", "M4A", "WAV"]
    AUDIO_BITRATES = ["320 kbps", "256 kbps", "192 kbps", "128 kbps", "96 kbps"]

    def __init__(self, master, app):
        super().__init__(master, app, "Media Downloader",
                         "Download videos or playlists as MP4, or extract the audio. "
                         "Pick the quality you want.")
        self.url_var = ctk.StringVar()
        self.out_var = ctk.StringVar(value=app.store.get("media_out", DEFAULT_FOLDER))
        self.mode_var = ctk.StringVar(value=self.VIDEO)
        self.vq_var = ctk.StringVar(value="Best available")
        self.afmt_var = ctk.StringVar(value="MP3")
        self.abit_var = ctk.StringVar(value="192 kbps")
        self.playlist_var = ctk.BooleanVar(value=False)
        self._cancel = threading.Event()
        self._yt = None

        self._build_banner()
        self._build_form()
        self.build_footer(6, "Download", self._start, cancel_cmd=self._on_cancel)
        self._on_mode(self.VIDEO)

    def _build_banner(self):
        if ffmpeg_available():
            return
        banner = ctk.CTkFrame(self.top, fg_color=WARN_BG, corner_radius=12,
                              border_width=1, border_color=WARN_BORDER)
        banner.grid(row=0, column=0, sticky="ew", pady=(0, 16))
        ctk.CTkLabel(banner, anchor="w", justify="left", text_color=TEXT, wraplength=CONTENT_W - 60,
                     text="FFmpeg was not found. Audio conversion is unavailable and video quality "
                          "will be limited. Install it with:  winget install ffmpeg  "
                          "(then restart this app).").pack(padx=18, pady=14, anchor="w")

    def _build_form(self):
        inner = self.inner

        self.field_label(inner, 0, "VIDEO OR PLAYLIST URL")
        row = ctk.CTkFrame(inner, fg_color="transparent")
        row.grid(row=1, column=0, sticky="ew")
        row.columnconfigure(0, weight=1)
        self.url_entry = self.make_entry(row, self.url_var, "https://...")
        self.url_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.url_entry.bind("<Return>", lambda _e: self._check())
        self.secondary_button(row, "Paste", self._paste, width=90).grid(row=0, column=1, padx=(0, 10))
        self.check_btn = self.secondary_button(row, "Check link", self._check, width=110)
        self.check_btn.grid(row=0, column=2)

        self.info_label = ctk.CTkLabel(inner, text="", text_color=MUTED, anchor="w", justify="left",
                                       wraplength=CONTENT_W - 120)
        self.info_label.grid(row=2, column=0, sticky="w", pady=(8, 10))

        self.make_path_block(inner, "OUTPUT FOLDER", self.out_var, self._browse_out
                             ).grid(row=3, column=0, sticky="ew", pady=(0, 18))

        opts = ctk.CTkFrame(inner, fg_color="transparent")
        opts.grid(row=4, column=0, sticky="ew")
        Segmented(self.stack(opts, "FORMAT", 0), [self.VIDEO, self.AUDIO], self.mode_var,
                  command=self._on_mode).grid(row=1, column=0)
        self.vq_stack = self.stack(opts, "VIDEO QUALITY", 1)
        self.vq_menu = self.make_menu(self.vq_stack, self.vq_var, self.DEFAULT_VIDEO_QUALITIES)
        self.vq_menu.grid(row=1, column=0)
        self.afmt_stack = self.stack(opts, "AUDIO FORMAT", 1)
        self.make_menu(self.afmt_stack, self.afmt_var, self.AUDIO_FORMATS, command=self._on_afmt,
                       width=130).grid(row=1, column=0)
        self.abit_stack = self.stack(opts, "AUDIO QUALITY", 2)
        self.abit_menu = self.make_menu(self.abit_stack, self.abit_var, self.AUDIO_BITRATES, width=150)
        self.abit_menu.grid(row=1, column=0)

        self.make_check(inner, "Download the whole playlist when the link is a playlist",
                        self.playlist_var).grid(row=5, column=0, sticky="w", pady=(0, 16))

    # ---------------- small UI handlers ---------------- #
    def _browse_out(self):
        path = filedialog.askdirectory(title="Select output folder")
        if path:
            self.out_var.set(path)

    def _paste(self):
        try:
            text = self.clipboard_get().strip()
        except tkinter.TclError:
            return
        if text:
            self.url_var.set(text)
            if is_valid_url(text):
                self._check()

    def _on_mode(self, value):
        video = value == self.VIDEO
        for stack, show in ((self.vq_stack, video), (self.afmt_stack, not video),
                            (self.abit_stack, not video)):
            stack.grid() if show else stack.grid_remove()

    def _on_afmt(self, value):
        self.abit_menu.configure(state="disabled" if value == "WAV" else "normal")

    def _on_cancel(self):
        self._cancel.set()
        self.set_status("Cancelling...")

    # ---------------- link check ---------------- #
    def _check(self):
        url = self.url_var.get().strip()
        if not is_valid_url(url):
            return self.set_status("Please enter a valid URL (starting with http:// or https://).", "err")
        self.check_btn.configure(state="disabled")
        self.info_label.configure(text="Checking link...", text_color=MUTED)
        playlist = self.playlist_var.get() and looks_like_playlist(url)
        threading.Thread(target=self._check_worker, args=(url, playlist), daemon=True).start()

    def _check_worker(self, url: str, playlist: bool):
        try:
            import yt_dlp
        except ImportError:
            return self.ui(self._on_info, None, "yt-dlp is not installed. Run: pip install yt-dlp")
        opts = {"quiet": True, "no_warnings": True, "skip_download": True}
        if playlist:
            opts.update(noplaylist=False, extract_flat="in_playlist")
        else:
            opts["noplaylist"] = True
        try:
            with yt_dlp.YoutubeDL(opts) as ydl:
                info = ydl.extract_info(url, download=False)
            self.ui(self._on_info, info, None)
        except Exception as exc:                   # noqa: BLE001
            self.ui(self._on_info, None, ANSI_RE.sub("", str(exc)).strip())

    def _on_info(self, info, error):
        self.check_btn.configure(state="normal")
        if error or not info:
            return self.info_label.configure(text=f"Could not read this link: {error}", text_color=RED)
        title = info.get("title") or "Untitled"
        if info.get("_type") == "playlist":
            count = len(info.get("entries") or [])
            self.info_label.configure(text=f"Playlist: {title}  ·  {count} videos", text_color=TEXT)
            return
        who = info.get("uploader") or info.get("channel") or ""
        dur = fmt_duration(info.get("duration"))
        self.info_label.configure(text=f"{title}\n{'  ·  '.join(x for x in (who, dur) if x)}",
                                  text_color=TEXT)
        heights = sorted({f["height"] for f in info.get("formats", [])
                          if f.get("height") and f.get("vcodec") not in (None, "none")}, reverse=True)
        if heights:
            self.vq_menu.configure(values=["Best available"] + [f"{h}p" for h in heights])
            self.vq_var.set("Best available")

    # ---------------- download ---------------- #
    def _start(self):
        url = self.url_var.get().strip()
        out_dir = Path(self.out_var.get().strip())
        audio = self.mode_var.get() == self.AUDIO

        if not is_valid_url(url):
            return self.set_status("Please enter a valid URL (starting with http:// or https://).", "err")
        if not out_dir.is_dir():
            return self.set_status("Please select a valid output folder.", "err")
        if audio and self.afmt_var.get() in ("MP3", "M4A", "WAV") and not ffmpeg_available():
            return self.set_status("FFmpeg is required for audio conversion.\n"
                                   "Install it, restart the app, and check `ffmpeg -version`.", "err")

        settings = {
            "url": url, "out_dir": out_dir, "audio": audio,
            "height": self._height(self.vq_var.get()),
            "codec": self.afmt_var.get().lower(),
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
        bar = ctk.CTkFrame(self.inner, fg_color="transparent")
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        bar.columnconfigure(0, weight=1)
        ctk.CTkLabel(bar, text="RECENT ACTIVITY", text_color=MUTED, anchor="w",
                     font=ctk.CTkFont(size=13, weight="bold")).grid(row=0, column=0, sticky="w")
        self.secondary_button(bar, "Clear history", self._clear, width=120, height=34
                              ).grid(row=0, column=1)
        self.list_frame = ctk.CTkFrame(self.inner, fg_color="transparent")
        self.list_frame.grid(row=1, column=0, sticky="ew")
        self.list_frame.columnconfigure(0, weight=1)
        self.refresh()

    def _clear(self):
        self.app.store.set("history", [])
        self.refresh()

    def refresh(self):
        for child in self.list_frame.winfo_children():
            child.destroy()
        items = self.app.store.get("history", [])
        if not items:
            ctk.CTkLabel(self.list_frame, text="Nothing here yet. Finished jobs will show up here.",
                         text_color=MUTED, anchor="w").grid(row=0, column=0, sticky="w", pady=8)
            return
        for i, item in enumerate(items[:40]):
            row = ctk.CTkFrame(self.list_frame, fg_color=INPUT, corner_radius=12)
            row.grid(row=i, column=0, sticky="ew", pady=4)
            row.columnconfigure(1, weight=1)
            ctk.CTkLabel(row, text=item.get("kind", ""), width=84, height=24, corner_radius=8,
                         fg_color=ACCENT, text_color="white", font=ctk.CTkFont(size=12, weight="bold")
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
            self.secondary_button(row, "Open folder", lambda p=item.get("folder", ""): open_path(p),
                                  width=110, height=34).grid(row=0, column=2, padx=14)


# --------------------------------------------------------------------------- #
# Main window
# --------------------------------------------------------------------------- #
class App(ctk.CTk):
    def __init__(self):
        self.store = Store()
        dark = self.store.get("theme", "dark") != "light"
        ctk.set_appearance_mode("Dark" if dark else "Light")
        super().__init__()
        self.title("Toolbox")
        self.geometry("1080x820")
        self.minsize(960, 680)
        self.configure(fg_color=BG)

        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self._build_navbar(dark)
        ctk.CTkFrame(self, height=1, corner_radius=0, fg_color=BORDER).grid(row=1, column=0, sticky="ew")

        container = ctk.CTkFrame(self, fg_color="transparent")
        container.grid(row=2, column=0, sticky="nsew")
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=1)

        self.pages = {
            "docs": DocumentsPage(container, self),
            "media": MediaPage(container, self),
            "history": HistoryPage(container, self),
        }
        self.show_page("docs")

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

        tabs = ctk.CTkFrame(nav, fg_color="transparent")
        tabs.grid(row=0, column=1, sticky="ns")
        self.tabs = {}
        for key, label in (("docs", "Documents"), ("media", "Media Downloader"), ("history", "History")):
            tab = NavTab(tabs, label, command=lambda k=key: self.show_page(k))
            tab.pack(side="left", fill="y", padx=2)
            self.tabs[key] = tab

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
        self.store.set("theme", "dark" if dark else "light")

    def show_page(self, key: str):
        for k, page in self.pages.items():
            if k == key:
                page.grid(row=0, column=0, sticky="nsew")
            else:
                page.grid_remove()
        for k, tab in self.tabs.items():
            tab.set_active(k == key)
        if key == "history":
            self.pages["history"].refresh()

    def record(self, kind: str, title: str, folder):
        """Add a finished job to the history list."""
        items = self.store.get("history", [])
        items.insert(0, {"kind": kind, "title": title, "folder": str(folder),
                         "time": datetime.now().isoformat(timespec="seconds")})
        self.store.set("history", items[:50])
        self.pages["history"].refresh()


if __name__ == "__main__":
    App().mainloop()