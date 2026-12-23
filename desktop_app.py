# TrustWord - PDF to Word Converter
# Copyright (C) 2026 Alan Mouawad
#
# This program is free software: you can redistribute it and/or modify
# it under the terms of the GNU Affero General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.
from __future__ import annotations

import functools
import io
import logging
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
import unicodedata
from dataclasses import dataclass, field
from logging.handlers import RotatingFileHandler
from tkinter import filedialog, messagebox, scrolledtext, ttk

import numpy as np
import pymupdf
import pytesseract
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Emu, Inches, Pt
from pdf2docx import Converter
from PIL import Image, ImageFont, ImageFilter, ImageOps

try:  # OpenCV is installed together with pdf2docx
    import cv2
except ImportError:  # pragma: no cover
    cv2 = None

APP_NAME = "TrustWord"
APP_VERSION = "3.2.0"
APP_TITLE = f"{APP_NAME} v{APP_VERSION} — PDF to Word Converter"

# --------------------------------------------------------------------------- #
# Logging
# --------------------------------------------------------------------------- #


def _get_log_dir() -> str:
    """Return a writable log directory for the current user."""
    base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    log_dir = os.path.join(base, APP_NAME, "logs")
    os.makedirs(log_dir, exist_ok=True)
    return log_dir


def _setup_logger() -> logging.Logger:
    """Configure console and rotating file logging without duplicating handlers."""
    log = logging.getLogger(APP_NAME)
    if log.handlers:
        return log

    log.setLevel(logging.INFO)
    formatter = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(threadName)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)
    log.addHandler(stream_handler)

    try:
        log_file = os.path.join(_get_log_dir(), "trustword.log")
        file_handler = RotatingFileHandler(
            log_file, maxBytes=2 * 1024 * 1024, backupCount=3, encoding="utf-8",
        )
        file_handler.setFormatter(formatter)
        log.addHandler(file_handler)
    except OSError:
        pass

    return log


logger = _setup_logger()

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #

MODE_AUTO = "Auto (Smart Rebuild)"
MODE_SMART_DIGITAL = "Smart Rebuild - Digital PDF"
MODE_SMART_SCAN = "Smart Rebuild - Scan / Handwriting"
MODE_FLOW = "Editable Flow"
MODE_OCR_TEXT = "OCR Text Only"
ALL_MODES = [MODE_AUTO, MODE_SMART_DIGITAL, MODE_SMART_SCAN, MODE_FLOW, MODE_OCR_TEXT]

_MODE_ALIASES = {
    "Auto": MODE_AUTO,
    "Digital Layout": MODE_FLOW,
    "OCR Scan": MODE_OCR_TEXT,
    "Auto (Exact Look)": MODE_AUTO,
    "Exact Look - Digital PDF": MODE_SMART_DIGITAL,
    "Exact Look - Scan / Handwriting": MODE_SMART_SCAN,
}

HANDWRITING_KEEP = "Keep handwriting as image (recommended)"
HANDWRITING_RECOGNIZE = "Recognize everything (may misread)"
_HANDWRITING_CONF = {HANDWRITING_KEEP: 60, HANDWRITING_RECOGNIZE: 0}

DAMAGED_AUTO = "Auto (OCR, editable)"
DAMAGED_PICTURE = "Keep as picture (exact look)"
_DAMAGED_MODE = {DAMAGED_AUTO: "auto", DAMAGED_PICTURE: "picture"}


@dataclass
class ConversionConfig:
    pdf_path: str
    output_docx: str
    mode: str = MODE_AUTO
    ocr_lang: str = "ara+eng"
    dpi: int = 300
    page_spec: str = ""      # Empty = all pages; e.g. "1-2, 4"
    min_conf: int = 60       # OCR words below this confidence stay as pictures (handwriting)
    damaged_text: str = "auto"   # "auto": re-read damaged lines with OCR | "picture": keep them as pictures


# --------------------------------------------------------------------------- #
# Tesseract helpers
# --------------------------------------------------------------------------- #


def _candidate_search_bases() -> list[str]:
    """Return directories to search for a bundled Tesseract runtime."""
    bases: list[str] = []
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        bases.append(exe_dir)
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass and os.path.abspath(meipass) not in bases:
            bases.append(os.path.abspath(meipass))
    else:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        bases.append(script_dir)
    return bases


def configure_tesseract() -> tuple[str | None, str | None]:
    """
    Locate tesseract(.exe) and its tessdata directory, setting both
    pytesseract.tesseract_cmd and TESSDATA_PREFIX when found.
    """
    tesseract_exe: str | None = None
    tessdata_dir: str | None = None

    for base in _candidate_search_bases():
        for folder_name in ("tesseract", "Tesseract-OCR"):
            for exe_name in ("tesseract.exe", "tesseract"):
                candidate_exe = os.path.join(base, folder_name, exe_name)
                if os.path.isfile(candidate_exe):
                    tesseract_exe = candidate_exe
                    candidate_tessdata = os.path.join(base, folder_name, "tessdata")
                    if os.path.isdir(candidate_tessdata):
                        tessdata_dir = candidate_tessdata
                    break
            if tesseract_exe:
                break
        if tesseract_exe:
            break

    if not tesseract_exe:
        found = shutil.which("tesseract")
        if not found:
            candidates = [
                r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
                os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
            ]
            for path in candidates:
                if os.path.isfile(path):
                    found = path
                    break
        tesseract_exe = found

    if tesseract_exe:
        pytesseract.pytesseract.tesseract_cmd = tesseract_exe
        if not tessdata_dir:
            inferred_tessdata = os.path.join(os.path.dirname(tesseract_exe), "tessdata")
            if os.path.isdir(inferred_tessdata):
                tessdata_dir = inferred_tessdata
        if tessdata_dir:
            os.environ["TESSDATA_PREFIX"] = tessdata_dir

    return tesseract_exe, tessdata_dir


def get_available_languages(tesseract_exe: str, tessdata_dir: str | None) -> list[str]:
    """Return installed Tesseract language codes using the configured binary and TESSDATA_PREFIX."""
    env = os.environ.copy()
    if tessdata_dir:
        env["TESSDATA_PREFIX"] = tessdata_dir

    creationflags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    res = subprocess.run(
        [tesseract_exe, "--list-langs"],
        capture_output=True, text=True, timeout=15, env=env, creationflags=creationflags,
    )
    if res.returncode != 0:
        raise RuntimeError(res.stderr.strip() or "Failed to read installed languages from Tesseract.")

    langs: list[str] = []
    for line in res.stdout.splitlines()[1:]:
        lang = line.strip()
        if lang:
            langs.append(lang)
    return langs


def resolve_ocr_lang(requested_lang: str, available_langs: list[str]) -> str:
    """Pick available language codes so OCR does not fail if one pack is missing."""
    parts = [p.strip() for p in requested_lang.split("+") if p.strip()]
    supported = [p for p in parts if p in available_langs]
    if supported:
        return "+".join(supported)
    if "eng" in available_langs:
        return "eng"
    if available_langs:
        return available_langs[0]
    raise RuntimeError("No .traineddata language files were found in tessdata.")


def parse_page_indices(page_spec: str, page_count: int) -> list[int]:
    """Parse 1-based page specification (e.g. '1-3, 5') into sorted 0-based indices."""
    cleaned = page_spec.strip()
    if not cleaned:
        return list(range(page_count))

    indices: set[int] = set()
    for token in cleaned.split(","):
        part = token.strip()
        if not part:
            continue
        if "-" in part:
            bounds = part.split("-", 1)
            try:
                start = int(bounds[0].strip())
                end = int(bounds[1].strip())
            except ValueError as exc:
                raise ValueError(f"Invalid page range: '{part}'") from exc
            if start < 1 or end < start or end > page_count:
                raise ValueError(f"Page range '{part}' is out of bounds (1..{page_count}).")
            for p in range(start, end + 1):
                indices.add(p - 1)
        else:
            try:
                page_num = int(part)
            except ValueError as exc:
                raise ValueError(f"Invalid page number: '{part}'") from exc
            if page_num < 1 or page_num > page_count:
                raise ValueError(f"Page {page_num} is out of bounds (1..{page_count}).")
            indices.add(page_num - 1)

    if not indices:
        raise ValueError("No valid pages selected.")
    return sorted(indices)


# --------------------------------------------------------------------------- #
# Small text utilities
# --------------------------------------------------------------------------- #

_ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]")
_ARABIC_PRES_RE = re.compile(r"[\uFB50-\uFDFF\uFE70-\uFEFF]")
_XML_BAD_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_LIGATURES = {
    "\ufb00": "ff", "\ufb01": "fi", "\ufb02": "fl",
    "\ufb03": "ffi", "\ufb04": "ffl", "\ufb05": "st", "\ufb06": "st",
}


def _contains_arabic(text: str) -> bool:
    """Return True when text contains Arabic script characters."""
    return bool(_ARABIC_RE.search(text))


def _arabic_ratio(text: str) -> float:
    """Share of alphabetic characters that are Arabic script."""
    letters = [c for c in text if c.isalpha()]
    if not letters:
        return 0.0
    return sum(1 for c in letters if _ARABIC_RE.match(c)) / len(letters)


def _clean_xml_text(text: str) -> str:
    text = text.replace("\t", " ").replace("\r", "").replace("\n", " ")
    return _XML_BAD_RE.sub("", text)


def _fix_ligatures(text: str) -> str:
    for lig, repl in _LIGATURES.items():
        if lig in text:
            text = text.replace(lig, repl)
    return text


def _rtl_word_order(words: list[str]) -> list[str]:
    """
    Turn words listed in visual left->right order into logical (reading) order
    for a right-to-left line, keeping runs of Latin/number words in their
    natural left->right order. Neutral tokens ("/", "-", ":") stay with the
    Latin run only when Latin text is on both sides of them.
    """
    seq = list(reversed(words))
    kinds = []
    for w in seq:
        if _contains_arabic(w):
            kinds.append("A")
        elif any(ch.isalnum() for ch in w):
            kinds.append("L")
        else:
            kinds.append("N")
    for i, k in enumerate(kinds):
        if k == "N":
            left = kinds[i - 1] if i > 0 else "A"
            right = kinds[i + 1] if i + 1 < len(kinds) else "A"
            kinds[i] = "L" if (left == "L" and right == "L") else "A"
    out: list[str] = []
    i = 0
    while i < len(seq):
        if kinds[i] == "A":
            out.append(seq[i])
            i += 1
            continue
        j = i
        while j < len(seq) and kinds[j] == "L":
            j += 1
        out.extend(reversed(seq[i:j]))
        i = j
    return out


def _logical_from_visual(text: str, force: bool = False) -> str:
    """
    Some PDFs store Arabic in visual order using presentation forms
    (U+FB50-FDFF / U+FE70-FEFF), others store plain letters but in visual order.
    Convert such a string back to logical order so that Word's bidi engine
    renders it correctly. `force` skips the presentation-form test.
    """
    if not force and not _ARABIC_PRES_RE.search(text):
        return text
    norm = unicodedata.normalize("NFKC", text)
    tokens = [t[::-1] if _contains_arabic(t) else t for t in norm.split(" ")]
    return " ".join(_rtl_word_order(tokens))


def _looks_visual_arabic(text: str) -> bool:
    """
    Heuristic: Arabic that was stored in visual (reversed) order. In correct text
    words begin with the article 'ال' and never begin with teh marbuta / alef
    maksura; reversed words end with 'لا' and may begin with 'ة' or 'ى'.
    """
    words = [w for w in re.split(r"\s+", text) if sum(1 for c in w if _ARABIC_RE.match(c)) >= 2]
    if not words:
        return False
    logical = sum(1 for w in words if w.startswith("\u0627\u0644"))
    visual = sum(1 for w in words
                 if w[0] in "\u0629\u0649" or w.rstrip(".:,;\u060c\u061b").endswith("\u0644\u0627"))
    return visual > logical


# Characters a real document written in Arabic/English (or another common
# script) can contain. Anything else in an extracted text layer is almost
# always the sign of a broken font->Unicode map (glyph ids shown as Canadian
# syllabics, Armenian, Gujarati, private-use or replacement characters...).
_PLAUSIBLE_RANGES = (
    (0x0009, 0x000D), (0x0020, 0x007E), (0x00A0, 0x02FF), (0x0300, 0x036F),
    (0x0370, 0x03FF), (0x0400, 0x052F), (0x0590, 0x05FF), (0x0600, 0x06FF),
    (0x0750, 0x077F), (0x08A0, 0x08FF), (0x0900, 0x09FF), (0x0E00, 0x0E7F),
    (0x1E00, 0x1FFF), (0x2000, 0x2BFF), (0x2E00, 0x2E7F), (0x3000, 0x30FF),
    (0x3400, 0x4DBF), (0x4E00, 0x9FFF), (0xAC00, 0xD7AF), (0xFB00, 0xFB06),
    (0xFB1D, 0xFB4F), (0xFB50, 0xFDFF), (0xFE70, 0xFEFF), (0xFF00, 0xFFEF),
    (0x1F000, 0x1FAFF),
)


def _text_is_suspect(text: str) -> bool:
    """True when extracted text contains characters that signal a broken text layer."""
    for ch in text:
        o = ord(ch)
        if o < 0x80 and (o >= 0x20 or ch in "\t\n\r\f\v"):
            continue
        if o == 0xFFFD or 0xE000 <= o <= 0xF8FF:
            return True
        if not any(lo <= o <= hi for lo, hi in _PLAUSIBLE_RANGES):
            return True
    return False


# --------------------------------------------------------------------------- #
# Fonts
# --------------------------------------------------------------------------- #

_FONT_ALIASES = {
    "helvetica": "Arial", "arial": "Arial", "arialnarrow": "Arial Narrow",
    "timesnewroman": "Times New Roman", "times": "Times New Roman",
    "timesroman": "Times New Roman", "couriernew": "Courier New",
    "courier": "Courier New", "calibri": "Calibri", "cambria": "Cambria",
    "tahoma": "Tahoma", "verdana": "Verdana", "segoeui": "Segoe UI",
    "georgia": "Georgia", "trebuchetms": "Trebuchet MS", "symbol": "Symbol",
    "traditionalarabic": "Traditional Arabic", "simplifiedarabic": "Simplified Arabic",
    "sakkalmajalla": "Sakkal Majalla", "arabictypesetting": "Arabic Typesetting",
    # Fonts Word does not ship with -> closest Office/Windows equivalent
    "dejavusans": "Verdana", "dejavusanscondensed": "Arial", "dejavuserif": "Georgia",
    "dejavusansmono": "Courier New", "notosansmono": "Courier New", "notosans": "Segoe UI",
    "notoserif": "Georgia", "liberationsans": "Arial", "liberationserif": "Times New Roman",
    "liberationmono": "Courier New", "opensans": "Segoe UI", "roboto": "Segoe UI",
    "sourcesanspro": "Segoe UI", "lato": "Segoe UI", "ubuntu": "Segoe UI",
    "freesans": "Arial", "freeserif": "Times New Roman", "freemono": "Courier New",
    "nimbussans": "Arial", "nimbusroman": "Times New Roman", "nimbusmono": "Courier New",
    "menlo": "Courier New", "monaco": "Courier New", "sfmono": "Courier New",
}
_STYLE_TOKENS = ("bolditalic", "boldoblique", "semibold", "bold", "italic", "oblique",
                 "regular", "light", "medium", "black", "psmt", "ps", "mt")
_ARABIC_CAPABLE = {"Arial", "Times New Roman", "Tahoma", "Segoe UI",
                   "Traditional Arabic", "Simplified Arabic", "Sakkal Majalla",
                   "Arabic Typesetting", "Courier New"}


def _map_font(raw_name: str, arabic: bool = False) -> str:
    """Map a PDF font name (e.g. 'ABCDEF+Arial-BoldMT') to a Word font family."""
    name = (raw_name or "").split("+")[-1]
    key = re.sub(r"[^a-z]", "", name.lower())
    for token in _STYLE_TOKENS:
        key = key.replace(token, "")
    family = _FONT_ALIASES.get(key)
    if not family:
        base = re.split(r"[-,]", name)[0]
        base = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base).strip()
        family = base or "Arial"
    if arabic and family not in _ARABIC_CAPABLE:
        family = "Arial"
    return family


_FONT_FAMILIES = {
    "arial": ["arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"],
    "times": ["times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"],
    "cour": ["cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf"],
    "calibri": ["calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"],
    "tahoma": ["tahoma.ttf", "tahomabd.ttf", "tahoma.ttf", "tahomabd.ttf"],
    "verdana": ["verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf"],
    "segoe": ["segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"],
    "georgia": ["georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf"],
    "consolas": ["consola.ttf", "consolab.ttf", "consolai.ttf", "consolaz.ttf"],
}
_LIBERATION = {"arial": "LiberationSans", "times": "LiberationSerif", "cour": "LiberationMono",
               "consolas": "LiberationMono", "georgia": "LiberationSerif"}
_LIB_STYLE = ["-Regular", "-Bold", "-Italic", "-BoldItalic"]
# Metric-compatible stand-ins used when the real Windows font is not installed
# (Verdana ~ DejaVu Sans, Georgia ~ DejaVu Serif).
_DEJAVU = {"verdana": "DejaVuSans", "georgia": "DejaVuSerif", "segoe": "DejaVuSans",
           "tahoma": "DejaVuSans", "consolas": "DejaVuSansMono"}
_DEJAVU_STYLE = {"DejaVuSans": [".ttf", "-Bold.ttf", "-Oblique.ttf", "-BoldOblique.ttf"],
                 "DejaVuSerif": [".ttf", "-Bold.ttf", "-Italic.ttf", "-BoldItalic.ttf"],
                 "DejaVuSansMono": [".ttf", "-Bold.ttf", "-Oblique.ttf", "-BoldOblique.ttf"]}


def _font_family_key(font_name: str) -> str:
    low = font_name.lower()
    if "georgia" in low:
        return "georgia"
    if "consolas" in low:
        return "consolas"
    if "times" in low or "serif" in low or "cambria" in low:
        return "times"
    if "cour" in low or "mono" in low:
        return "cour"
    for key in ("calibri", "tahoma", "verdana", "segoe"):
        if key in low:
            return key
    return "arial"


@functools.lru_cache(maxsize=64)
def _load_measure_font(family: str, style_idx: int):
    candidates = [_FONT_FAMILIES[family][style_idx]]
    if family in _DEJAVU:
        base = _DEJAVU[family]
        candidates.append(base + _DEJAVU_STYLE[base][style_idx])
    if family in _LIBERATION:
        candidates.append(_LIBERATION[family] + _LIB_STYLE[style_idx] + ".ttf")
    candidates += ["LiberationSans" + _LIB_STYLE[style_idx] + ".ttf", "DejaVuSans.ttf"]
    for cand in candidates:
        try:
            return ImageFont.truetype(cand, 200)
        except OSError:
            continue
    return None


def _measure_text_pt(text: str, font_name: str, size_pt: float, bold: bool, italic: bool) -> float | None:
    """Width of Latin text in points when set in the given font, or None if unmeasurable."""
    if not text or _contains_arabic(text):
        return None
    family = _font_family_key(font_name)
    style_idx = (1 if bold else 0) + (2 if italic else 0)
    font = _load_measure_font(family, style_idx)
    if font is None:
        return None
    try:
        return float(font.getlength(text)) / 200.0 * size_pt
    except Exception:
        return None


# --------------------------------------------------------------------------- #
# Page model (what the Word writer consumes)
# --------------------------------------------------------------------------- #


@dataclass
class RunSpec:
    text: str
    font: str = "Arial"
    size: float = 11.0
    bold: bool = False
    italic: bool = False
    color: str = "000000"
    spacing: int = 0            # character spacing in twentieths of a point


@dataclass
class TextSeg:
    """One single-line piece of editable text with its page position (PDF points)."""
    x0: float
    y0: float
    x1: float
    y1: float
    runs: list[RunSpec] = field(default_factory=list)
    rtl: bool = False
    baseline: float | None = None
    suspect: bool = False       # text layer unreliable -> must be re-read (OCR) or kept as pixels


@dataclass
class ParaSpec:
    runs: list[RunSpec]
    rtl: bool = False
    align: str | None = None    # None | "center" | "right"


@dataclass
class CellSpec:
    r0: int
    c0: int
    rs: int
    cs: int
    rect: tuple[float, float, float, float]
    segs: list[TextSeg] = field(default_factory=list)
    paras: list[ParaSpec] = field(default_factory=list)
    fill: str | None = None     # background colour (hex) of the cell


@dataclass
class TableSpec:
    x: float
    y: float
    col_widths: list[float]
    row_heights: list[float]
    cells: list[CellSpec]
    border_pt: float = 0.5
    border_color: str = "000000"


@dataclass
class PictureSpec:
    x: float
    y: float
    w: float
    h: float
    data: bytes
    ext: str
    front: bool = False         # draw in front of text/tables (used for damaged-text lines)


@dataclass
class RuleSpec:
    x0: float
    y0: float
    x1: float
    y1: float
    width: float = 0.5
    color: str = "000000"


@dataclass
class PageModel:
    width: float                 # points
    height: float                # points
    segs: list[TextSeg] = field(default_factory=list)
    tables: list[TableSpec] = field(default_factory=list)
    pictures: list[PictureSpec] = field(default_factory=list)
    rules: list[RuleSpec] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


def _apply_width_fit(seg: TextSeg) -> None:
    """
    Use character spacing so the text, set in the substitute font, spans the same
    width as in the original. Never applied to Arabic (letters must stay joined).
    """
    if not seg.runs or any(_contains_arabic(r.text) for r in seg.runs):
        return
    measured = 0.0
    for r in seg.runs:
        w = _measure_text_pt(r.text, r.font, r.size, r.bold, r.italic)
        if w is None:
            return
        measured += w
    target = seg.x1 - seg.x0
    if target <= 0 or measured <= 0:
        return
    if abs(target - measured) / target < 0.02:
        return
    total_chars = sum(len(r.text) for r in seg.runs)
    delta = (target - measured) / max(total_chars - 1, 1)
    size = max(r.size for r in seg.runs)
    delta = max(-0.12 * size, min(0.35 * size, delta))
    spacing = int(round(delta * 20))
    for r in seg.runs:
        r.spacing = spacing


# --------------------------------------------------------------------------- #
# Table construction (shared by digital PDFs and scans)
# --------------------------------------------------------------------------- #


def _cluster_values(values: list[float], tol: float) -> list[float]:
    groups: list[list[float]] = []
    for v in sorted(values):
        if groups and v - groups[-1][-1] <= tol:
            groups[-1].append(v)
        else:
            groups.append([v])
    return [sum(g) / len(g) for g in groups]


def _nearest_index(reps: list[float], value: float) -> int:
    return min(range(len(reps)), key=lambda i: abs(reps[i] - value))


def _segs_to_paras(segs: list[TextSeg], rect: tuple[float, float, float, float]) -> list[ParaSpec]:
    """Group text segments of one table cell into paragraphs (one per visual line)."""
    lines: list[dict] = []
    for s in sorted(segs, key=lambda s: (s.y0, s.x0)):
        cy = (s.y0 + s.y1) / 2.0
        h = max(s.y1 - s.y0, 1.0)
        for ln in lines:
            if abs(ln["cy"] - cy) < 0.6 * min(h, ln["h"]):
                ln["segs"].append(s)
                break
        else:
            lines.append({"cy": cy, "h": h, "segs": [s]})
    lines.sort(key=lambda ln: ln["cy"])

    paras: list[ParaSpec] = []
    cell_w = rect[2] - rect[0]
    for ln in lines:
        ss = ln["segs"]
        rtl = sum(1 for s in ss if s.rtl) > len(ss) / 2.0
        ss.sort(key=lambda s: -s.x1 if rtl else s.x0)
        runs: list[RunSpec] = []
        for i, s in enumerate(ss):
            if i and s.runs:
                runs.append(RunSpec(text=" ", font=s.runs[0].font, size=s.runs[0].size))
            runs.extend(s.runs)
        left = min(s.x0 for s in ss)
        right = max(s.x1 for s in ss)
        lg = left - rect[0]
        rg = rect[2] - right
        align = None
        if cell_w > 0 and lg > 6 and rg > 6 and abs(lg - rg) < 0.12 * cell_w:
            align = "center"
        elif not rtl and lg > 8 and rg < lg * 0.4:
            align = "right"
        elif rtl and rg > 8 and lg < rg * 0.4:
            align = "visual_left"
        paras.append(ParaSpec(runs=runs, rtl=rtl, align=align))
    return paras


def make_table_spec(
    cell_rects: list[tuple[float, float, float, float]],
    segs: list[TextSeg],
    free: set[int],
    fills: list[tuple[tuple[float, float, float, float], str]] | None = None,
) -> tuple[TableSpec | None, set[int]]:
    """
    Build a TableSpec from cell rectangles (points). Text segments (by index in
    `free`) whose centre lies in a cell are moved into that cell; their indices
    are returned so the caller can stop drawing them as free-floating text.
    `fills` are (rect, hex colour) background rectangles in paint order; a cell
    takes the colour of the last one that covers most of it.
    """
    rects = [r for r in cell_rects if r[2] - r[0] > 1 and r[3] - r[1] > 1]
    if not rects:
        return None, set()
    xs = _cluster_values([r[0] for r in rects] + [r[2] for r in rects], 2.0)
    ys = _cluster_values([r[1] for r in rects] + [r[3] for r in rects], 2.0)
    if len(xs) < 2 or len(ys) < 2:
        return None, set()

    occupied: set[tuple[int, int]] = set()
    cells: list[CellSpec] = []
    for rect in sorted(rects, key=lambda r: (r[1], r[0])):
        c0, c1 = _nearest_index(xs, rect[0]), _nearest_index(xs, rect[2])
        r0, r1 = _nearest_index(ys, rect[1]), _nearest_index(ys, rect[3])
        if c1 <= c0 or r1 <= r0:
            continue
        pos = {(i, j) for i in range(r0, r1) for j in range(c0, c1)}
        if pos & occupied:
            continue
        occupied |= pos
        cells.append(CellSpec(r0=r0, c0=c0, rs=r1 - r0, cs=c1 - c0, rect=tuple(rect)))
    if not cells:
        return None, set()

    used: set[int] = set()
    for si in sorted(free):
        s = segs[si]
        cx, cy = (s.x0 + s.x1) / 2.0, (s.y0 + s.y1) / 2.0
        for cell in cells:
            x0, y0, x1, y1 = cell.rect
            if x0 - 1 <= cx <= x1 + 1 and y0 - 1 <= cy <= y1 + 1:
                cell.segs.append(s)
                used.add(si)
                break
    for cell in cells:
        cell.paras = _segs_to_paras(cell.segs, cell.rect)
        if fills:
            cx0, cy0, cx1, cy1 = cell.rect
            area = max((cx1 - cx0) * (cy1 - cy0), 1e-6)
            for (fx0, fy0, fx1, fy1), colour in fills:
                ox = min(cx1, fx1) - max(cx0, fx0)
                oy = min(cy1, fy1) - max(cy0, fy0)
                if ox > 0 and oy > 0 and ox * oy >= 0.6 * area:
                    cell.fill = colour

    spec = TableSpec(
        x=xs[0], y=ys[0],
        col_widths=[max(xs[i + 1] - xs[i], 2.0) for i in range(len(xs) - 1)],
        row_heights=[max(ys[i + 1] - ys[i], 4.0) for i in range(len(ys) - 1)],
        cells=cells,
    )
    return spec, used


# --------------------------------------------------------------------------- #
# Word writer
# --------------------------------------------------------------------------- #

EMU_PER_PT = 12700
LINE_FACTOR = 1.2        # exact line height as a multiple of the font size
BASELINE_FRAC = 0.80     # baseline position inside an exact-height line


def _tw(points: float) -> int:
    return int(round(points * 20))


def _el(tag: str, attrs: dict | None = None, text: str | None = None):
    element = OxmlElement(tag)
    for key, value in (attrs or {}).items():
        element.set(qn(key), str(value))
    if text is not None:
        element.text = text
    return element


def _build_run(run: RunSpec):
    r = _el("w:r")
    rPr = _el("w:rPr")
    rPr.append(_el("w:rFonts", {"w:ascii": run.font, "w:hAnsi": run.font,
                                "w:cs": run.font, "w:eastAsia": run.font}))
    if run.bold:
        rPr.append(_el("w:b"))
        rPr.append(_el("w:bCs"))
    if run.italic:
        rPr.append(_el("w:i"))
        rPr.append(_el("w:iCs"))
    rPr.append(_el("w:color", {"w:val": run.color}))
    if run.spacing:
        rPr.append(_el("w:spacing", {"w:val": run.spacing}))
    half_points = max(2, int(round(run.size * 2)))
    rPr.append(_el("w:sz", {"w:val": half_points}))
    rPr.append(_el("w:szCs", {"w:val": half_points}))
    if _contains_arabic(run.text):
        rPr.append(_el("w:rtl"))
    r.append(rPr)
    t = _el("w:t", text=_clean_xml_text(run.text))
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    return r


class LayoutDocBuilder:
    """Builds a .docx where every PDF page is one Word section."""

    def __init__(self) -> None:
        self.doc = Document()
        self._pages = 0
        self._shape_id = 100

    # -- helpers ---------------------------------------------------------- #
    @staticmethod
    def _prepare_section(section, width_pt: float, height_pt: float) -> None:
        section.page_width = Emu(int(round(width_pt * EMU_PER_PT)))
        section.page_height = Emu(int(round(height_pt * EMU_PER_PT)))
        section.left_margin = section.right_margin = Emu(0)
        section.top_margin = section.bottom_margin = Emu(0)
        section.header_distance = section.footer_distance = Emu(0)
        section.gutter = Emu(0)

    @staticmethod
    def _tiny_paragraph_props(paragraph) -> None:
        pPr = _el("w:pPr")
        pPr.append(_el("w:spacing", {"w:before": 0, "w:after": 0, "w:line": 20, "w:lineRule": "exact"}))
        paragraph._p.insert(0, pPr)

    def _add_tiny_paragraph(self):
        p = self.doc.add_paragraph()
        self._tiny_paragraph_props(p)
        return p

    def _insert_block(self, element) -> None:
        """Insert a block-level element (table) before the body's section properties."""
        body = self.doc.element.body
        sect = body.find(qn("w:sectPr"))
        if sect is not None:
            sect.addprevious(element)
        else:
            body.append(element)

    def _picture_drawing(self, rid: str, pic: PictureSpec, page_no: int, idx: int):
        cx = max(1, int(round(pic.w * EMU_PER_PT)))
        cy = max(1, int(round(pic.h * EMU_PER_PT)))
        ox = int(round(max(0.0, pic.x) * EMU_PER_PT))
        oy = int(round(max(0.0, pic.y) * EMU_PER_PT))
        self._shape_id += 1
        sid = self._shape_id
        xml = (
            f'<w:drawing {nsdecls("w", "wp", "a", "pic", "r")}>'
            f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
            f'relativeHeight="{(250000 if pic.front else 1000) + idx}" '
            f'behindDoc="{0 if pic.front else 1}" locked="0" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/>'
            f'<wp:positionH relativeFrom="page"><wp:posOffset>{ox}</wp:posOffset></wp:positionH>'
            f'<wp:positionV relativeFrom="page"><wp:posOffset>{oy}</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:wrapNone/>'
            f'<wp:docPr id="{sid}" name="Picture p{page_no}-{idx + 1}"/>'
            f'<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{sid}" name="pic{page_no}_{idx + 1}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
            f'</a:graphicData></a:graphic></wp:anchor></w:drawing>'
        )
        return parse_xml(xml)

    # -- text frames ------------------------------------------------------ #
    def _add_text_frame(self, seg: TextSeg, page_w: float, page_h: float) -> None:
        runs = [r for r in seg.runs if r.text]
        if not runs:
            return
        size = max(r.size for r in runs)
        line_h = size * LINE_FACTOR

        bbox_w = max(seg.x1 - seg.x0, 1.0)
        measured = 0.0
        for r in runs:
            w = _measure_text_pt(r.text, r.font, r.size, r.bold, r.italic)
            measured += (w if w is not None else 0.0) + r.spacing / 20.0 * len(r.text)
        frame_w = max(bbox_w, measured) * 1.30 + 12.0

        baseline = seg.baseline if seg.baseline is not None else seg.y1 - 0.2 * (seg.y1 - seg.y0)
        top = baseline - BASELINE_FRAC * line_h
        # A frame that sticks out of the page is shifted by Word, so the frame is
        # clipped to the page instead (its text anchor edge stays where it was).
        if seg.rtl:
            right = max(4.0, min(seg.x1 + 2.0, page_w))
            frame_w = min(frame_w, right)
            left = right - frame_w
        else:
            left = max(0.0, min(seg.x0 - 1.0, page_w - 4.0))
            frame_w = min(frame_w, page_w - left)
        top = max(0.0, min(top, page_h - 1.0))

        p = self.doc.add_paragraph()
        pPr = _el("w:pPr")
        pPr.append(_el("w:framePr", {
            "w:w": _tw(frame_w), "w:h": _tw(line_h), "w:hRule": "exact",
            "w:wrap": "around", "w:vAnchor": "page", "w:hAnchor": "page",
            "w:x": _tw(left), "w:y": _tw(top),
        }))
        if seg.rtl:
            pPr.append(_el("w:bidi"))
        pPr.append(_el("w:spacing", {"w:before": 0, "w:after": 0,
                                     "w:line": _tw(line_h), "w:lineRule": "exact"}))
        p._p.insert(0, pPr)
        for r in runs:
            p._p.append(_build_run(r))

    # -- rules (lines) ---------------------------------------------------- #
    def _add_rule_frame(self, rule: RuleSpec, page_w: float, page_h: float) -> None:
        horizontal = abs(rule.y1 - rule.y0) <= abs(rule.x1 - rule.x0)
        border_sz = max(2, min(96, int(round(rule.width * 8))))
        border_attrs = {"w:val": "single", "w:sz": border_sz, "w:space": 0, "w:color": rule.color}
        pBdr = _el("w:pBdr")
        if horizontal:
            length = abs(rule.x1 - rule.x0)
            x = min(rule.x0, rule.x1)
            y = (rule.y0 + rule.y1) / 2.0 - 1.0
            frame = {"w:w": _tw(length), "w:h": _tw(1.0), "w:hRule": "exact"}
            line_h = 1.0
            pBdr.append(_el("w:bottom", border_attrs))
        else:
            length = abs(rule.y1 - rule.y0)
            x = (rule.x0 + rule.x1) / 2.0
            y = min(rule.y0, rule.y1)
            frame = {"w:w": _tw(2.0), "w:h": _tw(length), "w:hRule": "exact"}
            line_h = length
            pBdr.append(_el("w:left", border_attrs))
        frame.update({"w:wrap": "around", "w:vAnchor": "page", "w:hAnchor": "page",
                      "w:x": _tw(max(0.0, min(x, page_w))), "w:y": _tw(max(0.0, min(y, page_h)))})
        p = self.doc.add_paragraph()
        pPr = _el("w:pPr")
        pPr.append(_el("w:framePr", frame))
        pPr.append(pBdr)
        pPr.append(_el("w:spacing", {"w:before": 0, "w:after": 0,
                                     "w:line": max(20, _tw(line_h)), "w:lineRule": "exact"}))
        mark = _el("w:rPr")
        mark.append(_el("w:sz", {"w:val": 2}))
        pPr.append(mark)
        p._p.insert(0, pPr)

    # -- tables ----------------------------------------------------------- #
    @staticmethod
    def _cell_paragraph(para: ParaSpec | None):
        p = _el("w:p")
        pPr = _el("w:pPr")
        if para is not None and para.rtl:
            pPr.append(_el("w:bidi"))
        pPr.append(_el("w:spacing", {"w:before": 0, "w:after": 0, "w:line": 240, "w:lineRule": "auto"}))
        if para is not None and para.align:
            jc = para.align
            if jc == "visual_left":
                jc = "right"      # in a bidi paragraph "right" is the trailing = visual-left edge
            elif jc == "right" and para.rtl:
                jc = "left"
            pPr.append(_el("w:jc", {"w:val": jc}))
        runs = [r for r in (para.runs if para else []) if r.text]
        mark_size = max((r.size for r in runs), default=2.0)
        mark = _el("w:rPr")
        mark.append(_el("w:sz", {"w:val": max(2, int(round(mark_size * 2)))}))
        pPr.append(mark)
        p.append(pPr)
        for r in runs:
            p.append(_build_run(r))
        return p

    def _build_table(self, t: TableSpec):
        ncols, nrows = len(t.col_widths), len(t.row_heights)
        tbl = _el("w:tbl")
        tblPr = _el("w:tblPr")
        tblPr.append(_el("w:tblpPr", {
            "w:leftFromText": 0, "w:rightFromText": 0, "w:topFromText": 0, "w:bottomFromText": 0,
            "w:vertAnchor": "page", "w:horzAnchor": "page",
            "w:tblpX": _tw(t.x), "w:tblpY": _tw(t.y),
        }))
        tblPr.append(_el("w:tblOverlap", {"w:val": "overlap"}))
        tblPr.append(_el("w:tblW", {"w:w": _tw(sum(t.col_widths)), "w:type": "dxa"}))
        borders = _el("w:tblBorders")
        border_sz = max(2, min(24, int(round(t.border_pt * 8))))
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            borders.append(_el(f"w:{side}", {"w:val": "single", "w:sz": border_sz,
                                             "w:space": 0, "w:color": t.border_color}))
        tblPr.append(borders)
        tblPr.append(_el("w:tblLayout", {"w:type": "fixed"}))
        mar = _el("w:tblCellMar")
        mar.append(_el("w:top", {"w:w": 20, "w:type": "dxa"}))
        mar.append(_el("w:left", {"w:w": 70, "w:type": "dxa"}))
        mar.append(_el("w:bottom", {"w:w": 20, "w:type": "dxa"}))
        mar.append(_el("w:right", {"w:w": 70, "w:type": "dxa"}))
        tblPr.append(mar)
        tbl.append(tblPr)

        grid = _el("w:tblGrid")
        for w in t.col_widths:
            grid.append(_el("w:gridCol", {"w:w": _tw(w)}))
        tbl.append(grid)

        # occupancy grid: ("start"|"cont", cell)
        occ: list[list[tuple[str, CellSpec] | None]] = [[None] * ncols for _ in range(nrows)]
        for cell in t.cells:
            for i in range(cell.r0, min(cell.r0 + cell.rs, nrows)):
                for j in range(cell.c0, min(cell.c0 + cell.cs, ncols)):
                    occ[i][j] = ("start" if (i == cell.r0 and j == cell.c0)
                                 else "cont", cell)

        for r in range(nrows):
            tr = _el("w:tr")
            trPr = _el("w:trPr")
            trPr.append(_el("w:cantSplit"))
            trPr.append(_el("w:trHeight", {"w:val": _tw(t.row_heights[r]), "w:hRule": "atLeast"}))
            tr.append(trPr)
            c = 0
            while c < ncols:
                entry = occ[r][c]
                tc = _el("w:tc")
                tcPr = _el("w:tcPr")
                if entry is None:
                    tcPr.append(_el("w:tcW", {"w:w": _tw(t.col_widths[c]), "w:type": "dxa"}))
                    tc.append(tcPr)
                    tc.append(self._cell_paragraph(None))
                    tr.append(tc)
                    c += 1
                    continue
                kind, cell = entry
                span = max(1, min(cell.cs, ncols - cell.c0))
                width = sum(t.col_widths[cell.c0:cell.c0 + span])
                tcPr.append(_el("w:tcW", {"w:w": _tw(width), "w:type": "dxa"}))
                if span > 1:
                    tcPr.append(_el("w:gridSpan", {"w:val": span}))
                if cell.rs > 1:
                    if r == cell.r0:
                        tcPr.append(_el("w:vMerge", {"w:val": "restart"}))
                    else:
                        tcPr.append(_el("w:vMerge"))
                if cell.fill and cell.fill.upper() not in ("FFFFFF", "AUTO"):
                    tcPr.append(_el("w:shd", {"w:val": "clear", "w:color": "auto",
                                              "w:fill": cell.fill.upper()}))
                if len(cell.paras) <= 1:
                    tcPr.append(_el("w:noWrap"))
                tcPr.append(_el("w:vAlign", {"w:val": "center"}))
                tc.append(tcPr)
                if r == cell.r0 and cell.paras:
                    for para in cell.paras:
                        tc.append(self._cell_paragraph(para))
                else:
                    tc.append(self._cell_paragraph(None))
                tr.append(tc)
                c += span
            tbl.append(tr)
        return tbl

    # -- public API ------------------------------------------------------- #
    def add_page(self, page: PageModel) -> None:
        if self._pages == 0:
            section = self.doc.sections[0]
        else:
            section = self.doc.add_section(WD_SECTION.NEW_PAGE)
        self._pages += 1
        self._prepare_section(section, page.width, page.height)

        # Paragraph that carries the (small) floating pictures.
        anchor_p = self._add_tiny_paragraph()
        for idx, pic in enumerate(page.pictures):
            rid, _ = self.doc.part.get_or_add_image(io.BytesIO(pic.data))
            run = anchor_p.add_run()
            run._r.append(self._picture_drawing(rid, pic, self._pages, idx))

        for rule in page.rules:
            self._add_rule_frame(rule, page.width, page.height)

        for table in page.tables:
            self._insert_block(self._build_table(table))
            self._add_tiny_paragraph()   # keeps consecutive tables from merging

        for seg in page.segs:
            self._add_text_frame(seg, page.width, page.height)

        self._add_tiny_paragraph()       # paragraph the text frames anchor to

    def save(self, path: str) -> None:
        self.doc.core_properties.title = "Converted by " + APP_NAME
        self.doc.save(path)


# --------------------------------------------------------------------------- #
# Picture helpers
# --------------------------------------------------------------------------- #


def _encode_picture(img: Image.Image, jpeg_quality: int = 82) -> tuple[bytes, str]:
    """
    Encode a picture as small as possible: JPEG for opaque photos, palette PNG
    with transparency for handwriting / drawings.
    """
    has_alpha = False
    if img.mode == "RGBA":
        alpha = np.asarray(img)[..., 3]
        has_alpha = bool(alpha.min() < 250)

    if not has_alpha:
        rgb = img.convert("RGB")
        jbuf = io.BytesIO()
        rgb.save(jbuf, "JPEG", quality=jpeg_quality, optimize=True)
        jpg = jbuf.getvalue()
        pbuf = io.BytesIO()
        rgb.save(pbuf, "PNG", optimize=True)
        png = pbuf.getvalue()
        return (jpg, "jpeg") if len(jpg) <= len(png) else (png, "png")

    rgba = img.convert("RGBA")
    try:
        quant = rgba.quantize(colors=96, method=Image.Quantize.FASTOCTREE)
        qbuf = io.BytesIO()
        quant.save(qbuf, "PNG", optimize=True)
        data = qbuf.getvalue()
    except Exception:
        data = b""
    fbuf = io.BytesIO()
    rgba.save(fbuf, "PNG", optimize=True)
    full = fbuf.getvalue()
    if data and len(data) < len(full):
        return data, "png"
    return full, "png"


def _render_page(page: pymupdf.Page, dpi: int) -> Image.Image:
    matrix = pymupdf.Matrix(dpi / 72.0, dpi / 72.0)
    pix = page.get_pixmap(matrix=matrix, colorspace=pymupdf.csRGB, alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


# --------------------------------------------------------------------------- #
# Scans: ink mask, ruled-table detection, handwriting pictures
# --------------------------------------------------------------------------- #


def _ink_mask(gray: np.ndarray, dpi: int) -> np.ndarray:
    block = max(15, int(dpi / 10) | 1)
    return cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, block, 12
    )


def _run_centers(flags: np.ndarray, min_gap: float) -> list[float]:
    """Centres of consecutive True runs, merging runs closer than min_gap."""
    centers: list[float] = []
    start = None
    for i, v in enumerate(flags):
        if v and start is None:
            start = i
        elif not v and start is not None:
            centers.append((start + i - 1) / 2.0)
            start = None
    if start is not None:
        centers.append((start + len(flags) - 1) / 2.0)
    merged: list[float] = []
    for c in centers:
        if merged and c - merged[-1] < min_gap:
            merged[-1] = (merged[-1] + c) / 2.0
        else:
            merged.append(c)
    return merged


def detect_scan_tables(bw: np.ndarray, dpi: int) -> tuple[list[dict], np.ndarray]:
    """
    Find ruled tables in a scan. Returns ([{'xs': [...px], 'ys': [...px]}], line_mask)
    where line_mask marks the table ruling so it can be removed from OCR/handwriting.
    """
    height, width = bw.shape
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(20, int(dpi * 0.30)), 1))
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(20, int(dpi * 0.20))))
    horiz = cv2.morphologyEx(bw, cv2.MORPH_OPEN, hk)
    vert = cv2.morphologyEx(bw, cv2.MORPH_OPEN, vk)
    lines = cv2.bitwise_or(horiz, vert)
    grid = cv2.dilate(lines, np.ones((7, 7), np.uint8))
    contours, _ = cv2.findContours(grid, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    line_mask = np.zeros_like(bw)
    tables: list[dict] = []
    min_gap = max(6, int(dpi * 0.05))
    for cnt in contours:
        x, y, w, h = cv2.boundingRect(cnt)
        if w < dpi * 0.8 or h < dpi * 0.25:
            continue
        hz = horiz[y:y + h, x:x + w] > 0
        vt = vert[y:y + h, x:x + w] > 0
        ys = [y + c for c in _run_centers(hz.sum(axis=1) >= 0.30 * w, min_gap)]
        xs = [x + c for c in _run_centers(vt.sum(axis=0) >= 0.30 * h, min_gap)]
        if len(xs) < 2 or len(ys) < 2 or (len(xs) - 1) * (len(ys) - 1) < 2:
            continue
        tables.append({"xs": xs, "ys": ys})
        line_mask[y:y + h, x:x + w] = lines[y:y + h, x:x + w]
    if tables:
        line_mask = cv2.dilate(line_mask, np.ones((5, 5), np.uint8))
    return tables, line_mask


def extract_residual_pictures(
    img: Image.Image,
    bw: np.ndarray,
    line_mask: np.ndarray,
    word_boxes: list[tuple[int, int, int, int]],
    dpi: int,
    pic_dpi: int,
) -> list[PictureSpec]:
    """
    Everything that is ink but is neither recognised text nor table ruling
    (handwriting, signatures, stamps, logos) becomes a small transparent picture.
    """
    height, width = bw.shape
    resid = bw.copy()
    if line_mask is not None and line_mask.any():
        resid[line_mask > 0] = 0
    for (x0, y0, x1, y1) in word_boxes:
        resid[max(0, y0 - 3):y1 + 3, max(0, x0 - 3):x1 + 3] = 0
    margin = max(2, int(width * 0.004))
    resid[:margin, :] = 0
    resid[-margin:, :] = 0
    resid[:, :margin] = 0
    resid[:, -margin:] = 0
    resid = cv2.morphologyEx(resid, cv2.MORPH_OPEN, np.ones((2, 2), np.uint8))

    k = max(9, int(dpi * 0.06))
    merged = cv2.dilate(resid, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (k, k)))
    contours, _ = cv2.findContours(merged, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    min_ink = max(40, int(0.0015 * dpi * dpi))
    scale = 72.0 / dpi
    resample = min(1.0, pic_dpi / float(dpi))
    pictures: list[PictureSpec] = []
    for cnt in contours:
        x, y, w, h = cv2.boundingRect(cnt)
        if int((resid[y:y + h, x:x + w] > 0).sum()) < min_ink:
            continue
        pad = 4
        x0, y0 = max(0, x - pad), max(0, y - pad)
        x1, y1 = min(width, x + w + pad), min(height, y + h + pad)
        alpha = cv2.dilate(resid[y0:y1, x0:x1], np.ones((3, 3), np.uint8))
        alpha = cv2.GaussianBlur(alpha, (3, 3), 0)
        rgb = np.asarray(img.crop((x0, y0, x1, y1)).convert("RGB"))
        pil = Image.fromarray(np.dstack([rgb, alpha]).astype(np.uint8), "RGBA")
        if resample < 0.99:
            nw = max(1, int(pil.width * resample))
            nh = max(1, int(pil.height * resample))
            pil = pil.resize((nw, nh), Image.Resampling.LANCZOS)
        data, ext = _encode_picture(pil)
        pictures.append(PictureSpec(
            x=x0 * scale, y=y0 * scale,
            w=(x1 - x0) * scale, h=(y1 - y0) * scale,
            data=data, ext=ext,
        ))
    return pictures


# --------------------------------------------------------------------------- #
# OCR -> editable segments
# --------------------------------------------------------------------------- #

_OCR_FONT = "Arial"


def _ink_color(img: Image.Image, box: tuple[int, int, int, int]) -> str:
    """Median colour of the darkest pixels of a box (keeps red stamps red, grey text grey)."""
    x0, y0, x1, y1 = box
    arr = np.asarray(img.crop((max(0, x0), max(0, y0), x1, y1)).convert("RGB")).reshape(-1, 3)
    if len(arr) == 0:
        return "000000"
    lum = arr.mean(axis=1)
    dark = arr[lum <= np.percentile(lum, 12)]
    r, g, b = (int(v) for v in np.median(dark, axis=0))
    return f"{r:02X}{g:02X}{b:02X}"


def _word_width_plausible(text: str, box_w_pt: float, height_pt: float) -> bool:
    """Reject OCR words whose text is far narrower/wider than the ink box (misreads)."""
    if _contains_arabic(text):
        return True
    est = max(5.0, height_pt / 0.92)
    measured = _measure_text_pt(text, _OCR_FONT, est, False, False)
    if not measured or box_w_pt <= 0:
        return True
    return 0.45 <= measured / box_w_pt <= 1.9


def _word_acceptable(text: str, conf: float, min_conf: float) -> bool:
    if conf < 0 or conf < min_conf:
        return False
    return any(ch.isalnum() for ch in text)


def ocr_image_to_segments(
    img: Image.Image,
    lang: str,
    dpi: int,
    min_conf: float = 60.0,
    psm: int = 3,
    mask: np.ndarray | None = None,
    split_xs: list[float] | None = None,
) -> tuple[list[TextSeg], list[tuple[int, int, int, int]]]:
    """
    OCR a page image and return (segments in PDF points, pixel boxes of accepted words).

    Only words recognised with confidence >= min_conf are returned. Handwriting,
    stamps and logos normally score low, so they are left for the picture layer
    instead of being turned into gibberish. `mask` (table ruling) is painted white
    before OCR; `split_xs` are vertical table lines that must separate segments.
    """
    gray_arr = np.array(ImageOps.grayscale(img))
    if mask is not None and mask.shape == gray_arr.shape:
        gray_arr[mask > 0] = 255
    gray = ImageOps.autocontrast(Image.fromarray(gray_arr), cutoff=1)
    data = pytesseract.image_to_data(
        gray, lang=lang,
        config=f"--psm {psm} -c preserve_interword_spaces=1",
        output_type=pytesseract.Output.DICT,
    )

    lines: dict[tuple[int, int, int], list[dict]] = {}
    for i in range(len(data.get("text", []))):
        txt = (data["text"][i] or "").strip()
        if not txt:
            continue
        try:
            conf = float(data["conf"][i])
        except (ValueError, TypeError):
            conf = -1.0
        w, h = int(data["width"][i]), int(data["height"][i])
        if h < 8 or w < 3:
            continue
        key = (int(data["block_num"][i]), int(data["par_num"][i]), int(data["line_num"][i]))
        lines.setdefault(key, []).append({
            "text": txt, "conf": conf,
            "left": int(data["left"][i]), "top": int(data["top"][i]),
            "right": int(data["left"][i]) + w, "bottom": int(data["top"][i]) + h,
            "h": h,
            "ok": _word_acceptable(txt, conf, min_conf)
                  and _word_width_plausible(txt, w * 72.0 / dpi, h * 72.0 / dpi),
        })

    k = 72.0 / dpi
    splits = split_xs or []
    segs: list[TextSeg] = []
    boxes: list[tuple[int, int, int, int]] = []

    for words in lines.values():
        words.sort(key=lambda w: w["left"])
        heights = sorted(w["h"] for w in words)
        med_h = heights[len(heights) // 2]
        gap_limit = 1.6 * med_h

        groups: list[list[dict]] = []
        current: list[dict] = []
        for w in words:
            if not w["ok"]:
                if current:
                    groups.append(current)
                    current = []
                continue
            if current:
                prev_right = current[-1]["right"]
                crosses_rule = any(prev_right - 3 <= x <= w["left"] + 3 for x in splits)
                if w["left"] - prev_right > gap_limit or crosses_rule:
                    groups.append(current)
                    current = []
            current.append(w)
        if current:
            groups.append(current)

        for group in groups:
            visual_words = [w["text"] for w in group]
            rtl = _arabic_ratio(" ".join(visual_words)) > 0.5
            ordered = _rtl_word_order(visual_words) if rtl else visual_words
            text = " ".join(ordered)

            left = min(w["left"] for w in group)
            right = max(w["right"] for w in group)
            top = min(w["top"] for w in group)
            bottom = max(w["bottom"] for w in group)
            height_pt = (bottom - top) * k
            est_size = max(5.0, min(48.0, height_pt / (0.95 if rtl else 0.92)))

            seg_w = (right - left) * k
            size = est_size
            if not rtl:
                measured = _measure_text_pt(text, _OCR_FONT, est_size, False, False)
                if measured and measured > 0:
                    fitted = est_size * seg_w / measured
                    size = max(5.0, min(48.0, max(0.75 * est_size, min(2.0 * est_size, fitted))))
            size = round(size * 2) / 2.0

            seg = TextSeg(
                x0=left * k, y0=top * k, x1=right * k, y1=bottom * k,
                runs=[RunSpec(text=text, font=_OCR_FONT, size=size,
                              color=_ink_color(img, (left, top, right, bottom)))],
                rtl=rtl,
                baseline=(bottom - 0.2 * (bottom - top)) * k,
            )
            _apply_width_fit(seg)
            segs.append(seg)
            for w in group:
                boxes.append((w["left"], w["top"], w["right"], w["bottom"]))

    segs.sort(key=lambda s: (round(s.y0 / 4), s.x0))
    return segs, boxes


# --------------------------------------------------------------------------- #
# Digital PDF pages
# --------------------------------------------------------------------------- #


def _page_is_scan_like(page: pymupdf.Page) -> bool:
    """True when one picture covers nearly the whole page."""
    try:
        infos = page.get_image_info()
    except Exception:
        return False
    page_area = page.rect.width * page.rect.height
    if page_area <= 0:
        return False
    best = 0.0
    for info in infos:
        try:
            r = pymupdf.Rect(info["bbox"]) & page.rect
            best = max(best, max(r.width, 0.0) * max(r.height, 0.0))
        except Exception:
            continue
    return best / page_area >= 0.80


def _rawdict_flags() -> int:
    """Text-extraction flags; unknown glyphs become U+FFFD (not a glyph id), so damage is detectable."""
    flags = getattr(pymupdf, "TEXTFLAGS_RAWDICT", None)
    if flags is None:
        flags = (getattr(pymupdf, "TEXT_PRESERVE_LIGATURES", 1)
                 | getattr(pymupdf, "TEXT_PRESERVE_WHITESPACE", 2)
                 | getattr(pymupdf, "TEXT_MEDIABOX_CLIP", 64))
    return int(flags) & ~int(getattr(pymupdf, "TEXT_CID_FOR_UNKNOWN_UNICODE", 0))


def extract_digital_segments(page: pymupdf.Page, split_xs=()) -> list[TextSeg]:
    """
    Read real text from a digital PDF page as single-line, styled segments.

    Works per character so that a line is cut exactly where it must be: at big
    gaps, at the vertical rules of a table (`split_xs`), and wherever the text
    layer turns from healthy to damaged (damaged pieces are flagged `suspect`).
    """
    try:
        data = page.get_text("rawdict", flags=_rawdict_flags())
    except TypeError:
        data = page.get_text("rawdict")
    segs: list[TextSeg] = []
    # split_xs: iterable of (x, y_top, y_bottom) vertical rules; a rule only cuts text on its own rows.
    cuts = sorted((float(x), float(a), float(b)) for x, a, b in split_xs)

    for block in data.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            dx, dy = line.get("dir", (1.0, 0.0))
            if abs(dy) > 0.05 or dx < 0.9:
                continue  # rotated/vertical text stays in the picture layer

            # (char, bbox, origin, span, suspect)
            recs: list[tuple] = []
            for sp in line.get("spans", []):
                if sp.get("size", 0) < 2:
                    continue
                chars = sp.get("chars")
                if chars is None:
                    continue
                span_text = "".join(ch.get("c", "") for ch in chars)
                bad = _text_is_suspect(span_text)
                for ch in chars:
                    recs.append((ch.get("c", ""), ch["bbox"], ch.get("origin"), sp, bad))
            if not any(r[0].strip() for r in recs):
                continue

            groups: list[list[tuple]] = [[recs[0]]]
            last = recs[0] if recs[0][0].strip() else None   # last visible character
            for cur in recs[1:]:
                if not cur[0].strip():           # spaces never decide a cut (their boxes can be huge)
                    groups[-1].append(cur)
                    continue
                if last is None:
                    groups[-1].append(cur)
                    last = cur
                    continue
                pb, cb = last[1], cur[1]
                gap = max(cb[0] - pb[2], pb[0] - cb[2])
                limit = max(2.5 * max(last[3]["size"], cur[3]["size"]), 18.0)
                lo = min((pb[0] + pb[2]) / 2.0, (cb[0] + cb[2]) / 2.0)
                hi = max((pb[0] + pb[2]) / 2.0, (cb[0] + cb[2]) / 2.0)
                cy = (cb[1] + cb[3]) / 2.0
                crosses = any(lo < x < hi and ya - 1.0 <= cy <= yb + 1.0 for x, ya, yb in cuts)
                if gap > limit or crosses:
                    groups.append([cur])
                else:
                    groups[-1].append(cur)
                last = cur

            # A damaged span can run across several table cells, so health is judged per
            # piece: split every group where the span changes AND healthy/damaged flips.
            pieces: list[list[tuple]] = []
            for group in groups:
                start = 0
                sub: list[tuple[bool, list[tuple]]] = []
                while start < len(group):
                    end = start
                    while end < len(group) and group[end][3] is group[start][3]:
                        end += 1
                    chunk = group[start:end]
                    sub.append((_text_is_suspect("".join(r[0] for r in chunk)), chunk))
                    start = end
                cur_items: list[tuple] = []
                cur_bad: bool | None = None
                for bad_flag, chunk in sub:
                    if cur_bad is None or bad_flag == cur_bad or not "".join(r[0] for r in chunk).strip():
                        cur_items.extend(chunk)
                        cur_bad = bad_flag if cur_bad is None else cur_bad
                    else:
                        pieces.append((cur_bad, cur_items))
                        cur_items, cur_bad = list(chunk), bad_flag
                if cur_items:
                    pieces.append((bool(cur_bad), cur_items))

            for suspect, group in pieces:
                while group and not group[0][0].strip():
                    group = group[1:]
                while group and not group[-1][0].strip():
                    group = group[:-1]
                if not group:
                    continue

                group_text = "".join(r[0] for r in group)
                rtl = (not suspect) and _arabic_ratio(group_text) > 0.5
                visual_arabic = (not suspect) and (
                    bool(_ARABIC_PRES_RE.search(group_text))
                    or (rtl and _looks_visual_arabic(group_text)))

                runs: list[RunSpec] = []
                start = 0
                while start < len(group):
                    end = start
                    while end < len(group) and group[end][3] is group[start][3]:
                        end += 1
                    sp = group[start][3]
                    text = _fix_ligatures("".join(r[0] for r in group[start:end]))
                    if visual_arabic:
                        text = _logical_from_visual(text, force=True)
                    if not runs and not text.strip() and end < len(group):
                        start = end
                        continue
                    flags = int(sp.get("flags", 0))
                    font_raw = sp.get("font", "")
                    low = font_raw.lower()
                    runs.append(RunSpec(
                        text=text,
                        font=_map_font(font_raw, arabic=_contains_arabic(text)),
                        size=max(2.0, round(float(sp["size"]) * 2) / 2.0),
                        bold=bool(flags & 16) or "bold" in low,
                        italic=bool(flags & 2) or "italic" in low or "oblique" in low,
                        color=f"{int(sp.get('color', 0)) & 0xFFFFFF:06X}",
                    ))
                    start = end
                if not runs:
                    continue
                runs[0].text = runs[0].text.lstrip()
                runs[-1].text = runs[-1].text.rstrip()
                runs = [r for r in runs if r.text]
                if not runs:
                    continue
                if visual_arabic:
                    runs.reverse()

                x0 = min(r[1][0] for r in group)
                y0 = min(r[1][1] for r in group)
                x1 = max(r[1][2] for r in group)
                y1 = max(r[1][3] for r in group)
                origin = group[0][2] or (x0, y1)
                seg = TextSeg(x0=x0, y0=y0, x1=x1, y1=y1, runs=runs, rtl=rtl,
                              baseline=float(origin[1]), suspect=suspect)
                if not suspect:
                    _apply_width_fit(seg)
                segs.append(seg)

    segs = _merge_suspect_segments(segs, cuts)
    segs.sort(key=lambda s: (round(s.y0 / 4), s.x0))
    return segs


def _merge_suspect_segments(segs: list[TextSeg], cuts: list[tuple]) -> list[TextSeg]:
    """
    A damaged line is often delivered in several fragments (zero-width junk glyphs
    break MuPDF's lines). Re-join fragments on the same line so OCR sees the whole
    sentence, but never across a table rule.
    """
    good = [s for s in segs if not s.suspect]
    bad = sorted((s for s in segs if s.suspect), key=lambda s: (round((s.y0 + s.y1) / 8.0), s.x0))
    merged: list[TextSeg] = []
    for s in bad:
        prev = merged[-1] if merged else None
        if prev is not None:
            h = max(min(prev.y1 - prev.y0, s.y1 - s.y0), 1.0)
            same_line = abs((prev.y0 + prev.y1) / 2 - (s.y0 + s.y1) / 2) < 0.5 * h
            size = max(r.size for r in prev.runs + s.runs)
            gap = s.x0 - prev.x1
            cy = (s.y0 + s.y1) / 2.0
            cut = any(prev.x1 - 0.5 <= x <= s.x0 + 0.5 and ya - 1.0 <= cy <= yb + 1.0 for x, ya, yb in cuts)
            if same_line and -2.0 <= gap < max(1.5 * size, 8.0) and not cut:
                prev.runs.extend(s.runs)
                prev.x0, prev.x1 = min(prev.x0, s.x0), max(prev.x1, s.x1)
                prev.y0, prev.y1 = min(prev.y0, s.y0), max(prev.y1, s.y1)
                continue
        merged.append(s)
    return good + merged


# --------------------------------------------------------------------------- #
# Damaged text layers (broken font -> Unicode maps)
# --------------------------------------------------------------------------- #

_REPAIR_DPI = 450
_BIDI_MARKS_RE = re.compile("[\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]")


def _render_clip(page: pymupdf.Page, rect, dpi: int) -> Image.Image:
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=rect,
                          colorspace=pymupdf.csRGB, alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def _line_image_for_ocr(img: Image.Image, pad_px: int) -> Image.Image:
    """Dark text on a light background, whatever the original colours were (white-on-navy headers)."""
    gray = ImageOps.grayscale(img)
    arr = np.asarray(gray)
    if arr.size == 0:
        return img
    border = np.concatenate([arr[0, :], arr[-1, :], arr[:, 0], arr[:, -1]])
    if float(np.median(border)) < 128:
        gray = ImageOps.invert(gray)
    gray = ImageOps.autocontrast(gray, cutoff=1)
    gray = ImageOps.expand(gray, border=pad_px, fill=255)
    return gray.convert("RGB")


def _reocr_segment(
    page: pymupdf.Page, seg: TextSeg, neighbours: list[TextSeg], lang: str,
) -> list[TextSeg] | None:
    """
    Re-read one damaged line from its pixels. The position of the line is known
    from the PDF, so only the text is taken from OCR; font, size, colour and
    placement are kept from the original.
    """
    clip = pymupdf.Rect(seg.x0 - 0.5, seg.y0 - 1.0, seg.x1 + 0.5, seg.y1 + 1.0) & page.rect
    if clip.width < 2 or clip.height < 2:
        return None
    img = _render_clip(page, clip, _REPAIR_DPI)
    k = _REPAIR_DPI / 72.0

    # Blank out neighbouring healthy text that touches the crop (e.g. the value next to a label).
    arr = np.asarray(img).copy()
    bg = np.median(np.concatenate([arr[0, :], arr[-1, :], arr[:, 0], arr[:, -1]]), axis=0)
    for o in neighbours:
        if o is seg or o.suspect:
            continue
        if not (clip.y0 <= (o.y0 + o.y1) / 2.0 <= clip.y1):
            continue
        ox0, ox1 = max(o.x0, clip.x0), min(o.x1, clip.x1)
        if ox1 > ox0:
            arr[:, int((ox0 - clip.x0) * k):int(np.ceil((ox1 - clip.x0) * k))] = bg
    prepared = _line_image_for_ocr(Image.fromarray(arr.astype(np.uint8), "RGB"), 20)

    config = "--psm 7"
    data = pytesseract.image_to_data(prepared, lang=lang, config=config,
                                     output_type=pytesseract.Output.DICT)
    found: list[tuple[int, str, float]] = []
    eng_ok = "eng" in lang.split("+")
    for i, raw in enumerate(data.get("text", [])):
        word = _BIDI_MARKS_RE.sub("", str(raw)).strip()
        try:
            conf = float(data["conf"][i])
        except (TypeError, ValueError):
            conf = -1.0
        if not word or conf < 0:
            continue
        # Latin words inside Arabic lines are often misread by the mixed model:
        # read them again with the English model alone and keep the better result.
        if eng_ok and not _contains_arabic(word) and any(ch.isalpha() for ch in word):
            try:
                l, t = int(data["left"][i]), int(data["top"][i])
                w, h = int(data["width"][i]), int(data["height"][i])
                m = 8
                crop = prepared.crop((max(0, l - m), max(0, t - m), l + w + m, t + h + m))
                crop = ImageOps.expand(crop, border=10, fill=(255, 255, 255))
                d2 = pytesseract.image_to_data(crop, lang="eng", config="--psm 8",
                                               output_type=pytesseract.Output.DICT)
                best = max(((float(c), str(tx).strip()) for c, tx in zip(d2["conf"], d2["text"])
                            if str(tx).strip() and float(c) >= 0), default=None)
                if best and best[0] >= conf:
                    word, conf = best[1], best[0]
            except Exception:
                pass
        found.append((int(data["left"][i]), word, conf))
    if not found or not any(ch.isalnum() for _, w, _ in found for ch in w):
        return None
    if sum(c for _, _, c in found) / len(found) < 50.0:
        return None
    found.sort(key=lambda t: t[0])                 # visual left -> right
    visual = [w for _, w, _ in found]
    text = " ".join(_rtl_word_order(visual) if _arabic_ratio(" ".join(visual)) > 0.5 else visual)

    base = max(seg.runs, key=lambda r: len(r.text))
    font = base.font
    if _contains_arabic(text) and font not in _ARABIC_CAPABLE:
        font = "Arial"
    new = TextSeg(
        x0=seg.x0, x1=seg.x1, y0=seg.y0, y1=seg.y1,
        runs=[RunSpec(text=text, font=font, size=base.size, bold=base.bold,
                      italic=base.italic, color=base.color)],
        rtl=_arabic_ratio(text) > 0.5, baseline=seg.baseline,
    )
    _apply_width_fit(new)
    return [new]


def repair_suspect_segments(
    page: pymupdf.Page, segs: list[TextSeg], lang: str | None, mode: str = "auto",
) -> tuple[list[TextSeg], list[tuple], list, str]:
    """
    Replace damaged text with OCR text where that can be trusted. Everything else
    is kept as pixels (exact look) instead of being turned into gibberish.
    Returns (segments, rects to strip from the page render, rects to keep as pictures, note).
    """
    ara_ok = bool(lang) and "ara" in lang.split("+")
    use_ocr = bool(lang) and mode != "picture"
    result: list[TextSeg] = []
    strip_rects: list[tuple] = []
    picture_rects: list = []
    fixed = pictured = 0
    missing_ara = False
    for seg in segs:
        if not seg.suspect:
            result.append(seg)
            continue
        raw = "".join(r.text for r in seg.runs)
        new_segs = None
        if use_ocr and not ara_ok:
            missing_ara = True            # English-only OCR would turn Arabic into Latin gibberish
        elif use_ocr:
            try:
                new_segs = _reocr_segment(page, seg, segs, lang)
            except Exception as exc:
                logger.warning("Re-reading damaged text failed on page %s: %s", page.number + 1, exc)
            if new_segs:
                text = "".join(r.text for s2 in new_segs for r in s2.runs)
                had_arabic = sum(1 for c in raw if _ARABIC_RE.match(c)) >= 2
                if had_arabic and _arabic_ratio(text) == 0.0:
                    new_segs = None       # the OCR language did not understand the line
        if new_segs:
            result.extend(new_segs)
            strip_rects.append((seg.x0, seg.y0, seg.x1, seg.y1))
            fixed += 1
        else:
            picture_rects.append(pymupdf.Rect(seg.x0 - 0.5, seg.y0 - 0.5, seg.x1 + 0.5, seg.y1 + 0.5))
            pictured += 1
    note = ""
    if fixed or pictured:
        note = (f"damaged text layer: {fixed} line(s) re-read with OCR, "
                f"{pictured} kept as picture (exact look)")
        if missing_ara:
            note += (" - Arabic OCR data (ara.traineddata) was not found, so damaged Arabic lines "
                     "stay pictures; add ara.traineddata to the tessdata folder to make them editable")
    result.sort(key=lambda s: (round(s.y0 / 4), s.x0))
    return result, strip_rects, picture_rects, note


def find_digital_tables(page: pymupdf.Page) -> list[tuple[tuple, list[tuple]]]:
    """Return [(table_bbox, [cell_rect, ...]), ...] for ruled tables on a digital page."""
    result: list[tuple[tuple, list[tuple]]] = []
    try:
        found = page.find_tables()
    except Exception as exc:
        logger.debug("find_tables failed on page %s: %s", page.number + 1, exc)
        return result
    for table in getattr(found, "tables", []) or []:
        try:
            if table.row_count < 2 or table.col_count < 2:
                continue
            cells = [tuple(float(v) for v in c) for c in table.cells if c]
            if len(cells) < 2:
                continue
            result.append((tuple(float(v) for v in table.bbox), cells))
        except Exception:
            continue
    return result


def _color_hex(color, default: str = "000000") -> str:
    if not color:
        return default
    try:
        r, g, b = (int(round(max(0.0, min(1.0, float(v))) * 255)) for v in list(color)[:3])
        return f"{r:02X}{g:02X}{b:02X}"
    except Exception:
        return default


def _merge_rects(rects: list, grow: float = 4.0) -> list:
    """Merge overlapping / nearly touching rectangles into clusters."""
    rects = [pymupdf.Rect(r) for r in rects]
    if len(rects) > 500:
        union = pymupdf.Rect(rects[0])
        for r in rects[1:]:
            union.include_rect(r)
        return [union]
    out: list = []
    while rects:
        cur = rects.pop()
        changed = True
        while changed:
            changed = False
            grown = pymupdf.Rect(cur.x0 - grow, cur.y0 - grow, cur.x1 + grow, cur.y1 + grow)
            for other in rects[:]:
                if grown.intersects(other):
                    cur.include_rect(other)
                    rects.remove(other)
                    changed = True
                    grown = pymupdf.Rect(cur.x0 - grow, cur.y0 - grow, cur.x1 + grow, cur.y1 + grow)
        out.append(cur)
    return out


def _safe_drawings(page: pymupdf.Page) -> list:
    try:
        return page.get_drawings()
    except Exception:
        return []


def _inside_box(r, box, tol: float = 2.0) -> bool:
    x0, y0, x1, y1 = box
    return r.x0 >= x0 - tol and r.x1 <= x1 + tol and r.y0 >= y0 - tol and r.y1 <= y1 + tol


def table_fills(drawings: list, bbox: tuple) -> list[tuple[tuple, str]]:
    """Background rectangles (paint order) lying inside a table -> cell shading."""
    fills: list[tuple[tuple, str]] = []
    for d in drawings:
        r, fill = d.get("rect"), d.get("fill")
        if r is None or not fill or not _inside_box(r, bbox):
            continue
        if r.width < 3 or r.height < 3:
            continue
        fills.append(((r.x0, r.y0, r.x1, r.y1), _color_hex(fill, "FFFFFF")))
    return fills


def table_border_style(drawings: list, bbox: tuple) -> tuple[str, float]:
    """Most common stroke colour / typical stroke width of the lines drawn inside a table."""
    colours: dict[str, int] = {}
    widths: list[float] = []
    for d in drawings:
        r, colour = d.get("rect"), d.get("color")
        if r is None or not colour or not _inside_box(r, bbox):
            continue
        hexcol = _color_hex(colour)
        colours[hexcol] = colours.get(hexcol, 0) + 1
        widths.append(float(d.get("width") or 0.5))
    if not colours:
        return "000000", 0.5
    widths.sort()
    return max(colours, key=colours.get), max(0.25, min(2.0, widths[len(widths) // 2]))


def collect_digital_graphics(page: pymupdf.Page, table_bboxes: list[tuple],
                             drawings: list | None = None) -> tuple[list[RuleSpec], list]:
    """
    Split page graphics into straight rules (kept as native Word borders) and
    everything else (logos, drawings, photos) which becomes small pictures.
    Graphics inside tables are skipped: the Word table draws its own borders.
    """
    rules: list[RuleSpec] = []
    rects: list = []

    def inside_table(r) -> bool:
        for (x0, y0, x1, y1) in table_bboxes:
            if r.x0 >= x0 - 2 and r.x1 <= x1 + 2 and r.y0 >= y0 - 2 and r.y1 <= y1 + 2:
                return True
        return False

    if drawings is None:
        drawings = _safe_drawings(page)

    for d in drawings:
        r = d.get("rect")
        if r is None or inside_table(r):
            continue
        items = d.get("items", [])
        fill, color = d.get("fill"), d.get("color")
        width = float(d.get("width") or 0.5)

        if len(items) == 1 and items[0][0] == "l":
            p1, p2 = items[0][1], items[0][2]
            length = max(abs(p2.x - p1.x), abs(p2.y - p1.y))
            if length >= 6 and (abs(p2.y - p1.y) < 1.0 or abs(p2.x - p1.x) < 1.0):
                rules.append(RuleSpec(p1.x, p1.y, p2.x, p2.y, max(0.25, width), _color_hex(color)))
                continue
        elif (len(items) == 1 and items[0][0] == "re" and fill
              and (r.width < 1.6 or r.height < 1.6) and max(r.width, r.height) >= 6):
            if r.width >= r.height:
                y = (r.y0 + r.y1) / 2.0
                rules.append(RuleSpec(r.x0, y, r.x1, y, max(0.25, r.height), _color_hex(fill)))
            else:
                x = (r.x0 + r.x1) / 2.0
                rules.append(RuleSpec(x, r.y0, x, r.y1, max(0.25, r.width), _color_hex(fill)))
            continue

        if r.width < 1 and r.height < 1:
            continue
        white_fill = fill is not None and all(float(v) > 0.98 for v in list(fill)[:3])
        visible_fill = fill is not None and not white_fill
        if color is None and not visible_fill:
            continue
        rects.append(pymupdf.Rect(r))

    try:
        for info in page.get_image_info():
            ir = pymupdf.Rect(info["bbox"])
            if ir.width >= 2 and ir.height >= 2 and not inside_table(ir):
                rects.append(ir)
    except Exception:
        pass
    return rules, rects


def render_cluster_pictures(page: pymupdf.Page, rects: list, pic_dpi: int) -> list[PictureSpec]:
    """Render each graphics cluster to a small picture (transparent where nothing is drawn)."""
    pictures: list[PictureSpec] = []
    zoom = pic_dpi / 72.0
    page_rect = page.rect
    for r in rects:
        clip = pymupdf.Rect(max(r.x0, page_rect.x0), max(r.y0, page_rect.y0),
                            min(r.x1, page_rect.x1), min(r.y1, page_rect.y1))
        if clip.width < 2 or clip.height < 2:
            continue
        try:
            pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=True)
            img = Image.frombytes("RGBA", (pix.width, pix.height), pix.samples)
        except Exception as exc:
            logger.warning("Could not render picture on page %s: %s", page.number + 1, exc)
            continue
        if np.asarray(img)[..., 3].max() == 0:
            continue
        data, ext = _encode_picture(img)
        pictures.append(PictureSpec(clip.x0, clip.y0, clip.width, clip.height, data, ext))
    return pictures


def _strip_text_from_page(page: pymupdf.Page, boxes: list[tuple]) -> bool:
    """
    Remove the vector text we re-create as Word text, so it does not also appear
    inside pictures. Lines, fills, images and vector handwriting are left intact.
    """
    try:
        for (x0, y0, x1, y1) in boxes:
            h = y1 - y0
            rect = pymupdf.Rect(x0 + 0.3, y0 + h * 0.12, x1 - 0.3, y1 - h * 0.12)
            if rect.is_empty:
                continue
            try:
                page.add_redact_annot(rect, fill=False, cross_out=False)
            except TypeError:
                page.add_redact_annot(rect)
        try:
            page.apply_redactions(
                images=pymupdf.PDF_REDACT_IMAGE_NONE,
                graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
            )
        except (TypeError, AttributeError):
            try:
                page.apply_redactions(images=0)
            except TypeError:
                page.apply_redactions()
        return True
    except Exception as exc:
        logger.warning("Text removal failed on page %s: %s", page.number + 1, exc)
        return False


def build_digital_page(page: pymupdf.Page, config: ConversionConfig, get_ocr_lang=None) -> PageModel:
    """
    get_ocr_lang: optional callable returning the Tesseract language (or None). It is
    only called when the page's text layer is damaged and needs to be re-read.
    """
    rect = page.rect
    raw_tables = find_digital_tables(page)
    split_xs = sorted({(round(x, 1), round(c[1], 1), round(c[3], 1))
                       for _, cells in raw_tables for c in cells for x in (c[0], c[2])})
    segs = extract_digital_segments(page, split_xs)
    notes: list[str] = []
    extra_rects: list = []
    strip_boxes: list[tuple] = []

    bad = [s for s in segs if s.suspect]
    if bad:
        total_chars = sum(len(r.text) for s in segs for r in s.runs) or 1
        bad_chars = sum(len(r.text) for s in bad for r in s.runs)
        lang = get_ocr_lang() if (get_ocr_lang and config.damaged_text != "picture") else None
        ara_ok = bool(lang) and "ara" in lang.split("+")
        if bad_chars / total_chars >= 0.6 and (ara_ok or not lang):
            # The text layer is mostly unusable: treat the page like a scan.
            model = build_scan_page(page, config, lang)
            model.notes.append("text layer unreadable - page rebuilt from pixels/OCR")
            return model
        segs, strip_boxes, extra_rects, note = repair_suspect_segments(
            page, segs, lang, config.damaged_text)
        if note:
            notes.append(note)

    free = set(range(len(segs)))
    drawings = _safe_drawings(page)

    tables: list[TableSpec] = []
    kept_bboxes: list[tuple] = []
    for bbox, cells in raw_tables:
        fills = table_fills(drawings, bbox)
        spec, used = make_table_spec(cells, segs, free, fills)
        if spec is not None:
            spec.border_color, spec.border_pt = table_border_style(drawings, bbox)
            tables.append(spec)
            kept_bboxes.append(bbox)
            free -= used

    rules, rects = collect_digital_graphics(page, kept_bboxes, drawings)
    strip_boxes += [(s.x0, s.y0, s.x1, s.y1) for s in segs]
    if strip_boxes:
        _strip_text_from_page(page, strip_boxes)
    pictures = render_cluster_pictures(page, _merge_rects(rects), min(config.dpi, 150)) if rects else []
    # Damaged lines kept as pixels: one small picture per line, in FRONT so that
    # table cell shading cannot hide them.
    for pic in render_cluster_pictures(page, extra_rects, max(200, min(config.dpi, 300))):
        pic.front = True
        pictures.append(pic)

    return PageModel(
        width=rect.width, height=rect.height,
        segs=[segs[i] for i in sorted(free)],
        tables=tables, pictures=pictures, rules=rules, notes=notes,
    )


# --------------------------------------------------------------------------- #
# Scanned pages
# --------------------------------------------------------------------------- #


def build_scan_page(page: pymupdf.Page, config: ConversionConfig, ocr_lang: str | None) -> PageModel:
    rect = page.rect
    dpi = config.dpi
    img = _render_page(page, dpi)

    if not ocr_lang or cv2 is None:
        # Cannot separate text from handwriting: keep the page as one compact picture.
        data, ext = _encode_picture(img, jpeg_quality=80)
        return PageModel(width=rect.width, height=rect.height,
                         pictures=[PictureSpec(0, 0, rect.width, rect.height, data, ext)])

    gray = np.asarray(ImageOps.grayscale(img))
    bw = _ink_mask(gray, dpi)
    tables_px, line_mask = detect_scan_tables(bw, dpi)
    split_xs = [x for t in tables_px for x in t["xs"]]

    segs, boxes = ocr_image_to_segments(
        img, ocr_lang, dpi, min_conf=config.min_conf,
        mask=line_mask if tables_px else None, split_xs=split_xs,
    )

    k = 72.0 / dpi
    free = set(range(len(segs)))
    tables: list[TableSpec] = []
    for t in tables_px:
        xs, ys = t["xs"], t["ys"]
        cells = [(xs[c] * k, ys[r] * k, xs[c + 1] * k, ys[r + 1] * k)
                 for r in range(len(ys) - 1) for c in range(len(xs) - 1)]
        spec, used = make_table_spec(cells, segs, free)
        if spec is not None:
            tables.append(spec)
            free -= used

    pictures = extract_residual_pictures(img, bw, line_mask, boxes, dpi, min(dpi, 200))
    return PageModel(
        width=rect.width, height=rect.height,
        segs=[segs[i] for i in sorted(free)],
        tables=tables, pictures=pictures,
    )


# --------------------------------------------------------------------------- #
# Smart Rebuild pipeline
# --------------------------------------------------------------------------- #


def convert_smart_rebuild(
    config: ConversionConfig,
    page_indices: list[int],
    force: str | None = None,
    status_cb=None,
) -> None:
    """force: None (decide per page) | "digital" | "scan"."""

    def say(msg: str) -> None:
        if status_cb:
            status_cb(msg)

    active_lang: str | None = None
    ocr_checked = False

    def ensure_ocr() -> str | None:
        nonlocal active_lang, ocr_checked
        if ocr_checked:
            return active_lang
        ocr_checked = True
        tess_exe, tessdata_dir = configure_tesseract()
        if not tess_exe:
            say("Tesseract not found: scanned pages and damaged text will be kept as compact pictures (no editable text).")
            return None
        available = get_available_languages(tess_exe, tessdata_dir)
        active_lang = resolve_ocr_lang(config.ocr_lang, available)
        if active_lang != config.ocr_lang:
            say(f"Notice: using OCR language '{active_lang}' (requested '{config.ocr_lang}' not fully available). "
                f"Installed: {', '.join(available)}")
        if cv2 is None:
            say("OpenCV not available: table detection for scans is disabled.")
        return active_lang

    doc = pymupdf.open(config.pdf_path)
    builder = LayoutDocBuilder()
    try:
        total = len(page_indices)
        for step, idx in enumerate(page_indices, start=1):
            page = doc[idx]
            num = idx + 1

            if force == "digital":
                kind = "digital"
            elif force == "scan":
                kind = "scan"
            elif page.rotation != 0 or _page_is_scan_like(page):
                kind = "scan"
            else:
                has_text = any(
                    b.get("type") == 0 and any(
                        sp.get("text", "").strip()
                        for ln in b.get("lines", []) for sp in ln.get("spans", [])
                    )
                    for b in page.get_text("dict").get("blocks", [])
                )
                kind = "digital" if has_text else "scan"
            if kind == "digital" and page.rotation != 0:
                kind = "scan"  # rotated pages: coordinates are safer to take from pixels

            if kind == "digital":
                say(f"Page {num} ({step}/{total}): digital text, tables and graphics...")
                model = build_digital_page(page, config, ensure_ocr)
            else:
                lang = ensure_ocr()
                say(f"Page {num} ({step}/{total}): scan - OCR, tables and handwriting"
                    f"{' [' + lang + ']' if lang else ''}...")
                model = build_scan_page(page, config, lang)

            builder.add_page(model)
            for note in model.notes:
                say(f"Page {num}: {note}")
            pic_kb = sum(len(p.data) for p in model.pictures) // 1024
            say(f"Page {num}: {len(model.tables)} table(s), {len(model.segs)} text block(s), "
                f"{len(model.rules)} line(s), {len(model.pictures)} picture(s) ({pic_kb} KB)")
    finally:
        doc.close()

    builder.save(config.output_docx)


# --------------------------------------------------------------------------- #
# Legacy engines ("Editable Flow" and "OCR Text Only")
# --------------------------------------------------------------------------- #


def page_has_digital_content(page: pymupdf.Page, min_chars: int = 5) -> bool:
    """Return True if the page has selectable text, form widgets, or native tables."""
    text = re.sub(r"\s+", " ", page.get_text("text") or "").strip()
    if len(text) >= min_chars:
        return True
    try:
        if list(page.widgets() or []):
            return True
    except Exception:
        pass
    try:
        tables = page.find_tables()
        if tables and len(tables.tables) > 0:
            return True
    except Exception:
        pass
    return False


def set_rtl_paragraph(paragraph) -> None:
    """Enable bidirectional / RTL support on a Word paragraph."""
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        pPr.append(OxmlElement("w:bidi"))


def style_run(run, font_name: str = "Calibri", font_size: int = 11, bold: bool = False) -> None:
    """Apply consistent Latin and complex-script font attributes to a run."""
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.bold = bold
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def _configure_page_margins(doc: Document, margin_in: float = 0.65) -> None:
    """Set balanced page margins so tables and forms have clean breathing room."""
    for section in doc.sections:
        section.top_margin = Inches(margin_in)
        section.bottom_margin = Inches(margin_in)
        section.left_margin = Inches(margin_in)
        section.right_margin = Inches(margin_in)


def _fallback_pymupdf_page_to_docx(page: pymupdf.Page, word_doc: Document) -> None:
    """Extract tables, form fields, and text blocks cleanly using PyMuPDF when pdf2docx misses content."""
    extracted_any = False

    try:
        found_tables = page.find_tables()
        for tbl in found_tables.tables:
            rows = tbl.extract()
            if not rows:
                continue
            max_cols = max(len(r) for r in rows)
            if max_cols == 0:
                continue
            word_tbl = word_doc.add_table(rows=0, cols=max_cols)
            word_tbl.style = "Table Grid"
            for r in rows:
                cells = word_tbl.add_row().cells
                for c_idx in range(max_cols):
                    val = (r[c_idx] or "").strip() if c_idx < len(r) else ""
                    val = re.sub(r"\s*\n\s*", "\n", val)
                    p = cells[c_idx].paragraphs[0]
                    if _contains_arabic(val):
                        set_rtl_paragraph(p)
                    run = p.add_run(val)
                    style_run(run, font_name="Calibri", font_size=10)
                    if val:
                        extracted_any = True
            word_doc.add_paragraph()
    except Exception as exc:
        logger.debug("Native table extraction skipped/failed on page %s: %s", page.number + 1, exc)

    try:
        widgets = list(page.widgets() or [])
        field_lines: list[str] = []
        for w in widgets:
            label = (getattr(w, "field_label", None) or getattr(w, "field_name", None) or "").strip()
            val = str(getattr(w, "field_value", "") or "").strip()
            if val:
                line = f"{label}: {val}" if label else val
                if line not in field_lines:
                    field_lines.append(line)
        if field_lines:
            extracted_any = True
            for line in field_lines:
                p = word_doc.add_paragraph()
                if _contains_arabic(line):
                    set_rtl_paragraph(p)
                run = p.add_run(line)
                style_run(run, font_name="Calibri", font_size=10.5)
    except Exception as exc:
        logger.debug("Widget extraction skipped/failed on page %s: %s", page.number + 1, exc)

    blocks = page.get_text("blocks") or []
    text_blocks = [b for b in blocks if len(b) >= 7 and b[6] == 0]
    text_blocks.sort(key=lambda b: (round(b[1], 1), round(b[0], 1)))

    for b in text_blocks:
        raw_block = b[4] or ""
        cleaned_lines = [line.strip() for line in raw_block.splitlines() if line.strip()]
        if not cleaned_lines:
            continue
        clean = "\n".join(cleaned_lines)
        extracted_any = True
        p = word_doc.add_paragraph()
        if _contains_arabic(clean):
            set_rtl_paragraph(p)
        run = p.add_run(clean)
        style_run(run, font_name="Calibri", font_size=11)

    if not extracted_any:
        p = word_doc.add_paragraph()
        run = p.add_run(f"[Page {page.number + 1}: No selectable digital text detected]")
        style_run(run, font_name="Calibri", font_size=10)


def _docx_content_length(docx_path: str) -> int:
    """Measure non-whitespace character count across paragraphs and table cells."""
    doc = Document(docx_path)
    para_chars = sum(len("".join(p.text.split())) for p in doc.paragraphs)
    table_chars = sum(
        len("".join(cell.text.split()))
        for tbl in doc.tables
        for row in tbl.rows
        for cell in row.cells
    )
    return para_chars + table_chars


def _build_pymupdf_fallback_docx(pdf_path: str, target_indices: list[int], output_docx: str) -> None:
    """Create a DOCX file using PyMuPDF structured extraction for the requested pages."""
    doc = pymupdf.open(pdf_path)
    try:
        fallback_doc = Document()
        _configure_page_margins(fallback_doc)
        for i, p_idx in enumerate(target_indices):
            if i > 0:
                fallback_doc.add_page_break()
            _fallback_pymupdf_page_to_docx(doc[p_idx], fallback_doc)
        fallback_doc.save(output_docx)
    finally:
        doc.close()


def convert_digital_pdf_to_docx(
    pdf_path: str,
    output_docx: str,
    page_indices: list[int] | None = None,
    status_cb=None,
) -> None:
    """Convert a digital PDF to DOCX via pdf2docx, falling back to PyMuPDF structured extraction."""
    doc = pymupdf.open(pdf_path)
    try:
        total_pages = len(doc)
        if total_pages == 0:
            raise ValueError("The PDF file contains no pages.")
        target_indices = page_indices if page_indices is not None else list(range(total_pages))
    finally:
        doc.close()

    if target_indices == list(range(total_pages)):
        cv = Converter(pdf_path)
        try:
            cv.convert(output_docx, start=0, end=None)
        finally:
            cv.close()

        if _docx_content_length(output_docx) >= 15:
            return

        if status_cb:
            status_cb("pdf2docx output was sparse -> extracting structured text & tables via PyMuPDF...")
        _build_pymupdf_fallback_docx(pdf_path, target_indices, output_docx)
        return

    merged = Document()
    with tempfile.TemporaryDirectory() as tmp_dir:
        for i, page_idx in enumerate(target_indices):
            part_path = os.path.join(tmp_dir, f"part_{page_idx + 1}.docx")
            cv = Converter(pdf_path)
            try:
                cv.convert(part_path, start=page_idx, end=page_idx + 1)
            finally:
                cv.close()

            part_doc = Document(part_path)
            if i > 0:
                merged.add_page_break()
            for element in part_doc.element.body:
                tag = element.tag.split("}")[-1]
                if tag != "sectPr":
                    merged.element.body.append(element)

    merged.save(output_docx)

    if _docx_content_length(output_docx) < 15:
        if status_cb:
            status_cb("Subset layout output was sparse -> extracting structured text & tables via PyMuPDF...")
        _build_pymupdf_fallback_docx(pdf_path, target_indices, output_docx)


def preprocess_scan_image(image_path: str) -> Image.Image:
    """Clean scanned page image before OCR without destroying thin characters."""
    with Image.open(image_path) as raw:
        img = ImageOps.grayscale(raw)
        w, h = img.size
        if max(w, h) < 1800:
            img = img.resize((int(w * 1.25), int(h * 1.25)), Image.Resampling.LANCZOS)
        img = ImageOps.autocontrast(img, cutoff=1)
        img = img.filter(ImageFilter.SHARPEN)
        return img.copy()


def _extract_ocr_rows(image: Image.Image, lang: str) -> list[list[str]]:
    """
    Use Tesseract TSV output to group words into horizontal lines and detect
    multi-column rows (useful for forms and tables) when separated by wide gaps.
    """
    tsv = pytesseract.image_to_data(
        image, lang=lang, config="--psm 6", output_type=pytesseract.Output.DICT,
    )
    words: list[dict] = []
    for i in range(len(tsv.get("text", []))):
        txt = (tsv["text"][i] or "").strip()
        if not txt:
            continue
        try:
            conf = float(tsv["conf"][i])
        except (ValueError, TypeError):
            conf = -1.0
        if conf < 0:
            continue
        words.append({
            "text": txt, "left": int(tsv["left"][i]), "top": int(tsv["top"][i]),
            "width": int(tsv["width"][i]), "height": int(tsv["height"][i]),
        })

    if not words:
        raw_text = pytesseract.image_to_string(image, lang=lang, config="--psm 6")
        return [[line.strip()] for line in raw_text.splitlines() if line.strip()]

    words.sort(key=lambda w: (w["top"] + w["height"] / 2.0, w["left"]))
    lines: list[list[dict]] = []
    for w in words:
        cy = w["top"] + w["height"] / 2.0
        placed = False
        for line_group in lines:
            ref = line_group[0]
            ref_cy = ref["top"] + ref["height"] / 2.0
            tol = max(12.0, 0.6 * min(w["height"], ref["height"]))
            if abs(cy - ref_cy) <= tol:
                line_group.append(w)
                placed = True
                break
        if not placed:
            lines.append([w])

    rows_out: list[list[str]] = []
    for line_group in lines:
        line_group.sort(key=lambda w: w["left"])
        cells: list[str] = []
        current_tokens: list[str] = [line_group[0]["text"]]
        prev_right = line_group[0]["left"] + line_group[0]["width"]
        avg_h = sum(w["height"] for w in line_group) / len(line_group)
        col_gap_threshold = max(45.0, avg_h * 2.2)

        for w in line_group[1:]:
            gap = w["left"] - prev_right
            if gap > col_gap_threshold:
                cells.append(" ".join(current_tokens).strip())
                current_tokens = [w["text"]]
            else:
                current_tokens.append(w["text"])
            prev_right = max(prev_right, w["left"] + w["width"])

        if current_tokens:
            cells.append(" ".join(current_tokens).strip())

        non_empty = [c for c in cells if c]
        if non_empty:
            rows_out.append(non_empty)

    return rows_out


def convert_scanned_pdf_to_docx(
    pdf_path: str,
    output_docx: str,
    requested_lang: str = "ara+eng",
    dpi: int = 300,
    page_indices: list[int] | None = None,
    status_cb=None,
) -> None:
    """Render scanned PDF pages to images, run OCR, and write clean DOCX structure (text only)."""
    tess_exe, tessdata_dir = configure_tesseract()
    if not tess_exe:
        raise RuntimeError(
            "tesseract.exe was not found. Bundle the 'tesseract' folder or install Tesseract OCR."
        )

    available_langs = get_available_languages(tess_exe, tessdata_dir)
    active_lang = resolve_ocr_lang(requested_lang, available_langs)
    if active_lang != requested_lang and status_cb:
        status_cb(
            f"Notice: using language '{active_lang}' (requested '{requested_lang}' not fully available)."
        )

    doc = pymupdf.open(pdf_path)
    word_doc = Document()
    _configure_page_margins(word_doc)

    try:
        total_pages = len(doc)
        if total_pages == 0:
            raise ValueError("The PDF file contains no pages.")
        target_indices = page_indices if page_indices is not None else list(range(total_pages))

        with tempfile.TemporaryDirectory() as tmp_dir:
            for step_idx, page_index in enumerate(target_indices):
                page_num = page_index + 1
                if status_cb:
                    status_cb(
                        f"OCR page {page_num} ({step_idx + 1}/{len(target_indices)}) [{active_lang}]..."
                    )

                page = doc[page_index]
                matrix = pymupdf.Matrix(dpi / 72.0, dpi / 72.0)
                pix = page.get_pixmap(matrix=matrix)

                img_path = os.path.join(tmp_dir, f"page_{page_num}.png")
                pix.save(img_path)

                processed_img = preprocess_scan_image(img_path)
                ocr_rows = _extract_ocr_rows(processed_img, lang=active_lang)

                heading = word_doc.add_heading(f"Page {page_num}", level=2)
                if _contains_arabic(heading.text):
                    set_rtl_paragraph(heading)

                multi_col_rows = [r for r in ocr_rows if len(r) >= 2]
                if len(multi_col_rows) >= 2:
                    max_cols = max(len(r) for r in ocr_rows)
                    table = word_doc.add_table(rows=0, cols=max_cols)
                    table.style = "Table Grid"
                    for r in ocr_rows:
                        row_cells = table.add_row().cells
                        for col_i in range(max_cols):
                            cell_val = r[col_i] if col_i < len(r) else ""
                            p = row_cells[col_i].paragraphs[0]
                            if _contains_arabic(cell_val):
                                set_rtl_paragraph(p)
                            run = p.add_run(cell_val)
                            style_run(run, font_name="Calibri", font_size=10)
                else:
                    for r in ocr_rows:
                        line_text = "  |  ".join(r).strip()
                        if not line_text:
                            continue
                        p = word_doc.add_paragraph()
                        if _contains_arabic(line_text):
                            set_rtl_paragraph(p)
                        run = p.add_run(line_text)
                        style_run(run, font_name="Calibri", font_size=11)

                if step_idx < len(target_indices) - 1:
                    word_doc.add_page_break()
    finally:
        doc.close()

    word_doc.save(output_docx)


# --------------------------------------------------------------------------- #
# Pipeline
# --------------------------------------------------------------------------- #


def run_conversion_pipeline(config: ConversionConfig, status_cb=None) -> str:
    """Execute the full conversion pipeline and return the saved DOCX path."""
    if not config.pdf_path or not os.path.isfile(config.pdf_path):
        raise FileNotFoundError(f"PDF file not found: {config.pdf_path}")

    output_docx = config.output_docx.strip()
    if not output_docx:
        raise ValueError("Output .docx path is required.")
    if not output_docx.lower().endswith(".docx"):
        output_docx += ".docx"
    config.output_docx = output_docx

    out_dir = os.path.dirname(os.path.abspath(output_docx))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    doc = pymupdf.open(config.pdf_path)
    try:
        page_count = len(doc)
    finally:
        doc.close()
    if page_count == 0:
        raise ValueError("The PDF file contains no pages.")

    selected_indices = parse_page_indices(config.page_spec, page_count)
    mode = _MODE_ALIASES.get(config.mode, config.mode)

    if mode == MODE_FLOW:
        if status_cb:
            status_cb("Converting with Editable Flow engine (pdf2docx + PyMuPDF fallback)...")
        convert_digital_pdf_to_docx(config.pdf_path, output_docx, selected_indices, status_cb=status_cb)
    elif mode == MODE_OCR_TEXT:
        if status_cb:
            status_cb("Converting with OCR Text Only engine...")
        convert_scanned_pdf_to_docx(
            config.pdf_path, output_docx,
            requested_lang=config.ocr_lang, dpi=config.dpi,
            page_indices=selected_indices, status_cb=status_cb,
        )
    else:
        force = {MODE_SMART_DIGITAL: "digital", MODE_SMART_SCAN: "scan"}.get(mode)
        if status_cb:
            status_cb("Converting with Smart Rebuild engine (real tables, minimal pictures)...")
        convert_smart_rebuild(config, selected_indices, force=force, status_cb=status_cb)

    return output_docx


# --------------------------------------------------------------------------- #
# GUI
# --------------------------------------------------------------------------- #


import time  # noqa: E402  (GUI only: log time stamps)

from PIL import ImageDraw, ImageTk  # noqa: E402  (GUI only: logo drawing / Tk images)

# --- Palette & fonts --------------------------------------------------------- #
FONT = "Segoe UI"
MONO = "Consolas"
NAVY = "#0B1F3A"
NAVY_SOFT = "#1B3A66"
ACCENT = "#1F6FEB"
ACCENT_HOVER = "#1A5FCC"
ACCENT_DARK = "#154EA8"
BG = "#EEF1F6"
CARD = "#FFFFFF"
BORDER = "#D5DBE5"
TEXT = "#14213D"
MUTED = "#64748B"
OK = "#15803D"
ERR = "#B91C1C"
CONSOLE_BG = "#0F172A"
CONSOLE_FG = "#CBD5E1"


def make_logo(size: int = 256) -> Image.Image:
    """TrustWord logo drawn in code: blue gradient tile, white page, 'W' and a green check badge."""
    s = size * 4
    top, bottom = np.array([54, 118, 222]), np.array([22, 62, 138])
    t = np.linspace(0.0, 1.0, s)[:, None, None]
    column = top * (1 - t) + bottom * t
    tile = Image.fromarray(np.repeat(column, s, axis=1).astype(np.uint8), "RGB").convert("RGBA")
    mask = Image.new("L", (s, s), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, s - 1, s - 1), radius=int(s * 0.22), fill=255)
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    img.paste(tile, (0, 0), mask)
    d = ImageDraw.Draw(img)

    x0, y0, x1, y1, fold = s * 0.24, s * 0.13, s * 0.76, s * 0.85, s * 0.17
    d.polygon([(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)], fill=(255, 255, 255, 255))
    d.polygon([(x1 - fold, y0), (x1, y0 + fold), (x1 - fold, y0 + fold)], fill=(190, 208, 238, 255))

    pts = [(0.31, 0.34), (0.405, 0.64), (0.50, 0.41), (0.595, 0.64), (0.69, 0.34)]
    pts = [(s * x, s * y) for x, y in pts]
    w = int(s * 0.052)
    ink = (28, 78, 160, 255)
    d.line(pts, fill=ink, width=w, joint="curve")
    for px, py in (pts[0], pts[-1]):
        d.ellipse((px - w / 2, py - w / 2, px + w / 2, py + w / 2), fill=ink)

    cx, cy, r = s * 0.70, s * 0.73, s * 0.165
    d.ellipse((cx - r - s * 0.018, cy - r - s * 0.018, cx + r + s * 0.018, cy + r + s * 0.018), fill=(255, 255, 255, 255))
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=(22, 163, 74, 255))
    tick = [(cx - r * 0.50, cy + r * 0.02), (cx - r * 0.13, cy + r * 0.38), (cx + r * 0.52, cy - r * 0.32)]
    d.line(tick, fill=(255, 255, 255, 255), width=int(s * 0.035), joint="curve")
    for px, py in (tick[0], tick[-1]):
        rr = s * 0.0175
        d.ellipse((px - rr, py - rr, px + rr, py + rr), fill=(255, 255, 255, 255))
    return img.resize((size, size), Image.LANCZOS)


def make_section_badge(kind: str, size: int = 24) -> Image.Image:
    """Crisp high-DPI section sign drawn with Pillow for card headers."""
    s = size * 4
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    pad = int(s * 0.04)
    d.rounded_rectangle(
        (pad, pad, s - pad, s - pad),
        radius=int(s * 0.24),
        fill=(239, 246, 255, 255),
        outline=(191, 219, 254, 255),
        width=max(2, int(s * 0.03)),
    )

    stroke = max(3, int(s * 0.068))
    ink = (31, 111, 235, 255)  # ACCENT

    if kind == "files":
        x0, y0, x1, y1 = s * 0.30, s * 0.23, s * 0.70, s * 0.77
        fold = s * 0.14
        poly = [(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)]
        d.polygon(poly, fill=(255, 255, 255, 255), outline=ink)
        d.line(poly + [poly[0]], fill=ink, width=stroke, joint="curve")
        d.line([(x1 - fold, y0), (x1 - fold, y0 + fold), (x1, y0 + fold)],
               fill=ink, width=max(2, stroke - 1), joint="miter")
        for ly in (0.48, 0.62):
            d.line([(s * 0.38, s * ly), (s * 0.62, s * ly)],
                   fill=ink, width=max(2, int(s * 0.045)))

    elif kind == "settings":
        track_w = max(2, int(s * 0.045))
        knob_r = s * 0.072
        for y_frac, k_frac in ((0.31, 0.62), (0.50, 0.36), (0.69, 0.68)):
            y = s * y_frac
            kx = s * k_frac
            d.line([(s * 0.26, y), (s * 0.74, y)], fill=(147, 197, 253, 255), width=track_w)
            d.line([(s * 0.26, y), (kx, y)], fill=ink, width=track_w)
            d.ellipse((kx - knob_r, y - knob_r, kx + knob_r, y + knob_r),
                      fill=(255, 255, 255, 255), outline=ink, width=max(2, int(s * 0.055)))

    elif kind == "progress":
        bar_w = int(s * 0.10)
        gap = int(s * 0.055)
        base_y = s * 0.75
        start_x = s * 0.27
        for idx, h_frac in enumerate((0.24, 0.39, 0.54)):
            bx0 = start_x + idx * (bar_w + gap)
            by0 = base_y - s * h_frac
            fill_col = (147, 197, 253, 255) if idx == 0 else ink
            d.rounded_rectangle((bx0, by0, bx0 + bar_w, base_y),
                                  radius=max(2, int(bar_w * 0.35)), fill=fill_col)

    return img.resize((size, size), Image.LANCZOS)


# --- Alan Matrix brand (added) ------------------------------------------------ #
_BRAND_PNG = (
    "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"
)
BRAND_BLUE = "#63C5FF"
BRAND_TRACE = "#24507F"


class BrandBanner(tk.Canvas):
    """Alan Matrix emblem with live circuit traces feeding into it from both sides."""

    # (start height, end height) as fractions of the banner, and how far each trace reaches
    _TRACES = ((0.14, 0.30, 0.62), (0.34, 0.41, 1.00), (0.66, 0.59, 0.85), (0.86, 0.70, 0.48))

    def __init__(self, parent: tk.Widget):
        super().__init__(parent, bg=NAVY, height=72, width=1, highlightthickness=0, borderwidth=0)
        import base64
        self._source = Image.open(io.BytesIO(base64.b64decode(_BRAND_PNG))).convert("RGBA")
        self._photo = None
        self._pulses: list[tuple] = []
        self._tick = 0
        self.bind("<Configure>", self._draw)
        self.after(40, self._animate)

    def _draw(self, _event=None) -> None:
        width, height = self.winfo_width(), self.winfo_height()
        self.delete("all")
        self._pulses = []
        if width < 60 or height < 20:
            return
        logo = self._source.copy()
        logo.thumbnail((width, height), Image.Resampling.LANCZOS)
        self._photo = ImageTk.PhotoImage(logo)
        mid, half = width / 2.0, logo.width / 2.0
        room = mid - half - 10
        if room > 30:
            for side in (-1, 1):
                for start_y, end_y, reach in self._TRACES:
                    y0, y1 = start_y * height, end_y * height
                    x_end = mid + side * (half - 4)
                    x_start = x_end + side * (room * reach)
                    x_bend = x_start - side * (room * reach * 0.45)
                    path = [(x_start, y0), (x_bend, y0), (x_bend - side * abs(y1 - y0), y1), (x_end, y1)]
                    self.create_line(*[v for point in path for v in point], fill=BRAND_TRACE, width=1)
                    self.create_oval(x_start - 3, y0 - 3, x_start + 3, y0 + 3,
                                     outline=BRAND_BLUE, fill=NAVY, width=1)
                    dot = self.create_oval(-9, -9, -5, -5, fill=BRAND_BLUE, outline="")
                    self._pulses.append((dot, path, len(self._pulses) * 0.37 % 1.0))
        self.create_image(mid, height / 2.0, image=self._photo)

    @staticmethod
    def _point_at(path: list, t: float) -> tuple[float, float]:
        lengths = [((bx - ax) ** 2 + (by - ay) ** 2) ** 0.5 for (ax, ay), (bx, by) in zip(path, path[1:])]
        distance = t * sum(lengths)
        for (ax, ay), (bx, by), length in zip(path, path[1:], lengths):
            if distance <= length and length:
                f = distance / length
                return ax + (bx - ax) * f, ay + (by - ay) * f
            distance -= length
        return path[-1]

    def _animate(self) -> None:
        self._tick += 1
        for dot, path, offset in self._pulses:
            x, y = self._point_at(path, (self._tick * 0.012 + offset) % 1.0)
            self.coords(dot, x - 2, y - 2, x + 2, y + 2)
        self.after(40, self._animate)


class PdfToWordApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("940x740")
        self.root.minsize(880, 680)
        self.root.configure(bg=BG)

        self.pdf_path_var = tk.StringVar()
        self.output_path_var = tk.StringVar()
        self.mode_var = tk.StringVar(value=MODE_AUTO)
        self.lang_var = tk.StringVar(value="ara+eng")
        self.pages_var = tk.StringVar(value="")
        self.hand_var = tk.StringVar(value=HANDWRITING_KEEP)
        self.dpi_var = tk.StringVar(value="300")
        self.damaged_var = tk.StringVar(value=DAMAGED_AUTO)
        self.status_var = tk.StringVar(value="Ready. Select a PDF file to begin.")
        self.last_output_path: str | None = None

        self._logo_img = ImageTk.PhotoImage(make_logo(56))
        self._icon_img = ImageTk.PhotoImage(make_logo(64))
        self._section_icons = {
            key: ImageTk.PhotoImage(make_section_badge(key, 22))
            for key in ("files", "settings", "progress")
        }
        try:
            self.root.iconphoto(True, self._icon_img)
        except tk.TclError:
            pass

        self._apply_theme()
        self._build_ui()
        self._set_state("idle")

    # ------------------------------------------------------------------ #
    # Theme
    # ------------------------------------------------------------------ #
    def _apply_theme(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(".", font=(FONT, 10), background=BG, foreground=TEXT)

        style.configure("Field.TEntry", fieldbackground="#FFFFFF", foreground=TEXT, insertcolor=TEXT,
                        bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER, padding=(9, 7))
        style.map("Field.TEntry",
                  fieldbackground=[("readonly", "#F6F8FB")],
                  foreground=[("readonly", TEXT)],
                  bordercolor=[("focus", ACCENT)],
                  lightcolor=[("focus", ACCENT)],
                  darkcolor=[("focus", ACCENT)])

        style.configure("Field.TCombobox", fieldbackground="#FFFFFF", background="#FFFFFF", foreground=TEXT,
                        bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER, arrowcolor=MUTED,
                        padding=(9, 6))
        style.map("Field.TCombobox",
                  fieldbackground=[("readonly", "#FFFFFF")],
                  selectbackground=[("readonly", "#FFFFFF")],
                  selectforeground=[("readonly", TEXT)],
                  bordercolor=[("focus", ACCENT)],
                  arrowcolor=[("active", ACCENT)])
        self.root.option_add("*TCombobox*Listbox.font", (FONT, 10))
        self.root.option_add("*TCombobox*Listbox.selectBackground", ACCENT)
        self.root.option_add("*TCombobox*Listbox.selectForeground", "#FFFFFF")

        style.configure("Primary.TButton", font=(FONT, 11, "bold"), padding=(26, 12), relief="flat",
                        background=ACCENT, foreground="#FFFFFF", bordercolor=ACCENT, lightcolor=ACCENT,
                        darkcolor=ACCENT, focuscolor=ACCENT, focusthickness=0)
        style.map("Primary.TButton",
                  background=[("disabled", "#9DB9EC"), ("pressed", ACCENT_DARK), ("active", ACCENT_HOVER)],
                  bordercolor=[("disabled", "#9DB9EC"), ("pressed", ACCENT_DARK), ("active", ACCENT_HOVER)],
                  lightcolor=[("disabled", "#9DB9EC"), ("pressed", ACCENT_DARK), ("active", ACCENT_HOVER)],
                  darkcolor=[("disabled", "#9DB9EC"), ("pressed", ACCENT_DARK), ("active", ACCENT_HOVER)],
                  foreground=[("disabled", "#EAF1FF")])

        style.configure("Secondary.TButton", font=(FONT, 10), padding=(18, 9), relief="flat",
                        background="#FFFFFF", foreground=TEXT, bordercolor=BORDER, lightcolor="#FFFFFF",
                        darkcolor="#FFFFFF", focuscolor="#FFFFFF", focusthickness=0)
        style.map("Secondary.TButton",
                  background=[("disabled", "#F1F5F9"), ("pressed", "#E2E8F0"), ("active", "#F1F5F9")],
                  lightcolor=[("pressed", "#E2E8F0"), ("active", "#F1F5F9")],
                  darkcolor=[("pressed", "#E2E8F0"), ("active", "#F1F5F9")],
                  foreground=[("disabled", "#94A3B8")],
                  bordercolor=[("active", ACCENT)])

        style.configure("Accent.Horizontal.TProgressbar", troughcolor="#E2E8F0", background=ACCENT,
                        bordercolor="#E2E8F0", lightcolor=ACCENT, darkcolor=ACCENT, thickness=6)
        style.configure("Console.Vertical.TScrollbar", background="#334155", troughcolor=CONSOLE_BG,
                        bordercolor=CONSOLE_BG, lightcolor="#334155", darkcolor="#334155",
                        arrowcolor="#94A3B8", gripcount=0)

    # ------------------------------------------------------------------ #
    # Layout
    # ------------------------------------------------------------------ #
    def _card(self, parent: tk.Widget, title: str, icon_key: str,
              hint: str = "", expand: bool = False) -> tk.Frame:
        outer = tk.Frame(parent, bg=CARD, highlightthickness=1, highlightbackground=BORDER,
                         highlightcolor=BORDER)
        outer.pack(fill="both" if expand else "x", expand=expand, pady=(0, 14))
        head = tk.Frame(outer, bg=CARD)
        head.pack(fill="x", padx=20, pady=(14, 0))
        tk.Label(head, image=self._section_icons[icon_key], bg=CARD).pack(side="left", padx=(0, 10))
        tk.Label(head, text=title, bg=CARD, fg=TEXT, font=(FONT, 11, "bold")).pack(side="left")
        if hint:
            tk.Label(head, text=hint, bg=CARD, fg=MUTED, font=(FONT, 9)).pack(side="left", padx=(12, 0))
        body = tk.Frame(outer, bg=CARD)
        body.pack(fill="both", expand=True, padx=20, pady=(12, 18))
        return body

    @staticmethod
    def _caption(parent: tk.Widget, text: str) -> tk.Label:
        return tk.Label(parent, text=text, bg=CARD, fg=MUTED, font=(FONT, 8, "bold"), anchor="w")

    def _build_ui(self) -> None:
        # Header
        header = tk.Frame(self.root, bg=NAVY)
        header.pack(fill="x")
        inner = tk.Frame(header, bg=NAVY)
        inner.pack(fill="x", padx=30, pady=18)
        tk.Label(inner, image=self._logo_img, bg=NAVY).pack(side="left")
        titles = tk.Frame(inner, bg=NAVY)
        titles.pack(side="left", padx=(16, 0))
        tk.Label(titles, text=APP_NAME, bg=NAVY, fg="#FFFFFF", font=(FONT, 21, "bold")).pack(anchor="w")
        tk.Label(titles, text="PDF to Word Converter  ·  tables, text and layout preserved",
                 bg=NAVY, fg="#9FB3D1", font=(FONT, 10)).pack(anchor="w")
        tk.Label(inner, text=f"v{APP_VERSION}", bg=NAVY_SOFT, fg="#CFE0FF", font=(FONT, 9, "bold"),
                 padx=12, pady=4).pack(side="right")
        tk.Frame(self.root, bg=ACCENT, height=3).pack(fill="x")
        # Alan Matrix brand: fills the free space between the title and the version badge
        BrandBanner(inner).pack(side="left", fill="both", expand=True, padx=(18, 18))
        inner.pack_configure(pady=10)  # taller emblem, same header height

        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=30, pady=(22, 20))

        # Footer (packed first so it always stays visible)
        footer = tk.Frame(body, bg=BG)
        footer.pack(side="bottom", fill="x", pady=(4, 0))
        self.open_folder_btn = ttk.Button(footer, text="Open Output Folder", command=self.open_output_folder,
                                          state="disabled", style="Secondary.TButton", cursor="hand2")
        self.open_folder_btn.pack(side="left")
        self.convert_btn = ttk.Button(footer, text="Convert to Word", command=self.start_conversion,
                                      style="Primary.TButton", cursor="hand2")
        self.convert_btn.pack(side="right")
        # Alan Matrix signature, centred between the two footer buttons
       # tk.Label(footer, text="\u25c7  Crafted by ALAN MATRIX  \u25c7", bg=BG, fg=NAVY_SOFT,
           #      font=(FONT, 9, "bold")).pack(side="left", expand=True)

        # Files
        files = self._card(body, "Files", "files", "Choose the PDF and where to save the Word document")
        files.columnconfigure(0, weight=1)
        self._caption(files, "INPUT PDF").grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Entry(files, textvariable=self.pdf_path_var, state="readonly", style="Field.TEntry").grid(
            row=1, column=0, sticky="ew", padx=(0, 12), pady=(4, 14))
        ttk.Button(files, text="Browse PDF", command=self.browse_pdf, style="Secondary.TButton",
                   cursor="hand2", width=14).grid(row=1, column=1, pady=(4, 14))
        self._caption(files, "OUTPUT WORD FILE (.DOCX)").grid(row=2, column=0, columnspan=2, sticky="w")
        ttk.Entry(files, textvariable=self.output_path_var, style="Field.TEntry").grid(
            row=3, column=0, sticky="ew", padx=(0, 12), pady=(4, 0))
        ttk.Button(files, text="Save As...", command=self.browse_output, style="Secondary.TButton",
                   cursor="hand2", width=14).grid(row=3, column=1, pady=(4, 0))

        # Settings
        settings = self._card(body, "Settings", "settings", "Auto mode works for most documents")
        for col, weight in enumerate((3, 2, 2)):
            settings.columnconfigure(col, weight=weight, uniform="settings")
        pad = (0, 16)
        self._caption(settings, "CONVERSION MODE").grid(row=0, column=0, sticky="w")
        ttk.Combobox(settings, textvariable=self.mode_var, values=ALL_MODES, state="readonly",
                     style="Field.TCombobox").grid(row=1, column=0, sticky="ew", padx=pad, pady=(4, 14))
        self._caption(settings, "OCR LANGUAGE").grid(row=0, column=1, sticky="w")
        ttk.Combobox(settings, textvariable=self.lang_var, values=["ara+eng", "ara", "eng"], state="readonly",
                     style="Field.TCombobox").grid(row=1, column=1, sticky="ew", padx=pad, pady=(4, 14))
        self._caption(settings, "PAGES (OPTIONAL)").grid(row=0, column=2, sticky="w")
        ttk.Entry(settings, textvariable=self.pages_var, style="Field.TEntry").grid(
            row=1, column=2, sticky="ew", pady=(4, 14))
        self._caption(settings, "HANDWRITING").grid(row=2, column=0, sticky="w")
        ttk.Combobox(settings, textvariable=self.hand_var, values=[HANDWRITING_KEEP, HANDWRITING_RECOGNIZE],
                     state="readonly", style="Field.TCombobox").grid(row=3, column=0, sticky="ew", padx=pad,
                                                                     pady=(4, 0))
        self._caption(settings, "SCAN DPI").grid(row=2, column=1, sticky="w")
        ttk.Combobox(settings, textvariable=self.dpi_var, values=["200", "300", "400"], state="readonly",
                     style="Field.TCombobox").grid(row=3, column=1, sticky="ew", padx=pad, pady=(4, 0))
        self._caption(settings, "DAMAGED TEXT (BROKEN PDF FONTS)").grid(row=2, column=2, sticky="w")
        ttk.Combobox(settings, textvariable=self.damaged_var, values=[DAMAGED_AUTO, DAMAGED_PICTURE],
                     state="readonly", style="Field.TCombobox").grid(row=3, column=2, sticky="ew", pady=(4, 0))

        # Progress + activity log
        progress_card = self._card(body, "Progress", "progress", expand=True)
        status_row = tk.Frame(progress_card, bg=CARD)
        status_row.pack(fill="x")
        self._dot = tk.Canvas(status_row, width=12, height=12, bg=CARD, highlightthickness=0)
        self._dot_id = self._dot.create_oval(1, 1, 11, 11, fill=MUTED, outline="")
        self._dot.pack(side="left", padx=(0, 9))
        tk.Label(status_row, textvariable=self.status_var, bg=CARD, fg=TEXT, font=(FONT, 10, "bold"),
                 anchor="w", justify="left", wraplength=780).pack(side="left", fill="x", expand=True)

        self.progress = ttk.Progressbar(progress_card, mode="indeterminate",
                                        style="Accent.Horizontal.TProgressbar")
        self.progress.pack(fill="x", pady=(10, 12))

        console = tk.Frame(progress_card, bg=CONSOLE_BG, highlightthickness=1, highlightbackground="#1E293B")
        console.pack(fill="both", expand=True)
        scroll = ttk.Scrollbar(console, orient="vertical", style="Console.Vertical.TScrollbar")
        scroll.pack(side="right", fill="y")
        self.log_box = tk.Text(console, height=7, state="disabled", font=(MONO, 9), wrap="word",
                               bg=CONSOLE_BG, fg=CONSOLE_FG, insertbackground=CONSOLE_FG, relief="flat",
                               borderwidth=0, highlightthickness=0, padx=12, pady=10,
                               yscrollcommand=scroll.set)
        self.log_box.pack(side="left", fill="both", expand=True)
        scroll.configure(command=self.log_box.yview)
        self.log_box.tag_configure("time", foreground="#64748B")
        self.log_box.tag_configure("info", foreground=CONSOLE_FG)
        self.log_box.tag_configure("ok", foreground="#4ADE80")
        self.log_box.tag_configure("err", foreground="#F87171")

    # ------------------------------------------------------------------ #
    # Behaviour (unchanged logic)
    # ------------------------------------------------------------------ #
    def _set_state(self, state: str) -> None:
        colors = {"idle": "#94A3B8", "busy": ACCENT, "ok": OK, "err": ERR}
        self._dot.itemconfigure(self._dot_id, fill=colors.get(state, "#94A3B8"))

    def append_log(self, message: str) -> None:
        logger.info(message)
        self.status_var.set(message)
        tag = "err" if message.startswith("ERROR") else "ok" if message.startswith("Done") else "info"
        self.log_box.configure(state="normal")
        self.log_box.insert("end", time.strftime("%H:%M:%S") + "   ", "time")
        self.log_box.insert("end", message + "\n", tag)
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def update_status(self, message: str) -> None:
        self.root.after(0, lambda msg=message: self.append_log(msg))

    def browse_pdf(self) -> None:
        path = filedialog.askopenfilename(
            title="Select PDF File",
            filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")],
        )
        if path:
            self.pdf_path_var.set(path)
            base, _ = os.path.splitext(path)
            self.output_path_var.set(f"{base}_converted.docx")
            self._set_state("idle")
            self.append_log(f"Selected PDF: {path}")

    def browse_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save Word Document As",
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
        )
        if path:
            if not path.lower().endswith(".docx"):
                path += ".docx"
            self.output_path_var.set(path)

    def open_output_folder(self) -> None:
        target = self.last_output_path or self.output_path_var.get().strip()
        if not target:
            return
        folder = os.path.dirname(os.path.abspath(target))
        if os.path.isdir(folder):
            os.startfile(folder)

    def start_conversion(self) -> None:
        pdf_path = self.pdf_path_var.get().strip()
        output_path = self.output_path_var.get().strip()

        if not pdf_path or not os.path.isfile(pdf_path):
            messagebox.showerror("Missing Input", "Please select a valid PDF file first.")
            return

        if not output_path:
            messagebox.showerror("Missing Output", "Please specify an output .docx path.")
            return

        try:
            dpi = int(self.dpi_var.get())
        except ValueError:
            dpi = 300

        config = ConversionConfig(
            pdf_path=pdf_path,
            output_docx=output_path,
            mode=self.mode_var.get(),
            ocr_lang=self.lang_var.get(),
            dpi=dpi,
            page_spec=self.pages_var.get(),
            min_conf=_HANDWRITING_CONF.get(self.hand_var.get(), 60),
            damaged_text=_DAMAGED_MODE.get(self.damaged_var.get(), "auto"),
        )

        self.convert_btn.configure(state="disabled")
        self.open_folder_btn.configure(state="disabled")
        self.progress.start(10)
        self._set_state("busy")
        self.append_log(f"Starting conversion ({config.mode})...")

        threading.Thread(
            target=self._run_worker, args=(config,), name="ConversionWorker", daemon=True,
        ).start()

    def _run_worker(self, config: ConversionConfig) -> None:
        try:
            saved_path = run_conversion_pipeline(config, status_cb=self.update_status)
            self.root.after(0, lambda out=saved_path: self._on_success(out))
        except Exception as exc:
            logger.exception("Conversion failed")
            self.root.after(0, lambda err=str(exc): self._on_error(err))

    def _on_success(self, saved_path: str) -> None:
        self.last_output_path = saved_path
        self.progress.stop()
        self.convert_btn.configure(state="normal")
        self.open_folder_btn.configure(state="normal")
        self._set_state("ok")
        self.append_log(f"Done! Saved to: {saved_path}")
        messagebox.showinfo("Conversion Complete", f"Word document saved to:\n{saved_path}")

    def _on_error(self, error_msg: str) -> None:
        self.progress.stop()
        self.convert_btn.configure(state="normal")
        self._set_state("err")
        self.append_log(f"ERROR: {error_msg}")
        messagebox.showerror("Conversion Error", error_msg)


def _enable_hidpi() -> None:
    """Crisp text on high-DPI Windows screens (no effect elsewhere)."""
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


if __name__ == "__main__":
    configure_tesseract()
    _enable_hidpi()
    root = tk.Tk()
    app = PdfToWordApp(root)
    root.mainloop()