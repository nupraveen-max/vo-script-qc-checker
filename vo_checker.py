#!/usr/bin/env python3
"""
VO Script QC Checker
====================
Cross-platform offline Voiceover (VO) Script Quality Control tool.
Compares VO audio/video recordings against e-learning scripts (.docx, .txt, or pasted text)
locally on CPU using faster-whisper, served via a lightweight localhost HTTP server + browser UI.

Zero external web-framework or python-docx dependencies: uses Python's standard library
(http.server, zipfile, xml.etree.ElementTree, difflib) plus faster-whisper for transcription.
"""

from __future__ import annotations

import argparse
import difflib
import html
import io
import json
import mimetypes
import os
import platform
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.parse
import uuid
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import asdict, dataclass, field
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, BinaryIO, Dict, List, Optional, Tuple


# Configure HuggingFace Hub BEFORE any faster_whisper / huggingface_hub import:
# Disable Rust Xet / hf_transfer (which frequently hang behind corporate Windows proxies/firewalls)
# and enforce explicit HTTP timeouts so downloads never hang silently.
os.environ.setdefault("HF_HUB_DISABLE_XET", "1")
os.environ.setdefault("HF_HUB_ENABLE_HF_TRANSFER", "0")
os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")
os.environ.setdefault("HF_HUB_ETAG_TIMEOUT", "30")
os.environ.setdefault("HF_HUB_DOWNLOAD_TIMEOUT", "60")


class _NullBinaryBuffer:
    """Minimal binary buffer companion for _NullConsoleStream."""

    closed = False

    def write(self, data: bytes) -> int:
        return len(data) if data is not None else 0

    def flush(self) -> None:
        return None

    def isatty(self) -> bool:
        return False

    def writable(self) -> bool:
        return True

    def readable(self) -> bool:
        return False


class _NullConsoleStream(io.TextIOBase):
    """
    Full text-stream shim for PyInstaller --noconsole / GUI mode on Windows where
    sys.stdout and sys.stderr are None. Implements write, flush, isatty, encoding,
    errors, and buffer so huggingface_hub and tqdm never crash or deadlock.
    """

    encoding = "utf-8"
    errors = "replace"
    closed = False

    def __init__(self) -> None:
        super().__init__()
        self.buffer = _NullBinaryBuffer()

    def write(self, s: Any) -> int:
        if s is None:
            return 0
        if isinstance(s, (bytes, bytearray)):
            return len(s)
        return len(str(s))

    def writelines(self, lines: Any) -> None:
        return None

    def flush(self) -> None:
        return None

    def isatty(self) -> bool:
        return False

    def writable(self) -> bool:
        return True

    def readable(self) -> bool:
        return False


def ensure_safe_stdio() -> None:
    """Ensure sys.stdout and sys.stderr are full writable streams in console-less GUI mode."""
    if sys.stdout is None or not hasattr(sys.stdout, "write"):
        sys.stdout = _NullConsoleStream()
    if sys.stderr is None or not hasattr(sys.stderr, "write"):
        sys.stderr = _NullConsoleStream()
    if getattr(sys, "__stdout__", None) is None:
        sys.__stdout__ = sys.stdout
    if getattr(sys, "__stderr__", None) is None:
        sys.__stderr__ = sys.stderr


ensure_safe_stdio()

APP_NAME = "VO Script QC Checker"
APP_VERSION = "1.0.2"
APP_BUILD = "03"
DEFAULT_HOST = "127.0.0.1"
DEFAULT_PORT = 8765

SUPPORTED_AUDIO_EXTENSIONS = {
    ".wav",
    ".mp3",
    ".m4a",
    ".aac",
    ".flac",
    ".mp4",
    ".mov",
    ".ogg",
    ".webm",
    ".mkv",
}

SUPPORTED_MODELS = {
    "base.en": {
        "label": "base.en (Fast)",
        "size": "~145 MB",
        "description": "Fastest English check; great for quick draft passes.",
    },
    "small.en": {
        "label": "small.en",
        "size": "~485 MB",
        "description": "Balanced speed and accuracy for English scripts.",
    },
    "medium.en": {
        "label": "medium.en (Recommended)",
        "size": "~1.5 GB",
        "description": "Best accuracy-to-speed ratio for English e-learning VO.",
    },
    "large-v3": {
        "label": "large-v3",
        "size": "~3.1 GB",
        "description": "Highest accuracy & multilingual support; slowest on CPU.",
    },
}
DEFAULT_MODEL = "medium.en"

# WordprocessingML namespace
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_TAG = f"{{{W_NS}}}"

# Known section divider banner labels frequently found inside e-learning script tables
BANNER_KEYWORDS = {
    "hook",
    "screencast",
    "screen cast",
    "intro",
    "introduction",
    "outro",
    "summary",
    "recap",
    "overview",
    "conclusion",
    "wrap up",
    "wrap-up",
    "closing",
    "transition",
    "demo",
    "demonstration",
    "walkthrough",
    "walk-through",
    "title",
    "title card",
    "opening",
    "end screen",
    "end card",
    "call to action",
    "cta",
    "b-roll",
    "b roll",
    "visual",
    "on-screen",
    "on screen",
    "learning objectives",
    "objectives",
    "key takeaways",
    "takeaways",
    "next steps",
    "review",
    "quiz",
    "knowledge check",
    "activity",
    "exercise",
    "example",
    "scenario",
    "cold open",
    "teaser",
    "main content",
    "body",
    "sign-off",
    "sign off",
}

# Patterns matching numbered section banners like "SECTION 1", "PART 2", "SLIDE 3", "SCENE 4"
BANNER_REGEX = re.compile(
    r"^(?:"
    r"(?:section|part|chapter|module|unit|lesson|segment|scene|slide|step|act|topic)\s*#?\s*\d*(?:\s*[:\-–—].*)?"
    r"|"
    r"(?:hook|screencast|intro|introduction|outro|summary|recap|demo|overview|conclusion|closing|transition|opening)\s*(?:\d+|\([^)]*\))?"
    r")$",
    re.IGNORECASE,
)

# Metadata field names commonly seen in top metadata tables
METADATA_KEYS = {
    "video title",
    "vo length",
    "date",
    "video code",
    "mode",
    "status",
    "course",
    "module",
    "author",
    "writer",
    "reviewer",
    "version",
    "duration",
    "word count",
    "target length",
    "voice actor",
    "talent",
    "sme",
}

# Smart quote / punctuation translation map
SMART_QUOTES_MAP = str.maketrans(
    {
        "\u2018": "'",  # left single curly quote
        "\u2019": "'",  # right single curly quote / apostrophe
        "\u201A": "'",
        "\u201B": "'",
        "\u2032": "'",
        "\u02BC": "'",
        "\u201C": '"',
        "\u201D": '"',
        "\u201E": '"',
        "\u201F": '"',
        "\u00A0": " ",  # non-breaking space
        "\u200B": "",   # zero-width space
        "\uFEFF": "",   # BOM
    }
)


# ---------------------------------------------------------------------------
# Data models
# ---------------------------------------------------------------------------


@dataclass
class Token:
    raw: str
    norm: str
    start: Optional[float] = None
    end: Optional[float] = None


@dataclass
class ScriptParseResult:
    text: str
    word_count: int
    source_type: str
    filename: str = ""
    rows_extracted: int = 0
    tables_matched: int = 0
    layout_mode: str = ""  # "vsb_table", "talking_head", or ""
    skipped_banners: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)


@dataclass
class MismatchItem:
    id: int
    kind: str       # "CHANGED", "MISSED", "EXTRA"
    severity: str   # "CRITICAL", "EXTRA", "MINOR"
    tag: str        # "replace", "delete", "insert"
    timestamp: float
    timestamp_formatted: str
    end_timestamp: Optional[float]
    script_text: str
    vo_text: str
    script_words: List[str]
    vo_words: List[str]
    context_before: str
    context_after: str
    script_index: int
    vo_index: int
    reason: str = ""


# ---------------------------------------------------------------------------
# .docx & .txt Script Parser (Pure stdlib: zipfile + xml.etree.ElementTree)
# ---------------------------------------------------------------------------


def _extract_paragraph_text(p_elem: ET.Element) -> str:
    """Extract visible text from a WordprocessingML <w:p> element, skipping tracked deletions."""
    parts: List[str] = []

    def _walk(node: ET.Element) -> None:
        tag = node.tag
        # Skip tracked-change deletions and non-visible metadata/comments
        if tag in (
            f"{W_TAG}del",
            f"{W_TAG}moveFrom",
            f"{W_TAG}commentReference",
            f"{W_TAG}rPr",
            f"{W_TAG}pPr",
            f"{W_TAG}fldChar",
            f"{W_TAG}instrText",
        ):
            return
        if tag == f"{W_TAG}t":
            if node.text:
                parts.append(node.text)
            return
        if tag == f"{W_TAG}tab":
            parts.append(" ")
            return
        if tag in (f"{W_TAG}br", f"{W_TAG}cr"):
            parts.append("\n")
            return
        if tag == f"{W_TAG}noBreakHyphen":
            parts.append("-")
            return
        if tag == f"{W_TAG}softHyphen":
            return
        for child in node:
            _walk(child)

    _walk(p_elem)
    text = "".join(parts).translate(SMART_QUOTES_MAP)
    # Collapse horizontal runs of spaces/tabs while preserving explicit line breaks
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.split("\n")]
    return "\n".join(ln for ln in lines if ln)


def _extract_cell_text(tc_elem: ET.Element) -> str:
    """Extract clean text from a WordprocessingML <w:tc> table cell."""
    paragraphs: List[str] = []
    for child in tc_elem:
        if child.tag == f"{W_TAG}p":
            p_text = _extract_paragraph_text(child)
            if p_text:
                paragraphs.append(p_text)
        elif child.tag == f"{W_TAG}sdt":
            # Content controls inside table cells
            for p_elem in child.iter(f"{W_TAG}p"):
                p_text = _extract_paragraph_text(p_elem)
                if p_text:
                    paragraphs.append(p_text)
    return "\n".join(paragraphs).strip()


def _get_cell_grid_span(tc_elem: ET.Element) -> int:
    tc_pr = tc_elem.find(f"{W_TAG}tcPr")
    if tc_pr is not None:
        grid_span = tc_pr.find(f"{W_TAG}gridSpan")
        if grid_span is not None:
            val = grid_span.attrib.get(f"{W_TAG}val") or grid_span.attrib.get("val")
            if val and val.isdigit():
                return max(1, int(val))
    return 1


def _is_vmerge_continuation(tc_elem: ET.Element) -> bool:
    """Return True if cell is a vertical merge continuation (not the start cell)."""
    tc_pr = tc_elem.find(f"{W_TAG}tcPr")
    if tc_pr is not None:
        v_merge = tc_pr.find(f"{W_TAG}vMerge")
        if v_merge is not None:
            val = v_merge.attrib.get(f"{W_TAG}val") or v_merge.attrib.get("val")
            return val != "restart"
    return False


def _parse_table_row(tr_elem: ET.Element) -> List[Dict[str, Any]]:
    """Return parsed cells for a <w:tr> with logical column ranges (accounting for gridSpan)."""
    cells: List[Dict[str, Any]] = []
    col_cursor = 0
    for tc in tr_elem.findall(f"{W_TAG}tc"):
        span = _get_cell_grid_span(tc)
        vmerge_cont = _is_vmerge_continuation(tc)
        text = "" if vmerge_cont else _extract_cell_text(tc)
        cells.append(
            {
                "col_start": col_cursor,
                "col_end": col_cursor + span,  # exclusive
                "span": span,
                "vmerge_cont": vmerge_cont,
                "text": text,
            }
        )
        col_cursor += span
    return cells


def _normalize_header_label(text: str) -> str:
    cleaned = re.sub(r"\s+", " ", text.translate(SMART_QUOTES_MAP)).strip().lower()
    cleaned = cleaned.strip(":*#-_ ")
    return cleaned


def _is_metadata_table(rows_cells: List[List[Dict[str, Any]]]) -> bool:
    """Heuristic safeguard to skip top metadata key-value tables."""
    if not rows_cells:
        return False
    # Check if the first row has an explicit 'script' header column -> NOT a metadata table
    first_row_headers = [_normalize_header_label(c["text"]) for c in rows_cells[0]]
    if any(h in ("script", "vo script", "voiceover script", "narration script") for h in first_row_headers):
        return False

    # Count how many first-column cells look like metadata keys
    meta_hits = 0
    non_empty_rows = 0
    for row in rows_cells[:10]:
        if not row:
            continue
        first_txt = _normalize_header_label(row[0]["text"])
        if not first_txt:
            continue
        non_empty_rows += 1
        if first_txt in METADATA_KEYS or any(first_txt.startswith(k) for k in ("video ", "vo ", "course ", "target ")):
            meta_hits += 1
    return non_empty_rows > 0 and meta_hits >= 2


def _is_section_banner_row(
    row_cells: List[Dict[str, Any]],
    script_cell: Dict[str, Any],
    script_text: str,
    header_col_count: int,
    script_col_idx: int,
) -> bool:
    """
    Detect section divider banner rows inside a script table (e.g. HOOK, SCREENCAST, INTRO,
    OUTRO, SUMMARY), whether horizontally merged across columns or placed in a single row.
    """
    stripped = script_text.strip()
    if not stripped:
        return False

    # 1. Horizontally merged banner spanning multiple columns (very common in Word templates)
    if script_cell["span"] >= 2 and header_col_count >= 3:
        # If it spans all or almost all columns, it's a banner/divider
        if script_cell["span"] >= max(2, header_col_count - 1):
            return True
        # Or if the whole row has only 1 cell in a multi-column table
        if len(row_cells) == 1:
            return True

    if len(row_cells) == 1 and header_col_count >= 3:
        return True

    # Normalize text for banner keyword comparison
    single_line = re.sub(r"\s+", " ", stripped)
    clean_banner = re.sub(r"^[\[\(\{\-\*•—–:\s]+|[\]\)\}\-\*•—–:\s]+$", "", single_line).strip()
    clean_lower = clean_banner.lower()

    # 2. Exact match against known e-learning section banner labels
    if clean_lower in BANNER_KEYWORDS:
        return True

    # 3. Regex match for section banners (e.g., "SECTION 1: Overview", "SCREENCAST 2", "PART 1")
    # Guard against real dialogue that happens to start with "Part 1..." by ensuring it's short
    # and lacks normal multi-word sentence structure.
    words = clean_banner.split()
    has_sentence_end = bool(re.search(r"[.?!]$", single_line))
    other_cells_empty = all(
        not c["text"].strip()
        for c in row_cells
        if not (c["col_start"] <= script_col_idx < c["col_end"])
    )

    if len(words) <= 6 and not has_sentence_end and BANNER_REGEX.match(clean_banner):
        if other_cells_empty or clean_banner.isupper() or script_cell["span"] >= 2:
            return True

    # 4. Short ALL-CAPS divider label with no sentence punctuation and empty sibling columns
    alpha_chars = [ch for ch in clean_banner if ch.isalpha()]
    if (
        alpha_chars
        and all(ch.isupper() for ch in alpha_chars)
        and len(words) <= 5
        and not has_sentence_end
        and other_cells_empty
    ):
        return True

    # 5. Repeated header row (e.g., when a multi-page Word table repeats its header row)
    if _normalize_header_label(single_line) in ("script", "vo script", "voiceover script"):
        return True

    return False


# Talking-head / narrative script non-spoken title, section header & cue matchers
TALKING_HEAD_TITLE_RE = re.compile(
    r"^(?:\(?[A-Z]+\)?\s*VIDEO\s*\||.*\(\d+(?:\.\d+)?\s*min(?:s|utes?)?\)\s*$)",
    re.IGNORECASE,
)
STAGE_DIRECTION_RE = re.compile(r"^(?:\[[^\]]+\]|\([^)]+\))$")
TALKING_HEAD_SECTION_LABELS = BANNER_KEYWORDS | {
    "note",
    "notes",
    "visuals",
    "voice actor notes",
    "vo notes",
    "pronunciation notes",
    "production notes",
    "lower third",
    "on screen text",
    "on-screen text",
    "talking head",
    "talking-head",
}
TALKING_HEAD_TIMED_HEADER_RE = re.compile(
    r"^(?:hook|body|wrap[\s\-]?up|intro|introduction|outro|conclusion|key takeaways|takeaways|"
    r"cta|call to action|b[\s\-]?roll|visuals?|notes?|summary|recap|overview|closing|opening)"
    r"(?:\s*\(\s*\d+[:.\d]*\s*(?:s|sec|secs|m|min|mins|minutes?)?\s*\)|\s*[:\-–—]\s*\d.*)?$",
    re.IGNORECASE,
)


def _get_paragraph_style(p_elem: ET.Element) -> str:
    """Return the Word paragraph style name (e.g. 'Heading1', 'Title', 'Normal') if present."""
    p_pr = p_elem.find(f"{W_TAG}pPr")
    if p_pr is not None:
        p_style = p_pr.find(f"{W_TAG}pStyle")
        if p_style is not None:
            return (p_style.attrib.get(f"{W_TAG}val") or p_style.attrib.get("val") or "").strip()
    return ""


def _is_heading_style(style_val: str) -> bool:
    s = style_val.strip().lower()
    if not s:
        return False
    return s.startswith("heading") or s in ("title", "subtitle")


def _is_non_spoken_narrative_line(text: str, style_val: str = "") -> bool:
    """
    Return True for non-spoken titles, section labels, stage directions, or short
    Word Heading paragraphs in talking-head / narrative .docx scripts.
    Always preserves genuine spoken sentences (including short ones ending with .?!).
    """
    single_line = re.sub(r"\s+", " ", text.translate(SMART_QUOTES_MAP)).strip()
    if not single_line:
        return True

    # 1. Top title / category banners (e.g. "(WHY) VIDEO | ... (4 min)")
    if TALKING_HEAD_TITLE_RE.match(single_line):
        return True

    # 2. Pure bracketed or parenthetical stage directions (e.g. "[Cut to B-roll]", "(Pause)")
    if STAGE_DIRECTION_RE.match(single_line):
        return True

    # 3. Standalone section labels (e.g. "Hook", "Body", "Wrap-Up", "Key Takeaways", "CTA", "Notes")
    clean_label = re.sub(r"^[\[\(\{\-\*•—–:\s]+|[\]\)\}\-\*•—–:\s]+$", "", single_line).strip()
    clean_lower = clean_label.lower()
    if clean_lower in TALKING_HEAD_SECTION_LABELS:
        return True
    if TALKING_HEAD_TIMED_HEADER_RE.match(clean_label):
        return True

    # 4. Short Word Heading paragraphs (<= 3 words without terminal sentence punctuation .?!)
    has_terminal_punct = bool(re.search(r'[.?!]["\')\]]*$', single_line))
    words = single_line.split()
    if _is_heading_style(style_val) and len(words) <= 3 and not has_terminal_punct:
        return True

    # Keep all genuine spoken paragraphs (including short sentences like "It's the data.")
    return False


def _iter_body_paragraphs(body: ET.Element) -> List[ET.Element]:
    """
    Collect body-level <w:p> elements in document order (direct body children and
    paragraphs inside top-level content controls <w:sdt>), excluding paragraphs inside tables.
    """
    paragraphs: List[ET.Element] = []

    def _collect(container: ET.Element) -> None:
        for child in container:
            if child.tag == f"{W_TAG}p":
                paragraphs.append(child)
            elif child.tag == f"{W_TAG}sdt":
                sdt_content = child.find(f"{W_TAG}sdtContent")
                if sdt_content is not None:
                    _collect(sdt_content)
            # Explicitly skip <w:tbl> so metadata banner tables are not read as spoken paragraphs

    _collect(body)
    return paragraphs


def parse_docx_bytes(data: bytes, filename: str = "script.docx") -> ScriptParseResult:
    """
    Parse a .docx e-learning script directly via zipfile + xml.etree.ElementTree.
    Automatic layout detection:
      1. VSB / Table layout: locates multi-row tables with a 'Script' column header
         (case-insensitive) and extracts only dialogue cells, skipping metadata tables,
         voice-actor notes, other columns, and section divider banners.
      2. Talking-Head / Narrative layout: when no multi-row dialogue/narration table is
         present (or only a 1-2 row metadata banner table), extracts spoken paragraphs
         from the document body while filtering out video title banners, section headers
         (Hook, Body, Wrap-Up, etc.), stage directions, and short Word headings.
    """
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise ValueError(f"Invalid .docx file (not a valid ZIP archive): {exc}") from exc

    with zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("Invalid .docx file: missing word/document.xml.")
        xml_bytes = zf.read("word/document.xml")

    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError as exc:
        raise ValueError(f"Failed to parse word/document.xml: {exc}") from exc

    body = root.find(f"{W_TAG}body")
    if body is None:
        raise ValueError("Invalid .docx file: missing <w:body> element.")

    # Gather tables in document order (direct body children first, plus tables inside SDTs)
    tables: List[ET.Element] = []
    seen_ids: set[int] = set()
    for elem in body.iter(f"{W_TAG}tbl"):
        # Skip nested sub-tables inside cells of an already-visited table
        if id(elem) in seen_ids:
            continue
        tables.append(elem)
        for sub in elem.iter(f"{W_TAG}tbl"):
            seen_ids.add(id(sub))

    extracted_rows: List[str] = []
    skipped_banners: List[str] = []
    warnings: List[str] = []
    tables_matched = 0

    for tbl in tables:
        tr_elems = tbl.findall(f"{W_TAG}tr")
        # Require a multi-row table (skip 1-2 row metadata/title banners)
        if len(tr_elems) <= 2:
            continue

        parsed_rows = [_parse_table_row(tr) for tr in tr_elems]
        if _is_metadata_table(parsed_rows):
            continue

        # Search the first up to 3 rows for a header row containing a "Script" column
        header_row_idx: Optional[int] = None
        script_col_idx: Optional[int] = None
        header_col_count = 0

        for r_idx, row_cells in enumerate(parsed_rows[:3]):
            if not row_cells:
                continue
            # Prefer exact "script" match first
            found_col: Optional[int] = None
            for cell in row_cells:
                label = _normalize_header_label(cell["text"])
                if label == "script":
                    found_col = cell["col_start"]
                    break
            if found_col is None:
                for cell in row_cells:
                    label = _normalize_header_label(cell["text"])
                    if label in ("vo script", "voiceover script", "narration script", "audio script"):
                        found_col = cell["col_start"]
                        break
            if found_col is not None:
                header_row_idx = r_idx
                script_col_idx = found_col
                header_col_count = max(c["col_end"] for c in row_cells)
                break

        if header_row_idx is None or script_col_idx is None:
            continue

        tables_matched += 1

        # Extract dialogue rows below the header row
        for row_cells in parsed_rows[header_row_idx + 1 :]:
            if not row_cells:
                continue

            # Find cell covering script_col_idx
            script_cell: Optional[Dict[str, Any]] = None
            for cell in row_cells:
                if cell["col_start"] <= script_col_idx < cell["col_end"]:
                    script_cell = cell
                    break

            # Handle single-cell merged banner rows that don't carry an explicit gridSpan
            if script_cell is None:
                if len(row_cells) == 1 and row_cells[0]["text"].strip():
                    skipped_banners.append(re.sub(r"\s+", " ", row_cells[0]["text"].strip()))
                continue

            cell_text = script_cell["text"].strip()
            if not cell_text:
                continue

            if _is_section_banner_row(
                row_cells=row_cells,
                script_cell=script_cell,
                script_text=cell_text,
                header_col_count=header_col_count,
                script_col_idx=script_col_idx,
            ):
                skipped_banners.append(re.sub(r"\s+", " ", cell_text))
                continue

            extracted_rows.append(cell_text)

    # Automatic layout detection: if no multi-row dialogue/narration table yielded dialogue,
    # fall back to Talking-Head / Narrative paragraph extraction from <w:body>.
    layout_mode = "vsb_table"
    if tables_matched == 0 or not extracted_rows:
        narrative_paragraphs: List[str] = []
        narrative_skipped: List[str] = []

        for p_elem in _iter_body_paragraphs(body):
            p_text = _extract_paragraph_text(p_elem)
            if not p_text:
                continue
            style_val = _get_paragraph_style(p_elem)

            # Handle soft line breaks (<w:br/>) inside a paragraph so a header line
            # above spoken text doesn't discard the spoken line
            lines = [ln.strip() for ln in p_text.split("\n") if ln.strip()]
            if len(lines) > 1:
                kept_lines: List[str] = []
                for ln in lines:
                    if _is_non_spoken_narrative_line(ln, style_val=style_val):
                        narrative_skipped.append(ln)
                    else:
                        kept_lines.append(ln)
                if kept_lines:
                    narrative_paragraphs.append(" ".join(kept_lines))
            else:
                if _is_non_spoken_narrative_line(lines[0], style_val=style_val):
                    narrative_skipped.append(lines[0])
                else:
                    narrative_paragraphs.append(lines[0])

        if narrative_paragraphs:
            layout_mode = "talking_head"
            extracted_rows = narrative_paragraphs
            skipped_banners = narrative_skipped
        else:
            warnings.append(
                "No dialogue table or spoken paragraphs were found in this .docx file. "
                "Verify the script contains either a 'Script' table column or spoken narrative paragraphs."
            )

    full_text = "\n\n".join(extracted_rows)
    tokens = tokenize_text(full_text)
    return ScriptParseResult(
        text=full_text,
        word_count=len(tokens),
        source_type="docx",
        filename=filename,
        rows_extracted=len(extracted_rows),
        tables_matched=tables_matched,
        layout_mode=layout_mode,
        skipped_banners=skipped_banners,
        warnings=warnings,
    )


def parse_text_script(text: str, source_type: str = "text", filename: str = "") -> ScriptParseResult:
    cleaned = text.translate(SMART_QUOTES_MAP).strip()
    tokens = tokenize_text(cleaned)
    return ScriptParseResult(
        text=cleaned,
        word_count=len(tokens),
        source_type=source_type,
        filename=filename,
        rows_extracted=len([ln for ln in cleaned.splitlines() if ln.strip()]),
        tables_matched=0,
        skipped_banners=[],
        warnings=[],
    )


# ---------------------------------------------------------------------------
# Normalization, Noise Filtering & 3-Tier Diff Engine
# ---------------------------------------------------------------------------

DECIMAL_DOT_RE = re.compile(r"(?<=\d)\.(?=\d)")

NUMBER_WORDS: Dict[str, str] = {
    "zero": "0",
    "one": "1",
    "two": "2",
    "three": "3",
    "four": "4",
    "five": "5",
    "six": "6",
    "seven": "7",
    "eight": "8",
    "nine": "9",
    "ten": "10",
    "eleven": "11",
    "twelve": "12",
    "thirteen": "13",
    "fourteen": "14",
    "fifteen": "15",
    "sixteen": "16",
    "seventeen": "17",
    "eighteen": "18",
    "nineteen": "19",
    "twenty": "20",
    "thirty": "30",
    "forty": "40",
    "fifty": "50",
    "sixty": "60",
    "seventy": "70",
    "eighty": "80",
    "ninety": "90",
    "hundred": "100",
}

# Known technical acronym / phonetic transcription variants (classified as Orange MINOR / PRONUNCIATION)
KNOWN_PHONETIC_VARIANTS: Dict[str, set[str]] = {
    "yaml": {"viaml", "yamel", "yammel", "jamel", "yamal", "yamil"},
    "json": {"jason", "jaysen", "jayson"},
    "sql": {"sequel", "squeal"},
    "gui": {"gooey"},
    "pypi": {"piepie", "pipi", "pipie"},
    "nginx": {"enginex", "injinx"},
    "kubectl": {"kubecontrol", "cubecuddle", "kubectrl", "cubecontrol"},
    "oauth": {"ohauth", "oath"},
    "regex": {"regexe", "regx"},
    "cli": {"seeali", "clee"},
    "azure": {"azur", "azura", "ajure", "ashure"},
    "klaviyo": {"clavio", "klavio", "claviyo"},
}


def normalize_word(word: str) -> str:
    """
    Normalize a word token for comparison:
    - Convert curly apostrophes to straight apostrophes
    - Lowercase
    - Strip punctuation except internal apostrophes (e.g., don't, it's, user's)
    - Map basic number words (zero-twenty, thirty, forty, fifty, ..., hundred) to digits
    """
    w = word.translate(SMART_QUOTES_MAP).lower()
    # Keep alphanumeric characters and apostrophes
    w = re.sub(r"[^a-z0-9']", "", w)
    # Strip leading/trailing apostrophes (e.g. 'hello' -> hello) while keeping contractions
    w = w.strip("'")
    if w in NUMBER_WORDS:
        return NUMBER_WORDS[w]
    return w


def tokenize_text(text: str) -> List[Token]:
    """
    Tokenize script text into normalized tokens while preserving raw display forms.
    - Normalizes decimal dots between digits (e.g., 5.0 -> 5 0, 4.62 -> 4 62)
    - Splits on whitespace, dashes (em/en/hyphen), and slashes so 'real-time' and 'real time' align
    """
    cleaned = DECIMAL_DOT_RE.sub(" ", text.translate(SMART_QUOTES_MAP))
    raw_pieces = re.split(r"[\s\-\u2013\u2014/]+", cleaned)
    tokens: List[Token] = []
    for piece in raw_pieces:
        if not piece:
            continue
        norm = normalize_word(piece)
        if norm:
            display = re.sub(r"^[^\w']+|[^\w']+$", "", piece) or norm
            tokens.append(Token(raw=display, norm=norm))
    return tokens


def tokenize_whisper_words(raw_words: List[Dict[str, Any]]) -> List[Token]:
    """
    Convert faster-whisper word-level entries ({word, start, end}) into normalized Tokens.
    Handles decimal splits (5.0 -> 5 0) and multi-part hyphenated words returned as a single token.
    """
    tokens: List[Token] = []
    for entry in raw_words:
        word_str = str(entry.get("word", "")).translate(SMART_QUOTES_MAP).strip()
        start = float(entry.get("start", 0.0) or 0.0)
        end = float(entry.get("end", start) or start)
        if not word_str:
            continue
        word_str = DECIMAL_DOT_RE.sub(" ", word_str)
        pieces = re.split(r"[\s\-\u2013\u2014/]+", word_str)
        valid_pieces = [(p, normalize_word(p)) for p in pieces if normalize_word(p)]
        if not valid_pieces:
            continue
        n = len(valid_pieces)
        dur = max(0.0, end - start)
        for idx, (piece, norm) in enumerate(valid_pieces):
            sub_start = start + (dur * idx / n)
            sub_end = start + (dur * (idx + 1) / n)
            display = re.sub(r"^[^\w']+|[^\w']+$", "", piece) or norm
            tokens.append(Token(raw=display, norm=norm, start=sub_start, end=sub_end))
    return tokens


def format_timestamp(seconds: Optional[float]) -> str:
    """Format seconds as [MM:SS.s] (e.g. 75.34 -> [01:15.3])."""
    if seconds is None or seconds < 0:
        seconds = 0.0
    total_tenths = int(round(seconds * 10))
    minutes, rem_tenths = divmod(total_tenths, 600)
    secs = rem_tenths / 10.0
    return f"[{minutes:02d}:{secs:04.1f}]"


def _joined_norm(tokens: List[Token]) -> str:
    """Join normalized token text with all spaces removed for compound/CamelCase comparison."""
    return "".join(t.norm for t in tokens)


def _is_compound_spacing_match(script_slice: List[Token], vo_slice: List[Token]) -> bool:
    """
    Return True when joining tokens without spaces makes expected and spoken phrases identical
    (e.g., 'set up' == 'setup', 'life cycle' == 'lifecycle', 'EvaluateStaging' == 'evaluate staging',
    'productionTag' == 'production tag', 'systemPromptFile' == 'system prompt file',
    'DeployProduction' == 'deploy production').
    """
    if not script_slice or not vo_slice:
        return False
    return _joined_norm(script_slice) == _joined_norm(vo_slice)


def _split_compound_matches_in_replace(
    script_tokens: List[Token],
    vo_tokens: List[Token],
    i1: int,
    i2: int,
    j1: int,
    j2: int,
) -> List[Tuple[str, int, int, int, int]]:
    """
    Inspect a 'replace' opcode and split out any compound/CamelCase/space-joined matches
    (whole span, or leading/trailing compound sub-spans) so adjacent harmless spacing
    differences never mask or merge with real word mistakes (e.g. 'set up lab' -> 'setup tab').
    Returns a list of sub-opcodes with tag in {'compound_match', 'replace', 'delete', 'insert'}.
    """
    result_prefix: List[Tuple[str, int, int, int, int]] = []
    result_suffix: List[Tuple[str, int, int, int, int]] = []

    cur_i1, cur_i2, cur_j1, cur_j2 = i1, i2, j1, j2

    # Greedily peel smallest compound-equal prefixes first (so adjacent CamelCase terms
    # like 'productionTag systemPromptFile' split cleanly into individual entries)
    progressed = True
    while progressed and cur_i1 < cur_i2 and cur_j1 < cur_j2:
        progressed = False
        max_s = min(5, cur_i2 - cur_i1)
        max_v = min(5, cur_j2 - cur_j1)
        for s_len in range(1, max_s + 1):
            for v_len in range(1, max_v + 1):
                if _is_compound_spacing_match(
                    script_tokens[cur_i1 : cur_i1 + s_len],
                    vo_tokens[cur_j1 : cur_j1 + v_len],
                ):
                    result_prefix.append(("compound_match", cur_i1, cur_i1 + s_len, cur_j1, cur_j1 + v_len))
                    cur_i1 += s_len
                    cur_j1 += v_len
                    progressed = True
                    break
            if progressed:
                break

    # Greedily peel compound-equal suffixes
    progressed = True
    while progressed and cur_i1 < cur_i2 and cur_j1 < cur_j2:
        progressed = False
        max_s = min(5, cur_i2 - cur_i1)
        max_v = min(5, cur_j2 - cur_j1)
        for s_len in range(1, max_s + 1):
            for v_len in range(1, max_v + 1):
                if _is_compound_spacing_match(
                    script_tokens[cur_i2 - s_len : cur_i2],
                    vo_tokens[cur_j2 - v_len : cur_j2],
                ):
                    result_suffix.insert(0, ("compound_match", cur_i2 - s_len, cur_i2, cur_j2 - v_len, cur_j2))
                    cur_i2 -= s_len
                    cur_j2 -= v_len
                    progressed = True
                    break
            if progressed:
                break

    middle: List[Tuple[str, int, int, int, int]] = []
    if cur_i1 < cur_i2 and cur_j1 < cur_j2:
        if _is_compound_spacing_match(script_tokens[cur_i1:cur_i2], vo_tokens[cur_j1:cur_j2]):
            middle.append(("compound_match", cur_i1, cur_i2, cur_j1, cur_j2))
        else:
            middle.append(("replace", cur_i1, cur_i2, cur_j1, cur_j2))
    elif cur_i1 < cur_i2:
        middle.append(("delete", cur_i1, cur_i2, cur_j1, cur_j2))
    elif cur_j1 < cur_j2:
        middle.append(("insert", cur_i1, cur_i2, cur_j1, cur_j2))

    return result_prefix + middle + result_suffix


def _is_all_caps_acronym(raw_token: str) -> bool:
    """Return True if raw_token is a genuine ALL-CAPS acronym of 2+ letters (e.g., YAML, SQL, API)."""
    alpha = [ch for ch in raw_token if ch.isalpha()]
    return len(alpha) >= 2 and all(ch.isupper() for ch in alpha)


def _phonetic_key(word: str) -> str:
    """
    Lightweight Metaphone/Soundex-style consonant skeleton for detecting phonetic
    transcription variants of the same intended word (e.g. Klaviyo -> Clavio,
    Azure -> Azur, Kubernetes -> Cubernetis) while keeping distinct consonants
    separate (e.g. stage != state, lab != tab, controlled != control).
    """
    w = re.sub(r"[^a-z]", "", word.lower())
    if not w:
        return ""
    # Common phonetic digraph normalizations
    w = w.replace("ph", "f").replace("ck", "k").replace("qu", "kw")
    w = re.sub(r"^kn", "n", w)
    w = re.sub(r"^wr", "r", w)
    w = re.sub(r"^wh", "w", w)
    w = re.sub(r"c(?=[eiy])", "s", w)
    w = w.replace("c", "k").replace("q", "k")
    w = w.replace("x", "ks").replace("sh", "X").replace("ch", "X").replace("th", "T")
    # Preserve leading sound (vowel or consonant) so e.g. approve != improve and lab != tab
    first = w[0]
    rest = w[1:]
    # Drop silent trailing 'e' and non-initial vowels/semivowels (y, h)
    rest = re.sub(r"[aeiouyh]", "", rest)
    # Collapse adjacent duplicate consonants
    skeleton = first + rest
    deduped = re.sub(r"(.)\1+", r"\1", skeleton)
    return deduped


def _is_single_interior_vowel_swap(a: str, b: str) -> bool:
    """Return True if same-length words differ only by swapping interior vowel(s) (e.g. port/part, stack/stock)."""
    if len(a) != len(b):
        return False
    vowels = set("aeiou")
    diffs = [(ca, cb) for ca, cb in zip(a, b) if ca != cb]
    return bool(diffs) and all(ca in vowels and cb in vowels for ca, cb in diffs)


def _is_minor_inflection(a: str, b: str) -> bool:
    """
    Return True ONLY for minor singular/plural or silent-e '-d' inflection on an identical stem
    (e.g. trigger -> triggers, policy -> policies, configure -> configured).
    Explicitly excludes distinct base/doubled-consonant pairs like controlled -> control.
    """
    short, long_ = (a, b) if len(a) <= len(b) else (b, a)
    if len(short) < 4:
        return False
    # Exact plural -s / -es / -ies
    if long_ == short + "s":
        return True
    if long_ == short + "es" and short.endswith(("s", "x", "z", "ch", "sh", "o")):
        return True
    if short.endswith("y") and len(short) >= 5 and long_ == short[:-1] + "ies":
        return True
    # Exact silent-e + 'd' (e.g. configure -> configured, enable -> enabled, update -> updated)
    # Does NOT match 'control' -> 'controlled' (doubled consonant 'l' + 'ed').
    if len(short) >= 5 and short.endswith("e") and long_ == short + "d":
        return True
    return False


def _classify_replace_severity(script_slice: List[Token], vo_slice: List[Token]) -> Tuple[str, str]:
    """
    Classify a 'replace' mismatch into:
      - ('MINOR', 'Pronunciation / phonetic variant') [ORANGE]:
          * Known technical acronym/brand phonetic spellings (YAML -> VIAML, Azure -> Azur,
            Klaviyo -> Clavio, kubectl -> cube control)
          * ALL-CAPS acronyms with close phonetic transcription
          * Identical-stem singular/plural or silent-e '+d' inflections (trigger -> triggers,
            configure -> configured)
          * Non-short phonetic skeleton matches (max_len >= 5, min_len >= 4, same initial sound,
            high similarity, not a simple vowel-swap English word pair)
      - ('CRITICAL', 'Wrong word') [RED]:
          * Short-word substitutions (<= 4 letters: lab -> tab, port -> part, pull -> push, role -> rule)
          * Distinct real words (stage -> state, start -> stop, controlled -> control, approve -> improve)
    """
    s_joined = _joined_norm(script_slice)
    v_joined = _joined_norm(vo_slice)

    # 1. Explicit curated tech acronym / proper-noun phonetic variants
    if s_joined in KNOWN_PHONETIC_VARIANTS and v_joined in KNOWN_PHONETIC_VARIANTS[s_joined]:
        return "MINOR", "Pronunciation / phonetic variant"

    # 2. ALL-CAPS acronym in script with close phonetic/orthographic Whisper transcription (e.g., YAML -> VIAML)
    if len(script_slice) == 1 and _is_all_caps_acronym(script_slice[0].raw):
        ratio = difflib.SequenceMatcher(None, s_joined, v_joined).ratio()
        if ratio >= 0.55:
            return "MINOR", "Pronunciation / phonetic variant"

    # 3. Single-word checks
    if len(script_slice) == 1 and len(vo_slice) == 1:
        s_word = script_slice[0].norm
        v_word = vo_slice[0].norm

        # Never downgrade short words (<= 4 letters on both sides, e.g., lab/tab, port/part, role/rule, pull/push)
        if max(len(s_word), len(v_word)) <= 4:
            return "CRITICAL", "Wrong word"

        # Identical-stem minor plural / silent-e '+d' inflection (trigger -> triggers, configure -> configured)
        if _is_minor_inflection(s_word, v_word):
            return "MINOR", "Pronunciation / inflection variant"

        # Phonetic consonant-skeleton match for non-short words (e.g. Azure -> Azur, Klaviyo -> Clavio)
        if min(len(s_word), len(v_word)) >= 4 and max(len(s_word), len(v_word)) >= 5:
            sk_s = _phonetic_key(s_word)
            sk_v = _phonetic_key(v_word)
            if sk_s and sk_s == sk_v:
                ratio = difflib.SequenceMatcher(None, s_word, v_word).ratio()
                is_capitalized_term = bool(script_slice[0].raw and script_slice[0].raw[0].isupper())
                # Avoid downgrading lowercase English interior-vowel word swaps (e.g. stack/stock, track/truck, model/modal)
                if ratio >= 0.72 and (not _is_single_interior_vowel_swap(s_word, v_word) or is_capitalized_term):
                    return "MINOR", "Pronunciation / phonetic variant"

    # Default: every real spoken word substitution is CRITICAL (RED)
    return "CRITICAL", "Wrong word"


def compute_diff(
    script_tokens: List[Token],
    vo_tokens: List[Token],
    context_window: int = 5,
) -> Dict[str, Any]:
    """
    Compare normalized script tokens against transcribed VO tokens using
    difflib.SequenceMatcher with smart noise filtering & 3-tier severity:
      - Auto-ignores harmless compound/CamelCase/spacing matches (e.g. EvaluateStaging == evaluate staging,
        set up == setup) and number/decimal normalization (5.0 == 5 0, eight == 8), storing them in
        'minor_formatting' for optional toggleable inspection.
      - CRITICAL: real word substitutions (replace) and omitted words (delete / MISSED)
      - EXTRA: unscripted spoken words (insert / EXTRA)
      - MINOR: close phonetic/acronym spellings (e.g., YAML -> VIAML)
    """
    script_norms = [t.norm for t in script_tokens]
    vo_norms = [t.norm for t in vo_tokens]

    matcher = difflib.SequenceMatcher(None, script_norms, vo_norms, autojunk=False)
    raw_opcodes = matcher.get_opcodes()

    # Expand 'replace' opcodes to peel off compound/CamelCase spacing matches cleanly
    opcodes: List[Tuple[str, int, int, int, int]] = []
    for tag, i1, i2, j1, j2 in raw_opcodes:
        if tag == "replace":
            opcodes.extend(_split_compound_matches_in_replace(script_tokens, vo_tokens, i1, i2, j1, j2))
        else:
            opcodes.append((tag, i1, i2, j1, j2))

    mismatches: List[MismatchItem] = []
    minor_formatting: List[Dict[str, Any]] = []
    inline_segments: List[Dict[str, Any]] = []
    counts = {
        "CRITICAL": 0,
        "CHANGED": 0,
        "CRITICAL_CHANGED": 0,
        "MISSED": 0,
        "EXTRA": 0,
        "MINOR": 0,
    }
    matched_script_words = 0

    for tag, i1, i2, j1, j2 in opcodes:
        if tag == "equal":
            matched_script_words += (i2 - i1)
            # Track raw formatting-only differences (e.g., 'eight' vs '8') for optional toggle
            # while emitting clean inline text.
            seg_buf: List[str] = []
            seg_start = vo_tokens[j1].start if j1 < len(vo_tokens) else None
            for offset in range(i2 - i1):
                st = script_tokens[i1 + offset]
                vt = vo_tokens[j1 + offset]
                if st.raw.lower() != vt.raw.lower() and (st.raw.lower() in NUMBER_WORDS or vt.raw.lower() in NUMBER_WORDS):
                    if seg_buf:
                        inline_segments.append({"type": "equal", "text": " ".join(seg_buf), "start": seg_start})
                        seg_buf = []
                    ts_val = float(vt.start or 0.0)
                    fmt_entry = {
                        "id": len(minor_formatting) + 1,
                        "category": "number",
                        "timestamp": round(ts_val, 2),
                        "timestamp_formatted": format_timestamp(ts_val),
                        "script_text": st.raw,
                        "vo_text": vt.raw,
                    }
                    minor_formatting.append(fmt_entry)
                    inline_segments.append(
                        {
                            "type": "IGNORED_FORMATTING",
                            "category": "number",
                            "timestamp": fmt_entry["timestamp"],
                            "timestamp_formatted": fmt_entry["timestamp_formatted"],
                            "script_text": st.raw,
                            "vo_text": vt.raw,
                        }
                    )
                    seg_start = vo_tokens[j1 + offset + 1].start if (j1 + offset + 1) < len(vo_tokens) else None
                else:
                    seg_buf.append(st.raw)
            if seg_buf:
                inline_segments.append({"type": "equal", "text": " ".join(seg_buf), "start": seg_start})
            continue

        if tag == "compound_match":
            matched_script_words += (i2 - i1)
            ts_val = float(vo_tokens[j1].start or 0.0) if j1 < len(vo_tokens) else 0.0
            s_text = " ".join(t.raw for t in script_tokens[i1:i2])
            v_text = " ".join(t.raw for t in vo_tokens[j1:j2])
            fmt_entry = {
                "id": len(minor_formatting) + 1,
                "category": "spacing",
                "timestamp": round(ts_val, 2),
                "timestamp_formatted": format_timestamp(ts_val),
                "script_text": s_text,
                "vo_text": v_text,
            }
            minor_formatting.append(fmt_entry)
            inline_segments.append(
                {
                    "type": "IGNORED_FORMATTING",
                    "category": "spacing",
                    "timestamp": fmt_entry["timestamp"],
                    "timestamp_formatted": fmt_entry["timestamp_formatted"],
                    "script_text": s_text,
                    "vo_text": v_text,
                }
            )
            continue

        script_slice = script_tokens[i1:i2]
        vo_slice = vo_tokens[j1:j2]

        if tag == "replace":
            kind = "CHANGED"
            severity, reason = _classify_replace_severity(script_slice, vo_slice)
            ts = vo_tokens[j1].start if j1 < len(vo_tokens) else 0.0
            end_ts = vo_tokens[j2 - 1].end if j2 > j1 else ts
            counts["CHANGED"] += 1
            if severity == "CRITICAL":
                counts["CRITICAL"] += 1
                counts["CRITICAL_CHANGED"] += 1
            else:
                counts["MINOR"] += 1
        elif tag == "delete":
            kind = "MISSED"
            severity = "CRITICAL"
            reason = "Word omitted from VO"
            if j1 > 0 and (j1 - 1) < len(vo_tokens):
                ts = vo_tokens[j1 - 1].end if vo_tokens[j1 - 1].end is not None else vo_tokens[j1 - 1].start
            elif j1 < len(vo_tokens):
                ts = vo_tokens[j1].start
            else:
                ts = 0.0
            end_ts = ts
            counts["MISSED"] += 1
            counts["CRITICAL"] += 1
        elif tag == "insert":
            kind = "EXTRA"
            severity = "EXTRA"
            reason = "Unscripted extra word"
            ts = vo_tokens[j1].start if j1 < len(vo_tokens) else 0.0
            end_ts = vo_tokens[j2 - 1].end if j2 > j1 else ts
            counts["EXTRA"] += 1
        else:
            continue

        ts = float(ts or 0.0)
        end_ts = float(end_ts if end_ts is not None else ts)

        ctx_before_tokens = script_tokens[max(0, i1 - context_window) : i1]
        ctx_after_tokens = script_tokens[i2 : min(len(script_tokens), i2 + context_window)]

        item = MismatchItem(
            id=len(mismatches) + 1,
            kind=kind,
            severity=severity,
            tag=tag,
            timestamp=round(ts, 2),
            timestamp_formatted=format_timestamp(ts),
            end_timestamp=round(end_ts, 2),
            script_text=" ".join(t.raw for t in script_slice),
            vo_text=" ".join(t.raw for t in vo_slice),
            script_words=[t.raw for t in script_slice],
            vo_words=[t.raw for t in vo_slice],
            context_before=" ".join(t.raw for t in ctx_before_tokens),
            context_after=" ".join(t.raw for t in ctx_after_tokens),
            script_index=i1,
            vo_index=j1,
            reason=reason,
        )
        mismatches.append(item)

        inline_segments.append(
            {
                "type": kind,
                "severity": severity,
                "id": item.id,
                "timestamp": item.timestamp,
                "timestamp_formatted": item.timestamp_formatted,
                "script_text": item.script_text,
                "vo_text": item.vo_text,
            }
        )

    total_script = len(script_tokens)
    total_vo = len(vo_tokens)
    if total_script > 0:
        accuracy = round((matched_script_words / total_script) * 100.0, 1)
    elif total_vo == 0:
        accuracy = 100.0
    else:
        accuracy = 0.0

    return {
        "mismatches": [asdict(m) for m in mismatches],
        "minor_formatting": minor_formatting,
        "inline_segments": inline_segments,
        "summary": {
            "script_word_count": total_script,
            "vo_word_count": total_vo,
            "matched_word_count": matched_script_words,
            "accuracy_percent": accuracy,
            "total_mismatches": len(mismatches),
            "critical_count": counts["CRITICAL"],
            "critical_changed_count": counts["CRITICAL_CHANGED"],
            "changed_count": counts["CHANGED"],
            "missed_count": counts["MISSED"],
            "extra_count": counts["EXTRA"],
            "minor_count": counts["MINOR"],
            "ignored_formatting_count": len(minor_formatting),
        },
    }


# ---------------------------------------------------------------------------
# Faster-Whisper Model Cache, Bundled Model Discovery & Transcription Engine
# ---------------------------------------------------------------------------

MODEL_CACHE: Dict[str, Any] = {}
MODEL_LOCK = threading.Lock()

MODEL_REPO_IDS: Dict[str, str] = {
    "base.en": "Systran/faster-whisper-base.en",
    "small.en": "Systran/faster-whisper-small.en",
    "medium.en": "Systran/faster-whisper-medium.en",
    "large-v3": "Systran/faster-whisper-large-v3",
}

MODEL_ALLOW_PATTERNS = [
    "config.json",
    "preprocessor_config.json",
    "model.bin",
    "tokenizer.json",
    "vocabulary.*",
]


class JobCancelledError(Exception):
    """Raised when a running model download or transcription job is cancelled by the user."""


def get_cached_model_names() -> List[str]:
    with MODEL_LOCK:
        return list(MODEL_CACHE.keys())


def find_bundled_model_dir(model_name: str) -> Optional[Path]:
    """
    Check for a pre-bundled faster-whisper model directory (e.g., models/base.en inside
    PyInstaller's sys._MEIPASS, next to the executable, or next to vo_checker.py).
    """
    candidates: List[Path] = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "models" / model_name)
    try:
        candidates.append(Path(sys.executable).resolve().parent / "models" / model_name)
    except Exception:
        pass
    try:
        candidates.append(Path(__file__).resolve().parent / "models" / model_name)
    except Exception:
        pass

    for path in candidates:
        if path.is_dir() and (path / "model.bin").is_file():
            return path
    return None


def get_bundled_model_names() -> List[str]:
    return [name for name in SUPPORTED_MODELS if find_bundled_model_dir(name) is not None]


def check_whisper_available() -> Tuple[bool, Optional[str]]:
    try:
        import faster_whisper  # noqa: F401
        return True, None
    except Exception as exc:
        return False, str(exc)


def _make_download_tqdm_class(
    model_name: str,
    progress_cb=None,
    cancel_event: Optional[threading.Event] = None,
):
    """
    Build a tqdm-compatible progress class for huggingface_hub.snapshot_download that
    streams live download percentage & MB progress (mapped 5% -> 35%) into the UI and
    immediately aborts if cancel_event is triggered.
    """
    try:
        from tqdm.auto import tqdm as _BaseTqdm
    except Exception:
        _BaseTqdm = None

    last_emit = [0.0]

    def _emit_progress(done_bytes: float, total_bytes: float) -> None:
        if cancel_event is not None and cancel_event.is_set():
            raise JobCancelledError("Model download cancelled by user.")
        if not progress_cb or not total_bytes or total_bytes <= 0:
            return
        now = time.monotonic()
        ratio = min(1.0, max(0.0, done_bytes / total_bytes))
        if ratio < 1.0 and (now - last_emit[0]) < 0.2:
            return
        last_emit[0] = now
        done_mb = done_bytes / (1024 * 1024)
        total_mb = total_bytes / (1024 * 1024)
        pct = 5 + int(ratio * 30)  # 5% -> 35%
        progress_cb(
            "loading_model",
            f"Downloading {model_name}: {int(ratio * 100)}% ({done_mb:.0f} / {total_mb:.0f} MB)...",
            pct,
        )

    if _BaseTqdm is not None:

        class _LiveDownloadTqdm(_BaseTqdm):
            def __init__(self, *args: Any, **kwargs: Any) -> None:
                # Never write progress bars to console in GUI mode
                kwargs["disable"] = False
                kwargs["file"] = _NullConsoleStream()
                # huggingface_hub may pass 'name' kwarg; strip unknown kwargs safely
                kwargs.pop("name", None)
                super().__init__(*args, **kwargs)
                self._is_byte_bar = (
                    str(kwargs.get("unit", "")).upper().startswith("B")
                    or (self.total is not None and self.total >= 1_000_000)
                )
                if cancel_event is not None and cancel_event.is_set():
                    raise JobCancelledError("Model download cancelled by user.")

            def update(self, n: Any = 1) -> Any:
                if cancel_event is not None and cancel_event.is_set():
                    raise JobCancelledError("Model download cancelled by user.")
                res = super().update(n)
                if self._is_byte_bar and self.total and self.total > 0:
                    _emit_progress(float(self.n), float(self.total))
                return res

        return _LiveDownloadTqdm

    class _FallbackTqdm:
        _lock = threading.RLock()

        def __init__(self, *args: Any, **kwargs: Any) -> None:
            self.total = kwargs.get("total")
            self.n = kwargs.get("initial", 0) or 0
            self.desc = kwargs.get("desc", "")
            self.disable = kwargs.get("disable", False)
            self._is_byte_bar = (
                str(kwargs.get("unit", "")).upper().startswith("B")
                or (self.total is not None and self.total >= 1_000_000)
            )
            if cancel_event is not None and cancel_event.is_set():
                raise JobCancelledError("Model download cancelled by user.")

        @classmethod
        def get_lock(cls):
            return cls._lock

        @classmethod
        def set_lock(cls, lock) -> None:
            cls._lock = lock

        def update(self, n: float = 1) -> None:
            if cancel_event is not None and cancel_event.is_set():
                raise JobCancelledError("Model download cancelled by user.")
            self.n += n
            if self._is_byte_bar and self.total and self.total > 0:
                _emit_progress(float(self.n), float(self.total))

        def set_description(self, desc: str = "", refresh: bool = True) -> None:
            self.desc = desc

        def refresh(self) -> None:
            return None

        def close(self) -> None:
            return None

        def __enter__(self):
            return self

        def __exit__(self, *exc_info: Any) -> None:
            self.close()

    return _FallbackTqdm


def resolve_model_local_path(
    model_name: str,
    progress_cb=None,
    cancel_event: Optional[threading.Event] = None,
) -> str:
    """
    Resolve a local directory containing model.bin for model_name:
      1. Pre-bundled offline directory (sys._MEIPASS/models/<model_name> or ./models/<model_name>)
      2. Existing HuggingFace local cache (zero network round-trip)
      3. Standard HTTPS huggingface_hub.snapshot_download (Xet/hf_transfer disabled) with
         live 5% -> 35% MB progress and cancellation support.
    """
    if cancel_event is not None and cancel_event.is_set():
        raise JobCancelledError("Cancelled by user.")

    # 1. Check pre-bundled offline model directory first (instant offline run on Windows)
    bundled_dir = find_bundled_model_dir(model_name)
    if bundled_dir is not None:
        if progress_cb:
            progress_cb("loading_model", f"Loading bundled offline model {model_name}...", 25)
        return str(bundled_dir)

    repo_id = MODEL_REPO_IDS.get(model_name)
    if not repo_id:
        return model_name

    # Re-assert safe non-Xet HTTPS download environment before importing huggingface_hub
    os.environ["HF_HUB_DISABLE_XET"] = "1"
    os.environ["HF_HUB_ENABLE_HF_TRANSFER"] = "0"
    os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")
    os.environ.setdefault("HF_HUB_ETAG_TIMEOUT", "30")
    os.environ.setdefault("HF_HUB_DOWNLOAD_TIMEOUT", "60")

    try:
        from huggingface_hub import snapshot_download
    except ImportError as exc:
        raise RuntimeError(f"huggingface_hub is required to download {model_name}: {exc}") from exc

    # 2. Check if already cached locally in HF cache (instant, works offline)
    try:
        cached_path = snapshot_download(
            repo_id=repo_id,
            allow_patterns=MODEL_ALLOW_PATTERNS,
            local_files_only=True,
        )
        if cached_path and (Path(cached_path) / "model.bin").is_file():
            if progress_cb:
                progress_cb("loading_model", f"Found locally cached {model_name}; loading into memory...", 28)
            return cached_path
    except Exception:
        pass

    if cancel_event is not None and cancel_event.is_set():
        raise JobCancelledError("Model download cancelled by user.")

    # 3. Download via standard HTTPS with live MB progress (5% -> 35%)
    size_hint = SUPPORTED_MODELS[model_name]["size"]
    if progress_cb:
        progress_cb(
            "loading_model",
            f"Downloading {model_name} ({size_hint}) over HTTPS (first run only)...",
            6,
        )

    tqdm_cls = _make_download_tqdm_class(
        model_name=model_name,
        progress_cb=progress_cb,
        cancel_event=cancel_event,
    )
    try:
        local_dir = snapshot_download(
            repo_id=repo_id,
            allow_patterns=MODEL_ALLOW_PATTERNS,
            tqdm_class=tqdm_cls,
            local_files_only=False,
        )
    except JobCancelledError:
        raise
    except Exception as exc:
        raise RuntimeError(
            f"Failed to download Whisper model '{model_name}' from HuggingFace ({type(exc).__name__}: {exc}). "
            "Check your internet/proxy settings, or select the bundled offline 'base.en' model."
        ) from exc

    if cancel_event is not None and cancel_event.is_set():
        raise JobCancelledError("Model download cancelled by user.")

    return local_dir


def load_whisper_model(
    model_name: str,
    progress_cb=None,
    cancel_event: Optional[threading.Event] = None,
):
    """Load and cache a faster-whisper WhisperModel on CPU with compute_type='int8'."""
    ensure_safe_stdio()
    if model_name not in SUPPORTED_MODELS:
        raise ValueError(f"Unsupported model '{model_name}'. Choose from: {', '.join(SUPPORTED_MODELS)}")

    if cancel_event is not None and cancel_event.is_set():
        raise JobCancelledError("Cancelled by user.")

    with MODEL_LOCK:
        if model_name in MODEL_CACHE:
            if progress_cb:
                progress_cb("loading_model", f"Using cached {model_name} model in memory...", 35)
            return MODEL_CACHE[model_name]

    try:
        from faster_whisper import WhisperModel
    except Exception as exc:
        raise RuntimeError(
            f"Could not import faster-whisper ({type(exc).__name__}: {exc}). "
            "Please reinstall or run via Start_Mac.command / Start_Windows.bat."
        ) from exc

    local_model_path = resolve_model_local_path(
        model_name=model_name,
        progress_cb=progress_cb,
        cancel_event=cancel_event,
    )

    if progress_cb:
        progress_cb("loading_model", f"Initializing {model_name} on CPU (int8)...", 36)

    cpu_threads = max(1, min(os.cpu_count() or 4, 8))
    try:
        model = WhisperModel(
            local_model_path,
            device="cpu",
            compute_type="int8",
            cpu_threads=cpu_threads,
            local_files_only=True,
        )
    except Exception as exc:
        raise RuntimeError(
            f"Failed to initialize Whisper model '{model_name}' on CPU ({type(exc).__name__}: {exc})."
        ) from exc

    with MODEL_LOCK:
        MODEL_CACHE[model_name] = model

    if progress_cb:
        progress_cb("loading_model", f"Model {model_name} ready.", 38)
    return model


def transcribe_audio_file(
    audio_path: str,
    model_name: str,
    progress_cb=None,
    cancel_event: Optional[threading.Event] = None,
) -> Dict[str, Any]:
    """Run faster-whisper transcription with word timestamps, live progress, and cancel support."""
    model = load_whisper_model(model_name, progress_cb=progress_cb, cancel_event=cancel_event)

    if cancel_event is not None and cancel_event.is_set():
        raise JobCancelledError("Cancelled by user.")

    if progress_cb:
        progress_cb("transcribing", "Starting audio transcription (VAD + word timestamps)...", 40)

    segments_gen, info = model.transcribe(
        audio_path,
        beam_size=5,
        word_timestamps=True,
        vad_filter=True,
        condition_on_previous_text=False,
    )

    duration = float(getattr(info, "duration", 0.0) or 0.0)
    language = getattr(info, "language", "en")

    raw_words: List[Dict[str, Any]] = []
    transcript_parts: List[str] = []

    for segment in segments_gen:
        if cancel_event is not None and cancel_event.is_set():
            raise JobCancelledError("Transcription cancelled by user.")

        seg_text = (segment.text or "").strip()
        if seg_text:
            transcript_parts.append(seg_text)

        if getattr(segment, "words", None):
            for w in segment.words:
                raw_words.append(
                    {
                        "word": w.word,
                        "start": float(w.start),
                        "end": float(w.end),
                    }
                )
        elif seg_text:
            raw_words.append(
                {
                    "word": seg_text,
                    "start": float(segment.start),
                    "end": float(segment.end),
                }
            )

        if progress_cb and duration > 0:
            ratio = min(1.0, max(0.0, float(segment.end) / duration))
            pct = 40 + int(ratio * 55)  # 40% -> 95%
            progress_cb(
                "transcribing",
                f"Transcribing audio: {format_timestamp(segment.end)} / {format_timestamp(duration)} ({int(ratio * 100)}%)",
                pct,
            )

    return {
        "duration": round(duration, 2),
        "duration_formatted": format_timestamp(duration),
        "language": language,
        "transcript": " ".join(transcript_parts).strip(),
        "words": raw_words,
    }


# ---------------------------------------------------------------------------
# HTML Report Generator (Standalone, offline, printable)
# ---------------------------------------------------------------------------


def generate_html_report(result: Dict[str, Any]) -> str:
    """Generate a self-contained, styled HTML QC report suitable for sharing or archiving."""
    meta = result.get("meta", {})
    summary = result.get("summary", {})
    mismatches = result.get("mismatches", [])
    script_info = result.get("script", {})
    transcript = result.get("transcript", "")

    generated_at = html.escape(meta.get("generated_at", datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    script_name = html.escape(meta.get("script_name") or "Manual Script")
    audio_name = html.escape(meta.get("audio_name") or "VO Audio")
    model_name = html.escape(meta.get("model") or DEFAULT_MODEL)
    duration_fmt = html.escape(meta.get("duration_formatted") or "[00:00.0]")
    elapsed = meta.get("elapsed_seconds", 0)

    accuracy = summary.get("accuracy_percent", 0.0)
    total_mismatches = summary.get("total_mismatches", 0)
    critical_c = summary.get("critical_count", summary.get("changed_count", 0) + summary.get("missed_count", 0))
    extra_c = summary.get("extra_count", 0)
    minor_c = summary.get("minor_count", 0)
    ignored_c = summary.get("ignored_formatting_count", 0)
    script_wc = summary.get("script_word_count", 0)
    vo_wc = summary.get("vo_word_count", 0)

    acc_color = "#15803d" if accuracy >= 98 else ("#b45309" if accuracy >= 92 else "#b91c1c")

    rows_html: List[str] = []
    for m in mismatches:
        kind = m["kind"]
        severity = m.get("severity") or ("EXTRA" if kind == "EXTRA" else "CRITICAL")
        ts = html.escape(m["timestamp_formatted"])
        s_txt = html.escape(m.get("script_text", ""))
        v_txt = html.escape(m.get("vo_text", ""))
        before = html.escape(m.get("context_before", ""))
        after = html.escape(m.get("context_after", ""))

        if severity == "MINOR":
            badge_cls = "minor"
            badge_label = "PRONUNCIATION"
            row_cls = "row-minor"
            detail = (
                f'<div><span class="lbl">Script:</span> <span class="diff-minor">{s_txt}</span></div>'
                f'<div><span class="lbl">Spoken:</span> <span class="diff-minor">{v_txt}</span></div>'
            )
        elif kind == "CHANGED":
            badge_cls = "critical"
            badge_label = "WRONG WORD"
            row_cls = "row-critical"
            detail = (
                f'<div><span class="lbl">Script:</span> <span class="diff-critical">{s_txt}</span></div>'
                f'<div><span class="lbl">Spoken:</span> <span class="diff-critical-vo">{v_txt}</span></div>'
            )
        elif kind == "MISSED":
            badge_cls = "critical"
            badge_label = "MISSED"
            row_cls = "row-critical"
            detail = f'<div><span class="lbl">Omitted from VO:</span> <span class="diff-critical">{s_txt}</span></div>'
        else:
            badge_cls = "extra"
            badge_label = "EXTRA"
            row_cls = "row-extra"
            detail = f'<div><span class="lbl">Added in VO:</span> <span class="diff-extra">+{v_txt}</span></div>'

        ctx_html = ""
        if before or after:
            ctx_html = f'<div class="ctx">… {before} <strong>[…]</strong> {after} …</div>'

        rows_html.append(
            f"""
            <tr class="{row_cls}">
              <td class="col-num">{m['id']}</td>
              <td class="col-ts"><code>{ts}</code></td>
              <td class="col-type"><span class="badge badge-{badge_cls}">{badge_label}</span></td>
              <td class="col-detail">{detail}{ctx_html}</td>
            </tr>
            """
        )

    if rows_html:
        issues_section = f"""
        <table>
          <thead>
            <tr>
              <th>#</th>
              <th>Timestamp</th>
              <th>Severity / Type</th>
              <th>Discrepancy &amp; Context</th>
            </tr>
          </thead>
          <tbody>
            {''.join(rows_html)}
          </tbody>
        </table>
        """
    else:
        issues_section = """
        <div class="perfect-box">
          <strong>100% Match</strong> — No word-level discrepancies were detected between the script and voiceover.
        </div>
        """

    skipped_banners = script_info.get("skipped_banners", [])
    banners_note = ""
    if skipped_banners:
        banners_note = f"<p class='meta-sub'>Skipped section banners: {html.escape(', '.join(skipped_banners))}</p>"

    ignored_note = ""
    if ignored_c > 0:
        ignored_note = f"<p class='meta-sub'>Auto-ignored {ignored_c} harmless spacing/CamelCase/number formatting difference(s).</p>"

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>VO QC Report — {audio_name}</title>
  <style>
    * {{ box-sizing: border-box; }}
    body {{
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      color: #0f172a;
      background: #f8fafc;
      margin: 0;
      padding: 32px 20px;
      line-height: 1.5;
    }}
    .wrap {{
      max-width: 980px;
      margin: 0 auto;
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 14px;
      padding: 32px;
      box-shadow: 0 4px 20px rgba(15, 23, 42, 0.05);
    }}
    header {{
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      border-bottom: 1px solid #e2e8f0;
      padding-bottom: 20px;
      margin-bottom: 24px;
      gap: 16px;
      flex-wrap: wrap;
    }}
    h1 {{ margin: 0 0 6px 0; font-size: 22px; }}
    .meta {{ color: #475569; font-size: 13px; }}
    .meta strong {{ color: #0f172a; }}
    .meta-sub {{ color: #64748b; font-size: 12px; margin-top: 4px; }}
    .kpis {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
      gap: 12px;
      margin-bottom: 28px;
    }}
    .kpi {{
      background: #f8fafc;
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 14px 16px;
    }}
    .kpi-label {{ font-size: 12px; color: #64748b; text-transform: uppercase; letter-spacing: 0.04em; }}
    .kpi-val {{ font-size: 24px; font-weight: 700; margin-top: 4px; }}
    h2 {{ font-size: 16px; margin: 24px 0 12px; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 14px; }}
    th, td {{ text-align: left; padding: 12px 10px; border-bottom: 1px solid #e2e8f0; vertical-align: top; }}
    th {{ background: #f8fafc; font-size: 12px; text-transform: uppercase; color: #475569; letter-spacing: 0.04em; }}
    tr.row-critical td:first-child {{ border-left: 4px solid #b91c1c; }}
    tr.row-extra td:first-child {{ border-left: 4px solid #0284c7; }}
    tr.row-minor td:first-child {{ border-left: 4px solid #b45309; }}
    .col-num {{ width: 40px; color: #64748b; }}
    .col-ts {{ width: 105px; white-space: nowrap; }}
    .col-type {{ width: 145px; white-space: nowrap; }}
    code {{
      background: #f1f5f9;
      padding: 3px 7px;
      border-radius: 6px;
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 13px;
      color: #0f172a;
    }}
    .badge {{
      display: inline-block;
      padding: 3px 9px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 700;
      letter-spacing: 0.04em;
    }}
    .badge-critical {{ background: #fee2e2; color: #b91c1c; border: 1px solid #b91c1c; }}
    .badge-extra {{ background: #e0f2fe; color: #0369a1; border: 1px solid #38bdf8; }}
    .badge-minor {{ background: #fef3c7; color: #b45309; border: 1px solid #b45309; }}
    .lbl {{ font-size: 12px; color: #64748b; font-weight: 600; margin-right: 4px; }}
    .diff-critical {{ background: #fee2e2; color: #b91c1c; border: 1px solid #b91c1c; padding: 1px 6px; border-radius: 4px; font-weight: 700; }}
    .diff-critical-vo {{ background: #fee2e2; color: #b91c1c; border: 1px solid #b91c1c; padding: 1px 6px; border-radius: 4px; font-weight: 700; }}
    .diff-extra {{ background: #d1fae5; color: #065f46; border: 1px solid #6ee7b7; padding: 1px 6px; border-radius: 4px; font-weight: 600; }}
    .diff-minor {{ background: #fef3c7; color: #b45309; border: 1px solid #b45309; padding: 1px 6px; border-radius: 4px; font-weight: 600; }}
    .ctx {{ font-size: 12px; color: #64748b; margin-top: 6px; }}
    .perfect-box {{
      background: #f0fdf4;
      border: 1px solid #86efac;
      color: #166534;
      padding: 18px;
      border-radius: 10px;
    }}
    details {{
      margin-top: 18px;
      border: 1px solid #e2e8f0;
      border-radius: 10px;
      padding: 12px 16px;
      background: #f8fafc;
    }}
    summary {{ cursor: pointer; font-weight: 600; font-size: 14px; color: #1e293b; }}
    pre {{
      white-space: pre-wrap;
      word-wrap: break-word;
      font-family: inherit;
      font-size: 13px;
      color: #334155;
      margin: 12px 0 0;
      line-height: 1.6;
    }}
    footer {{
      margin-top: 28px;
      padding-top: 14px;
      border-top: 1px solid #e2e8f0;
      font-size: 12px;
      color: #94a3b8;
      text-align: center;
    }}
    @media print {{
      body {{ background: #fff; padding: 0; }}
      .wrap {{ box-shadow: none; border: none; padding: 0; }}
    }}
  </style>
</head>
<body>
  <div class="wrap">
    <header>
      <div>
        <h1>VO Script QC Report</h1>
        <div class="meta">
          <strong>Script:</strong> {script_name} &nbsp;|&nbsp;
          <strong>VO Audio:</strong> {audio_name} &nbsp;|&nbsp;
          <strong>Duration:</strong> {duration_fmt}
        </div>
        <div class="meta">
          <strong>Model:</strong> {model_name} (CPU int8) &nbsp;|&nbsp;
          <strong>Processed in:</strong> {elapsed}s &nbsp;|&nbsp;
          <strong>Generated:</strong> {generated_at}
        </div>
      </div>
    </header>

    <div class="kpis">
      <div class="kpi">
        <div class="kpi-label">Match Accuracy</div>
        <div class="kpi-val" style="color:{acc_color}">{accuracy}%</div>
      </div>
      <div class="kpi">
        <div class="kpi-label">Wrong / Missed Words</div>
        <div class="kpi-val" style="color:#b91c1c">{critical_c}</div>
      </div>
      <div class="kpi">
        <div class="kpi-label">Pronunciation / Extra</div>
        <div class="kpi-val" style="font-size:18px; margin-top:10px;">
          <span style="color:#b45309">{minor_c} pronunciation</span> ·
          <span style="color:#0369a1">{extra_c} extra</span>
        </div>
      </div>
      <div class="kpi">
        <div class="kpi-label">Words (Script / VO)</div>
        <div class="kpi-val" style="font-size:18px; margin-top:10px;">{script_wc} / {vo_wc}</div>
      </div>
    </div>

    <h2>Detected Discrepancies ({total_mismatches})</h2>
    {ignored_note}
    {issues_section}

    <details>
      <summary>Extracted Script Text ({script_wc} words)</summary>
      {banners_note}
      <pre>{html.escape(script_info.get('text', ''))}</pre>
    </details>

    <details>
      <summary>Transcribed VO Text ({vo_wc} words)</summary>
      <pre>{html.escape(transcript)}</pre>
    </details>

    <footer>Generated locally offline by {APP_NAME} v{APP_VERSION} · Build {APP_BUILD}</footer>
  </div>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# Zero-Dependency Multipart Form-Data Parser (Python 3.9 - 3.14+ safe)
# ---------------------------------------------------------------------------


def parse_multipart_form_data(
    content_type: str,
    body: bytes,
) -> Tuple[Dict[str, str], Dict[str, Dict[str, Any]]]:
    """
    Parse multipart/form-data request bodies without using deprecated/removed cgi module.
    Returns (fields_dict, files_dict) where files_dict[name] = {'filename': str, 'data': bytes}.
    """
    m = re.search(r'boundary=(?:"([^"]+)"|([^;\s]+))', content_type, re.IGNORECASE)
    if not m:
        raise ValueError("Missing multipart boundary in Content-Type header.")
    boundary_str = m.group(1) or m.group(2)
    boundary = ("--" + boundary_str).encode("latin-1")

    fields: Dict[str, str] = {}
    files: Dict[str, Dict[str, Any]] = {}

    parts = body.split(boundary)
    for part in parts[1:]:
        if part.startswith(b"--"):
            break
        if part.startswith(b"\r\n"):
            part = part[2:]
        elif part.startswith(b"\n"):
            part = part[1:]
        if part.endswith(b"\r\n"):
            part = part[:-2]
        elif part.endswith(b"\n"):
            part = part[:-1]

        header_end = part.find(b"\r\n\r\n")
        sep_len = 4
        if header_end == -1:
            header_end = part.find(b"\n\n")
            sep_len = 2
        if header_end == -1:
            continue

        raw_headers = part[:header_end].decode("utf-8", errors="replace")
        payload = part[header_end + sep_len :]

        disp_line = ""
        for line in raw_headers.splitlines():
            if line.lower().startswith("content-disposition:"):
                disp_line = line
                break

        name_match = re.search(r'name="([^"]+)"', disp_line)
        if not name_match:
            continue
        field_name = name_match.group(1)

        filename_match = re.search(r'filename="([^"]*)"', disp_line)
        if filename_match:
            raw_fname = filename_match.group(1)
            safe_fname = os.path.basename(raw_fname)
            files[field_name] = {
                "filename": safe_fname,
                "data": payload,
            }
        else:
            fields[field_name] = payload.decode("utf-8", errors="replace")

    return fields, files


# ---------------------------------------------------------------------------
# Async Job Store
# ---------------------------------------------------------------------------


class JobManager:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._jobs: Dict[str, Dict[str, Any]] = {}
        self._cancel_events: Dict[str, threading.Event] = {}

    def create(self) -> str:
        job_id = uuid.uuid4().hex[:12]
        with self._lock:
            self._cancel_events[job_id] = threading.Event()
            self._jobs[job_id] = {
                "job_id": job_id,
                "status": "running",
                "stage": "queued",
                "message": "Preparing QC analysis...",
                "progress": 2,
                "started_at": time.time(),
                "elapsed_seconds": 0.0,
                "result": None,
                "error": None,
            }
            # Keep memory tidy: retain at most last 20 jobs
            if len(self._jobs) > 20:
                oldest = sorted(self._jobs.items(), key=lambda kv: kv[1]["started_at"])[:-20]
                for old_id, _ in oldest:
                    self._jobs.pop(old_id, None)
                    self._cancel_events.pop(old_id, None)
        return job_id

    def get_cancel_event(self, job_id: str) -> Optional[threading.Event]:
        with self._lock:
            return self._cancel_events.get(job_id)

    def cancel(self, job_id: str) -> bool:
        with self._lock:
            ev = self._cancel_events.get(job_id)
            job = self._jobs.get(job_id)
            if not job:
                return False
            if ev is not None:
                ev.set()
            if job["status"] == "running":
                job["status"] = "cancelled"
                job["stage"] = "cancelled"
                job["message"] = "Cancelled by user."
                job["elapsed_seconds"] = round(time.time() - job["started_at"], 1)
            return True

    def update(self, job_id: str, stage: str, message: str, progress: int) -> None:
        with self._lock:
            job = self._jobs.get(job_id)
            if job and job["status"] == "running":
                job["stage"] = stage
                job["message"] = message
                job["progress"] = max(0, min(100, progress))
                job["elapsed_seconds"] = round(time.time() - job["started_at"], 1)

    def complete(self, job_id: str, result: Dict[str, Any]) -> None:
        with self._lock:
            job = self._jobs.get(job_id)
            if job and job["status"] != "cancelled":
                job["status"] = "done"
                job["stage"] = "done"
                job["message"] = "QC check complete!"
                job["progress"] = 100
                job["elapsed_seconds"] = round(time.time() - job["started_at"], 1)
                job["result"] = result

    def fail(self, job_id: str, error_msg: str) -> None:
        with self._lock:
            job = self._jobs.get(job_id)
            if job and job["status"] != "cancelled":
                job["status"] = "error"
                job["stage"] = "error"
                job["message"] = error_msg
                job["error"] = error_msg
                job["elapsed_seconds"] = round(time.time() - job["started_at"], 1)

    def get(self, job_id: str) -> Optional[Dict[str, Any]]:
        with self._lock:
            job = self._jobs.get(job_id)
            if not job:
                return None
            copy = dict(job)
            if copy["status"] == "running":
                copy["elapsed_seconds"] = round(time.time() - copy["started_at"], 1)
            return copy


JOBS = JobManager()


# ---------------------------------------------------------------------------
# Embedded Offline Single-Page Web UI
# ---------------------------------------------------------------------------

INDEX_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>VO Script QC Checker</title>
  <style>
    :root {
      --bg: #f1f5f9;
      --surface: #ffffff;
      --surface-soft: #f8fafc;
      --border: #e2e8f0;
      --border-strong: #cbd5e1;
      --text: #0f172a;
      --muted: #475569;
      --subtle: #64748b;
      --primary: #2563eb;
      --primary-hover: #1d4ed8;
      --primary-soft: #eff6ff;
      --critical-bg: #fee2e2;
      --critical-text: #b91c1c;
      --critical-border: #b91c1c;
      --extra-bg: #e0f2fe;
      --extra-text: #0369a1;
      --extra-border: #38bdf8;
      --extra-chip-bg: #d1fae5;
      --extra-chip-text: #065f46;
      --minor-bg: #fef3c7;
      --minor-text: #b45309;
      --minor-border: #b45309;
      --ok-bg: #f0fdf4;
      --ok-text: #166534;
      --ok-border: #86efac;
      --radius: 12px;
      --shadow: 0 2px 12px rgba(15, 23, 42, 0.06);
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
    }
    .topbar {
      background: var(--surface);
      border-bottom: 1px solid var(--border);
      padding: 14px 24px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      position: sticky;
      top: 0;
      z-index: 30;
    }
    .brand {
      display: flex;
      align-items: center;
      gap: 12px;
    }
    .logo {
      width: 36px;
      height: 36px;
      border-radius: 10px;
      background: linear-gradient(135deg, #2563eb, #4f46e5);
      color: #fff;
      display: grid;
      place-items: center;
      font-weight: 800;
      font-size: 15px;
      letter-spacing: -0.02em;
      flex-shrink: 0;
    }
    .brand-title-row {
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .brand h1 {
      margin: 0;
      font-size: 17px;
      font-weight: 700;
      letter-spacing: -0.01em;
    }
    .version-pill {
      display: inline-flex;
      align-items: center;
      font-size: 11px;
      font-weight: 600;
      padding: 2px 8px;
      border-radius: 999px;
      background: var(--surface-soft);
      border: 1px solid var(--border-strong);
      color: var(--subtle);
      cursor: pointer;
      transition: all 0.15s ease;
      line-height: 1.4;
    }
    .version-pill:hover {
      background: var(--primary-soft);
      border-color: var(--primary);
      color: var(--primary);
    }
    .brand-sub {
      font-size: 12px;
      color: var(--subtle);
    }
    .top-actions {
      display: flex;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
    }
    .pill {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 12px;
      font-weight: 600;
      padding: 5px 10px;
      border-radius: 999px;
      background: var(--surface-soft);
      border: 1px solid var(--border);
      color: var(--muted);
    }
    .dot {
      width: 8px;
      height: 8px;
      border-radius: 50%;
      background: #22c55e;
    }
    .dot.warn { background: #f59e0b; }
    .container {
      max-width: 1120px;
      margin: 24px auto 60px;
      padding: 0 20px;
    }
    .grid-2 {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 20px;
    }
    @media (max-width: 860px) {
      .grid-2 { grid-template-columns: 1fr; }
    }
    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 20px;
      box-shadow: var(--shadow);
    }
    .card-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 14px;
      gap: 8px;
    }
    .card-title {
      font-size: 15px;
      font-weight: 700;
      margin: 0;
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .step-badge {
      width: 22px;
      height: 22px;
      border-radius: 50%;
      background: var(--primary-soft);
      color: var(--primary);
      font-size: 12px;
      font-weight: 700;
      display: inline-grid;
      place-items: center;
    }
    .tabs {
      display: inline-flex;
      background: var(--surface-soft);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 2px;
    }
    .tab-btn {
      border: none;
      background: transparent;
      padding: 5px 11px;
      font-size: 12px;
      font-weight: 600;
      color: var(--muted);
      border-radius: 6px;
      cursor: pointer;
    }
    .tab-btn.active {
      background: var(--surface);
      color: var(--text);
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.08);
    }
    .dropzone {
      border: 2px dashed var(--border-strong);
      border-radius: 10px;
      padding: 26px 18px;
      text-align: center;
      cursor: pointer;
      transition: all 0.15s ease;
      background: var(--surface-soft);
    }
    .dropzone:hover, .dropzone.dragover {
      border-color: var(--primary);
      background: var(--primary-soft);
    }
    .dropzone.loaded {
      border-style: solid;
      border-color: #86efac;
      background: #f0fdf4;
    }
    .drop-title {
      font-size: 14px;
      font-weight: 600;
      color: var(--text);
      margin-bottom: 4px;
    }
    .drop-sub {
      font-size: 12px;
      color: var(--subtle);
    }
    textarea {
      width: 100%;
      min-height: 148px;
      border: 1px solid var(--border-strong);
      border-radius: 10px;
      padding: 12px;
      font-family: inherit;
      font-size: 13.5px;
      resize: vertical;
      color: var(--text);
      background: var(--surface);
    }
    textarea:focus, select:focus {
      outline: none;
      border-color: var(--primary);
      box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.12);
    }
    .field-row {
      margin-top: 14px;
    }
    .field-label {
      display: block;
      font-size: 12.5px;
      font-weight: 600;
      color: var(--muted);
      margin-bottom: 6px;
    }
    select {
      width: 100%;
      padding: 9px 12px;
      border: 1px solid var(--border-strong);
      border-radius: 8px;
      font-size: 13.5px;
      background: var(--surface);
      color: var(--text);
    }
    .helper-text {
      font-size: 12px;
      color: var(--subtle);
      margin-top: 5px;
    }
    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 8px;
      padding: 10px 18px;
      border-radius: 9px;
      font-size: 14px;
      font-weight: 600;
      cursor: pointer;
      border: 1px solid transparent;
      transition: all 0.15s ease;
    }
    .btn-primary {
      background: var(--primary);
      color: #fff;
    }
    .btn-primary:hover:not(:disabled) { background: var(--primary-hover); }
    .btn-primary:disabled { opacity: 0.55; cursor: not-allowed; }
    .btn-secondary {
      background: var(--surface);
      color: var(--text);
      border-color: var(--border-strong);
    }
    .btn-secondary:hover:not(:disabled) { background: var(--surface-soft); }
    .btn-sm {
      padding: 6px 12px;
      font-size: 12.5px;
      border-radius: 7px;
    }
    .btn-danger-ghost {
      background: transparent;
      color: var(--subtle);
      border: 1px solid var(--border);
      padding: 5px 10px;
      font-size: 12px;
      border-radius: 7px;
      cursor: pointer;
    }
    .btn-danger-ghost:hover { color: #b91c1c; border-color: #fca5a5; background: #fef2f2; }
    .run-bar {
      margin-top: 20px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      flex-wrap: wrap;
    }
    .preview-box {
      margin-top: 12px;
      border: 1px solid var(--border);
      border-radius: 9px;
      background: var(--surface-soft);
      padding: 10px 12px;
      font-size: 13px;
    }
    .preview-box summary {
      cursor: pointer;
      font-weight: 600;
      color: var(--text);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      list-style: none;
    }
    .preview-box summary::-webkit-details-marker { display: none; }
    .preview-pre {
      margin: 10px 0 0;
      max-height: 220px;
      overflow-y: auto;
      white-space: pre-wrap;
      word-wrap: break-word;
      font-family: inherit;
      font-size: 12.5px;
      color: #334155;
      background: #fff;
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 10px;
      line-height: 1.55;
    }
    .alert {
      margin-top: 12px;
      padding: 10px 13px;
      border-radius: 8px;
      font-size: 13px;
    }
    .alert-warn { background: #fffbeb; border: 1px solid #fcd34d; color: #92400e; }
    .alert-err { background: #fef2f2; border: 1px solid #fca5a5; color: #991b1b; }
    .alert-info { background: #eff6ff; border: 1px solid #bfdbfe; color: #1e40af; }

    /* Progress panel */
    .progress-card {
      margin-top: 20px;
      display: none;
    }
    .progress-card.active { display: block; }
    .progress-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 13.5px;
      font-weight: 600;
      margin-bottom: 10px;
    }
    .progress-track {
      height: 10px;
      background: #e2e8f0;
      border-radius: 999px;
      overflow: hidden;
    }
    .progress-fill {
      height: 100%;
      width: 0%;
      background: linear-gradient(90deg, #2563eb, #6366f1);
      border-radius: 999px;
      transition: width 0.35s ease;
    }
    .progress-meta {
      margin-top: 8px;
      font-size: 12px;
      color: var(--subtle);
      display: flex;
      justify-content: space-between;
    }

    /* Results dashboard */
    .results-section {
      margin-top: 24px;
      display: none;
    }
    .results-section.active { display: block; }
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
      gap: 12px;
      margin-bottom: 18px;
    }
    .kpi-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 15px 16px;
      box-shadow: var(--shadow);
    }
    .kpi-label {
      font-size: 11.5px;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.04em;
      color: var(--subtle);
    }
    .kpi-value {
      font-size: 25px;
      font-weight: 800;
      margin-top: 4px;
      letter-spacing: -0.02em;
    }
    .kpi-sub {
      font-size: 12px;
      color: var(--subtle);
      margin-top: 2px;
    }
    .player-bar {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 12px 16px;
      margin-bottom: 18px;
      display: flex;
      align-items: center;
      gap: 14px;
      flex-wrap: wrap;
      box-shadow: var(--shadow);
    }
    .player-bar audio {
      flex: 1;
      min-width: 240px;
      height: 36px;
    }
    .player-hint {
      font-size: 12px;
      color: var(--subtle);
    }
    .toolbar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      flex-wrap: wrap;
      margin-bottom: 14px;
    }
    .filter-group {
      display: flex;
      gap: 6px;
      flex-wrap: wrap;
    }
    .filter-pill {
      border: 1px solid var(--border-strong);
      background: var(--surface);
      color: var(--muted);
      padding: 6px 12px;
      border-radius: 999px;
      font-size: 12.5px;
      font-weight: 600;
      cursor: pointer;
    }
    .filter-pill.active {
      background: var(--text);
      color: #fff;
      border-color: var(--text);
    }
    .mismatch-list {
      display: flex;
      flex-direction: column;
      gap: 10px;
    }
    .mismatch-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-left-width: 4px;
      border-radius: 10px;
      padding: 14px 16px;
      display: grid;
      grid-template-columns: auto 1fr;
      gap: 14px;
      align-items: start;
      transition: border-color 0.15s;
    }
    .mismatch-card:hover { border-color: var(--border-strong); }
    .mismatch-card.sev-CRITICAL { border-left-color: #b91c1c; background: #fffafa; }
    .mismatch-card.sev-EXTRA { border-left-color: #0284c7; }
    .mismatch-card.sev-MINOR { border-left-color: #b45309; background: #fffdf5; }
    .mismatch-card.sev-FORMATTING { border-left-color: #94a3b8; opacity: 0.8; background: #f8fafc; }
    .mismatch-left {
      display: flex;
      flex-direction: column;
      gap: 6px;
      align-items: flex-start;
      min-width: 118px;
    }
    .ts-btn {
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 12.5px;
      font-weight: 700;
      background: var(--surface-soft);
      border: 1px solid var(--border-strong);
      color: var(--primary);
      padding: 4px 8px;
      border-radius: 6px;
      cursor: pointer;
      white-space: nowrap;
    }
    .ts-btn:hover { background: var(--primary-soft); border-color: var(--primary); }
    .badge {
      display: inline-block;
      padding: 3px 9px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 700;
      letter-spacing: 0.04em;
      white-space: nowrap;
    }
    .badge-CRITICAL { background: #fee2e2; color: #b91c1c; border: 1px solid #b91c1c; }
    .badge-EXTRA { background: #e0f2fe; color: #0369a1; border: 1px solid #38bdf8; }
    .badge-MINOR { background: #fef3c7; color: #b45309; border: 1px solid #b45309; }
    .badge-FORMATTING { background: #f1f5f9; color: #64748b; border: 1px solid #cbd5e1; }
    .diff-line { font-size: 14px; margin-bottom: 4px; }
    .diff-lbl {
      display: inline-block;
      min-width: 68px;
      font-size: 12px;
      font-weight: 600;
      color: var(--subtle);
    }
    .tok-critical {
      background: #fee2e2;
      color: #b91c1c;
      border: 1px solid #b91c1c;
      padding: 2px 7px;
      border-radius: 5px;
      font-weight: 700;
    }
    .tok-extra {
      background: #d1fae5;
      color: #065f46;
      border: 1px solid #6ee7b7;
      padding: 2px 7px;
      border-radius: 5px;
      font-weight: 600;
    }
    .tok-minor {
      background: #fef3c7;
      color: #b45309;
      border: 1px solid #b45309;
      padding: 2px 7px;
      border-radius: 5px;
      font-weight: 600;
    }
    .tok-fmt {
      background: #f1f5f9;
      color: #64748b;
      border: 1px solid #cbd5e1;
      padding: 2px 7px;
      border-radius: 5px;
      font-weight: 500;
    }
    .ctx-line {
      font-size: 12.5px;
      color: var(--subtle);
      margin-top: 6px;
    }
    .toggle-row {
      display: flex;
      align-items: center;
      gap: 16px;
      flex-wrap: wrap;
      margin-bottom: 12px;
      padding: 8px 12px;
      background: var(--surface-soft);
      border: 1px solid var(--border);
      border-radius: 8px;
      font-size: 12.5px;
      color: var(--muted);
    }
    .toggle-lbl {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      cursor: pointer;
      user-select: none;
    }
    .toggle-lbl input {
      accent-color: var(--primary);
      cursor: pointer;
    }
    .inline-diff-box {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 18px 20px;
      line-height: 2.0;
      font-size: 14.5px;
    }
    .inline-tag {
      display: inline;
      padding: 2px 6px;
      border-radius: 5px;
      cursor: pointer;
    }
    .inline-CRITICAL {
      background: #fee2e2;
      color: #b91c1c;
      border: 1px solid #b91c1c;
      font-weight: 700;
    }
    .inline-CRITICAL-MISSED {
      background: #fee2e2;
      color: #b91c1c;
      border: 1px solid #b91c1c;
      font-weight: 700;
      text-decoration: line-through;
    }
    .inline-EXTRA {
      background: #d1fae5;
      color: #065f46;
      border: 1px solid #34d399;
      font-weight: 600;
    }
    .inline-MINOR {
      background: #fef3c7;
      color: #b45309;
      border: 1px solid #b45309;
      font-weight: 600;
    }
    .inline-FORMATTING {
      background: #f1f5f9;
      color: #64748b;
      border: 1px dashed #cbd5e1;
      font-weight: 500;
    }
    .perfect-banner {
      background: var(--ok-bg);
      border: 1px solid var(--ok-border);
      color: var(--ok-text);
      border-radius: 10px;
      padding: 22px;
      text-align: center;
      font-size: 15px;
    }
    .hidden { display: none !important; }
    .tag-chip {
      display: inline-block;
      font-size: 11.5px;
      padding: 2px 8px;
      border-radius: 999px;
      background: #e2e8f0;
      color: #334155;
      font-weight: 600;
    }

    /* Hidden About Modal Overlay */
    .modal-backdrop {
      display: none;
      position: fixed;
      inset: 0;
      background: rgba(0, 0, 0, 0.55);
      z-index: 100;
      align-items: center;
      justify-content: center;
      padding: 20px;
    }
    .modal-backdrop.open {
      display: flex;
    }
    .modal-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 16px;
      padding: 28px 28px 24px;
      width: 100%;
      max-width: 400px;
      box-shadow: 0 20px 50px rgba(15, 23, 42, 0.28);
      text-align: center;
    }
    .modal-logo {
      width: 48px;
      height: 48px;
      border-radius: 13px;
      background: linear-gradient(135deg, #2563eb, #4f46e5);
      color: #fff;
      display: grid;
      place-items: center;
      font-weight: 800;
      font-size: 18px;
      margin: 0 auto 14px;
    }
    .modal-title {
      margin: 0;
      font-size: 20px;
      font-weight: 800;
      color: var(--text);
      letter-spacing: -0.01em;
    }
    .modal-subtitle {
      margin: 6px 0 0;
      font-size: 13.5px;
      color: var(--muted);
    }
    .modal-version {
      display: inline-block;
      margin: 16px 0 0;
      padding: 4px 12px;
      border-radius: 999px;
      background: var(--surface-soft);
      border: 1px solid var(--border);
      font-size: 12.5px;
      font-weight: 600;
      color: var(--muted);
    }
    .modal-credits {
      margin: 18px 0 22px;
      padding: 14px 16px;
      border-radius: 10px;
      background: var(--surface-soft);
      border: 1px solid var(--border);
      font-size: 13.5px;
      color: var(--text);
      line-height: 1.65;
    }
    .modal-credits .org {
      color: var(--subtle);
      font-size: 12.5px;
    }
    .modal-close-btn {
      width: 100%;
      padding: 10px 16px;
      border-radius: 9px;
      border: 1px solid var(--border-strong);
      background: var(--text);
      color: #ffffff;
      font-size: 14px;
      font-weight: 600;
      cursor: pointer;
      transition: opacity 0.15s ease;
    }
    .modal-close-btn:hover { opacity: 0.9; }
  </style>
</head>
<body>
  <header class="topbar">
    <div class="brand">
      <div class="logo">VO</div>
      <div>
        <div class="brand-title-row">
          <h1>VO Script QC Checker</h1>
          <button type="button" class="version-pill" id="versionPill" aria-haspopup="dialog" title="About VO Script QC Checker">v1.0.2</button>
        </div>
        <div class="brand-sub">Offline e-learning voiceover accuracy verification powered by faster-whisper</div>
      </div>
    </div>
    <div class="top-actions">
      <span class="pill" id="engineStatusPill"><span class="dot"></span> 100% Local · Offline</span>
      <span class="pill hidden" id="cachedModelsPill"></span>
      <button class="btn-danger-ghost" id="quitBtn" title="Shut down local VO Script QC server">Quit App</button>
    </div>
  </header>

  <!-- Hidden About Modal Dialog -->
  <div class="modal-backdrop" id="aboutModal" role="dialog" aria-modal="true" aria-labelledby="aboutModalTitle">
    <div class="modal-card" id="aboutModalCard">
      <div class="modal-logo">VO</div>
      <h2 class="modal-title" id="aboutModalTitle">VO Script QC Checker</h2>
      <p class="modal-subtitle">Local AI-assisted voiceover &amp; script validation tool</p>
      <div class="modal-version">Version 1.0.2 · Build 03</div>
      <div class="modal-credits">
        <div><strong>Developed by Praveen Nu</strong></div>
        <div class="org">Ansrsource India Pvt Ltd</div>
      </div>
      <button type="button" class="modal-close-btn" id="aboutCloseBtn">Close</button>
    </div>
  </div>

  <main class="container">
    <div id="globalWarning" class="alert alert-warn hidden"></div>

    <div class="grid-2">
      <!-- Left: Script Input -->
      <section class="card">
        <div class="card-header">
          <h2 class="card-title"><span class="step-badge">1</span> E-Learning Script</h2>
          <div class="tabs">
            <button class="tab-btn active" id="tabUploadBtn" type="button">Upload File</button>
            <button class="tab-btn" id="tabPasteBtn" type="button">Paste Text</button>
          </div>
        </div>

        <div id="scriptUploadPane">
          <div class="dropzone" id="scriptDropzone">
            <input type="file" id="scriptFileInput" accept=".docx,.txt" class="hidden" />
            <div class="drop-title" id="scriptDropTitle">Drop .docx or .txt script here, or click to browse</div>
            <div class="drop-sub" id="scriptDropSub">Automatically extracts only the "Script" column &amp; skips metadata, notes, and section banners</div>
          </div>
          <div id="scriptParseError" class="alert alert-err hidden"></div>
          <div id="scriptParseWarn" class="alert alert-warn hidden"></div>
          <details class="preview-box hidden" id="scriptPreviewBox">
            <summary>
              <span id="scriptPreviewSummary">Preview extracted script</span>
              <span class="tag-chip" id="scriptWordCountChip">0 words</span>
            </summary>
            <div id="scriptBannersNote" class="helper-text hidden"></div>
            <pre class="preview-pre" id="scriptPreviewText"></pre>
          </details>
        </div>

        <div id="scriptPastePane" class="hidden">
          <textarea id="scriptPasteInput" placeholder="Paste your e-learning narration script text here..."></textarea>
          <div class="helper-text" id="pasteWordCount">0 words</div>
        </div>
      </section>

      <!-- Right: VO Audio/Video + Model -->
      <section class="card">
        <div class="card-header">
          <h2 class="card-title"><span class="step-badge">2</span> Voiceover Recording &amp; Model</h2>
        </div>

        <div class="dropzone" id="audioDropzone">
          <input type="file" id="audioFileInput" accept=".wav,.mp3,.m4a,.aac,.flac,.mp4,.mov,.ogg,.webm,.mkv,audio/*,video/*" class="hidden" />
          <div class="drop-title" id="audioDropTitle">Drop VO audio or video here, or click to browse</div>
          <div class="drop-sub" id="audioDropSub">Supports .wav, .mp3, .m4a, .aac, .flac, .mp4, .mov (no external FFmpeg needed)</div>
        </div>

        <div class="field-row">
          <label class="field-label" for="modelSelect">Whisper Model (runs locally on CPU · int8)</label>
          <select id="modelSelect">
            <option value="medium.en" selected>medium.en (Recommended — ~1.5 GB, best accuracy/speed balance)</option>
            <option value="base.en">base.en (Fast — ~145 MB, quickest draft check)</option>
            <option value="small.en">small.en (~485 MB, balanced English accuracy)</option>
            <option value="large-v3">large-v3 (~3.1 GB, highest accuracy &amp; multilingual, slowest)</option>
          </select>
          <div class="helper-text">Models are downloaded once and cached locally; loaded models stay in memory for fast repeat checks.</div>
        </div>
      </section>
    </div>

    <div class="run-bar">
      <div class="helper-text" id="readyHint">Add a script and a VO audio/video file to begin.</div>
      <div style="display:flex; gap:10px;">
        <button class="btn btn-secondary" id="resetBtn" type="button">Reset</button>
        <button class="btn btn-primary" id="runBtn" type="button" disabled>Run QC Check</button>
      </div>
    </div>

    <!-- Live Progress -->
    <section class="card progress-card" id="progressCard">
      <div class="progress-header">
        <span id="progressStageText">Starting QC check...</span>
        <div style="display:flex; align-items:center; gap:10px;">
          <span id="progressPercentText">0%</span>
          <button class="btn-danger-ghost" id="cancelBtn" type="button" title="Cancel current download or transcription">Cancel</button>
        </div>
      </div>
      <div class="progress-track">
        <div class="progress-fill" id="progressFill"></div>
      </div>
      <div class="progress-meta">
        <span id="progressDetailText">Preparing...</span>
        <span id="progressElapsedText">0.0s</span>
      </div>
    </section>

    <div id="runInfoBox" class="alert alert-info hidden"></div>
    <div id="runErrorBox" class="alert alert-err hidden"></div>

    <!-- Results Dashboard -->
    <section class="results-section" id="resultsSection">
      <div class="kpi-grid">
        <div class="kpi-card">
          <div class="kpi-label">Match Accuracy</div>
          <div class="kpi-value" id="kpiAccuracy">—</div>
          <div class="kpi-sub" id="kpiMatchedSub"></div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Total Discrepancies</div>
          <div class="kpi-value" id="kpiTotalIssues">0</div>
          <div class="kpi-sub" id="kpiBreakdownSub"></div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Word Count</div>
          <div class="kpi-value" id="kpiWords">—</div>
          <div class="kpi-sub">Script vs. Spoken VO</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Audio &amp; Speed</div>
          <div class="kpi-value" id="kpiDuration">—</div>
          <div class="kpi-sub" id="kpiTimingSub"></div>
        </div>
      </div>

      <div class="player-bar" id="playerBar">
        <audio id="audioPlayer" controls></audio>
        <span class="player-hint">Tip: Click any <code>[MM:SS.s]</code> timestamp below to jump right to that moment.</span>
      </div>

      <div class="card">
        <div class="toolbar">
          <div class="filter-group" id="filterGroup">
            <button class="filter-pill active" data-filter="ALL" type="button">All (0)</button>
            <button class="filter-pill" data-filter="CRITICAL" type="button">Wrong / Missed (0)</button>
            <button class="filter-pill" data-filter="MINOR" type="button">Pronunciation (0)</button>
            <button class="filter-pill" data-filter="EXTRA" type="button">Extra (0)</button>
          </div>
          <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
            <div class="tabs">
              <button class="tab-btn active" id="viewListBtn" type="button">Issue List</button>
              <button class="tab-btn" id="viewInlineBtn" type="button">Inline Diff</button>
            </div>
            <button class="btn btn-primary btn-sm" id="exportHtmlBtn" type="button">Export HTML Report</button>
          </div>
        </div>

        <div class="toggle-row">
          <label class="toggle-lbl">
            <input type="checkbox" id="toggleMinorPhonetic" checked />
            <span id="toggleMinorPhoneticLabel">Show pronunciation / phonetic variants (0)</span>
          </label>
          <label class="toggle-lbl">
            <input type="checkbox" id="toggleMinorFormatting" />
            <span id="toggleMinorFormattingLabel">Show minor spacing/number differences (0 hidden)</span>
          </label>
        </div>

        <div id="issuesListContainer" class="mismatch-list"></div>
        <div id="inlineDiffContainer" class="inline-diff-box hidden"></div>

        <details class="preview-box" id="resultScriptPreview" style="margin-top:18px;">
          <summary>
            <span>Extracted Script Text</span>
            <span class="tag-chip" id="resultScriptWc">0 words</span>
          </summary>
          <div id="resultBannersNote" class="helper-text hidden"></div>
          <pre class="preview-pre" id="resultScriptText"></pre>
        </details>

        <details class="preview-box" id="resultTranscriptPreview" style="margin-top:10px;">
          <summary>
            <span>Full VO Transcript</span>
            <span class="tag-chip" id="resultVoWc">0 words</span>
          </summary>
          <pre class="preview-pre" id="resultTranscriptText"></pre>
        </details>
      </div>
    </section>
  </main>

  <script>
    const state = {
      scriptMode: "upload", // "upload" | "paste"
      scriptFile: null,
      parsedScript: null,
      audioFile: null,
      audioUrl: null,
      currentJobId: null,
      currentResult: null,
      activeFilter: "ALL",
      activeView: "list",
      showMinorPhonetic: true,
      showMinorFormatting: false,
      pollTimer: null,
    };

    const $ = (id) => document.getElementById(id);

    function escapeHtml(str) {
      return String(str || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
    }

    function formatBytes(bytes) {
      if (bytes < 1024) return bytes + " B";
      if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
      return (bytes / (1024 * 1024)).toFixed(1) + " MB";
    }

    function countWordsSimple(text) {
      const m = (text || "").trim().match(/[A-Za-z0-9']+/g);
      return m ? m.length : 0;
    }

    function updateRunReady() {
      const hasScript =
        state.scriptMode === "upload"
          ? Boolean(state.scriptFile && state.parsedScript && state.parsedScript.word_count > 0)
          : countWordsSimple($("scriptPasteInput").value) > 0;
      const hasAudio = Boolean(state.audioFile);

      $("runBtn").disabled = !(hasScript && hasAudio);
      if (hasScript && hasAudio) {
        const swc =
          state.scriptMode === "upload"
            ? state.parsedScript.word_count
            : countWordsSimple($("scriptPasteInput").value);
        $("readyHint").textContent = `Ready: ${swc} script words vs. ${state.audioFile.name}`;
      } else if (!hasScript && !hasAudio) {
        $("readyHint").textContent = "Add a script and a VO audio/video file to begin.";
      } else if (!hasScript) {
        $("readyHint").textContent = "Add or paste a valid script to continue.";
      } else {
        $("readyHint").textContent = "Select a VO audio or video recording to continue.";
      }
    }

    async function fetchHealth() {
      try {
        const res = await fetch("/api/health");
        const data = await res.json();
        if (!data.whisper_available) {
          $("globalWarning").classList.remove("hidden");
          $("globalWarning").innerHTML =
            "<strong>Setup Notice:</strong> <code>faster-whisper</code> is not installed in this Python environment yet. " +
            "Close this window and launch via <strong>Start_Mac.command</strong> / <strong>VO Script QC Checker.app</strong> or <strong>Start_Windows.bat</strong>.";
          $("engineStatusPill").innerHTML = '<span class="dot warn"></span> faster-whisper missing';
        }
        if (data.bundled_models && data.bundled_models.length > 0) {
          const select = $("modelSelect");
          let alreadySet = select.dataset.bundledApplied === "1";
          data.bundled_models.forEach((mName) => {
            const opt = select.querySelector(`option[value="${mName}"]`);
            if (opt && !opt.textContent.includes("Bundled Offline")) {
              opt.textContent = `${mName} (Bundled Offline Ready — instant, no download)`;
            }
          });
          if (!alreadySet && data.bundled_models.includes("base.en")) {
            select.value = "base.en";
            select.dataset.bundledApplied = "1";
          }
        }
        if (data.cached_models && data.cached_models.length > 0) {
          $("cachedModelsPill").textContent = "In RAM: " + data.cached_models.join(", ");
          $("cachedModelsPill").classList.remove("hidden");
        }
      } catch (e) {
        // Ignore transient startup check errors
      }
    }

    // Script mode tabs
    $("tabUploadBtn").addEventListener("click", () => {
      state.scriptMode = "upload";
      $("tabUploadBtn").classList.add("active");
      $("tabPasteBtn").classList.remove("active");
      $("scriptUploadPane").classList.remove("hidden");
      $("scriptPastePane").classList.add("hidden");
      updateRunReady();
    });

    $("tabPasteBtn").addEventListener("click", () => {
      state.scriptMode = "paste";
      $("tabPasteBtn").classList.add("active");
      $("tabUploadBtn").classList.remove("active");
      $("scriptPastePane").classList.remove("hidden");
      $("scriptUploadPane").classList.add("hidden");
      updateRunReady();
    });

    $("scriptPasteInput").addEventListener("input", () => {
      const wc = countWordsSimple($("scriptPasteInput").value);
      $("pasteWordCount").textContent = `${wc} word${wc === 1 ? "" : "s"}`;
      updateRunReady();
    });

    // Drag & drop helper
    function wireDropzone(zoneEl, inputEl, onFile) {
      zoneEl.addEventListener("click", () => inputEl.click());
      inputEl.addEventListener("change", () => {
        if (inputEl.files && inputEl.files[0]) onFile(inputEl.files[0]);
      });
      zoneEl.addEventListener("dragover", (e) => {
        e.preventDefault();
        zoneEl.classList.add("dragover");
      });
      zoneEl.addEventListener("dragleave", () => zoneEl.classList.remove("dragover"));
      zoneEl.addEventListener("drop", (e) => {
        e.preventDefault();
        zoneEl.classList.remove("dragover");
        if (e.dataTransfer.files && e.dataTransfer.files[0]) {
          onFile(e.dataTransfer.files[0]);
        }
      });
    }

    async function handleScriptFile(file) {
      state.scriptFile = file;
      state.parsedScript = null;
      $("scriptParseError").classList.add("hidden");
      $("scriptParseWarn").classList.add("hidden");
      $("scriptPreviewBox").classList.add("hidden");
      $("scriptDropzone").classList.remove("loaded");
      $("scriptDropTitle").textContent = `Parsing ${file.name}...`;
      $("scriptDropSub").textContent = formatBytes(file.size);
      updateRunReady();

      try {
        const fd = new FormData();
        fd.append("script_file", file);
        const res = await fetch("/api/parse-script", { method: "POST", body: fd });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "Could not parse script file.");

        state.parsedScript = data;
        $("scriptDropzone").classList.add("loaded");
        $("scriptDropTitle").textContent = file.name;
        let rowInfo = `${data.word_count} words`;
        if (data.source_type === "docx") {
          if (data.layout_mode === "talking_head") {
            rowInfo = `${data.rows_extracted} spoken paragraph${data.rows_extracted === 1 ? "" : "s"} extracted · ${data.word_count} words (Talking-Head Script)`;
          } else {
            rowInfo = `${data.rows_extracted} dialogue row${data.rows_extracted === 1 ? "" : "s"} extracted · ${data.word_count} words`;
          }
        }
        $("scriptDropSub").textContent = `${formatBytes(file.size)} · ${rowInfo}`;

        if (data.warnings && data.warnings.length > 0) {
          $("scriptParseWarn").textContent = data.warnings.join(" ");
          $("scriptParseWarn").classList.remove("hidden");
        }

        $("scriptWordCountChip").textContent = `${data.word_count} words`;
        $("scriptPreviewSummary").textContent =
          data.layout_mode === "talking_head"
            ? "Preview extracted spoken paragraphs (Talking-Head Script)"
            : "Preview extracted script text";
        $("scriptPreviewText").textContent = data.text || "(No script text extracted)";
        if (data.skipped_banners && data.skipped_banners.length > 0) {
          const skipLbl =
            data.layout_mode === "talking_head"
              ? "Excluded headers & cues: "
              : "Skipped section banners: ";
          $("scriptBannersNote").textContent = skipLbl + data.skipped_banners.join(" · ");
          $("scriptBannersNote").classList.remove("hidden");
        } else {
          $("scriptBannersNote").classList.add("hidden");
        }
        $("scriptPreviewBox").classList.remove("hidden");
      } catch (err) {
        $("scriptDropTitle").textContent = "Drop .docx or .txt script here, or click to browse";
        $("scriptDropSub").textContent = "Try another file or use Paste Text";
        $("scriptParseError").textContent = err.message;
        $("scriptParseError").classList.remove("hidden");
      } finally {
        updateRunReady();
      }
    }

    function handleAudioFile(file) {
      state.audioFile = file;
      if (state.audioUrl) URL.revokeObjectURL(state.audioUrl);
      state.audioUrl = URL.createObjectURL(file);
      $("audioPlayer").src = state.audioUrl;
      $("audioDropzone").classList.add("loaded");
      $("audioDropTitle").textContent = file.name;
      $("audioDropSub").textContent = `${formatBytes(file.size)} · Ready for offline transcription`;
      updateRunReady();
    }

    wireDropzone($("scriptDropzone"), $("scriptFileInput"), handleScriptFile);
    wireDropzone($("audioDropzone"), $("audioFileInput"), handleAudioFile);

    // Run QC Check
    $("runBtn").addEventListener("click", async () => {
      if (state.pollTimer) clearInterval(state.pollTimer);
      $("runErrorBox").classList.add("hidden");
      $("runInfoBox").classList.add("hidden");
      $("resultsSection").classList.remove("active");
      $("progressCard").classList.add("active");
      $("cancelBtn").disabled = false;
      $("cancelBtn").textContent = "Cancel";
      $("runBtn").disabled = true;
      $("progressFill").style.width = "5%";
      $("progressPercentText").textContent = "5%";
      $("progressStageText").textContent = "Uploading audio & starting analysis...";
      $("progressDetailText").textContent = "Initializing faster-whisper worker...";
      $("progressElapsedText").textContent = "0.0s";

      try {
        const fd = new FormData();
        fd.append("model", $("modelSelect").value);
        fd.append("audio_file", state.audioFile);
        if (state.scriptMode === "upload" && state.scriptFile) {
          fd.append("script_file", state.scriptFile);
        } else {
          fd.append("script_text", $("scriptPasteInput").value);
        }

        const res = await fetch("/api/analyze", { method: "POST", body: fd });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "Failed to start analysis.");

        state.currentJobId = data.job_id;
        pollJob(data.job_id);
      } catch (err) {
        $("progressCard").classList.remove("active");
        $("runErrorBox").textContent = err.message;
        $("runErrorBox").classList.remove("hidden");
        updateRunReady();
      }
    });

    // Cancel running download or transcription
    $("cancelBtn").addEventListener("click", async () => {
      if (!state.currentJobId) return;
      $("cancelBtn").disabled = true;
      $("cancelBtn").textContent = "Cancelling...";
      try {
        await fetch(`/api/jobs/${state.currentJobId}/cancel`, { method: "POST" });
      } catch (e) {}
      if (state.pollTimer) {
        clearInterval(state.pollTimer);
        state.pollTimer = null;
      }
      $("progressCard").classList.remove("active");
      $("runInfoBox").textContent = "QC check cancelled. You can choose another model (such as bundled base.en) or run again.";
      $("runInfoBox").classList.remove("hidden");
      updateRunReady();
    });

    function pollJob(jobId) {
      state.pollTimer = setInterval(async () => {
        try {
          const res = await fetch(`/api/jobs/${jobId}`);
          const job = await res.json();
          if (!res.ok) throw new Error(job.error || "Job status error");

          const pct = job.progress || 0;
          $("progressFill").style.width = pct + "%";
          $("progressPercentText").textContent = pct + "%";
          $("progressStageText").textContent = stageLabel(job.stage);
          $("progressDetailText").textContent = job.message || "";
          $("progressElapsedText").textContent = `${job.elapsed_seconds.toFixed(1)}s`;

          if (job.status === "done") {
            clearInterval(state.pollTimer);
            state.pollTimer = null;
            $("progressCard").classList.remove("active");
            state.currentResult = job.result;
            renderResults(job.result);
            fetchHealth();
            updateRunReady();
          } else if (job.status === "cancelled") {
            clearInterval(state.pollTimer);
            state.pollTimer = null;
            $("progressCard").classList.remove("active");
            $("runInfoBox").textContent = job.message || "QC check cancelled.";
            $("runInfoBox").classList.remove("hidden");
            updateRunReady();
          } else if (job.status === "error") {
            clearInterval(state.pollTimer);
            state.pollTimer = null;
            $("progressCard").classList.remove("active");
            $("runErrorBox").textContent = job.error || "Transcription failed.";
            $("runErrorBox").classList.remove("hidden");
            updateRunReady();
          }
        } catch (err) {
          clearInterval(state.pollTimer);
          state.pollTimer = null;
          $("progressCard").classList.remove("active");
          $("runErrorBox").textContent = "Lost connection to local server: " + err.message;
          $("runErrorBox").classList.remove("hidden");
          updateRunReady();
        }
      }, 450);
    }

    function stageLabel(stage) {
      const map = {
        queued: "Queued",
        parsing: "Parsing Script",
        loading_model: "Loading Whisper Model",
        transcribing: "Transcribing Audio (Offline CPU)",
        diffing: "Comparing Script vs. Voiceover",
        done: "Complete",
      };
      return map[stage] || "Processing";
    }

    function seekAudio(seconds) {
      const player = $("audioPlayer");
      if (!player || !player.src) return;
      player.currentTime = Math.max(0, Number(seconds) - 0.6);
      player.play().catch(() => {});
    }

    function renderResults(result) {
      const s = result.summary;
      const meta = result.meta;

      $("kpiAccuracy").textContent = `${s.accuracy_percent}%`;
      $("kpiAccuracy").style.color =
        s.accuracy_percent >= 98 ? "#15803d" : s.accuracy_percent >= 92 ? "#b45309" : "#b91c1c";
      $("kpiMatchedSub").textContent = `${s.matched_word_count} of ${s.script_word_count} script words matched`;

      $("kpiTotalIssues").textContent = s.total_mismatches;
      $("kpiBreakdownSub").textContent =
        `${s.critical_count || 0} wrong/missed · ${s.minor_count || 0} pronunciation · ${s.extra_count || 0} extra`;

      $("kpiWords").textContent = `${s.script_word_count} / ${s.vo_word_count}`;
      $("kpiDuration").textContent = meta.duration_formatted || "[00:00.0]";
      $("kpiTimingSub").textContent = `${meta.model} · checked in ${meta.elapsed_seconds}s`;

      // Filter pills
      const pills = $("filterGroup").querySelectorAll(".filter-pill");
      pills.forEach((p) => {
        const f = p.dataset.filter;
        if (f === "ALL") p.textContent = `All (${s.total_mismatches})`;
        if (f === "CRITICAL") p.textContent = `Wrong / Missed (${s.critical_count || 0})`;
        if (f === "MINOR") p.textContent = `Pronunciation (${s.minor_count || 0})`;
        if (f === "EXTRA") p.textContent = `Extra (${s.extra_count || 0})`;
        p.classList.toggle("active", f === state.activeFilter);
      });

      const minorCount = s.minor_count || 0;
      const fmtCount = s.ignored_formatting_count || 0;
      $("toggleMinorPhoneticLabel").textContent =
        `Show pronunciation / phonetic variants (${minorCount})`;
      $("toggleMinorFormattingLabel").textContent =
        `Show minor spacing/number differences (${fmtCount} hidden)`;

      // Script & transcript expandable previews
      $("resultScriptWc").textContent = `${s.script_word_count} words`;
      $("resultScriptText").textContent = result.script.text || "";
      if (result.script.skipped_banners && result.script.skipped_banners.length > 0) {
        $("resultBannersNote").textContent = "Skipped section banners: " + result.script.skipped_banners.join(", ");
        $("resultBannersNote").classList.remove("hidden");
      } else {
        $("resultBannersNote").classList.add("hidden");
      }

      $("resultVoWc").textContent = `${s.vo_word_count} words`;
      $("resultTranscriptText").textContent = result.transcript || "";

      renderIssueList();
      renderInlineDiff();
      $("resultsSection").classList.add("active");
      $("resultsSection").scrollIntoView({ behavior: "smooth", block: "start" });
    }

    function renderIssueList() {
      const container = $("issuesListContainer");
      const all = (state.currentResult && state.currentResult.mismatches) || [];
      const minorFmt = (state.currentResult && state.currentResult.minor_formatting) || [];

      let visible = all.filter((m) => {
        const sev = m.severity || (m.kind === "EXTRA" ? "EXTRA" : "CRITICAL");
        if (sev === "MINOR" && !state.showMinorPhonetic && state.activeFilter !== "MINOR") return false;
        if (state.activeFilter === "ALL") return true;
        return sev === state.activeFilter;
      });

      const fmtItems = state.showMinorFormatting && state.activeFilter === "ALL" ? minorFmt : [];

      if (all.length === 0 && fmtItems.length === 0) {
        const hiddenNote = minorFmt.length > 0
          ? `<div style="font-size:12.5px;margin-top:6px;opacity:0.85;">(${minorFmt.length} harmless spacing/number formatting difference${minorFmt.length === 1 ? "" : "s"} auto-ignored)</div>`
          : "";
        container.innerHTML =
          `<div class="perfect-banner"><strong>100% Match!</strong> No real script discrepancies were detected in this voiceover.${hiddenNote}</div>`;
        return;
      }
      if (visible.length === 0 && fmtItems.length === 0) {
        container.innerHTML =
          `<div class="helper-text" style="padding:14px;">No <strong>${state.activeFilter}</strong> discrepancies found.</div>`;
        return;
      }

      const cardsHtml = visible.map((m) => {
        const sev = m.severity || (m.kind === "EXTRA" ? "EXTRA" : "CRITICAL");
        let badgeLabel = m.kind;
        let body = "";
        if (sev === "MINOR") {
          badgeLabel = "PRONUNCIATION";
          body =
            `<div class="diff-line"><span class="diff-lbl">Script:</span> <span class="tok-minor">${escapeHtml(m.script_text)}</span></div>` +
            `<div class="diff-line"><span class="diff-lbl">Spoken:</span> <span class="tok-minor">${escapeHtml(m.vo_text)}</span></div>`;
        } else if (m.kind === "CHANGED") {
          badgeLabel = "WRONG WORD";
          body =
            `<div class="diff-line"><span class="diff-lbl">Script:</span> <span class="tok-critical">${escapeHtml(m.script_text)}</span></div>` +
            `<div class="diff-line"><span class="diff-lbl">Spoken:</span> <span class="tok-critical">${escapeHtml(m.vo_text)}</span></div>`;
        } else if (m.kind === "MISSED") {
          badgeLabel = "MISSED";
          body = `<div class="diff-line"><span class="diff-lbl">Omitted:</span> <span class="tok-critical">${escapeHtml(m.script_text)}</span></div>`;
        } else {
          badgeLabel = "EXTRA";
          body = `<div class="diff-line"><span class="diff-lbl">Added VO:</span> <span class="tok-extra">+${escapeHtml(m.vo_text)}</span></div>`;
        }

        const ctx =
          m.context_before || m.context_after
            ? `<div class="ctx-line">… ${escapeHtml(m.context_before)} <strong>[…]</strong> ${escapeHtml(m.context_after)} …</div>`
            : "";

        return `
          <div class="mismatch-card sev-${sev}">
            <div class="mismatch-left">
              <button class="ts-btn" type="button" data-ts="${m.timestamp}" title="Play audio at ${escapeHtml(m.timestamp_formatted)}">
                ▶ ${escapeHtml(m.timestamp_formatted)}
              </button>
              <span class="badge badge-${sev}">${badgeLabel}</span>
            </div>
            <div>
              ${body}
              ${ctx}
            </div>
          </div>
        `;
      });

      const fmtHtml = fmtItems.map((f) => `
        <div class="mismatch-card sev-FORMATTING">
          <div class="mismatch-left">
            <button class="ts-btn" type="button" data-ts="${f.timestamp}" title="Play audio at ${escapeHtml(f.timestamp_formatted)}">
              ▶ ${escapeHtml(f.timestamp_formatted)}
            </button>
            <span class="badge badge-FORMATTING">IGNORED · ${escapeHtml((f.category || "format").toUpperCase())}</span>
          </div>
          <div>
            <div class="diff-line"><span class="diff-lbl">Script:</span> <span class="tok-fmt">${escapeHtml(f.script_text)}</span></div>
            <div class="diff-line"><span class="diff-lbl">Spoken:</span> <span class="tok-fmt">${escapeHtml(f.vo_text)}</span></div>
          </div>
        </div>
      `);

      container.innerHTML = cardsHtml.concat(fmtHtml).join("");

      container.querySelectorAll(".ts-btn").forEach((btn) => {
        btn.addEventListener("click", () => seekAudio(btn.dataset.ts));
      });
    }

    function renderInlineDiff() {
      const container = $("inlineDiffContainer");
      const segs = (state.currentResult && state.currentResult.inline_segments) || [];
      container.innerHTML = segs
        .map((seg) => {
          if (seg.type === "equal") return escapeHtml(seg.text) + " ";
          if (seg.type === "IGNORED_FORMATTING") {
            if (!state.showMinorFormatting) return escapeHtml(seg.script_text) + " ";
            return `<span class="inline-tag inline-FORMATTING" data-ts="${seg.timestamp}" title="Minor ${escapeHtml(seg.category || "formatting")} match at ${escapeHtml(seg.timestamp_formatted)}: '${escapeHtml(seg.script_text)}' ↔ '${escapeHtml(seg.vo_text)}'">${escapeHtml(seg.script_text)} ↔ ${escapeHtml(seg.vo_text)}</span> `;
          }
          const sev = seg.severity || (seg.type === "EXTRA" ? "EXTRA" : "CRITICAL");
          if (seg.type === "CHANGED") {
            if (sev === "MINOR") {
              if (!state.showMinorPhonetic) return escapeHtml(seg.script_text) + " ";
              return `<span class="inline-tag inline-MINOR" data-ts="${seg.timestamp}" title="PRONUNCIATION variant at ${escapeHtml(seg.timestamp_formatted)}: Script '${escapeHtml(seg.script_text)}' → VO '${escapeHtml(seg.vo_text)}'">${escapeHtml(seg.script_text)} → ${escapeHtml(seg.vo_text)}</span> `;
            }
            return `<span class="inline-tag inline-CRITICAL" data-ts="${seg.timestamp}" title="WRONG WORD at ${escapeHtml(seg.timestamp_formatted)}: Script '${escapeHtml(seg.script_text)}' → VO '${escapeHtml(seg.vo_text)}'">${escapeHtml(seg.script_text)} → ${escapeHtml(seg.vo_text)}</span> `;
          }
          if (seg.type === "MISSED") {
            return `<span class="inline-tag inline-CRITICAL-MISSED" data-ts="${seg.timestamp}" title="MISSED word at ${escapeHtml(seg.timestamp_formatted)}">${escapeHtml(seg.script_text)}</span> `;
          }
          if (seg.type === "EXTRA") {
            return `<span class="inline-tag inline-EXTRA" data-ts="${seg.timestamp}" title="EXTRA spoken word at ${escapeHtml(seg.timestamp_formatted)}">+${escapeHtml(seg.vo_text)}</span> `;
          }
          return "";
        })
        .join("");

      container.querySelectorAll(".inline-tag").forEach((el) => {
        el.addEventListener("click", () => seekAudio(el.dataset.ts));
      });
    }

    // Filter pills, toggles & view toggles
    $("filterGroup").addEventListener("click", (e) => {
      const btn = e.target.closest(".filter-pill");
      if (!btn) return;
      state.activeFilter = btn.dataset.filter;
      $("filterGroup").querySelectorAll(".filter-pill").forEach((p) => {
        p.classList.toggle("active", p === btn);
      });
      renderIssueList();
    });

    $("toggleMinorPhonetic").addEventListener("change", (e) => {
      state.showMinorPhonetic = Boolean(e.target.checked);
      renderIssueList();
      renderInlineDiff();
    });

    $("toggleMinorFormatting").addEventListener("change", (e) => {
      state.showMinorFormatting = Boolean(e.target.checked);
      renderIssueList();
      renderInlineDiff();
    });

    $("viewListBtn").addEventListener("click", () => {
      state.activeView = "list";
      $("viewListBtn").classList.add("active");
      $("viewInlineBtn").classList.remove("active");
      $("issuesListContainer").classList.remove("hidden");
      $("inlineDiffContainer").classList.add("hidden");
    });

    $("viewInlineBtn").addEventListener("click", () => {
      state.activeView = "inline";
      $("viewInlineBtn").classList.add("active");
      $("viewListBtn").classList.remove("active");
      $("inlineDiffContainer").classList.remove("hidden");
      $("issuesListContainer").classList.add("hidden");
    });

    // Export HTML report (uses native Save dialog inside pywebview, falls back to browser download)
    $("exportHtmlBtn").addEventListener("click", async () => {
      if (!state.currentJobId) return;
      if (window.pywebview && window.pywebview.api && typeof window.pywebview.api.save_html_report === "function") {
        try {
          await window.pywebview.api.save_html_report(state.currentJobId);
          return;
        } catch (err) {
          // Fall back to direct HTTP download
        }
      }
      window.location.href = `/api/report/${state.currentJobId}`;
    });

    // About modal dialog (clickable v1.0.0 pill, Close button, backdrop click, Escape key)
    function openAboutModal() {
      $("aboutModal").classList.add("open");
      $("aboutCloseBtn").focus();
    }
    function closeAboutModal() {
      $("aboutModal").classList.remove("open");
    }
    $("versionPill").addEventListener("click", openAboutModal);
    $("aboutCloseBtn").addEventListener("click", closeAboutModal);
    $("aboutModal").addEventListener("click", (e) => {
      if (e.target === $("aboutModal")) closeAboutModal();
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && $("aboutModal").classList.contains("open")) {
        closeAboutModal();
      }
    });

    // Reset
    $("resetBtn").addEventListener("click", () => {
      if (state.pollTimer) clearInterval(state.pollTimer);
      state.scriptFile = null;
      state.parsedScript = null;
      state.audioFile = null;
      state.currentJobId = null;
      state.currentResult = null;
      state.activeFilter = "ALL";
      $("scriptFileInput").value = "";
      $("audioFileInput").value = "";
      $("scriptPasteInput").value = "";
      $("pasteWordCount").textContent = "0 words";
      $("scriptDropzone").classList.remove("loaded");
      $("audioDropzone").classList.remove("loaded");
      $("scriptDropTitle").textContent = "Drop .docx or .txt script here, or click to browse";
      $("scriptDropSub").textContent = 'Automatically extracts only the "Script" column & skips metadata, notes, and section banners';
      $("audioDropTitle").textContent = "Drop VO audio or video here, or click to browse";
      $("audioDropSub").textContent = "Supports .wav, .mp3, .m4a, .aac, .flac, .mp4, .mov (no external FFmpeg needed)";
      $("scriptPreviewBox").classList.add("hidden");
      $("scriptParseError").classList.add("hidden");
      $("scriptParseWarn").classList.add("hidden");
      $("runInfoBox").classList.add("hidden");
      $("runErrorBox").classList.add("hidden");
      $("progressCard").classList.remove("active");
      $("resultsSection").classList.remove("active");
      updateRunReady();
    });

    // Quit server cleanly
    $("quitBtn").addEventListener("click", async () => {
      if (!confirm("Shut down the local VO Script QC Checker server?")) return;
      try {
        await fetch("/api/shutdown", { method: "POST" });
      } catch (e) {}
      document.body.innerHTML =
        '<div style="max-width:520px;margin:90px auto;text-align:center;font-family:sans-serif;color:#334155;">' +
        '<h2>VO Script QC Checker stopped</h2>' +
        '<p>You can safely close this browser tab.</p></div>';
    });

    fetchHealth();
    updateRunReady();
  </script>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# HTTP Request Handler & Server
# ---------------------------------------------------------------------------


def _run_analysis_job(
    job_id: str,
    script_file: Optional[Dict[str, Any]],
    script_text_raw: str,
    audio_file: Dict[str, Any],
    model_name: str,
) -> None:
    start_time = time.time()
    temp_dir = tempfile.mkdtemp(prefix="vo_qc_")
    try:
        JOBS.update(job_id, "parsing", "Parsing e-learning script...", 6)

        if script_file and script_file.get("data"):
            s_name = script_file["filename"] or "script"
            ext = Path(s_name).suffix.lower()
            if ext == ".docx":
                parsed_script = parse_docx_bytes(script_file["data"], filename=s_name)
            else:
                decoded = script_file["data"].decode("utf-8", errors="replace")
                parsed_script = parse_text_script(decoded, source_type="txt", filename=s_name)
        else:
            parsed_script = parse_text_script(script_text_raw, source_type="manual", filename="Pasted Script")

        if parsed_script.word_count == 0:
            raise ValueError(
                "No script words were extracted. If uploading a .docx file, make sure it contains a table with a 'Script' column."
            )

        audio_name = audio_file.get("filename") or "audio.wav"
        audio_ext = Path(audio_name).suffix.lower() or ".wav"
        temp_audio_path = os.path.join(temp_dir, f"vo_input{audio_ext}")
        with open(temp_audio_path, "wb") as f:
            f.write(audio_file["data"])

        def _progress(stage: str, msg: str, pct: int) -> None:
            JOBS.update(job_id, stage, msg, pct)

        cancel_event = JOBS.get_cancel_event(job_id)
        transcription = transcribe_audio_file(
            audio_path=temp_audio_path,
            model_name=model_name,
            progress_cb=_progress,
            cancel_event=cancel_event,
        )

        if cancel_event is not None and cancel_event.is_set():
            raise JobCancelledError("Cancelled by user.")

        JOBS.update(job_id, "diffing", "Comparing script against VO transcript...", 97)

        script_tokens = tokenize_text(parsed_script.text)
        vo_tokens = tokenize_whisper_words(transcription["words"])
        diff_result = compute_diff(script_tokens, vo_tokens)

        elapsed = round(time.time() - start_time, 1)
        full_result = {
            "meta": {
                "script_name": parsed_script.filename or "Pasted Script",
                "audio_name": audio_name,
                "model": model_name,
                "duration": transcription["duration"],
                "duration_formatted": transcription["duration_formatted"],
                "language": transcription["language"],
                "elapsed_seconds": elapsed,
                "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            },
            "script": asdict(parsed_script),
            "transcript": transcription["transcript"],
            "summary": diff_result["summary"],
            "mismatches": diff_result["mismatches"],
            "minor_formatting": diff_result["minor_formatting"],
            "inline_segments": diff_result["inline_segments"],
        }
        JOBS.complete(job_id, full_result)
    except JobCancelledError:
        JOBS.cancel(job_id)
    except Exception as exc:
        traceback.print_exc()
        JOBS.fail(job_id, f"{type(exc).__name__}: {exc}")
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


_SHUTDOWN_EVENT = threading.Event()
_WEBVIEW_WINDOW: Any = None


class VOQCHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args: Any) -> None:
        # Keep terminal logs concise and safe in console-less GUI mode
        if self.path.startswith("/api/jobs/"):
            return
        if sys.stderr is not None:
            try:
                sys.stderr.write(f"[VO-QC] {self.command} {self.path} - {args[1] if len(args) > 1 else ''}\n")
            except Exception:
                pass

    def _send_json(self, payload: Any, status: int = HTTPStatus.OK) -> None:
        raw = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _send_html(self, html_str: str, status: int = HTTPStatus.OK, download_name: Optional[str] = None) -> None:
        raw = html_str.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        if download_name:
            safe_name = re.sub(r"[^A-Za-z0-9._-]", "_", download_name)
            self.send_header("Content-Disposition", f'attachment; filename="{safe_name}"')
        self.end_headers()
        self.wfile.write(raw)

    def _read_body(self) -> bytes:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length <= 0:
            return b""
        # Read in chunks to safely handle large audio/video uploads
        chunks: List[bytes] = []
        remaining = length
        while remaining > 0:
            chunk = self.rfile.read(min(remaining, 1024 * 1024))
            if not chunk:
                break
            chunks.append(chunk)
            remaining -= len(chunk)
        return b"".join(chunks)

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/" or path == "/index.html":
            self._send_html(INDEX_HTML)
            return

        if path == "/api/health":
            whisper_ok, whisper_err = check_whisper_available()
            self._send_json(
                {
                    "status": "ok",
                    "app": APP_NAME,
                    "version": APP_VERSION,
                    "build": APP_BUILD,
                    "whisper_available": whisper_ok,
                    "whisper_error": whisper_err,
                    "cached_models": get_cached_model_names(),
                    "bundled_models": get_bundled_model_names(),
                    "models": SUPPORTED_MODELS,
                    "default_model": DEFAULT_MODEL,
                }
            )
            return

        if path.startswith("/api/jobs/"):
            job_id = path[len("/api/jobs/") :].strip("/")
            job = JOBS.get(job_id)
            if not job:
                self._send_json({"error": "Job not found."}, status=HTTPStatus.NOT_FOUND)
                return
            self._send_json(job)
            return

        if path.startswith("/api/report/"):
            job_id = path[len("/api/report/") :].strip("/")
            job = JOBS.get(job_id)
            if not job or not job.get("result"):
                self._send_json({"error": "Completed QC report not found."}, status=HTTPStatus.NOT_FOUND)
                return
            report_html = generate_html_report(job["result"])
            audio_stem = Path(job["result"]["meta"].get("audio_name", "VO")).stem
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            self._send_html(report_html, download_name=f"VO_QC_Report_{audio_stem}_{stamp}.html")
            return

        self._send_json({"error": "Not found"}, status=HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path.startswith("/api/jobs/") and path.endswith("/cancel"):
            job_id = path[len("/api/jobs/") : -len("/cancel")].strip("/")
            ok = JOBS.cancel(job_id)
            if not ok:
                self._send_json({"error": "Job not found."}, status=HTTPStatus.NOT_FOUND)
                return
            self._send_json({"status": "cancelled", "job_id": job_id})
            return

        if path == "/api/shutdown":
            self._send_json({"status": "shutting_down"})
            _SHUTDOWN_EVENT.set()

            def _stop_all() -> None:
                try:
                    if _WEBVIEW_WINDOW is not None:
                        _WEBVIEW_WINDOW.destroy()
                except Exception:
                    pass
                try:
                    self.server.shutdown()
                except Exception:
                    pass

            threading.Thread(target=_stop_all, daemon=True).start()
            return

        if path == "/api/parse-script":
            try:
                content_type = self.headers.get("Content-Type", "")
                body = self._read_body()
                if "multipart/form-data" in content_type.lower():
                    fields, files = parse_multipart_form_data(content_type, body)
                    if "script_file" in files and files["script_file"]["data"]:
                        sf = files["script_file"]
                        ext = Path(sf["filename"]).suffix.lower()
                        if ext == ".docx":
                            res = parse_docx_bytes(sf["data"], filename=sf["filename"])
                        elif ext == ".txt":
                            res = parse_text_script(
                                sf["data"].decode("utf-8", errors="replace"),
                                source_type="txt",
                                filename=sf["filename"],
                            )
                        else:
                            raise ValueError(f"Unsupported script format '{ext}'. Upload a .docx or .txt file.")
                    else:
                        res = parse_text_script(fields.get("script_text", ""), source_type="manual")
                else:
                    payload = json.loads(body.decode("utf-8"))
                    res = parse_text_script(payload.get("script_text", ""), source_type="manual")
                self._send_json(asdict(res))
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)
            return

        if path == "/api/analyze":
            try:
                content_type = self.headers.get("Content-Type", "")
                if "multipart/form-data" not in content_type.lower():
                    raise ValueError("Expected multipart/form-data upload.")
                body = self._read_body()
                fields, files = parse_multipart_form_data(content_type, body)

                if "audio_file" not in files or not files["audio_file"]["data"]:
                    raise ValueError("Please upload a voiceover audio or video file.")

                audio_file = files["audio_file"]
                audio_ext = Path(audio_file["filename"]).suffix.lower()
                if audio_ext and audio_ext not in SUPPORTED_AUDIO_EXTENSIONS:
                    raise ValueError(
                        f"Unsupported audio/video format '{audio_ext}'. "
                        f"Supported: {', '.join(sorted(SUPPORTED_AUDIO_EXTENSIONS))}"
                    )

                model_name = fields.get("model", DEFAULT_MODEL).strip() or DEFAULT_MODEL
                if model_name not in SUPPORTED_MODELS:
                    raise ValueError(f"Unsupported model '{model_name}'.")

                script_file = files.get("script_file")
                script_text_raw = fields.get("script_text", "")
                if not (script_file and script_file.get("data")) and not script_text_raw.strip():
                    raise ValueError("Please upload a script (.docx/.txt) or paste script text.")

                job_id = JOBS.create()
                worker = threading.Thread(
                    target=_run_analysis_job,
                    args=(job_id, script_file, script_text_raw, audio_file, model_name),
                    daemon=True,
                )
                worker.start()
                self._send_json({"job_id": job_id}, status=HTTPStatus.ACCEPTED)
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)
            return

        self._send_json({"error": "Not found"}, status=HTTPStatus.NOT_FOUND)


def find_free_port(host: str = DEFAULT_HOST, preferred_port: int = DEFAULT_PORT) -> int:
    """Try preferred_port first; if busy, scan nearby ports or ask the OS for an ephemeral free port."""
    for port in [preferred_port, *range(preferred_port + 1, preferred_port + 25), 0]:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                sock.bind((host, port))
                return sock.getsockname()[1]
            except OSError:
                continue
    raise RuntimeError("Unable to find an available localhost port.")


class _DesktopJSApi:
    """Optional pywebview JS bridge for native Save File dialog when exporting HTML reports."""

    def save_html_report(self, job_id: str) -> Dict[str, Any]:
        job = JOBS.get(str(job_id))
        if not job or not job.get("result"):
            return {"saved": False, "error": "Report not found"}
        report_html = generate_html_report(job["result"])
        audio_stem = Path(job["result"]["meta"].get("audio_name", "VO")).stem
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = re.sub(r"[^A-Za-z0-9._-]", "_", f"VO_QC_Report_{audio_stem}_{stamp}.html")
        try:
            import webview

            if _WEBVIEW_WINDOW is None:
                return {"saved": False}
            dialog_type = getattr(webview, "FileDialog", None)
            save_mode = dialog_type.SAVE if dialog_type is not None else webview.SAVE_DIALOG
            chosen = _WEBVIEW_WINDOW.create_file_dialog(
                save_mode,
                save_filename=default_name,
                file_types=("HTML Report (*.html)",),
            )
            if not chosen:
                return {"saved": False, "cancelled": True}
            target_path = chosen[0] if isinstance(chosen, (list, tuple)) else str(chosen)
            Path(target_path).write_text(report_html, encoding="utf-8")
            return {"saved": True, "path": target_path}
        except Exception as exc:
            return {"saved": False, "error": str(exc)}


def _launch_app_mode_browser(url: str) -> bool:
    """Fallback launcher: try Chrome/Edge standalone --app=URL window, then default browser."""
    system = platform.system()
    candidates: List[str] = []
    if system == "Darwin":
        candidates = [
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
        ]
    elif system == "Windows":
        for env_key in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            base = os.environ.get(env_key)
            if not base:
                continue
            candidates.extend(
                [
                    os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"),
                    os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"),
                    os.path.join(base, "BraveSoftware", "Brave-Browser", "Application", "brave.exe"),
                ]
            )
        for name in ("chrome", "msedge"):
            found = shutil.which(name)
            if found:
                candidates.append(found)
    else:
        for name in ("google-chrome", "chromium", "chromium-browser", "microsoft-edge"):
            found = shutil.which(name)
            if found:
                candidates.append(found)

    for exe in candidates:
        if exe and os.path.isfile(exe):
            try:
                subprocess.Popen(
                    [exe, f"--app={url}"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
                return True
            except Exception:
                continue

    try:
        webbrowser.open(url)
        return True
    except Exception:
        return False


def run_server(host: str = DEFAULT_HOST, port: int = DEFAULT_PORT, open_browser: bool = True) -> None:
    global _WEBVIEW_WINDOW
    ensure_safe_stdio()
    _SHUTDOWN_EVENT.clear()

    chosen_port = find_free_port(host, port)
    server = ThreadingHTTPServer((host, chosen_port), VOQCHandler)
    url = f"http://{host}:{chosen_port}"

    # Start HTTP server in a background daemon thread so closing the desktop window exits cleanly
    server_thread = threading.Thread(target=server.serve_forever, daemon=True)
    server_thread.start()

    print("=" * 60)
    print(f"  {APP_NAME} v{APP_VERSION} (Build {APP_BUILD})")
    print(f"  Running locally at: {url}")
    print("  Close the desktop window (or press Ctrl+C) to stop.")
    print("=" * 60, flush=True)

    if open_browser:
        try:
            import webview

            _WEBVIEW_WINDOW = webview.create_window(
                APP_NAME,
                url,
                width=1040,
                height=780,
                min_size=(820, 600),
                js_api=_DesktopJSApi(),
            )
            webview.start()
            # Desktop window closed -> clean shutdown of daemon HTTP server
            _WEBVIEW_WINDOW = None
            server.shutdown()
            server.server_close()
            return
        except Exception as exc:
            _WEBVIEW_WINDOW = None
            print(f"[VO-QC] Native desktop window unavailable ({exc}); falling back to browser app mode...", flush=True)
            threading.Timer(0.4, lambda: _launch_app_mode_browser(url)).start()

    try:
        while not _SHUTDOWN_EVENT.is_set() and server_thread.is_alive():
            _SHUTDOWN_EVENT.wait(timeout=0.5)
    except KeyboardInterrupt:
        print("\nShutting down VO Script QC Checker...", flush=True)
    finally:
        server.shutdown()
        server.server_close()


def main(argv: Optional[List[str]] = None) -> int:
    ensure_safe_stdio()
    parser = argparse.ArgumentParser(description=f"{APP_NAME} — Offline VO Script Quality Control Server")
    parser.add_argument("--host", default=DEFAULT_HOST, help=f"Bind host (default: {DEFAULT_HOST})")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help=f"Preferred port (default: {DEFAULT_PORT})")
    parser.add_argument("--no-browser", action="store_true", help="Run headless server without opening desktop window")
    args = parser.parse_args(argv)

    run_server(host=args.host, port=args.port, open_browser=not args.no_browser)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
