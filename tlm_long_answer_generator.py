#!/usr/bin/env python3
"""
TLM Long-Answer Word Document Generator v2 (100% Offline, Zero AI)
===================================================================
A single, self-contained local Python program that:
  1. Parses Teaching Learning Material (TLM) files in:
       - .zip  (extracting HTML, PDF, DOCX, TXT, MD documents inside)
       - .html / .htm  (native HTML TLM parser preserving headings, lists & tables)
       - .pdf, .docx, .txt, .md
  2. Optionally inspects any reference .docx template to clone its exact
     margins, fonts, heading colors, sizes, line spacing, and table styling.
  3. Uses deterministic, offline BM25 + structural NLP extraction (zero AI /
     zero API calls) to assemble a comprehensive, multi-section academic
     long answer tailored to your uploaded question (or the full TLM).
  4. Automatically names the output .docx file using the core keyword(s)
     extracted from your question (e.g., "Break_Even_Analysis.docx").
  5. Exports a professionally formatted Microsoft Word (.docx) document with
     exact academic headings, subheadings, colors, lists, and styled tables.

Supported interfaces:
  - Desktop GUI (default when launched with no CLI arguments):
        python tlm_long_answer_generator-v2.py
  - Command-Line Interface (CLI):
        python tlm_long_answer_generator-v2.py --tlm path/to/tlm.zip \
            --question "Explain horizontal and vertical financial statement analysis."

Dependencies (Python 3.9 - 3.14 compatible):
    pip install python-docx pdfplumber pypdf
"""

from __future__ import annotations

import argparse
import dataclasses
import html
import math
import os
import re
import sys
import tempfile
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

# ---------------------------------------------------------------------------
# Dependency checks (graceful messages if optional parsers are missing)
# ---------------------------------------------------------------------------
try:
    import docx
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Inches, Pt, RGBColor
except ImportError as exc:
    raise SystemExit(
        "Missing required library 'python-docx'. Install it with:\n"
        "    pip install python-docx pdfplumber pypdf"
    ) from exc

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import pypdf
except ImportError:
    pypdf = None


# ===========================================================================
# 1. STYLE SPECIFICATION & REFERENCE TEMPLATE INSPECTOR
# ===========================================================================

@dataclass
class DocStyleConfig:
    """Complete visual formatting specification for the generated .docx."""

    name: str = "classic_academic"
    font_name: str = "Times New Roman"

    # Page margins (inches)
    margin_top: float = 0.72
    margin_bottom: float = 0.72
    margin_left: float = 0.85
    margin_right: float = 0.85

    # Typography sizes (pt)
    title_size: float = 17.0
    subtitle_size: float = 10.5
    h1_size: float = 14.0
    h2_size: float = 12.0
    h3_size: float = 11.5
    body_size: float = 12.0
    table_header_size: float = 10.5
    table_body_size: float = 10.0

    # Paragraph spacing
    line_spacing: float = 1.35
    body_space_after: float = 8.0
    h1_space_before: float = 18.0
    h1_space_after: float = 6.0
    h2_space_before: float = 12.0
    h2_space_after: float = 4.0
    h3_space_before: float = 8.0
    h3_space_after: float = 3.0

    # Color palette (6-char uppercase hex without '#')
    title_color: str = "1B365D"
    subtitle_color: str = "64748B"
    h1_color: str = "365F91"
    h2_color: str = "4F81BD"
    h3_color: str = "334155"
    body_color: str = "1E293B"
    accent_border_color: str = "365F91"
    table_header_bg: str = "1B365D"
    table_header_fg: str = "FFFFFF"
    table_zebra_bg: str = "F8FAFC"
    table_border_color: str = "CBD5E1"
    question_box_bg: str = "F1F5F9"


STYLE_PRESETS: Dict[str, DocStyleConfig] = {
    "classic_academic": DocStyleConfig(
        name="classic_academic",
        font_name="Times New Roman",
        margin_top=0.72,
        margin_bottom=0.72,
        margin_left=0.85,
        margin_right=0.85,
        title_size=17.0,
        subtitle_size=10.5,
        h1_size=14.0,
        h2_size=12.0,
        h3_size=11.5,
        body_size=12.0,
        line_spacing=1.35,
        body_space_after=8.0,
        h1_space_before=18.0,
        h1_space_after=6.0,
        title_color="365F91",
        subtitle_color="64748B",
        h1_color="365F91",
        h2_color="4F81BD",
        h3_color="334155",
        body_color="1F2937",
        accent_border_color="365F91",
        table_header_bg="365F91",
        table_header_fg="FFFFFF",
        table_zebra_bg="F8FAFC",
        table_border_color="CBD5E1",
        question_box_bg="F1F5F9",
    ),
    "executive_navy": DocStyleConfig(
        name="executive_navy",
        font_name="Times New Roman",
        margin_top=0.72,
        margin_bottom=0.72,
        margin_left=0.85,
        margin_right=0.85,
        title_size=17.0,
        subtitle_size=10.5,
        h1_size=14.0,
        h2_size=12.0,
        h3_size=11.5,
        body_size=12.0,
        line_spacing=1.35,
        body_space_after=8.0,
        h1_space_before=18.0,
        h1_space_after=6.0,
        title_color="1B365D",
        subtitle_color="64748B",
        h1_color="1B365D",
        h2_color="334155",
        h3_color="475569",
        body_color="1E293B",
        accent_border_color="1B365D",
        table_header_bg="1B365D",
        table_header_fg="FFFFFF",
        table_zebra_bg="F8FAFC",
        table_border_color="CBD5E1",
        question_box_bg="F1F5F9",
    ),
}


def hex_to_rgb(hex_str: str) -> RGBColor:
    cleaned = hex_str.strip().lstrip("#").upper()
    if len(cleaned) != 6:
        cleaned = "1B365D"
    return RGBColor(int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


class TemplateStyleExtractor:
    """Inspects an existing reference .docx and extracts its styling metadata."""

    @staticmethod
    def _extract_run_color(paragraph) -> Optional[str]:
        for run in paragraph.runs:
            if run.font.color and run.font.color.rgb:
                return str(run.font.color.rgb).upper()
        if paragraph.style and paragraph.style.font and paragraph.style.font.color:
            if paragraph.style.font.color.rgb:
                return str(paragraph.style.font.color.rgb).upper()
        return None

    @staticmethod
    def _extract_run_size(paragraph) -> Optional[float]:
        for run in paragraph.runs:
            if run.font.size:
                return round(run.font.size.pt, 1)
        if paragraph.style and paragraph.style.font and paragraph.style.font.size:
            return round(paragraph.style.font.size.pt, 1)
        return None

    @staticmethod
    def _extract_run_font(paragraph) -> Optional[str]:
        for run in paragraph.runs:
            if run.font.name:
                return run.font.name
        if paragraph.style and paragraph.style.font and paragraph.style.font.name:
            return paragraph.style.font.name
        return None

    @classmethod
    def inspect_template(
        cls, template_path: str | Path, base_preset: str = "classic_academic"
    ) -> Tuple[DocStyleConfig, Dict[str, str]]:
        """Return a DocStyleConfig cloned from template_path plus a readable report."""
        cfg = dataclasses.replace(STYLE_PRESETS.get(base_preset, STYLE_PRESETS["classic_academic"]))
        report: Dict[str, str] = {"source": str(template_path)}

        doc = Document(str(template_path))

        # 1. Margins
        if doc.sections:
            sec = doc.sections[0]
            if sec.top_margin:
                cfg.margin_top = round(sec.top_margin.inches, 2)
            if sec.bottom_margin:
                cfg.margin_bottom = round(sec.bottom_margin.inches, 2)
            if sec.left_margin:
                cfg.margin_left = round(sec.left_margin.inches, 2)
            if sec.right_margin:
                cfg.margin_right = round(sec.right_margin.inches, 2)
            report["margins_in"] = (
                f"T:{cfg.margin_top}, B:{cfg.margin_bottom}, "
                f"L:{cfg.margin_left}, R:{cfg.margin_right}"
            )

        # 2. Style definitions (Normal, Heading 1, Heading 2, Title)
        try:
            normal = doc.styles["Normal"]
            if normal.font.name:
                cfg.font_name = normal.font.name
            if normal.font.size:
                cfg.body_size = round(normal.font.size.pt, 1)
        except KeyError:
            pass

        for style_name, size_attr, color_attr in [
            ("Heading 1", "h1_size", "h1_color"),
            ("Heading 2", "h2_size", "h2_color"),
            ("Heading 3", "h3_size", "h3_color"),
            ("Title", "title_size", "title_color"),
        ]:
            try:
                st = doc.styles[style_name]
                if st.font.size:
                    setattr(cfg, size_attr, round(st.font.size.pt, 1))
                if st.font.color and st.font.color.rgb:
                    setattr(cfg, color_attr, str(st.font.color.rgb).upper())
            except KeyError:
                pass

        # 3. Direct paragraph inspection (overrides default style values if explicit)
        found_h1 = found_h2 = found_body = found_title = False
        for idx, p in enumerate(doc.paragraphs):
            txt = p.text.strip()
            if not txt:
                continue
            sname = (p.style.name or "").lower() if p.style else ""
            size = cls._extract_run_size(p)
            color = cls._extract_run_color(p)
            fname = cls._extract_run_font(p)

            if not found_title and (sname == "title" or (idx <= 2 and size and size >= 15.5)):
                if size:
                    cfg.title_size = size
                if color:
                    cfg.title_color = color
                if fname:
                    cfg.font_name = fname
                found_title = True
            elif not found_h1 and ("heading 1" in sname):
                if size:
                    cfg.h1_size = size
                if color:
                    cfg.h1_color = color
                    cfg.accent_border_color = color
                if p.paragraph_format.space_before:
                    cfg.h1_space_before = round(p.paragraph_format.space_before.pt, 1)
                if p.paragraph_format.space_after:
                    cfg.h1_space_after = round(p.paragraph_format.space_after.pt, 1)
                found_h1 = True
            elif not found_h2 and ("heading 2" in sname):
                if size:
                    cfg.h2_size = size
                if color:
                    cfg.h2_color = color
                found_h2 = True
            elif (
                not found_body
                and sname in ("normal", "body text")
                and len(txt) > 100
                and p.alignment != WD_ALIGN_PARAGRAPH.CENTER
                and not all((r.italic or not r.text.strip()) for r in p.runs if r.text.strip())
            ):
                if size:
                    cfg.body_size = size
                if fname:
                    cfg.font_name = fname
                if color and color != "000000":
                    cfg.body_color = color
                ls = p.paragraph_format.line_spacing
                if isinstance(ls, (int, float)) and 1.0 <= ls <= 2.5:
                    cfg.line_spacing = round(float(ls), 2)
                if p.paragraph_format.space_after:
                    cfg.body_space_after = round(p.paragraph_format.space_after.pt, 1)
                found_body = True

        # 4. Inspect first multi-column data table header fill color (skip 1x1 callout boxes)
        for tbl in doc.tables:
            if len(tbl.rows) >= 2 and len(tbl.columns) >= 2:
                shd_nodes = tbl.rows[0].cells[0]._tc.xpath(".//w:shd")
                if shd_nodes:
                    fill = shd_nodes[0].get(qn("w:fill"))
                    if fill and len(fill) == 6 and fill.upper() != "AUTO":
                        cfg.table_header_bg = fill.upper()
                        break

        report["font"] = f"{cfg.font_name} ({cfg.body_size}pt body)"
        report["h1"] = f"{cfg.h1_size}pt #{cfg.h1_color}"
        report["h2"] = f"{cfg.h2_size}pt #{cfg.h2_color}"
        report["table_header"] = f"#{cfg.table_header_bg}"
        return cfg, report


# ===========================================================================
# 2. MULTI-FORMAT TLM PARSER (ZIP, HTML/HTM, PDF, DOCX, TXT, MD)
# ===========================================================================

@dataclass
class TLMSection:
    """Represents a logical section or subsection parsed from the TLM."""

    title: str
    level: int = 1
    parent_title: str = ""
    paragraphs: List[str] = field(default_factory=list)
    bullets: List[str] = field(default_factory=list)
    tables: List[List[List[str]]] = field(default_factory=list)
    order_index: int = 0

    @property
    def full_text(self) -> str:
        parts = [self.title] + self.paragraphs + self.bullets
        for tbl in self.tables:
            for row in tbl:
                parts.append(" ".join(row))
        return "\n".join(p for p in parts if p)

    @property
    def word_count(self) -> int:
        return len(self.full_text.split())


@dataclass
class ParsedTLM:
    """Structured representation of one or more uploaded TLM documents."""

    source_files: List[str]
    document_title: str
    sections: List[TLMSection]
    all_tables: List[Tuple[str, List[List[str]]]] = field(default_factory=list)


class _StructuredHTMLTLMParser(HTMLParser):
    """
    Zero-dependency HTML parser that extracts clean document structure
    (title, headings, paragraphs, list items, and tables) while ignoring
    scripts, styles, navigation bars, and SVG markup.
    """

    SKIP_TAGS = {"script", "style", "noscript", "svg", "iframe", "template", "button", "select", "form"}
    NAV_TAGS = {"nav"}
    HEADING_TAGS = {"h1": 1, "h2": 1, "h3": 2, "h4": 2, "h5": 2, "h6": 2}
    BLOCK_TAGS = {"p", "div", "section", "article", "blockquote", "dd", "dt", "figcaption", "pre"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.doc_title: str = ""
        # Sequence of events: ("heading", level, text) | ("para", text) | ("bullet", text) | ("table", rows)
        self.events: List[Tuple] = []

        self._skip_stack: List[str] = []
        self._in_title: bool = False
        self._title_buf: List[str] = []

        self._heading_level: int = 0
        self._heading_buf: List[str] = []

        self._in_li: bool = False
        self._li_buf: List[str] = []

        self._table_depth: int = 0
        self._current_table: List[List[str]] = []
        self._current_row: List[str] = []
        self._in_cell: bool = False
        self._cell_buf: List[str] = []

        self._text_buf: List[str] = []

    @staticmethod
    def _clean(chunks: List[str]) -> str:
        joined = html.unescape("".join(chunks))
        joined = joined.replace("\u00a0", " ").replace("\uf0b7", " ")
        joined = re.sub(r"\s+", " ", joined).strip()
        return joined

    def _flush_text_buf(self) -> None:
        txt = self._clean(self._text_buf)
        self._text_buf = []
        if len(txt) >= 20:
            self.events.append(("para", txt))

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        t = tag.lower()
        attr_dict = {k.lower(): (v or "") for k, v in attrs}
        cls_id = f"{attr_dict.get('class', '')} {attr_dict.get('id', '')}".lower()

        if self._skip_stack:
            if t == self._skip_stack[-1]:
                self._skip_stack.append(t)
            return
        if t in self.SKIP_TAGS or t in self.NAV_TAGS:
            self._skip_stack.append(t)
            return
        # Skip obvious LMS chrome/navigation containers while keeping main content
        if t in ("header", "footer", "aside") and any(
            kw in cls_id for kw in ("nav", "menu", "sidebar", "breadcrumb", "cookie", "toolbar")
        ):
            self._skip_stack.append(t)
            return

        if t == "title":
            self._in_title = True
            self._title_buf = []
            return

        if t == "br":
            if self._in_cell:
                self._cell_buf.append(" ")
            elif self._in_li:
                self._li_buf.append(" ")
            elif self._heading_level:
                self._heading_buf.append(" ")
            else:
                self._text_buf.append(" ")
            return

        if t == "table":
            self._flush_text_buf()
            self._table_depth += 1
            if self._table_depth == 1:
                self._current_table = []
            return

        if self._table_depth >= 1:
            if t == "tr" and self._table_depth == 1:
                self._current_row = []
            elif t in ("td", "th") and self._table_depth == 1:
                self._in_cell = True
                self._cell_buf = []
            return

        if t in self.HEADING_TAGS:
            self._flush_text_buf()
            self._heading_level = self.HEADING_TAGS[t]
            self._heading_buf = []
            return

        if t == "li":
            self._flush_text_buf()
            self._in_li = True
            self._li_buf = []
            return

        if t in self.BLOCK_TAGS:
            self._flush_text_buf()

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if self._skip_stack:
            if t == self._skip_stack[-1]:
                self._skip_stack.pop()
            return

        if t == "title" and self._in_title:
            self._in_title = False
            cand = self._clean(self._title_buf)
            if cand and not self.doc_title:
                self.doc_title = cand
            return

        if t == "table" and self._table_depth > 0:
            if self._table_depth == 1 and len(self._current_table) >= 2:
                self.events.append(("table", self._current_table))
                self._current_table = []
            self._table_depth -= 1
            return

        if self._table_depth >= 1:
            if t in ("td", "th") and self._in_cell and self._table_depth == 1:
                self._in_cell = False
                self._current_row.append(self._clean(self._cell_buf))
                self._cell_buf = []
            elif t == "tr" and self._table_depth == 1:
                if any(c for c in self._current_row):
                    self._current_table.append(self._current_row)
                self._current_row = []
            return

        if t in self.HEADING_TAGS and self._heading_level:
            htxt = self._clean(self._heading_buf)
            lvl = self._heading_level
            self._heading_level = 0
            self._heading_buf = []
            if htxt:
                self.events.append(("heading", lvl, htxt))
            return

        if t == "li" and self._in_li:
            self._in_li = False
            btxt = self._clean(self._li_buf)
            self._li_buf = []
            if len(btxt) >= 6:
                self.events.append(("bullet", btxt))
            return

        if t in self.BLOCK_TAGS:
            self._flush_text_buf()

    def handle_data(self, data: str) -> None:
        if self._skip_stack or not data:
            return
        if self._in_title:
            self._title_buf.append(data)
        elif self._table_depth >= 1:
            if self._in_cell:
                self._cell_buf.append(data)
        elif self._heading_level:
            self._heading_buf.append(data)
        elif self._in_li:
            self._li_buf.append(data)
        else:
            self._text_buf.append(data)

    def close(self) -> None:
        super().close()
        self._flush_text_buf()


def _natural_sort_key(text: str) -> List:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


class TLMParser:
    """Rule-based parser that extracts clean hierarchical sections from TLM files."""

    SUPPORTED_EXTENSIONS = {".zip", ".html", ".htm", ".pdf", ".docx", ".txt", ".md", ".markdown"}
    ZIP_INNER_EXTENSIONS = {".html", ".htm", ".pdf", ".docx", ".txt", ".md", ".markdown"}

    NOISE_LINE_PATTERNS = [
        re.compile(r"^\s*page\s+\d+(\s+of\s+\d+)?\s*$", re.IGNORECASE),
        re.compile(r"^\s*\d+\s*$"),
        re.compile(r"^\s*[-_=*]{4,}\s*$"),
        re.compile(r"^\s*©.*$", re.IGNORECASE),
        re.compile(r"^\s*(confidential|for internal circulation|table of contents)\s*$", re.IGNORECASE),
    ]

    HEADING_LEVEL_1_PATTERNS = [
        re.compile(r"^(UNIT|MODULE|CHAPTER|PART|SECTION)\s*[-:]?\s*[\dIVX]+[\s.:–-]*.*", re.IGNORECASE),
        re.compile(r"^\d+\.\s+[A-Z][^\n]{2,95}$"),
        re.compile(r"^[IVX]+\.\s+[A-Z][^\n]{2,95}$"),
    ]

    HEADING_LEVEL_2_PATTERNS = [
        re.compile(r"^\d+\.\d+(\.\d+)?\.?\s+[A-Za-z][^\n]{2,100}$"),
        re.compile(r"^[A-Z]\.\s+[A-Z][^\n]{2,90}$"),
    ]

    BULLET_PATTERN = re.compile(r"^\s*(?:[•●▪■◦‣⁃*-]|\(?[a-zA-Z0-9]{1,2}[.)])\s+(.*)$")

    @classmethod
    def parse_files(cls, file_paths: Sequence[str | Path]) -> ParsedTLM:
        all_sections: List[TLMSection] = []
        all_tables: List[Tuple[str, List[List[str]]]] = []
        source_names: List[str] = []
        detected_title = ""

        for raw_path in file_paths:
            path = Path(raw_path)
            if not path.exists():
                raise FileNotFoundError(f"TLM file not found: {path}")
            source_names.append(path.name)
            ext = path.suffix.lower()

            if ext == ".zip":
                title, secs, tbls = cls._parse_zip(path)
            elif ext in (".html", ".htm"):
                title, secs, tbls = cls._parse_html(path)
            elif ext == ".docx":
                title, secs, tbls = cls._parse_docx(path)
            elif ext == ".pdf":
                title, secs, tbls = cls._parse_pdf(path)
            elif ext in (".txt", ".md", ".markdown"):
                title, secs, tbls = cls._parse_text_file(path)
            else:
                raise ValueError(
                    f"Unsupported TLM format '{ext}'. "
                    "Use .zip, .html, .htm, .pdf, .docx, .txt, or .md."
                )

            if not detected_title and title:
                detected_title = title
            offset = len(all_sections)
            for idx, s in enumerate(secs):
                s.order_index = offset + idx
                all_sections.append(s)
            all_tables.extend(tbls)

        if not detected_title:
            detected_title = Path(file_paths[0]).stem.replace("_", " ").replace("-", " ").title()

        # Filter empty boilerplate sections
        cleaned_sections = [
            s for s in all_sections
            if (len(s.paragraphs) > 0 or len(s.bullets) > 0 or len(s.tables) > 0)
            and s.word_count >= 12
        ]
        if not cleaned_sections and all_sections:
            cleaned_sections = all_sections

        if not cleaned_sections:
            raise ValueError(
                "No readable text content could be extracted from the uploaded TLM file(s). "
                "Please verify the file (or HTML inside the ZIP) contains selectable text."
            )

        return ParsedTLM(
            source_files=source_names,
            document_title=detected_title,
            sections=cleaned_sections,
            all_tables=all_tables,
        )

    @classmethod
    def _clean_text(cls, text: str) -> str:
        text = text.replace("\u00a0", " ").replace("\uf0b7", "• ").replace("\t", " ")
        # Fix hyphenated line-wraps from PDFs
        text = re.sub(r"(\w)-\n(\w)", r"\1\2", text)
        text = re.sub(r"[ ]{2,}", " ", text)
        return text.strip()

    @classmethod
    def _is_noise_line(cls, line: str) -> bool:
        s = line.strip()
        if not s:
            return True
        return any(p.match(s) for p in cls.NOISE_LINE_PATTERNS)

    @classmethod
    def _detect_heading_level(cls, line: str) -> int:
        """Returns 1, 2, or 0 (not a heading)."""
        s = line.strip()
        if not s or len(s) > 110 or s.endswith((".", ",", ";", "?", "!")):
            if not re.match(r"^(UNIT|MODULE|CHAPTER)\s+\d+", s, re.IGNORECASE):
                return 0
        if cls.BULLET_PATTERN.match(s) and not re.match(r"^\d+(\.\d+)*\.?\s+[A-Z]", s):
            return 0
        for pat in cls.HEADING_LEVEL_1_PATTERNS:
            if pat.match(s):
                return 1
        for pat in cls.HEADING_LEVEL_2_PATTERNS:
            if pat.match(s):
                return 2
        alpha_chars = [c for c in s if c.isalpha()]
        if 4 <= len(alpha_chars) <= 75 and s.isupper() and len(s.split()) <= 12:
            return 1
        words = s.split()
        if 2 <= len(words) <= 10 and not any(c in s for c in ("=", "%")):
            small_words = {"of", "and", "in", "to", "for", "the", "a", "an", "on", "with", "vs", "or", "by", "as", "at"}
            cap_ratio = sum(
                1 for i, w in enumerate(words)
                if w[0].isupper() or (i > 0 and w.lower() in small_words)
            ) / len(words)
            if cap_ratio >= 0.85 and not s.endswith(":"):
                return 2
        if s.endswith(":") and 2 <= len(words) <= 8 and words[0][0].isupper():
            return 2
        return 0

    @classmethod
    def _parse_html_string(
        cls, raw_html: str, default_title: str
    ) -> Tuple[str, List[TLMSection], List[Tuple[str, List[List[str]]]]]:
        parser = _StructuredHTMLTLMParser()
        parser.feed(raw_html)
        parser.close()

        doc_title = parser.doc_title or default_title
        # Ignore generic browser/LMS placeholder titles like "index" or "document"
        if doc_title.lower() in ("index", "document", "untitled", "untitled document", "home", "tlm"):
            doc_title = default_title

        sections: List[TLMSection] = []
        all_tables: List[Tuple[str, List[List[str]]]] = []
        current_h1 = doc_title
        current = TLMSection(title="Overview & Core Concepts", level=1, parent_title=doc_title)
        saw_explicit_heading = False

        for ev in parser.events:
            kind = ev[0]
            if kind == "heading":
                _, lvl, raw_h = ev
                txt = cls._clean_text(raw_h)
                if not txt or cls._is_noise_line(txt):
                    continue
                saw_explicit_heading = True
                if current.paragraphs or current.bullets or current.tables:
                    sections.append(current)
                clean_title = re.sub(r"^\d+(\.\d+)*\.?\s+", "", txt).rstrip(":").strip() or txt
                if doc_title == default_title and lvl == 1 and len(clean_title) <= 110:
                    doc_title = clean_title
                if lvl == 1:
                    current_h1 = clean_title
                current = TLMSection(
                    title=clean_title,
                    level=lvl,
                    parent_title=current_h1 if lvl == 2 else doc_title,
                )
            elif kind == "para":
                txt = cls._clean_text(ev[1])
                if not txt or cls._is_noise_line(txt):
                    continue
                # If HTML used styled <div>/<p> instead of <h1>/<h2>, detect headings heuristically
                h_lvl = cls._detect_heading_level(txt)
                if h_lvl in (1, 2) and len(txt) <= 100:
                    if current.paragraphs or current.bullets or current.tables:
                        sections.append(current)
                    clean_title = re.sub(r"^\d+(\.\d+)*\.?\s+", "", txt).rstrip(":").strip() or txt
                    if h_lvl == 1:
                        current_h1 = clean_title
                    current = TLMSection(
                        title=clean_title,
                        level=h_lvl,
                        parent_title=current_h1 if h_lvl == 2 else doc_title,
                    )
                else:
                    current.paragraphs.append(txt)
            elif kind == "bullet":
                txt = cls._clean_text(ev[1])
                if txt and not cls._is_noise_line(txt):
                    current.bullets.append(txt)
            elif kind == "table":
                rows_data = [
                    [cls._clean_text(c) for c in row]
                    for row in ev[1]
                    if any(cls._clean_text(c) for c in row)
                ]
                if len(rows_data) >= 2 and len(rows_data[0]) >= 2:
                    current.tables.append(rows_data)
                    all_tables.append((current.title, rows_data))

        if current.paragraphs or current.bullets or current.tables:
            sections.append(current)

        # Fallback: if HTML had raw text with line breaks and no structured blocks
        if not sections and not saw_explicit_heading:
            plain = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", raw_html, flags=re.IGNORECASE | re.DOTALL)
            plain = html.unescape(re.sub(r"<[^>]+>", "\n", plain))
            doc_title, sections = cls._parse_lines_to_sections(plain.splitlines(), default_title)

        return doc_title, sections, all_tables

    @classmethod
    def _parse_html(cls, path: Path) -> Tuple[str, List[TLMSection], List[Tuple[str, List[List[str]]]]]:
        raw_bytes = path.read_bytes()
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                raw_html = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raw_html = raw_bytes.decode("utf-8", errors="ignore")

        default_title = path.stem.replace("_", " ").replace("-", " ").title()
        return cls._parse_html_string(raw_html, default_title)

    @classmethod
    def _parse_zip(cls, path: Path) -> Tuple[str, List[TLMSection], List[Tuple[str, List[List[str]]]]]:
        """
        Safely inspects a .zip archive and extracts TLM content.
        Prioritizes .html/.htm documents inside the ZIP (including nested folders),
        and also supports .pdf, .docx, .txt, and .md files if present.
        """
        if not zipfile.is_zipfile(path):
            raise ValueError(f"Invalid or corrupted ZIP archive: {path}")

        zip_default_title = path.stem.replace("_", " ").replace("-", " ").title()
        combined_sections: List[TLMSection] = []
        combined_tables: List[Tuple[str, List[List[str]]]] = []
        detected_title = ""

        with zipfile.ZipFile(path, "r") as zf:
            members: List[zipfile.ZipInfo] = []
            for info in zf.infolist():
                if info.is_dir():
                    continue
                norm = info.filename.replace("\\", "/")
                parts = [p for p in norm.split("/") if p]
                # Skip macOS metadata, hidden files, and unsafe path traversal entries
                if not parts or any(p.startswith((".", "__MACOSX")) or p == ".." for p in parts):
                    continue
                ext = Path(parts[-1]).suffix.lower()
                if ext in cls.ZIP_INNER_EXTENSIONS:
                    members.append(info)

            if not members:
                raise ValueError(
                    f"No supported TLM documents (.html, .htm, .pdf, .docx, .txt, .md) found inside '{path.name}'."
                )

            # Prefer HTML files if present inside the ZIP (the primary TLM-in-ZIP format),
            # otherwise fall back to any other supported document formats inside the ZIP.
            html_members = [m for m in members if Path(m.filename).suffix.lower() in (".html", ".htm")]
            target_members = html_members if html_members else members

            # Sort naturally so multi-page HTML TLMs (page1, page2, ..., page10) stay in order,
            # putting index.html / main.html first when present.
            def _member_sort_key(info: zipfile.ZipInfo):
                name_low = Path(info.filename).name.lower()
                is_index = 0 if name_low in ("index.html", "index.htm", "main.html", "tlm.html") else 1
                return (is_index, _natural_sort_key(info.filename))

            target_members.sort(key=_member_sort_key)

            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_root = Path(tmpdir)
                for idx, info in enumerate(target_members):
                    inner_name = Path(info.filename).name
                    ext = Path(inner_name).suffix.lower()
                    data = zf.read(info)

                    if ext in (".html", ".htm"):
                        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
                            try:
                                raw_html = data.decode(enc)
                                break
                            except UnicodeDecodeError:
                                continue
                        else:
                            raw_html = data.decode("utf-8", errors="ignore")
                        fallback_t = (
                            zip_default_title
                            if Path(inner_name).stem.lower() in ("index", "main", "content", "page")
                            else Path(inner_name).stem.replace("_", " ").replace("-", " ").title()
                        )
                        t, secs, tbls = cls._parse_html_string(raw_html, fallback_t)
                    else:
                        # Write non-HTML member to an isolated temp path (prevents Zip Slip)
                        safe_out = tmp_root / f"member_{idx}{ext}"
                        safe_out.write_bytes(data)
                        if ext == ".docx":
                            t, secs, tbls = cls._parse_docx(safe_out)
                        elif ext == ".pdf":
                            t, secs, tbls = cls._parse_pdf(safe_out)
                        else:
                            t, secs, tbls = cls._parse_text_file(safe_out)

                    if not detected_title and t and t.lower() not in ("index", "document", "home"):
                        detected_title = t
                    combined_sections.extend(secs)
                    combined_tables.extend(tbls)

        return detected_title or zip_default_title, combined_sections, combined_tables

    @classmethod
    def _parse_lines_to_sections(
        cls, lines: List[str], default_title: str
    ) -> Tuple[str, List[TLMSection]]:
        sections: List[TLMSection] = []
        doc_title = ""
        current_h1 = default_title
        current_section = TLMSection(title="Overview & Core Concepts", level=1, parent_title=default_title)
        para_buffer: List[str] = []

        def flush_para():
            nonlocal para_buffer
            if para_buffer:
                joined = " ".join(para_buffer).strip()
                joined = re.sub(r"\s{2,}", " ", joined)
                if len(joined) >= 20:
                    current_section.paragraphs.append(joined)
                para_buffer = []

        for raw_line in lines:
            line = cls._clean_text(raw_line)
            if cls._is_noise_line(line):
                flush_para()
                continue

            if not doc_title and len(line) <= 110 and len(line.split()) >= 2:
                doc_title = line.rstrip(":")

            h_level = cls._detect_heading_level(line)
            if h_level in (1, 2):
                flush_para()
                if current_section.paragraphs or current_section.bullets or current_section.tables:
                    sections.append(current_section)
                clean_title = re.sub(r"^\d+(\.\d+)*\.?\s+", "", line).rstrip(":").strip()
                if h_level == 1:
                    current_h1 = clean_title
                current_section = TLMSection(
                    title=clean_title or line,
                    level=h_level,
                    parent_title=current_h1 if h_level == 2 else doc_title,
                )
                continue

            bullet_match = cls.BULLET_PATTERN.match(line)
            if bullet_match:
                flush_para()
                b_text = bullet_match.group(1).strip()
                if len(b_text) >= 8:
                    current_section.bullets.append(b_text)
                continue

            if para_buffer and para_buffer[-1].endswith((".", "!", "?", ":")) and len(" ".join(para_buffer)) > 260:
                flush_para()
            para_buffer.append(line)

        flush_para()
        if current_section.paragraphs or current_section.bullets or current_section.tables:
            sections.append(current_section)

        return doc_title or default_title, sections

    @classmethod
    def _parse_text_file(cls, path: Path) -> Tuple[str, List[TLMSection], List[Tuple[str, List[List[str]]]]]:
        raw = path.read_text(encoding="utf-8", errors="ignore")
        processed_lines: List[str] = []
        for line in raw.splitlines():
            m = re.match(r"^(#{1,3})\s+(.*)$", line.strip())
            if m:
                hashes, title = m.group(1), m.group(2).strip()
                prefix = "1. " if len(hashes) == 1 else "1.1 "
                processed_lines.append(f"{prefix}{title}")
            else:
                processed_lines.append(line)
        title, sections = cls._parse_lines_to_sections(processed_lines, path.stem)
        return title, sections, []

    @classmethod
    def _parse_docx(cls, path: Path) -> Tuple[str, List[TLMSection], List[Tuple[str, List[List[str]]]]]:
        doc = Document(str(path))
        sections: List[TLMSection] = []
        all_tables: List[Tuple[str, List[List[str]]]] = []
        doc_title = ""
        current_h1 = path.stem.replace("_", " ").title()
        current = TLMSection(title="Overview & Core Concepts", level=1, parent_title=current_h1)

        para_map = {p._p: p for p in doc.paragraphs}
        table_map = {t._tbl: t for t in doc.tables}

        for child in doc.element.body:
            if child in para_map:
                p = para_map[child]
                txt = cls._clean_text(p.text)
                if not txt or cls._is_noise_line(txt):
                    continue
                sname = (p.style.name or "").lower() if p.style else ""

                if sname == "title" and not doc_title:
                    doc_title = txt
                    continue

                is_bold_short = (
                    len(txt) <= 95
                    and not txt.endswith(".")
                    and bool(p.runs)
                    and all((r.bold or not r.text.strip()) for r in p.runs)
                )

                h_level = 0
                if "heading 1" in sname:
                    h_level = 1
                elif "heading 2" in sname or "heading 3" in sname:
                    h_level = 2
                elif is_bold_short:
                    h_level = 2
                else:
                    h_level = cls._detect_heading_level(txt)

                if h_level in (1, 2):
                    if current.paragraphs or current.bullets or current.tables:
                        sections.append(current)
                    clean_title = re.sub(r"^\d+(\.\d+)*\.?\s+", "", txt).rstrip(":").strip()
                    if not doc_title:
                        doc_title = clean_title
                    if h_level == 1:
                        current_h1 = clean_title
                    current = TLMSection(
                        title=clean_title or txt,
                        level=h_level,
                        parent_title=current_h1 if h_level == 2 else doc_title,
                    )
                elif "list" in sname or cls.BULLET_PATTERN.match(txt):
                    m = cls.BULLET_PATTERN.match(txt)
                    current.bullets.append(m.group(1).strip() if m else txt)
                else:
                    current.paragraphs.append(txt)

            elif child in table_map:
                tbl = table_map[child]
                rows_data: List[List[str]] = []
                for row in tbl.rows:
                    cells = [cls._clean_text(c.text).replace("\n", " ") for c in row.cells]
                    if any(cells):
                        rows_data.append(cells)
                if len(rows_data) >= 2:
                    current.tables.append(rows_data)
                    all_tables.append((current.title, rows_data))

        if current.paragraphs or current.bullets or current.tables:
            sections.append(current)

        return doc_title or current_h1, sections, all_tables

    @classmethod
    def _parse_pdf(cls, path: Path) -> Tuple[str, List[TLMSection], List[Tuple[str, List[List[str]]]]]:
        lines: List[str] = []
        extracted_tables: List[Tuple[str, List[List[str]]]] = []

        if pdfplumber is not None:
            with pdfplumber.open(str(path)) as pdf:
                for page_idx, page in enumerate(pdf.pages, start=1):
                    txt = page.extract_text(x_tolerance=2, y_tolerance=3) or ""
                    lines.extend(txt.splitlines())
                    try:
                        tables = page.extract_tables() or []
                        for raw_tbl in tables:
                            cleaned_rows = [
                                [cls._clean_text(cell or "").replace("\n", " ") for cell in row]
                                for row in raw_tbl
                                if row and any((c or "").strip() for c in row)
                            ]
                            if len(cleaned_rows) >= 2 and len(cleaned_rows[0]) >= 2:
                                extracted_tables.append((f"Page {page_idx} Table", cleaned_rows))
                    except Exception:
                        pass
        elif pypdf is not None:
            reader = pypdf.PdfReader(str(path))
            for page in reader.pages:
                txt = page.extract_text() or ""
                lines.extend(txt.splitlines())
        else:
            raise ImportError(
                "To parse PDF TLM files, install pdfplumber or pypdf:\n"
                "    pip install pdfplumber pypdf"
            )

        title, sections = cls._parse_lines_to_sections(lines, path.stem.replace("_", " ").title())
        return title, sections, extracted_tables


# ===========================================================================
# 3. DETERMINISTIC OFFLINE QUESTION ANALYZER, KEYWORD NAMER & BM25 ENGINE
# ===========================================================================

STOPWORDS = {
    "a", "about", "above", "after", "again", "against", "all", "am", "an", "and",
    "any", "are", "as", "at", "be", "because", "been", "before", "being", "below",
    "between", "both", "but", "by", "can", "could", "did", "do", "does", "doing",
    "down", "during", "each", "few", "for", "from", "further", "had", "has", "have",
    "having", "he", "her", "here", "hers", "herself", "him", "himself", "his", "how",
    "i", "if", "in", "into", "is", "it", "its", "itself", "just", "me", "more",
    "most", "my", "myself", "no", "nor", "not", "now", "of", "off", "on", "once",
    "only", "or", "other", "our", "ours", "out", "over", "own", "same", "she",
    "should", "so", "some", "such", "than", "that", "the", "their", "theirs", "them",
    "themselves", "then", "there", "these", "they", "this", "those", "through", "to",
    "too", "under", "until", "up", "very", "was", "we", "were", "what", "when",
    "where", "which", "while", "who", "whom", "why", "will", "with", "would", "you",
    "your", "yours", "along", "also", "various", "different", "major", "main", "key",
    "explain", "discuss", "describe", "elaborate", "write", "detail", "detailed",
    "long", "answer", "note", "notes", "short", "essay", "question", "briefly",
    "clearly", "suitably", "suitable", "examples", "example", "using", "based", "tlm",
    "analyze", "analyse", "evaluate", "critically", "compare", "contrast", "outline",
    "differentiate", "distinguish", "enumerate", "examine", "illustrate", "define",
    "meant", "meaning", "give", "state", "list", "mention", "highlight", "provide",
}


def build_keyword_filename(
    question: str,
    fallback_title: str = "Long_Answer_Output",
    max_words: int = 5,
    max_chars: int = 60,
) -> str:
    """
    Build a clean, Windows/macOS/Linux-safe .docx filename from the core
    keywords in the user's question (preserving acronyms & readable Title Case).
    """
    source_text = question.strip() if question and question.strip() else fallback_title.strip()
    if not source_text:
        return "Long_Answer_Output.docx"

    # Strip leading academic command verbs so topic keywords come first
    cleaned = re.sub(
        r"^(?:critically\s+)?(?:explain|discuss|describe|analyze|analyse|evaluate|"
        r"elaborate(?:\s+on)?|compare\s+and\s+contrast|differentiate\s+between|"
        r"distinguish\s+between|write\s+(?:a\s+)?(?:detailed|long|comprehensive|short)?\s*"
        r"(?:note|essay|answer)\s+on|what\s+(?:is|are)\s+(?:meant\s+by)?|how\s+(?:does|do|is|are)|"
        r"enumerate|outline|examine|illustrate|define)\s+",
        "",
        source_text,
        flags=re.IGNORECASE,
    )
    cleaned = re.sub(r"\s+with\s+suitable\s+examples?$", "", cleaned, flags=re.IGNORECASE)

    # Extract surface words (keep acronyms like ROI, NPV, SWOT, HR, AI intact)
    raw_words = re.findall(r"[A-Za-z0-9]+(?:'[A-Za-z0-9]+)?", cleaned)
    keywords: List[str] = []
    seen_lower = set()

    for w in raw_words:
        w_clean = w.replace("'", "")
        low = w_clean.lower()
        if not w_clean or low in STOPWORDS or low in seen_lower:
            continue
        if len(w_clean) == 1 and not w_clean.isdigit():
            continue
        seen_lower.add(low)
        # Preserve uppercase acronyms (e.g., ROI, GDP, MBA, SWOT, NPV)
        if w_clean.isupper() and 2 <= len(w_clean) <= 6:
            formatted = w_clean
        else:
            formatted = w_clean.capitalize()
        keywords.append(formatted)
        if len(keywords) >= max_words:
            break

    # Fallback if the question only contained stopwords
    if not keywords:
        fallback_words = re.findall(r"[A-Za-z0-9]+", fallback_title or "Long_Answer")
        keywords = [w.capitalize() for w in fallback_words[:max_words]] or ["Long", "Answer"]

    stem = "_".join(keywords)
    # Remove any filesystem-illegal characters just in case
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", stem)
    stem = re.sub(r"_+", "_", stem).strip("._ ")
    if len(stem) > max_chars:
        parts = stem.split("_")
        trimmed: List[str] = []
        for p in parts:
            cand = "_".join(trimmed + [p])
            if len(cand) <= max_chars:
                trimmed.append(p)
            else:
                break
        stem = "_".join(trimmed) if trimmed else stem[:max_chars].rstrip("_")

    return f"{stem or 'Long_Answer_Output'}.docx"


def tokenize(text: str) -> List[str]:
    """Lowercase tokenizer with lightweight deterministic suffix normalization."""
    raw_tokens = re.findall(r"[a-zA-Z][a-zA-Z0-9-]{1,}", text.lower())
    out: List[str] = []
    for tok in raw_tokens:
        if tok in STOPWORDS or len(tok) <= 2:
            continue
        if len(tok) > 5 and tok.endswith("ies"):
            tok = tok[:-3] + "y"
        elif len(tok) > 5 and tok.endswith("ing"):
            tok = tok[:-3]
        elif len(tok) > 4 and tok.endswith("ed"):
            tok = tok[:-2]
        elif len(tok) > 4 and tok.endswith("es"):
            tok = tok[:-2]
        elif len(tok) > 3 and tok.endswith("s") and not tok.endswith("ss"):
            tok = tok[:-1]
        if tok not in STOPWORDS and len(tok) >= 2:
            out.append(tok)
    return out


def extract_bigrams(tokens: List[str]) -> List[str]:
    return [f"{tokens[i]} {tokens[i + 1]}" for i in range(len(tokens) - 1)]


def split_sentences(text: str) -> List[str]:
    cleaned = re.sub(r"\s+", " ", text).strip()
    if not cleaned:
        return []
    sents = re.split(r"(?<=[.!?])\s+(?=[A-Z0-9(\"'])", cleaned)
    return [s.strip() for s in sents if len(s.strip()) >= 25]


@dataclass
class StructuredSectionOutput:
    """One rendered Heading 1 section in the final Word answer."""

    heading: str
    paragraphs: List[str] = field(default_factory=list)
    subsections: List[Tuple[str, List[str], List[str]]] = field(default_factory=list)
    bullets: List[str] = field(default_factory=list)
    table: Optional[Tuple[str, List[List[str]]]] = None


@dataclass
class SynthesizedAnswer:
    """Complete structured document ready to be rendered into .docx."""

    title: str
    subtitle: str
    question: str
    source_files: List[str]
    sections: List[StructuredSectionOutput]
    total_words: int = 0


class OfflineAnswerEngine:
    """
    Deterministic BM25 + structural synthesizer that builds a comprehensive
    academic long answer strictly from the uploaded TLM without any AI.
    """

    DEPTH_LIMITS = {
        "standard": {"max_sections": 5, "max_paras_per_sec": 3, "max_bullets": 6},
        "comprehensive": {"max_sections": 8, "max_paras_per_sec": 5, "max_bullets": 10},
        "exhaustive": {"max_sections": 14, "max_paras_per_sec": 8, "max_bullets": 15},
    }

    @staticmethod
    def detect_question_intent(question: str) -> str:
        q = question.lower()
        if any(w in q for w in ("compare", "contrast", "differentiate", "distinguish", "difference", " vs ")):
            return "comparative"
        if any(w in q for w in ("step", "process", "stage", "procedure", "workflow", "phase", "implement")):
            return "process"
        if any(w in q for w in ("advantage", "disadvantage", "benefit", "limitation", "merit", "demerit", "challenge")):
            return "evaluative"
        if any(w in q for w in ("type", "classif", "categor", "kind", "method", "technique", "tool")):
            return "classification"
        return "analytical"

    @staticmethod
    def build_academic_title(question: str, tlm_title: str) -> Tuple[str, str]:
        if not question.strip():
            return (
                tlm_title.strip().title(),
                "Comprehensive Academic Reference & Structured Long-Answer Guide",
            )
        cleaned = question.strip().rstrip("?.")
        cleaned = re.sub(
            r"^(?:critically\s+)?(?:explain|discuss|describe|analyze|analyse|evaluate|"
            r"elaborate(?:\s+on)?|compare(?:\s+and\s+contrast)?|differentiate\s+between|"
            r"distinguish\s+between|write\s+(?:a\s+)?(?:detailed|long|comprehensive)?\s*"
            r"(?:note|essay|answer)\s+on|what\s+(?:is|are)\s+(?:meant\s+by)?|how\s+does|"
            r"enumerate|outline|examine|illustrate)\s+",
            "",
            cleaned,
            flags=re.IGNORECASE,
        ).strip()
        cleaned = re.sub(r"\s+with\s+suitable\s+examples?$", "", cleaned, flags=re.IGNORECASE)
        if len(cleaned) > 115:
            cleaned = cleaned[:115].rsplit(" ", 1)[0].rstrip(",;:-")
        small = {"of", "and", "in", "to", "for", "the", "a", "an", "on", "with", "vs", "or", "by", "as", "at", "along"}
        words = cleaned.split()
        titled = [
            w if w.isupper() else (w.lower() if (i > 0 and w.lower() in small) else w.capitalize())
            for i, w in enumerate(words)
        ]
        title = " ".join(titled) if titled else tlm_title
        subtitle = f"Comprehensive Academic Analysis Derived from {tlm_title}"
        return title, subtitle

    @classmethod
    def _bm25_scores(
        cls, query: str, sections: List[TLMSection]
    ) -> List[Tuple[float, TLMSection]]:
        if not query.strip():
            return [(1.0, sec) for sec in sections]

        q_tokens = tokenize(query)
        q_bigrams = set(extract_bigrams(q_tokens))
        if not q_tokens:
            return [(1.0, sec) for sec in sections]

        docs_tokens = [tokenize(sec.full_text) for sec in sections]
        title_tokens_list = [tokenize(f"{sec.parent_title} {sec.title}") for sec in sections]

        n_docs = max(len(sections), 1)
        avgdl = sum(len(dt) for dt in docs_tokens) / n_docs or 1.0
        df = Counter()
        for dt in docs_tokens:
            for term in set(dt):
                df[term] += 1

        k1, b = 1.5, 0.75
        scored: List[Tuple[float, TLMSection]] = []

        for sec, dt, tt in zip(sections, docs_tokens, title_tokens_list):
            tf = Counter(dt)
            title_tf = Counter(tt)
            dl = len(dt) or 1
            score = 0.0

            for term in set(q_tokens):
                if term in tf:
                    idf = math.log(1 + (n_docs - df[term] + 0.5) / (df[term] + 0.5))
                    freq = tf[term]
                    score += idf * (freq * (k1 + 1)) / (freq + k1 * (1 - b + b * dl / avgdl))
                if term in title_tf:
                    score += 3.2

            sec_bigrams = set(extract_bigrams(dt))
            overlap_bigrams = q_bigrams.intersection(sec_bigrams)
            score += 2.5 * len(overlap_bigrams)

            covered = sum(1 for t in set(q_tokens) if t in tf or t in title_tf)
            score *= 1.0 + (0.4 * covered / max(len(set(q_tokens)), 1))

            scored.append((score, sec))

        return scored

    @staticmethod
    def _rank_paragraphs(
        paragraphs: List[str], query_tokens: List[str], limit: int
    ) -> List[str]:
        if not paragraphs:
            return []
        if not query_tokens or len(paragraphs) <= limit:
            return paragraphs[:limit]

        q_set = set(query_tokens)
        scored = []
        for idx, p in enumerate(paragraphs):
            ptoks = tokenize(p)
            overlap = sum(1 for t in ptoks if t in q_set)
            pos_bonus = 0.5 if idx == 0 else 0.0
            density = overlap / (math.sqrt(len(ptoks)) + 1.0)
            scored.append((density + pos_bonus, idx, p))

        top = sorted(scored, key=lambda x: x[0], reverse=True)[:limit]
        top.sort(key=lambda x: x[1])
        return [item[2] for item in top]

    @staticmethod
    def _build_summary_table(
        selected_sections: List[TLMSection],
        matched_tables: List[Tuple[str, List[List[str]]]],
        intent: str,
    ) -> Tuple[str, List[List[str]]]:
        for caption, rows in matched_tables:
            col_count = len(rows[0])
            if 2 <= col_count <= 5 and 2 <= len(rows) <= 12:
                normalized = [(r + [""] * col_count)[:col_count] for r in rows]
                return (f"Structured Reference Matrix ({caption})", normalized)

        if intent == "comparative":
            header = ["Dimension / Concept", "Core Principle & Mechanism", "Operational Significance"]
        elif intent == "process":
            header = ["Stage / Phase", "Key Activities & Inputs", "Expected Outcome"]
        elif intent == "evaluative":
            header = ["Focus Area", "Primary Strengths / Mechanics", "Key Considerations / Scope"]
        else:
            header = ["Core Concept / Component", "Key Definition & Mechanism", "Primary Takeaways"]

        rows: List[List[str]] = [header]
        for sec in selected_sections[:7]:
            sents = split_sentences(" ".join(sec.paragraphs))
            first_sent = sents[0] if sents else (sec.bullets[0] if sec.bullets else sec.title)
            second_sent = (
                sents[1]
                if len(sents) > 1
                else (sec.bullets[0] if sec.bullets else "Integral component of the framework discussed in the TLM.")
            )
            col2 = first_sent[:210].rsplit(" ", 1)[0] + ("..." if len(first_sent) > 210 else "")
            col3 = second_sent[:190].rsplit(" ", 1)[0] + ("..." if len(second_sent) > 190 else "")
            rows.append([sec.title, col2, col3])

        return ("Comparative Summary of Key Concepts", rows)

    @staticmethod
    def _extract_intro_and_conclusion(
        selected_sections: List[TLMSection], question: str, tlm_title: str
    ) -> Tuple[List[str], List[str]]:
        intro_paras: List[str] = []
        concl_sentences: List[str] = []

        for sec in selected_sections[:2]:
            for p in sec.paragraphs:
                if len(p.split()) >= 20 and p not in intro_paras:
                    intro_paras.append(p)
                    break

        if not intro_paras and selected_sections:
            for sec in selected_sections:
                if sec.bullets:
                    intro_paras.append(
                        f"This analysis examines {sec.title.lower()} based on {tlm_title}, "
                        f"focusing on: " + "; ".join(sec.bullets[:3]) + "."
                    )
                    break

        if not intro_paras:
            intro_paras.append(
                f"This document presents a structured academic analysis drawn from {tlm_title}, "
                f"systematically examining the core concepts, principles, and practical applications "
                f"relevant to the topic."
            )

        for sec in selected_sections[:5]:
            all_sents = split_sentences(" ".join(sec.paragraphs))
            if all_sents:
                candidate = all_sents[-1]
                if candidate not in concl_sentences and len(candidate.split()) >= 12:
                    concl_sentences.append(candidate)

        if concl_sentences:
            concl_para_1 = " ".join(concl_sentences[:3])
            section_names = ", ".join(s.title for s in selected_sections[:4])
            concl_para_2 = (
                f"In synthesis, a thorough understanding of {section_names} provides a cohesive "
                f"foundation for evaluating and applying these concepts in real-world organizational "
                f"and analytical contexts as outlined in {tlm_title}."
            )
            concl_paras = [concl_para_1, concl_para_2]
        else:
            concl_paras = [
                f"Collectively, the principles, frameworks, and structured components presented above "
                f"establish a comprehensive foundation derived directly from {tlm_title}."
            ]

        return intro_paras, concl_paras

    @classmethod
    def synthesize(
        cls,
        parsed_tlm: ParsedTLM,
        question: str = "",
        depth: str = "comprehensive",
    ) -> SynthesizedAnswer:
        limits = cls.DEPTH_LIMITS.get(depth, cls.DEPTH_LIMITS["comprehensive"])
        intent = cls.detect_question_intent(question)
        title, subtitle = cls.build_academic_title(question, parsed_tlm.document_title)
        q_tokens = tokenize(question)

        scored = cls._bm25_scores(question, parsed_tlm.sections)

        if question.strip():
            scored_sorted = sorted(scored, key=lambda x: x[0], reverse=True)
            positive = [s for sc, s in scored_sorted if sc > 0.15]
            selected = positive[: limits["max_sections"]] if positive else [s for _, s in scored_sorted[: limits["max_sections"]]]
        else:
            selected = [s for _, s in scored[: limits["max_sections"]]]

        selected_ordered = sorted(selected, key=lambda s: s.order_index)

        intro_paras, concl_paras = cls._extract_intro_and_conclusion(
            selected_ordered, question, parsed_tlm.document_title
        )

        final_sections: List[StructuredSectionOutput] = []

        final_sections.append(
            StructuredSectionOutput(
                heading="Introduction and Conceptual Overview",
                paragraphs=intro_paras,
            )
        )

        grouped: Dict[str, List[TLMSection]] = {}
        group_order: List[str] = []
        used_intro_set = set(intro_paras)

        for sec in selected_ordered:
            parent_key = sec.parent_title if (sec.level == 2 and sec.parent_title and sec.parent_title != parsed_tlm.document_title) else sec.title
            if parent_key not in grouped:
                grouped[parent_key] = []
                group_order.append(parent_key)
            grouped[parent_key].append(sec)

        matched_tables: List[Tuple[str, List[List[str]]]] = []
        for sec in selected_ordered:
            for tbl in sec.tables:
                matched_tables.append((sec.title, tbl))
        if not matched_tables and parsed_tlm.all_tables:
            for cap, tbl in parsed_tlm.all_tables:
                flat = " ".join(" ".join(r) for r in tbl)
                if not q_tokens or any(t in tokenize(flat) for t in q_tokens):
                    matched_tables.append((cap, tbl))

        for group_title in group_order:
            members = grouped[group_title]
            sec_out = StructuredSectionOutput(heading=group_title)

            if len(members) == 1 and members[0].title == group_title:
                m = members[0]
                non_dup_paras = [p for p in m.paragraphs if p not in used_intro_set]
                if not non_dup_paras:
                    non_dup_paras = m.paragraphs
                sec_out.paragraphs = cls._rank_paragraphs(
                    non_dup_paras, q_tokens, limits["max_paras_per_sec"]
                )
                sec_out.bullets = m.bullets[: limits["max_bullets"]]
                if m.tables:
                    sec_out.table = (f"Key Data & Reference Table — {m.title}", m.tables[0])
            else:
                for m in members:
                    non_dup_paras = [p for p in m.paragraphs if p not in used_intro_set]
                    if not non_dup_paras:
                        non_dup_paras = m.paragraphs
                    ranked_p = cls._rank_paragraphs(
                        non_dup_paras, q_tokens, max(2, limits["max_paras_per_sec"] - 1)
                    )
                    sub_bullets = m.bullets[: limits["max_bullets"]]
                    if m.title == group_title:
                        sec_out.paragraphs.extend(ranked_p)
                        sec_out.bullets.extend(sub_bullets)
                    else:
                        sec_out.subsections.append((m.title, ranked_p, sub_bullets))

            if sec_out.paragraphs or sec_out.subsections or sec_out.bullets or sec_out.table:
                if (
                    len(final_sections) == 1
                    and re.match(r"^introduction\b", sec_out.heading, re.IGNORECASE)
                    and sec_out.subsections
                ):
                    sec_out.heading = re.sub(
                        r"^introduction\s+(?:to|of)\s+", "Core Framework of ", sec_out.heading, flags=re.IGNORECASE
                    )
                final_sections.append(sec_out)

        table_caption, table_rows = cls._build_summary_table(selected_ordered, matched_tables, intent)
        if len(table_rows) >= 2:
            final_sections.append(
                StructuredSectionOutput(
                    heading="Structured Synthesis and Comparative Matrix",
                    paragraphs=[
                        "The table below consolidates the principal concepts, mechanisms, and analytical "
                        "takeaways extracted from the learning material for quick academic reference."
                    ],
                    table=(table_caption, table_rows),
                )
            )

        final_sections.append(
            StructuredSectionOutput(
                heading="Conclusion",
                paragraphs=concl_paras,
            )
        )

        total_words = len(title.split()) + len(subtitle.split())
        for fs in final_sections:
            total_words += len(fs.heading.split())
            total_words += sum(len(p.split()) for p in fs.paragraphs)
            total_words += sum(len(b.split()) for b in fs.bullets)
            for st, sp, sb in fs.subsections:
                total_words += len(st.split()) + sum(len(p.split()) for p in sp) + sum(len(b.split()) for b in sb)
            if fs.table:
                total_words += sum(len(c.split()) for row in fs.table[1] for c in row)

        return SynthesizedAnswer(
            title=title,
            subtitle=subtitle,
            question=question.strip(),
            source_files=parsed_tlm.source_files,
            sections=final_sections,
            total_words=total_words,
        )


# ===========================================================================
# 4. ACADEMIC WORD DOCUMENT BUILDER (python-docx)
# ===========================================================================

class AcademicDocxBuilder:
    """Renders a SynthesizedAnswer into a polished .docx matching chat formatting."""

    def __init__(self, style_cfg: DocStyleConfig):
        self.cfg = style_cfg
        self.doc = Document()
        self._configure_base_styles()
        self._configure_page_setup()

    def _configure_page_setup(self) -> None:
        for section in self.doc.sections:
            section.top_margin = Inches(self.cfg.margin_top)
            section.bottom_margin = Inches(self.cfg.margin_bottom)
            section.left_margin = Inches(self.cfg.margin_left)
            section.right_margin = Inches(self.cfg.margin_right)
            section.different_first_page_header_footer = True

            hdr = section.header
            hp = hdr.paragraphs[0]
            hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            hrun = hp.add_run("Academic Long-Answer Document")
            hrun.font.name = self.cfg.font_name
            hrun.font.size = Pt(9)
            hrun.font.italic = True
            hrun.font.color.rgb = hex_to_rgb(self.cfg.subtitle_color)

            ftr = section.footer
            fp = ftr.paragraphs[0]
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r1 = fp.add_run("Page ")
            r1.font.name = self.cfg.font_name
            r1.font.size = Pt(9.5)
            r1.font.color.rgb = hex_to_rgb(self.cfg.subtitle_color)
            self._append_xml_field(fp, "PAGE")
            r2 = fp.add_run(" of ")
            r2.font.name = self.cfg.font_name
            r2.font.size = Pt(9.5)
            r2.font.color.rgb = hex_to_rgb(self.cfg.subtitle_color)
            self._append_xml_field(fp, "NUMPAGES")

    def _append_xml_field(self, paragraph, field_name: str) -> None:
        run = paragraph.add_run()
        run.font.name = self.cfg.font_name
        run.font.size = Pt(9.5)
        run.font.color.rgb = hex_to_rgb(self.cfg.subtitle_color)
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = f" {field_name} "
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        run._r.append(fld_begin)
        run._r.append(instr)
        run._r.append(fld_sep)
        run._r.append(fld_end)

    def _configure_base_styles(self) -> None:
        normal = self.doc.styles["Normal"]
        normal.font.name = self.cfg.font_name
        normal.font.size = Pt(self.cfg.body_size)
        normal.font.color.rgb = hex_to_rgb(self.cfg.body_color)
        normal.paragraph_format.line_spacing = self.cfg.line_spacing
        normal.paragraph_format.space_after = Pt(self.cfg.body_space_after)

        for style_name, size, hex_col, sb, sa in [
            ("Heading 1", self.cfg.h1_size, self.cfg.h1_color, self.cfg.h1_space_before, self.cfg.h1_space_after),
            ("Heading 2", self.cfg.h2_size, self.cfg.h2_color, self.cfg.h2_space_before, self.cfg.h2_space_after),
            ("Heading 3", self.cfg.h3_size, self.cfg.h3_color, self.cfg.h3_space_before, self.cfg.h3_space_after),
        ]:
            st = self.doc.styles[style_name]
            st.font.name = self.cfg.font_name
            st.font.size = Pt(size)
            st.font.bold = True
            st.font.color.rgb = hex_to_rgb(hex_col)
            st.paragraph_format.space_before = Pt(sb)
            st.paragraph_format.space_after = Pt(sa)
            st.paragraph_format.keep_with_next = True

    @staticmethod
    def _set_paragraph_bottom_border(paragraph, color_hex: str, size_eighths: int = 8) -> None:
        pPr = paragraph._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="{size_eighths}" w:space="4" w:color="{color_hex}"/>'
            f"</w:pBdr>"
        )
        pPr.append(pBdr)

    @staticmethod
    def _set_cell_shading(cell, color_hex: str) -> None:
        tcPr = cell._tc.get_or_add_tcPr()
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
        tcPr.append(shd)

    @staticmethod
    def _set_cell_margins(cell, top=90, bottom=90, left=130, right=130) -> None:
        tcPr = cell._tc.get_or_add_tcPr()
        tcMar = parse_xml(
            f'<w:tcMar {nsdecls("w")}>'
            f'<w:top w:w="{top}" w:type="dxa"/>'
            f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
            f'<w:left w:w="{left}" w:type="dxa"/>'
            f'<w:right w:w="{right}" w:type="dxa"/>'
            f"</w:tcMar>"
        )
        tcPr.append(tcMar)

    def _set_table_borders(self, table, color_hex: str) -> None:
        tblPr = table._tbl.tblPr
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{color_hex}"/>'
            f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
            f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{self.cfg.table_header_bg}"/>'
            f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
            f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
            f"</w:tblBorders>"
        )
        tblPr.append(borders)

    def add_title_block(self, title: str, subtitle: str) -> None:
        p_title = self.doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(2)
        p_title.paragraph_format.space_after = Pt(4)
        p_title.paragraph_format.line_spacing = 1.15
        r_title = p_title.add_run(title)
        r_title.font.name = self.cfg.font_name
        r_title.font.size = Pt(self.cfg.title_size)
        r_title.font.bold = True
        r_title.font.color.rgb = hex_to_rgb(self.cfg.title_color)

        p_sub = self.doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.paragraph_format.space_before = Pt(0)
        p_sub.paragraph_format.space_after = Pt(10)
        r_sub = p_sub.add_run(subtitle)
        r_sub.font.name = self.cfg.font_name
        r_sub.font.size = Pt(self.cfg.subtitle_size)
        r_sub.font.italic = True
        r_sub.font.color.rgb = hex_to_rgb(self.cfg.subtitle_color)
        self._set_paragraph_bottom_border(p_sub, self.cfg.accent_border_color, size_eighths=10)

    def add_question_callout(self, question: str) -> None:
        if not question.strip():
            return
        tbl = self.doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.cell(0, 0)
        self._set_cell_shading(cell, self.cfg.question_box_bg)
        self._set_cell_margins(cell, top=110, bottom=110, left=180, right=160)
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
            f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{self.cfg.h1_color}"/>'
            f"</w:tcBorders>"
        )
        tcPr.append(tcBorders)

        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.25
        r_lbl = p.add_run("Assignment Question: ")
        r_lbl.font.name = self.cfg.font_name
        r_lbl.font.size = Pt(11.0)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = hex_to_rgb(self.cfg.h1_color)

        r_q = p.add_run(question)
        r_q.font.name = self.cfg.font_name
        r_q.font.size = Pt(11.0)
        r_q.font.italic = True
        r_q.font.color.rgb = hex_to_rgb(self.cfg.body_color)

        spacer = self.doc.add_paragraph()
        spacer.paragraph_format.space_before = Pt(0)
        spacer.paragraph_format.space_after = Pt(4)

    def add_heading_1(self, number: int, text: str) -> None:
        p = self.doc.add_paragraph(style="Heading 1")
        p.paragraph_format.space_before = Pt(self.cfg.h1_space_before)
        p.paragraph_format.space_after = Pt(self.cfg.h1_space_after)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(f"{number}. {text}")
        run.font.name = self.cfg.font_name
        run.font.size = Pt(self.cfg.h1_size)
        run.font.bold = True
        run.font.color.rgb = hex_to_rgb(self.cfg.h1_color)
        self._set_paragraph_bottom_border(p, self.cfg.table_border_color, size_eighths=4)

    def add_heading_2(self, parent_num: int, sub_num: int, text: str) -> None:
        p = self.doc.add_paragraph(style="Heading 2")
        p.paragraph_format.space_before = Pt(self.cfg.h2_space_before)
        p.paragraph_format.space_after = Pt(self.cfg.h2_space_after)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(f"{parent_num}.{sub_num} {text}")
        run.font.name = self.cfg.font_name
        run.font.size = Pt(self.cfg.h2_size)
        run.font.bold = True
        run.font.color.rgb = hex_to_rgb(self.cfg.h2_color)

    def add_body_paragraph(self, text: str) -> None:
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = self.cfg.line_spacing
        p.paragraph_format.space_after = Pt(self.cfg.body_space_after)

        lead_match = re.match(r"^([A-Z][A-Za-z0-9 &/()-]{2,45}:)(\s+.*)$", text)
        if lead_match:
            r1 = p.add_run(lead_match.group(1))
            r1.font.name = self.cfg.font_name
            r1.font.size = Pt(self.cfg.body_size)
            r1.font.bold = True
            r1.font.color.rgb = hex_to_rgb(self.cfg.h1_color)
            r2 = p.add_run(lead_match.group(2))
            r2.font.name = self.cfg.font_name
            r2.font.size = Pt(self.cfg.body_size)
            r2.font.color.rgb = hex_to_rgb(self.cfg.body_color)
        else:
            r = p.add_run(text)
            r.font.name = self.cfg.font_name
            r.font.size = Pt(self.cfg.body_size)
            r.font.color.rgb = hex_to_rgb(self.cfg.body_color)

    def add_bullet_items(self, items: List[str]) -> None:
        for item in items:
            p = self.doc.add_paragraph(style="List Bullet")
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = self.cfg.line_spacing
            p.paragraph_format.space_after = Pt(4)

            lead_match = re.match(r"^([A-Za-z0-9 &/()-]{2,55}[:–-])(\s+.*)$", item)
            if lead_match:
                r1 = p.add_run(lead_match.group(1))
                r1.font.name = self.cfg.font_name
                r1.font.size = Pt(self.cfg.body_size)
                r1.font.bold = True
                r1.font.color.rgb = hex_to_rgb(self.cfg.body_color)
                r2 = p.add_run(lead_match.group(2))
                r2.font.name = self.cfg.font_name
                r2.font.size = Pt(self.cfg.body_size)
                r2.font.color.rgb = hex_to_rgb(self.cfg.body_color)
            else:
                r = p.add_run(item)
                r.font.name = self.cfg.font_name
                r.font.size = Pt(self.cfg.body_size)
                r.font.color.rgb = hex_to_rgb(self.cfg.body_color)

    def add_styled_table(self, caption: str, rows: List[List[str]]) -> None:
        if not rows or not rows[0]:
            return

        p_cap = self.doc.add_paragraph()
        p_cap.paragraph_format.space_before = Pt(6)
        p_cap.paragraph_format.space_after = Pt(4)
        p_cap.paragraph_format.keep_with_next = True
        rc = p_cap.add_run(caption)
        rc.font.name = self.cfg.font_name
        rc.font.size = Pt(10.5)
        rc.font.bold = True
        rc.font.italic = True
        rc.font.color.rgb = hex_to_rgb(self.cfg.h2_color)

        n_cols = len(rows[0])
        table = self.doc.add_table(rows=len(rows), cols=n_cols)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        self._set_table_borders(table, self.cfg.table_border_color)

        usable_width = 8.5 - (self.cfg.margin_left + self.cfg.margin_right)
        if n_cols == 2:
            col_widths = [usable_width * 0.30, usable_width * 0.70]
        elif n_cols == 3:
            col_widths = [usable_width * 0.24, usable_width * 0.42, usable_width * 0.34]
        else:
            col_widths = [usable_width / n_cols] * n_cols

        for r_idx, row_data in enumerate(rows):
            row_obj = table.rows[r_idx]
            trPr = row_obj._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            if r_idx == 0:
                trPr.append(OxmlElement("w:tblHeader"))

            for c_idx in range(n_cols):
                val = row_data[c_idx] if c_idx < len(row_data) else ""
                cell = row_obj.cells[c_idx]
                cell.width = Inches(col_widths[c_idx])
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                self._set_cell_margins(cell, top=85, bottom=85, left=115, right=115)

                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.15
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT

                run = p.add_run(val)
                run.font.name = self.cfg.font_name

                if r_idx == 0:
                    self._set_cell_shading(cell, self.cfg.table_header_bg)
                    run.font.size = Pt(self.cfg.table_header_size)
                    run.font.bold = True
                    run.font.color.rgb = hex_to_rgb(self.cfg.table_header_fg)
                else:
                    if r_idx % 2 == 0:
                        self._set_cell_shading(cell, self.cfg.table_zebra_bg)
                    run.font.size = Pt(self.cfg.table_body_size)
                    run.font.bold = (c_idx == 0)
                    run.font.color.rgb = hex_to_rgb(
                        self.cfg.h1_color if c_idx == 0 else self.cfg.body_color
                    )

        spacer = self.doc.add_paragraph()
        spacer.paragraph_format.space_before = Pt(0)
        spacer.paragraph_format.space_after = Pt(6)

    def build_and_save(self, answer: SynthesizedAnswer, output_path: str | Path) -> Path:
        if self.doc.sections:
            hdr_p = self.doc.sections[0].header.paragraphs[0]
            hdr_p.text = ""
            r = hdr_p.add_run(answer.title[:75])
            r.font.name = self.cfg.font_name
            r.font.size = Pt(9)
            r.font.italic = True
            r.font.color.rgb = hex_to_rgb(self.cfg.subtitle_color)

        self.add_title_block(answer.title, answer.subtitle)
        self.add_question_callout(answer.question)

        for idx, sec in enumerate(answer.sections, start=1):
            self.add_heading_1(idx, sec.heading)
            for para in sec.paragraphs:
                self.add_body_paragraph(para)
            if sec.bullets:
                self.add_bullet_items(sec.bullets)
            for sub_idx, (sub_title, sub_paras, sub_bullets) in enumerate(sec.subsections, start=1):
                self.add_heading_2(idx, sub_idx, sub_title)
                for sp in sub_paras:
                    self.add_body_paragraph(sp)
                if sub_bullets:
                    self.add_bullet_items(sub_bullets)
            if sec.table:
                self.add_styled_table(sec.table[0], sec.table[1])

        out = Path(output_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        self.doc.save(str(out))
        return out


# ===========================================================================
# 5. PIPELINE RUNNER + CLI + BUILT-IN DESKTOP GUI (tkinter)
# ===========================================================================

def resolve_output_path(
    output_path: Optional[str | Path],
    question: str,
    fallback_title: str,
    default_dir: Optional[Path] = None,
) -> Path:
    """
    Resolve the final .docx path:
      - If output_path is None -> <default_dir or cwd>/<Question_Keywords>.docx
      - If output_path is a directory (existing or ending with / or \\) -> <output_path>/<Question_Keywords>.docx
      - Otherwise -> ensure .docx suffix on explicit file path.
    """
    keyword_file = build_keyword_filename(question, fallback_title=fallback_title)
    base_dir = default_dir if default_dir is not None else Path.cwd()

    if output_path is None or str(output_path).strip() == "":
        return base_dir / keyword_file

    raw = str(output_path).strip()
    p = Path(raw)
    if raw.endswith(("/", "\\")) or (p.exists() and p.is_dir()) or p.suffix == "":
        return p / keyword_file

    if p.suffix.lower() != ".docx":
        p = p.with_suffix(".docx")
    return p


def run_pipeline(
    tlm_paths: Sequence[str | Path],
    question: str,
    output_path: Optional[str | Path] = None,
    preset: str = "classic_academic",
    template_docx: Optional[str | Path] = None,
    depth: str = "comprehensive",
) -> Tuple[Path, SynthesizedAnswer, Dict[str, str]]:
    """End-to-end offline pipeline: TLM (ZIP/HTML/PDF/DOCX/TXT) + Question -> Keyword-named .docx."""
    if template_docx:
        style_cfg, style_report = TemplateStyleExtractor.inspect_template(template_docx, base_preset=preset)
    else:
        style_cfg = dataclasses.replace(STYLE_PRESETS.get(preset, STYLE_PRESETS["classic_academic"]))
        style_report = {
            "source": f"Preset ({style_cfg.name})",
            "font": f"{style_cfg.font_name} ({style_cfg.body_size}pt body)",
            "h1": f"{style_cfg.h1_size}pt #{style_cfg.h1_color}",
            "h2": f"{style_cfg.h2_size}pt #{style_cfg.h2_color}",
            "margins_in": f"T:{style_cfg.margin_top}, B:{style_cfg.margin_bottom}, L:{style_cfg.margin_left}, R:{style_cfg.margin_right}",
            "table_header": f"#{style_cfg.table_header_bg}",
        }

    parsed_tlm = TLMParser.parse_files(tlm_paths)
    answer = OfflineAnswerEngine.synthesize(parsed_tlm, question=question, depth=depth)

    tlm_dir = Path(tlm_paths[0]).resolve().parent if tlm_paths else Path.cwd()
    final_output = resolve_output_path(
        output_path=output_path,
        question=question,
        fallback_title=parsed_tlm.document_title,
        default_dir=tlm_dir,
    )

    builder = AcademicDocxBuilder(style_cfg)
    saved_path = builder.build_and_save(answer, final_output)
    return saved_path, answer, style_report


def launch_gui() -> None:
    """Launch a clean local desktop UI supporting ZIP/HTML/PDF/DOCX TLM upload and auto-naming."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Offline TLM Long-Answer Word Generator v2 (Zero AI)")
    root.geometry("780x670")
    root.minsize(700, 600)

    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        pass

    tlm_files_var = tk.StringVar(value="")
    selected_tlm_paths: List[str] = []
    template_var = tk.StringVar(value="")
    output_dir_var = tk.StringVar(value=str(Path.cwd()))
    output_var = tk.StringVar(value=str(Path.cwd() / "Long_Answer_Output.docx"))
    auto_name_var = tk.BooleanVar(value=True)
    preset_var = tk.StringVar(value="classic_academic")
    depth_var = tk.StringVar(value="comprehensive")
    status_var = tk.StringVar(
        value="Ready. Upload a TLM (.zip with HTML, .html, .pdf, .docx, or .txt) and enter your question."
    )

    main = ttk.Frame(root, padding=16)
    main.pack(fill="both", expand=True)

    ttk.Label(
        main,
        text="Offline TLM to Formatted Word (.docx) Generator — v2",
        font=("Segoe UI", 14, "bold"),
    ).pack(anchor="w")
    ttk.Label(
        main,
        text="Supports ZIP (HTML inside), HTML, PDF, DOCX, TXT — Auto-names .docx from Question Keywords",
        font=("Segoe UI", 9),
    ).pack(anchor="w", pady=(2, 12))

    # 1. TLM file picker
    f_tlm = ttk.LabelFrame(main, text="1. Upload TLM File(s) (.zip, .html, .htm, .pdf, .docx, .txt, .md)", padding=8)
    f_tlm.pack(fill="x", pady=5)
    ttk.Entry(f_tlm, textvariable=tlm_files_var, state="readonly").pack(side="left", fill="x", expand=True, padx=(0, 8))

    # 2. Question input
    f_q = ttk.LabelFrame(main, text="2. Assignment Question (output .docx is auto-named from question keywords)", padding=8)
    f_q.pack(fill="both", expand=True, pady=5)
    q_text = tk.Text(f_q, height=5, wrap="word", font=("Segoe UI", 10))
    q_text.pack(fill="both", expand=True)

    def refresh_auto_output_name(_event=None):
        if not auto_name_var.get():
            return
        q_val = q_text.get("1.0", "end").strip()
        fallback = Path(selected_tlm_paths[0]).stem if selected_tlm_paths else "Long_Answer_Output"
        fname = build_keyword_filename(q_val, fallback_title=fallback)
        out_dir = Path(output_dir_var.get() or Path.cwd())
        output_var.set(str(out_dir / fname))

    q_text.bind("<KeyRelease>", refresh_auto_output_name)

    def pick_tlm():
        paths = filedialog.askopenfilenames(
            title="Select TLM File(s)",
            filetypes=[
                ("All Supported TLM", "*.zip *.html *.htm *.pdf *.docx *.txt *.md"),
                ("ZIP Archives (HTML TLM)", "*.zip"),
                ("HTML Documents", "*.html *.htm"),
                ("PDF / Word / Text", "*.pdf *.docx *.txt *.md"),
                ("All Files", "*.*"),
            ],
        )
        if paths:
            selected_tlm_paths.clear()
            selected_tlm_paths.extend(paths)
            tlm_files_var.set("; ".join(Path(p).name for p in paths))
            first = Path(paths[0])
            output_dir_var.set(str(first.parent))
            refresh_auto_output_name()

    ttk.Button(f_tlm, text="Browse TLM...", command=pick_tlm).pack(side="right")

    # 3. Optional reference template
    f_tpl = ttk.LabelFrame(main, text="3. Optional: Reference Word Template (.docx) to Clone Exact Formatting", padding=8)
    f_tpl.pack(fill="x", pady=5)
    ttk.Entry(f_tpl, textvariable=template_var).pack(side="left", fill="x", expand=True, padx=(0, 8))

    def pick_template():
        path = filedialog.askopenfilename(
            title="Select Reference .docx Template",
            filetypes=[("Word Documents", "*.docx")],
        )
        if path:
            template_var.set(path)

    ttk.Button(f_tpl, text="Browse Template...", command=pick_template).pack(side="right")

    # Options row
    f_opts = ttk.Frame(main)
    f_opts.pack(fill="x", pady=6)

    ttk.Label(f_opts, text="Color Theme:").pack(side="left", padx=(0, 6))
    ttk.Combobox(
        f_opts,
        textvariable=preset_var,
        values=["classic_academic", "executive_navy"],
        state="readonly",
        width=20,
    ).pack(side="left", padx=(0, 18))

    ttk.Label(f_opts, text="Answer Depth:").pack(side="left", padx=(0, 6))
    ttk.Combobox(
        f_opts,
        textvariable=depth_var,
        values=["standard", "comprehensive", "exhaustive"],
        state="readonly",
        width=16,
    ).pack(side="left", padx=(0, 18))

    ttk.Checkbutton(
        f_opts,
        text="Auto-name .docx from Question Keywords",
        variable=auto_name_var,
        command=refresh_auto_output_name,
    ).pack(side="left")

    # 4. Output path
    f_out = ttk.LabelFrame(main, text="4. Output Word Document (.docx)", padding=8)
    f_out.pack(fill="x", pady=5)
    ttk.Entry(f_out, textvariable=output_var).pack(side="left", fill="x", expand=True, padx=(0, 8))

    def pick_output_folder():
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            output_dir_var.set(folder)
            if auto_name_var.get():
                refresh_auto_output_name()
            else:
                cur_name = Path(output_var.get()).name or "Long_Answer_Output.docx"
                output_var.set(str(Path(folder) / cur_name))

    def pick_output_file():
        path = filedialog.asksaveasfilename(
            title="Save Output Word Document",
            initialdir=output_dir_var.get(),
            initialfile=Path(output_var.get()).name,
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
        )
        if path:
            auto_name_var.set(False)
            output_dir_var.set(str(Path(path).parent))
            output_var.set(path)

    ttk.Button(f_out, text="Save As...", command=pick_output_file).pack(side="right")
    ttk.Button(f_out, text="Folder...", command=pick_output_folder).pack(side="right", padx=(0, 6))

    def on_generate():
        if not selected_tlm_paths:
            messagebox.showwarning("Missing TLM", "Please upload at least one TLM file first.")
            return

        q_val = q_text.get("1.0", "end").strip()
        if auto_name_var.get():
            refresh_auto_output_name()
        out_target = output_dir_var.get() if auto_name_var.get() else output_var.get().strip()

        try:
            status_var.set("Processing TLM and building formatted Word document...")
            root.update_idletasks()
            tpl = template_var.get().strip() or None
            saved, ans, report = run_pipeline(
                tlm_paths=selected_tlm_paths,
                question=q_val,
                output_path=out_target,
                preset=preset_var.get(),
                template_docx=tpl,
                depth=depth_var.get(),
            )
            output_var.set(str(saved))
            status_var.set(
                f"Done! Saved {saved.name} | {ans.total_words} words | {len(ans.sections)} sections | Style: {report['source']}"
            )
            messagebox.showinfo(
                "Document Generated",
                f"Successfully created:\n{saved}\n\n"
                f"File Name: {saved.name}\n"
                f"Sections: {len(ans.sections)}\n"
                f"Word Count: ~{ans.total_words} words\n"
                f"Style Used: {report['source']} ({report['font']}, H1 {report['h1']})",
            )
        except Exception as exc:
            status_var.set(f"Error: {exc}")
            messagebox.showerror("Generation Failed", str(exc))

    btn_frame = ttk.Frame(main)
    btn_frame.pack(fill="x", pady=(10, 6))
    ttk.Button(btn_frame, text="Generate Formatted Word Document (.docx)", command=on_generate).pack(side="left")

    ttk.Label(main, textvariable=status_var, foreground="#1B365D", wraplength=720).pack(anchor="w", pady=(6, 0))

    root.mainloop()


def parse_cli_args(argv: Sequence[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Offline TLM (ZIP/HTML/PDF/DOCX/TXT) + Question -> Keyword-Named Formatted Word (.docx) Generator"
    )
    parser.add_argument(
        "--tlm",
        nargs="+",
        help="Path(s) to TLM file(s) (.zip, .html, .htm, .pdf, .docx, .txt, .md). Omit to launch GUI.",
    )
    parser.add_argument(
        "--question",
        "-q",
        default="",
        help="Assignment question to answer (output .docx is auto-named using question keywords).",
    )
    parser.add_argument(
        "--output",
        "-o",
        default=None,
        help="Optional output directory or explicit .docx file path. Omit to auto-name from question keywords in the TLM's folder.",
    )
    parser.add_argument(
        "--preset",
        choices=list(STYLE_PRESETS.keys()),
        default="classic_academic",
        help="Built-in formatting preset matching chat styles (default: classic_academic).",
    )
    parser.add_argument(
        "--template",
        default=None,
        help="Optional reference .docx file to inspect and clone margins, fonts, and colors from.",
    )
    parser.add_argument(
        "--depth",
        choices=["standard", "comprehensive", "exhaustive"],
        default="comprehensive",
        help="Answer depth / section coverage (default: comprehensive).",
    )
    return parser.parse_args(argv)


def main(argv: Optional[Sequence[str]] = None) -> None:
    args = parse_cli_args(sys.argv[1:] if argv is None else argv)
    if not args.tlm:
        launch_gui()
        return

    saved, ans, report = run_pipeline(
        tlm_paths=args.tlm,
        question=args.question,
        output_path=args.output,
        preset=args.preset,
        template_docx=args.template,
        depth=args.depth,
    )
    print(f"[OK] Generated Word Document : {saved}")
    print(f"     File Name              : {saved.name}")
    print(f"     Title                  : {ans.title}")
    print(f"     Sections               : {len(ans.sections)}")
    print(f"     Estimated Word Count   : {ans.total_words}")
    print(f"     Formatting Applied     : {report}")


if __name__ == "__main__":
    main()
