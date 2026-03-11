#!/usr/bin/env python3
"""
pdf_row_grouper.py — General-Purpose PDF Table Row Consolidator
================================================================
Works on ANY invoice or tabular PDF. Automatically:

  1. Detects the main data table (column headers, column roles, widths)
  2. Identifies which column holds variant product codes or grouping keys
  3. Groups rows that share the same design/product key
  4. Sums quantities and amounts; weighted-averages unit prices
  5. Rebuilds the consolidated product code in [PXXYY{key}] form
  6. Recreates the output PDF using the EXACT fonts, colours, column
     widths and page geometry extracted from the original document
  7. Properly renders the ₹ rupee symbol (and other Unicode currency glyphs)

Usage
─────
  python pdf_row_grouper.py  INPUT.pdf  OUTPUT.pdf  [options]

Options
───────
  --group-col  N     0-based column index to group by (auto-detected)
  --qty-col    N     0-based quantity column index   (auto-detected)
  --price-col  N     0-based unit-price column index (auto-detected)
  --amount-col N     0-based amount column index     (auto-detected)
  --pattern    REGEX One-capture-group regex to extract key from cell
  --no-logo          Skip logo extraction
  --verbose          Debug-level logging

Examples
────────
  # Fully automatic
  python pdf_row_grouper.py invoice.pdf out.pdf

  # Force grouping on column 2, amount on column 5
  python pdf_row_grouper.py report.pdf out.pdf --group-col 2 --amount-col 5

  # Custom key pattern: extract 6-digit number anywhere in the cell
  python pdf_row_grouper.py doc.pdf out.pdf --pattern '(\\d{6})'
"""

from __future__ import annotations
import argparse, logging, os, re, sys
from collections import Counter, OrderedDict
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import pdfplumber
from pypdf import PdfReader

from reportlab.lib import colors as RC
from reportlab.lib.enums import TA_LEFT, TA_RIGHT
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch, mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas as RLCanvas
from reportlab.platypus import (
    BaseDocTemplate, Frame, HRFlowable, Image as RLImage,
    KeepTogether, NextPageTemplate, PageTemplate,
    Paragraph, Spacer, Table, TableStyle,
)

try:
    from PIL import Image as PILImage
    _PIL = True
except ImportError:
    _PIL = False

try:
    from fontTools.ttLib import TTFont as FTFont
    _FT = True
except ImportError:
    _FT = False

log = logging.getLogger("pdf_row_grouper")

# ══════════════════════════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════════════════════════

def _cli() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(
        prog="pdf_row_grouper",
        description="Group and consolidate rows in a PDF table by a shared key.",
    )
    ap.add_argument("input",  help="Source PDF file")
    ap.add_argument("output", help="Output PDF file")
    ap.add_argument("--group-col",  type=int, default=None, metavar="N")
    ap.add_argument("--qty-col",    type=int, default=None, metavar="N")
    ap.add_argument("--price-col",  type=int, default=None, metavar="N")
    ap.add_argument("--amount-col", type=int, default=None, metavar="N")
    ap.add_argument("--pattern",    default=None, metavar="REGEX")
    ap.add_argument("--no-logo",    action="store_true")
    ap.add_argument("--verbose",    action="store_true")
    return ap


# ══════════════════════════════════════════════════════════════════════════════
# DATA CLASSES
# ══════════════════════════════════════════════════════════════════════════════

@dataclass
class DesignSpec:
    """Everything extracted from the original PDF's visual design."""
    # Page
    page_w: float = 595.0
    page_h: float = 842.0
    # Margins (derived from table bbox)
    margin_l: float = 28.0
    margin_r: float = 28.0
    margin_t: float = 28.0
    margin_b: float = 28.0
    # Column widths in points, ordered left→right
    col_widths: List[float] = field(default_factory=list)
    # Colours (hex)
    c_text:    str = "#111827"
    c_accent:  str = "#2563EB"
    c_label:   str = "#991B1B"
    c_alt_row: str = "#F3F4F6"
    c_border:  str = "#9CA3AF"
    # Font sizes (pt)
    fs_title:  float = 18.0
    fs_body:   float =  9.5
    fs_small:  float =  7.8
    # Logo
    logo_path:      Optional[str] = None
    qr_path:        Optional[str] = None   # QR code image
    signature_path: Optional[str] = None  # Authorized signatory image
    # Exact header elements extracted from original PDF
    header_elements: List = field(default_factory=list)   # List[HeaderElement]
    # Y position (ReportLab coords) where the table starts — story begins here
    table_start_y: float = 400.0
    # Y position for the table on continuation pages (top of col header row)
    cont_table_start_y: float = 636.0
    # Bottom margin (distance from bottom of page to footer line)
    bottom_margin: float = 66.0
    # Running header text (seller block, printed top-right on every page)
    running_header: List[str] = field(default_factory=list)
    # Footer
    footer_line:    str   = ""   # phone/email/website text
    footer_line2:   str   = ""   # second footer line (url)
    footer_y:       float = 71.8 # RL baseline y of first footer line
    footer_y2:      float = 55.8 # RL baseline y of second footer line
    footer_divider_y: float = 84.0  # RL y of the horizontal divider line


@dataclass
class HeaderElement:
    """One text element from the original PDF header, stored at exact canvas coords."""
    x:         float   # ReportLab x (same as PDF x0)
    y:         float   # ReportLab y (= page_height - pdfplumber_bottom)
    text:      str
    size:      float   # font size in pts
    bold:      bool = False
    repeating: bool = False  # True = appears on every page (seller block only)


@dataclass
class ColSchema:
    """Detected roles for each column."""
    n:          int = 0
    group_col:  int = 0
    qty_col:    Optional[int] = None
    price_col:  Optional[int] = None
    amount_col: Optional[int] = None
    col_widths: List[float] = field(default_factory=list)
    headers:    List[str]   = field(default_factory=list)   # header cell labels


@dataclass
class Row:
    cells:       List[str]
    group_key:   Optional[str] = None   # None → pass-through unchanged
    qty:         float = 0.0
    unit_price:  float = 0.0
    amount:      float = 0.0


@dataclass
class Document:
    spec:             DesignSpec
    schema:           ColSchema
    col_headers:      List[str]            # the header row labels
    rows:             List[Row]            # all data rows
    totals:           Dict[str, str]       # {"Total": "₹ 48,290.00", ...}
    meta:             Dict[str, str]       # {"invoice_number": ..., "date": ..., ...}
    buyer_block:      List[str]            # buyer address lines
    terms_text:       str
    payment_details:  List[str]            # payment section lines (bank info etc.)
    legal_notice:     str                  # SEZ/export compliance text beside totals
    secondary_tables: List[Tuple[List[str], List[List[str]]]]  # (header, rows)
    sec_col_widths:   List[List[float]] = field(default_factory=list)
    raw_full_text:    str = ""


# ══════════════════════════════════════════════════════════════════════════════
# FONT REGISTRY
# ══════════════════════════════════════════════════════════════════════════════

_FALLBACK_FONTS = [   # (regular, bold, family-name) — all support ₹ U+20B9
    ("/usr/share/fonts/truetype/freefont/FreeSans.ttf",
     "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",    "FreeSans"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",   "DejaVuSans"),
    ("/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf",
     "/usr/share/fonts/truetype/crosextra/Carlito-Bold.ttf",   "Carlito"),
]


class Fonts:
    reg:  str = "Helvetica"
    bold: str = "Helvetica-Bold"

    # ── helpers ────────────────────────────────────────────────────────────────
    @staticmethod
    def _try_reg(name: str, path: str) -> bool:
        if not os.path.exists(path):
            return False
        try:
            pdfmetrics.registerFont(TTFont(name, path))
            return True
        except Exception as e:
            log.debug("Font reg failed %s: %s", name, e)
            return False

    @staticmethod
    def _has_rupee(path: str) -> bool:
        if not _FT or not os.path.exists(path):
            return False
        try:
            return 0x20B9 in (FTFont(path).getBestCmap() or {})
        except Exception:
            return False

    # ── embedded font extraction ───────────────────────────────────────────────
    def _extract_pdf_fonts(self, pdf_path: str) -> Optional[Tuple[str, str]]:
        """Pull embedded TTF subsets from the PDF and patch missing tables."""
        if not _FT:
            return None
        reader = PdfReader(pdf_path)
        found: Dict[str, str] = {}          # base_name → /tmp fixed path

        for page in reader.pages[:2]:
            for _, ref in page.get("/Resources", {}).get("/Font", {}).items():
                obj  = ref.get_object()
                base = obj.get("/BaseFont", "").lstrip("/")
                if not base or base in found:
                    continue
                for df_ref in obj.get("/DescendantFonts", []):
                    fdo = df_ref.get_object().get("/FontDescriptor", None)
                    if not fdo:
                        continue
                    fdo = fdo.get_object()
                    for key in ("/FontFile2", "/FontFile", "/FontFile3"):
                        if key not in fdo:
                            continue
                        try:
                            data  = fdo[key].get_object().get_data()
                            raw   = f"/tmp/_emb_{base}_raw.ttf"
                            fixed = f"/tmp/_emb_{base}.ttf"
                            open(raw, "wb").write(data)
                            ft = FTFont(raw)
                            if "cmap" not in ft.reader.keys():
                                os.remove(raw); continue
                            if "post" not in ft.reader.keys():
                                from fontTools.ttLib.tables._p_o_s_t import table__p_o_s_t
                                p3 = table__p_o_s_t()
                                p3.formatType = 3.0; p3.italicAngle = 0
                                p3.underlinePosition = -100; p3.underlineThickness = 50
                                p3.isFixedPitch = 0
                                p3.minMemType42 = p3.maxMemType42 = 0
                                p3.minMemType1  = p3.maxMemType1  = 0
                                ft["post"] = p3
                            ft.save(fixed); os.remove(raw)
                            found[base] = fixed
                        except Exception as ex:
                            log.debug("Embed extract %s: %s", base, ex)
                        break

        reg_n = bold_n = None
        for base, path in found.items():
            n = base.replace("-", "_")
            if self._try_reg(n, path):
                if "bold" in base.lower() and bold_n is None: bold_n = n
                elif "bold" not in base.lower() and reg_n is None: reg_n = n
        return (reg_n, bold_n or reg_n) if reg_n else None

    # ── public entry ───────────────────────────────────────────────────────────
    def setup(self, pdf_path: str) -> None:
        log.info("Setting up fonts …")
        result = self._extract_pdf_fonts(pdf_path)
        if result:
            reg_path = f"/tmp/_emb_{result[0].replace('_', '-')}.ttf"
            if self._has_rupee(reg_path):
                self.reg, self.bold = result
                log.info("Using embedded fonts: %s / %s (₹ supported)", *result)
                return
            log.debug("Embedded font lacks ₹ glyph — trying system fonts")

        for rp, bp, fam in _FALLBACK_FONTS:
            if self._try_reg(fam, rp) and self._try_reg(f"{fam}Bold", bp):
                self.reg  = fam
                self.bold = f"{fam}Bold"
                log.info("Using system font: %s (₹ supported)", fam)
                return
        log.warning("Using built-in Helvetica — ₹ may not render")


FONTS = Fonts()


# ══════════════════════════════════════════════════════════════════════════════
# DESIGN EXTRACTOR
# ══════════════════════════════════════════════════════════════════════════════

def _lum(h: str) -> float:
    h = h.lstrip("#")
    return 0.2126*int(h[:2],16) + 0.7152*int(h[2:4],16) + 0.0722*int(h[4:],16)

def _sat(h: str) -> float:
    h = h.lstrip("#")
    r,g,b = int(h[:2],16)/255, int(h[2:4],16)/255, int(h[4:],16)/255
    mx,mn = max(r,g,b), min(r,g,b)
    return (mx-mn)/mx if mx else 0.0


def extract_design(pdf_path: str, no_logo: bool = False) -> DesignSpec:
    spec   = DesignSpec()
    reader = PdfReader(pdf_path)

    # Page dimensions
    mb = reader.pages[0].mediabox
    spec.page_w = float(mb.width)
    spec.page_h = float(mb.height)

    # ── Colours from raw content streams ──────────────────────────────────────
    freq: Dict[str, int] = {}
    for page in reader.pages[:min(3, len(reader.pages))]:
        try:
            raw = page.get_contents().get_data().decode("latin-1", errors="replace")
            for m in re.finditer(
                    r"([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+(?:scn|SCN|rg|RG)", raw):
                r, g, b = float(m[1]), float(m[2]), float(m[3])
                hx = "#{:02X}{:02X}{:02X}".format(
                    round(r*255), round(g*255), round(b*255))
                freq[hx] = freq.get(hx, 0) + 1
        except Exception:
            pass

    # ── Colors: sample actual char non_stroking_color from pdfplumber ──────────
    # More accurate than content-stream regex (avoids FP rounding differences)
    try:
        with pdfplumber.open(pdf_path) as _cpdf:
            _pg0  = _cpdf.pages[0]
            _tbls = _pg0.find_tables()
            _tbl_top = min((t.bbox[1] for t in _tbls), default=_pg0.height)
            # Sample text color from table body chars
            _body_clrs: Dict[str,int] = {}
            for c in _pg0.chars:
                clr = c.get("non_stroking_color")
                if not clr: continue
                if isinstance(clr,(tuple,list)) and len(clr)==3:
                    hx = "#{:02X}{:02X}{:02X}".format(
                        int(clr[0]*255),int(clr[1]*255),int(clr[2]*255))
                elif isinstance(clr,(int,float)):
                    v=int(clr*255); hx="#{:02X}{:02X}{:02X}".format(v,v,v)
                else: continue
                _body_clrs[hx] = _body_clrs.get(hx,0) + 1
            if _body_clrs:
                spec.c_text   = max(_body_clrs, key=_body_clrs.get)
            # Sample colors by page region
            def _char_color(chars):
                from collections import Counter
                clrs = Counter()
                for c in chars:
                    clr = c.get("non_stroking_color")
                    if not clr: continue
                    if isinstance(clr,(tuple,list)) and len(clr)==3:
                        hx = "#{:02X}{:02X}{:02X}".format(
                            int(clr[0]*255),int(clr[1]*255),int(clr[2]*255))
                    elif isinstance(clr,(int,float)):
                        v=int(clr*255); hx="#{:02X}{:02X}{:02X}".format(v,v,v)
                    else: continue
                    clrs[hx] += 1
                return clrs.most_common(1)[0][0] if clrs else None
            # Title area (large font above table) → accent color
            title_chars = [c for c in _pg0.chars if c.get("size",0) >= spec.fs_title*0.9]
            if title_chars:
                tc = _char_color(title_chars)
                if tc: spec.c_accent = tc
            # Bold/label area (meta labels) → label color
            bold_chars = [c for c in _pg0.chars
                          if "bold" in c.get("fontname","").lower()
                          and c["top"] < _tbl_top]
            if bold_chars:
                bc = _char_color(bold_chars)
                if bc: spec.c_label = bc
    except Exception as _ce:
        log.debug("Char color sampling: %s", _ce)

    if freq:
        # Border and alt-row from stream frequency (these are rect fill colors)
        non_black = [c for c in freq if _lum(c) > 2]
        if non_black:
            spec.c_border = max(non_black, key=lambda c: _lum(c) if _lum(c)<160 else 0)
            mid = sorted([c for c in freq if 12 < _lum(c) < 200], key=_sat, reverse=True)
            if not title_chars and mid:
                spec.c_accent = mid[0]
            if not bold_chars and len(mid) > 1:
                spec.c_label  = mid[1]
            light = [c for c in freq if _lum(c) > 210 and c.upper() != "#FFFFFF"]
            if light:
                spec.c_alt_row = max(light, key=_lum)

    # ── Column widths and margins from table cell geometry ────────────────────
    try:
        with pdfplumber.open(pdf_path) as pdf:
            p  = pdf.pages[0]
            xs: set = set()
            for tobj in p.find_tables():
                for cell in tobj.cells:
                    xs.update([round(cell[0], 1), round(cell[2], 1)])
            xs = sorted(xs)
            if len(xs) >= 2:
                spec.margin_l  = xs[0]
                spec.margin_r  = spec.page_w - xs[-1]
                spec.col_widths = [round(xs[i+1]-xs[i], 2) for i in range(len(xs)-1)]
    except Exception as e:
        log.debug("Layout detection error: %s", e)

    # ── Font sizes (from character metadata frequency) ─────────────────────────
    try:
        with pdfplumber.open(pdf_path) as pdf:
            sf: Dict[float, int] = {}
            for page in pdf.pages[:2]:
                for c in page.chars:
                    s = round(float(c.get("size", 0)), 1)
                    if s > 0:
                        sf[s] = sf.get(s, 0) + 1
            if sf:
                body    = max(sf, key=sf.get)          # most frequent = body
                largest = max(sf)                      # biggest = title
                sizes   = sorted(sf)
                # small = smallest size that is genuinely smaller than body
                cands   = [s for s in sizes if s < body * 0.95]
                spec.fs_title = largest
                spec.fs_body  = body
                spec.fs_small = max(cands) if cands else round(body * 0.82, 1)
    except Exception:
        pass

    # ── Running header (seller address block, top-right of page 0) ────────────
    try:
        with pdfplumber.open(pdf_path) as pdf:
            p   = pdf.pages[0]
            tbls = p.find_tables()
            tbl_top = min((t.bbox[1] for t in tbls), default=p.height)
            # Words in the right 45% of the page, above the table
            mid_x = p.width * 0.55
            above = [w for w in p.extract_words()
                     if w["x0"] >= mid_x and w["bottom"] < tbl_top]
            # Group by y-line
            lines: Dict[int, List[str]] = {}
            for w in above:
                key = round(w["top"] / 5) * 5
                lines.setdefault(key, []).append(w["text"])
            spec.running_header = [" ".join(v) for _, v in sorted(lines.items())]
    except Exception as e:
        log.debug("Running header: %s", e)

    # ── Footer lines (exact positions extracted from continuation page) ────────
    try:
        with pdfplumber.open(pdf_path) as pdf:
            # Use page 1 (continuation) — most representative footer
            src_page = pdf.pages[1] if len(pdf.pages) > 1 else pdf.pages[0]
            PH_f = src_page.height
            # Threshold: 87% catches both footer lines (y_pdf=710 & 726)
            foot_chars = [c for c in src_page.chars
                          if c["top"] > PH_f * 0.87]
            if foot_chars:
                from collections import defaultdict as _dd
                _lm: dict = _dd(list)
                for c in foot_chars:
                    _lm[round(c["top"] / 2) * 2].append(c)
                sorted_ys = sorted(_lm)
                # Line 1 = phone/email
                _cs1 = sorted(_lm[sorted_ys[0]], key=lambda c: c["x0"])
                _text1 = "".join(c["text"] for c in _cs1).strip()
                # Strip embedded page number from extracted text (e.g. "...Page 2 / 19")
                _text1 = re.sub(r"\s*Page\s+\d+\s*/\s*\d+\s*$", "", _text1).strip()
                _size1 = _cs1[0].get("size", spec.fs_small)
                _bot1  = max(c.get("bottom", c["top"] + _size1) for c in _cs1)
                spec.footer_line  = _text1
                spec.footer_y     = PH_f - _bot1           # RL baseline
                spec.footer_divider_y = spec.footer_y + _size1 + 4  # just above

                if len(sorted_ys) >= 2:
                    _cs2 = sorted(_lm[sorted_ys[1]], key=lambda c: c["x0"])
                    _text2 = "".join(c["text"] for c in _cs2).strip()
                    _text2 = re.sub(r"\s*Page\s+\d+\s*/\s*\d+\s*$", "", _text2).strip()
                    _size2 = _cs2[0].get("size", spec.fs_small)
                    _bot2  = max(c.get("bottom", c["top"] + _size2) for c in _cs2)
                    spec.footer_line2 = _text2
                    spec.footer_y2    = PH_f - _bot2
    except Exception as _fe:
        log.debug("Footer extraction: %s", _fe)

    # ── Logo ──────────────────────────────────────────────────────────────────
    if not no_logo:
        spec.logo_path = _extract_logo(pdf_path)

    # Extract exact positions of every element above the table
    extract_header_elements(pdf_path, spec)

    # Extract QR code and signature images from the payment page
    _extract_payment_images(pdf_path, spec)

    log.info("Design: page=%.0fx%.0f  body=%.1fpt  "
             "text=%s accent=%s alt=%s border=%s",
             spec.page_w, spec.page_h, spec.fs_body,
             spec.c_text, spec.c_accent, spec.c_alt_row, spec.c_border)
    log.info("Columns (pts): %s", [round(w,1) for w in spec.col_widths])
    return spec


def _chars_to_lines(chars: list, page_h: float) -> List[HeaderElement]:
    """Convert a flat list of pdfplumber chars to HeaderElement list (grouped by y-line)."""
    from collections import defaultdict
    line_map: Dict[int, list] = defaultdict(list)
    for c in chars:
        line_map[round(c["top"] / 2) * 2].append(c)

    elements = []
    for y_key in sorted(line_map):
        line_chars = sorted(line_map[y_key], key=lambda c: c["x0"])
        text = ""
        prev_x1 = None
        for c in line_chars:
            if prev_x1 is not None and c["x0"] - prev_x1 > 1.5:
                text += " "
            text += c["text"]
            prev_x1 = c.get("x1", c["x0"] + c.get("size", 10) * 0.5)
        text = text.strip()
        if not text:
            continue
        size     = round(float(line_chars[0].get("size", 9.5)), 1)
        fontname = line_chars[0].get("fontname", "")
        bold     = "bold" in fontname.lower()
        x0       = line_chars[0]["x0"]
        y_bot    = max(c.get("bottom", c["top"] + size) for c in line_chars)
        rl_y     = page_h - y_bot
        elements.append(HeaderElement(x=x0, y=rl_y, text=text,
                                      size=size, bold=bold))
    return elements


def extract_header_elements(pdf_path: str, spec: DesignSpec) -> None:
    """
    Read every header element from the original PDF.
    Marks each element as repeating=True (appears on every page, i.e. seller
    block) or repeating=False (first page only: buyer address, title, dates).

    Strategy:
    - Extract lines above the product table on page 0 (all header content).
    - Extract lines from the TOP of page 1 that appear BEFORE any product data.
      These are the elements that repeat on every continuation page.
    - Any page-0 line whose text matches a page-1 line is marked repeating=True.
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            PH = spec.page_h
            page0 = pdf.pages[0]

            # ── Page 0: all elements above the product table ──────────────────
            tbls     = page0.find_tables()
            tbl_top0 = min((t.bbox[1] for t in tbls), default=PH * 0.45)
            spec.table_start_y = PH - tbl_top0

            # Continuation pages: find table column header top on page 1
            if len(pdf.pages) > 1:
                _p1 = pdf.pages[1]
                _hdr_chars = [c for c in _p1.chars if c["top"] > 130 and c["top"] < 170]
                if _hdr_chars:
                    _hdr_top = min(c["top"] for c in _hdr_chars)
                    spec.cont_table_start_y = PH - _hdr_top
                else:
                    # Fallback: seller block ends around y_pdf=132, add small gap
                    spec.cont_table_start_y = PH - 156
            else:
                spec.cont_table_start_y = spec.table_start_y

            chars0   = [c for c in page0.chars if c["top"] < tbl_top0 - 2]
            elements = _chars_to_lines(chars0, PH)

            # ── Page 1: find the seller block that repeats ────────────────────
            # On continuation pages the seller lines come first, then the table
            # column headers. We grab lines from the top of the page until we
            # hit something that looks like table content (bracket code or HSN).
            repeating_texts: set = set()
            if len(pdf.pages) > 1:
                page1 = pdf.pages[1]
                from collections import defaultdict
                lm: Dict[int, list] = defaultdict(list)
                for c in page1.chars:
                    lm[round(c["top"] / 2) * 2].append(c)
                for y_key in sorted(lm):
                    line_chars = sorted(lm[y_key], key=lambda c: c["x0"])
                    text = "".join(c["text"] for c in line_chars).strip()
                    # Stop at table header or first product line
                    if re.search(r"DESCRIPTION|HSN|\[", text):
                        break
                    if text:
                        repeating_texts.add(text)

            # Mark elements
            for el in elements:
                # Match against continuation-page texts (strip spaces for comparison)
                el_stripped = el.text.replace(" ", "")
                el.repeating = any(
                    rt.replace(" ", "") == el_stripped
                    for rt in repeating_texts
                )

            spec.header_elements = elements
            # bottom_margin: frame must stop above the footer divider line
            # footer_divider_y is set during extract_design footer extraction;
            # here we approximate it from the first footer line on page 1.
            if len(pdf.pages) > 1:
                _p1 = pdf.pages[1]
                _foot_chars = [c for c in _p1.chars if c["top"] > PH * 0.87]
                if _foot_chars:
                    _foot_top = min(c["top"] for c in _foot_chars)
                    # Frame bottom = a few pts above the top of footer text
                    spec.bottom_margin = PH - _foot_top + 6
                else:
                    spec.bottom_margin = 90.0

            log.info(
                "Header: %d elements total, %d repeating on all pages, "
                "%d first-page only; cont_table_start_y=%.1f bottom_margin=%.1f",
                len(elements),
                sum(1 for e in elements if e.repeating),
                sum(1 for e in elements if not e.repeating),
                spec.cont_table_start_y,
                spec.bottom_margin,
            )
    except Exception as e:
        log.warning("Header element extraction failed: %s", e)


def _extract_payment_images(pdf_path: str, spec: DesignSpec) -> None:
    """
    Extract QR code and authorized-signatory images from the payment page.
    Strategy: scan all pages for images; identify by size:
      - Square image ~60-120px wide = QR code
      - Wide landscape image (~3:1 ratio) below logo height = signature
    Skip the logo itself (already extracted separately).
    """
    QR_OUT  = "/tmp/_grouper_qr.png"
    SIG_OUT = "/tmp/_grouper_sig.png"
    try:
        reader = PdfReader(pdf_path)
        logo_data = None
        if spec.logo_path and os.path.exists(spec.logo_path):
            with open(spec.logo_path, "rb") as f:
                logo_data = f.read()

        for page in reader.pages:
            for img in page.images:
                data = img.data
                if data == logo_data:
                    continue   # skip logo
                # Need PIL to get dimensions
                if not _PIL:
                    break
                try:
                    from io import BytesIO
                    pil_img = PILImage.open(BytesIO(data))
                    w, h = pil_img.size
                except Exception:
                    continue
                ratio = w / max(h, 1)
                # QR: roughly square, between 50–200px on each side
                if 0.8 <= ratio <= 1.25 and 40 <= w <= 300 and spec.qr_path is None:
                    pil_img.save(QR_OUT)
                    spec.qr_path = QR_OUT
                    log.info("QR code extracted (%dx%d)", w, h)
                # Signature: landscape rectangle, not too tall, and not a thin line
                elif ratio > 2.0 and ratio < 10.0 and 100 <= w <= 1200 and 20 <= h <= 500 and spec.signature_path is None:
                    pil_img.save(SIG_OUT)
                    spec.signature_path = SIG_OUT
                    log.info("Signature image extracted (%dx%d)", w, h)
                if spec.qr_path and spec.signature_path:
                    return
    except Exception as e:
        log.debug("Payment image extraction: %s", e)


def _extract_logo(pdf_path: str) -> Optional[str]:
    out = "/tmp/_grouper_logo.png"
    # Method 1 — pypdf image objects
    try:
        reader = PdfReader(pdf_path)
        for img in reader.pages[0].images:
            ext = img.name.rsplit(".", 1)[-1].lower() if "." in img.name else "png"
            tmp = f"/tmp/_logo_raw.{ext}"
            open(tmp, "wb").write(img.data)
            if _PIL:
                PILImage.open(tmp).save(out)
                if tmp != out: os.remove(tmp)
            else:
                os.rename(tmp, out)
            log.info("Logo extracted (pypdf)")
            return out
    except Exception as e:
        log.debug("Logo pypdf: %s", e)
    # Method 2 — pdfplumber crop
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for img in pdf.pages[0].images:
                bbox = (img["x0"], img["top"], img["x1"], img["bottom"])
                pdf.pages[0].within_bbox(bbox).to_image(resolution=150).save(out)
                log.info("Logo extracted (pdfplumber)")
                return out
    except Exception as e:
        log.debug("Logo pdfplumber: %s", e)
    log.debug("Logo not found")
    return None


# ══════════════════════════════════════════════════════════════════════════════
# TABLE DETECTOR  — finds the main repeating data table across all pages
# ══════════════════════════════════════════════════════════════════════════════

# Header-row keywords: if ≥2 cells in a row match these, it's a header
_HEADER_KW = re.compile(
    r"^(description|item|product|qty|quantity|unit|price|amount|"
    r"total|tax|hsn|sac|code|rate|value|particulars|goods|narration)$",
    re.I)


def _is_header_row(cells: List[str]) -> bool:
    """True if the row looks like a column-header row."""
    nonempty = [c.strip() for c in cells if c and c.strip()]
    if len(nonempty) < 2:
        return False
    hits = sum(1 for c in nonempty
               if _HEADER_KW.search(re.sub(r"[^A-Za-z]", " ", c).strip()))
    # Also accept if all cells are short text with no currency/digits
    all_text = all(not re.search(r"\d{4,}|[₹$€£¥]", c) for c in nonempty)
    return hits >= 2 or (all_text and len(nonempty) >= 3 and max(len(c) for c in nonempty) < 30)


def _clean_cell(c: Optional[str]) -> str:
    if not c:
        return ""
    return c.replace("\n", " ").replace("  ", " ").strip()


def detect_table(pdf_path: str) -> Tuple[
        Optional[List[str]], List[List[str]],
        List[Tuple[List[str], List[List[str]]]]]:
    """
    Returns (main_header, main_data_rows, secondary_tables).
    secondary_tables is a list of (header, rows) for tables like HSN Summary
    that appear after the main product table ends.

    Handles:
      • Tables spanning multiple pages
      • Repeated seller/column header rows on each continuation page
      • Different tables on later pages (HSN Summary etc.)
    """
    all_rows_by_ncols: Dict[int, List[List[str]]] = {}

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            for tbl in page.extract_tables():
                if not tbl:
                    continue
                for row in tbl:
                    if not row:
                        continue
                    ncols = len(row)
                    all_rows_by_ncols.setdefault(ncols, []).append(
                        [_clean_cell(c) for c in row])

    if not all_rows_by_ncols:
        return None, [], []

    # The dominant column count = main table
    ncols = max(all_rows_by_ncols, key=lambda n: len(all_rows_by_ncols[n]))
    rows  = all_rows_by_ncols[ncols]
    log.info("Main table: %d columns, %d raw rows found", ncols, len(rows))

    main_header: Optional[List[str]]   = None
    main_data:   List[List[str]]       = []
    secondary:   List[Tuple[List[str], List[List[str]]]] = []

    # Current secondary table being collected
    cur_sec_hdr:  Optional[List[str]] = None
    cur_sec_data: List[List[str]]     = []
    in_secondary = False

    for row in rows:
        if not any(c for c in row if c.strip()):
            continue   # skip blank rows

        if main_header is None:
            if _is_header_row(row):
                main_header = row
                log.info("Main header: %s", main_header)
            continue

        # If we see a NEW distinct header row after main header is set,
        # it starts a secondary table (e.g. HSN Summary)
        if _is_header_row(row) and row != main_header:
            if in_secondary and cur_sec_hdr is not None:
                # Close previous secondary table
                secondary.append((cur_sec_hdr, cur_sec_data))
            cur_sec_hdr  = row
            cur_sec_data = []
            in_secondary = True
            log.info("Secondary table header: %s", row)
            continue

        # Skip re-printed main header rows
        if row == main_header:
            continue

        if in_secondary:
            cur_sec_data.append(row)
        else:
            main_data.append(row)

    # Close any open secondary table
    if in_secondary and cur_sec_hdr is not None and cur_sec_data:
        secondary.append((cur_sec_hdr, cur_sec_data))

    # Extract per-table column widths from actual PDF geometry
    sec_col_widths: List[List[float]] = []
    try:
        with pdfplumber.open(pdf_path) as _pdf:
            for page in _pdf.pages:
                tbls = page.find_tables()
                for tobj in tbls:
                    # Check if this table's header matches any secondary header
                    rows = page.extract_tables()
                    for tbl in rows:
                        if not tbl: continue
                        first_row = [_clean_cell(c) for c in tbl[0]]
                        for sec_hdr, _ in secondary:
                            if first_row == sec_hdr:
                                xs = sorted(set(
                                    round(cell[0],1) for cell in tobj.cells
                                ) | set(
                                    round(cell[2],1) for cell in tobj.cells
                                ))
                                if len(xs) >= 2:
                                    ws = [round(xs[i+1]-xs[i],2) for i in range(len(xs)-1)]
                                    if len(ws) == len(sec_hdr):
                                        sec_col_widths.append(ws)
                                        break
    except Exception as _e:
        log.debug("Secondary col widths: %s", _e)

    log.info("Main data: %d rows; secondary tables: %d", len(main_data), len(secondary))
    return main_header, main_data, secondary, sec_col_widths


# ══════════════════════════════════════════════════════════════════════════════
# COLUMN ANALYZER  — assigns column roles from header text + data patterns
# ══════════════════════════════════════════════════════════════════════════════

_COL_KEYWORDS: Dict[str, set] = {
    "description": {"description","desc","item","product","name","particular",
                    "particulars","details","narration","goods","service"},
    "quantity":    {"quantity","qty","units","nos","count","pcs","pieces","number"},
    "unit_price":  {"unit","price","rate","mrp","cost","unitprice","unit price",
                    "unit rate","unit cost","per unit"},
    "amount":      {"amount","total","subtotal","sub-total","value","net",
                    "line total","linetotal","sum","gross"},
    "tax":         {"tax","gst","vat","cess","igst","sgst","cgst","taxes","duty"},
    "code":        {"hsn","sac","hsn/sac","sku","code","item code","product code",
                    "article","part no","part number"},
}

_AMOUNT_PAT = re.compile(r"[₹$€£¥]\s*[\d,]+|[\d,]+\.\d{2}\s*$")
# Qty must have explicit unit suffix OR a decimal point (excludes bare long integers like HSN codes)
_QTY_PAT    = re.compile(r"^\d+\.\d*\s*(units?|pcs?|nos?|qty)?$|^\d+\.?\d*\s+(units?|pcs?|nos?|qty)", re.I)
_BRACKET_PAT= re.compile(r"\[[A-Z0-9]+\]")
_PURE_NUM     = re.compile(r"^[\d,]+\.?\d*$")
_PURE_DECIMAL = re.compile(r"^[\d,]+\.\d+$")   # has decimal point
_LONG_INT     = re.compile(r"^\d{5,}$")           # long integer → likely HSN/code


def _header_scores(label: str) -> Dict[str, float]:
    """Score one header cell against each role."""
    t = label.lower().strip()
    t = re.sub(r"[^a-z /]", " ", t).strip()
    scores: Dict[str, float] = {}
    for role, kws in _COL_KEYWORDS.items():
        if t in kws:
            scores[role] = 1.0
        else:
            for kw in kws:
                if kw in t or t in kw:
                    scores[role] = max(scores.get(role, 0.0), 0.65)
    return scores


def _data_scores(col_vals: List[str]) -> Dict[str, float]:
    """Score a column from its data-cell content patterns."""
    vals   = [v for v in col_vals if v.strip()]
    n      = len(vals) or 1
    scores: Dict[str, float] = {}

    # Amount: has currency symbol
    amt_h  = sum(1 for v in vals if _AMOUNT_PAT.search(v))
    # Quantity: has explicit unit label OR is a small number (< 10 000)
    def _is_qty(v):
        v = v.strip()
        if _QTY_PAT.match(v): return True          # e.g. "1.00 Units", "5 pcs"
        # Plain decimal that is small enough to be a quantity
        m = _PURE_DECIMAL.match(v)
        if m:
            try: return float(m.group(0).replace(",","")) < 10_000
            except: pass
        return False
    qty_h  = sum(1 for v in vals if _is_qty(v))
    # HSN/code: pure long integer (≥5 digits) with no decimal
    code_h = sum(1 for v in vals if _LONG_INT.match(v.strip()))
    # Bracket codes → description
    brk_h  = sum(1 for v in vals if _BRACKET_PAT.search(v))
    # Price: decimal number like "240.00" — not long integer, not currency
    def _is_price(v):
        v = v.strip()
        if _AMOUNT_PAT.search(v): return False      # has currency → amount
        if _LONG_INT.match(v): return False         # HSN code
        m = _PURE_DECIMAL.match(v)
        if m:
            try: f = float(m.group(0).replace(",",""))
            except: return False
            return 0.01 < f < 1_000_000             # reasonable price range
        return False
    price_h = sum(1 for v in vals if _is_price(v))

    avg_ln = sum(len(v) for v in vals) / n

    if amt_h/n   > 0.4: scores["amount"]      = amt_h/n
    if qty_h/n   > 0.3: scores["quantity"]    = qty_h/n
    if code_h/n  > 0.5: scores["code"]        = code_h/n
    if brk_h/n   > 0.2: scores["description"] = max(scores.get("description",0), brk_h/n)
    if avg_ln    > 20:  scores["description"] = max(scores.get("description",0), 0.4)
    if price_h/n > 0.4: scores["unit_price"]  = max(scores.get("unit_price",0), price_h/n)
    return scores


def analyze_columns(
    headers:   List[str],
    data_rows: List[List[str]],
    overrides: Dict[str, Optional[int]],
) -> ColSchema:
    n = len(headers)
    # Merge header + data scores for each column; keep header scores separately
    # so we can tiebreak in favour of explicit column-label matches.
    hdr_scores: List[Dict[str, float]] = []
    scores:     List[Dict[str, float]] = []
    for ci, hdr in enumerate(headers):
        hs = _header_scores(hdr)
        hdr_scores.append(hs)
        s  = dict(hs)    # start with header scores
        col_vals = [row[ci] if ci < len(row) else "" for row in data_rows[:40]]
        for role, sc in _data_scores(col_vals).items():
            s[role] = max(s.get(role, 0.0), sc)
        scores.append(s)

    def _best(role: str, exclude: set) -> Optional[int]:
        # Separate header scores and combined scores for tiebreaking.
        # Among equally-scored columns, prefer the one whose header explicitly
        # labels it for this role (header_score == 1.0).
        bests, besti = 0.0, None
        for ci, s in enumerate(scores):
            if ci in exclude:
                continue
            combined = s.get(role, 0.0)
            hdr_sc   = hdr_scores[ci].get(role, 0.0)
            if combined > bests or (combined == bests and hdr_sc > (hdr_scores[besti].get(role,0) if besti is not None else 0)):
                bests, besti = combined, ci
        return besti if bests > 0.1 else None

    schema = ColSchema(n=n, headers=headers)
    used:  set = set()

    def _assign(attr: str, role: str, override: Optional[int]) -> None:
        if override is not None:
            setattr(schema, attr, override); used.add(override)
        else:
            v = _best(role, used)
            setattr(schema, attr, v)
            if v is not None: used.add(v)

    _assign("group_col",  "description", overrides.get("group"))
    _assign("qty_col",    "quantity",    overrides.get("qty"))
    _assign("amount_col", "amount",      overrides.get("amount"))
    _assign("price_col",  "unit_price",  overrides.get("price"))

    if schema.group_col is None:
        schema.group_col = 0   # hard fallback

    log.info("Column roles — group=%d qty=%s price=%s amount=%s",
             schema.group_col, schema.qty_col, schema.price_col, schema.amount_col)
    return schema


# ══════════════════════════════════════════════════════════════════════════════
# KEY EXTRACTOR  — finds the grouping key inside a cell
# ══════════════════════════════════════════════════════════════════════════════

# e.g. P22RD134  → prefix=P  size=22  colour=RD  design=134
_STRUCT_CODE = re.compile(r"^([A-Z]+)(\d+)([A-Z]+)(\d+)$")
_ANY_BRACKET = re.compile(r"\[([A-Z0-9]+)\]")


def _design_key(inner_code: str) -> Optional[str]:
    """Extract design number from a bracket code like P22RD134 → '134'."""
    m = _STRUCT_CODE.match(inner_code)
    return m.group(4) if m else None


def _consolidated_bracket(first_code: str, key: str) -> str:
    """Build [PXXYY134] from first original code + design key."""
    m = _STRUCT_CODE.match(first_code)
    if m:
        return f"[{m.group(1)}XXYY{m.group(4)}]"
    prefix = re.match(r"^([A-Z]+)", first_code)
    return f"[{prefix.group(1) if prefix else ''}XXYY{key}]"


class KeyExtractor:
    """
    Detects or applies a user-supplied pattern to extract the group key
    from a cell in the grouping column.

    Three modes (auto-selected):
      structured — [P22RD134] → design key "134" (trailing digits after code)
      bracket    — [ANYCODE]  → use full inner text as key
      verbatim   — whole cell value is the key
    """

    def __init__(self, user_pattern: Optional[str] = None):
        self._user_re = re.compile(user_pattern) if user_pattern else None
        self._mode:   str = "verbatim"

    def calibrate(self, sample_cells: List[str]) -> None:
        if self._user_re:
            self._mode = "user"; return
        nonempty = [c for c in sample_cells if c.strip()]
        n = len(nonempty) or 1
        struct_h = sum(1 for c in nonempty if _ANY_BRACKET.search(c) and
                       _STRUCT_CODE.match((_ANY_BRACKET.search(c) or {}).get
                                          if False else
                                          (_ANY_BRACKET.search(c).group(1))))
        brk_h    = sum(1 for c in nonempty if _ANY_BRACKET.search(c))
        # Simpler: just count bracket occurrences
        struct_h = sum(1 for c in nonempty
                       if _ANY_BRACKET.search(c) and
                       _STRUCT_CODE.match(_ANY_BRACKET.search(c).group(1)))
        self._mode = ("structured" if struct_h/n > 0.25
                      else "bracket" if brk_h/n > 0.25
                      else "verbatim")
        log.info("Key extraction mode: %s (struct=%.0f%% bracket=%.0f%%)",
                 self._mode, 100*struct_h/n, 100*brk_h/n)

    def extract(self, cell: str) -> Optional[str]:
        """Return grouping key, or None if the row should pass through."""
        cell = cell.strip()
        if self._user_re:
            m = self._user_re.search(cell)
            return m.group(1) if m else None
        bm = _ANY_BRACKET.search(cell)
        if self._mode == "structured" and bm:
            return _design_key(bm.group(1))
        if self._mode in ("structured", "bracket") and bm:
            return bm.group(1)
        return cell or None

    def inner_code(self, cell: str) -> str:
        m = _ANY_BRACKET.search(cell)
        return m.group(1) if m else ""

    def base_name(self, cell: str) -> str:
        """Strip [CODE] and trailing (Colour, Size) variant info."""
        c = re.sub(r"\[[A-Z0-9]+\]\s*", "", cell).strip()
        c = re.sub(r"\s*\([^)]*,\s*[^)]*\)\s*$", "", c).strip()
        return c


# ══════════════════════════════════════════════════════════════════════════════
# TOTALS EXTRACTOR  — scans last pages for summary lines
# ══════════════════════════════════════════════════════════════════════════════

_TOTAL_LABEL = re.compile(
    r"(untaxed\s+amount|sub[\s-]?total|total\s+amount|grand\s+total|"
    r"total(?:\s+due)?|sgst|cgst|igst|vat|tax\s+amount|balance\s+due|net\s+payable)",
    re.I)
_CURRENCY_AMT = re.compile(r"([\u20b9₹$€£¥])\s*([\d,]+\.?\d*)")


def extract_totals(pdf_path: str) -> Dict[str, str]:
    totals: Dict[str, str] = {}
    with pdfplumber.open(pdf_path) as pdf:
        n = len(pdf.pages)
        for page in pdf.pages[max(0, n-3):]:
            text = page.extract_text() or ""
            for line in text.splitlines():
                lm = _TOTAL_LABEL.search(line)
                am = _CURRENCY_AMT.search(line)
                if lm and am:
                    label = lm.group(0).strip().title()
                    if label not in totals:
                        totals[label] = am.group(1) + " " + am.group(2)
    log.info("Totals found: %s", list(totals.keys()))
    return totals


# ══════════════════════════════════════════════════════════════════════════════
# META EXTRACTOR  — invoice number, dates, buyer block, terms
# ══════════════════════════════════════════════════════════════════════════════

def extract_meta(pdf_path: str, spec: DesignSpec) -> Tuple[Dict[str,str], List[str], str]:
    """
    Returns (meta_dict, buyer_lines, terms_text).

    Layout-agnostic approach:
    - Detect the table top Y on page 0.
    - Seller block = spec.running_header (already extracted as top-right words).
    - Buyer block = all words above the table that are NOT part of the seller
      block AND do not match meta-field keywords (Invoice, Date, Source…).
    - Meta fields are extracted by regex from the full document text.
    """
    with pdfplumber.open(pdf_path) as pdf:
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)
        page0     = pdf.pages[0]
        tbls      = page0.find_tables()
        tbl_top   = min((t.bbox[1] for t in tbls), default=page0.height * 0.4)

        # Approximate bounding box of the seller (running header) block.
        # running_header was built from words in the right 45% of the page, top portion.
        # We use a generous y-cutoff: any word below 130pt is likely NOT the seller.
        seller_y_max  = page0.height * 0.20   # seller is in top ~20% of page
        seller_x_min  = page0.width  * 0.50   # seller is in right ~50% of page

        # Meta field keywords — lines that start with these are labels, not buyer
        _META_KW = re.compile(
            r"^(invoice|customer invoices?|due date|source|place of supply|"
            r"invoice date|invoice no|bill to|ship to|\d{2}[-/])", re.I)

        words = page0.extract_words()
        # Collect words above the table that aren't part of the seller block
        candidate_words = []
        for w in words:
            if w["bottom"] >= tbl_top:
                continue
            is_seller = (w["top"] <= seller_y_max and w["x0"] >= seller_x_min)
            if not is_seller:
                candidate_words.append(w)

        # Group by y-line (±3pt tolerance)
        lines: Dict[int, List[str]] = {}
        for w in candidate_words:
            y = round(w["top"] / 3) * 3
            lines.setdefault(y, []).append(w["text"])
        all_lines = [" ".join(v) for _, v in sorted(lines.items())]

        # Separate buyer lines from meta lines
        buyer_lines = [l for l in all_lines
                       if l.strip() and not _META_KW.match(l.strip())]

    meta: Dict[str, str] = {}
    # Invoice number — try common formats
    m = re.search(r"\b(INV[-/]?[\w-]+)\b", full_text)
    if m: meta["invoice_number"] = m.group(1)
    # Dates
    dates = re.findall(r"\d{2}[-/][A-Za-z]{3}[-/]\d{4}|\d{4}-\d{2}-\d{2}", full_text)
    if dates: meta["invoice_date"] = dates[0]
    if len(dates) > 1: meta["due_date"] = dates[1]
    # Source / PO reference
    m = re.search(r"\bSource\b\s+(SO[-\w]+|PO[-\w]+)", full_text)
    if m: meta["source"] = m.group(1)
    # Place of supply
    m = re.search(r"Place of supply[:\s]+([^\n]+)", full_text)
    if m: meta["place_of_supply"] = m.group(1).strip()
    # Invoice title line
    m = re.search(r"(Customer\s+Invoice[s]?\s+[\w/-]+|Invoice\s+#?\s*[\w/-]+)",
                  full_text, re.I)
    if m: meta["title"] = m.group(0).strip()
    # Total in words
    m = re.search(r"Total amount in words[:\s]+([^\n]+)", full_text)
    if m: meta["total_words"] = m.group(1).strip()

    # Terms
    tm = re.search(r"Terms[^:]*:\s*(.*?)(?:HSN Summary|$)",
                   full_text, re.DOTALL | re.I)
    terms = tm.group(1).strip() if tm else ""

    # Legal/export notice — appears left of the totals block
    # pdfplumber interleaves left/right columns by y-position, so totals lines
    # (containing ₹ amounts) may appear inside the captured text. Filter them out.
    legal_notice = ""
    ln_m = re.search(
        r"(SUPPLY MEANT.*?(?:INTEGRATED TAX|IGST|PAID)\.?)",
        full_text, re.DOTALL | re.I)
    if ln_m:
        notice_lines = [
            ln.strip() for ln in ln_m.group(1).splitlines()
            if ln.strip() and not re.search(r"[₹$€£]\s*[\d,]", ln)
        ]
        legal_notice = " ".join(notice_lines)

    # Payment details block (between Total line and Terms/HSN Summary)
    # Extract: Payment Communication, Total in words, Bank info, UPI, Whatsapp
    payment_lines: List[str] = []
    pm = re.search(
        r"(Payment Communication.*?)(?:Terms|HSN Summary|$)",
        full_text, re.DOTALL | re.I)
    if pm:
        raw_pay = pm.group(1)
        for line in raw_pay.splitlines():
            line = line.strip()
            # Skip lines that are just the seller repeating header
            if not line: continue
            if re.match(r"(Kapada|Manpur|Opp:|P\.O\.|Gaya|INDIA|USA)", line): continue
            payment_lines.append(line)

    return meta, buyer_lines, terms, payment_lines, legal_notice


# ══════════════════════════════════════════════════════════════════════════════
# DOCUMENT PARSER  — orchestrates everything above
# ══════════════════════════════════════════════════════════════════════════════

def _parse_num(s: str) -> float:
    """Extract the first decimal number from a string, ignoring labels like 'Units'."""
    m = re.search(r"[\d,]+\.?\d*", (s or "").replace(",",""))
    if not m: return 0.0
    try: return float(m.group().replace(",",""))
    except: return 0.0


def parse(pdf_path: str, args, spec: DesignSpec) -> Tuple[Document, KeyExtractor]:
    log.info("Parsing document …")

    # 1. Table (and secondary tables like HSN Summary)
    col_headers, raw_data, secondary_tables, sec_col_widths = detect_table(pdf_path)
    if col_headers is None:
        log.error("No table found in PDF"); sys.exit(1)

    # 2. Column roles
    overrides = {
        "group":  args.group_col,
        "qty":    args.qty_col,
        "price":  args.price_col,
        "amount": args.amount_col,
    }
    schema = analyze_columns(col_headers, raw_data, overrides)

    # Assign column widths from design spec
    if len(spec.col_widths) == schema.n:
        schema.col_widths = spec.col_widths
    else:
        usable = spec.page_w - spec.margin_l - spec.margin_r
        schema.col_widths = [usable / schema.n] * schema.n

    # 3. Key extractor calibration
    kx = KeyExtractor(args.pattern)
    sample = [row[schema.group_col] for row in raw_data[:60]
              if len(row) > schema.group_col]
    kx.calibrate(sample)

    # 4. Build Row objects
    rows: List[Row] = []
    for cells in raw_data:
        # Pad/trim to schema width
        cells = (cells + [""] * schema.n)[:schema.n]
        gc  = cells[schema.group_col]

        # Skip stray header/footer rows that crept into the table:
        # These typically have no bracket code AND no numeric amount.
        has_bracket = bool(_ANY_BRACKET.search(gc))
        qty_raw  = cells[schema.qty_col]    if schema.qty_col    is not None else ""
        price_raw= cells[schema.price_col]  if schema.price_col  is not None else ""
        amt_raw  = cells[schema.amount_col] if schema.amount_col is not None else ""
        has_numeric = any(_parse_num(v) > 0 for v in [qty_raw, amt_raw])
        # Row is valid if it has a bracket code OR has a numeric amount
        if not has_bracket and not has_numeric:
            log.debug("Skipping stray row: %s", gc[:60])
            continue

        key   = kx.extract(gc)
        qty   = _parse_num(qty_raw)
        price = _parse_num(price_raw)
        amt   = _parse_num(amt_raw)
        rows.append(Row(cells=cells, group_key=key, qty=qty,
                        unit_price=price, amount=amt))

    # 5. Totals, meta, buyer
    totals                         = extract_totals(pdf_path)
    meta, buyer, terms, pay_lines, legal_notice = extract_meta(pdf_path, spec)

    # Read full text for secondary table title matching
    with pdfplumber.open(pdf_path) as _pdf:
        _full_text = "\n".join(p.extract_text() or "" for p in _pdf.pages)

    return Document(
        raw_full_text=_full_text, spec=spec, schema=schema, col_headers=col_headers,
        rows=rows, totals=totals, meta=meta,
        buyer_block=buyer, terms_text=terms,
        payment_details=pay_lines,
        legal_notice=legal_notice,
        secondary_tables=secondary_tables,
        sec_col_widths=sec_col_widths,
    ), kx


# ══════════════════════════════════════════════════════════════════════════════
# ROW GROUPER
# ══════════════════════════════════════════════════════════════════════════════

def group(doc: Document, kx: KeyExtractor) -> List[Row]:
    schema = doc.schema
    groups: Dict[str, dict] = OrderedDict()
    passthrough: List[Tuple[int, Row]] = []
    order = 0

    for row in doc.rows:
        if row.group_key is None:
            passthrough.append((order, row)); order += 1; continue
        key = row.group_key
        gc  = row.cells[schema.group_col]
        if key not in groups:
            groups[key] = dict(
                base    = kx.base_name(gc),
                code    = kx.inner_code(gc),
                cells   = list(row.cells),
                qty     = 0.0, total_amt = 0.0,
                w_price = 0.0, count = 0,
                order   = order,
            )
            order += 1
        g = groups[key]
        g["qty"]     += row.qty
        g["total_amt"]+= row.amount
        g["w_price"] += row.unit_price * row.qty
        g["count"]   += 1

    result: List[Tuple[int, Row]] = list(passthrough)
    for key, g in groups.items():
        qty   = g["qty"]
        amt   = round(g["total_amt"], 2)
        price = round(g["w_price"] / qty, 2) if qty else 0.0
        n     = g["count"]

        # Build description
        if n == 1:
            bracket = f"[{g['code']}]" if g["code"] else f"[{key}]"
        else:
            bracket = (_consolidated_bracket(g["code"], key)
                       if g["code"] else f"[{key}]")
        desc = f"{bracket} {g['base']}"
        if n > 1:
            desc += f" (Consolidated {n} variants)"

        cells = list(g["cells"])
        cells[schema.group_col] = desc
        if schema.qty_col    is not None: cells[schema.qty_col]    = f"{qty:.2f} Units"
        if schema.price_col  is not None: cells[schema.price_col]  = f"{price:,.2f}"
        if schema.amount_col is not None: cells[schema.amount_col] = f"\u20b9 {amt:,.2f}"

        result.append((g["order"], Row(cells=cells, group_key=key,
                                       qty=qty, unit_price=price, amount=amt)))

    result.sort(key=lambda t: t[0])
    grouped = [r for _, r in result]

    n_in  = len(doc.rows)
    n_out = len(grouped)
    n_grp = len(groups)
    log.info("Grouped: %d rows → %d rows  (%d groups, %d pass-through)",
             n_in, n_out, n_grp, len(passthrough))
    return grouped


# ══════════════════════════════════════════════════════════════════════════════
# PDF WRITER
# ══════════════════════════════════════════════════════════════════════════════

def _sty(name, font, size, colour="#111827", align=TA_LEFT, lead=None):
    return ParagraphStyle(name, fontName=font, fontSize=size,
                          leading=lead or size*1.3,
                          textColor=RC.HexColor(colour), alignment=align)


def _P(text: str, style: ParagraphStyle) -> Paragraph:
    """XML-safe paragraph."""
    t = (str(text)
         .replace("&", "&amp;")
         .replace("<b>",  "\x01").replace("</b>",  "\x02")
         .replace("<br/>","\x03")
         .replace("<",    "&lt;").replace(">",      "&gt;")
         .replace("\x01", "<b>").replace("\x02",   "</b>")
         .replace("\x03", "<br/>"))
    return Paragraph(t, style)


class _PageCanvas(RLCanvas.Canvas):
    """Draws logo + running header + footer on every page."""

    def __init__(self, *args, spec: DesignSpec, fnt: Fonts, **kw):
        super().__init__(*args, **kw)
        self._spec = spec
        self._fnt  = fnt
        self._saved: list = []

    def showPage(self):
        self._saved.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total = len(self._saved)
        for state in self._saved:
            self.__dict__.update(state)
            self._draw_chrome(self._pageNumber, total)
            super().showPage()
        super().save()

    def _draw_chrome(self, page_num: int, total: int):
        s   = self._spec
        fnt = self._fnt
        W, H= self._pagesize
        ml  = s.margin_l
        mr  = W - s.margin_r
        dark= RC.HexColor(s.c_text)

        # Logo (top-left, same position as original)
        if s.logo_path and os.path.exists(s.logo_path):
            logo_h = 26*mm
            try:
                self.drawImage(s.logo_path, ml, H - ml - logo_h,
                               width=logo_h, height=logo_h,
                               preserveAspectRatio=True, mask="auto")
            except Exception:
                pass

        # Draw header elements:
        #   page 1 → all elements (repeating + first-page-only)
        #   page 2+ → only elements marked repeating (seller block)
        self.setFillColor(dark)
        for el in s.header_elements:
            if page_num > 1 and not el.repeating:
                continue
            font = fnt.bold if el.bold else fnt.reg
            self.setFont(font, el.size)
            self.drawString(el.x, el.y, el.text)

        # Footer: draw at exact same y positions as the original PDF
        self.setFillColor(dark)
        self.setFont(fnt.reg, s.fs_small)

        # Line 1: phone / email / website
        if s.footer_line:
            self.drawString(ml, s.footer_y, s.footer_line)

        # Line 2: URL  +  "Page N / Total" right-aligned on same baseline
        url_text = s.footer_line2 if s.footer_line2 else ""
        self.drawString(ml, s.footer_y2, url_text)
        self.drawRightString(mr, s.footer_y2, f"Page {page_num} / {total}")

        # Divider line just above line 1
        self.setStrokeColor(RC.HexColor(s.c_border))
        self.setLineWidth(0.4)
        self.line(ml, s.footer_divider_y, mr, s.footer_divider_y)


def write(doc: Document, grouped_rows: List[Row],
          output_path: str, fnt: Fonts) -> None:
    log.info("Writing PDF → %s", output_path)
    spec   = doc.spec
    schema = doc.schema
    PW, PH = spec.page_w, spec.page_h
    ml, mr = spec.margin_l, spec.margin_r

    bm   = spec.bottom_margin          # exact bottom margin from original
    usable_w = PW - ml - mr            # usable content width

    # ── Two PageTemplates with exact margins from original ────────────────────
    # Page 1: table starts at spec.table_start_y (after full header block)
    frame_first = Frame(
        x1=ml,
        y1=bm,
        width=usable_w,
        height=spec.table_start_y - bm - 2,
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
        id="first",
    )
    # Continuation pages: table starts right after the repeating seller block
    frame_later = Frame(
        x1=ml,
        y1=bm,
        width=usable_w,
        height=spec.cont_table_start_y - bm - 2,
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
        id="later",
    )

    def _make_canvas_fn(filename, **kw):
        return _PageCanvas(filename, pagesize=(PW, PH), spec=spec, fnt=fnt)

    tpl_first = PageTemplate(id="First", frames=[frame_first],
                             onPage=lambda c,d: None)
    tpl_later = PageTemplate(id="Later", frames=[frame_later],
                             onPage=lambda c,d: None)

    pdf_doc = BaseDocTemplate(
        output_path, pagesize=(PW, PH),
        leftMargin=ml, rightMargin=mr,
        topMargin=PH - spec.table_start_y,
        bottomMargin=bm,
        pageTemplates=[tpl_first, tpl_later],
    )

    sz_t, sz_b, sz_s = spec.fs_title, spec.fs_body, spec.fs_small
    s_title  = _sty("T",  fnt.bold, sz_t, spec.c_accent)
    s_label  = _sty("L",  fnt.bold, sz_s, spec.c_label)
    s_body   = _sty("B",  fnt.reg,  sz_b, spec.c_text)
    s_small  = _sty("S",  fnt.reg,  sz_s, spec.c_text)
    s_bold   = _sty("Bo", fnt.bold, sz_b, spec.c_text)
    s_hdr_c  = _sty("TH", fnt.reg,  sz_b, spec.c_text)
    s_cell   = _sty("TD", fnt.reg,  sz_b, spec.c_text)
    s_cell_r = _sty("TR", fnt.reg,  sz_b, spec.c_text, TA_RIGHT)

    def sp(n_mm): return Spacer(1, n_mm*mm)
    story = []

    # Header content (seller, buyer, title, meta) is drawn by the canvas
    # at exact original positions. Story begins directly with the product table.
    meta = doc.meta

    # ── Main table ─────────────────────────────────────────────────────────────
    border_c = RC.HexColor(spec.c_border)
    alt_c    = RC.HexColor(spec.c_alt_row)
    dark_c   = RC.HexColor(spec.c_text)

    # Right-align numeric columns
    right_set = {c for c in (schema.price_col, schema.amount_col) if c is not None}

    tbl_rows = [[_P(h, s_hdr_c) for h in schema.headers]]
    for row in grouped_rows:
        tbl_rows.append([
            _P(cell, s_cell_r if ci in right_set else s_cell)
            for ci, cell in enumerate(row.cells)
        ])

    main_tbl = Table(tbl_rows, colWidths=schema.col_widths, repeatRows=1)
    cmds = [
        ("BACKGROUND",    (0,0),(-1,0), RC.white),
        ("FONTNAME",      (0,0),(-1,0), fnt.reg),
        ("TEXTCOLOR",     (0,0),(-1,0), dark_c),
        ("FONTSIZE",      (0,0),(-1,0), sz_b),
        ("TOPPADDING",    (0,0),(-1,0), 7),
        ("BOTTOMPADDING", (0,0),(-1,0), 7),
        ("LINEBELOW",     (0,0),(-1,0), 0.8, dark_c),
        ("FONTNAME",      (0,1),(-1,-1), fnt.reg),
        ("FONTSIZE",      (0,1),(-1,-1), sz_b),
        ("TEXTCOLOR",     (0,1),(-1,-1), dark_c),
        ("VALIGN",        (0,0),(-1,-1), "TOP"),
        ("TOPPADDING",    (0,1),(-1,-1), 7),
        ("BOTTOMPADDING", (0,1),(-1,-1), 7),
        ("LEFTPADDING",   (0,0),(-1,-1), 6),
        ("RIGHTPADDING",  (0,0),(-1,-1), 6),
        ("GRID",          (0,0),(-1,-1), 0.4, border_c),
    ]
    # All data rows: white (no alternating rows in original)
    cmds.append(("BACKGROUND", (0,1),(-1,-1), RC.white))
    # TAXES column only: constant gray on every data row (matches original)
    taxes_col = next(
        (ci for ci, h in enumerate(schema.headers)
         if re.search(r"tax(es)?|gst|vat", h, re.I)),
        None)
    if taxes_col is not None:
        cmds.append(("BACKGROUND", (taxes_col,1),(taxes_col,-1), alt_c))
    main_tbl.setStyle(TableStyle(cmds))
    story.append(main_tbl)
    story.append(sp(5))

    # ── Totals + legal notice (two-column: notice left, amounts right) ────────
    if doc.totals:
        s_tl  = _sty("TL",  fnt.reg,  sz_b, spec.c_text)
        s_tv  = _sty("TV",  fnt.reg,  sz_b, spec.c_text, TA_RIGHT)
        s_thl = _sty("THL", fnt.bold, sz_b, "#FFFFFF")
        s_thv = _sty("THV", fnt.bold, sz_b, "#FFFFFF", TA_RIGHT)

        # Column widths — match original: totals start at x≈357.9 (left margin 26.2)
        usable   = PW - ml - mr
        tot_w    = min(usable * 0.41, 230.0)   # ~227pt matching original
        note_w   = usable - tot_w

        # Sort: sub-totals first, grand total last
        def _tot_sort(kv):
            k = kv[0].lower()
            if "untaxed" in k or "sub" in k: return 0
            if "sgst" in k or "cgst" in k or "igst" in k or "vat" in k: return 1
            if "total" in k: return 3
            return 2

        sorted_totals = sorted(doc.totals.items(), key=_tot_sort)
        tot_rows = []
        tot_cmds = [
            ("GRID",         (0,0),(-1,-1), 0.4, border_c),
            ("VALIGN",       (0,0),(-1,-1),"MIDDLE"),
            ("TOPPADDING",   (0,0),(-1,-1), 5),
            ("BOTTOMPADDING",(0,0),(-1,-1), 5),
            ("LEFTPADDING",  (0,0),(-1,-1), 8),
            ("RIGHTPADDING", (0,0),(-1,-1), 8),
        ]
        for i, (label, amt) in enumerate(sorted_totals):
            is_grand = "total" in label.lower() and "untaxed" not in label.lower()
            ls, vs = (s_thl, s_thv) if is_grand else (s_tl, s_tv)
            tot_rows.append([_P(label, ls), _P(amt, vs)])
            if is_grand:
                tot_cmds.append(("BACKGROUND",(0,i),(-1,i),RC.HexColor(spec.c_accent)))

        tot_tbl = Table(tot_rows, colWidths=[tot_w * 0.59, tot_w * 0.41])
        tot_tbl.setStyle(TableStyle(tot_cmds))
        s_notice = _sty("LN", fnt.reg, sz_b, spec.c_text)
        notice_cell = _P(doc.legal_notice, s_notice) if doc.legal_notice else Spacer(1, 1)

        wrap = Table([[notice_cell, tot_tbl]],
                     colWidths=[note_w, tot_w])
        wrap.setStyle(TableStyle([
            ("VALIGN",       (0,0),(-1,-1), "TOP"),
            ("LEFTPADDING",  (0,0),(-1,-1), 0),
            ("RIGHTPADDING", (0,0),(-1,-1), 0),
            ("TOPPADDING",   (0,0),(-1,-1), 0),
            ("BOTTOMPADDING",(0,0),(-1,-1), 0),
        ]))
        story.append(wrap)
        story.append(sp(4))

    # ── Payment section ────────────────────────────────────────────────────────
    if doc.payment_details or spec.qr_path or spec.signature_path:
        story.append(sp(3))
        story.append(HRFlowable(width="100%", thickness=0.4,
                                color=RC.HexColor(spec.c_border)))
        story.append(sp(2))

        usable = PW - ml - mr

        # ── Resolve "Total amount in words" — skip bank-account noise lines ───
        total_words_val = ""
        _raw_lower = doc.raw_full_text.lower()
        _idx = _raw_lower.find("total amount in words")
        if _idx >= 0:
            for _ln in doc.raw_full_text[_idx:].splitlines()[1:]:
                _ln = _ln.strip()
                # Skip blank lines and the "on this account:" interstitial
                if not _ln or "account" in _ln.lower():
                    continue
                total_words_val = _ln
                break

        # ── Payment Communication line (left) ─────────────────────────────────
        pay_comm = next((l for l in doc.payment_details
                         if "Payment Communication" in l), "")

        _no_pad = TableStyle([
            ("VALIGN",       (0,0),(-1,-1), "TOP"),
            ("LEFTPADDING",  (0,0),(-1,-1), 0),
            ("RIGHTPADDING", (0,0),(-1,-1), 0),
            ("TOPPADDING",   (0,0),(-1,-1), 0),
            ("BOTTOMPADDING",(0,0),(-1,-1), 4),
        ])

        left_w = usable * 0.55
        right_w = usable * 0.45

        # Two-column row: Payment Comm left | Total in words right
        # Each cell must be a list of flowables for ReportLab Table
        left_cell  = [_P(pay_comm, s_small)] if pay_comm else [_P("", s_small)]
        right_cell = (
            [_P("Total amount in words:", s_small),
             _P(total_words_val, s_bold)]
            if total_words_val else [_P("", s_small)]
        )

        top_tbl = Table([[left_cell, right_cell]],
                        colWidths=[left_w, right_w])
        top_tbl.setStyle(_no_pad)
        story.append(top_tbl)
        story.append(sp(3))

        # ── QR code and signature images ──────────────────────────────────────
        has_qr  = spec.qr_path  and os.path.exists(spec.qr_path)
        has_sig = spec.signature_path and os.path.exists(spec.signature_path)

        if has_qr or has_sig:
            qr_cell  = [_P("", s_small)]
            sig_cell = [_P("", s_small)]

            if has_qr:
                qr_pt = 77.0   # match original 76.8pt
                qr_cell = [
                    _P("<b>PAYMENT QR CODE</b>", s_bold),
                    Spacer(1, 2),
                    RLImage(spec.qr_path, width=qr_pt, height=qr_pt),
                ]
                upi_id = next((l for l in doc.payment_details
                               if "@" in l and "UPI" not in l), "")
                if upi_id:
                    qr_cell += [Spacer(1, 2), _P(f"UPI ID: {upi_id}", s_small)]

            if has_sig:
                if _PIL:
                    from io import BytesIO as _BIO
                    _pil = PILImage.open(spec.signature_path)
                    _pw, _ph = _pil.size
                    sig_pt_w = right_w * 0.9
                    sig_pt_h = sig_pt_w * _ph / _pw
                else:
                    sig_pt_w = right_w * 0.9
                    sig_pt_h = sig_pt_w / 3.0
                sig_cell = [
                    RLImage(spec.signature_path, width=sig_pt_w, height=sig_pt_h),
                    Spacer(1, 2),
                    _P("Authorized signatory", s_small),
                ]

            img_tbl = Table([[qr_cell, sig_cell]],
                            colWidths=[left_w, right_w])
            img_tbl.setStyle(_no_pad)
            story.append(img_tbl)
            story.append(sp(3))

        # ── Bank details ───────────────────────────────────────────────────────
        # Skip: anything already shown elsewhere (pay comm, total words, QR, sig)
        # Also skip: "on this account" interstitial and the total-words value line
        skip_kw = ("Payment Communication", "Total amount",
                   "on this account", "PAYMENT QR CODE",
                   "UPI ID:", "Authorized", "@icici", "9066063860", "Page ")
        # Also skip the actual total-in-words text line (shown in right column above)
        skip_exact = {total_words_val} if total_words_val else set()
        bank_lines = [l for l in doc.payment_details
                      if not any(k in l for k in skip_kw)
                      and l.strip() not in skip_exact]
        for line in bank_lines:
            line = line.strip()
            if not line: continue
            is_bold = bool(re.match(r"(Bank To Bank)", line))
            story.append(_P(line, s_bold if is_bold else s_small))
            story.append(sp(0.5))

    # ── Terms ──────────────────────────────────────────────────────────────────
    if doc.terms_text:
        story.append(sp(3))
        story.append(HRFlowable(width="100%", thickness=0.4,
                                color=RC.HexColor(spec.c_border)))
        story.append(sp(2))
        # Original: Terms label is bold, body text uses muted color #5E626E
        s_terms_lbl  = _sty("TLbl",  fnt.bold, sz_b,  "#5E626E")
        s_terms_body = _sty("TBody", fnt.reg,  sz_b,  "#5E626E")
        story.append(_P("<b>Terms &amp; Conditions:</b>", s_terms_lbl))
        story.append(_P(doc.terms_text[:1200], s_terms_body))
        story.append(sp(3))

    # ── HSN Summary and other secondary tables ─────────────────────────────────
    for idx, (sec_header, sec_rows) in enumerate(doc.secondary_tables):
        if not sec_rows:
            continue
        sec_n = len(sec_header)

        # ── Section title ──────────────────────────────────────────────────────
        # Original: "HSN Summary" at 17.9pt, color=c_text, not bold
        # Detect the section name from full text
        sec_title = "HSN Summary"
        title_m = re.search(r"(HSN Summary|Tax Summary|Summary)", doc.raw_full_text, re.I)
        if title_m:
            sec_title = title_m.group(0)

        story.append(sp(4))
        story.append(_P(sec_title, _sty(
            f"SecTitle{idx}", fnt.reg,            # regular (not bold) — matches original
            spec.fs_title * 0.87,                 # 17.9 / 20.5 ≈ 0.87
            spec.c_text)))                        # same dark text color as body
        story.append(sp(3))

        # ── Column widths: use exact widths from original PDF ─────────────────
        if idx < len(doc.sec_col_widths) and len(doc.sec_col_widths[idx]) == sec_n:
            sec_col_w = doc.sec_col_widths[idx]
        else:
            usable_w2 = PW - ml - mr
            sec_col_w = [usable_w2 / sec_n] * sec_n

        # Right-align all numeric columns (all except the first HSN/SAC code col)
        sec_right = set(range(1, sec_n))

        # ── Build the table rows ──────────────────────────────────────────────
        # Header uses regular font (no background, same as main table header)
        sec_tbl_rows = [[_P(h, s_hdr_c) for h in sec_header]]
        for row in sec_rows:
            cells = (row + [""] * sec_n)[:sec_n]
            sec_tbl_rows.append([
                _P(c, s_cell_r if ci in sec_right else s_cell)
                for ci, c in enumerate(cells)
            ])

        sec_tbl = Table(sec_tbl_rows, colWidths=sec_col_w, repeatRows=1)
        sec_cmds = [
            # Header row: white bg, regular weight, thin underline
            ("BACKGROUND",    (0,0),(-1,0), RC.white),
            ("FONTNAME",      (0,0),(-1,0), fnt.reg),
            ("FONTSIZE",      (0,0),(-1,0), sz_b),
            ("TEXTCOLOR",     (0,0),(-1,0), dark_c),
            ("TOPPADDING",    (0,0),(-1,0), 7),
            ("BOTTOMPADDING", (0,0),(-1,0), 7),
            ("LINEBELOW",     (0,0),(-1,0), 0.8, dark_c),
            # Data rows
            ("FONTNAME",      (0,1),(-1,-1), fnt.reg),
            ("FONTSIZE",      (0,1),(-1,-1), sz_b),
            ("TEXTCOLOR",     (0,1),(-1,-1), dark_c),
            ("VALIGN",        (0,0),(-1,-1), "TOP"),
            ("TOPPADDING",    (0,1),(-1,-1), 7),
            ("BOTTOMPADDING", (0,1),(-1,-1), 7),
            ("LEFTPADDING",   (0,0),(-1,-1), 6),
            ("RIGHTPADDING",  (0,0),(-1,-1), 6),
            ("GRID",          (0,0),(-1,-1), 0.4, border_c),
        ]
        for i in range(1, len(sec_tbl_rows)):
            sec_cmds.append(("BACKGROUND", (0,i),(-1,i),
                             RC.white if i % 2 == 1 else alt_c))
        sec_tbl.setStyle(TableStyle(sec_cmds))
        story.append(sec_tbl)
        story.append(sp(3))

    # Switch to Later template after first page
    story.insert(0, NextPageTemplate("Later"))

    pdf_doc.build(story, canvasmaker=_make_canvas_fn)
    log.info("PDF written.")


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    args = _cli().parse_args()
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(levelname)s  %(message)s",
    )

    if not os.path.exists(args.input):
        log.error("Input not found: %s", args.input); sys.exit(1)

    log.info("═══ pdf_row_grouper ═══")
    log.info("Input : %s", args.input)
    log.info("Output: %s", args.output)

    # 1 — Visual design
    spec = extract_design(args.input, no_logo=args.no_logo)

    # 2 — Fonts
    FONTS.setup(args.input)

    # 3 — Parse document
    doc, kx = parse(args.input, args, spec)

    # 4 — Group rows
    grouped = group(doc, kx)

    # 5 — Write output
    write(doc, grouped, args.output, FONTS)

    # 6 — Stats
    in_sz  = os.path.getsize(args.input)
    out_sz = os.path.getsize(args.output)
    log.info("Size: in=%s B  out=%s B  Δ=%.1f%%",
             f"{in_sz:,}", f"{out_sz:,}", abs(out_sz-in_sz)/in_sz*100)
    log.info("✅ Done → %s", args.output)


if __name__ == "__main__":
    main()
