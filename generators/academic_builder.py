#!/usr/bin/env python3
"""academic_builder.py - Builder Dokumen Laporan Akademik Resmi (Format Buku Pedoman Unsoed).

Membangun laporan akademik (Kerja Praktik, Tugas Akhir / Skripsi, Laporan Proyek,
Proposal Penelitian, Tugas Besar, Laporan Praktikum) dalam format .docx produksi
yang 100% native Microsoft Word:
1. DUAL-INPUT MODE: Mendukung file input JSON (.json) maupun Markdown (.md).
2. NATIVE WORD STYLES: Menggunakan style bawaan Word (`Heading 1`, `Heading 2`,
   `Heading 3`, `Caption`, `TOC 1`, `TOC 2`, `TOC 3`, `Table of Figures`) dengan
   tipografi seragam Times New Roman hitam agar Navigation Pane, Daftar Isi,
   Daftar Tabel, Daftar Gambar, dan Daftar Lampiran langsung rapi saat dibuka.
3. NATIVE LINKED FIELDS & CROSS-REFERENCE:
   - Daftar Isi (`TOC \\o "1-3" \\h \\z \\u`)
   - Daftar Tabel (`TOC \\h \\z \\c "Tabel"`)
   - Daftar Gambar (`TOC \\h \\z \\c "Gambar"`)
   - Daftar Lampiran (`TOC \\h \\z \\c "Lampiran"`)
   - Penomoran caption otomatis (`SEQ Tabel/Gambar/Lampiran \\* ARABIC`) + Bookmark
   - Tautan rujukan dalam teks (`REF _Ref_... \\h \\* CHARFORMAT`)
4. PENOMORAN HALAMAN TENGAH BAWAH & HIDE DI HALAMAN AWAL BAB:
   - Sampul Depan: Tanpa nomor halaman.
   - Bagian Awal: Angka Romawi kecil (i, ii, iii...) di tengah bawah footer.
   - Bagian Pokok: Angka Arab (1, 2, 3...) mulai 1 di BAB I, di tengah bawah footer.
   - Halaman pertama setiap BAB menggunakan `different_first_page_header_footer = True`
     sehingga nomor halaman otomatis disembunyikan pada halaman pembuka bab.
   - Seluruh header bebas dari duplikasi nomor halaman.
5. SAMPUL DEPAN PRESISI PIRAMIDA TERBALIK + ANTI-OVERFLOW.
6. TABEL TIGA GARIS AKADEMIK FIXED LAYOUT, GAMBAR PROPORSIONAL, & NATIVE OMML.
"""

import sys
import os
import re
import json
import copy
import base64
import urllib.request
import subprocess
import tempfile
from typing import List, Dict, Any, Optional, Tuple

from docx import Document
from docx.shared import Pt, Cm, Twips, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import qn, nsdecls
from lxml import etree
from PIL import Image

# -----------------------------------------------------------------------------
# KONSTANTA GEOMETRI & TIPOGRAFI PEDOMAN UNSOED
# -----------------------------------------------------------------------------
FONT_NAME = "Times New Roman"

# A4: 21.0 cm x 29.7 cm
PAGE_WIDTH_TWIPS = 11906    # 210 mm
PAGE_HEIGHT_TWIPS = 16838   # 297 mm

# Margin 4-4-3-3 (Kiri 4 cm, Atas 4 cm, Kanan 3 cm, Bawah 3 cm)
MARGIN_LEFT_TWIPS = 2268    # 4.0 cm
MARGIN_TOP_TWIPS = 2268     # 4.0 cm
MARGIN_RIGHT_TWIPS = 1701   # 3.0 cm
MARGIN_BOTTOM_TWIPS = 1701  # 3.0 cm

# Lebar area teks aktif: 21.0 - 4.0 - 3.0 = 14.0 cm
TEXT_WIDTH_TWIPS = PAGE_WIDTH_TWIPS - MARGIN_LEFT_TWIPS - MARGIN_RIGHT_TWIPS  # 7937 dxa
HEADER_FOOTER_DIST_TWIPS = 850  # 1.5 cm

# Indentasi standar
FIRST_LINE_INDENT_TWIPS = 567   # ~1.0 cm
HANGING_INDENT_TWIPS = 720      # 1.27 cm (0.5 inch) untuk APA Style
TOC_RIGHT_INDENT_TWIPS = 720    # 1.27 cm agar judul panjang tidak menabrak nomor halaman

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

PPR_ORDER = [
    'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
    'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
    'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
    'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
    'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
    'sectPr', 'pPrChange'
]

TCPR_ORDER = [
    'cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar',
    'textDirection', 'tcFitText', 'vAlign', 'hideMark'
]

TBLPR_ORDER = [
    'tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize', 'tblStyleColBandSize',
    'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders', 'shd', 'tblLayout', 'tblCellMar',
    'tblLook', 'tblCaption', 'tblDescription', 'tblPrChange'
]


# -----------------------------------------------------------------------------
# HELPER XML & FORMATTING DASAR
# -----------------------------------------------------------------------------
def W(tag: str):
    return qn("w:" + tag)


def insert_ordered(parent, child, order):
    name = etree.QName(child).localname
    idx = order.index(name) if name in order else len(order)
    for ex in parent.findall(W(name)):
        parent.remove(ex)
    pos = len(parent)
    for i, el in enumerate(parent):
        n = etree.QName(el).localname
        if n in order and order.index(n) > idx:
            pos = i
            break
    parent.insert(pos, child)


def set_fonts(rpr, name=FONT_NAME):
    for ex in rpr.findall(W("rFonts")):
        rpr.remove(ex)
    rf = OxmlElement("w:rFonts")
    for a in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(qn("w:" + a), name)
    rpr.insert(0, rf)


def set_style_rpr(style, size: Optional[float] = 12, bold: bool = False,
                  italic: bool = False, color: str = "000000",
                  underline: bool = False, caps: bool = False,
                  font_name: str = FONT_NAME):
    """Mengatur rPr pada object Style Word secara bersih tanpa warna tema biru default."""
    rpr = style.element.get_or_add_rPr()
    set_fonts(rpr, font_name)

    for tag in ("color", "b", "bCs", "i", "iCs", "u", "caps", "sz", "szCs"):
        for ex in rpr.findall(W(tag)):
            rpr.remove(ex)

    if size is not None:
        val = str(int(round(size * 2)))
        sz = OxmlElement("w:sz")
        sz.set(W("val"), val)
        sz_cs = OxmlElement("w:szCs")
        sz_cs.set(W("val"), val)
        rpr.append(sz)
        rpr.append(sz_cs)

    b = OxmlElement("w:b")
    b.set(W("val"), "1" if bold else "0")
    b_cs = OxmlElement("w:bCs")
    b_cs.set(W("val"), "1" if bold else "0")
    rpr.append(b)
    rpr.append(b_cs)

    it = OxmlElement("w:i")
    it.set(W("val"), "1" if italic else "0")
    it_cs = OxmlElement("w:iCs")
    it_cs.set(W("val"), "1" if italic else "0")
    rpr.append(it)
    rpr.append(it_cs)

    if underline:
        u = OxmlElement("w:u")
        u.set(W("val"), "single")
    else:
        u = OxmlElement("w:u")
        u.set(W("val"), "none")
    rpr.append(u)

    if caps:
        c = OxmlElement("w:caps")
        c.set(W("val"), "1")
        rpr.append(c)

    col = OxmlElement("w:color")
    col.set(W("val"), color)
    rpr.append(col)


def set_style_outline_level(style, level: Optional[int]):
    """Menetapkan outlineLvl (0=Heading 1, 1=Heading 2, 2=Heading 3) pada pPr style."""
    pPr = style.element.get_or_add_pPr()
    for ex in pPr.findall(W("outlineLvl")):
        pPr.remove(ex)
    if level is not None:
        ol = OxmlElement("w:outlineLvl")
        ol.set(W("val"), str(level))
        insert_ordered(pPr, ol, PPR_ORDER)


def set_style_tab_stop(style, pos_twips: int, val: str = "right", leader: str = "dot"):
    pPr = style.element.get_or_add_pPr()
    tabs = parse_xml(
        f'<w:tabs {nsdecls("w")}><w:tab w:val="{val}" w:leader="{leader}" w:pos="{pos_twips}"/></w:tabs>'
    )
    insert_ordered(pPr, tabs, PPR_ORDER)


def get_or_create_style(doc, name: str, style_id: Optional[str] = None,
                        base_style: str = "Normal"):
    """Mengakses style built-in Word atau membuatnya bila belum ter-instantiate di styles.xml."""
    styles = doc.styles
    if name in styles:
        st = styles[name]
    else:
        st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        if base_style and base_style in styles:
            st.base_style = styles[base_style]
    if style_id:
        st.element.set(W("styleId"), style_id)
    return st


def setup_document_styles(doc, modular_mode: bool = False):
    """Konfigurasi lengkap style bawaan Word & settings.xml sesuai Pedoman Unsoed."""
    settings = doc.settings.element
    for ex in settings.findall(W("updateFields")):
        settings.remove(ex)
    settings.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))

    for ex in settings.findall(W("compat")):
        settings.remove(ex)
    settings.append(parse_xml(
        f'<w:compat {nsdecls("w")}>'
        f'<w:compatSetting w:name="compatibilityMode" '
        f'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>'
        f'</w:compat>'
    ))

    styles = doc.styles

    # Normal
    normal = styles["Normal"]
    set_style_rpr(normal, size=12, bold=False, italic=False, color="000000")
    rpr_n = normal.element.get_or_add_rPr()
    for ex in rpr_n.findall(W("lang")):
        rpr_n.remove(ex)
    lg = OxmlElement("w:lang")
    lg.set(W("val"), "id-ID")
    rpr_n.append(lg)
    pf_n = normal.paragraph_format
    pf_n.space_before = Pt(0)
    pf_n.space_after = Pt(0)
    pf_n.line_spacing = 1.5
    pf_n.left_indent = Twips(0)
    pf_n.right_indent = Twips(0)
    pf_n.first_line_indent = Twips(0)

    # Heading 1 (BAB I..V & Halaman Pelengkap)
    h1 = get_or_create_style(doc, "Heading 1")
    h1.base_style = normal
    set_style_rpr(h1, size=12, bold=True, italic=False, color="000000")
    pf_h1 = h1.paragraph_format
    pf_h1.alignment = WD_ALIGN_PARAGRAPH.LEFT if modular_mode else WD_ALIGN_PARAGRAPH.CENTER
    pf_h1.space_before = Pt(14 if modular_mode else 0)
    pf_h1.space_after = Pt(4 if modular_mode else 12)
    pf_h1.line_spacing = 1.5
    pf_h1.left_indent = Twips(0)
    pf_h1.first_line_indent = Twips(0)
    pf_h1.keep_with_next = True
    pf_h1.keep_together = True
    set_style_outline_level(h1, 0)

    # Heading 2 (1.1 Subbab)
    h2 = get_or_create_style(doc, "Heading 2")
    h2.base_style = normal
    set_style_rpr(h2, size=12, bold=True, italic=False, color="000000")
    pf_h2 = h2.paragraph_format
    pf_h2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf_h2.space_before = Pt(12)
    pf_h2.space_after = Pt(4)
    pf_h2.line_spacing = 1.5
    pf_h2.left_indent = Twips(0)
    pf_h2.first_line_indent = Twips(0)
    pf_h2.keep_with_next = True
    pf_h2.keep_together = True
    set_style_outline_level(h2, 1)

    # Heading 3 (1.1.1 Sub-subbab)
    h3 = get_or_create_style(doc, "Heading 3")
    h3.base_style = normal
    set_style_rpr(h3, size=12, bold=True, italic=False, color="000000")
    pf_h3 = h3.paragraph_format
    pf_h3.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf_h3.space_before = Pt(8)
    pf_h3.space_after = Pt(2)
    pf_h3.line_spacing = 1.5
    pf_h3.left_indent = Twips(0)
    pf_h3.first_line_indent = Twips(0)
    pf_h3.keep_with_next = True
    pf_h3.keep_together = True
    set_style_outline_level(h3, 2)

    # Caption (Gambar / Tabel)
    cap = get_or_create_style(doc, "Caption", style_id="Caption")
    cap.base_style = normal
    set_style_rpr(cap, size=11, bold=False, italic=False, color="000000")
    pf_cap = cap.paragraph_format
    pf_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf_cap.space_before = Pt(2)
    pf_cap.space_after = Pt(6)
    pf_cap.line_spacing = 1.0
    pf_cap.left_indent = Twips(0)
    pf_cap.first_line_indent = Twips(0)

    # TOC 1, TOC 2, TOC 3 (anti-berantakan: right_indent 720 twips + right dot tab 7937 twips)
    for lvl, name, sid, indent in (
        (1, "toc 1", "TOC1", 0),
        (2, "toc 2", "TOC2", 400),
        (3, "toc 3", "TOC3", 800),
    ):
        if name in styles:
            st_toc = styles[name]
        elif name.upper() in styles:
            st_toc = styles[name.upper()]
        else:
            st_toc = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            st_toc.base_style = normal
        st_toc.element.set(W("styleId"), sid)
        if W("customStyle") in st_toc.element.attrib:
            del st_toc.element.attrib[W("customStyle")]
        nm_el = st_toc.element.find(W("name"))
        if nm_el is not None:
            nm_el.set(W("val"), name)
        set_style_rpr(st_toc, size=12, bold=False, italic=False, color="000000", underline=False)
        pf_t = st_toc.paragraph_format
        pf_t.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf_t.space_before = Pt(2)
        pf_t.space_after = Pt(2)
        pf_t.line_spacing = 1.5
        pf_t.left_indent = Twips(indent)
        pf_t.right_indent = Twips(TOC_RIGHT_INDENT_TWIPS)
        pf_t.first_line_indent = Twips(0)
        set_style_tab_stop(st_toc, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="dot")

    # Table of Figures (untuk Daftar Gambar, Daftar Tabel, Daftar Lampiran)
    if "table of figures" in styles:
        st_tof = styles["table of figures"]
    elif "Table of Figures" in styles:
        st_tof = styles["Table of Figures"]
    else:
        st_tof = styles.add_style("table of figures", WD_STYLE_TYPE.PARAGRAPH)
        st_tof.base_style = normal
    st_tof.element.set(W("styleId"), "TableofFigures")
    if W("customStyle") in st_tof.element.attrib:
        del st_tof.element.attrib[W("customStyle")]
    nm_tof = st_tof.element.find(W("name"))
    if nm_tof is not None:
        nm_tof.set(W("val"), "table of figures")
    set_style_rpr(st_tof, size=12, bold=False, italic=False, color="000000", underline=False)
    pf_tof = st_tof.paragraph_format
    pf_tof.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf_tof.space_before = Pt(2)
    pf_tof.space_after = Pt(2)
    pf_tof.line_spacing = 1.5
    pf_tof.left_indent = Twips(0)
    pf_tof.right_indent = Twips(TOC_RIGHT_INDENT_TWIPS)
    pf_tof.first_line_indent = Twips(0)
    set_style_tab_stop(st_tof, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="dot")

    # Header & Footer
    for hf_name in ("Header", "Footer"):
        if hf_name in styles:
            st_hf = styles[hf_name]
            set_style_rpr(st_hf, size=12, bold=False, italic=False, color="000000")
            pf_hf = st_hf.paragraph_format
            pf_hf.space_before = Pt(0)
            pf_hf.space_after = Pt(0)
            pf_hf.line_spacing = 1.0
            pf_hf.left_indent = Twips(0)
            pf_hf.first_line_indent = Twips(0)


def fmt_run(r, size=12, bold=False, italic=False, color="000000",
            sup=False, sub=False, underline=False, caps=False,
            font_name=FONT_NAME):
    rpr = r._r.get_or_add_rPr()
    set_fonts(rpr, font_name)
    if size is not None:
        r.font.size = Pt(size)
    if bold is True:
        r.font.bold = True
    elif bold is False:
        r.font.bold = False
    if italic is True:
        r.font.italic = True
    elif italic is False:
        r.font.italic = False
    if color is not None:
        r.font.color.rgb = RGBColor.from_string(color)
    if sup:
        r.font.superscript = True
    if sub:
        r.font.subscript = True
    if underline:
        r.font.underline = True
    if caps:
        r.font.all_caps = True
    return r


def fmt_par(p, align=None, before=0, after=0, line=1.5, first=None, left=None, right=None,
            hanging=None, keep_next=None, keep_lines=None, page_break_before=None, snap_to_grid=None):
    pf = p.paragraph_format
    if align is not None:
        p.alignment = align
    if before is not None:
        pf.space_before = Pt(before)
    if after is not None:
        pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = line
    if left is not None:
        pf.left_indent = Twips(left)
    if right is not None:
        pf.right_indent = Twips(right)
    if first is not None:
        pf.first_line_indent = Twips(first)
    if hanging is not None:
        pf.first_line_indent = Twips(-hanging)
    if keep_next is not None:
        pf.keep_with_next = keep_next
    if keep_lines is not None:
        pf.keep_together = keep_lines
    if page_break_before is not None:
        pf.page_break_before = page_break_before
    if snap_to_grid is not None:
        pPr = p._p.get_or_add_pPr()
        val = "1" if snap_to_grid else "0"
        sg = parse_xml(f'<w:snapToGrid {nsdecls("w")} w:val="{val}"/>')
        insert_ordered(pPr, sg, PPR_ORDER)
    return p


def add_tab_stop(p, pos_twips: int, val: str = "right", leader: str = "dot"):
    pPr = p._p.get_or_add_pPr()
    tabs = parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="{val}" w:leader="{leader}" w:pos="{pos_twips}"/></w:tabs>')
    insert_ordered(pPr, tabs, PPR_ORDER)


def add_multi_tab_stops(p, stops: List[Tuple[int, str, str]]):
    pPr = p._p.get_or_add_pPr()
    items = "".join(
        f'<w:tab w:val="{val}" w:leader="{leader}" w:pos="{pos}"/>'
        for pos, val, leader in stops
    )
    tabs = parse_xml(f'<w:tabs {nsdecls("w")}>{items}</w:tabs>')
    insert_ordered(pPr, tabs, PPR_ORDER)


def strip_markdown(text: str) -> str:
    """Menghilangkan karakter format markdown untuk menghitung panjang karakter sebenarnya."""
    return re.sub(r'[*`_]', '', text)


# -----------------------------------------------------------------------------
# NATIVE WORD FIELDS, BOOKMARK, CAPTION, TOC, & CROSS-REFERENCE HELPERS
# -----------------------------------------------------------------------------
class DocRefState:
    """Melacak counter urutan Caption, ID Bookmark unik, dan peta cross-reference."""
    def __init__(self):
        self.bookmark_id = 1
        self.seq = {"Gambar": 0, "Tabel": 0, "Lampiran": 0}
        self.valid_nums = {"Gambar": set(), "Tabel": set(), "Lampiran": set()}
        self.id_to_bookmark: Dict[str, Tuple[str, str]] = {}

    def next_bm_id(self) -> int:
        val = self.bookmark_id
        self.bookmark_id += 1
        return val

    def next_seq(self, label: str, explicit_num: Optional[int] = None) -> int:
        if explicit_num is not None:
            self.seq[label] = max(self.seq.get(label, 0), int(explicit_num))
            return int(explicit_num)
        self.seq[label] = self.seq.get(label, 0) + 1
        return self.seq[label]


def make_bookmark_name(label: str, num: int) -> str:
    return f"_Ref_{label}_{num}"


def add_word_field(p, instr_text: str, cached_text: str = "",
                   size: Optional[float] = 12, bold: Optional[bool] = None,
                   italic: Optional[bool] = None, color: Optional[str] = "000000",
                   dirty: bool = True):
    """Menambahkan field native Word (<w:fldChar> begin/separate/end) pada paragraf."""
    ns = nsdecls("w")
    dirty_attr = ' w:dirty="true"' if dirty else ''

    r_begin = p.add_run()
    fmt_run(r_begin, size=size, bold=bold, italic=italic, color=color)
    r_begin._r.append(parse_xml(f'<w:fldChar {ns} w:fldCharType="begin"{dirty_attr}/>'))

    r_instr = p.add_run()
    fmt_run(r_instr, size=size, bold=bold, italic=italic, color=color)
    r_instr._r.append(parse_xml(f'<w:instrText {ns} xml:space="preserve"> {instr_text} </w:instrText>'))

    r_sep = p.add_run()
    fmt_run(r_sep, size=size, bold=bold, italic=italic, color=color)
    r_sep._r.append(parse_xml(f'<w:fldChar {ns} w:fldCharType="separate"/>'))

    if cached_text:
        r_val = p.add_run(cached_text)
        fmt_run(r_val, size=size, bold=bold, italic=italic, color=color)

    r_end = p.add_run()
    fmt_run(r_end, size=size, bold=bold, italic=italic, color=color)
    r_end._r.append(parse_xml(f'<w:fldChar {ns} w:fldCharType="end"/>'))


def add_caption_paragraph(doc, label: str, caption_text: str,
                          ref_state: DocRefState,
                          explicit_num: Optional[int] = None,
                          custom_id: Optional[str] = None,
                          align=WD_ALIGN_PARAGRAPH.CENTER,
                          before: float = 2, after: float = 12,
                          keep_next: bool = False,
                          caption_bold: bool = False,
                          use_caption_style: bool = True,
                          default_size: Optional[float] = None):
    """Membuat paragraf caption native Word memakai style Caption + field SEQ + Bookmark.

    - Prefix (`Gambar 1.` / `Tabel 1.` / `Lampiran 1.`) dicetak Bold.
    - Teks keterangan dicetak Regular (kecuali *istilah asing* miring) atau Bold bila diminta.
    - Tidak memasang ukuran font langsung pada run ketika `default_size=None` sehingga
      caption mewarisi 11 pt di body (`Caption`) dan 12 pt di `Table of Figures`.
    """
    num = ref_state.next_seq(label, explicit_num)
    bm_name = make_bookmark_name(label, num)
    bm_id = ref_state.next_bm_id()

    if custom_id:
        ref_state.id_to_bookmark[custom_id] = (bm_name, f"{label} {num}")

    p = doc.add_paragraph(style="Caption" if use_caption_style else "Normal")
    fmt_par(p, align=align, before=before, after=after, line=1.0, keep_next=keep_next)

    ns = nsdecls("w")
    p._p.append(parse_xml(f'<w:bookmarkStart {ns} w:id="{bm_id}" w:name="{bm_name}"/>'))

    r_lbl = p.add_run(f"{label} ")
    fmt_run(r_lbl, size=default_size, bold=True, italic=False, color="000000")

    add_word_field(
        p,
        instr_text=f"SEQ {label} \\* ARABIC",
        cached_text=str(num),
        size=default_size,
        bold=True,
        italic=False,
        color="000000",
        dirty=True,
    )

    p._p.append(parse_xml(f'<w:bookmarkEnd {ns} w:id="{bm_id}"/>'))

    r_dot = p.add_run(". ")
    fmt_run(r_dot, size=default_size, bold=True, italic=False, color="000000")

    if caption_text:
        append_markdown_text(
            p,
            caption_text,
            default_size=default_size,
            default_bold=caption_bold,
            default_italic=False,
            default_color="000000",
        )
    return p, num


def add_toc_field(doc, instr_text: str,
                  placeholder_text: str = "Klik kanan -> Update Field untuk memperbarui daftar."):
    """Menyisipkan field TOC / Table of Figures native Word."""
    p = doc.add_paragraph()
    fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=2, line=1.5, left=0, first=0)
    add_word_field(
        p,
        instr_text=instr_text,
        cached_text=placeholder_text,
        size=12,
        bold=False,
        italic=False,
        color="000000",
        dirty=True,
    )
    return p


# -----------------------------------------------------------------------------
# PARSING LATEX & MARKDOWN INLINE (*italic*, **bold**, `code`, $math$, REF)
# -----------------------------------------------------------------------------
def clean_latex(latex: str) -> str:
    """Membersihkan dan menormalisasi string LaTeX sebelum dikonversi ke OMML."""
    if not latex:
        return ""
    s = latex.strip()

    if s.startswith("$$") and s.endswith("$$") and len(s) >= 4:
        s = s[2:-2].strip()
    elif s.startswith("$") and s.endswith("$") and len(s) >= 2:
        s = s[1:-1].strip()
    elif s.startswith("\\[") and s.endswith("\\]") and len(s) >= 4:
        s = s[2:-2].strip()
    elif s.startswith("\\(") and s.endswith("\\)") and len(s) >= 4:
        s = s[2:-2].strip()

    s = re.sub(r'^\s*\\begin\{(?:equation|equation\*|displaymath)\}\s*', '', s)
    s = re.sub(r'\s*\\end\{(?:equation|equation\*|displaymath)\}\s*$', '', s)
    s = re.sub(r'\\label\{[^}]*\}', '', s)
    s = re.sub(r'\\tag\*?\{[^}]*\}', '', s)
    s = re.sub(r'\\bm\{', r'\\mathbf{', s)
    return s.strip()


def _append_text_with_refs(p, text: str, font_name: str, size: Optional[float],
                           bold: bool, italic: bool, color: str,
                           ref_state: Optional[DocRefState]):
    """Menulis teks ke paragraf sambil mengubah referensi valid (Gambar 1, Tabel 1, {ref:id}) menjadi field REF."""
    if not text:
        return
    if not ref_state or font_name == "Consolas":
        r = p.add_run(text)
        fmt_run(r, size=size, bold=bold, italic=italic, color=color, font_name=font_name)
        return

    ref_pat = re.compile(r'(\{ref:[A-Za-z0-9_\-]+\}|\b(?:Gambar|Tabel|Lampiran)\s+\d+\b)')
    tokens = ref_pat.split(text)

    for tok in tokens:
        if not tok:
            continue

        if tok.startswith("{ref:") and tok.endswith("}"):
            cid = tok[5:-1]
            if cid in ref_state.id_to_bookmark:
                bm_name, label_disp = ref_state.id_to_bookmark[cid]
                add_word_field(
                    p,
                    instr_text=f"REF {bm_name} \\h \\* CHARFORMAT",
                    cached_text=label_disp,
                    size=size,
                    bold=bold,
                    italic=italic,
                    color=color,
                    dirty=True,
                )
                continue

        m_ref = re.match(r'^(Gambar|Tabel|Lampiran)\s+(\d+)$', tok)
        if m_ref:
            lbl = m_ref.group(1)
            num = int(m_ref.group(2))
            if num in ref_state.valid_nums.get(lbl, set()):
                bm_name = make_bookmark_name(lbl, num)
                add_word_field(
                    p,
                    instr_text=f"REF {bm_name} \\h \\* CHARFORMAT",
                    cached_text=f"{lbl} {num}",
                    size=size,
                    bold=bold,
                    italic=italic,
                    color=color,
                    dirty=True,
                )
                continue

        r = p.add_run(tok)
        fmt_run(r, size=size, bold=bold, italic=italic, color=color, font_name=font_name)


def append_markdown_text(p, text: str, default_size: Optional[float] = 12,
                         default_bold: bool = False, default_italic: bool = False,
                         default_color: str = "000000",
                         ref_state: Optional[DocRefState] = None):
    """
    Memecah teks ber-markdown:
    - $rumus inline$ atau $$rumus$$
    - ***teks tebal dan miring***
    - **teks tebal**
    - *teks miring* (wajib untuk istilah asing)
    - `kode monospaced`
    - Rujukan Gambar/Tabel/Lampiran -> native Word REF hyperlink (jika ref_state diberikan)
    """
    if not text:
        return

    pattern = re.compile(r'(\$\$.+?\$\$|\$[^\$\n]+?\$|\*\*\*.*?\*\*\*|\*\*.*?\*\*|\*.*?\*|`.*?`)')
    parts = pattern.split(text)

    for part in parts:
        if not part:
            continue

        if (part.startswith('$$') and part.endswith('$$') and len(part) >= 4) or \
           (part.startswith('$') and part.endswith('$') and len(part) >= 2 and not part.startswith('$$')):
            eq_content = part.strip('$').strip()
            if eq_content:
                omml = latex_to_omml(eq_content)
                p._p.append(omml)
                continue

        bold = default_bold
        italic = default_italic
        clean_text = part
        font_name = FONT_NAME

        if part.startswith('***') and part.endswith('***') and len(part) >= 6:
            bold = True
            italic = True
            clean_text = part[3:-3]
        elif part.startswith('**') and part.endswith('**') and len(part) >= 4:
            bold = True
            clean_text = part[2:-2]
        elif part.startswith('*') and part.endswith('*') and len(part) >= 2:
            italic = True
            clean_text = part[1:-1]
        elif part.startswith('`') and part.endswith('`') and len(part) >= 2:
            font_name = "Consolas"
            clean_text = part[1:-1]

        clean_text = "".join(ch for ch in clean_text if ch in ('\t', '\n', '\r') or ord(ch) >= 32)
        if not clean_text:
            continue

        _append_text_with_refs(
            p, clean_text, font_name, default_size, bold, italic, default_color, ref_state
        )


# -----------------------------------------------------------------------------
# MERMAID DIAGRAM RENDERING KE HIGH-DPI PNG
# -----------------------------------------------------------------------------
def render_mermaid_to_png(mermaid_code: str, output_path: str) -> bool:
    """Merender blok kode Mermaid ke file PNG melalui layanan mermaid.ink."""
    try:
        b64 = base64.b64encode(mermaid_code.strip().encode('utf-8')).decode('ascii')
        url = f'https://mermaid.ink/img/{b64}'
        req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=15) as response:
            data = response.read()
            os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
            with open(output_path, 'wb') as f:
                f.write(data)
            return True
    except Exception as e:
        print(f"[WARNING] Gagal me-render diagram Mermaid secara online ({e})")
        return False


# -----------------------------------------------------------------------------
# PERSAMAAN MATEMATIKA NATIVE OMML
# -----------------------------------------------------------------------------
def latex_to_omml(latex: str):
    """Konversi rumus LaTeX ke Microsoft Office Math (OMML) editable berstandar native Word."""
    clean = clean_latex(latex)
    if not clean:
        om = etree.Element("{%s}oMath" % M_NS, nsmap={"m": M_NS})
        return om

    try:
        from latex2mathml.converter import convert as latex2mathml_convert
        xslt_paths = [
            r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
            r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
            r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL",
            r"C:\Program Files (x86)\Microsoft Office\Office16\MML2OMML.XSL",
            r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL",
            r"C:\Program Files (x86)\Microsoft Office\root\Office15\MML2OMML.XSL",
        ]
        xslt_file = next((p for p in xslt_paths if os.path.exists(p)), None)
        if xslt_file:
            mml = latex2mathml_convert(clean)
            mml_clean = re.sub(r'&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)', '&amp;', mml)
            xslt = etree.XSLT(etree.parse(xslt_file))
            doc = etree.fromstring(mml_clean)
            res = xslt(doc).getroot()
            if res.tag == "{%s}oMath" % M_NS:
                return copy.deepcopy(res)
            om = res.find(".//{%s}oMath" % M_NS)
            if om is not None:
                return copy.deepcopy(om)
    except Exception:
        pass

    try:
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, "eq.md")
            out = os.path.join(td, "eq.docx")
            with open(src, "w", encoding="utf-8") as f:
                f.write(f"${clean}$\n")
            subprocess.run(["pandoc", src, "-f", "markdown", "-o", out], check=True, capture_output=True, timeout=15)
            import zipfile
            xml = zipfile.ZipFile(out).read("word/document.xml")
            root = etree.fromstring(xml)
            om = root.find(".//{%s}oMath" % M_NS)
            if om is not None:
                return copy.deepcopy(om)
    except Exception:
        pass

    om = etree.Element("{%s}oMath" % M_NS, nsmap={"m": M_NS})
    r = etree.SubElement(om, "{%s}r" % M_NS)
    t = etree.SubElement(r, "{%s}t" % M_NS)
    t.text = clean
    return om


def add_equation_paragraph(doc, latex: str, eq_num: Optional[Any] = None):
    """Menambahkan paragraf persamaan matematika di tengah dengan nomor rata kanan."""
    p = doc.add_paragraph()
    fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=6, after=6, line=1.0, first=0)
    add_multi_tab_stops(p, [
        (TEXT_WIDTH_TWIPS // 2, "center", "none"),
        (TEXT_WIDTH_TWIPS, "right", "none"),
    ])

    r_tab_center = p.add_run("\t")
    fmt_run(r_tab_center, size=12)

    omml_elem = latex_to_omml(latex)
    p._p.append(omml_elem)

    if eq_num is not None:
        r_tab_right = p.add_run("\t")
        fmt_run(r_tab_right, size=12)
        num_str = str(eq_num).strip("()")
        r_num = p.add_run(f"({num_str})")
        fmt_run(r_num, size=12)


# -----------------------------------------------------------------------------
# ALGORITMA PIRAMIDA TERBALIK (SEGITIGA KE BAWAH) UNTUK JUDUL
# -----------------------------------------------------------------------------
def format_inverted_pyramid(title: str) -> List[str]:
    """
    Memecah kalimat judul laporan agar membentuk piramida terbalik (segitiga ke bawah)
    dengan jumlah karakter baris atas > baris tengah > baris bawah.
    """
    words = title.strip().split()
    n = len(words)
    if n <= 4:
        return [title.strip()]

    def line_len(w_slice):
        return len(strip_markdown(" ".join(w_slice)))

    if n <= 9:
        best_split = None
        best_score = 1e9
        for i in range(1, n):
            l1 = line_len(words[:i])
            l2 = line_len(words[i:])
            if l1 >= l2 and l1 <= 58:
                score = (l1 - l2) * 0.5 + abs(l1 - l2 * 1.4)
                if score < best_score:
                    best_score = score
                    best_split = i
        if best_split:
            return [" ".join(words[:best_split]), " ".join(words[best_split:])]

    best_splits = None
    best_score = 1e9
    for i in range(2, n - 1):
        l1 = line_len(words[:i])
        if l1 > 62 or l1 < 25:
            continue
        for j in range(i + 1, n):
            l2 = line_len(words[i:j])
            l3 = line_len(words[j:])
            if l1 > l2 >= l3 and l3 >= 6:
                diff1 = l1 - l2
                diff2 = l2 - l3
                score = abs(diff1 - 10) + abs(diff2 - 10) + (l1 - l3) * 0.2
                if score < best_score:
                    best_score = score
                    best_splits = (i, j)

    if best_splits:
        i, j = best_splits
        return [" ".join(words[:i]), " ".join(words[i:j]), " ".join(words[j:])]

    best_splits = None
    best_score = 1e9
    for i in range(2, n - 2):
        l1 = line_len(words[:i])
        if l1 > 64:
            continue
        for j in range(i + 1, n - 1):
            l2 = line_len(words[i:j])
            if l1 <= l2:
                continue
            for k in range(j + 1, n):
                l3 = line_len(words[j:k])
                l4 = line_len(words[k:])
                if l2 > l3 >= l4 and l4 >= 5:
                    score = abs((l1 - l2) - 8) + abs((l2 - l3) - 8) + abs((l3 - l4) - 8)
                    if score < best_score:
                        best_score = score
                        best_splits = (i, j, k)
    if best_splits:
        i, j, k = best_splits
        return [" ".join(words[:i]), " ".join(words[i:j]), " ".join(words[j:k]), " ".join(words[k:])]

    chunk = max(1, n // 3)
    return [" ".join(words[:chunk]), " ".join(words[chunk:2 * chunk]), " ".join(words[2 * chunk:])]


# -----------------------------------------------------------------------------
# GEOMETRI SECTION & PENOMORAN HALAMAN TENGAH BAWAH (HIDE DI HALAMAN AWAL BAB)
# -----------------------------------------------------------------------------
def setup_page_geometry(section):
    section.page_width = Twips(PAGE_WIDTH_TWIPS)
    section.page_height = Twips(PAGE_HEIGHT_TWIPS)
    section.left_margin = Twips(MARGIN_LEFT_TWIPS)
    section.top_margin = Twips(MARGIN_TOP_TWIPS)
    section.right_margin = Twips(MARGIN_RIGHT_TWIPS)
    section.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)
    section.header_distance = Twips(HEADER_FOOTER_DIST_TWIPS)
    section.footer_distance = Twips(HEADER_FOOTER_DIST_TWIPS)
    section.gutter = Twips(0)


def _clear_hf(hf):
    hf.is_linked_to_previous = False
    for idx in range(len(hf.paragraphs) - 1, 0, -1):
        p_el = hf.paragraphs[idx]._element
        p_el.getparent().remove(p_el)
    if hf.paragraphs:
        p0 = hf.paragraphs[0]
        p0.text = ""
        fmt_par(p0, before=0, after=0, line=1.0, left=0, first=0)


def clear_section_headers_footers(section):
    """Mengosongkan mutlak seluruh header/footer dan menghapus nomor halaman (untuk Cover)."""
    section.different_first_page_header_footer = True
    for part in (
        section.header,
        section.first_page_header,
        section.footer,
        section.first_page_footer,
    ):
        _clear_hf(part)
    for elem in section._sectPr.xpath('w:pgNumType'):
        section._sectPr.remove(elem)


def setup_page_numbering(section, fmt: str = "decimal", start_num: Optional[int] = None,
                         position: str = "bottom_center", different_first_page: bool = False,
                         left_header_text: Optional[str] = None):
    """
    Menata nomor halaman bebas duplikasi:
    - Default `bottom_center`: nomor halaman di Footer tengah bawah (`PAGE` field).
    - Header dikosongkan mutlak (kecuali `left_header_text` opsional pada Lampiran).
    - `different_first_page=True` menyembunyikan nomor halaman di halaman pertama setiap BAB.
    - Mendukung `fmt="lowerRoman"` (i, ii, iii...) dan `fmt="decimal"` (1, 2, 3...).
    """
    ns = nsdecls('w')
    _clear_hf(section.header)
    _clear_hf(section.footer)
    _clear_hf(section.first_page_header)
    _clear_hf(section.first_page_footer)

    section.different_first_page_header_footer = bool(different_first_page)

    for elem in section._sectPr.xpath('w:pgNumType'):
        section._sectPr.remove(elem)

    if start_num is not None:
        pg_xml = parse_xml(f'<w:pgNumType {ns} w:fmt="{fmt}" w:start="{start_num}"/>')
        section._sectPr.append(pg_xml)
    elif fmt is not None:
        pg_xml = parse_xml(f'<w:pgNumType {ns} w:fmt="{fmt}"/>')
        section._sectPr.append(pg_xml)

    if left_header_text:
        p_hl = section.header.paragraphs[0]
        p_hl.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r_left = p_hl.add_run(left_header_text)
        fmt_run(r_left, size=11, bold=True)

    if position == "top_right":
        p = section.header.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if left_header_text:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_tab_stop(p, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="none")
            p.add_run("\t")
    else:
        p = section.footer.paragraphs[0]
        p.style = section._document_part.document.styles["Footer"] if hasattr(section, "_document_part") else p.style
        fmt_par(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0, left=0, first=0)

    add_word_field(p, instr_text="PAGE", cached_text="1", size=12, bold=False, italic=False, color="000000", dirty=False)


def setup_page_number_header(section, fmt="decimal", start_num=None, align=WD_ALIGN_PARAGRAPH.CENTER,
                             different_first_page=False, left_header_text=None):
    """Alias kompatibilitas yang meneruskan ke penomoran tengah bawah standar baru."""
    setup_page_numbering(
        section,
        fmt=fmt,
        start_num=start_num,
        position="bottom_center",
        different_first_page=different_first_page,
        left_header_text=left_header_text,
    )


# -----------------------------------------------------------------------------
# TABEL AKADEMIK TIGA GARIS (FORMAL ACADEMIC THREE-LINE TABLE)
# -----------------------------------------------------------------------------
def set_cell_background(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    insert_ordered(tcPr, shd, TCPR_ORDER)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    insert_ordered(tcPr, tcMar, TCPR_ORDER)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    sides = []
    for side, sz in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if sz is None:
            sides.append(f'<w:{side} w:val="none"/>')
        else:
            sides.append(f'<w:{side} w:val="single" w:sz="{sz}" w:space="0" w:color="000000"/>')
    xml_str = f'<w:tcBorders {nsdecls("w")}>{"".join(sides)}</w:tcBorders>'
    insert_ordered(tcPr, parse_xml(xml_str), TCPR_ORDER)


def add_academic_table(doc, headers: List[str], rows: List[List[str]],
                       col_widths: Optional[List[int]] = None,
                       caption: Optional[str] = None,
                       table_num: Optional[int] = None,
                       source: Optional[str] = None,
                       ref_state: Optional[DocRefState] = None,
                       custom_id: Optional[str] = None):
    num_cols = len(headers)
    if not num_cols:
        return

    if ref_state is None:
        ref_state = DocRefState()

    # 1. Judul tabel di atas tabel memakai Caption style + SEQ Tabel
    if caption:
        add_caption_paragraph(
            doc,
            label="Tabel",
            caption_text=caption,
            ref_state=ref_state,
            explicit_num=table_num,
            custom_id=custom_id,
            align=WD_ALIGN_PARAGRAPH.LEFT,
            before=10,
            after=4,
            keep_next=True,
            caption_bold=False,
            use_caption_style=True,
            default_size=None,
        )

    # 2. Hitung lebar kolom pas area cetak (7937 twips)
    if not col_widths or len(col_widths) != num_cols:
        col_w = int(TEXT_WIDTH_TWIPS / num_cols)
        final_widths = [col_w] * num_cols
        final_widths[-1] = TEXT_WIDTH_TWIPS - sum(final_widths[:-1])
    else:
        tot = sum(col_widths)
        scale = TEXT_WIDTH_TWIPS / tot if tot > 0 else 1.0
        final_widths = [int(w * scale) for w in col_widths]
        final_widths[-1] = TEXT_WIDTH_TWIPS - sum(final_widths[:-1])

    # 3. Inisialisasi tabel Word dengan fixed layout & tblGrid
    tbl = doc.add_table(rows=len(rows) + 1, cols=num_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    tblPr = tbl._tbl.tblPr
    insert_ordered(tblPr, parse_xml(f'<w:tblW {nsdecls("w")} w:w="{TEXT_WIDTH_TWIPS}" w:type="dxa"/>'), TBLPR_ORDER)
    insert_ordered(tblPr, parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'), TBLPR_ORDER)

    tbl_borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/>'
        f'<w:insideV w:val="none"/><w:left w:val="none"/><w:right w:val="none"/>'
        f'</w:tblBorders>'
    )
    insert_ordered(tblPr, tbl_borders, TBLPR_ORDER)

    for ex_grid in tbl._tbl.findall(W("tblGrid")):
        tbl._tbl.remove(ex_grid)
    grid = OxmlElement("w:tblGrid")
    for w_val in final_widths:
        gc = OxmlElement("w:gridCol")
        gc.set(W("w"), str(w_val))
        grid.append(gc)
    tbl._tbl.insert(1, grid)

    # 4. Baris Header
    hdr_row = tbl.rows[0]
    hdr_trPr = hdr_row._tr.get_or_add_trPr()
    hdr_trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    hdr_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

    for idx, (cell, text) in enumerate(zip(hdr_row.cells, headers)):
        cell.width = Twips(final_widths[idx])
        set_cell_background(cell, "F1F5F9")
        set_cell_margins(cell, top=100, bottom=100, left=140, right=140)
        set_cell_borders(cell, top=8, bottom=8, left=None, right=None)
        p = cell.paragraphs[0]
        fmt_par(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=2, line=1.0, left=0, first=0)
        append_markdown_text(p, text, default_size=10, default_bold=True)

    # 5. Baris Isi (Zebra Striping)
    num_data_rows = len(rows)
    for r_idx, row_data in enumerate(rows):
        row = tbl.rows[r_idx + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_last_row = (r_idx == num_data_rows - 1)
        bg_color = "F8FAFC" if (r_idx % 2 == 1) else "FFFFFF"

        for c_idx in range(num_cols):
            cell = row.cells[c_idx]
            cell.width = Twips(final_widths[c_idx])
            if bg_color != "FFFFFF":
                set_cell_background(cell, bg_color)
            set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
            b_border = 8 if is_last_row else None
            set_cell_borders(cell, top=None, bottom=b_border, left=None, right=None)

            cell_val = str(row_data[c_idx]) if c_idx < len(row_data) else ""
            p = cell.paragraphs[0]

            is_numeric = bool(re.match(r'^-?[\d.,%/\s–-]+$', cell_val.strip()))
            align = WD_ALIGN_PARAGRAPH.CENTER if is_numeric or len(cell_val) <= 5 else WD_ALIGN_PARAGRAPH.LEFT
            fmt_par(p, align=align, before=2, after=2, line=1.15, left=0, first=0)
            append_markdown_text(p, cell_val, default_size=9.5, default_bold=False)

    # 6. Catatan sumber tabel jika ada
    if source:
        p_src = doc.add_paragraph()
        fmt_par(p_src, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=8, line=1.0, left=0, first=0)
        r_lbl = p_src.add_run("Sumber: ")
        fmt_run(r_lbl, size=9.5, italic=True)
        append_markdown_text(p_src, source, default_size=9.5, default_italic=True)


# -----------------------------------------------------------------------------
# GAMBAR DENGAN CAPTION NATIVE (SEQ + BOOKMARK)
# -----------------------------------------------------------------------------
def add_academic_figure(doc, image_path: str, caption: str,
                        fig_num: Optional[int] = None,
                        max_width_cm: float = 13.5,
                        max_height_cm: float = 16.0,
                        ref_state: Optional[DocRefState] = None,
                        custom_id: Optional[str] = None):
    if not os.path.exists(image_path):
        print(f"[WARNING] File gambar tidak ditemukan: {image_path}")
        return

    if ref_state is None:
        ref_state = DocRefState()

    p_img = doc.add_paragraph()
    fmt_par(p_img, align=WD_ALIGN_PARAGRAPH.CENTER, before=10, after=4, line=1.0, left=0, first=0, keep_next=True)
    r_img = p_img.add_run()

    with Image.open(image_path) as im:
        w_px, h_px = im.size

    target_w_cm = min(float(max_width_cm), 13.5)
    aspect = (h_px / w_px) if w_px > 0 else 1.0
    target_h_cm = target_w_cm * aspect
    if target_h_cm > max_height_cm and target_h_cm > 0:
        target_h_cm = max_height_cm
        target_w_cm = target_h_cm / aspect

    r_img.add_picture(image_path, width=Cm(target_w_cm), height=Cm(target_h_cm))

    add_caption_paragraph(
        doc,
        label="Gambar",
        caption_text=caption,
        ref_state=ref_state,
        explicit_num=fig_num,
        custom_id=custom_id,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        before=2,
        after=12,
        keep_next=False,
        caption_bold=False,
        use_caption_style=True,
        default_size=None,
    )


def add_code_block(doc, code_text: str):
    """Menambahkan blok kode monospaced ber-shading rapi."""
    p_code = doc.add_paragraph()
    fmt_par(p_code, align=WD_ALIGN_PARAGRAPH.LEFT, before=6, after=6, line=1.05, left=280, right=280, first=0, keep_lines=True)
    pPr = p_code._p.get_or_add_pPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>')
    insert_ordered(pPr, shd, PPR_ORDER)
    bdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/>'
        f'<w:left w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>'
        f'<w:right w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>'
        f'</w:pBdr>'
    )
    insert_ordered(pPr, bdr, PPR_ORDER)
    r_c = p_code.add_run(code_text.rstrip("\n"))
    fmt_run(r_c, size=9.0, bold=False, italic=False, color="0F172A", font_name="Consolas")


# -----------------------------------------------------------------------------
# DAFTAR PUSTAKA (APA STYLE)
# -----------------------------------------------------------------------------
def add_apa_reference(doc, citation_text: str):
    p = doc.add_paragraph()
    fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=6, line=1.0, left=HANGING_INDENT_TWIPS, hanging=HANGING_INDENT_TWIPS)
    append_markdown_text(p, citation_text, default_size=12, default_bold=False)


# -----------------------------------------------------------------------------
# PEMBUAT HALAMAN SAMPUL (COVER) PRESISI
# -----------------------------------------------------------------------------
def build_cover_page(doc, data: Dict[str, Any], logo_path: str):
    title = data.get("title", "JUDUL LAPORAN AKADEMIK")
    title_lines = data.get("title_lines") or format_inverted_pyramid(title)
    doc_type = data.get("doc_type", "LAPORAN KERJA PRAKTIK").upper()
    authors = data.get("authors", [])
    institution = data.get("institution", {})

    p_title = doc.add_paragraph()
    fmt_par(p_title, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12, line=1.15, keep_next=True, snap_to_grid=False)

    for idx, line in enumerate(title_lines):
        if idx > 0:
            r_br = p_title.add_run()
            r_br._r.append(parse_xml(f'<w:br {nsdecls("w")}/>'))
        append_markdown_text(p_title, line.upper(), default_size=12, default_bold=True)

    p_dt = doc.add_paragraph()
    fmt_par(p_dt, align=WD_ALIGN_PARAGRAPH.CENTER, before=10, after=14, line=1.15, keep_next=True, snap_to_grid=False)
    r_dt = p_dt.add_run(doc_type)
    fmt_run(r_dt, size=12, bold=True)

    p_logo = doc.add_paragraph()
    fmt_par(p_logo, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=14, line=1.0, keep_next=True, snap_to_grid=False)
    logo_exists = os.path.exists(logo_path)
    if logo_exists:
        r_logo = p_logo.add_run()
        r_logo.add_picture(logo_path, width=Cm(5.0), height=Cm(5.0))
    else:
        r_missing = p_logo.add_run("[LOGO UNIVERSITAS JENDERAL SOEDIRMAN]")
        fmt_run(r_missing, size=11, bold=True, italic=True)

    p_oleh = doc.add_paragraph()
    fmt_par(p_oleh, align=WD_ALIGN_PARAGRAPH.CENTER, before=8, after=2, line=1.15, keep_next=True, snap_to_grid=False)
    r_oleh = p_oleh.add_run("Oleh:")
    fmt_run(r_oleh, size=12, bold=True)

    for author in authors:
        p_a = doc.add_paragraph()
        fmt_par(p_a, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=1, line=1.15, keep_next=True, snap_to_grid=False)
        r_name = p_a.add_run(author.get("name", "").upper())
        fmt_run(r_name, size=12, bold=True)

        p_nim = doc.add_paragraph()
        fmt_par(p_nim, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=4, line=1.15, keep_next=True, snap_to_grid=False)
        r_nim = p_nim.add_run(author.get("nim", ""))
        fmt_run(r_nim, size=12, bold=False)

    ministry = institution.get("ministry", "KEMENTERIAN PENDIDIKAN TINGGI, SAINS, DAN TEKNOLOGI").upper()
    university = institution.get("university", "UNIVERSITAS JENDERAL SOEDIRMAN").upper()
    faculty = institution.get("faculty", "FAKULTAS TEKNIK").upper()
    dept_raw = institution.get("department", "JURUSAN INFORMATIKA PURBALINGGA").upper()
    city_raw = institution.get("city", data.get("city", "PURBALINGGA")).upper()
    year = str(institution.get("year", "2026"))

    inst_lines = [ministry, university, faculty]
    if "PURBALINGGA" in dept_raw:
        inst_lines.append(dept_raw)
    else:
        inst_lines.append(dept_raw)
        if city_raw:
            inst_lines.append(city_raw)
    inst_lines.append(year)

    budget = 240.0
    budget -= len(title_lines) * 14.0
    budget -= max(1, len(authors)) * 32.0
    budget -= max(0, len(inst_lines) - 4) * 14.0
    if not logo_exists:
        budget += 110.0

    gap_bottom = max(18, min(120, int(budget - 25.0)))

    for idx, iline in enumerate(inst_lines):
        p_i = doc.add_paragraph()
        space_top = gap_bottom if idx == 0 else 1
        fmt_par(p_i, align=WD_ALIGN_PARAGRAPH.CENTER, before=space_top, after=0, line=1.15, keep_next=(idx < len(inst_lines) - 1), snap_to_grid=False)
        r_i = p_i.add_run(iline)
        fmt_run(r_i, size=12, bold=True)


def build_lab_header_block(doc, data: Dict[str, Any]):
    """Membuat header box formal di atas halaman 1 untuk Laporan Praktikum / Panduan Teknis Modular."""
    title = data.get("title", "LAPORAN PRAKTIKUM")
    doc_type = data.get("doc_type", "LAPORAN PRAKTIKUM").upper()
    course = data.get("course", "")
    authors = data.get("authors", [])
    date_str = data.get("date", "")

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl._tbl.tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{TEXT_WIDTH_TWIPS}" w:type="dxa"/>'))
    cell = tbl.rows[0].cells[0]
    cell.width = Twips(TEXT_WIDTH_TWIPS)
    set_cell_background(cell, "F8FAFC")
    set_cell_margins(cell, top=140, bottom=140, left=180, right=180)
    set_cell_borders(cell, top=12, bottom=12, left=None, right=None)

    p0 = cell.paragraphs[0]
    fmt_par(p0, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=2, line=1.15)
    meta_top = f"{doc_type}" + (f"  |  {course.upper()}" if course else "") + (f"  |  {date_str}" if date_str else "")
    r_m = p0.add_run(meta_top)
    fmt_run(r_m, size=10, bold=True, color="475569")

    p1 = cell.add_paragraph()
    fmt_par(p1, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=6, line=1.15)
    append_markdown_text(p1, title.upper(), default_size=12, default_bold=True)

    for author in authors:
        p_a = cell.add_paragraph()
        fmt_par(p_a, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=1, line=1.15)
        r_a = p_a.add_run(f"Nama: {author.get('name', '')}   |   NIM: {author.get('nim', '')}")
        fmt_run(r_a, size=11, bold=False)

    p_sp = doc.add_paragraph()
    fmt_par(p_sp, before=6, after=12, line=1.0)


# -----------------------------------------------------------------------------
# PEMBUAT HALAMAN PELENGKAP AWAL (PRELIMINARY PAGES)
# -----------------------------------------------------------------------------
def _add_prelim_heading(doc, text: str):
    p_h = doc.add_paragraph(style="Heading 1")
    fmt_par(p_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=18, line=1.5, left=0, first=0, keep_next=True)
    append_markdown_text(p_h, text.upper(), default_size=12, default_bold=True)
    return p_h


def build_statement_page(doc, data: Dict[str, Any]):
    _add_prelim_heading(doc, "PERNYATAAN KEASLIAN")

    authors = data.get("authors", [{}])
    is_group = len(authors) > 1
    title = data.get("title", "")
    doc_type_lower = data.get("doc_type", "laporan akademik").lower()
    city = data.get("city", "Purbalingga")
    date_str = data.get("date", "01 Januari 2026")

    p1 = doc.add_paragraph()
    fmt_par(p1, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=6, line=1.5, first=0)
    r1 = p1.add_run("Kami yang bertanda tangan di bawah ini:" if is_group else "Saya yang bertanda tangan di bawah ini:")
    fmt_run(r1, size=12)

    if not is_group:
        primary_author = authors[0] if authors else {}
        author_name = primary_author.get("name", "")
        author_nim = primary_author.get("nim", "")

        p_id1 = doc.add_paragraph()
        fmt_par(p_id1, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=2, line=1.5, left=567)
        add_tab_stop(p_id1, pos_twips=2000, val="left", leader="none")
        r_id1 = p_id1.add_run(f"Nama\t: {author_name}")
        fmt_run(r_id1, size=12)

        p_id2 = doc.add_paragraph()
        fmt_par(p_id2, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=6, line=1.5, left=567)
        add_tab_stop(p_id2, pos_twips=2000, val="left", leader="none")
        r_id2 = p_id2.add_run(f"NIM\t: {author_nim}")
        fmt_run(r_id2, size=12)
    else:
        for idx, author in enumerate(authors, 1):
            p_id = doc.add_paragraph()
            fmt_par(p_id, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=2, line=1.5, left=567)
            add_tab_stop(p_id, pos_twips=1000, val="left", leader="none")
            add_tab_stop(p_id, pos_twips=4800, val="left", leader="none")
            r_num = p_id.add_run(f"{idx}.\tNama : {author.get('name', '')}\tNIM : {author.get('nim', '')}")
            fmt_run(r_num, size=12)

    p2 = doc.add_paragraph()
    fmt_par(p2, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=4, after=6, line=1.5, first=0)
    subjek = "kami" if is_group else "saya"
    r2 = p2.add_run(f"Menyatakan dengan sebenar-benarnya bahwa {doc_type_lower} {subjek} yang berjudul:")
    fmt_run(r2, size=12)

    p_jt = doc.add_paragraph()
    fmt_par(p_jt, align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=6, line=1.15)
    append_markdown_text(p_jt, title.upper(), default_size=12, default_bold=True)

    p3 = doc.add_paragraph()
    fmt_par(p3, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=6, line=1.5, first=0)
    karya = "hasil karya bersama" if is_group else "hasil karya sendiri"
    r3 = p3.add_run(f"adalah {karya} dan bukan jiplakan hasil karya orang lain.")
    fmt_run(r3, size=12)

    p4 = doc.add_paragraph()
    fmt_par(p4, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=18, line=1.5, first=0)
    sanksi = "kami bersedia menerima sanksi" if is_group else "saya bersedia menerima sanksi"
    r4 = p4.add_run(
        f"Demikian pernyataan ini {subjek} buat dengan sebenar-benarnya. Jika di kemudian hari terbukti "
        f"bahwa {doc_type_lower} {subjek} merupakan hasil jiplakan, maka {sanksi} apapun yang diberikan."
    )
    fmt_run(r4, size=12)

    p_ttd_date = doc.add_paragraph()
    fmt_par(p_ttd_date, align=WD_ALIGN_PARAGRAPH.RIGHT, before=12, after=48, line=1.0)
    r_td = p_ttd_date.add_run(f"{city}, {date_str}")
    fmt_run(r_td, size=12)

    if not is_group:
        p_ttd_name = doc.add_paragraph()
        fmt_par(p_ttd_name, align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=0, line=1.0)
        r_tn = p_ttd_name.add_run(authors[0].get("name", "") if authors else "")
        fmt_run(r_tn, size=12, bold=True, underline=True)
    else:
        for author in authors:
            p_ttd = doc.add_paragraph()
            fmt_par(p_ttd, align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=2, line=1.15)
            r_tn = p_ttd.add_run(f"{author.get('name', '')} (NIM. {author.get('nim', '')})")
            fmt_run(r_tn, size=11, bold=True)


def _normalize_supervisor(val: Any, default_role: str) -> Optional[Dict[str, str]]:
    if not val:
        return None
    if isinstance(val, str):
        return {"role": default_role, "name": val.strip(), "nip": ""}
    if isinstance(val, dict):
        name = str(val.get("name", "")).strip()
        if not name and not val.get("role"):
            return None
        return {
            "role": str(val.get("role", default_role)),
            "name": name,
            "nip": str(val.get("nip", "")).strip(),
        }
    return None


def build_approval_page(doc, data: Dict[str, Any]):
    p_h = doc.add_paragraph(style="Heading 1")
    fmt_par(p_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6, line=1.5, left=0, first=0, keep_next=True)
    r_h = p_h.add_run("LEMBAR PENGESAHAN")
    fmt_run(r_h, size=12, bold=True)

    doc_type = data.get("doc_type", "LAPORAN AKADEMIK").upper()
    title = data.get("title", "")
    authors = data.get("authors", [{}])
    approval_date = data.get("approval_date", "........................ 2026")
    supervisors = data.get("supervisors", {}) or {}

    p_dt = doc.add_paragraph()
    fmt_par(p_dt, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12, line=1.15, keep_next=True)
    r_dt = p_dt.add_run(doc_type)
    fmt_run(r_dt, size=12, bold=True)

    p_t = doc.add_paragraph()
    fmt_par(p_t, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=18, line=1.15, keep_next=True)
    append_markdown_text(p_t, title.upper(), default_size=12, default_bold=True)

    p_by = doc.add_paragraph()
    fmt_par(p_by, align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=2, line=1.15)
    r_by = p_by.add_run("Disusun oleh:")
    fmt_run(r_by, size=12)

    for idx, author in enumerate(authors):
        p_an = doc.add_paragraph()
        fmt_par(p_an, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=1, line=1.15)
        r_an = p_an.add_run(author.get("name", ""))
        fmt_run(r_an, size=12, bold=True)

        p_aim = doc.add_paragraph()
        space_after = 16 if idx == len(authors) - 1 else 4
        fmt_par(p_aim, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=space_after, line=1.15)
        r_aim = p_aim.add_run(author.get("nim", ""))
        fmt_run(r_aim, size=12)

    p_app = doc.add_paragraph()
    fmt_par(p_app, align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=2, line=1.15)
    r_app = p_app.add_run("Diterima dan disetujui")
    fmt_run(r_app, size=12)

    p_dt_app = doc.add_paragraph()
    fmt_par(p_dt_app, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=18, line=1.15)
    r_dt_app = p_dt_app.add_run(f"pada tanggal: {approval_date}")
    fmt_run(r_dt_app, size=12)

    spv1 = _normalize_supervisor(supervisors.get("supervisor1"), "Dosen Pembimbing,")
    spv2 = _normalize_supervisor(supervisors.get("supervisor2"), "Pembimbing Lapangan,")
    head_dept = _normalize_supervisor(supervisors.get("head_of_department"), "Ketua Jurusan Informatika,")

    if spv1 and spv2:
        tbl_app = doc.add_table(rows=3, cols=2)
        tbl_app.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_app._tbl.tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{TEXT_WIDTH_TWIPS}" w:type="dxa"/>'))

        for cell in tbl_app._cells:
            set_cell_borders(cell, top=None, bottom=None, left=None, right=None)

        p_r1 = tbl_app.rows[0].cells[0].paragraphs[0]
        fmt_par(p_r1, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        append_markdown_text(p_r1, spv1["role"], default_size=12, default_bold=False)

        p_r2 = tbl_app.rows[0].cells[1].paragraphs[0]
        fmt_par(p_r2, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        append_markdown_text(p_r2, spv2["role"], default_size=12, default_bold=False)

        p_sp1 = tbl_app.rows[1].cells[0].paragraphs[0]
        fmt_par(p_sp1, align=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=0, line=1.0)

        p_sp2 = tbl_app.rows[1].cells[1].paragraphs[0]
        fmt_par(p_sp2, align=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=0, line=1.0)

        p_n1 = tbl_app.rows[2].cells[0].paragraphs[0]
        fmt_par(p_n1, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        r_n1 = p_n1.add_run(spv1["name"] or "........................................")
        fmt_run(r_n1, size=12, bold=True, underline=True)
        if spv1["nip"]:
            r_nip1 = p_n1.add_run(f"\nNIP. {spv1['nip']}")
            fmt_run(r_nip1, size=11)

        p_n2 = tbl_app.rows[2].cells[1].paragraphs[0]
        fmt_par(p_n2, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        r_n2 = p_n2.add_run(spv2["name"] or "........................................")
        fmt_run(r_n2, size=12, bold=True, underline=True)
        if spv2["nip"]:
            r_nip2 = p_n2.add_run(f"\nNIP. {spv2['nip']}")
            fmt_run(r_nip2, size=11)
    elif spv1:
        p_r1 = doc.add_paragraph()
        fmt_par(p_r1, align=WD_ALIGN_PARAGRAPH.CENTER, before=12, after=0, line=1.0)
        append_markdown_text(p_r1, spv1["role"], default_size=12, default_bold=False)

        p_sp1 = doc.add_paragraph()
        fmt_par(p_sp1, align=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=0, line=1.0)

        p_n1 = doc.add_paragraph()
        fmt_par(p_n1, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        r_n1 = p_n1.add_run(spv1["name"] or "........................................")
        fmt_run(r_n1, size=12, bold=True, underline=True)
        if spv1["nip"]:
            r_nip1 = p_n1.add_run(f"\nNIP. {spv1['nip']}")
            fmt_run(r_nip1, size=11)

    if head_dept and head_dept["name"]:
        p_mengetahui = doc.add_paragraph()
        fmt_par(p_mengetahui, align=WD_ALIGN_PARAGRAPH.CENTER, before=24, after=0, line=1.0)
        r_m = p_mengetahui.add_run("Mengetahui,\n")
        fmt_run(r_m, size=12)
        r_m_role = p_mengetahui.add_run(head_dept["role"])
        fmt_run(r_m_role, size=12)

        p_sp_m = doc.add_paragraph()
        fmt_par(p_sp_m, align=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=0, line=1.0)

        p_m_name = doc.add_paragraph()
        fmt_par(p_m_name, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        r_mn = p_m_name.add_run(head_dept["name"])
        fmt_run(r_mn, size=12, bold=True, underline=True)
        if head_dept["nip"]:
            r_mn_nip = p_m_name.add_run(f"\nNIP. {head_dept['nip']}")
            fmt_run(r_mn_nip, size=11)


def build_preface_page(doc, data: Dict[str, Any]):
    _add_prelim_heading(doc, "KATA PENGANTAR")

    preface_paragraphs = data.get("preface", [])
    for p_text in preface_paragraphs:
        p = doc.add_paragraph()
        fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=6, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
        append_markdown_text(p, p_text, default_size=12)

    city = data.get("city", "Purbalingga")
    date_str = data.get("date", "2026")
    p_cl = doc.add_paragraph()
    fmt_par(p_cl, align=WD_ALIGN_PARAGRAPH.RIGHT, before=18, after=24, line=1.15)
    r_cl = p_cl.add_run(f"{city}, {date_str}\n\n\nPenulis")
    fmt_run(r_cl, size=12)


def build_abstract_page(doc, data: Dict[str, Any]):
    abstract_text = data.get("abstract", "")
    keywords = data.get("keywords", [])
    if not abstract_text:
        return

    _add_prelim_heading(doc, "ABSTRAK")

    title = data.get("title", "")
    p_t = doc.add_paragraph()
    fmt_par(p_t, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12, line=1.15)
    append_markdown_text(p_t, title.upper(), default_size=12, default_bold=True)

    p_abs = doc.add_paragraph()
    fmt_par(p_abs, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=12, line=1.0, first=FIRST_LINE_INDENT_TWIPS)
    append_markdown_text(p_abs, abstract_text, default_size=11)

    if keywords:
        p_kw = doc.add_paragraph()
        fmt_par(p_kw, align=WD_ALIGN_PARAGRAPH.LEFT, before=6, after=18, line=1.0)
        r_kw_lbl = p_kw.add_run("Kata Kunci: ")
        fmt_run(r_kw_lbl, size=11, bold=True, italic=True)
        r_kw_val = p_kw.add_run("; ".join(keywords))
        fmt_run(r_kw_val, size=11, italic=True)


def build_abstract_en_page(doc, data: Dict[str, Any]):
    abstract_en = data.get("abstract_en", "")
    keywords_en = data.get("keywords_en", [])
    if not abstract_en:
        return

    _add_prelim_heading(doc, "ABSTRACT")

    title_en = data.get("title_en") or data.get("title", "")
    if title_en:
        p_t = doc.add_paragraph()
        fmt_par(p_t, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12, line=1.15)
        append_markdown_text(p_t, title_en.upper(), default_size=12, default_bold=True, default_italic=True)

    p_abs = doc.add_paragraph()
    fmt_par(p_abs, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=12, line=1.0, first=FIRST_LINE_INDENT_TWIPS)
    append_markdown_text(p_abs, abstract_en, default_size=11, default_italic=True)

    if keywords_en:
        p_kw = doc.add_paragraph()
        fmt_par(p_kw, align=WD_ALIGN_PARAGRAPH.LEFT, before=6, after=18, line=1.0)
        r_kw_lbl = p_kw.add_run("Keywords: ")
        fmt_run(r_kw_lbl, size=11, bold=True, italic=True)
        r_kw_val = p_kw.add_run("; ".join(keywords_en))
        fmt_run(r_kw_val, size=11, italic=True)


def build_toc_page(doc, toc_entries: Optional[List[Dict[str, Any]]] = None, title: str = "DAFTAR ISI"):
    """Membangun halaman Daftar Isi / Tabel / Gambar / Lampiran memakai native Word TOC field."""
    _add_prelim_heading(doc, title)

    upper_t = title.upper()
    if "GAMBAR" in upper_t:
        add_toc_field(doc, 'TOC \\h \\z \\c "Gambar"')
    elif "TABEL" in upper_t:
        add_toc_field(doc, 'TOC \\h \\z \\c "Tabel"')
    elif "LAMPIRAN" in upper_t:
        add_toc_field(doc, 'TOC \\h \\z \\c "Lampiran"')
    else:
        add_toc_field(doc, 'TOC \\o "1-3" \\h \\z \\u')


# -----------------------------------------------------------------------------
# PRA-PINDAI REFERENSI GAMBAR / TABEL / LAMPIRAN
# -----------------------------------------------------------------------------
def _prescan_json_refs(data: Dict[str, Any]) -> DocRefState:
    state = DocRefState()
    fig_counter = 0
    tab_counter = 0
    app_counter = 0

    for chapter in data.get("chapters", []):
        items = list(chapter.get("content", []))
        for sec in chapter.get("sections", []):
            if sec.get("table"):
                items.append({"type": "table", **sec["table"]})
            if sec.get("figure"):
                items.append({"type": "figure", **sec["figure"]})
        for it in items:
            t = it.get("type", "paragraph")
            if t in ("figure", "mermaid"):
                num = int(it["fig_num"]) if it.get("fig_num") is not None else (fig_counter + 1)
                fig_counter = max(fig_counter, num)
                state.valid_nums["Gambar"].add(num)
                if it.get("id"):
                    state.id_to_bookmark[it["id"]] = (make_bookmark_name("Gambar", num), f"Gambar {num}")
            elif t == "table":
                num = int(it["table_num"]) if it.get("table_num") is not None else (tab_counter + 1)
                tab_counter = max(tab_counter, num)
                state.valid_nums["Tabel"].add(num)
                if it.get("id"):
                    state.id_to_bookmark[it["id"]] = (make_bookmark_name("Tabel", num), f"Tabel {num}")

    for app in data.get("appendices", []):
        app_counter += 1
        m_num = re.search(r'(\d+)', str(app.get("num", "")))
        num = int(m_num.group(1)) if m_num else app_counter
        state.valid_nums["Lampiran"].add(num)
        if app.get("id"):
            state.id_to_bookmark[app["id"]] = (make_bookmark_name("Lampiran", num), f"Lampiran {num}")
        for it in app.get("content", []):
            t = it.get("type", "paragraph")
            if t in ("figure", "mermaid"):
                num_f = int(it["fig_num"]) if it.get("fig_num") is not None else (fig_counter + 1)
                fig_counter = max(fig_counter, num_f)
                state.valid_nums["Gambar"].add(num_f)
            elif t == "table":
                num_t = int(it["table_num"]) if it.get("table_num") is not None else (tab_counter + 1)
                tab_counter = max(tab_counter, num_t)
                state.valid_nums["Tabel"].add(num_t)

    return state


def _prescan_md_refs(lines: List[str]) -> DocRefState:
    state = DocRefState()
    fig_counter = 0
    tab_counter = 0
    app_counter = 0
    in_code = False
    code_buf: List[str] = []

    for idx, line in enumerate(lines):
        st = line.strip()
        if st.startswith("```"):
            if in_code:
                in_code = False
                code_txt = "\n".join(code_buf)
                if any(k in code_txt for k in ['graph TD', 'graph LR', 'classDiagram', 'erDiagram', 'sequenceDiagram', 'flowchart TD', 'flowchart LR']):
                    fig_counter += 1
                    state.valid_nums["Gambar"].add(fig_counter)
                code_buf = []
            else:
                in_code = True
                code_buf = []
            continue
        if in_code:
            code_buf.append(line)
            continue

        if re.match(r'^!\[.*?\]\((.+?)\)', st):
            fig_counter += 1
            state.valid_nums["Gambar"].add(fig_counter)
        elif re.match(r'^(\*\*)?(Tabel)\s+(\d+)[\.\:]', st, re.I):
            m_t = re.match(r'^(\*\*)?Tabel\s+(\d+)', st, re.I)
            num_t = int(m_t.group(2)) if m_t else (tab_counter + 1)
            tab_counter = max(tab_counter, num_t)
            state.valid_nums["Tabel"].add(num_t)
        elif st.startswith('|') and st.endswith('|'):
            if idx == 0 or not (lines[idx - 1].strip().startswith('|') and lines[idx - 1].strip().endswith('|')):
                # Tabel baru tanpa caption eksplisit sebelumnya -> tetap hitung jika perlu
                pass
        elif re.match(r'^#+\s+Lampiran\s+(\d+)', st, re.I):
            m_a = re.match(r'^#+\s+Lampiran\s+(\d+)', st, re.I)
            num_a = int(m_a.group(1)) if m_a else (app_counter + 1)
            app_counter = max(app_counter, num_a)
            state.valid_nums["Lampiran"].add(num_a)

    return state


def _resolve_logo_path(logo_path: Optional[str]) -> str:
    if logo_path and os.path.exists(logo_path):
        return logo_path
    base_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(base_dir, "..", "assets", "unsoed_logo.png"),
        os.path.join(base_dir, "..", "..", "assets", "unsoed_logo.png"),
        os.path.join(base_dir, "assets", "unsoed_logo.png"),
        os.path.join("assets", "unsoed_logo.png"),
        os.path.join(base_dir, "unsoed_logo.png"),
        "unsoed_logo.png",
    ]
    return next((c for c in candidates if os.path.exists(c)), "unsoed_logo.png")


def _resolve_asset_path(rel_or_abs: str, base_dir: Optional[str] = None) -> str:
    if not rel_or_abs:
        return rel_or_abs
    if os.path.isabs(rel_or_abs) or os.path.exists(rel_or_abs):
        return rel_or_abs
    if base_dir:
        cand = os.path.join(base_dir, rel_or_abs)
        if os.path.exists(cand):
            return cand
    repo_root = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    cand2 = os.path.join(repo_root, rel_or_abs)
    if os.path.exists(cand2):
        return cand2
    return rel_or_abs


def _add_chapter_heading(doc, ch_num: str, ch_title: str, modular_mode: bool):
    if not (ch_num or ch_title):
        return
    p_ch = doc.add_paragraph(style="Heading 1")
    align_ch = WD_ALIGN_PARAGRAPH.LEFT if modular_mode else WD_ALIGN_PARAGRAPH.CENTER
    fmt_par(p_ch, align=align_ch, before=14 if modular_mode else 0, after=4 if modular_mode else 12,
            line=1.5, left=0, first=0, keep_next=True)
    if ch_num and ch_title:
        if modular_mode:
            r1 = p_ch.add_run(f"{ch_num.upper()}. ")
            fmt_run(r1, size=12, bold=True)
            r2 = p_ch.add_run(ch_title.upper())
            fmt_run(r2, size=12, bold=True)
        else:
            r1 = p_ch.add_run(ch_num.upper())
            fmt_run(r1, size=12, bold=True)
            r_br = p_ch.add_run()
            r_br._r.append(parse_xml(f'<w:br {nsdecls("w")}/>'))
            r2 = p_ch.add_run(ch_title.upper())
            fmt_run(r2, size=12, bold=True)
    elif ch_num:
        r1 = p_ch.add_run(ch_num.upper())
        fmt_run(r1, size=12, bold=True)
    else:
        r2 = p_ch.add_run(ch_title.upper())
        fmt_run(r2, size=12, bold=True)


# -----------------------------------------------------------------------------
# GENERATOR DOKUMEN BERBASIS JSON
# -----------------------------------------------------------------------------
def build_report_from_json(data: Dict[str, Any], output_path: str,
                           logo_path: Optional[str] = None,
                           base_dir: Optional[str] = None):
    doc = Document()
    logo_path = _resolve_logo_path(logo_path)

    cover_style = data.get("cover_style", "full")
    include_cover = data.get("include_cover", True)
    modular_mode = data.get("modular_mode", False) or (cover_style == "header")

    setup_document_styles(doc, modular_mode=modular_mode)
    ref_state = _prescan_json_refs(data)

    diagrams_dir = os.path.join(os.path.dirname(os.path.abspath(output_path)), "rendered_diagrams")

    # Section 0: Cover / Lab Header
    sec0 = doc.sections[0]
    setup_page_geometry(sec0)

    if include_cover and cover_style == "header":
        setup_page_numbering(sec0, fmt="decimal", start_num=1, position="bottom_center", different_first_page=False)
        build_lab_header_block(doc, data)
    elif include_cover:
        clear_section_headers_footers(sec0)
        build_cover_page(doc, data, logo_path)

    # Deteksi kebutuhan Halaman Pelengkap Awal
    has_statement = data.get("include_statement", False if modular_mode else True) and ("statement" in data or data.get("authors"))
    has_approval = data.get("include_approval", False if modular_mode else True) and bool(data.get("supervisors"))
    has_preface = bool(data.get("preface"))
    has_abstract = bool(data.get("abstract"))
    has_abstract_en = bool(data.get("abstract_en"))

    chapters = data.get("chapters", [])
    appendices = data.get("appendices", [])

    has_any_table = any(
        it.get("type") == "table"
        for ch in chapters for it in ch.get("content", [])
    ) or any(
        sec.get("table")
        for ch in chapters for sec in ch.get("sections", [])
    ) or any(
        it.get("type") == "table"
        for app in appendices for it in app.get("content", [])
    )
    has_any_figure = any(
        it.get("type") in ("figure", "mermaid")
        for ch in chapters for it in ch.get("content", [])
    ) or any(
        sec.get("figure")
        for ch in chapters for sec in ch.get("sections", [])
    ) or any(
        it.get("type") in ("figure", "mermaid")
        for app in appendices for it in app.get("content", [])
    )

    include_toc = data.get("include_toc", bool(data.get("table_of_contents")) or (not modular_mode))
    include_tables_toc = data.get("include_list_of_tables", bool(data.get("list_of_tables")) or has_any_table)
    include_figures_toc = data.get("include_list_of_figures", bool(data.get("list_of_figures")) or has_any_figure)
    include_appendices_toc = data.get("include_list_of_appendices", bool(data.get("list_of_appendices")) or bool(appendices))

    has_any_prelim = (
        has_statement or has_approval or has_preface or has_abstract or has_abstract_en
        or include_toc or include_tables_toc or include_figures_toc or include_appendices_toc
    )

    if has_any_prelim and (cover_style != "header"):
        sec_prelim = doc.add_section(WD_SECTION.NEW_PAGE)
        setup_page_geometry(sec_prelim)
        setup_page_numbering(sec_prelim, fmt="lowerRoman", start_num=1, position="bottom_center", different_first_page=False)

        first_prelim = True

        def _prelim_break():
            nonlocal first_prelim
            if not first_prelim:
                doc.add_page_break()
            first_prelim = False

        if has_statement:
            _prelim_break()
            build_statement_page(doc, data)

        if has_approval:
            _prelim_break()
            build_approval_page(doc, data)

        if has_preface:
            _prelim_break()
            build_preface_page(doc, data)

        if has_abstract:
            _prelim_break()
            build_abstract_page(doc, data)

        if has_abstract_en:
            _prelim_break()
            build_abstract_en_page(doc, data)

        if include_toc:
            _prelim_break()
            build_toc_page(doc, data.get("table_of_contents"), title="DAFTAR ISI")

        if include_tables_toc:
            _prelim_break()
            build_toc_page(doc, data.get("list_of_tables"), title="DAFTAR TABEL")

        if include_figures_toc:
            _prelim_break()
            build_toc_page(doc, data.get("list_of_figures"), title="DAFTAR GAMBAR")

        if include_appendices_toc:
            _prelim_break()
            build_toc_page(doc, data.get("list_of_appendices"), title="DAFTAR LAMPIRAN")

    # SEKSI-SEKSI BAGIAN POKOK / MODUL PRAKTIKUM
    for ch_idx, chapter in enumerate(chapters):
        if not modular_mode:
            sec_chap = doc.add_section(WD_SECTION.NEW_PAGE)
            setup_page_geometry(sec_chap)
            setup_page_numbering(
                sec_chap,
                fmt="decimal",
                start_num=1 if ch_idx == 0 else None,
                position="bottom_center",
                different_first_page=True,
            )
        else:
            if ch_idx > 0 and chapter.get("page_break", False):
                doc.add_page_break()

        _add_chapter_heading(doc, chapter.get("num", ""), chapter.get("title", ""), modular_mode)

        content_items = list(chapter.get("content", []))
        if not content_items and chapter.get("sections"):
            for sec in chapter.get("sections", []):
                if sec.get("heading"):
                    content_items.append({"type": "heading2", "text": sec["heading"]})
                for par in sec.get("paragraphs", []):
                    content_items.append({"type": "paragraph", "text": par})
                if sec.get("table"):
                    content_items.append({"type": "table", **sec["table"]})
                if sec.get("figure"):
                    content_items.append({"type": "figure", **sec["figure"]})

        for item in content_items:
            item_type = item.get("type", "paragraph")

            if item_type == "heading2":
                p = doc.add_paragraph(style="Heading 2")
                fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=12, after=4, line=1.5, left=0, first=0, keep_next=True)
                append_markdown_text(p, item.get("text", ""), default_size=12, default_bold=True)

            elif item_type == "heading3":
                p = doc.add_paragraph(style="Heading 3")
                fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=8, after=2, line=1.5, left=0, first=0, keep_next=True)
                append_markdown_text(p, item.get("text", ""), default_size=12, default_bold=True)

            elif item_type == "paragraph":
                p = doc.add_paragraph()
                fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
                append_markdown_text(p, item.get("text", ""), default_size=12, ref_state=ref_state)

            elif item_type == "quote":
                p = doc.add_paragraph()
                fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=4, after=4, line=1.0, left=FIRST_LINE_INDENT_TWIPS, first=0)
                append_markdown_text(p, item.get("text", ""), default_size=11, default_italic=True, ref_state=ref_state)

            elif item_type == "code":
                add_code_block(doc, item.get("text", item.get("code", "")))

            elif item_type == "list":
                items = item.get("items", [])
                ordered = item.get("ordered", False)
                alpha = item.get("alpha", False)
                for l_idx, lit in enumerate(items):
                    p = doc.add_paragraph()
                    if ordered:
                        prefix = f"{chr(97 + l_idx)}. " if (alpha and l_idx < 26) else f"{l_idx + 1}. "
                    else:
                        prefix = "• "
                    fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=2, line=1.5, left=567, hanging=280)
                    r_pfx = p.add_run(prefix)
                    fmt_run(r_pfx, size=12)
                    append_markdown_text(p, lit, default_size=12, ref_state=ref_state)

            elif item_type == "table":
                add_academic_table(
                    doc,
                    headers=item.get("headers", []),
                    rows=item.get("rows", []),
                    col_widths=item.get("col_widths"),
                    caption=item.get("caption"),
                    table_num=item.get("table_num"),
                    source=item.get("source"),
                    ref_state=ref_state,
                    custom_id=item.get("id"),
                )

            elif item_type == "figure":
                fig_path = _resolve_asset_path(item.get("image_path", ""), base_dir)
                add_academic_figure(
                    doc,
                    image_path=fig_path,
                    caption=item.get("caption", ""),
                    fig_num=item.get("fig_num"),
                    max_width_cm=item.get("width_cm", 13.5),
                    max_height_cm=item.get("height_cm", 16.0),
                    ref_state=ref_state,
                    custom_id=item.get("id"),
                )

            elif item_type == "mermaid":
                m_code = item.get("code", "")
                safe_name = f"diag_{abs(hash(m_code)) % 100000}"
                img_path = os.path.join(diagrams_dir, f"{safe_name}.png")
                if render_mermaid_to_png(m_code, img_path) and os.path.exists(img_path):
                    add_academic_figure(
                        doc,
                        image_path=img_path,
                        caption=item.get("caption", "Diagram Sistem"),
                        fig_num=item.get("fig_num"),
                        max_width_cm=item.get("width_cm", 13.5),
                        ref_state=ref_state,
                        custom_id=item.get("id"),
                    )

            elif item_type == "equation":
                add_equation_paragraph(
                    doc,
                    latex=item.get("latex", ""),
                    eq_num=item.get("eq_num"),
                )

    # DAFTAR PUSTAKA (SEKSI TERSENDIRI, NOMOR HALAMAN AWAL BAB/BAGIAN DI-HIDE)
    references = data.get("references", [])
    if references:
        if not modular_mode:
            sec_ref = doc.add_section(WD_SECTION.NEW_PAGE)
            setup_page_geometry(sec_ref)
            setup_page_numbering(sec_ref, fmt="decimal", start_num=None, position="bottom_center", different_first_page=True)

        p_ref_h = doc.add_paragraph(style="Heading 1")
        fmt_par(p_ref_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=18, line=1.5, left=0, first=0, keep_next=True)
        r_rh = p_ref_h.add_run("DAFTAR PUSTAKA")
        fmt_run(r_rh, size=12, bold=True)

        for ref in references:
            add_apa_reference(doc, ref)

    # LAMPIRAN
    if appendices:
        for app_idx, app in enumerate(appendices):
            sec_app = doc.add_section(WD_SECTION.NEW_PAGE)
            setup_page_geometry(sec_app)

            app_num_raw = app.get("num", f"Lampiran {app_idx + 1}")
            m_num = re.search(r'(\d+)', str(app_num_raw))
            explicit_app_num = int(m_num.group(1)) if m_num else (app_idx + 1)
            app_title = app.get("title", "")

            setup_page_numbering(
                sec_app,
                fmt="decimal",
                start_num=None,
                position="bottom_center",
                different_first_page=True,
                left_header_text=f"Lampiran {explicit_app_num}.",
            )

            add_caption_paragraph(
                doc,
                label="Lampiran",
                caption_text=app_title,
                ref_state=ref_state,
                explicit_num=explicit_app_num,
                custom_id=app.get("id"),
                align=WD_ALIGN_PARAGRAPH.LEFT,
                before=0,
                after=12,
                keep_next=True,
                caption_bold=False,
                use_caption_style=False,
                default_size=12,
            )

            for it in app.get("content", []):
                t = it.get("type", "paragraph")
                if t == "paragraph":
                    p = doc.add_paragraph()
                    fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=6, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
                    append_markdown_text(p, it.get("text", ""), default_size=12, ref_state=ref_state)
                elif t == "code":
                    add_code_block(doc, it.get("text", it.get("code", "")))
                elif t == "figure":
                    fig_path = _resolve_asset_path(it.get("image_path", ""), base_dir)
                    add_academic_figure(doc, fig_path, it.get("caption", ""), it.get("fig_num"),
                                        ref_state=ref_state, custom_id=it.get("id"))
                elif t == "table":
                    add_academic_table(doc, it.get("headers", []), it.get("rows", []), it.get("col_widths"),
                                       it.get("caption"), it.get("table_num"), it.get("source"),
                                       ref_state=ref_state, custom_id=it.get("id"))

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    print(f"[SUCCESS] Dokumen laporan (JSON mode) berhasil dibangun: {output_path}")


# -----------------------------------------------------------------------------
# GENERATOR DOKUMEN BERBASIS MARKDOWN (.MD) LANGSUNG
# -----------------------------------------------------------------------------
PRELIM_HEADINGS = {
    "PERNYATAAN", "PERNYATAAN KEASLIAN", "LEMBAR PENGESAHAN", "KATA PENGANTAR",
    "ABSTRAK", "ABSTRACT", "DAFTAR ISI", "DAFTAR GAMBAR", "DAFTAR TABEL", "DAFTAR LAMPIRAN"
}


def build_report_from_markdown(md_path: str, output_path: str, logo_path: Optional[str] = None):
    """
    Mengonversi berkas laporan Markdown (.md) langsung menjadi dokumen Word .docx
    berstandar Pedoman Unsoed dengan native Word Styles, TOC, Captions, & REF.
    """
    if not os.path.exists(md_path):
        raise FileNotFoundError(f"Berkas Markdown tidak ditemukan: {md_path}")

    with open(md_path, 'r', encoding='utf-8') as f:
        md_text = f.read()

    md_dir = os.path.dirname(os.path.abspath(md_path))
    lines = md_text.splitlines()

    title = ""
    author = ""
    nim = ""
    doc_type = "LAPORAN KERJA PRAKTIK"

    for l in lines[:40]:
        st = l.strip()
        if not title and st.startswith('# ') and not st.upper().startswith('# BAB '):
            title = st[2:].strip()
        elif '**LAPORAN ' in st or 'LAPORAN ' in st:
            m_dt = re.search(r'(LAPORAN [A-Z\s]+|PROPOSAL [A-Z\s]+)', st)
            if m_dt:
                doc_type = m_dt.group(1).strip()
        elif '* **Nama**:' in st or 'Nama :' in st or 'Nama\t:' in st or st.lower().startswith('nama:'):
            author = re.sub(r'[*_\t]|Nama\s*:', '', st, flags=re.I).strip()
        elif '* **NIM**:' in st or 'NIM :' in st or 'NIM\t:' in st or st.lower().startswith('nim:'):
            nim = re.sub(r'[*_\t]|NIM\s*:', '', st, flags=re.I).strip()

    data_header = {
        "title": title or "LAPORAN AKADEMIK INFORMATIKA",
        "doc_type": doc_type,
        "authors": [{"name": author or "MAHASISWA INFORMATIKA", "nim": nim or "H1D024XXX"}],
        "institution": {
            "ministry": "Kementerian Pendidikan Tinggi, Sains, dan Teknologi",
            "university": "Universitas Jenderal Soedirman",
            "faculty": "Fakultas Teknik",
            "department": "Jurusan Informatika Purbalingga",
            "year": "2026"
        }
    }

    doc = Document()
    logo_path = _resolve_logo_path(logo_path)
    setup_document_styles(doc, modular_mode=False)
    ref_state = _prescan_md_refs(lines)

    # SECTION 0: COVER
    sec_cover = doc.sections[0]
    setup_page_geometry(sec_cover)
    clear_section_headers_footers(sec_cover)
    build_cover_page(doc, data_header, logo_path)

    # SECTION 1: PRELIMINARY (Romawi i, ii.. di tengah bawah)
    sec_prelim = doc.add_section(WD_SECTION.NEW_PAGE)
    setup_page_geometry(sec_prelim)
    setup_page_numbering(sec_prelim, fmt="lowerRoman", start_num=1, position="bottom_center", different_first_page=False)

    diagrams_dir = os.path.join(md_dir, "rendered_diagrams")

    i = 0
    in_code_block = False
    code_tag = ""
    code_buffer: List[str] = []
    table_buffer: List[str] = []
    pending_table_caption: Optional[Tuple[Optional[int], str]] = None
    in_daftar_isi = False
    in_daftar_pustaka = False
    has_started_prelim = False
    has_started_body = False
    bab_counter = 0

    def flush_table():
        nonlocal table_buffer, pending_table_caption
        if not table_buffer:
            return
        headers = [c.strip() for c in table_buffer[0].split('|')[1:-1]]
        data_rows = []
        for r in table_buffer[1:]:
            cols = [c.strip() for c in r.split('|')[1:-1]]
            if cols and all(not c or all(ch in '-: ' for ch in c) for c in cols):
                continue
            if cols:
                data_rows.append(cols)
        if headers and data_rows:
            t_num, t_cap = pending_table_caption if pending_table_caption else (None, None)
            add_academic_table(
                doc, headers=headers, rows=data_rows,
                caption=t_cap, table_num=t_num, ref_state=ref_state
            )
            pending_table_caption = None
        table_buffer = []

    while i < len(lines):
        line = lines[i]
        st = line.strip()

        if st.startswith('<!--') and '-->' in st:
            i += 1
            continue

        # Skip blok metadata cover di awal Markdown (judul H1, doc_type, Nama, NIM sebelum ## pertama)
        if not has_started_prelim and not has_started_body:
            if (st.startswith('# ') and not st.upper().startswith('# BAB ')) or \
               re.match(r'^[\*\-\s]*(Nama|NIM)\s*[:\t]', st, re.I) or \
               re.match(r'^\*\*(LAPORAN|PROPOSAL)\b', st, re.I):
                i += 1
                continue

        if st in ('---', '***', '___'):
            flush_table()
            if has_started_prelim or has_started_body:
                doc.add_page_break()
            i += 1
            continue

        if st.startswith('```'):
            flush_table()
            if in_code_block:
                in_code_block = False
                code_text = "\n".join(code_buffer)
                if code_tag in ('math', 'latex', 'equation'):
                    add_equation_paragraph(doc, code_text)
                else:
                    is_mermaid = any(k in code_text for k in [
                        'graph TD', 'graph LR', 'classDiagram', 'erDiagram',
                        'sequenceDiagram', 'flowchart TD', 'flowchart LR'
                    ])
                    if is_mermaid:
                        caption_text = None
                        fig_num_override = None
                        if i + 1 < len(lines):
                            nxt = lines[i + 1].strip()
                            m_cap = re.match(r'^(\*\*|\*)?Gambar\s+(\d+)?(?:\*\*|\*)?[\.\:]?\s*(.+)$', nxt, re.I)
                            if m_cap:
                                if m_cap.group(2):
                                    fig_num_override = int(m_cap.group(2))
                                cap_raw = m_cap.group(3).strip()
                                wrap = m_cap.group(1)
                                if wrap and cap_raw.endswith(wrap):
                                    cap_raw = cap_raw[:-len(wrap)].strip()
                                caption_text = cap_raw
                                i += 1
                        safe_name = f"diag_{abs(hash(code_text)) % 100000}"
                        img_path = os.path.join(diagrams_dir, f"{safe_name}.png")
                        render_mermaid_to_png(code_text, img_path)
                        if os.path.exists(img_path):
                            add_academic_figure(
                                doc, img_path,
                                caption=caption_text or "Diagram Arsitektur Sistem",
                                fig_num=fig_num_override,
                                ref_state=ref_state,
                            )
                    else:
                        add_code_block(doc, code_text)
                code_buffer = []
                code_tag = ""
            else:
                in_code_block = True
                code_tag = st[3:].strip().lower()
                code_buffer = []
            i += 1
            continue

        if in_code_block:
            code_buffer.append(line)
            i += 1
            continue

        if st.startswith('|') and st.endswith('|'):
            table_buffer.append(st)
            i += 1
            continue
        elif table_buffer:
            flush_table()

        if not st:
            i += 1
            continue

        # Caption tabel sebelum tabel Markdown (boleh dipisahkan baris kosong)
        m_tcap = re.match(r'^(\*\*|\*)?Tabel\s+(\d+)?(?:\*\*|\*)?[\.\:]?\s*(.+)$', st, re.I)
        if m_tcap:
            j = i + 1
            while j < len(lines) and not lines[j].strip():
                j += 1
            if j < len(lines) and lines[j].strip().startswith('|'):
                t_num = int(m_tcap.group(2)) if m_tcap.group(2) else None
                t_cap = m_tcap.group(3).strip()
                wrap = m_tcap.group(1)
                if wrap and t_cap.endswith(wrap):
                    t_cap = t_cap[:-len(wrap)].strip()
                pending_table_caption = (t_num, t_cap)
                i += 1
                continue

        # Gambar Markdown ![Caption](path)
        m_img = re.match(r'^!\[(.*?)\]\((.+?)\)$', st)
        if m_img:
            flush_table()
            raw_cap = m_img.group(1).strip()
            raw_path = _resolve_asset_path(m_img.group(2).strip(), md_dir)
            m_g = re.match(r'^Gambar\s+(\d+)?[\.\:]?\s*(.*)$', raw_cap, re.I)
            fig_num = int(m_g.group(1)) if (m_g and m_g.group(1)) else None
            cap_clean = m_g.group(2).strip() if m_g else raw_cap
            add_academic_figure(doc, raw_path, caption=cap_clean, fig_num=fig_num, ref_state=ref_state)
            i += 1
            continue

        # Rumus Blok Satu Baris ($$ ... $$) atau dengan nomor ($$ ... $$ (1))
        m_eq_num = re.match(r'^\$\$(.*?)\$\$\s*(?:\(([\d\.]+)\))?$', st)
        if m_eq_num and m_eq_num.group(1).strip():
            flush_table()
            add_equation_paragraph(doc, m_eq_num.group(1).strip(), m_eq_num.group(2))
            i += 1
            continue

        # Awal Blok Rumus Multi-baris ($$)
        if st == '$$' or (st.startswith('$$') and not st.endswith('$$')):
            flush_table()
            eq_lines = [st[2:].strip()] if len(st) > 2 else []
            i += 1
            eq_num = None
            while i < len(lines):
                cur = lines[i].strip()
                if '$$' in cur:
                    m_close = re.match(r'^(.*?)\$\$\s*(?:\(([\d\.]+)\))?$', cur)
                    if m_close:
                        if m_close.group(1).strip():
                            eq_lines.append(m_close.group(1).strip())
                        if m_close.group(2):
                            eq_num = m_close.group(2)
                    i += 1
                    break
                eq_lines.append(cur)
                i += 1
            eq_full = " ".join(eq_lines).strip()
            if eq_full:
                add_equation_paragraph(doc, eq_full, eq_num)
            continue

        # Blok LaTeX (\begin{equation} / \begin{align})
        if st.startswith(r'\begin{equation') or st.startswith(r'\begin{align'):
            flush_table()
            eq_lines = [st]
            i += 1
            eq_num = None
            while i < len(lines):
                cur = lines[i].strip()
                eq_lines.append(cur)
                if r'\end{equation' in cur or r'\end{align' in cur:
                    m_num = re.search(r'\(([\d\.]+)\)$', cur)
                    if m_num:
                        eq_num = m_num.group(1)
                    i += 1
                    break
                i += 1
            add_equation_paragraph(doc, "\n".join(eq_lines).strip(), eq_num)
            continue

        # Transisi BAB (BAB I .. V)
        if re.match(r'^#{1,2}\s+BAB\s+[IVXLCDM]+', st, re.I):
            flush_table()
            in_daftar_isi = False
            in_daftar_pustaka = False
            heading_txt = re.sub(r'^#+\s*', '', st).strip()
            bab_counter += 1

            sec_chap = doc.add_section(WD_SECTION.NEW_PAGE)
            setup_page_geometry(sec_chap)
            setup_page_numbering(
                sec_chap,
                fmt="decimal",
                start_num=1 if bab_counter == 1 else None,
                position="bottom_center",
                different_first_page=True,
            )
            has_started_body = True

            m_ch = re.match(r'^(BAB\s+[IVXLCDM]+)[\.\s\-:]+(.*)$', heading_txt, re.IGNORECASE)
            if m_ch:
                _add_chapter_heading(doc, m_ch.group(1), m_ch.group(2), modular_mode=False)
            else:
                _add_chapter_heading(doc, heading_txt, "", modular_mode=False)
            i += 1
            continue

        # Lampiran (# Lampiran 1... atau ## Lampiran 1...)
        m_app = re.match(r'^#{1,2}\s+(Lampiran\s+\d+)[\.\s\-:]*(.*)$', st, re.I)
        if m_app:
            flush_table()
            in_daftar_isi = False
            in_daftar_pustaka = False
            m_n = re.search(r'(\d+)', m_app.group(1))
            app_n = int(m_n.group(1)) if m_n else 1
            app_ttl = m_app.group(2).strip()

            sec_app = doc.add_section(WD_SECTION.NEW_PAGE)
            setup_page_geometry(sec_app)
            setup_page_numbering(
                sec_app,
                fmt="decimal",
                start_num=None,
                position="bottom_center",
                different_first_page=True,
                left_header_text=f"Lampiran {app_n}.",
            )
            add_caption_paragraph(
                doc,
                label="Lampiran",
                caption_text=app_ttl,
                ref_state=ref_state,
                explicit_num=app_n,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                before=0,
                after=12,
                keep_next=True,
                caption_bold=False,
                use_caption_style=False,
                default_size=12,
            )
            i += 1
            continue

        # Heading 2 / Subbab / Sub-subbab (## ..., ### ..., #### ...)
        m_subh = re.match(r'^(#{2,4})\s+(.*)$', st)
        if m_subh:
            flush_table()
            hashes = m_subh.group(1)
            sub_title = m_subh.group(2).strip()
            upper_sub = sub_title.upper()

            if len(hashes) == 2 and upper_sub in PRELIM_HEADINGS:
                in_daftar_pustaka = False
                if has_started_prelim:
                    doc.add_page_break()
                has_started_prelim = True

                is_list_page = upper_sub in {"DAFTAR ISI", "DAFTAR GAMBAR", "DAFTAR TABEL", "DAFTAR LAMPIRAN"}
                in_daftar_isi = is_list_page

                if is_list_page:
                    build_toc_page(doc, title=upper_sub)
                else:
                    _add_prelim_heading(doc, upper_sub)

            elif len(hashes) == 2 and upper_sub == 'DAFTAR PUSTAKA':
                in_daftar_isi = False
                in_daftar_pustaka = True
                sec_ref = doc.add_section(WD_SECTION.NEW_PAGE)
                setup_page_geometry(sec_ref)
                setup_page_numbering(sec_ref, fmt="decimal", start_num=None, position="bottom_center", different_first_page=True)
                _add_prelim_heading(doc, "DAFTAR PUSTAKA")

            elif re.match(r'^\d+\.\d+\.\d+', sub_title) or (len(hashes) >= 3 and not re.match(r'^\d+\.\d+\b', sub_title)):
                in_daftar_isi = False
                in_daftar_pustaka = False
                p_s3 = doc.add_paragraph(style="Heading 3")
                fmt_par(p_s3, align=WD_ALIGN_PARAGRAPH.LEFT, before=8, after=2, line=1.5, left=0, first=0, keep_next=True)
                append_markdown_text(p_s3, sub_title, default_size=12, default_bold=True)

            else:
                in_daftar_isi = False
                in_daftar_pustaka = False
                if not has_started_body:
                    has_started_body = True
                    setup_page_numbering(doc.sections[-1], fmt="decimal", start_num=1, position="bottom_center", different_first_page=True)
                p_s = doc.add_paragraph(style="Heading 2")
                fmt_par(p_s, align=WD_ALIGN_PARAGRAPH.LEFT, before=12, after=4, line=1.5, left=0, first=0, keep_next=True)
                append_markdown_text(p_s, sub_title, default_size=12, default_bold=True)
            i += 1
            continue

        # Abaikan entri statis dot-leader manual di bawah Daftar Isi/Gambar/Tabel (digantikan native TOC field)
        if in_daftar_isi:
            if '...' in st or '\t' in st or re.search(r'\s+[—\.\-]+\s+([ivxlcdm\d]+)$', st, re.I) or st.startswith(('-', '*')):
                i += 1
                continue
            in_daftar_isi = False

        # Daftar Pustaka APA Style
        if in_daftar_pustaka:
            clean_ref = re.sub(r'^[\-\*]\s+', '', st)
            add_apa_reference(doc, clean_ref)
            i += 1
            continue

        # Bullet / Numbered List
        m_ol = re.match(r'^(\d+)[\.\)]\s+(.*)$', st)
        m_ul = re.match(r'^[\-\*]\s+(.*)$', st)
        if m_ol or m_ul:
            p_li = doc.add_paragraph()
            prefix = f"{m_ol.group(1)}. " if m_ol else "• "
            body_txt = m_ol.group(2) if m_ol else m_ul.group(1)
            fmt_par(p_li, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=2, line=1.5, left=567, hanging=280)
            r_pfx = p_li.add_run(prefix)
            fmt_run(r_pfx, size=12)
            append_markdown_text(p_li, body_txt, default_size=12, ref_state=ref_state)
            i += 1
            continue

        # Paragraf normal
        p = doc.add_paragraph()
        if not has_started_body:
            fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=4, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
        else:
            fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
        append_markdown_text(p, st, default_size=12, ref_state=ref_state)
        i += 1

    flush_table()
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    print(f"[SUCCESS] Dokumen laporan (Markdown mode) berhasil dibangun: {output_path}")


# -----------------------------------------------------------------------------
# CLI ENTRYPOINT
# -----------------------------------------------------------------------------
def main():
    if len(sys.argv) < 3:
        print("Penggunaan: python academic_builder.py <input.json | input.md> <output.docx> [--logo <path>]")
        sys.exit(1)

    input_path = sys.argv[1]
    docx_path = sys.argv[2]
    logo_path = None

    if "--logo" in sys.argv:
        idx = sys.argv.index("--logo")
        if idx + 1 < len(sys.argv):
            logo_path = sys.argv[idx + 1]

    if not os.path.exists(input_path):
        print(f"[ERROR] Berkas input tidak ditemukan: {input_path}")
        sys.exit(1)

    if input_path.lower().endswith(".json"):
        with open(input_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        build_report_from_json(data, docx_path, logo_path, base_dir=os.path.dirname(os.path.abspath(input_path)))
    elif input_path.lower().endswith(".md"):
        build_report_from_markdown(input_path, docx_path, logo_path)
    else:
        print(f"[ERROR] Format berkas tidak dikenali (harus .json atau .md): {input_path}")
        sys.exit(1)


if __name__ == "__main__":
    main()
