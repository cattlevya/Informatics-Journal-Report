#!/usr/bin/env python3
"""report_build.py - Builder Dokumen Laporan Akademik Resmi (Format Buku Pedoman Unsoed).

Membangun laporan akademik (Kerja Praktik, Tugas Akhir / Skripsi, Laporan Proyek,
Proposal Penelitian, Tugas Besar) dalam format .docx produksi yang presisi,
sesuai ketentuan Buku Pedoman Jurusan Informatika Fakultas Teknik Universitas Jenderal Soedirman
serta benchmark referensi riil (AI-Skill_ReportDocKP).

Fitur Unggulan (Mengadopsi seluruh keunggulan benchmark):
1. DUAL-INPUT MODE: Mendukung file input berformat JSON (.json) MAUPUN Markdown (.md).
2. OTOMATISASI MERMAID: Blok kode ```mermaid dirender otomatis menjadi diagram PNG beresolusi tinggi (via mermaid.ink) dan disisipkan dengan caption standar.
3. SAMPUL DEPAN PRESISI:
   - Tanpa baris kosong di atas judul (langsung di batas margin atas 4 cm).
   - Judul berukuran 12 pt Bold Center dalam satu paragraf bersambung (soft break <w:br/>) membentuk piramida terbalik.
   - Istilah asing pada judul dicetak miring (*Bold Italic*).
   - Logo resmi Unsoed di tengah (5.5 cm x 5.5 cm).
4. PENOMORAN HALAMAN RESMI BEBAS DUPLIKASI:
   - Sampul Depan: Tanpa nomor halaman.
   - Bagian Awal: Romawi kecil (i, ii, iii...) di Sudut Kanan Atas header. Footer diputus dan dikosongkan mutlak.
   - Bagian Pokok: Setiap bab memiliki seksi tersendiri dengan different_first_page=True (halaman pertama bab KOSONG, halaman berikutnya di Sudut Kanan Atas berurutan kontinu).
5. TABEL AKADEMIK TIGA GARIS & ZEBRA STRIPING:
   - Header latar abu-abu (#F1F5F9), teks bold rata tengah, berulang di setiap halaman baru (<w:tblHeader/>).
   - Baris genap (#FFFFFF), baris ganjil (#F8FAFC), <w:cantSplit/> pada setiap baris.
6. PERSAMAAN MATEMATIKA NATIVE OMML:
   - Rumus LaTeX dikonversi menjadi objek matematika Word asli (<m:oMath>) dengan nomor rumus (1) di margin kanan.
7. DAFTAR PUSTAKA APA STYLE:
   - Alphabetical A-Z, spasi 1.0, hanging indent 1.27 cm (720 dxa).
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
import shutil
from typing import List, Dict, Any, Optional

from docx import Document
from docx.shared import Pt, Cm, Twips, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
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

# Lebar area cetak aktif
TEXT_WIDTH_TWIPS = PAGE_WIDTH_TWIPS - MARGIN_LEFT_TWIPS - MARGIN_RIGHT_TWIPS  # 7937 twips (~14.0 cm)

# Indentasi alinea baku (7 ketukan / ~1.0 - 1.2 cm)
FIRST_LINE_INDENT_TWIPS = 567  # 1.0 cm

# Hanging indent daftar pustaka (APA style)
HANGING_INDENT_TWIPS = 720    # 1.27 cm / 0.5 in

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

# -----------------------------------------------------------------------------
# HELPER XML & FORMATTING DASAR
# -----------------------------------------------------------------------------
def W(tag: str):
    return qn("w:" + tag)

def insert_ordered(parent, child, order):
    name = etree.QName(child).localname
    idx = order.index(name)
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

def fmt_run(r, size=12, bold=False, italic=False, color="000000", sup=False, sub=False, underline=False, caps=False):
    rpr = r._r.get_or_add_rPr()
    set_fonts(rpr, FONT_NAME)
    if size:
        r.font.size = Pt(size)
    if bold:
        r.font.bold = True
    if italic:
        r.font.italic = True
    if color:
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

def strip_markdown(text: str) -> str:
    """Menghilangkan karakter format markdown untuk menghitung panjang karakter sebenarnya."""
    return re.sub(r'[*`_]', '', text)

# -----------------------------------------------------------------------------
# PARSING TEKS DENGAN MARKDOWN INLINE (*italic*, **bold**, `code`)
# -----------------------------------------------------------------------------
def clean_latex(latex: str) -> str:
    """Membersihkan dan menormalisasi string LaTeX sebelum dikonversi ke OMML."""
    if not latex:
        return ""
    s = latex.strip()

    # Hapus delimiter luar: $$...$$, $...$, \[...\], \(...\)
    if s.startswith("$$") and s.endswith("$$") and len(s) >= 4:
        s = s[2:-2].strip()
    elif s.startswith("$") and s.endswith("$") and len(s) >= 2:
        s = s[1:-1].strip()
    elif s.startswith("\\[") and s.endswith("\\]") and len(s) >= 4:
        s = s[2:-2].strip()
    elif s.startswith("\\(") and s.endswith("\\)") and len(s) >= 4:
        s = s[2:-2].strip()

    # Hapus environment pembungkus luar jika ada
    s = re.sub(r'^\s*\\begin\{(?:equation|equation\*|displaymath)\}\s*', '', s)
    s = re.sub(r'\s*\\end\{(?:equation|equation\*|displaymath)\}\s*$', '', s)

    # Hapus \label{...}
    s = re.sub(r'\\label\{[^}]*\}', '', s)

    # Hapus \tag{...} jika ada di dalam rumus
    s = re.sub(r'\\tag\*?\{[^}]*\}', '', s)

    # Normalisasi \bm{...} ke \mathbf{...}
    s = re.sub(r'\\bm\{', r'\\mathbf{', s)

    return s.strip()

# -----------------------------------------------------------------------------
# PARSING TEKS DENGAN MARKDOWN INLINE (*italic*, **bold**, `code`, $math$)
# -----------------------------------------------------------------------------
def append_markdown_text(p, text: str, default_size=12, default_bold=False, default_italic=False, default_color="000000"):
    """
    Memecah teks ber-markdown:
    - $rumus inline$ atau $$rumus$$
    - **teks tebal**
    - *teks miring* (wajib untuk istilah asing)
    - ***teks tebal dan miring***
    - `kode monospaced`
    """
    if not text:
        return

    pattern = re.compile(r'(\$\$.+?\$\$|\$[^\$\n]+?\$|\*\*\*.*?\*\*\*|\*\*.*?\*\*|\*.*?\*|`.*?`)')
    parts = pattern.split(text)

    for part in parts:
        if not part:
            continue

        # Deteksi rumus matematika inline ($...$ atau $$...$$)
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

        # Sanitasi karakter kontrol non-XML
        clean_text = "".join(ch for ch in clean_text if ch in ('\t', '\n', '\r') or ord(ch) >= 32)
        if not clean_text:
            continue

        r = p.add_run(clean_text)
        rpr = r._r.get_or_add_rPr()
        set_fonts(rpr, font_name)
        fmt_run(r, size=default_size, bold=bold, italic=italic, color=default_color)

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

    # 1. Konversi via latex2mathml + Microsoft Office MML2OMML.XSL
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
            # Perbaiki entitas XML tidak valid dari latex2mathml (seperti & unescaped pada array/aligned)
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

    # 2. Coba pandoc jika terpasang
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

    # 3. Fallback: OMML teks bersih
    om = etree.Element("{%s}oMath" % M_NS, nsmap={"m": M_NS})
    r = etree.SubElement(om, "{%s}r" % M_NS)
    t = etree.SubElement(r, "{%s}t" % M_NS)
    t.text = clean
    return om

def add_equation_paragraph(doc, latex: str, eq_num: Optional[Any] = None):
    """Menambahkan paragraf persamaan matematika dengan nomor di kanan."""
    p = doc.add_paragraph()
    fmt_par(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=6, line=1.0)
    
    pPr = p._p.get_or_add_pPr()
    add_tab_stop(p, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="none")
    
    omml_elem = latex_to_omml(latex)
    p._p.append(omml_elem)

    if eq_num is not None:
        r_tab = p.add_run("\t")
        fmt_run(r_tab, size=12)
        num_str = str(eq_num).strip("()")
        r_num = p.add_run(f"({num_str})")
        fmt_run(r_num, size=12)

# -----------------------------------------------------------------------------
# ALGORITMA PIRAMIDA TERBALIK (SEGITIGA KE BAWAH) UNTUK JUDUL
# -----------------------------------------------------------------------------
def format_inverted_pyramid(title: str) -> List[str]:
    """
    Menyusun judul laporan ke dalam baris-baris piramida terbalik (segitiga ke bawah)
    yang proporsional dan simetris (Baris 1 > Baris 2 > Baris 3).
    Mempertahankan kata asing bertanda bintang (*term*).
    """
    words = title.strip().split()
    if not words:
        return []
    total_len = len(strip_markdown(" ".join(words)))

    if total_len <= 55:
        return [" ".join(words)]

    n = len(words)

    # 2 baris (panjang 56 - 110 karakter)
    if total_len <= 110:
        best_split = 1
        best_diff = 9999
        for i in range(1, n):
            l1 = " ".join(words[:i])
            l2 = " ".join(words[i:])
            len1, len2 = len(strip_markdown(l1)), len(strip_markdown(l2))
            if len1 > len2:
                diff = abs((len1 - len2) - (total_len * 0.25))
                if diff < best_diff:
                    best_diff = diff
                    best_split = i
        return [" ".join(words[:best_split]), " ".join(words[best_split:])]

    # 3 baris (panjang 111 - 165 karakter)
    if total_len <= 165:
        best_splits = (1, 2)
        best_score = 99999
        for i in range(1, n - 1):
            l1 = " ".join(words[:i])
            len1 = len(strip_markdown(l1))
            for j in range(i + 1, n):
                l2 = " ".join(words[i:j])
                l3 = " ".join(words[j:])
                len2, len3 = len(strip_markdown(l2)), len(strip_markdown(l3))
                if len1 > len2 and len2 > len3:
                    score = abs((len1 - len2) - (len2 - len3))
                    if score < best_score:
                        best_score = score
                        best_splits = (i, j)
        i, j = best_splits
        return [" ".join(words[:i]), " ".join(words[i:j]), " ".join(words[j:])]

    # 4 baris (> 165 karakter)
    best_splits = (1, 2, 3)
    best_score = 99999
    for i in range(1, n - 2):
        l1 = " ".join(words[:i])
        len1 = len(strip_markdown(l1))
        for j in range(i + 1, n - 1):
            l2 = " ".join(words[i:j])
            len2 = len(strip_markdown(l2))
            if len1 <= len2:
                continue
            for k in range(j + 1, n):
                l3 = " ".join(words[j:k])
                l4 = " ".join(words[k:])
                len3, len4 = len(strip_markdown(l3)), len(strip_markdown(l4))
                if len2 > len3 and len3 > len4:
                    score = abs((len1 - len2) - (len2 - len3)) + abs((len2 - len3) - (len3 - len4))
                    if score < best_score:
                        best_score = score
                        best_splits = (i, j, k)
    i, j, k = best_splits
    return [" ".join(words[:i]), " ".join(words[i:j]), " ".join(words[j:k]), " ".join(words[k:])]

# -----------------------------------------------------------------------------
# PENGATURAN HEADER & FOOTER BEBAS DUPLIKASI (NO DOUBLE PAGE NUMBERS)
# -----------------------------------------------------------------------------
def setup_page_number_header(section, fmt="decimal", start_num=None, align=WD_ALIGN_PARAGRAPH.RIGHT, different_first_page=False, left_header_text=None):
    """
    Menata nomor halaman di sudut kanan atas header secara presisi tanpa duplikasi:
    - Memutus keterikatan ke seksi sebelumnya (is_linked_to_previous = False).
    - Mengosongkan footer secara mutlak agar nomor halaman tidak pernah muncul ganda.
    - Mendukung format Romawi kecil ('lowerRoman') untuk bagian awal dan Arab ('decimal') untuk isi.
    - Pada halaman pertama bab (different_first_page), nomor halaman ditiadakan di header.
    """
    ns = nsdecls('w')
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False

    # Pastikan footer benar-benar bersih kosong
    if section.footer.paragraphs:
        section.footer.paragraphs[0].text = ""

    if different_first_page:
        section.different_first_page_header_footer = True
        section.first_page_header.is_linked_to_previous = False
        section.first_page_footer.is_linked_to_previous = False
        if section.first_page_header.paragraphs:
            section.first_page_header.paragraphs[0].text = ""
        if section.first_page_footer.paragraphs:
            section.first_page_footer.paragraphs[0].text = ""
    else:
        section.different_first_page_header_footer = False

    # Bersihkan pgNumType yang ada sebelumnya
    existing_pg = section._sectPr.xpath('w:pgNumType')
    for elem in existing_pg:
        section._sectPr.remove(elem)

    if start_num is not None:
        pg_xml = parse_xml(f'<w:pgNumType {ns} w:fmt="{fmt}" w:start="{start_num}"/>')
        section._sectPr.append(pg_xml)
    elif fmt is not None:
        pg_xml = parse_xml(f'<w:pgNumType {ns} w:fmt="{fmt}"/>')
        section._sectPr.append(pg_xml)

    header = section.header
    p = header.paragraphs[0]
    p.text = ""
    fmt_par(p, before=0, after=0, line=1.0)

    if left_header_text:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        add_tab_stop(p, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="none")
        r_left = p.add_run(left_header_text)
        fmt_run(r_left, size=11, bold=True)
        p.add_run('\t')
    else:
        p.alignment = align

    r = p.add_run()
    r._r.append(parse_xml(f'<w:fldChar {ns} w:fldCharType="begin"/>'))
    r._r.append(parse_xml(f'<w:instrText {ns} xml:space="preserve"> PAGE </w:instrText>'))
    r._r.append(parse_xml(f'<w:fldChar {ns} w:fldCharType="separate"/>'))
    r._r.append(parse_xml(f'<w:fldChar {ns} w:fldCharType="end"/>'))
    fmt_run(r, size=11, bold=False)

# -----------------------------------------------------------------------------
# TABEL TIGA GARIS FORMAL AKADEMIK (DENGAN ZEBRA STRIPING)
# -----------------------------------------------------------------------------
def set_cell_background(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    insert_ordered(tcPr, tcMar, TCPR_ORDER)

def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    borders_xml = []
    for side, sz in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if sz is not None and sz > 0:
            borders_xml.append(f'<w:{side} w:val="single" w:sz="{sz}" w:space="0" w:color="000000"/>')
        else:
            borders_xml.append(f'<w:{side} w:val="none"/>')
    xml_str = f'<w:tcBorders {nsdecls("w")}>{"".join(borders_xml)}</w:tcBorders>'
    insert_ordered(tcPr, parse_xml(xml_str), TCPR_ORDER)

def add_academic_table(doc, headers: List[str], rows: List[List[str]],
                       col_widths: Optional[List[int]] = None,
                       caption: Optional[str] = None,
                       table_num: Optional[int] = None,
                       source: Optional[str] = None):
    num_cols = len(headers)
    if not num_cols:
        return

    # 1. Judul tabel di atas tabel
    if caption:
        p_cap = doc.add_paragraph()
        prefix = f"Tabel {table_num}. " if table_num is not None else "Tabel. "
        r_pre = p_cap.add_run(prefix)
        fmt_run(r_pre, size=11, bold=True)
        append_markdown_text(p_cap, caption, default_size=11, default_bold=True)
        fmt_par(p_cap, align=WD_ALIGN_PARAGRAPH.LEFT, before=10, after=4, line=1.0, keep_next=True)

    # 2. Hitung lebar kolom
    if not col_widths or len(col_widths) != num_cols:
        col_w = int(TEXT_WIDTH_TWIPS / num_cols)
        final_widths = [col_w] * num_cols
        final_widths[-1] = TEXT_WIDTH_TWIPS - sum(final_widths[:-1])
    else:
        tot = sum(col_widths)
        scale = TEXT_WIDTH_TWIPS / tot if tot > 0 else 1.0
        final_widths = [int(w * scale) for w in col_widths]
        final_widths[-1] = TEXT_WIDTH_TWIPS - sum(final_widths[:-1])

    # 3. Inisialisasi tabel Word
    tbl = doc.add_table(rows=len(rows) + 1, cols=num_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl._tbl.tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{TEXT_WIDTH_TWIPS}" w:type="dxa"/>'))

    # Border default
    tbl_borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/>'
        f'<w:insideV w:val="none"/><w:left w:val="none"/><w:right w:val="none"/>'
        f'</w:tblBorders>'
    )
    tbl._tbl.tblPr.append(tbl_borders)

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
        fmt_par(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=2, line=1.0)
        append_markdown_text(p, text, default_size=10, default_bold=True)

    # 5. Baris Isi (dengan Zebra Striping)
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
            fmt_par(p, align=align, before=2, after=2, line=1.15)
            append_markdown_text(p, cell_val, default_size=9.5, default_bold=False)

    # 6. Catatan sumber tabel jika ada
    if source:
        p_src = doc.add_paragraph()
        fmt_par(p_src, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=8, line=1.0)
        r_lbl = p_src.add_run("Sumber: ")
        fmt_run(r_lbl, size=9.5, italic=True)
        append_markdown_text(p_src, source, default_size=9.5, default_italic=True)
    else:
        p_sp = doc.add_paragraph()
        fmt_par(p_sp, before=0, after=6, line=1.0)

# -----------------------------------------------------------------------------
# GAMBAR DENGAN CAPTION STANDAR
# -----------------------------------------------------------------------------
def add_academic_figure(doc, image_path: str, caption: str,
                        fig_num: Optional[int] = None,
                        max_width_cm: float = 13.5):
    if not os.path.exists(image_path):
        print(f"[WARNING] File gambar tidak ditemukan: {image_path}")
        return

    p_img = doc.add_paragraph()
    fmt_par(p_img, align=WD_ALIGN_PARAGRAPH.CENTER, before=10, after=4, line=1.0, keep_next=True)
    r_img = p_img.add_run()
    
    with Image.open(image_path) as im:
        w_px, h_px = im.size

    target_w_cm = min(max_width_cm, 13.5)
    r_img.add_picture(image_path, width=Cm(target_w_cm))

    p_cap = doc.add_paragraph()
    fmt_par(p_cap, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=12, line=1.0)
    prefix = f"Gambar {fig_num}. " if fig_num is not None else "Gambar. "
    r_pre = p_cap.add_run(prefix)
    fmt_run(r_pre, size=11, bold=True)
    append_markdown_text(p_cap, caption, default_size=11, default_bold=False)

# -----------------------------------------------------------------------------
# DAFTAR PUSTAKA (APA STYLE)
# -----------------------------------------------------------------------------
def add_apa_reference(doc, citation_text: str):
    p = doc.add_paragraph()
    fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=6, line=1.0, hanging=HANGING_INDENT_TWIPS)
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

    # 1. Judul Laporan (Piramida Terbalik / Segitiga ke Bawah)
    # Dibuat dalam SATU paragraf tunggal di paling atas dokumen (tanpa baris kosong di atasnya)
    p_title = doc.add_paragraph()
    fmt_par(p_title, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=12, line=1.15, keep_next=True, snap_to_grid=False)

    for idx, line in enumerate(title_lines):
        if idx > 0:
            r_br = p_title.add_run()
            r_br._r.append(parse_xml(f'<w:br {nsdecls("w")}/>'))
        append_markdown_text(p_title, line.upper(), default_size=12, default_bold=True)

    # 2. Jenis Laporan (Times New Roman 12 pt Bold Center)
    p_dt = doc.add_paragraph()
    fmt_par(p_dt, align=WD_ALIGN_PARAGRAPH.CENTER, before=10, after=14, line=1.15, keep_next=True, snap_to_grid=False)
    r_dt = p_dt.add_run(doc_type)
    fmt_run(r_dt, size=12, bold=True)

    # 3. Logo Resmi Unsoed (5.0 cm x 5.0 cm presisi)
    p_logo = doc.add_paragraph()
    fmt_par(p_logo, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=14, line=1.0, keep_next=True, snap_to_grid=False)
    logo_exists = os.path.exists(logo_path)
    if logo_exists:
        r_logo = p_logo.add_run()
        r_logo.add_picture(logo_path, width=Cm(5.0), height=Cm(5.0))
    else:
        r_missing = p_logo.add_run("[LOGO UNIVERSITAS JENDERAL SOEDIRMAN]")
        fmt_run(r_missing, size=11, bold=True, italic=True)

    # 4. Penyusun ("Oleh:\nNama\nNIM")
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

    # 5. Institusi & Tahun Laporan (Times New Roman 12 pt Bold Center)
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

    # Perhitungan gap vertikal adaptif (Adaptive Vertical Spacing anti-overflow)
    # Area aktif cetak A4 margin 4-4-3-3 adalah 643.5 pt.
    # Seluruh komponen sampul dijamin 100% berada dalam 1 halaman tunggal tanpa overflow ke halaman 2.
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
    """
    Membuat kotak header identitas resmi di bagian atas halaman 1 untuk Laporan Praktikum,
    Modul Tugas, atau Panduan Langkah Pengerjaan yang tidak memerlukan cover 1 halaman penuh.
    """
    doc_type = data.get("doc_type", "LAPORAN PRAKTIKUM").upper()
    title = data.get("title", "")
    course = data.get("course", "")
    authors = data.get("authors", [])
    city = data.get("city", "Purbalingga")
    date_str = data.get("date", "2026")

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl._tbl.tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{TEXT_WIDTH_TWIPS}" w:type="dxa"/>'))

    cell = tbl.rows[0].cells[0]
    set_cell_borders(cell, top=8, bottom=8, left=8, right=8)
    set_cell_background(cell, "F8FAFC")
    set_cell_margins(cell, top=140, bottom=140, left=180, right=180)

    p0 = cell.paragraphs[0]
    fmt_par(p0, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=2, line=1.15)
    r0 = p0.add_run(doc_type)
    fmt_run(r0, size=11, bold=True)
    if course:
        r_c = p0.add_run(f" — {course.upper()}")
        fmt_run(r_c, size=11, bold=True)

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
def build_statement_page(doc, data: Dict[str, Any]):
    p_h = doc.add_paragraph()
    fmt_par(p_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=18, line=1.5, keep_next=True)
    r_h = p_h.add_run("PERNYATAAN")
    fmt_run(r_h, size=12, bold=True)

    authors = data.get("authors", [{}])
    is_group = len(authors) > 1
    title = data.get("title", "")
    doc_type_lower = data.get("doc_type", "laporan akademik").lower()
    city = data.get("city", "Purbalingga")
    date_str = data.get("date", "01 Januari 2026")

    p1 = doc.add_paragraph()
    fmt_par(p1, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=6, line=1.5)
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
    fmt_par(p2, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=4, after=6, line=1.5)
    subjek = "kami" if is_group else "saya"
    r2 = p2.add_run(f"Menyatakan dengan sebenar-benarnya bahwa {doc_type_lower} {subjek} yang berjudul:")
    fmt_run(r2, size=12)

    p_jt = doc.add_paragraph()
    fmt_par(p_jt, align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=6, line=1.15)
    append_markdown_text(p_jt, title.upper(), default_size=12, default_bold=True)

    p3 = doc.add_paragraph()
    fmt_par(p3, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=6, line=1.5)
    karya = "hasil karya bersama" if is_group else "hasil karya sendiri"
    r3 = p3.add_run(f"adalah {karya} dan bukan jiplakan hasil karya orang lain.")
    fmt_run(r3, size=12)

    p4 = doc.add_paragraph()
    fmt_par(p4, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=18, line=1.5)
    sanksi = "kami bersedia menerima sanksi" if is_group else "saya bersedia menerima sanksi"
    r4 = p4.add_run(
        f"Demikian pernyataan ini {subjek} buat dengan sebenar-benarnya. Jika di kemudian hari terbukti "
        f"bahwa {doc_type_lower} {subjek} merupakan hasil jiplakan, maka {sanksi} apapun yang diberikan."
    )
    fmt_run(r4, size=12)

    p_ttd_date = doc.add_paragraph()
    fmt_par(p_ttd_date, align=WD_ALIGN_PARAGRAPH.RIGHT, before=18, after=36, line=1.0)
    r_td = p_ttd_date.add_run(f"{city}, {date_str}")
    fmt_run(r_td, size=12)

    if not is_group:
        p_ttd_name = doc.add_paragraph()
        fmt_par(p_ttd_name, align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=0, line=1.0)
        r_tn = p_ttd_name.add_run(authors[0].get("name", "") if authors else "")
        fmt_run(r_tn, size=12, bold=True, underline=True)
    else:
        # Tanda tangan anggota kelompok
        for author in authors:
            p_ttd = doc.add_paragraph()
            fmt_par(p_ttd, align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=2, line=1.15)
            r_tn = p_ttd.add_run(f"{author.get('name', '')} (NIM. {author.get('nim', '')})")
            fmt_run(r_tn, size=11, bold=True)

def build_approval_page(doc, data: Dict[str, Any]):
    p_h = doc.add_paragraph()
    fmt_par(p_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6, line=1.5, keep_next=True)
    r_h = p_h.add_run("LEMBAR PENGESAHAN")
    fmt_run(r_h, size=12, bold=True)

    doc_type = data.get("doc_type", "LAPORAN AKADEMIK").upper()
    title = data.get("title", "")
    authors = data.get("authors", [{}])
    approval_date = data.get("approval_date", "........................ 2026")
    supervisors = data.get("supervisors", {})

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

    spv1 = supervisors.get("supervisor1")
    spv2 = supervisors.get("supervisor2")
    head_dept = supervisors.get("head_of_department")

    # Kasus 2 Pembimbing / Pembimbing & Penguji / Pembimbing Lapangan
    if spv1 and spv2:
        tbl_app = doc.add_table(rows=3, cols=2)
        tbl_app.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_app._tbl.tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{TEXT_WIDTH_TWIPS}" w:type="dxa"/>'))

        p_r1 = tbl_app.rows[0].cells[0].paragraphs[0]
        fmt_par(p_r1, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        append_markdown_text(p_r1, spv1.get("role", "Dosen Pembimbing,"), default_size=12, default_bold=False)

        p_r2 = tbl_app.rows[0].cells[1].paragraphs[0]
        fmt_par(p_r2, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        append_markdown_text(p_r2, spv2.get("role", "Pembimbing Lapangan,"), default_size=12, default_bold=False)

        p_sp1 = tbl_app.rows[1].cells[0].paragraphs[0]
        fmt_par(p_sp1, align=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=0, line=1.0)

        p_sp2 = tbl_app.rows[1].cells[1].paragraphs[0]
        fmt_par(p_sp2, align=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=0, line=1.0)

        p_n1 = tbl_app.rows[2].cells[0].paragraphs[0]
        fmt_par(p_n1, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        r_n1 = p_n1.add_run(spv1.get("name", ""))
        fmt_run(r_n1, size=12, bold=True, underline=True)
        r_nip1 = p_n1.add_run(f"\nNIP. {spv1.get('nip', '')}")
        fmt_run(r_nip1, size=11)

        p_n2 = tbl_app.rows[2].cells[1].paragraphs[0]
        fmt_par(p_n2, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        r_n2 = p_n2.add_run(spv2.get("name", ""))
        fmt_run(r_n2, size=12, bold=True, underline=True)
        r_nip2 = p_n2.add_run(f"\nNIP. {spv2.get('nip', '')}")
        fmt_run(r_nip2, size=11)
    elif spv1:
        # Kasus 1 Pembimbing / Dosen Pengampu Tunggal
        p_r1 = doc.add_paragraph()
        fmt_par(p_r1, align=WD_ALIGN_PARAGRAPH.CENTER, before=12, after=0, line=1.0)
        append_markdown_text(p_r1, spv1.get("role", "Dosen Pembimbing,"), default_size=12, default_bold=False)

        p_sp1 = doc.add_paragraph()
        fmt_par(p_sp1, align=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=0, line=1.0)

        p_n1 = doc.add_paragraph()
        fmt_par(p_n1, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        r_n1 = p_n1.add_run(spv1.get("name", ""))
        fmt_run(r_n1, size=12, bold=True, underline=True)
        if spv1.get("nip"):
            r_nip1 = p_n1.add_run(f"\nNIP. {spv1.get('nip', '')}")
            fmt_run(r_nip1, size=11)

    if head_dept and head_dept.get("name"):
        p_mengetahui = doc.add_paragraph()
        fmt_par(p_mengetahui, align=WD_ALIGN_PARAGRAPH.CENTER, before=24, after=0, line=1.0)
        r_m = p_mengetahui.add_run("Mengetahui,\n")
        fmt_run(r_m, size=12)
        r_m_role = p_mengetahui.add_run(head_dept.get("role", "Ketua Jurusan Informatika,"))
        fmt_run(r_m_role, size=12)

        p_sp_m = doc.add_paragraph()
        fmt_par(p_sp_m, align=WD_ALIGN_PARAGRAPH.CENTER, before=42, after=0, line=1.0)

        p_m_name = doc.add_paragraph()
        fmt_par(p_m_name, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0)
        r_mn = p_m_name.add_run(head_dept.get("name", ""))
        fmt_run(r_mn, size=12, bold=True, underline=True)
        if head_dept.get("nip"):
            r_mn_nip = p_m_name.add_run(f"\nNIP. {head_dept.get('nip', '')}")
            fmt_run(r_mn_nip, size=11)

def build_preface_page(doc, data: Dict[str, Any]):
    p_h = doc.add_paragraph()
    fmt_par(p_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=18, line=1.5, keep_next=True)
    r_h = p_h.add_run("KATA PENGANTAR")
    fmt_run(r_h, size=12, bold=True)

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

    p_h = doc.add_paragraph()
    fmt_par(p_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=18, line=1.5, keep_next=True)
    r_h = p_h.add_run("ABSTRAK")
    fmt_run(r_h, size=12, bold=True)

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

def build_toc_page(doc, toc_entries: List[Dict[str, Any]], title="DAFTAR ISI"):
    p_h = doc.add_paragraph()
    fmt_par(p_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=18, line=1.5, keep_next=True)
    r_h = p_h.add_run(title.upper())
    fmt_run(r_h, size=12, bold=True)

    # Catatan: Kata 'Halaman' ditiadakan di atas nomor halaman sesuai format resmi Unsoed.
    is_fig_or_table = any(k in title.upper() for k in ["GAMBAR", "TABEL", "LAMPIRAN"])

    for entry in toc_entries:
        level = entry.get("level", 1)
        raw_name = entry.get("title", "")
        page = str(entry.get("page", ""))

        p = doc.add_paragraph()

        if is_fig_or_table:
            # Format Daftar Gambar / Tabel / Lampiran:
            # - Rata kiri (left=0)
            # - Prefix "Gambar X." / "Tabel X." / "Lampiran X." TEBAL (BOLD)
            # - Keterangan gambar/tabel REGULAR (istilah asing dicetak miring)
            # - Dot leaders menuju nomor halaman
            # - Nomor halaman REGULAR (tidak bold)
            fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=2, line=1.5, left=0)
            add_tab_stop(p, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="dot")

            m_prefix = re.match(r'^(Gambar\s+\d+[\.\:]?|Tabel\s+\d+[\.\:]?|Lampiran\s+\d+[\.\:]?)\s*(.*)$', raw_name, re.IGNORECASE)
            if m_prefix:
                prefix_txt = m_prefix.group(1).rstrip('.') + '.'
                caption_txt = m_prefix.group(2).strip()
                r_pfx = p.add_run(f"{prefix_txt} ")
                fmt_run(r_pfx, size=12, bold=True)
                append_markdown_text(p, caption_txt, default_size=12, default_bold=False)
            else:
                append_markdown_text(p, raw_name, default_size=12, default_bold=False)

            r_pg = p.add_run(f"\t{page}")
            fmt_run(r_pg, size=12, bold=False)
        else:
            # Format Daftar Isi:
            # - Level 1 (BAB I, DAFTAR ISI, DAFTAR PUSTAKA): Flush left (left=0), REGULAR font, nomor halaman regular.
            # - Level 2 (1.1 Latar Belakang): Indent 400 twips (~0.7 cm), REGULAR font.
            # - Level 3 (1.1.1 ...): Indent 800 twips (~1.4 cm), REGULAR font.
            left_indent = 0
            if level == 2:
                left_indent = 400   # ~0.7 cm
            elif level == 3:
                left_indent = 800   # ~1.4 cm

            fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=2, line=1.5, left=left_indent)
            add_tab_stop(p, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="dot")

            is_bold = entry.get("bold", False)

            append_markdown_text(p, raw_name, default_size=12, default_bold=is_bold)
            r_pg = p.add_run(f"\t{page}")
            fmt_run(r_pg, size=12, bold=is_bold)

# -----------------------------------------------------------------------------
# GENERATOR DOKUMEN BERBASIS JSON
# -----------------------------------------------------------------------------
def build_report_from_json(data: Dict[str, Any], output_path: str, logo_path: Optional[str] = None):
    doc = Document()

    if not logo_path or not os.path.exists(logo_path):
        candidates = [
            os.path.join(os.path.dirname(__file__), "..", "assets", "unsoed_logo.png"),
            os.path.join(os.path.dirname(__file__), "assets", "unsoed_logo.png"),
            os.path.join("assets", "unsoed_logo.png"),
            os.path.join(os.path.dirname(__file__), "unsoed_logo.png"),
            "unsoed_logo.png"
        ]
        logo_path = next((c for c in candidates if os.path.exists(c)), "unsoed_logo.png")

    cover_style = data.get("cover_style", "full")
    include_cover = data.get("include_cover", True)
    modular_mode = data.get("modular_mode", False) or (cover_style == "header")

    # Inisialisasi Section 0
    sec0 = doc.sections[0]
    sec0.page_width = Twips(PAGE_WIDTH_TWIPS)
    sec0.page_height = Twips(PAGE_HEIGHT_TWIPS)
    sec0.left_margin = Twips(MARGIN_LEFT_TWIPS)
    sec0.top_margin = Twips(MARGIN_TOP_TWIPS)
    sec0.right_margin = Twips(MARGIN_RIGHT_TWIPS)
    sec0.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)

    if include_cover and cover_style == "header":
        # Header identitas praktikum / pengerjaan ringkas di bagian atas halaman 1
        sec0.different_first_page_header_footer = False
        setup_page_number_header(sec0, fmt="decimal", start_num=1, align=WD_ALIGN_PARAGRAPH.RIGHT, different_first_page=False)
        build_lab_header_block(doc, data)
    elif include_cover:
        # Standar full cover page (Tepat 1 halaman tunggal bebas nomor halaman)
        sec0.different_first_page_header_footer = True
        sec0.header.is_linked_to_previous = False
        sec0.footer.is_linked_to_previous = False
        for hdr in [sec0.header, sec0.first_page_header]:
            if hdr.paragraphs:
                hdr.paragraphs[0].text = ""
        for ftr in [sec0.footer, sec0.first_page_footer]:
            if ftr.paragraphs:
                ftr.paragraphs[0].text = ""
        for elem in sec0._sectPr.xpath('w:pgNumType'):
            sec0._sectPr.remove(elem)

        build_cover_page(doc, data, logo_path)

    # SECTION 1: HALAMAN PELENGKAP AWAL (Angka Romawi i, ii, iii... di Kanan Atas)
    has_statement = data.get("include_statement", False if modular_mode else True) and ("statement" in data or data.get("authors"))
    has_approval = data.get("include_approval", False if modular_mode else True) and bool(data.get("supervisors"))
    has_preface = bool(data.get("preface"))
    has_abstract = bool(data.get("abstract"))
    toc_data = data.get("table_of_contents", [])
    tables_toc = data.get("list_of_tables", [])
    figures_toc = data.get("list_of_figures", [])
    appendices_toc = data.get("list_of_appendices", [])

    has_any_prelim = has_statement or has_approval or has_preface or has_abstract or toc_data or tables_toc or figures_toc or appendices_toc

    if has_any_prelim and (cover_style != "header"):
        sec_prelim = doc.add_section()
        sec_prelim.page_width = Twips(PAGE_WIDTH_TWIPS)
        sec_prelim.page_height = Twips(PAGE_HEIGHT_TWIPS)
        sec_prelim.left_margin = Twips(MARGIN_LEFT_TWIPS)
        sec_prelim.top_margin = Twips(MARGIN_TOP_TWIPS)
        sec_prelim.right_margin = Twips(MARGIN_RIGHT_TWIPS)
        sec_prelim.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)

        setup_page_number_header(sec_prelim, fmt="lowerRoman", start_num=1, align=WD_ALIGN_PARAGRAPH.RIGHT, different_first_page=False)

        first_prelim = True

        if has_statement:
            build_statement_page(doc, data)
            first_prelim = False

        if has_approval:
            if not first_prelim:
                doc.add_page_break()
            build_approval_page(doc, data)
            first_prelim = False

        if has_preface:
            if not first_prelim:
                doc.add_page_break()
            build_preface_page(doc, data)
            first_prelim = False

        if has_abstract:
            if not first_prelim:
                doc.add_page_break()
            build_abstract_page(doc, data)
            first_prelim = False

        if toc_data:
            if not first_prelim:
                doc.add_page_break()
            build_toc_page(doc, toc_data, title="DAFTAR ISI")
            first_prelim = False

        if tables_toc:
            if not first_prelim:
                doc.add_page_break()
            build_toc_page(doc, tables_toc, title="DAFTAR TABEL")
            first_prelim = False

        if figures_toc:
            if not first_prelim:
                doc.add_page_break()
            build_toc_page(doc, figures_toc, title="DAFTAR GAMBAR")
            first_prelim = False

        if appendices_toc:
            if not first_prelim:
                doc.add_page_break()
            build_toc_page(doc, appendices_toc, title="DAFTAR LAMPIRAN")
            first_prelim = False

    # SEKSI-SEKSI BAGIAN POKOK / MODUL PRAKTIKUM
    chapters = data.get("chapters", [])
    for ch_idx, chapter in enumerate(chapters):
        if not modular_mode:
            sec_chap = doc.add_section()
            sec_chap.page_width = Twips(PAGE_WIDTH_TWIPS)
            sec_chap.page_height = Twips(PAGE_HEIGHT_TWIPS)
            sec_chap.left_margin = Twips(MARGIN_LEFT_TWIPS)
            sec_chap.top_margin = Twips(MARGIN_TOP_TWIPS)
            sec_chap.right_margin = Twips(MARGIN_RIGHT_TWIPS)
            sec_chap.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)

            setup_page_number_header(
                sec_chap,
                fmt="decimal",
                start_num=1 if (ch_idx == 0 and not has_any_prelim) else None,
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                different_first_page=True
            )
        else:
            # Mode modular / praktikum: mengalir tanpa section break paksa antar modul/langkah
            if ch_idx > 0 and chapter.get("page_break", False):
                doc.add_page_break()

        ch_num = chapter.get("num", "")
        ch_title = chapter.get("title", "")

        if ch_num or ch_title:
            p_ch = doc.add_paragraph()
            align_ch = WD_ALIGN_PARAGRAPH.LEFT if modular_mode else WD_ALIGN_PARAGRAPH.CENTER
            fmt_par(p_ch, align=align_ch, before=14, after=4, line=1.5, keep_next=True)
            if ch_num:
                sep = ". " if modular_mode else "\n"
                r_cn = p_ch.add_run(ch_num.upper() + sep)
                fmt_run(r_cn, size=12, bold=True)
            if ch_title:
                r_ct = p_ch.add_run(ch_title.upper())
                fmt_run(r_ct, size=12, bold=True)

        content_items = chapter.get("content", [])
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
                p = doc.add_paragraph()
                fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=12, after=4, line=1.5, keep_next=True)
                append_markdown_text(p, item.get("text", ""), default_size=12, default_bold=True)

            elif item_type == "heading3":
                p = doc.add_paragraph()
                fmt_par(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=8, after=2, line=1.5, keep_next=True)
                append_markdown_text(p, item.get("text", ""), default_size=12, default_bold=True)

            elif item_type == "paragraph":
                p = doc.add_paragraph()
                fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
                append_markdown_text(p, item.get("text", ""), default_size=12)

            elif item_type == "quote":
                p = doc.add_paragraph()
                fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=4, after=4, line=1.0, left=FIRST_LINE_INDENT_TWIPS)
                append_markdown_text(p, item.get("text", ""), default_size=11, default_italic=True)

            elif item_type == "list":
                items = item.get("items", [])
                ordered = item.get("ordered", False)
                for l_idx, lit in enumerate(items):
                    p = doc.add_paragraph()
                    prefix = f"{chr(97 + l_idx)}. " if ordered else "• "
                    fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=2, line=1.5, left=567, hanging=280)
                    r_pfx = p.add_run(prefix)
                    fmt_run(r_pfx, size=12)
                    append_markdown_text(p, lit, default_size=12)

            elif item_type == "table":
                add_academic_table(
                    doc,
                    headers=item.get("headers", []),
                    rows=item.get("rows", []),
                    col_widths=item.get("col_widths"),
                    caption=item.get("caption"),
                    table_num=item.get("table_num"),
                    source=item.get("source")
                )

            elif item_type == "figure":
                add_academic_figure(
                    doc,
                    image_path=item.get("image_path", ""),
                    caption=item.get("caption", ""),
                    fig_num=item.get("fig_num"),
                    max_width_cm=item.get("width_cm", 13.5)
                )

            elif item_type == "equation":
                add_equation_paragraph(
                    doc,
                    latex=item.get("latex", ""),
                    eq_num=item.get("eq_num")
                )

    # DAFTAR PUSTAKA (SEKSI TERSENDIRI DENGAN NOMOR LANJUTAN)
    references = data.get("references", [])
    if references:
        sec_ref = doc.add_section()
        sec_ref.page_width = Twips(PAGE_WIDTH_TWIPS)
        sec_ref.page_height = Twips(PAGE_HEIGHT_TWIPS)
        sec_ref.left_margin = Twips(MARGIN_LEFT_TWIPS)
        sec_ref.top_margin = Twips(MARGIN_TOP_TWIPS)
        sec_ref.right_margin = Twips(MARGIN_RIGHT_TWIPS)
        sec_ref.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)
        setup_page_number_header(sec_ref, fmt="decimal", start_num=None, align=WD_ALIGN_PARAGRAPH.RIGHT, different_first_page=True)

        p_ref_h = doc.add_paragraph()
        fmt_par(p_ref_h, align=WD_ALIGN_PARAGRAPH.CENTER, before=12, after=18, line=1.5, keep_next=True)
        r_rh = p_ref_h.add_run("DAFTAR PUSTAKA")
        fmt_run(r_rh, size=12, bold=True)

        for ref in references:
            add_apa_reference(doc, ref)

    # LAMPIRAN
    appendices = data.get("appendices", [])
    if appendices:
        for app_idx, app in enumerate(appendices):
            sec_app = doc.add_section()
            sec_app.page_width = Twips(PAGE_WIDTH_TWIPS)
            sec_app.page_height = Twips(PAGE_HEIGHT_TWIPS)
            sec_app.left_margin = Twips(MARGIN_LEFT_TWIPS)
            sec_app.top_margin = Twips(MARGIN_TOP_TWIPS)
            sec_app.right_margin = Twips(MARGIN_RIGHT_TWIPS)
            sec_app.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)

            app_num = app.get("num", f"Lampiran {app_idx + 1}")
            app_title = app.get("title", "")
            setup_page_number_header(sec_app, fmt="decimal", start_num=None, align=WD_ALIGN_PARAGRAPH.RIGHT, different_first_page=False, left_header_text=f"{app_num}.")

            p_app_h = doc.add_paragraph()
            fmt_par(p_app_h, align=WD_ALIGN_PARAGRAPH.LEFT, before=12, after=12, line=1.5, keep_next=True)
            r_an = p_app_h.add_run(f"{app_num}. ")
            fmt_run(r_an, size=12, bold=True)
            r_at = p_app_h.add_run(app_title)
            fmt_run(r_at, size=12, bold=True)

            for it in app.get("content", []):
                t = it.get("type", "paragraph")
                if t == "paragraph":
                    p = doc.add_paragraph()
                    fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=6, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
                    append_markdown_text(p, it.get("text", ""), default_size=12)
                elif t == "figure":
                    add_academic_figure(doc, it.get("image_path", ""), it.get("caption", ""), it.get("fig_num"))
                elif t == "table":
                    add_academic_table(doc, it.get("headers", []), it.get("rows", []), it.get("col_widths"), it.get("caption"), it.get("table_num"))

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    print(f"[SUCCESS] Dokumen laporan (JSON mode) berhasil dibangun: {output_path}")

# -----------------------------------------------------------------------------
# GENERATOR DOKUMEN BERBASIS MARKDOWN (.MD) LANGSUNG
# -----------------------------------------------------------------------------
def build_report_from_markdown(md_path: str, output_path: str, logo_path: Optional[str] = None):
    """
    Mengonversi berkas laporan Markdown (.md) langsung menjadi dokumen Word .docx
    yang 100% mematuhi aturan penulisan resmi Buku Pedoman Unsoed.
    """
    if not os.path.exists(md_path):
        raise FileNotFoundError(f"Berkas Markdown tidak ditemukan: {md_path}")

    with open(md_path, 'r', encoding='utf-8') as f:
        md_text = f.read()

    lines = md_text.splitlines()

    # Ekstraksi metadata sampul dari awal teks Markdown
    title = ""
    author = ""
    nim = ""
    doc_type = "LAPORAN KERJA PRAKTIK"

    for l in lines[:40]:
        st = l.strip()
        if not title and st.startswith('# '):
            title = st[2:].strip()
        elif '**LAPORAN ' in st or 'LAPORAN ' in st:
            m_dt = re.search(r'(LAPORAN [A-Z\s]+|PROPOSAL [A-Z\s]+)', st)
            if m_dt:
                doc_type = m_dt.group(1).strip()
        elif '* **Nama**:' in st or 'Nama :' in st or 'Nama\t:' in st:
            author = re.sub(r'[*_\t]|Nama\s*:', '', st).strip()
        elif '* **NIM**:' in st or 'NIM :' in st or 'NIM\t:' in st:
            nim = re.sub(r'[*_\t]|NIM\s*:', '', st).strip()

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

    if not logo_path or not os.path.exists(logo_path):
        candidates = [
            os.path.join(os.path.dirname(__file__), "..", "assets", "unsoed_logo.png"),
            os.path.join(os.path.dirname(__file__), "assets", "unsoed_logo.png"),
            os.path.join("assets", "unsoed_logo.png"),
            os.path.join(os.path.dirname(__file__), "unsoed_logo.png"),
            "unsoed_logo.png"
        ]
        logo_path = next((c for c in candidates if os.path.exists(c)), "unsoed_logo.png")

    # SECTION 0: COVER
    sec_cover = doc.sections[0]
    sec_cover.page_width = Twips(PAGE_WIDTH_TWIPS)
    sec_cover.page_height = Twips(PAGE_HEIGHT_TWIPS)
    sec_cover.left_margin = Twips(MARGIN_LEFT_TWIPS)
    sec_cover.top_margin = Twips(MARGIN_TOP_TWIPS)
    sec_cover.right_margin = Twips(MARGIN_RIGHT_TWIPS)
    sec_cover.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)
    sec_cover.different_first_page_header_footer = True
    sec_cover.header.is_linked_to_previous = False
    sec_cover.footer.is_linked_to_previous = False
    for hdr in [sec_cover.header, sec_cover.first_page_header]:
        if hdr.paragraphs:
            hdr.paragraphs[0].text = ""
    for ftr in [sec_cover.footer, sec_cover.first_page_footer]:
        if ftr.paragraphs:
            ftr.paragraphs[0].text = ""
    for elem in sec_cover._sectPr.xpath('w:pgNumType'):
        sec_cover._sectPr.remove(elem)

    build_cover_page(doc, data_header, logo_path)

    # SECTION 1: PRELIMINARY (Romawi i, ii..)
    sec_prelim = doc.add_section()
    sec_prelim.page_width = Twips(PAGE_WIDTH_TWIPS)
    sec_prelim.page_height = Twips(PAGE_HEIGHT_TWIPS)
    sec_prelim.left_margin = Twips(MARGIN_LEFT_TWIPS)
    sec_prelim.top_margin = Twips(MARGIN_TOP_TWIPS)
    sec_prelim.right_margin = Twips(MARGIN_RIGHT_TWIPS)
    sec_prelim.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)
    setup_page_number_header(sec_prelim, fmt="lowerRoman", start_num=1, align=WD_ALIGN_PARAGRAPH.RIGHT, different_first_page=False)

    diagrams_dir = os.path.join(os.path.dirname(os.path.abspath(md_path)), "rendered_diagrams")

    i = 0
    in_code_block = False
    code_tag = ""
    code_buffer = []
    table_buffer = []
    in_daftar_isi = False
    is_fig_or_table_list = False
    has_started_prelim = False
    has_started_body = False

    def flush_table():
        nonlocal table_buffer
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
            add_academic_table(doc, headers=headers, rows=data_rows)
        table_buffer = []

    while i < len(lines):
        line = lines[i]
        st = line.strip()

        # Lewati komentar HTML markdown
        if st.startswith('<!--') and '-->' in st:
            i += 1
            continue

        # Handle garis pemisah halaman eksplisit (--- / ***)
        if st in ('---', '***', '___'):
            flush_table()
            doc.add_page_break()
            i += 1
            continue

        # Handle Blok Kode / Mermaid / Persamaan Matematika
        if st.startswith('```'):
            flush_table()
            if in_code_block:
                in_code_block = False
                code_text = "\n".join(code_buffer)
                if code_tag in ('math', 'latex', 'equation'):
                    # Blok persamaan matematika native OMML
                    add_equation_paragraph(doc, code_text)
                else:
                    is_mermaid = any(k in code_text for k in ['graph TD', 'graph LR', 'classDiagram', 'erDiagram', 'sequenceDiagram', 'flowchart TD', 'flowchart LR'])

                    if is_mermaid:
                        # Ambil caption baris berikutnya jika ada
                        caption_text = None
                        if i + 1 < len(lines):
                            nxt = lines[i + 1].strip()
                            if nxt.startswith('Gambar ') or nxt.startswith('*Gambar '):
                                caption_text = nxt.strip('*_')
                                i += 1
                        safe_name = f"diag_{abs(hash(code_text)) % 100000}"
                        img_path = os.path.join(diagrams_dir, f"{safe_name}.png")
                        render_mermaid_to_png(code_text, img_path)
                        if os.path.exists(img_path):
                            add_academic_figure(doc, img_path, caption=caption_text or "Diagram Arsitektur Sistem")
                    else:
                        # Kode monospaced
                        p_code = doc.add_paragraph()
                        fmt_par(p_code, align=WD_ALIGN_PARAGRAPH.LEFT, before=4, after=4, line=1.0, left=567)
                        r_c = p_code.add_run(code_text)
                        r_c.font.name = "Consolas"
                        r_c.font.size = Pt(9.5)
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

        # Handle Tabel Markdown
        if st.startswith('|') and st.endswith('|'):
            table_buffer.append(st)
            i += 1
            continue
        elif table_buffer:
            flush_table()

        if not st:
            i += 1
            continue

        # Handle Rumus Blok Satu Baris ($$ ... $$)
        if st.startswith('$$') and st.endswith('$$') and len(st) >= 4:
            flush_table()
            eq_content = st[2:-2].strip()
            add_equation_paragraph(doc, eq_content)
            i += 1
            continue

        # Handle Rumus Blok Satu Baris dengan Nomor ($$ ... $$ (1) atau $$ ... $$ (3.1))
        m_eq_num = re.match(r'^\$\$(.*?)\$\$\s*(?:\(([\d\.]+)\)|\(([\d]+)\))?$', st)
        if m_eq_num and m_eq_num.group(1).strip() and (m_eq_num.group(2) or m_eq_num.group(3)):
            flush_table()
            eq_content = m_eq_num.group(1).strip()
            eq_num = m_eq_num.group(2) or m_eq_num.group(3)
            add_equation_paragraph(doc, eq_content, eq_num)
            i += 1
            continue

        # Handle Awal Blok Rumus Multi-baris ($$)
        if st == '$$' or (st.startswith('$$') and not st.endswith('$$')):
            flush_table()
            eq_lines = [st[2:].strip()] if len(st) > 2 else []
            i += 1
            eq_num = None
            while i < len(lines):
                cur = lines[i].strip()
                if '$$' in cur:
                    m_close = re.match(r'^(.*?)\$\$\s*(?:\(([\d\.]+)\)|\(([\d]+)\))?$', cur)
                    if m_close:
                        if m_close.group(1).strip():
                            eq_lines.append(m_close.group(1).strip())
                        if m_close.group(2) or m_close.group(3):
                            eq_num = m_close.group(2) or m_close.group(3)
                    i += 1
                    break
                else:
                    eq_lines.append(cur)
                    i += 1
            eq_full = " ".join(eq_lines).strip()
            if eq_full:
                add_equation_paragraph(doc, eq_full, eq_num)
            continue

        # Handle Blok LaTeX Standar (\begin{equation} atau \begin{align})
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
            eq_full = "\n".join(eq_lines).strip()
            add_equation_paragraph(doc, eq_full, eq_num)
            continue

        # Handle Transisi Bab (BAB I s.d. BAB V)
        if st.startswith('## BAB ') or st.startswith('# BAB '):
            flush_table()
            in_daftar_isi = False
            is_fig_or_table_list = False
            heading_txt = re.sub(r'^#+\s*', '', st).strip()
            is_bab1 = ('BAB I' in heading_txt) and not has_started_body

            sec_chap = doc.add_section()
            sec_chap.page_width = Twips(PAGE_WIDTH_TWIPS)
            sec_chap.page_height = Twips(PAGE_HEIGHT_TWIPS)
            sec_chap.left_margin = Twips(MARGIN_LEFT_TWIPS)
            sec_chap.top_margin = Twips(MARGIN_TOP_TWIPS)
            sec_chap.right_margin = Twips(MARGIN_RIGHT_TWIPS)
            sec_chap.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)

            setup_page_number_header(
                sec_chap,
                fmt="decimal",
                start_num=1 if is_bab1 else None,
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                different_first_page=True
            )
            has_started_body = True

            p_ch = doc.add_paragraph()
            fmt_par(p_ch, align=WD_ALIGN_PARAGRAPH.CENTER, before=12, after=4, line=1.5, keep_next=True)
            # Jika ada titik atau enter, pisahkan BAB X dan JUDUL BAB
            m_ch = re.match(r'^(BAB\s+[IVXLCDM]+)[\.\s\-:]+(.*)$', heading_txt, re.IGNORECASE)
            if m_ch:
                r1 = p_ch.add_run(m_ch.group(1).upper() + "\n")
                fmt_run(r1, size=12, bold=True)
                r2 = p_ch.add_run(m_ch.group(2).upper())
                fmt_run(r2, size=12, bold=True)
            else:
                r = p_ch.add_run(heading_txt.upper())
                fmt_run(r, size=12, bold=True)
            i += 1
            continue

        # Handle Halaman Pelengkap Awal (Heading 2 ## ...)
        if st.startswith('## '):
            flush_table()
            sub_title = st[3:].strip()
            if sub_title.upper() in ['PERNYATAAN', 'LEMBAR PENGESAHAN', 'KATA PENGANTAR', 'ABSTRAK', 'DAFTAR ISI', 'DAFTAR GAMBAR', 'DAFTAR TABEL', 'DAFTAR LAMPIRAN']:
                # Setiap halaman pelengkap awal berada pada halaman tersendiri (tidak bertumpuk)
                if has_started_prelim:
                    doc.add_page_break()
                has_started_prelim = True

                in_daftar_isi = (sub_title.upper() == 'DAFTAR ISI' or 'DAFTAR' in sub_title.upper())
                is_fig_or_table_list = sub_title.upper() in ['DAFTAR GAMBAR', 'DAFTAR TABEL', 'DAFTAR LAMPIRAN']

                p_hd = doc.add_paragraph()
                fmt_par(p_hd, align=WD_ALIGN_PARAGRAPH.CENTER, before=18, after=18, line=1.5, keep_next=True)
                append_markdown_text(p_hd, sub_title.upper(), default_size=12, default_bold=True)
            elif re.match(r'^\d+\.\d+', sub_title):
                # Subbab 1.1 Judul Subbab
                in_daftar_isi = False
                is_fig_or_table_list = False
                p_s = doc.add_paragraph()
                fmt_par(p_s, align=WD_ALIGN_PARAGRAPH.LEFT, before=12, after=4, line=1.5, keep_next=True)
                append_markdown_text(p_s, sub_title, default_size=12, default_bold=True)
            elif sub_title.upper() == 'DAFTAR PUSTAKA':
                sec_ref = doc.add_section()
                sec_ref.page_width = Twips(PAGE_WIDTH_TWIPS)
                sec_ref.page_height = Twips(PAGE_HEIGHT_TWIPS)
                sec_ref.left_margin = Twips(MARGIN_LEFT_TWIPS)
                sec_ref.top_margin = Twips(MARGIN_TOP_TWIPS)
                sec_ref.right_margin = Twips(MARGIN_RIGHT_TWIPS)
                sec_ref.bottom_margin = Twips(MARGIN_BOTTOM_TWIPS)
                setup_page_number_header(sec_ref, fmt="decimal", start_num=None, align=WD_ALIGN_PARAGRAPH.RIGHT, different_first_page=True)
                p_ref = doc.add_paragraph()
                fmt_par(p_ref, align=WD_ALIGN_PARAGRAPH.CENTER, before=12, after=18, line=1.5, keep_next=True)
                r_rf = p_ref.add_run("DAFTAR PUSTAKA")
                fmt_run(r_rf, size=12, bold=True)
            else:
                in_daftar_isi = False
                is_fig_or_table_list = False
                if not has_started_body:
                    has_started_body = True
                    setup_page_number_header(doc.sections[-1], fmt="decimal", start_num=1, align=WD_ALIGN_PARAGRAPH.RIGHT, different_first_page=False)
                p_s = doc.add_paragraph()
                fmt_par(p_s, align=WD_ALIGN_PARAGRAPH.LEFT, before=12, after=4, line=1.5, keep_next=True)
                append_markdown_text(p_s, sub_title, default_size=12, default_bold=True)
            i += 1
            continue

        # Handle Sub-subbab ###
        if st.startswith('### '):
            flush_table()
            sub3_title = st[4:].strip()
            p_s3 = doc.add_paragraph()
            fmt_par(p_s3, align=WD_ALIGN_PARAGRAPH.LEFT, before=8, after=2, line=1.5, keep_next=True)
            append_markdown_text(p_s3, sub3_title, default_size=12, default_bold=True)
            i += 1
            continue

        # Handle Item Daftar Isi / Gambar / Tabel dengan Dot Leaders
        if in_daftar_isi and ('...' in st or '\t' in st or re.search(r'\s+[—\.\-]+\s+([ivxlcdm\d]+)$', st, re.I)):
            m_toc = re.match(r'^(.*?)\s+[—\.\-]+\s+([ivxlcdm\d]+)$', st.lstrip('*-\t '), re.I)
            if m_toc:
                t_item = m_toc.group(1).replace('**', '').strip()
                p_item = m_toc.group(2).strip()
                p_t = doc.add_paragraph()

                if is_fig_or_table_list:
                    # Daftar Gambar / Tabel / Lampiran: prefix bold, judul regular (istilah asing miring), nomor regular
                    fmt_par(p_t, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=2, line=1.5, left=0)
                    add_tab_stop(p_t, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="dot")

                    m_pfx = re.match(r'^(Gambar\s+\d+[\.\:]?|Tabel\s+\d+[\.\:]?|Lampiran\s+\d+[\.\:]?)\s*(.*)$', t_item, re.I)
                    if m_pfx:
                        pfx_txt = m_pfx.group(1).rstrip('.') + '.'
                        cap_txt = m_pfx.group(2).strip()
                        r_pfx = p_t.add_run(f"{pfx_txt} ")
                        fmt_run(r_pfx, size=12, bold=True)
                        append_markdown_text(p_t, cap_txt, default_size=12, default_bold=False)
                    else:
                        append_markdown_text(p_t, t_item, default_size=12, default_bold=False)

                    r_pg = p_t.add_run(f"\t{p_item}")
                    fmt_run(r_pg, size=12, bold=False)
                else:
                    # Daftar Isi: regular font, indentasi sub-level, nomor regular
                    is_sub = bool(re.match(r'^\d+\.\d+', t_item))
                    is_sub3 = bool(re.match(r'^\d+\.\d+\.\d+', t_item))
                    left_ind = 800 if is_sub3 else (400 if is_sub else 0)

                    fmt_par(p_t, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=2, line=1.5, left=left_ind)
                    add_tab_stop(p_t, pos_twips=TEXT_WIDTH_TWIPS, val="right", leader="dot")
                    append_markdown_text(p_t, t_item, default_size=12, default_bold=False)
                    r_pg = p_t.add_run(f"\t{p_item}")
                    fmt_run(r_pg, size=12, bold=False)

                i += 1
                continue

        # Handle Daftar Pustaka (jika sudah melewati header DAFTAR PUSTAKA)
        if not has_started_body:
            # Bagian Awal
            p = doc.add_paragraph()
            fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=4, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
            append_markdown_text(p, st, default_size=12)
        else:
            # Bagian Pokok / Daftar Pustaka
            p = doc.add_paragraph()
            fmt_par(p, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=1.5, first=FIRST_LINE_INDENT_TWIPS)
            append_markdown_text(p, st, default_size=12)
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
        print("Penggunaan: python report_build.py <input.json | input.md> <output.docx> [--logo <path>]")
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
        build_report_from_json(data, docx_path, logo_path)
    elif input_path.lower().endswith(".md"):
        build_report_from_markdown(input_path, docx_path, logo_path)
    else:
        print(f"[ERROR] Format berkas tidak dikenali (harus .json atau .md): {input_path}")
        sys.exit(1)

if __name__ == "__main__":
    main()
