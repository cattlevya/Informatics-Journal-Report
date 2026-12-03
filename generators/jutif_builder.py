#!/usr/bin/env python3
"""jutif_build.py - build a JUTIF-format manuscript (.docx) from a JSON content file.

Usage:  python3 jutif_build.py paper.json out.docx [--pdf] [--no-paginate]
Needs:  python-docx, Pillow  (pip install python-docx pillow --break-system-packages)
Optional: pandoc (LaTeX -> editable Word equations), soffice (page count + PDF preview)
"""
import sys, os, re, json, copy, subprocess, tempfile, shutil, math
from docx import Document
from docx.shared import Pt, Cm, Twips, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import qn, nsdecls
from lxml import etree

FONT = "Times New Roman"
TEXT_W = 9070                      # text width in twips (A4 - 2.5cm - 2.5cm)
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
             'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
             'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc',
             'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
             'sectPr', 'pPrChange']
TCPR_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar',
              'textDirection', 'tcFitText', 'vAlign', 'hideMark']
LABELS = {"en": {"fig": "Figure", "tab": "Table", "eq": "Equation"},
          "id": {"fig": "Gambar", "tab": "Tabel", "eq": "Persamaan"}}

# ----------------------------------------------------------------------------- low-level helpers
def W(tag): return qn("w:" + tag)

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

def ppr_add(p, xml):
    el = parse_xml(re.sub(r"^<(w:\w+)", lambda m: "<%s %s" % (m.group(1), nsdecls("w")), xml, count=1))
    insert_ordered(p._p.get_or_add_pPr(), el, PPR_ORDER)

def set_fonts(rpr, name=FONT):
    for ex in rpr.findall(W("rFonts")):
        rpr.remove(ex)
    rf = OxmlElement("w:rFonts")
    for a in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(qn("w:" + a), name)
    rpr.insert(0, rf)

def fmt_run(r, size=None, bold=None, italic=None, color=None, sup=False, sub=False, underline=False, caps=None):
    rpr = r._r.get_or_add_rPr()
    set_fonts(rpr)
    if size: r.font.size = Pt(size)
    if bold is not None: r.font.bold = bold
    if italic is not None: r.font.italic = italic
    if color: r.font.color.rgb = __import__("docx.shared", fromlist=["RGBColor"]).RGBColor.from_string(color)
    if sup: r.font.superscript = True
    if sub: r.font.subscript = True
    if underline: r.font.underline = True
    if caps is not None: r.font.all_caps = caps
    return r

def fmt_par(p, align=None, before=None, after=None, line=None, first=None, left=None, right=None,
            hanging=None, keep_next=None, keep_lines=None, page_break_before=None):
    pf = p.paragraph_format
    if align is not None: p.alignment = align
    if before is not None: pf.space_before = Pt(before)
    if after is not None: pf.space_after = Pt(after)
    if line is not None: pf.line_spacing = line
    if left is not None: pf.left_indent = Twips(left)
    if right is not None: pf.right_indent = Twips(right)
    if first is not None: pf.first_line_indent = Twips(first)
    if hanging is not None: pf.first_line_indent = Twips(-hanging)
    if keep_next is not None: pf.keep_with_next = keep_next
    if keep_lines is not None: pf.keep_together = keep_lines
    if page_break_before is not None: pf.page_break_before = page_break_before
    return p

def tabs(p, stops):
    """stops: list of (kind, pos) ; kind in left/center/right/clear"""
    xml = "<w:tabs %s>%s</w:tabs>" % (nsdecls("w"), "".join('<w:tab w:val="%s" w:pos="%d"/>' % s for s in stops))
    insert_ordered(p._p.get_or_add_pPr(), parse_xml(xml), PPR_ORDER)

def pborder(p, **sides):
    """sides: top/bottom=(sz, color, space)"""
    inner = "".join('<w:%s w:val="single" w:sz="%d" w:space="%d" w:color="%s"/>' % (k, v[0], v[2], v[1])
                    for k, v in sides.items())
    insert_ordered(p._p.get_or_add_pPr(), parse_xml("<w:pBdr %s>%s</w:pBdr>" % (nsdecls("w"), inner)), PPR_ORDER)

def style_rpr(style, size, bold=False, italic=False, caps=False, color="000000"):
    rpr = style.element.get_or_add_rPr()
    for ch in list(rpr):
        rpr.remove(ch)
    set_fonts(rpr)
    if bold: rpr.append(OxmlElement("w:b")); rpr.append(OxmlElement("w:bCs"))
    if italic: rpr.append(OxmlElement("w:i")); rpr.append(OxmlElement("w:iCs"))
    if caps: rpr.append(OxmlElement("w:caps"))
    c = OxmlElement("w:color"); c.set(qn("w:val"), color); rpr.append(c)
    for t in ("sz", "szCs"):
        e = OxmlElement("w:" + t); e.set(qn("w:val"), str(int(size * 2))); rpr.append(e)

def add_hyperlink(p, url, text, size, part, color="0563C1"):
    rid = part.relate_to(url, RT.HYPERLINK, is_external=True)
    h = OxmlElement("w:hyperlink"); h.set(qn("r:id"), rid); h.set(qn("w:history"), "1")
    r = OxmlElement("w:r"); rpr = OxmlElement("w:rPr"); set_fonts(rpr)
    c = OxmlElement("w:color"); c.set(qn("w:val"), color); rpr.append(c)
    for t in ("sz", "szCs"):
        e = OxmlElement("w:" + t); e.set(qn("w:val"), str(int(size * 2))); rpr.append(e)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rpr.append(u)
    r.append(rpr)
    t = OxmlElement("w:t"); t.text = text; t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); r.append(t)
    h.append(r); p._p.append(h)

def field(p, instr, size, bold=False, cached_text="1"):
    for typ in ("begin", None, "separate", "text", "end"):
        r = p.add_run()
        fmt_run(r, size=size, bold=bold)
        if typ == "text":
            r.text = str(cached_text)
        elif typ is None:
            it = OxmlElement("w:instrText"); it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            it.text = " %s " % instr; r._r.append(it)
        else:
            fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), typ); r._r.append(fc)

def add_seq_caption(p, label, num, caption_text, ctx, size, bm_id):
    ns = nsdecls("w")
    bm_name = f"_Ref_{label}_{num}"
    p._p.append(parse_xml(f'<w:bookmarkStart {ns} w:id="{bm_id}" w:name="{bm_name}"/>'))
    fmt_run(p.add_run(f"{label} "), size)
    field(p, f"SEQ {label} \\* ARABIC", size, cached_text=str(num))
    p._p.append(parse_xml(f'<w:bookmarkEnd {ns} w:id="{bm_id}"/>'))
    fmt_run(p.add_run(". "), size)
    add_inline(p, caption_text, ctx, size)

# ----------------------------------------------------------------------------- tables
def tc_props(cell, width=None, borders=None, fill=None, valign=None, span=None, margins=None):
    tcPr = cell._tc.get_or_add_tcPr()
    if width is not None:
        w = OxmlElement("w:tcW"); w.set(qn("w:w"), str(width)); w.set(qn("w:type"), "dxa")
        insert_ordered(tcPr, w, TCPR_ORDER)
    if span:
        g = OxmlElement("w:gridSpan"); g.set(qn("w:val"), str(span)); insert_ordered(tcPr, g, TCPR_ORDER)
    if borders is not None:
        b = OxmlElement("w:tcBorders")
        for side in ("top", "left", "bottom", "right"):
            e = OxmlElement("w:" + side)
            v = borders.get(side)
            if v:
                e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(v)); e.set(qn("w:space"), "0"); e.set(qn("w:color"), "000000")
            else:
                e.set(qn("w:val"), "nil")
            b.append(e)
        insert_ordered(tcPr, b, TCPR_ORDER)
    if fill:
        s = OxmlElement("w:shd"); s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), fill)
        insert_ordered(tcPr, s, TCPR_ORDER)
    if margins is not None:
        m = OxmlElement("w:tcMar")
        for side in ("top", "left", "bottom", "right"):
            e = OxmlElement("w:" + side); e.set(qn("w:w"), str(margins.get(side, 0))); e.set(qn("w:type"), "dxa"); m.append(e)
        insert_ordered(tcPr, m, TCPR_ORDER)
    if valign:
        v = OxmlElement("w:vAlign"); v.set(qn("w:val"), valign); insert_ordered(tcPr, v, TCPR_ORDER)

def tbl_props(table, width_type="dxa", width=None, jc=None, indent=None, fixed=False, cell_mar=None):
    tbl = table._tbl
    tblPr = tbl.tblPr
    for ch in list(tblPr):
        tblPr.remove(ch)
    if width is not None:
        w = OxmlElement("w:tblW"); w.set(qn("w:w"), str(width)); w.set(qn("w:type"), width_type); tblPr.append(w)
    if jc:
        j = OxmlElement("w:jc"); j.set(qn("w:val"), jc); tblPr.append(j)
    if indent is not None:
        i = OxmlElement("w:tblInd"); i.set(qn("w:w"), str(indent)); i.set(qn("w:type"), "dxa"); tblPr.append(i)
    if fixed:
        l = OxmlElement("w:tblLayout"); l.set(qn("w:type"), "fixed"); tblPr.append(l)
    if cell_mar:
        m = OxmlElement("w:tblCellMar")
        top_bot = 80
        lr = cell_mar if isinstance(cell_mar, int) else 100
        for side, val in (("top", top_bot), ("bottom", top_bot), ("left", lr), ("right", lr)):
            e = OxmlElement("w:" + side); e.set(qn("w:w"), str(val)); e.set(qn("w:type"), "dxa"); m.append(e)
        tblPr.append(m)

def set_grid(table, widths):
    grid = table._tbl.tblGrid
    for gc, w in zip(grid.findall(W("gridCol")), widths):
        gc.set(qn("w:w"), str(w))

def row_height(row, h, rule="atLeast"):
    trPr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:trHeight"); e.set(qn("w:val"), str(h)); e.set(qn("w:hRule"), rule); trPr.append(e)

def no_split(row):
    trPr = row._tr.get_or_add_trPr(); trPr.append(OxmlElement("w:cantSplit"))

# ----------------------------------------------------------------------------- CC-BY badge
def make_cc_badge(path):
    from PIL import Image, ImageDraw, ImageFont
    S = 8
    w, h = 88 * S, 31 * S
    im = Image.new("RGB", (w, h), (20, 20, 20))
    d = ImageDraw.Draw(im)
    d.rectangle([S, S, w - S - 1, 22 * S], fill=(171, 178, 171))
    d.rectangle([0, 0, w - 1, h - 1], outline=(20, 20, 20), width=S)
    def circ(cx, cy, r, fill, outline=None, wd=0):
        d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=fill, outline=outline, width=wd)
    cy = 14 * S
    circ(22 * S, cy, 12 * S, (255, 255, 255), (20, 20, 20), S)           # cc circle
    try:
        f = ImageFont.truetype("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf", 12 * S)
        fs = ImageFont.truetype("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf", 7 * S)
    except Exception:
        f = fs = ImageFont.load_default()
    d.text((22 * S, cy), "cc", fill=(20, 20, 20), font=f, anchor="mm")
    circ(64 * S, cy, 12 * S, (255, 255, 255), (20, 20, 20), S)           # BY circle
    d.ellipse([61 * S, 6 * S + S, 67 * S, 12 * S + S], fill=(20, 20, 20))
    d.rectangle([60 * S, 13 * S + S, 68 * S, 21 * S], fill=(20, 20, 20))
    d.text((w // 2 + 14 * S, 27 * S), "BY", fill=(255, 255, 255), font=fs, anchor="mm")
    im.save(path, dpi=(600, 600))

# ----------------------------------------------------------------------------- inline markup
URL_RE = re.compile(r"https?://[^\s<>\"]+")
TOKEN_RE = re.compile(r"(\$\$.+?\$\$|\$[^\$\n]+?\$|\*\*.+?\*\*|\*.+?\*|\^.+?\^|~.+?~|\[@[^\]]+\]|\{(?:fig|tab|eq):[^}]+\}|https?://[^\s<>\"]+)")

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

class Ctx:
    """numbering of citations / figures / tables / equations (filled in the pre-pass)"""
    def __init__(self, lang="en"):
        self.cite = {}      # key -> n
        self.num = {"fig": {}, "tab": {}, "eq": {}}
        self.lang = lang
        self.part = None
        self.used_x = {"fig": set(), "tab": set(), "eq": set()}

def cite_text(keys, ctx):
    nums = sorted({ctx.cite[k] for k in keys})
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        if j - i >= 2:
            out.append("[%d]–[%d]" % (nums[i], nums[j]))
        else:
            out.extend("[%d]" % n for n in nums[i:j + 1])
        i = j + 1
    return ", ".join(out)

def add_inline(p, text, ctx, size, bold=None, italic=None, sup=False, sub=False):
    text = text.replace("\\*", "\x00")
    for tok in TOKEN_RE.split(text):
        if not tok:
            continue
        def lit(s):
            return s.replace("\x00", "*")

        # Deteksi rumus matematika inline ($...$ atau $$...$$)
        if (tok.startswith("$$") and tok.endswith("$$") and len(tok) >= 4) or \
           (tok.startswith("$") and tok.endswith("$") and len(tok) >= 2 and not tok.startswith("$$")):
            eq_content = tok.strip("$").strip()
            if eq_content:
                p._p.append(latex_to_omml(eq_content))
                continue

        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            add_inline(p, tok[2:-2].replace("\x00", "\\*"), ctx, size, True, italic, sup, sub)
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            add_inline(p, tok[1:-1].replace("\x00", "\\*"), ctx, size, bold, True, sup, sub)
        elif tok.startswith("^") and tok.endswith("^") and len(tok) > 2:
            add_inline(p, tok[1:-1], ctx, size, bold, italic, True, sub)
        elif tok.startswith("~") and tok.endswith("~") and len(tok) > 2:
            add_inline(p, tok[1:-1], ctx, size, bold, italic, sup, True)
        elif tok.startswith("[@"):
            keys = [k.strip().lstrip("@") for k in tok[2:-1].split(",")]
            fmt_run(p.add_run(cite_text(keys, ctx)), size, bold, italic, sup=sup, sub=sub)
        elif tok.startswith("{") and ":" in tok:
            kind, ident = tok[1:-1].split(":", 1)
            n = ctx.num[kind][ident]
            ctx.used_x[kind].add(ident)
            s = "%s (%d)" % (LABELS[ctx.lang][kind], n) if kind == "eq" else "%s %d" % (LABELS[ctx.lang][kind], n)
            fmt_run(p.add_run(s), size, bold, italic, sup=sup, sub=sub)
        elif tok.startswith("http"):
            trail = ""
            while tok and tok[-1] in ".,;:)":
                trail = tok[-1] + trail; tok = tok[:-1]
            add_hyperlink(p, tok, tok, size, ctx.part)
            if trail:
                fmt_run(p.add_run(trail), size, bold, italic)
        else:
            fmt_run(p.add_run(lit(tok)), size, bold, italic, sup=sup, sub=sub)

def plain(text):
    t = re.sub(r"\[@[^\]]+\]", "", text)
    t = re.sub(r"\{(fig|tab|eq):[^}]+\}", "X", t)
    t = re.sub(r"\$[^\$\n]+?\$", "formula", t)
    return re.sub(r"[*^~]", "", t)

# ----------------------------------------------------------------------------- equations
def latex_to_omml(latex):
    """editable Word equation via latex2mathml + MML2OMML.XSL, or pandoc, with fallback."""
    clean = clean_latex(latex)
    if not clean:
        om = etree.Element("{%s}oMath" % M_NS, nsmap={"m": M_NS})
        return om

    # 1. Try latex2mathml + Microsoft Office MML2OMML.XSL stylesheet
    try:
        from latex2mathml.converter import convert as latex2mathml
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
            mml = latex2mathml(clean)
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

    # 2. Try pandoc if installed
    try:
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, "e.md"); out = os.path.join(td, "e.docx")
            open(src, "w", encoding="utf8").write("$" + clean + "$\n")
            subprocess.run(["pandoc", src, "-f", "markdown", "-o", out], check=True, capture_output=True, timeout=15)
            import zipfile
            xml = zipfile.ZipFile(out).read("word/document.xml")
            root = etree.fromstring(xml)
            om = root.find(".//{%s}oMath" % M_NS)
            if om is not None:
                return copy.deepcopy(om)
    except Exception:
        pass

    # 3. Fallback to plain-text OMML run
    om = etree.Element("{%s}oMath" % M_NS, nsmap={"m": M_NS})
    r = etree.SubElement(om, "{%s}r" % M_NS); t = etree.SubElement(r, "{%s}t" % M_NS); t.text = clean
    return om

# ----------------------------------------------------------------------------- numbering (1. / 1.1. / 1.1.1.)
def add_heading_numbering(doc):
    numbering = doc.part.numbering_part.element
    absid = 90
    lv = ""
    for i in range(9):
        txt = ".".join("%%%d" % (k + 1) for k in range(i + 1)) + "."
        left = 567
        lv += ('<w:lvl w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%s"/>'
               '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="%d" w:hanging="567"/></w:pPr></w:lvl>') % (i, txt, left)
    absn = parse_xml('<w:abstractNum %s w:abstractNumId="%d"><w:multiLevelType w:val="multilevel"/>%s</w:abstractNum>'
                     % (nsdecls("w"), absid, lv))
    first_num = numbering.find(W("num"))
    if first_num is not None:
        first_num.addprevious(absn)
    else:
        numbering.append(absn)
    num = parse_xml('<w:num %s w:numId="90"><w:abstractNumId w:val="%d"/></w:num>' % (nsdecls("w"), absid))
    numbering.append(num)
    return 90

# ----------------------------------------------------------------------------- build
def build(data, out_path, page_end=None, workdir=None):
    if isinstance(data, str):
        with open(data, "r", encoding="utf-8") as f:
            data = json.load(f)
    lang = data.get("language", "en")
    ctx = Ctx(lang)
    jr = data.get("journal", {})
    page_start = int(jr.get("page_start") or 1)
    doc = Document()
    ctx.part = doc.part
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Twips(11906), Twips(16838)
    sec.top_margin, sec.bottom_margin = Twips(1418), Twips(1134)
    sec.left_margin, sec.right_margin = Twips(1418), Twips(1418)
    sec.header_distance = sec.footer_distance = Twips(720)
    sec.gutter = Twips(0)
    pg = OxmlElement("w:pgNumType"); pg.set(qn("w:start"), str(page_start))
    sec._sectPr.append(pg)

    settings = doc.settings.element
    for ex in settings.findall(W("updateFields")):
        settings.remove(ex)
    settings.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))
    for ex in settings.findall(W("compat")):
        settings.remove(ex)
    settings.append(parse_xml('<w:compat %s><w:compatSetting w:name="compatibilityMode" '
                              'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' % nsdecls("w")))

    # ---- styles
    st = doc.styles
    n = st["Normal"]; style_rpr(n, 11)
    n.paragraph_format.space_after = Pt(0); n.paragraph_format.line_spacing = 1.15
    rpr = n.element.get_or_add_rPr()
    lg = OxmlElement("w:lang"); lg.set(qn("w:val"), "en-US" if lang == "en" else "id-ID"); rpr.append(lg)
    def mk(name, size, base="Normal", **kw):
        s = st.add_style(name, WD_STYLE_TYPE.PARAGRAPH); s.base_style = st[base]
        style_rpr(s, size, bold=kw.get("bold", False), italic=kw.get("italic", False))
        pf = s.paragraph_format
        pf.alignment = kw.get("align"); pf.space_before = Pt(kw.get("before", 0)); pf.space_after = Pt(kw.get("after", 0))
        pf.line_spacing = kw.get("line", 1.0)
        if "first" in kw: pf.first_line_indent = Twips(kw["first"])
        return s
    C, J, L = WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.JUSTIFY, WD_ALIGN_PARAGRAPH.LEFT
    mk("JUTIF Title", 14, bold=True, align=C, after=12)
    mk("JUTIF Authors", 11, bold=True, align=C, after=10)
    mk("JUTIF Affiliation", 11, align=C)
    mk("JUTIF Email", 11, align=C, after=6)
    mk("JUTIF Abstract Title", 10, bold=True, align=C, before=8, after=6)
    mk("JUTIF Abstract", 10, align=J)
    mk("JUTIF Body", 11, align=J, line=1.15, first=567)
    mk("JUTIF Caption", 11, align=C)
    mk("JUTIF Reference", 11, align=J)
    for name, size, caps, bf, af in (("Heading 1", 12, True, 10, 5), ("Heading 2", 11, False, 10, 5), ("Heading 3", 11, False, 10, 5)):
        s = st[name]; style_rpr(s, size, bold=True, caps=caps)
        pf = s.paragraph_format
        pf.space_before = Pt(bf); pf.space_after = Pt(af); pf.line_spacing = 1.0
        pf.keep_with_next = True; pf.keep_together = False; pf.alignment = L
        pf.first_line_indent = Twips(0); pf.left_indent = Twips(0)
    numid = add_heading_numbering(doc)

    # ---- header / footer
    hdr = sec.header; hdr.is_linked_to_previous = False
    hp = hdr.part
    vol_str = jr.get("volume") or "x"
    num_str = jr.get("number") or "x"
    yr_str = str(jr.get("year") or "2026")
    mo_part = jr.get("month", "").strip()
    if mo_part:
        mo = "Vol. %s, No. %s, %s %s" % (vol_str, num_str, mo_part, yr_str)
    else:
        mo = "Vol. %s, No. %s, %s" % (vol_str, num_str, yr_str)
    page_start_val = page_start if page_start is not None else (jr.get("page_start") or 1)
    page_end_val = page_end or jr.get("page_end") or "xx"
    page_txt = "Page. %s-%s" % (page_start_val, page_end_val)
    tabstops = [("clear", 4680), ("clear", 9360), ("right", TEXT_W)]
    p1 = hdr.paragraphs[0]; p1.style = st["Normal"]
    fmt_par(p1, before=0, after=0, line=1.0); tabs(p1, tabstops)
    fmt_run(p1.add_run("Jurnal Teknik Informatika (JUTIF)"), 12, True)
    fmt_run(p1.add_run("\t"), 12)
    fmt_run(p1.add_run("%s, %s" % (mo, page_txt)), 10)
    p2 = hdr.add_paragraph(); fmt_par(p2, before=0, after=0, line=1.0); tabs(p2, tabstops)
    pborder(p2, bottom=(4, "auto", 1))
    fmt_run(p2.add_run("P-ISSN: 2723-3863\t"), 10)
    add_hyperlink(p2, "https://jutif.if.unsoed.ac.id", "https://jutif.if.unsoed.ac.id", 10, hp)
    p3 = hdr.add_paragraph(); fmt_par(p3, before=0, after=0, line=1.5); tabs(p3, tabstops)
    pborder(p3, bottom=(4, "auto", 1))
    fmt_run(p3.add_run("E-ISSN: 2723-3871\t"), 10)
    doi = jr.get("doi") or "10.52436/1.jutif.x.x.xxx"
    doi_txt = "DOI: "
    fmt_run(p3.add_run(doi_txt), 10)
    add_hyperlink(p3, "https://doi.org/" + doi, "https://doi.org/" + doi, 10, hp)

    ftr = sec.footer; ftr.is_linked_to_previous = False
    f1 = ftr.paragraphs[0]; fmt_par(f1, before=0, after=0, line=1.0)
    pborder(f1, top=(4, "auto", 1)); fmt_run(f1.add_run(" "), 10)
    ftr_box = (
        '<w:r %s xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:drawing>'
        '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" '
        'behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="margin"><wp:posOffset>2574000</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="bottomMargin"><wp:posOffset>167640</wp:posOffset></wp:positionV>'
        '<wp:extent cx="612000" cy="381000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
        '<wp:docPr id="1" name="PageNumberBox"/><wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="612000" cy="381000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>'
        '<wps:txbx><w:txbxContent><w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="12" w:space="1" w:color="A5A5A5"/>'
        '<w:bottom w:val="single" w:sz="48" w:space="1" w:color="A5A5A5"/></w:pBdr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:jc w:val="center"/></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText></w:r>'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:noProof/><w:sz w:val="24"/></w:rPr><w:t>1</w:t></w:r>'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
        '</w:p></w:txbxContent></wps:txbx>'
        '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr>'
        '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>') % nsdecls("w")
    f1._p.append(parse_xml(ftr_box))

    # ---- pre-pass: numbering of citations / figures / tables / equations
    body = data.get("body", [])
    refs = data.get("references", [])
    ref_by_key = {r["key"]: r for r in refs}
    order_texts = []
    for b in body:
        t = b.get("type")
        if t in ("p", "h1", "h2", "h3"): order_texts.append(b.get("text", ""))
        elif t == "table":
            order_texts.append(b.get("caption", ""))
            for row in b.get("rows", []): order_texts.extend(str(c) for c in row)
        elif t == "figure": order_texts.append(b.get("caption", ""))
    order_texts += [data.get("conflict_of_interest", ""), data.get("acknowledgement", "")]
    for t in order_texts:
        for m in re.finditer(r"\[@([^\]]+)\]", t):
            for k in m.group(1).split(","):
                k = k.strip().lstrip("@")
                if k not in ctx.cite:
                    ctx.cite[k] = len(ctx.cite) + 1
    cnt = {"fig": 0, "tab": 0, "eq": 0}
    for b in body:
        kind = {"figure": "fig", "table": "tab", "equation": "eq"}.get(b.get("type"))
        if kind:
            cnt[kind] += 1; ctx.num[kind][b["id"]] = cnt[kind]
    missing = [k for k in ctx.cite if k not in ref_by_key]
    if missing:
        raise SystemExit("ERROR: cited but not in references: %s" % missing)

    # ---- title block
    P = lambda style: doc.add_paragraph(style=style)
    p = P("JUTIF Title"); fmt_par(p, before=18); fmt_run(p.add_run(data["title"]), 14, True)
    p = P("JUTIF Authors")
    for i, a in enumerate(data["authors"]):
        if i: fmt_run(p.add_run(", "), 11, True)
        fmt_run(p.add_run(a["name"] + ("*" if a.get("corresponding") else "")), 11, True)
        fmt_run(p.add_run(",".join(str(x) for x in a["affil"])), 11, True, sup=True)
    for af in data["affiliations"]:
        p = P("JUTIF Affiliation")
        fmt_run(p.add_run(",".join(str(i) for i in af["ids"])), 11, sup=True)
        fmt_run(p.add_run(af["text"]), 11)
    p = P("JUTIF Affiliation"); fmt_run(p.add_run(""), 11)
    corr = next((a for a in data["authors"] if a.get("corresponding")), data["authors"][0])
    p = P("JUTIF Email"); fmt_run(p.add_run("Email: "), 11)
    fmt_run(p.add_run(str(corr["affil"][0])), 11, sup=True); fmt_run(p.add_run(data["email"]), 11)
    d = data.get("dates", {})
    parts = ["%s : %s" % (lab, d[k]) for lab, k in (("Received", "received"), ("Revised", "revised"),
                                                    ("Accepted", "accepted"), ("Published", "published")) if d.get(k)]
    if parts:
        p = P("JUTIF Affiliation"); fmt_run(p.add_run("; ".join(parts)), 11)
    if data.get("phone"):
        p = P("JUTIF Email"); fmt_par(p, after=0)
        fmt_run(p.add_run("Phone Number : " + data["phone"]), 11)
    p = P("JUTIF Abstract Title"); fmt_run(p.add_run("Abstract"), 10, True)

    # abstract box (1x1 table, 9503 wide, indent -289)
    t = doc.add_table(rows=1, cols=1); tbl_props(t, width=9503, indent=-289, fixed=True); set_grid(t, [9503])
    cell = t.rows[0].cells[0]; tc_props(cell, width=9503, borders={"top": 4, "bottom": 4})
    cp = cell.paragraphs[0]; cp.style = st["JUTIF Abstract"]
    add_inline(cp, data["abstract"], ctx, 10)
    cp2 = cell.add_paragraph(style="JUTIF Abstract")
    kws = sorted(data["keywords"], key=lambda s: s.lower())
    cp3 = cell.add_paragraph(style="JUTIF Abstract"); cp3.alignment = L
    fmt_run(cp3.add_run("Keywords : "), 11, True, True)
    fmt_run(cp3.add_run(", ".join(kws)), 10, False, True)
    cell.add_paragraph(style="JUTIF Abstract")
    p = P("JUTIF Abstract Title"); fmt_par(p, align=WD_ALIGN_PARAGRAPH.RIGHT, before=8, after=0, left=-104, right=-144)
    fmt_run(p.add_run("This work is an open access article licensed under a Creative Commons Attribution 4.0 International License."), 9.5, True)
    p = P("JUTIF Abstract Title"); fmt_par(p, align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=0, left=-289)
    pborder(p, bottom=(18, "auto", 1))
    badge = (workdir or tempfile.gettempdir()) + "/cc_by_badge.png"
    if data.get("cc_badge") and os.path.exists(data["cc_badge"]):
        badge = data["cc_badge"]
    else:
        make_cc_badge(badge)
    p.add_run().add_picture(badge, width=Emu(685800), height=Emu(236220))
    fmt_run(p.runs[-1], 10)

    # ---- body
    figs_dpi_issue = []
    bm_seq_id = [10]
    def next_bm():
        bm_seq_id[0] += 1
        return bm_seq_id[0]
    def body_par(text, first=567):
        p = doc.add_paragraph(style="JUTIF Body")
        if first != 567: fmt_par(p, first=first)
        add_inline(p, text, ctx, 11)
        return p
    def heading(text, level, numbered=True):
        p = doc.add_paragraph(style="Heading %d" % level)
        if numbered:
            ppr_add(p, '<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>' % (level - 1, numid))
            fmt_par(p, left=567, hanging=567)
        add_inline(p, text.upper() if level == 1 else text, ctx, 12 if level == 1 else 11, bold=True)
        return p
    for b in body:
        t = b["type"]
        if t == "p": body_par(b["text"])
        elif t in ("h1", "h2", "h3"): heading(b["text"], int(t[1]))
        elif t == "equation":
            p = doc.add_paragraph(style="Normal")
            fmt_par(p, before=6, after=6, line=1.5, keep_next=False)
            tabs(p, [("center", TEXT_W // 2), ("right", TEXT_W)])
            fmt_run(p.add_run("\t"), 11)
            p._p.append(latex_to_omml(b["latex"]))
            fmt_run(p.add_run("\t(%d)" % ctx.num["eq"][b["id"]]), 11)
        elif t == "table":
            n = ctx.num["tab"][b["id"]]
            cap = doc.add_paragraph(style="JUTIF Caption"); fmt_par(cap, before=6, after=3, keep_next=True)
            add_seq_caption(cap, LABELS[lang]["tab"], n, b["caption"], ctx, 11, next_bm())
            header, rows = b["header"], b["rows"]; nc = len(header)
            colw = b.get("col_widths")
            if colw:
                tw = sum(colw)
            else:
                pct = b.get("width_pct") or min(100, 22 * nc)
                tw = int(TEXT_W * pct / 100)
                colw = [tw // nc] * nc
            tb = doc.add_table(rows=1 + len(rows), cols=nc)
            tbl_props(tb, width=tw, jc="center", fixed=True, cell_mar=60); set_grid(tb, colw)
            aligns = b.get("align") or ["center"] * nc
            f_size = b.get("font_size", 10)
            h_bold = b.get("header_bold", True)
            for ri, rowvals in enumerate([header] + rows):
                for ci in range(nc):
                    c = tb.rows[ri].cells[ci]
                    top = 4 if ri == 0 else None
                    bottom = 4 if ri in (0, len(rows)) else None
                    tc_props(c, width=colw[ci], borders={"top": top, "bottom": bottom}, valign="center")
                    cp = c.paragraphs[0]; fmt_par(cp, align={"left": L, "center": C, "right": WD_ALIGN_PARAGRAPH.RIGHT}[aligns[ci]], before=2, after=2, line=1.15)
                    add_inline(cp, str(rowvals[ci]), ctx, f_size, bold=True if (ri == 0 and h_bold) else None)
                no_split(tb.rows[ri])
            sp = doc.add_paragraph(style="Normal"); fmt_par(sp, before=0, after=0, line=1.0)
            fmt_run(sp.add_run(""), 6)
            if b.get("source_note"):
                spn = doc.add_paragraph(style="JUTIF Caption"); add_inline(spn, b["source_note"], ctx, 10)
        elif t == "figure":
            n = ctx.num["fig"][b["id"]]
            from PIL import Image
            im = Image.open(b["path"]); wcm = float(b.get("width_cm", 10)); wcm = min(wcm, 15.9)
            dpi = im.size[0] / (wcm / 2.54)
            if dpi < 300: figs_dpi_issue.append((b["id"], round(dpi)))
            hcm = wcm * im.size[1] / im.size[0]
            p = doc.add_paragraph(style="Normal"); fmt_par(p, align=C, before=6, after=3, line=1.0, keep_next=True)
            p.add_run().add_picture(b["path"], width=Cm(wcm), height=Cm(hcm))
            cap = doc.add_paragraph(style="JUTIF Caption"); fmt_par(cap, before=0, after=12)
            add_seq_caption(cap, LABELS[lang]["fig"], n, b["caption"], ctx, 11, next_bm())
        else:
            raise SystemExit("unknown block type: %s" % t)

    # ---- back matter
    def unnumbered(title):
        p = doc.add_paragraph(style="Heading 1"); fmt_run(p.add_run(title), 12, True, caps=True); return p
    labels = {"en": ("CONFLICT OF INTEREST", "ACKNOWLEDGEMENT", "REFERENCES"),
              "id": ("KONFLIK KEPENTINGAN", "UCAPAN TERIMA KASIH", "DAFTAR PUSTAKA")}[lang]
    unnumbered(labels[0]); body_par(data["conflict_of_interest"])
    if data.get("acknowledgement"):
        unnumbered(labels[1]); body_par(data["acknowledgement"])
    h = unnumbered(labels[2]); fmt_par(h, after=8)
    ordered = sorted(ctx.cite.items(), key=lambda kv: kv[1])
    for key, num in ordered:
        p = doc.add_paragraph(style="JUTIF Reference"); fmt_par(p, left=640, hanging=640)
        tabs(p, [("left", 640)])
        fmt_run(p.add_run("[%d]\t" % num), 11)
        add_inline(p, ref_by_key[key]["text"], ctx, 11)

    # ---- checklist
    cl = run_checks(data, ctx, ref_by_key, body, figs_dpi_issue)
    add_checklist(doc, st, cl)

    cp_ = doc.core_properties
    cp_.title = data["title"]; cp_.author = data["authors"][0]["name"]; cp_.keywords = ", ".join(kws)
    cp_.comments = ""; cp_.last_modified_by = data["authors"][0]["name"]
    doc.save(out_path)
    return cl

# ----------------------------------------------------------------------------- QA / checklist
def wc(s): return len(re.findall(r"\b[\w'’\-\.]+\b", s))

def run_checks(data, ctx, ref_by_key, body, dpi_issues):
    """returns dict id -> (status True/False/None, message). None = needs human judgement."""
    R = {}
    over = data.get("checklist", {})
    words = sum(wc(plain(b.get("text", ""))) for b in body if b["type"] in ("p", "h1", "h2", "h3"))
    words += wc(plain(data.get("conflict_of_interest", ""))) + wc(plain(data.get("acknowledgement", "")))
    types = [b["type"] for b in body]
    h1 = [b["text"].upper() for b in body if b["type"] == "h1"]
    abstract_w = wc(plain(data["abstract"]))
    nrefs = len(ctx.cite)
    review = data.get("article_type", "research") == "review"
    R["G1"] = (True, "built with the JUTIF template format")
    R["G2"] = (True, "single column, Times New Roman 11 pt")
    R["G3"] = (None, "title must match the manuscript focus (judge)")
    R["G4"] = (bool(data["authors"] and data["affiliations"]), "")
    R["G4a"] = (bool(data["affiliations"]), "")
    R["G4b"] = (any(a.get("corresponding") for a in data["authors"]), "no corresponding author marked")
    R["G4c"] = (bool(data.get("email")), "")
    R["G5"] = (words >= 3500, "body words = %d (aim >= 4000: Introduction says 4000, checklist says 3500)" % words)
    core = [("INTRO", "PENDAHULUAN"), ("METHOD", "METODE"), ("RESULT", "HASIL"), ("DISCUSS", "PEMBAHASAN"), ("CONCLUS", "KESIMPULAN")]
    has = all(any(a in h or b in h for h in h1) for a, b in core)
    R["G6"] = (has and bool(data.get("conflict_of_interest")) and nrefs > 0, "need Introduction, Method, Result, Discussion, Conclusion, Conflict of interest, References")
    R["G7"] = ("h3" not in types, "found level-3 headings (checklist allows max 2 levels)")
    R["A1"] = (150 <= abstract_w <= 250, "abstract words = %d" % abstract_w)
    for i, k in enumerate(("A2", "A3", "A4", "A5"), 0):
        R[k] = (None, "abstract content (judge): " + ["purpose", "method", "results/conclusion", "novelty/impact"][i])
    R["A6"] = (3 <= len(data["keywords"]) <= 6, "keywords = %d (need 3-6)" % len(data["keywords"]))
    nf, nt, ne = len(ctx.num["fig"]), len(ctx.num["tab"]), len(ctx.num["eq"])
    def na(n): return n == 0
    R["F1"] = (None if na(nf) else (not dpi_issues), "figures below 300 dpi at chosen width: %s" % dpi_issues)
    R["F2"] = (None, "figure style/redundant title (judge)")
    R["F3"] = (None, "English labels and decimal points in figures (judge)")
    R["F4"] = (None if na(nf) else True, "captions placed below, consecutive numbers")
    R["F5"] = (None if na(nf) else set(ctx.num["fig"]) <= ctx.used_x["fig"], "uncited figures: %s" % (set(ctx.num["fig"]) - ctx.used_x["fig"]))
    ab = re.compile(r"\b(figure|table|equation|gambar|tabel|persamaan)\s+(above|below|atas|bawah)\b|\b(above|below)\s+(figure|table)\b|\b(the )?(following|above|below) (figure|table|equation)\b", re.I)
    txt_all = " ".join(plain(b.get("text", "")) for b in body)
    bad = bool(ab.search(txt_all))
    R["F6"] = (None if na(nf) else not bad, "text cites a figure with 'above/below'")
    R["T1"] = (None if na(nt) else None, "table text readable (judge)")
    R["T2"] = (None if na(nt) else None, "formal style (judge)")
    comma = False
    for b in body:
        if b["type"] == "table":
            for row in b["rows"]:
                for c in row:
                    if re.search(r"(?<![\d,])\d+,\d{1,2}(?!\d)", str(c)): comma = True
    R["T3"] = (None if na(nt) else (not comma), "decimal comma found in a table (use point)")
    R["T4"] = (None if na(nt) else True, "captions on top, consecutive numbers")
    R["T5"] = (None if na(nt) else set(ctx.num["tab"]) <= ctx.used_x["tab"], "uncited tables: %s" % (set(ctx.num["tab"]) - ctx.used_x["tab"]))
    R["T6"] = (None if na(nt) else not bad, "text cites a table with 'above/below'")
    R["E1"] = (None if na(ne) else True, "equations are editable OMML")
    R["E2"] = (None if na(ne) else True, "numbered consecutively")
    R["E3"] = (None if na(ne) else set(ctx.num["eq"]) <= ctx.used_x["eq"], "uncited equations: %s" % (set(ctx.num["eq"]) - ctx.used_x["eq"]))
    R["E4"] = (None if na(ne) else not bad, "text cites an equation with 'above/below'")
    refs = [ref_by_key[k] for k in ctx.cite]
    uncited = [r["key"] for r in data["references"] if r["key"] not in ctx.cite]
    R["R1"] = (None, "IEEE style (judge each entry)")
    R["R2"] = (None, "journal names in full, not abbreviated (judge)")
    R["R3"] = (not uncited, "references never cited: %s" % uncited)
    R["R4"] = (True, "numeric [n] in order of appearance")
    R["R5"] = (nrefs >= (40 if review else 25), "cited references = %d (need %d)" % (nrefs, 40 if review else 25))
    books = sum(1 for r in refs if r.get("type") == "book")
    jc = sum(1 for r in refs if r.get("type") in ("journal", "conference"))
    R["R6"] = (books <= 0.2 * max(nrefs, 1), "books = %d of %d" % (books, nrefs))
    R["R7"] = (jc >= 0.8 * max(nrefs, 1), "journal/conference = %d of %d (need >= 80%%)" % (jc, nrefs))
    badj = [r["key"] for r in refs if r.get("type") == "journal" and not (re.search(r"vol\.", r["text"]) and re.search(r"pp?\.|no\.", r["text"]) and re.search(r"doi", r["text"], re.I))]
    R["R8"] = (not badj, "journal refs missing vol./no./pp./doi: %s" % badj)
    selfc = sum(1 for r in refs if r.get("self"))
    R["R9"] = (selfc <= 3, "self-citations = %d" % selfc)
    R["R10"] = (None, "all authors listed, >7 authors -> first 6 + et al. (judge)")
    for k, v in over.items():
        if k in R: R[k] = (bool(v), "set by reviewer")
    return R

def add_checklist(doc, st, R):
    G = [("General Format", [
        ("1", "I have prepared the manuscript using “JUTIF-Template.docx”", "G1"),
        ("2", "The manuscript is written in single or double column using Times New Roman 11 pt font", "G2"),
        ("3", "Title is matching with the focus of the manuscript", "G3"),
        ("4", "I have complete authors information:", "G4"),
        ("", "  a. Affiliation of all authors", "G4a"), ("", "  b. Indicate one of the authors is the corresponding author", "G4b"),
        ("", "  c. Email of corresponding author", "G4c"),
        ("5", "The length of the manuscript is not less than 3500 words (excluding abstract, author information and reference list)", "G5"),
        ("6", "The manuscript contains the core contents: introduction with literature review, method, results, discussion, conclusion, conflict of interest, references", "G6"),
        ("7", "Contains maximum 2 level of sections", "G7")]),
        ("Abstract", [
        ("1", "The abstract is written between 150 – 250 words", "A1"), ("2", "contains the purpose", "A2"),
        ("3", "contains the method / research approach", "A3"), ("4", "contains the results / conclusion", "A4"),
        ("5", "contains novelty/originality/important findings/impact", "A5"), ("6", "The abstract is completed with keywords", "A6")]),
        ("Figures (if applicable)", [
        ("1", "All figures are clear and readable (image, text and legend) with high resolution", "F1"),
        ("2", "All figures are in formal style, without redundant title", "F2"),
        ("3", "All information in the figure are in English and all decimal written in international standard, using point (.) not comma (,)", "F3"),
        ("4", "All figures have captions (at the bottom) with consecutive numbers", "F4"),
        ("5", "All figures are cited in the text using consistent citation style", "F5"),
        ("6", "Never citing figure using below and above, but using the number of figure", "F6")]),
        ("Tables (if applicable)", [
        ("1", "All texts in tables are clear and readable", "T1"), ("2", "All tables are in formal style", "T2"),
        ("3", "All information in the table are in English and all decimal written in international standard, using point (.) not comma (,)", "T3"),
        ("4", "All tables are captioned on top with consecutive numbers", "T4"),
        ("5", "All tables are cited in the text using consistent citation", "T5"),
        ("6", "Never citing table using below and above, but using the number of table", "T6")]),
        ("Equations (if applicable)", [
        ("1", "All equations are written using editor tool (editable), not a cropped image", "E1"),
        ("2", "All equations are captioned on top with consecutive numbers", "E2"),
        ("3", "All equations are cited in the text using consistent citation", "E3"),
        ("4", "Never citing equation using below and above, but using the number of equation", "E4")]),
        ("References", [
        ("1", "Reference list and citation consistently follows the IEEE style", "R1"),
        ("2", "Journal names in the reference list are not in abbreviated format, but it should be in full name format", "R2"),
        ("3", "All references are cited in the text", "R3"),
        ("4", "Citation in the text follows general consistent citation rules", "R4"),
        ("5", "Paper cites at least 25 references", "R5"),
        ("6", "Book sources are not more than 20% of the reference list", "R6"),
        ("7", "80% of references should came from journals/conferences", "R7"),
        ("8", "If references comes from journals, it should mention name of journal, volume, no, page, and DOI.", "R8"),
        ("9", "Self-citation in the list is not more than 3", "R9"),
        ("10", "Write all authors in the reference list unless authors more than 7 (Write the first 6, then et al.)", "R10")])]
    p = doc.add_paragraph(style="Normal"); fmt_par(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=0, line=1.0, page_break_before=True)
    fmt_run(p.add_run("SUBMISSION CHECK-LIST (MUST BE INCLUDED IN ARTICLE FILE)"), 11, True)
    p = doc.add_paragraph(style="Normal"); fmt_par(p, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=8, line=1.0)
    fmt_run(p.add_run("All items must be YES before submitting to Jurnal Teknik Informatika (JUTIF) in order to make sure a manuscript "
                      "well-prepared within a high standard. Please put X in column Yes after checking each item"), 10)
    widths = [583, 6400, 709, 708]
    nrows = sum(len(items) + 2 for _, items in G) + len(G) - 1
    tb = doc.add_table(rows=nrows, cols=4)
    tbl_props(tb, width=sum(widths), indent=99, fixed=True, cell_mar=60); set_grid(tb, widths)
    box = {"top": 5, "left": 5, "bottom": 5, "right": 5}
    ri = 0
    def cellp(c, text, bold=False, align=None, size=10):
        cp = c.paragraphs[0]; fmt_par(cp, align=align, before=0, after=0, line=1.0)
        fmt_run(cp.add_run(text), size, bold)
    for gi, (gname, items) in enumerate(G):
        r = tb.rows[ri]; ri += 1
        a = r.cells[0].merge(r.cells[1])
        tc_props(a, width=widths[0] + widths[1], borders=box, fill="C5E0B3", valign="center")
        cellp(a, gname, True, WD_ALIGN_PARAGRAPH.CENTER)
        for c, w in ((r.cells[2], widths[2]), (r.cells[3], widths[3])):
            tc_props(c, width=w, borders=box, fill="C5E0B3")
        row_height(r, 254)
        r = tb.rows[ri]; ri += 1
        for ci, (txt, al) in enumerate((("No", WD_ALIGN_PARAGRAPH.CENTER), ("Item", WD_ALIGN_PARAGRAPH.LEFT),
                                        ("Yes", WD_ALIGN_PARAGRAPH.CENTER), ("No", WD_ALIGN_PARAGRAPH.CENTER))):
            tc_props(r.cells[ci], width=widths[ci], borders=box, fill="D9D9D9", valign="center")
            cellp(r.cells[ci], txt, True, al)
        row_height(r, 254)
        for num, item, key in items:
            r = tb.rows[ri]; ri += 1
            st_ = R.get(key, (None, ""))[0]
            for ci in range(4):
                tc_props(r.cells[ci], width=widths[ci], borders=box, valign="center")
            cellp(r.cells[0], num, False, WD_ALIGN_PARAGRAPH.CENTER)
            cellp(r.cells[1], item, False, WD_ALIGN_PARAGRAPH.LEFT)
            cellp(r.cells[2], "X" if st_ is True else "", True, WD_ALIGN_PARAGRAPH.CENTER)
            cellp(r.cells[3], "X" if st_ is False else "", True, WD_ALIGN_PARAGRAPH.CENTER)
            row_height(r, 254); no_split(r)
        if gi < len(G) - 1:
            r = tb.rows[ri]; ri += 1
            for ci in range(4):
                tc_props(r.cells[ci], width=widths[ci], borders=box)
                cellp(r.cells[ci], "", size=6)
            row_height(r, 170)

# ----------------------------------------------------------------------------- main
def report(data, cl, pages):
    lines = []
    for k, (s, m) in cl.items():
        if s is False: lines.append("FAIL  %-4s %s" % (k, m))
        elif s is None and m: lines.append("JUDGE %-4s %s" % (k, m))
    w = []
    if len(re.findall(r"\S+", data["title"])) > 20: w.append("title longer than 20 words")
    if re.search(r"\b(S\.?Kom|M\.?Kom|Dr\.|Prof\.?|S\.?T\b|M\.?T\b|Ph\.?D|M\.?Sc|S\.?Si|M\.?Eng|S\.?Pd)", " ".join(a["name"] for a in data["authors"])):
        w.append("author names must not contain academic degrees")
    if "[@" in data["abstract"]: w.append("citation in abstract is not allowed")
    print("pages:", pages)
    for l in lines + ["WARN  " + x for x in w]: print(l)

def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    data = json.load(open(args[0], encoding="utf8"))
    out = args[1]
    wd = tempfile.mkdtemp()
    cl = build(data, out, None, wd)
    pages = None
    if "--no-paginate" not in sys.argv and shutil.which("soffice"):
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", wd, out], capture_output=True, timeout=180)
        pdf = os.path.join(wd, os.path.splitext(os.path.basename(out))[0] + ".pdf")
        if os.path.exists(pdf):
            r = subprocess.run(["pdfinfo", pdf], capture_output=True, text=True).stdout
            m = re.search(r"Pages:\s+(\d+)", r)
            if m:
                pages = int(m.group(1))
                start = int(data.get("journal", {}).get("page_start") or 1)
                art = pages
                for i in range(1, pages + 1):   # article range ends before the check-list page
                    tx = subprocess.run(["pdftotext", "-f", str(i), "-l", str(i), pdf, "-"], capture_output=True, text=True).stdout
                    if "SUBMISSION CHECK-LIST" in tx:
                        art = i - 1; break
                cl = build(data, out, start + art - 1, wd)
                if "--pdf" in sys.argv:
                    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", os.path.dirname(os.path.abspath(out)), out], capture_output=True, timeout=180)
    report(data, cl, pages)

if __name__ == "__main__":
    main()
