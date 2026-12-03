#!/usr/bin/env python3
"""docx_qa.py - Validator Kualitas Struktur OOXML, Style, Penomoran Halaman, & Field Link."""

import os
import re
import zipfile
from typing import Dict, Any, List, Optional
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

ERROR_STRINGS = [
    "Error! Reference source not found",
    "Error! Bookmark not defined",
    "Error! Not a valid bookmark self-reference",
    "No table of contents entries found",
    "No table of figures entries found",
]


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _read_xml(zf: zipfile.ZipFile, name: str) -> Optional[etree._Element]:
    if name not in zf.namelist():
        return None
    return etree.fromstring(zf.read(name))


def _part_text(root: Optional[etree._Element]) -> str:
    if root is None:
        return ""
    return "".join(root.xpath(".//w:t/text()", namespaces={"w": W_NS}))


def _part_instrs(root: Optional[etree._Element]) -> List[str]:
    if root is None:
        return []
    return [t.strip() for t in root.xpath(".//w:instrText/text()", namespaces={"w": W_NS}) if t.strip()]


def verify_docx(docx_path: str, mode: str = "academic", com_updated: bool = False) -> Dict[str, Any]:
    """Memeriksa kelayakan struktural OOXML, style Word, penomoran halaman, dan field links."""
    checks: List[Dict[str, Any]] = []

    def add_check(name: str, ok: bool, detail: str = "", severity: str = "error"):
        checks.append({"name": name, "ok": ok, "detail": detail, "severity": severity})

    if not os.path.exists(docx_path):
        return {"passed": False, "checks": [{"name": "File exists", "ok": False, "detail": docx_path, "severity": "error"}]}

    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_xml = _read_xml(zf, "word/document.xml")
        styles_xml = _read_xml(zf, "word/styles.xml")
        settings_xml = _read_xml(zf, "word/settings.xml")
        rels_xml = _read_xml(zf, "word/_rels/document.xml.rels")

        rel_map: Dict[str, str] = {}
        if rels_xml is not None:
            for rel in rels_xml:
                rid = rel.get("Id")
                target = rel.get("Target", "")
                if rid:
                    rel_map[rid] = f"word/{target.lstrip('/')}" if not target.startswith("word/") else target

        # 1. Field update readiness (populated via Word COM OR updateFields=true for deferred update)
        upd = settings_xml is not None and bool(settings_xml.xpath(".//w:updateFields[@w:val='true' or @w:val='1']", namespaces={"w": W_NS}))
        toc_hyperlinks = doc_xml.xpath(".//w:hyperlink[starts-with(@w:anchor, '_Toc')]", namespaces={"w": W_NS})
        add_check(
            "Fields populated or updateFields=true",
            com_updated or upd or len(toc_hyperlinks) > 0,
            f"COM updated ({len(toc_hyperlinks)} _Toc links)" if (com_updated or toc_hyperlinks) else f"updateFields={upd}",
        )

        # 2. Field errors check across document
        doc_txt = _part_text(doc_xml)
        found_errs = [es for es in ERROR_STRINGS if es.lower() in doc_txt.lower()]
        add_check("Zero Word field errors", len(found_errs) == 0, ", ".join(found_errs) if found_errs else "Clean")

        if mode == "jutif":
            instrs = _part_instrs(doc_xml)
            has_seq = any(i.startswith("SEQ ") for i in instrs)
            add_check("JUTIF SEQ caption fields", has_seq, f"{sum(1 for i in instrs if i.startswith('SEQ '))} SEQ fields")
            passed = all(c["ok"] or c["severity"] != "error" for c in checks)
            return {"passed": passed, "checks": checks}

        # 3. Styles verification (academic mode)
        required_styles = ["Heading1", "Heading2", "Caption", "TOC1", "TOC2", "TableofFigures"]
        present_styles = set()
        style_details = []
        if styles_xml is not None:
            for st in styles_xml.xpath(".//w:style", namespaces={"w": W_NS}):
                sid = st.get(_w("styleId"))
                if sid:
                    present_styles.add(sid)
                if sid in ("TOC1", "TOC2", "TOC3", "TableofFigures"):
                    ind = st.find(f".//{_w('ind')}")
                    tabs = st.findall(f".//{_w('tab')}")
                    r_ind = ind.get(_w("right")) if ind is not None else None
                    # Word COM menyimpan 396.85 pt sebagai 7937 twips (atau 7936..7938)
                    has_dot_tab = any(
                        t.get(_w("leader")) == "dot" and t.get(_w("pos")) in ("7936", "7937", "7938")
                        for t in tabs
                    )
                    if r_ind != "720" or not has_dot_tab:
                        style_details.append(f"{sid}(right={r_ind},tab={has_dot_tab})")
        missing_styles = [s for s in required_styles if s not in present_styles]
        add_check("Native Word styles present", not missing_styles, f"Missing: {missing_styles}" if missing_styles else "All OK")
        add_check("TOC & TableOfFigures anti-overflow tabs/indent", not style_details, "; ".join(style_details) if style_details else "rightIndent=720, dotTab=7937")

        # 4. Paragraphs: Heading 1, Heading 2, SEQ, TOC, REF, Hyperlinks
        p_styles = doc_xml.xpath(".//w:p/w:pPr/w:pStyle/@w:val", namespaces={"w": W_NS})
        h1_cnt = sum(1 for s in p_styles if s == "Heading1")
        h2_cnt = sum(1 for s in p_styles if s == "Heading2")
        add_check("Heading 1 & Heading 2 styles used", h1_cnt > 0 and h2_cnt > 0, f"H1={h1_cnt}, H2={h2_cnt}")

        instrs = _part_instrs(doc_xml)
        toc_fields = [i for i in instrs if i.startswith("TOC ")]
        seq_fields = [i for i in instrs if i.startswith("SEQ ")]
        ref_fields = [i for i in instrs if i.startswith("REF ")]
        bookmarks = doc_xml.xpath(".//w:bookmarkStart/@w:name", namespaces={"w": W_NS})
        ref_bms = [b for b in bookmarks if b.startswith("_Ref_")]
        sect_prs = doc_xml.xpath(".//w:sectPr", namespaces={"w": W_NS})

        if len(sect_prs) > 1:
            add_check("Native TOC fields present", len(toc_fields) >= 1, f"{len(toc_fields)} TOC fields: {toc_fields}")
            add_check("TOC entries populated with hyperlinks", len(toc_hyperlinks) > 0, f"{len(toc_hyperlinks)} _Toc links", severity="warning")
        else:
            add_check("Native TOC fields (optional in modular mode)", True, f"{len(toc_fields)} TOC fields")
        add_check("Caption SEQ fields + _Ref bookmarks", len(seq_fields) == len(ref_bms) and len(seq_fields) > 0,
                  f"SEQ={len(seq_fields)}, _Ref bookmarks={len(ref_bms)}" if (seq_fields or ref_bms) else "None",
                  severity="warning" if not seq_fields else "error")
        if ref_fields:
            add_check("In-text REF cross-references linked", True, f"{len(ref_fields)} REF links")

        # 5. Sections geometry & Page Numbering (bottom center + hidden on chapter first page)
        geom_bad = []
        cover_bad = []
        prelim_ok = None
        bab_checks = []

        for idx, spr in enumerate(sect_prs):
            pg_sz = spr.find(_w("pgSz"))
            pg_mar = spr.find(_w("pgMar"))
            if pg_sz is not None and pg_mar is not None:
                w = pg_sz.get(_w("w"))
                h = pg_sz.get(_w("h"))
                l = pg_mar.get(_w("left"))
                t = pg_mar.get(_w("top"))
                r = pg_mar.get(_w("right"))
                b = pg_mar.get(_w("bottom"))
                if (w, h, l, t, r, b) != ("11906", "16838", "2268", "2268", "1701", "1701"):
                    geom_bad.append(f"sec{idx}")

            pg_num = spr.find(_w("pgNumType"))
            fmt = pg_num.get(_w("fmt")) if pg_num is not None else None
            start = pg_num.get(_w("start")) if pg_num is not None else None
            has_title_pg = spr.find(_w("titlePg")) is not None

            hdr_refs = {el.get(_w("type")): el.get(f"{{{R_NS}}}id") for el in spr.findall(_w("headerReference"))}
            ftr_refs = {el.get(_w("type")): el.get(f"{{{R_NS}}}id") for el in spr.findall(_w("footerReference"))}

            def _has_page_field(rid: Optional[str]) -> bool:
                if not rid or rid not in rel_map:
                    return False
                root = _read_xml(zf, rel_map[rid])
                return any("PAGE" in ins for ins in _part_instrs(root))

            def _footer_centered(rid: Optional[str]) -> bool:
                if not rid or rid not in rel_map:
                    return False
                root = _read_xml(zf, rel_map[rid])
                if root is None:
                    return False
                jcs = root.xpath(".//w:pPr/w:jc/@w:val", namespaces={"w": W_NS})
                return "center" in jcs

            hdr_has_page = any(_has_page_field(rid) for rid in hdr_refs.values())
            ftr_default_page = _has_page_field(ftr_refs.get("default"))
            ftr_first_page = _has_page_field(ftr_refs.get("first"))
            ftr_centered = _footer_centered(ftr_refs.get("default"))

            # Section 0: Cover (jika > 1 section)
            if idx == 0 and len(sect_prs) > 1:
                if pg_num is not None or hdr_has_page or ftr_default_page or ftr_first_page:
                    cover_bad.append("Cover has page numbering")
            elif fmt == "lowerRoman":
                prelim_ok = (start == "1" and not hdr_has_page and ftr_default_page and ftr_centered)
            else:
                # Chapter / Reference / Appendix section (or single modular section)
                if len(sect_prs) > 1:
                    is_ok = (not hdr_has_page) and ftr_default_page and ftr_centered and has_title_pg and (not ftr_first_page)
                    bab_checks.append((idx, is_ok, f"titlePg={has_title_pg},firstFtrPage={ftr_first_page},ftrCenter={ftr_centered},hdrPage={hdr_has_page}"))
                else:
                    is_ok = (not hdr_has_page) and ftr_default_page and ftr_centered
                    bab_checks.append((idx, is_ok, f"ftrCenter={ftr_centered},hdrPage={hdr_has_page}"))

        add_check("A4 4-4-3-3 geometry on all sections", not geom_bad, f"Bad: {geom_bad}" if geom_bad else f"{len(sect_prs)} sections OK")
        if len(sect_prs) > 1:
            add_check("Cover has zero headers/footers/page numbers", not cover_bad, ", ".join(cover_bad) if cover_bad else "Clean")
        if prelim_ok is not None:
            add_check("Preliminary section Roman page num at bottom center", prelim_ok)
        if bab_checks:
            bad_babs = [f"sec{i}({d})" for i, ok, d in bab_checks if not ok]
            add_check("Chapters page num bottom center & hidden on 1st page", not bad_babs,
                      "; ".join(bad_babs) if bad_babs else f"{len(bab_checks)} sections OK")

    passed = all(c["ok"] or c["severity"] != "error" for c in checks)
    return {"passed": passed, "checks": checks}


def print_qa_report(qa_res: Dict[str, Any]):
    print("-" * 65)
    print(" QA VERIFICATION REPORT")
    print("-" * 65)
    for c in qa_res.get("checks", []):
        tag = "PASS" if c["ok"] else ("WARN" if c["severity"] == "warning" else "FAIL")
        det = f" -> {c['detail']}" if c.get("detail") else ""
        print(f" [{tag}] {c['name']}{det}")
    print("-" * 65)
    print(" OVERALL QA:", "PASSED" if qa_res.get("passed") else "FAILED")
    print("-" * 65)
