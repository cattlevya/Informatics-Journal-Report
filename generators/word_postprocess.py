#!/usr/bin/env python3
"""word_postprocess.py - Auto-update seluruh Word fields, TOC, Daftar Gambar/Tabel, & Repagination via Word COM."""

import os
import sys
from typing import Optional, Dict, Any


def _configure_toc_styles_com(doc):
    """Memastikan style TOC 1-3 & Table of Figures tetap Times New Roman 12pt hitam & anti-berantakan."""
    style_specs = [
        (-20, 0.0),    # TOC 1: left 0 pt
        (-21, 20.0),   # TOC 2: left 400 twips (~0.7 cm)
        (-22, 40.0),   # TOC 3: left 800 twips (~1.4 cm)
        (-36, 0.0),    # Table of Figures: left 0 pt
    ]
    for style_id, left_pt in style_specs:
        try:
            st = doc.Styles(style_id)
            st.Font.Name = "Times New Roman"
            st.Font.Size = 12
            st.Font.Color = 0  # wdColorBlack
            st.Font.Bold = 0
            st.Font.Italic = 0
            st.Font.Underline = 0  # wdUnderlineNone

            pf = st.ParagraphFormat
            pf.Alignment = 0  # wdAlignParagraphLeft
            pf.LeftIndent = left_pt
            pf.RightIndent = 36.0  # 720 twips (~1.27 cm)
            pf.FirstLineIndent = 0.0
            pf.SpaceBefore = 2.0
            pf.SpaceAfter = 2.0
            pf.LineSpacingRule = 1  # wdLineSpace1pt5
            pf.TabStops.ClearAll()
            # 7937 twips = 396.85 pt (14.0 cm tepat batas margin kanan)
            pf.TabStops.Add(Position=396.85, Alignment=2, Leader=1)
        except Exception:
            pass


def update_fields_in_docx(docx_path: str, export_pdf_path: Optional[str] = None) -> Dict[str, Any]:
    """
    Membuka berkas .docx melalui Microsoft Word COM (terisolasi dengan DispatchEx),
    memperbarui seluruh Fields, StoryRanges (header/footer), TablesOfContents,
    TablesOfFigures, menstandarkan style TOC/TOF, melakukan Repaginate dua tahap
    agar nomor halaman akurat, lalu menyimpan kembali .docx (dan opsional ekspor PDF).
    """
    abs_docx = os.path.abspath(docx_path)
    result: Dict[str, Any] = {
        "updated": False,
        "updated_via": "xml_only",
        "total_pages": None,
        "toc_count": 0,
        "tof_count": 0,
        "pdf_path": None,
        "warning": None,
    }

    if not os.path.exists(abs_docx):
        result["warning"] = f"File tidak ditemukan: {abs_docx}"
        return result

    if sys.platform != "win32":
        result["warning"] = "Word COM hanya tersedia di Windows; field ditandai w:updateFields=true."
        return result

    try:
        import pythoncom
        import win32com.client
    except ImportError:
        result["warning"] = "pywin32 belum terinstal; field ditandai w:updateFields=true."
        return result

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone
        try:
            word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        except Exception:
            pass

        doc = word.Documents.Open(
            FileName=abs_docx,
            ConfirmConversions=False,
            ReadOnly=False,
            AddToRecentFiles=False,
            Visible=False,
        )

        # Terapkan style TOC 1-3 & Table of Figures sebelum update
        _configure_toc_styles_com(doc)

        # Pass 1: Update seluruh fields & story ranges (body, header, footer)
        try:
            doc.Fields.Update()
        except Exception:
            pass

        try:
            for story in doc.StoryRanges:
                cur = story
                while cur is not None:
                    try:
                        cur.Fields.Update()
                    except Exception:
                        pass
                    cur = cur.NextStoryRange
        except Exception:
            pass

        toc_count = 0
        tof_count = 0
        try:
            toc_count = doc.TablesOfContents.Count
            for i in range(1, toc_count + 1):
                try:
                    doc.TablesOfContents(i).Update()
                except Exception:
                    pass
        except Exception:
            pass

        try:
            tof_count = doc.TablesOfFigures.Count
            for i in range(1, tof_count + 1):
                try:
                    doc.TablesOfFigures(i).Update()
                except Exception:
                    pass
        except Exception:
            pass

        # Pastikan style TOC/TOF tidak di-reset oleh Word saat pembuatan TOC awal
        _configure_toc_styles_com(doc)

        # Repaginate & Pass 2 agar nomor halaman akurat sesuai 12pt Times New Roman
        try:
            doc.Repaginate()
        except Exception:
            pass

        try:
            for i in range(1, toc_count + 1):
                try:
                    doc.TablesOfContents(i).Update()
                except Exception:
                    pass
            for i in range(1, tof_count + 1):
                try:
                    doc.TablesOfFigures(i).Update()
                except Exception:
                    pass
            _configure_toc_styles_com(doc)
            doc.Fields.Update()
            doc.Repaginate()
        except Exception:
            pass

        try:
            result["total_pages"] = int(doc.ComputeStatistics(2))
        except Exception:
            pass

        doc.Save()

        if export_pdf_path:
            abs_pdf = os.path.abspath(export_pdf_path)
            os.makedirs(os.path.dirname(abs_pdf), exist_ok=True)
            doc.SaveAs2(abs_pdf, FileFormat=17)
            result["pdf_path"] = abs_pdf

        result["updated"] = True
        result["updated_via"] = "word_com"
        result["toc_count"] = toc_count
        result["tof_count"] = tof_count

    except Exception as exc:
        result["warning"] = f"Word COM gagal memperbarui field: {exc}"
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit(SaveChanges=0)
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return result
