#!/usr/bin/env python3
"""build.py - Unified Document Builder for Informatics Unsoed.

Membangun naskah ilmiah dan laporan akademik resmi berstandar Jurusan Informatika,
Fakultas Teknik, Universitas Jenderal Soedirman dengan dukungan native Word Styles,
TOC/Daftar Gambar/Tabel/Lampiran ter-link otomatis, penomoran halaman tengah bawah
(tersembunyi pada halaman awal tiap bab), auto-update Word COM, serta QA validator.

Cara Penggunaan:
  python build.py <input_file> [output.docx] [--format academic|jutif]
  python build.py academic examples/academic_formal_report.example.json Laporan_KP.docx
  python build.py jutif examples/jutif_paper.example.json Naskah_JUTIF.docx
"""

import sys
import os
import json
import argparse
from typing import Optional

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from generators.academic_builder import build_report_from_json, build_report_from_markdown
from generators.jutif_builder import build as build_jutif
from generators.word_postprocess import update_fields_in_docx
from generators.docx_qa import verify_docx, print_qa_report


def _find_default_logo() -> str:
    candidates = [
        os.path.join(PROJECT_ROOT, "assets", "unsoed_logo.png"),
        os.path.join(PROJECT_ROOT, "..", "assets", "unsoed_logo.png"),
        os.path.join("assets", "unsoed_logo.png"),
    ]
    return next((c for c in candidates if os.path.exists(c)), candidates[0])


def detect_format(input_path: str, explicit_format: Optional[str] = None) -> str:
    """Mendeteksi format dokumen berdasarkan argumen eksplisit atau isi file."""
    if explicit_format:
        fmt = explicit_format.strip().lower()
        if fmt in ("academic", "laporan", "kp", "skripsi", "ta", "lab"):
            return "academic"
        elif fmt in ("jutif", "journal", "jurnal", "paper"):
            return "jutif"
        raise ValueError(f"Format tidak dikenali: '{explicit_format}'. Pilih 'academic' atau 'jutif'.")

    _, ext = os.path.splitext(input_path)
    if ext.lower() == ".md":
        return "academic"

    try:
        with open(input_path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception as e:
        raise ValueError(f"Gagal membaca file JSON input '{input_path}': {e}")

    if "format" in data:
        fmt_val = str(data["format"]).lower()
        if "jutif" in fmt_val or "journal" in fmt_val:
            return "jutif"
        if "academic" in fmt_val or "laporan" in fmt_val:
            return "academic"

    if any(k in data for k in ("journal", "article_type", "affiliations", "dates", "running_title", "title_id", "abstract_id", "abstract_en", "keywords_id")) or (isinstance(data.get("body"), list) and "authors" in data):
        return "jutif"

    if any(k in data for k in ("cover", "chapters", "cover_style", "prelims", "modular_mode")):
        return "academic"

    return "academic"


def main():
    parser = argparse.ArgumentParser(
        description="Unified Document Builder (Informatics Unsoed - Academic Report & JUTIF Journal)"
    )
    parser.add_argument("args", nargs="*", help="[format] input_file [output_file]")
    parser.add_argument("--format", "-f", choices=["academic", "jutif"], help="Paksa format dokumen")
    parser.add_argument("--logo", help="Path khusus file logo Unsoed (default: assets/unsoed_logo.png)")
    parser.add_argument("--no-update-fields", action="store_true", help="Lewati pembaruan otomatis TOC/Field via Word COM")
    parser.add_argument("--no-qa", action="store_true", help="Lewati validasi kualitas OOXML setelah build")
    parser.add_argument("--export-pdf", help="Ekspor hasil akhir ke berkas PDF via Word COM")

    parsed = parser.parse_args()
    raw_args = parsed.args

    if not raw_args:
        parser.print_help()
        print("\nContoh:")
        print("  python build.py examples/academic_formal_report.example.json Laporan_KP.docx")
        print("  python build.py jutif examples/jutif_paper.example.json Naskah_JUTIF.docx")
        sys.exit(1)

    format_arg = parsed.format
    input_file = None
    output_file = None

    if raw_args[0].lower() in ("academic", "jutif"):
        format_arg = raw_args[0].lower()
        if len(raw_args) > 1:
            input_file = raw_args[1]
        if len(raw_args) > 2:
            output_file = raw_args[2]
    else:
        input_file = raw_args[0]
        if len(raw_args) > 1:
            output_file = raw_args[1]

    if not input_file:
        print("Error: Harap tentukan file input (.json atau .md).")
        sys.exit(1)

    if not os.path.exists(input_file):
        print(f"Error: File input '{input_file}' tidak ditemukan.")
        sys.exit(1)

    detected_format = detect_format(input_file, format_arg)

    if not output_file:
        base, _ = os.path.splitext(input_file)
        if base.endswith(".example"):
            base = base[:-8]
        output_file = f"{base}_output.docx"

    print("=" * 65)
    print(" INFORMATICS DOCUMENT BUILDER - UNSOED")
    print(f" Mode Format : {detected_format.upper()}")
    print(f" File Input  : {input_file}")
    print(f" File Output : {output_file}")
    print("=" * 65)

    try:
        if detected_format == "academic":
            logo_path = parsed.logo or _find_default_logo()
            _, ext = os.path.splitext(input_file)
            if ext.lower() == ".md":
                print("[INFO] Membangun Laporan Akademik dari Markdown...")
                build_report_from_markdown(input_file, output_file, logo_path=logo_path)
            else:
                print("[INFO] Membangun Laporan Akademik dari JSON...")
                with open(input_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                build_report_from_json(
                    data,
                    output_file,
                    logo_path=logo_path,
                    base_dir=os.path.dirname(os.path.abspath(input_file)),
                )
        else:
            print("[INFO] Membangun Naskah Jurnal JUTIF dari JSON...")
            build_jutif(input_file, output_file, workdir=os.path.dirname(os.path.abspath(input_file)))

        com_updated = False
        if not parsed.no_update_fields:
            print("[INFO] Memperbarui TOC, Daftar Gambar/Tabel, dan Field via Word COM...")
            upd_res = update_fields_in_docx(output_file, export_pdf_path=parsed.export_pdf)
            com_updated = bool(upd_res.get("updated"))
            if com_updated:
                print(
                    f"[INFO] Word COM selesai: {upd_res.get('total_pages')} halaman | "
                    f"TOC={upd_res.get('toc_count')} | TOF={upd_res.get('tof_count')}"
                )
                if upd_res.get("pdf_path"):
                    print(f"[INFO] PDF diekspor ke -> {upd_res['pdf_path']}")
            elif upd_res.get("warning"):
                print(f"[WARNING] {upd_res['warning']}")

        if not parsed.no_qa:
            qa_res = verify_docx(output_file, mode=detected_format, com_updated=com_updated)
            print_qa_report(qa_res)
            if not qa_res.get("passed"):
                print("[ERROR] QA Verification gagal. Periksa rincian di atas.")
                sys.exit(2)

        print("\n" + "=" * 65)
        print(f" SUCCESS: Dokumen berhasil dibuat -> {output_file}")
        print("=" * 65)

    except SystemExit:
        raise
    except Exception as e:
        print(f"\n[ERROR] Gagal memproses dokumen: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
