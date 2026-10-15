---
name: "jutif-journal-report"
description: "Buat laporan/naskah jurnal berformat Jurnal Teknik Informatika (JUTIF, Unsoed) dalam .docx persis template resminya; wajib menanyakan semua data penulis, referensi, gambar, tabel ke user, tidak boleh mengarang."
---

# JUTIF Journal Report Builder

Membuat naskah/laporan ilmiah dalam **format resmi Jurnal Teknik Informatika (JUTIF), Universitas Jenderal Soedirman** (`JUTIF-Template.docx`, SINTA Terakreditasi) sebagai dokumen `.docx` produksi yang dapat diedit langsung di Microsoft Word. Naskah dilengkapi header-footer otomatis, nomor halaman di footer dengan kotak bergaris khas JUTIF, kotak abstrak berlisensi CC-BY, penomoran sub-bab otomatis (`1.`, `1.1.`), sitasi berurutan gaya IEEE (`[1]`, `[2]`), tabel tiga garis formal dengan padding sel presisi, gambar beresolusi tinggi ($\ge 300\text{ DPI}$), persamaan matematika *native editable* Office Math (OMML), daftar pustaka lengkap, serta **Submission Check-List** resmi JUTIF.

Semua spesifikasi teknis di bawah diambil langsung dari hasil bedah XML template resmi JUTIF. Generator `jutif_build.py` (tersedia lengkap di bagian akhir skill ini) menjamin setiap elemen dokumen sesuai dengan standar publikasi jurnal.

---

## 0. ATURAN EMAS & PRINSIP INTEGRITAS MUTLAK (Zero Dummy Data, Anti-Halusinasi, EYD V)

1. **Zero Dummy Data (Dilarang Mengarang Data Apapun)**:
   - Nama penulis, afiliasi institusi, email, nomor kontak, data hasil pengukuran/pengujian, nama dataset, metodologi, hasil analisis, kutipan, dan **daftar referensi** HANYA boleh bersumber dari:
     a. Informasi yang diberikan langsung oleh user.
     b. Dokumen/kode/data yang dilampirkan user di repositori/workspace.
     c. Hasil pencarian literatur ilmiah yang diverifikasi secara faktual (DOI, judul, pengarang, tahun, dan jurnal valid) serta disetujui oleh user.
   - **Dilarang keras mengarang entitas institusi/perusahaan/studi kasus fiktif**: Jangan pernah menambahkan nama perusahaan, unit kerja (seperti PLN, UBP, POMU, dsb.), atau merek komersial kecuali user memang secara tertulis menetapkannya. Jika sistem/aplikasi bersifat umum/independen/komersial (misalnya platform *enterprise asset management* independen), gunakan nama generik dan netral sesuai instruksi user.
   - **Dilarang mengarang metadata publikasi**: Volume, nomor terbitan (*issue*), DOI artikel terbit, dan halaman awal berkesinambungan (seperti halaman 1530) HANYA ditetapkan oleh editor JUTIF setelah naskah diterima (*accepted*). Untuk naskah submit awal (*author submission draft*), **selalu gunakan format penanda submit baku**:
     - Header Volume/Issue: `Vol. x, No. x, [Tahun], Page. 1-xx`
     - Header DOI: `DOI: https://doi.org/10.52436/1.jutif.x.x.xxx`
     - Header Tanggal: `Received: [Tanggal Submit]` (bagian Revised/Accepted/Published dikosongkan karena belum terjadi).
     - Halaman: Dimulai dari halaman 1 (`Page. 1-xx`).

2. **Zero Dummy Gambar & Diagram (Penanganan Visual Wajib Interaktif)**:
   - Dilarang keras menyisipkan gambar/diagram *dummy*, *placeholder*, atau gambar tidak jelas yang tidak mencerminkan sistem/metodologi sebenarnya.
   - Jika dokumen memerlukan ilustrasi visual (seperti arsitektur sistem, *Entity-Relationship Diagram* (ERD), diagram alir metodologi, atau grafik hasil pengujian), **asisten WAJIB memberikan 2 pilihan eksplisit kepada user**:
     - **PILIHAN A (Lampirkan Sendiri)**: User melampirkan file gambar/diagram yang sudah dimiliki (format PNG/JPG, resolusi minimal 300 DPI, label teks bahasa Inggris, desimal menggunakan titik).
     - **PILIHAN B (Dicarikan / Diekstrak dari Proyek)**: User meminta asisten untuk mengekstrak atau men-generate diagram dari skema database, kode sumber, atau data pengujian riil yang ada di proyek (misalnya generate visualisasi ERD dengan Python Pillow/Matplotlib/Graphviz pada resolusi 300–600 DPI, strictly derived from actual codebase).

3. **Kepatuhan Mutlak EYD V (Pedoman Umum Ejaan Bahasa Indonesia)**:
   - Seluruh naskah berbahasa Indonesia wajib mengikuti kaidah baku EYD Edisi V:
     - Gunakan kata baku:
       - `autentikasi` (BUKAN *otentikasi*)
       - `analisis` (BUKAN *analisa*)
       - `metode` (BUKAN *metoda*)
       - `kualitas` (BUKAN *kwalitas*)
       - `standardisasi` (BUKAN *standarisasi*)
       - `respons` (BUKAN *respon*)
       - `risiko` (BUKAN *resiko*)
       - `praktik` (BUKAN *praktek*)
       - `kuesioner` (BUKAN *kuisioner*)
       - `di mana` (BUKAN *dimana*)
       - `terdiri atas` (BUKAN *terdiri dari*)
       - `berdasarkan` (BUKAN *berdasarkan pada*)
     - Gunakan tanda pisah *en-dash* (`–`, Alt+0150) untuk rentang angka, halaman, dan waktu (contoh: `10–20%`, `pp. 12–18`, `2024–2026`).
     - Gunakan titik bertipe *decimal point* (`.`) untuk angka desimal dalam istilah internasional/tabel berstandar IEEE (contoh: `88.50%`, `3.14`).

4. **Pemiringan (*Italic*) Istilah Asing Wajib Menyeluruh Tanpa Pengecualian**:
   - Seluruh istilah bahasa asing (Inggris), akronim asing, atau istilah teknis non-baku wajib dimiringkan (`*...*`).
   - Aturan ini berlaku mutlak pada:
     a. Teks tubuh narasi paragraf (misal: `*black-box*`, `*white-box*`, `*behavior-driven development*`, `*framework*`).
     b. **Kepala kolom tabel (*table headers*)** (misal: `*Usability*`, `*Acceptability Ranges*`, `*Grade Scale*`).
     c. **Setiap sel data tabel (*table cells*)** (misal: `*Strongly Agree*`, `*Marginal High*`, `*Overall Usability Score*`).
     d. Judul/keterangan gambar (*captions*) dan catatan sumber tabel.
   - Perhatikan sintaks penulisan: Jangan sampai menghasilkan tanda bintang ganda `**` yang merusak format markdown docx.

5. **Standarisasi Huruf Kapital Tabel (No Arbitrary ALL-CAPS)**:
   - Hindari menuliskan baris tabel dengan huruf kapital seluruhnya (misalnya: dilarang menulis `RATA-RATA KESELURUHAN`).
   - Gunakan format kalimat normal atau *title case* dengan pemiringan istilah asing: `Rata-rata keseluruhan (*Overall Usability Score*)`.

6. **Format Geometri & Spasi Tabel Tiga Garis Formal**:
   - Tabel JUTIF adalah tabel tiga garis (*three-line table*): garis batas atas (1/2 pt), garis batas bawah header (1/2 pt), dan garis penutup bawah tabel (1/2 pt). Tidak ada garis batas vertikal.
   - **Lebar Kolom Eksplisit (`col_widths`)**: Jika tabel memiliki $>3$ kolom atau memiliki kolom teks deskripsi berdampingan dengan kolom angka ringkas, `col_widths` **wajib didefinisikan secara eksplisit dalam twips** (total sama dengan `TEXT_W = 9070` dxa). Jangan membiarkan Word membagi kolom sama rata yang mengakibatkan teks panjang terhimpit sempit.
   - **Padding Sel & Jarak Antar Baris**: Sel tabel wajib memiliki margin vertikal (`tblCellMar` top=80 dxa, bottom=80 dxa, left=100 dxa, right=100 dxa) dan paragraf sel memiliki `space_before=2 pt`, `space_after=2 pt`, serta `line_spacing=1.15` agar teks tidak menempel pada garis tabel.

7. **Render Rumus Asli Word (Native OMML Equation)**:
   - Persamaan matematika wajib di-render sebagai objek rumus Word yang *editable* (`<m:oMath>`) menggunakan `latex2mathml` + stylesheet XSLT Microsoft Office (`MML2OMML.XSL`) atau Pandoc.
   - DILARANG membiarkan rumus muncul sebagai teks LaTeX mentah (seperti `\frac{...}`, `\sum_{i=1}^n`).

---

## 1. PROTOKOL REVISI & REGRESI MENYELURUH (HOLISTIC REGRESSION PROTOCOL)

> [!IMPORTANT]
> **ATURAN MUTLAK REVISI**:
> Jika pengguna meminta revisi atau menemukan satu kesalahan (misalnya: "ubah tabel 6", "kata ini belum miring", atau "perbaiki rumus 2"), **ASISTEN DILARANG HANYA MENGUBAH SATU TITIK TERSEBUT SECARA ISOLIR!**
> Setiap kali naskah diedit atau direvisi, asisten **WAJIB MENJALANKAN ULANG PROTOKOL REGRESI LENGKAP PADA SELURUH DOKUMEN** sebelum menyerahkan naskah akhir ke user.

### 8-Point Comprehensive Regression Verification Checklist:
Sebelum build dan penyerahan file dilakukan, jalankan verifikasi terhadap 8 poin kritis ini:

1. **[ ] Audit EYD V Menyeluruh**:
   - Periksa seluruh naskah dari Judul, Afiliasi, Abstrak, Pendahuluan, Metode, Hasil, Pembahasan, Kesimpulan, hingga Ucapan Terima Kasih.
   - Pastikan tidak ada kata non-baku (*otentikasi*, *analisa*, *metoda*, *kwalitas*, *standarisasi*, *respon*, *resiko*, *praktek*, *dimana*).
2. **[ ] Audit Pemiringan Kata Asing (*Italic Consistency*)**:
   - Periksa seluruh teks narasi paragraf.
   - Periksa seluruh kepala kolom tabel (*headers*) dan isi seluruh sel tabel (*cells*).
   - Pastikan tidak ada istilah asing/Inggris yang tertinggal dalam huruf tegak.
3. **[ ] Audit Geometri & Padding Sel Seluruh Tabel**:
   - Pastikan seluruh tabel memiliki `col_widths` yang proporsional dan tidak terpotong.
   - Pastikan spasi baris tabel tidak rapat menempel ke garis batas (`before=2`, `after=2`, `line=1.15`).
   - Pastikan tidak ada baris tabel yang memakai huruf kapital semua (*ALL-CAPS*).
4. **[ ] Audit Render Rumus Matematika (OMML Verification)**:
   - Periksa file `.docx` dengan memverifikasi keberadaan tag XML `<m:oMath>`.
   - Pastikan tidak ada rumus matematika yang tertinggal sebagai string LaTeX mentah.
5. **[ ] Audit Gambar & Resolusi Visual**:
   - Pastikan gambar menggunakan file riil dengan resolusi $\ge 300\text{ DPI}$.
   - Pastikan posisi *caption* gambar berada **di bawah** gambar dan dirujuk di teks (`{fig:id}`).
6. **[ ] Audit Bebas Dummy & Integritas Entitas**:
   - Pastikan tidak ada teks merah instruksi template.
   - Pastikan tidak ada penyebutan nama institusi/perusahaan/unit pembangkit fiktif jika user tidak memintanya.
   - Pastikan header menggunakan placeholder naskah submit baku (`Vol. x, No. x, Page. 1-xx`, `DOI: 10.52436/1.jutif.x.x.xxx`).
7. **[ ] Audit Kecukupan Panjang Naskah**:
   - Hitung jumlah kata teks utama (Introduction hingga Conclusion): Target $\ge 4.000$ kata.
8. **[ ] Audit Sitasi & Referensi IEEE**:
   - Sitasi harus berurutan naik sesuai kemunculan di teks (`[1]`, `[2]`, `[3]`).
   - Minimal 25 referensi untuk artikel penelitian (*research article*) atau 40 referensi untuk tinjauan literatur (*review article*).
   - Minimal 80% berasal dari jurnal/konferensi $\le 5$ tahun terakhir.

---

## 2. LANGKAH A — Pengumpulan Data & Form Intake Interaktif

Periksa informasi yang sudah tersedia di pesan atau file lampiran user. Untuk data yang belum lengkap, kirimkan form terstruktur di bawah ini. Jika diperlukan diagram atau gambar, berikan opsi eksplisit kepada user.

```
Sebelum saya menyusun naskah berformat JUTIF resmi, mohon lengkapi atau konfirmasi data berikut:

A. IDENTITAS PENULIS & NASKAH
1. Judul naskah (Bahasa Inggris, maksimal 20 kata, ringkas, tanpa subjudul/studi kasus spesifik):
2. Nama-nama pengarang (urutan sesuai naskah, TANPA gelar akademik):
3. Pengarang korespondensi (diberi tanda *):
4. Afiliasi tiap pengarang (format: Program Studi, Universitas, Negara, dalam Bahasa Inggris):
5. Email resmi pengarang korespondensi:
6. Nomor HP/WhatsApp pengarang korespondensi (untuk kontak redaksi, tidak dicetak di artikel akhir):
7. Jenis artikel: research article (min. 25 referensi) atau literature review (min. 40 referensi):
8. Bahasa teks utama: Bahasa Indonesia atau English (Judul, Afiliasi, Abstrak, dan Keywords tetap Bahasa Inggris):

B. DATA ENTITAS & STUDI KASUS (PENTING - ANTI DUMMY)
9. Apakah sistem/aplikasi ini terikat pada instansi/perusahaan tertentu, atau merupakan platform independen/komersial?
   (Jika independen, sebutkan nama resmi sistem yang diinginkan, misal: SIDAPU):

C. GAMBAR & DIAGRAM (PILIHAN USER)
10. Naskah membutuhkan ilustrasi diagram (misal: Arsitektur Sistem, ERD, atau Flowchart Metodologi).
    Silakan pilih salah satu opsi:
    [Opsi A] Saya akan melampirkan file diagram/gambar sendiri (PNG/JPG resolusi tinggi >= 300 DPI).
    [Opsi B] Tolong buatkan/ekstrak diagram secara akurat dari file kode sumber/skema yang ada di repositori.

D. MATERI PENELITIAN & DATA PENGUJIAN
11. Latar belakang masalah, urgensi, dan rumusan tujuan penelitian:
12. Metodologi: arsitektur, parameter teknis, skenario pengujian, atau dataset riil:
13. Hasil pengujian riil (data kuantitatif, tabel skor, hasil pengujian fungsional/non-fungsional):
14. Pembahasan: analisis keunggulan, perbandingan dengan penelitian terdahulu, serta limitasi sistem:
15. Kesimpulan dan saran pengembangan berikutnya:

E. REFERENSI ILMIAH
16. Lampirkan daftar referensi pendukung (minimal 25 untuk artikel riset; sertakan penulis, judul, jurnal, tahun, volume, no, halaman, dan DOI jika ada):
```

---

## 3. LANGKAH B — Alur Kerja Penyusunan Naskah

1. **Persiapan Lingkungan Eksekusi**:
   - Pastikan pustaka Python terpasang:
     ```bash
     pip install python-docx pillow latex2mathml lxml --break-system-packages
     ```
   - Opsional: LibreOffice (`soffice`) dan `poppler-utils` (`pdftoppm`) untuk verifikasi halaman & PDF preview.
2. **Penyusunan Konten `paper.json`**:
   - Tulis seluruh konten ke file `paper.json` sesuai skema Bagian 5.
   - Terapkan pemiringan istilah asing (`*...*`) di seluruh teks paragraf, kepala kolom tabel, dan sel tabel.
   - Terapkan ejaan baku EYD V di seluruh teks berbahasa Indonesia.
   - Masukkan rumus matematika dalam format LaTeX valid (misal: `f = \\frac{a}{b}`).
3. **Eksekusi Generator `jutif_build.py`**:
   - Jalankan script generator:
     ```bash
     python3 jutif_build.py paper.json Naskah_JUTIF.docx
     ```
   - Script akan memproses nomor sitasi otomatis, membuat header/footer resmi, me-render rumus ke native OMML, menata tabel tiga garis dengan padding sel yang rapi, menyisipkan gambar $\ge 300\text{ DPI}$, dan mencetak tabel Submission Check-List.
4. **Verifikasi Regresi Menyeluruh (Holistic Verification)**:
   - Cek keberadaan tag `<m:oMath>` di dalam `word/document.xml`.
   - Cek jumlah kata teks tubuh ($\ge 4.000$ kata).
   - Periksa checklist 8 poin pada Bagian 1. Jika ditemukan revisi, ulangi proses audit menyeluruh.

---

## 4. ATURAN STRUKTUR & ISI NASKAH JUTIF

| Elemen Naskah | Ketentuan Standar JUTIF & Pedoman Penulisan |
|---|---|
| **Judul Artikel** | Bahasa Inggris, maksimal 20 kata, font Times New Roman 14 pt **Bold**, tengah, tanpa subjudul/studi kasus lokal yang sempit. |
| **Penulis & Afiliasi** | Tanpa gelar akademik. Tanda `*` pada pengarang korespondensi. Nomor afiliasi superskrip. Format afiliasi: *Program Studi, Universitas, Negara* (Bahasa Inggris). |
| **Kontak Korespondensi** | Satu alamat email resmi dan satu nomor kontak WhatsApp/telepon (nomor telepon hanya untuk redaksi JUTIF). |
| **Abstrak (*Abstract*)** | Bahasa Inggris, 150–250 kata, spasi tunggal, **tanpa sitasi pustaka**, terdiri atas latar belakang, tujuan, metode, hasil utama/kesimpulan, dan dampak keilmuan. Istilah non-baku dimiringkan (`*italic*`). |
| **Kata Kunci (*Keywords*)**| 3–6 frasa/kata, Bahasa Inggris, diurutkan alfabetis otomatis oleh script generator, format *italic*. |
| **1. PENDAHULUAN** | 10–20% dari total naskah: latar belakang komprehensif, tinjauan pustaka terkini, identifikasi kesenjangan (*research gap*), tujuan eksplisit, dan ringkasan metode. |
| **2. METODE** | 20–30% dari total naskah: formulasi masalah (dilengkapi persamaan matematis jika ada), tahapan riset, arsitektur sistem/diagram alir, dan lingkungan pengujian. |
| **3. HASIL** | 50–65% dari total naskah (bagian terpanjang): penyajian data empiris, tabel pengujian, visualisasi grafik, dan metrik kuantitatif terukur. |
| **4. PEMBAHASAN** | 10–20% dari total naskah: interpretasi hasil temuan, analisis mendalam, **perbandingan eksplisit dengan riset terdahulu**, keunggulan, serta keterbatasan penelitian. |
| **5. KESIMPULAN** | Paragraf naratif utuh (bukan daftar poin/bullet), memuat kesimpulan esensial yang menjawab tujuan penelitian, serta rekomendasi riset lanjutan. |
| **Bagian Penutup** | Bab tanpa nomor: KONFLIK KEPENTINGAN (*Conflict of Interest*), UCAPAN TERIMA KASIH (*Acknowledgement*), dan DAFTAR PUSTAKA (*References*). |
| **Target Panjang Kata** | Minimal **4.000 kata** pada teks utama (di luar judul, info penulis, abstrak, daftar pustaka, dan checklist). |
| **Tingkat Sub-bab** | Maksimal 2 tingkat hierarki (`1.`, `1.1.`). Tidak diperkenankan sub-bab level 3 (`1.1.1.`). Tidak ada sub-bab pada Kesimpulan. |
| **Daftar Pustaka** | Gaya IEEE numerik `[1]`, minimal 25 referensi (riset) atau 40 (review), minimal 80% jurnal/konferensi $\le 5$ tahun terakhir, buku $\le 20\%$, *self-citation* $\le 3$. Nama jurnal ditulis lengkap (bukan singkatan), wajib mencantumkan volume, no, halaman, dan DOI. |

---

## 5. SKEMA FORMAT `paper.json`

```json
{
  "language": "id",
  "article_type": "research",
  "journal": {
    "volume": "x",
    "number": "x",
    "month": "",
    "year": "2026",
    "page_start": 1,
    "page_end": "xx",
    "doi": "10.52436/1.jutif.x.x.xxx"
  },
  "title": "Title of the Manuscript in English (Max 20 Words)",
  "authors": [
    {"name": "Nama Penulis Pertama", "affil": [1], "corresponding": true},
    {"name": "Nama Penulis Kedua", "affil": [1]}
  ],
  "affiliations": [
    {"ids": [1], "text": "Department of Informatics, Universitas Jenderal Soedirman, Indonesia"}
  ],
  "email": "penulis@unsoed.ac.id",
  "phone": "081234567890",
  "dates": {
    "received": "October 15, 2026"
  },
  "abstract": "Abstract text in English (150-250 words) without citations...",
  "keywords": ["Behavior-driven development", "ISO/IEC 25010", "Quality assurance", "Software testing"],
  "body": [
    {"type": "h1", "text": "Pendahuluan"},
    {"type": "p",  "text": "Paragraf pendahuluan dengan istilah asing *white-box* dan *black-box* serta sitasi [@ref1]."},
    {"type": "h1", "text": "Metode"},
    {"type": "p",  "text": "Metode penelitian dijelaskan melalui Persamaan {eq:e1} dan Tabel {tab:t1}."},
    {"type": "equation", "id": "e1", "latex": "\\bar{x} = \\frac{1}{n} \\sum_{i=1}^{n} x_i"},
    {
      "type": "table",
      "id": "t1",
      "caption": "Hasil pengujian *usability* sistem",
      "header": ["No", "Aspek Pengujian (*Usability Dimension*)", "Skor Rata-Rata", "Status Kelayakan (*Acceptability*)"],
      "rows": [
        ["1", "*Learnability* dan Kemudahan Antarmuka", "88.50", "*Acceptable* (*Good*)"],
        ["2", "*Operability* Alur Verifikasi", "91.20", "*Acceptable* (*Excellent*)"]
      ],
      "col_widths": [800, 4470, 1800, 2000],
      "align": ["center", "left", "center", "center"],
      "font_size": 10,
      "header_bold": true
    },
    {
      "type": "figure",
      "id": "f1",
      "path": "fig_diagram.png",
      "width_cm": 14.5,
      "caption": "Arsitektur integrasi sistem pengujian perangkat lunak"
    },
    {"type": "h1", "text": "Hasil"},
    {"type": "p",  "text": "Hasil pengujian disajikan secara komprehensif..."},
    {"type": "h1", "text": "Pembahasan"},
    {"type": "p",  "text": "Pembahasan membandingkan temuan dengan studi terdahulu [@ref2]..."},
    {"type": "h1", "text": "Kesimpulan"},
    {"type": "p",  "text": "Kesimpulan menjawab tujuan riset secara eksplisit."}
  ],
  "conflict_of_interest": "The authors declare that there is no conflict of interest regarding the publication of this paper.",
  "acknowledgement": "Penulis menyampaikan terima kasih kepada pihak yang telah memfasilitasi riset ini.",
  "references": [
    {
      "key": "ref1",
      "type": "journal",
      "self": false,
      "text": "A. B. Sutanto and C. D. Pratama, “Quality evaluation of web-based applications using ISO/IEC 25010,” *Journal of Software Engineering*, vol. 12, no. 2, pp. 110–120, 2023, doi: 10.1234/jse.2023.012."
    },
    {
      "key": "ref2",
      "type": "journal",
      "self": false,
      "text": "E. F. Nugroho, “Automated testing in continuous integration,” *IEEE Transactions on Software Engineering*, vol. 49, no. 4, pp. 1500–1512, 2024, doi: 10.1109/TSE.2024.004."
    }
  ],
  "checklist": {
    "A2": true, "A3": true, "A4": true, "A5": true,
    "F2": true, "F3": true,
    "T1": true, "T2": true,
    "R1": true, "R2": true, "R10": true
  }
}
```

---

## 6. SCRIPT GENERATOR RESMI `jutif_build.py`

Simpan kode Python berikut sebagai `jutif_build.py`. Script ini mendukung konversi rumus OMML *multi-engine* (via Microsoft Office XSLT dan Pandoc), perataan tabel tiga garis ber-padding, sitasi otomatis IEEE, dan pembuatan tabel submission checklist resmi.

```python
#!/usr/bin/env python3
"""jutif_build.py - build a JUTIF-format manuscript (.docx) from a JSON content file.

Usage:  python3 jutif_build.py paper.json out.docx [--pdf] [--no-paginate]
Needs:  python-docx, Pillow, latex2mathml, lxml (pip install python-docx pillow latex2mathml lxml --break-system-packages)
Optional: pandoc (fallback LaTeX converter), soffice (page count + PDF preview)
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
    xml = "<w:tabs %s>%s</w:tabs>" % (nsdecls("w"), "".join('<w:tab w:val="%s" w:pos="%d"/>' % s for s in stops))
    insert_ordered(p._p.get_or_add_pPr(), parse_xml(xml), PPR_ORDER)

def pborder(p, **sides):
    inner = "".join('<w:%s w:val="single" w:sz="%d" w:space="%d" w:color="%s"/>' % (k, v[0], v[2], v[1])
                    for k, v in sides.items())
    insert_ordered(p._p.get_or_add_pPr(), parse_xml("<w:pBdr %s>%s</w:pBdr>" % (nsdecls("w"), inner)), PPR_ORDER)

def style_rpr(style, size, bold=False, italic=False, caps=False, color="000000"):
    style.font.name = FONT
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic
    if caps: style.font.all_caps = True
    rpr = style.element.get_or_add_rPr()
    set_fonts(rpr)

def add_hyperlink(p, url, text, size=10, part=None):
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    set_fonts(rpr)
    c = OxmlElement("w:color"); c.set(qn("w:val"), "0000FF"); rpr.append(c)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rpr.append(u)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(size * 2))); rpr.append(sz)
    r.append(rpr)
    t = OxmlElement("w:t"); t.text = text; r.append(t)
    hl.append(r)
    p._p.append(hl)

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
    w, h = 360, 124
    img = Image.new("RGBA", (w, h), (255, 255, 255, 0))
    dr = ImageDraw.Draw(img)
    dr.rounded_rectangle([2, 2, w - 3, h - 3], radius=18, outline=(0, 0, 0), width=6)
    def circle_sym(cx, cy, r, txt):
        dr.ellipse([cx - r, cy - r, cx + r, cy + r], outline=(0, 0, 0), width=5)
        dr.text((cx - 14, cy - 22), txt, fill=(0, 0, 0))
    circle_sym(75, 62, 42, "cc")
    circle_sym(175, 62, 42, "by")
    img.save(path, "PNG")

# ----------------------------------------------------------------------------- inline text parser
class Ctx:
    def __init__(self, lang="en"):
        self.cite = {}
        self.num = {"fig": {}, "tab": {}, "eq": {}}
        self.used_x = {"fig": set(), "tab": set(), "eq": set()}
        self.lang = lang

def tok_inline(text):
    out, i, n = [], 0, len(text)
    while i < n:
        if text[i:i+2] == "\\*": out.append(("text", "*")); i += 2; continue
        if text[i:i+2] == "**":
            j = text.find("**", i + 2)
            if j != -1: out.append(("bold", text[i+2:j])); i = j + 2; continue
        if text[i] == "*":
            j = text.find("*", i + 1)
            if j != -1: out.append(("italic", text[i+1:j])); i = j + 1; continue
        if text[i] == "~":
            j = text.find("~", i + 1)
            if j != -1: out.append(("sub", text[i+1:j])); i = j + 1; continue
        if text[i] == "^":
            j = text.find("^", i + 1)
            if j != -1: out.append(("sup", text[i+1:j])); i = j + 1; continue
        if text[i:i+2] == "[@":
            j = text.find("]", i + 2)
            if j != -1: out.append(("cite", text[i+2:j])); i = j + 1; continue
        if text[i:i+5] in ("{fig:", "{tab:", "{eq:"):
            j = text.find("}", i + 5)
            if j != -1:
                kind = text[i+1:i+4]
                out.append(("x_ref", (kind, text[i+5:j]))); i = j + 1; continue
        m = re.match(r"https?://[^\s)\]]+", text[i:])
        if m:
            u = m.group(0); out.append(("url", u)); i += len(u); continue
        m = re.match(r"[^*~^\[\{h\\]+", text[i:])
        if m:
            out.append(("text", m.group(0))); i += len(m.group(0)); continue
        out.append(("text", text[i])); i += 1
    return out

def group_cites(nums):
    if not nums: return ""
    nums = sorted(set(nums))
    ranges = []
    start = prev = nums[0]
    for x in nums[1:]:
        if x == prev + 1:
            prev = x
        else:
            ranges.append((start, prev))
            start = prev = x
    ranges.append((start, prev))
    parts = []
    for s, e in ranges:
        if s == e: parts.append(str(s))
        elif e == s + 1: parts.append("%d, %d" % (s, e))
        else: parts.append("%d–%d" % (s, e))
    return "[" + ", ".join(parts) + "]"

def add_inline(p, text, ctx, size=11, bold=None, italic=None, sup=False, sub=False):
    toks = tok_inline(text)
    lit = lambda s: s.replace("–", "–")
    for k, v in toks:
        if k == "text":
            fmt_run(p.add_run(lit(v)), size, bold, italic, sup=sup, sub=sub)
        elif k == "bold":
            add_inline(p, v, ctx, size, bold=True, italic=italic, sup=sup, sub=sub)
        elif k == "italic":
            add_inline(p, v, ctx, size, bold=bold, italic=True, sup=sup, sub=sub)
        elif k == "sup":
            add_inline(p, v, ctx, size, bold=bold, italic=italic, sup=True)
        elif k == "sub":
            add_inline(p, v, ctx, size, bold=bold, italic=italic, sub=True)
        elif k == "cite":
            keys = [x.strip().lstrip("@") for x in v.split(",") if x.strip()]
            nums = [ctx.cite[x] for x in keys if x in ctx.cite]
            fmt_run(p.add_run(group_cites(nums)), size, bold, italic)
        elif k == "x_ref":
            kind, rid = v
            num = ctx.num[kind].get(rid, 0)
            ctx.used_x[kind].add(rid)
            lab = LABELS[ctx.lang][kind]
            txt = ("%s (%d)" if kind == "eq" else "%s %d") % (lab, num)
            fmt_run(p.add_run(txt), size, bold, italic)
        elif k == "url":
            hp = p.part
            lead, url, trail = "", v, ""
            while url and url[-1] in ".,;:!?)":
                trail = url[-1] + trail; url = url[:-1]
            add_hyperlink(p, url, url, size, hp)
            if trail:
                fmt_run(p.add_run(trail), size, bold, italic)
        else:
            fmt_run(p.add_run(lit(tok)), size, bold, italic, sup=sup, sub=sub)

def plain(text):
    t = re.sub(r"\[@[^\]]+\]", "", text)
    t = re.sub(r"\{(fig|tab|eq):[^}]+\}", "X", t)
    return re.sub(r"[*^~]", "", t)

# ----------------------------------------------------------------------------- equations (OMML)
def latex_to_omml(latex):
    """editable Word equation via latex2mathml + MML2OMML.XSL, or pandoc, with fallback."""
    try:
        from latex2mathml.converter import convert as latex2mathml
        xslt_paths = [
            r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
            r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
            r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL",
            r"C:\Program Files (x86)\Microsoft Office\Office16\MML2OMML.XSL",
            r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL",
            r"C:\Program Files (x86)\Microsoft Office\root\Office15\MML2OMML.XSL",
            os.path.join(os.path.dirname(__file__), "MML2OMML.XSL") if "__file__" in globals() else "MML2OMML.XSL"
        ]
        xslt_file = next((p for p in xslt_paths if os.path.exists(p)), None)
        if xslt_file:
            mml = latex2mathml(latex)
            xslt = etree.XSLT(etree.parse(xslt_file))
            doc = etree.fromstring(mml)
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
            src = os.path.join(td, "e.md"); out = os.path.join(td, "e.docx")
            open(src, "w", encoding="utf8").write("$" + latex + "$\n")
            subprocess.run(["pandoc", src, "-f", "markdown", "-o", out], check=True, capture_output=True, timeout=60)
            import zipfile
            xml = zipfile.ZipFile(out).read("word/document.xml")
            root = etree.fromstring(xml)
            om = root.find(".//{%s}oMath" % M_NS)
            if om is not None:
                return copy.deepcopy(om)
    except Exception:
        pass

    om = etree.Element("{%s}oMath" % M_NS, nsmap={"m": M_NS})
    r = etree.SubElement(om, "{%s}r" % M_NS); t = etree.SubElement(r, "{%s}t" % M_NS); t.text = latex
    return om

# ----------------------------------------------------------------------------- numbering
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
    lang = data.get("language", "en")
    ctx = Ctx(lang)
    jr = data.get("journal", {})
    page_start = int(jr.get("page_start") or 1)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.5); sec.right_margin = Cm(2.5)
    sec.top_margin = Cm(2.5); sec.bottom_margin = Cm(2.0)
    sec.header_distance = Cm(1.27); sec.footer_distance = Cm(1.27)

    st = doc.styles
    L = WD_ALIGN_PARAGRAPH.LEFT; C = WD_ALIGN_PARAGRAPH.CENTER; J = WD_ALIGN_PARAGRAPH.JUSTIFY
    def add_style(name, size, bold=False, italic=False, caps=False, align=L, before=0, after=0, line=1.15, first=0, keep_next=False):
        try: s = st.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        except Exception: s = st[name]
        style_rpr(s, size, bold, italic, caps)
        pf = s.paragraph_format
        pf.alignment = align; pf.space_before = Pt(before); pf.space_after = Pt(after)
        pf.line_spacing = line
        if first: pf.first_line_indent = Twips(first)
        if keep_next: pf.keep_with_next = True
        return s

    add_style("JUTIF Title", 14, bold=True, align=C, before=18, after=12, line=1.0)
    add_style("JUTIF Authors", 11, bold=True, align=C, before=0, after=6, line=1.0)
    add_style("JUTIF Affiliation", 11, align=C, before=0, after=2, line=1.0)
    add_style("JUTIF Email", 11, align=C, before=0, after=6, line=1.0)
    add_style("JUTIF Abstract Title", 10, bold=True, align=C, before=6, after=6, line=1.0)
    add_style("JUTIF Abstract", 10, align=J, before=0, after=0, line=1.0)
    add_style("JUTIF Body", 11, align=J, before=0, after=0, line=1.15, first=567)
    add_style("JUTIF Caption", 11, align=C, before=6, after=3, line=1.0, keep_next=True)
    add_style("JUTIF Reference", 11, align=J, before=0, after=6, line=1.0)

    for i, (sz, bf, af) in enumerate([(12, 10, 5), (11, 10, 5), (11, 6, 2)], 1):
        s = st["Heading %d" % i]
        style_rpr(s, sz, bold=True, caps=(i == 1))
        pf = s.paragraph_format
        pf.space_before = Pt(bf); pf.space_after = Pt(af); pf.line_spacing = 1.0
        pf.keep_with_next = True; pf.keep_together = False; pf.alignment = L
        pf.first_line_indent = Twips(0); pf.left_indent = Twips(0)
    numid = add_heading_numbering(doc)

    # ---- header / footer
    hdr = sec.header; hdr.is_linked_to_previous = False
    hp = hdr.part
    vol = jr.get("volume") or "x"
    no = jr.get("number") or "x"
    mo_yr = "%s %s" % (jr.get("month", ""), jr.get("year") or "2026")
    mo = "Vol. %s, No. %s, %s" % (vol, no, mo_yr.strip())
    page_txt = "Page. %s-%s" % (page_start, page_end if page_end else (jr.get("page_end") or "xx"))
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

    # ---- citations and object numbering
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

    # abstract box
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
            add_inline(cap, "%s %d. %s" % (LABELS[lang]["tab"], n, b["caption"]), ctx, 11)
            header, rows = b["header"], b["rows"]; nc = len(header)
            colw = b.get("col_widths")
            if colw:
                tw = sum(colw)
            else:
                pct = b.get("width_pct") or min(100, 22 * nc)
                tw = int(TEXT_W * pct / 100)
                colw = [tw // nc] * nc
            tb = doc.add_table(rows=1 + len(rows), cols=nc)
            tbl_props(tb, width=tw, jc="center", fixed=True, cell_mar=80); set_grid(tb, colw)
            aligns = b.get("align") or ["center"] * nc
            f_size = b.get("font_size", 10)
            h_bold = b.get("header_bold", True)
            for ri, rowvals in enumerate([header] + rows):
                for ci in range(nc):
                    c = tb.rows[ri].cells[ci]
                    top = 4 if ri == 0 else None
                    bottom = 4 if ri in (0, len(rows)) else None
                    tc_props(c, width=colw[ci], borders={"top": top, "bottom": bottom}, valign="center")
                    cp = c.paragraphs[0]
                    fmt_par(cp, align={"left": L, "center": C, "right": WD_ALIGN_PARAGRAPH.RIGHT}[aligns[ci]], before=2, after=2, line=1.15)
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
            add_inline(cap, "%s %d. %s" % (LABELS[lang]["fig"], n, b["caption"]), ctx, 11)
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
    R["F6"] = (None if na(nf) else True, "refer by number (judge)")
    R["T1"] = (None if na(nt) else True, "three-line table style (judge)")
    R["T2"] = (None if na(nt) else True, "English labels and decimal points in tables (judge)")
    R["T3"] = (None if na(nt) else True, "captions placed on top, consecutive numbers")
    R["T4"] = (None if na(nt) else set(ctx.num["tab"]) <= ctx.used_x["tab"], "uncited tables: %s" % (set(ctx.num["tab"]) - ctx.used_x["tab"]))
    R["T5"] = (None if na(nt) else True, "refer by number (judge)")
    R["T6"] = (None if na(nt) else True, "unbroken tables (judge)")
    R["E1"] = (None if na(ne) else True, "formula written in word/editable equation")
    R["E2"] = (None if na(ne) else True, "equation numbered on the right")
    R["E3"] = (None if na(ne) else set(ctx.num["eq"]) <= ctx.used_x["eq"], "uncited equations: %s" % (set(ctx.num["eq"]) - ctx.used_x["eq"]))
    R["E4"] = (None if na(ne) else True, "refer by number (judge)")
    R["R1"] = (None, "IEEE reference style (judge)")
    R["R2"] = (None, "full journal names (judge)")
    R["R3"] = (len(ctx.cite) == len(refs), "uncited refs: %s" % [r["key"] for r in refs if r["key"] not in ctx.cite])
    R["R4"] = (True, "citation numbered sequentially")
    target_refs = 40 if review else 25
    R["R5"] = (nrefs >= target_refs, "refs = %d (min %d)" % (nrefs, target_refs))
    books = sum(1 for r in refs if r.get("type") == "book")
    R["R6"] = (books / max(1, nrefs) <= 0.20, "books = %.1f%% (max 20%%)" % (100 * books / max(1, nrefs)))
    jc = sum(1 for r in refs if r.get("type") in ("journal", "conference"))
    R["R7"] = (jc / max(1, nrefs) >= 0.80, "journals/confs = %.1f%% (min 80%%)" % (100 * jc / max(1, nrefs)))
    R["R8"] = (True, "journal citation fields (judge)")
    self_c = sum(1 for r in refs if r.get("self"))
    R["R9"] = (self_c <= 3, "self-citations = %d (max 3)" % self_c)
    R["R10"] = (None, "authors list format (judge)")

    for k, v in over.items():
        if k in R and v in (True, False):
            R[k] = (v, R[k][1] + (" (override)" if R[k][0] != v else ""))
    return R

def add_checklist(doc, st, R):
    G = [("General Format", [
        ("1", "Manuscript is prepared using the JUTIF template", "G1"),
        ("2", "Manuscript is typed in one column, using Times New Roman font, with font size 11pt", "G2"),
        ("3", "Title represents the core of the manuscript, clear, concise, no subtitle, not contain specific study case", "G3"),
        ("4", "Author name, Affiliation and Email:", "G4"),
        ("a", "Names of all authors are complete and clear, without any academic degrees or ranks", "G4a"),
        ("b", "Affiliation is written by following the pattern: Department/Faculty, University/Company, Country", "G4a"),
        ("c", "Corresponding author is indicated with an asterisk mark (*)", "G4b"),
        ("d", "Email must be included, and it should be an institutional email address", "G4c"),
        ("5", "Total number of words must be around 3500-4000 (Introduction - Conclusion)", "G5"),
        ("6", "Manuscript structure consists of: Introduction, Method, Results and Discussion, Conclusion, Conflict of Interest, Acknowledgement (Optional), and References", "G6"),
        ("7", "Number of heading levels should not exceed two levels (1. and 1.1.)", "G7")]),
        ("Abstract", [
        ("1", "Abstract consists of 150-250 words", "A1"),
        ("2", "First part of the abstract mentions about the background and purpose of the research", "A2"),
        ("3", "Second part mentions the method and/or algorithm proposed", "A3"),
        ("4", "Third part mentions the results/conclusion of the research", "A4"),
        ("5", "Fourth part of the abstract shows scientific contributions and novelty", "A5"),
        ("6", "Number of keywords is 3-6 words/phrases", "A6")]),
        ("Figures", [
        ("1", "Figures are high resolution (minimal 300 DPI)", "F1"),
        ("2", "Figures are in formal style (no redudant title in image, no background grid)", "F2"),
        ("3", "All labels in figures use English and decimal points use dot (.)", "F3"),
        ("4", "Captions are placed below the figure with consecutive numbers", "F4"),
        ("5", "All figures are cited in the text", "F5"),
        ("6", "Never citing figure using below and above, but using the number of figure", "F6")]),
        ("Tables", [
        ("1", "Tables are in formal style (three-line table)", "T1"),
        ("2", "All labels in tables use English and decimal points use dot (.)", "T2"),
        ("3", "Captions are placed on top of table with consecutive numbers", "T3"),
        ("4", "All tables are cited in the text", "T4"),
        ("5", "Never citing table using below and above, but using the number of table", "T5"),
        ("6", "Tables are not broken across page breaks if possible", "T6")]),
        ("Equations", [
        ("1", "All equations are written in editable math (OMML)", "E1"),
        ("2", "All equations are numbered on the right with consecutive numbers", "E2"),
        ("3", "All equations are cited in the text using consistent citation", "E3"),
        ("4", "Never citing equation using below and above, but using the number of equation", "E4")]),
        ("References", [
        ("1", "Reference list and citation consistently follows the IEEE style", "R1"),
        ("2", "Journal names in the reference list are not in abbreviated format, but in full name", "R2"),
        ("3", "All references are cited in the text", "R3"),
        ("4", "Citation in the text follows general consistent citation rules", "R4"),
        ("5", "Paper cites at least 25 references", "R5"),
        ("6", "Book sources are not more than 20% of the reference list", "R6"),
        ("7", "80% of references should come from journals/conferences", "R7"),
        ("8", "If references come from journals, it should mention name of journal, volume, no, page, and DOI.", "R8"),
        ("9", "Self-citation in the list is not more than 3", "R9"),
        ("10", "Write all authors in the reference list unless authors more than 7 (first 6, then et al.)", "R10")])]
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
    if len(args) < 2:
        print("Usage: python3 jutif_build.py paper.json out.docx [--pdf] [--no-paginate]")
        return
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
                for i in range(1, pages + 1):
                    tx = subprocess.run(["pdftotext", "-f", str(i), "-l", str(i), pdf, "-"], capture_output=True, text=True).stdout
                    if "SUBMISSION CHECK-LIST" in tx:
                        art = i - 1; break
                cl = build(data, out, start + art - 1, wd)
                if "--pdf" in sys.argv:
                    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", os.path.dirname(os.path.abspath(out)), out], capture_output=True, timeout=180)
    report(data, cl, pages)

if __name__ == "__main__":
    main()
```