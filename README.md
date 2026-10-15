# Informatics Journal Report (JUTIF Builder & AI Agent Skill)

[![Python 3.8+](https://img.shields.io/badge/python-3.8+-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Format: JUTIF Unsoed](https://img.shields.io/badge/Journal-JUTIF%20Unsoed-green.svg)](https://jutif.if.unsoed.ac.id)
[![Equations: Native OMML](https://img.shields.io/badge/Equations-Native%20OMML-orange.svg)](https://learn.microsoft.com/en-us/archive/blogs/murrays/mathml-and-ecma-376-omml)

Generator dan **AI Agent Skill** otomatis untuk menyusun naskah/laporan ilmiah berformat resmi **Jurnal Teknik Informatika (JUTIF), Universitas Jenderal Soedirman** (SINTA Terakreditasi). 

Alat ini menghasilkan dokumen `.docx` siap submit yang presisi hingga level XML Office Open XML (OOXML), lengkap dengan header/footer resmi, kotak abstrak berlisensi CC-BY, persamaan matematika *native editable* Word (OMML), tabel tiga garis formal, sitasi otomatis IEEE, dan tabel **Submission Check-List**.

---

## 🌟 Fitur Utama (Key Features)

- **Native Office Math (OMML) Rendering**: Rumus matematika LaTeX dikonversi langsung menjadi elemen rumus Word *native* (`<m:oMath>`) menggunakan `latex2mathml` dan stylesheet `MML2OMML.XSL` resmi Microsoft Office. Tidak ada rumus yang tertinggal sebagai teks LaTeX mentah.
- **Tabel Tiga Garis Formal (*Three-Line Table*)**: Dilengkapi pengaturan lebar kolom eksplisit (`col_widths` dalam dxa/twips), padding vertikal sel (`tblCellMar` 80 dxa), dan spasi baris 1.15 pt sehingga teks tidak berhimpitan dengan garis tabel.
- **Kepatuhan Mutlak EYD V & Istilah Asing Miring (*Italics*)**: Mengaudit dan membakukan kata-kata bahasa Indonesia sesuai EYD Edisi V (*autentikasi*, *analisis*, *metode*, *kualitas*, *standardisasi*, *respons*, *risiko*, *praktik*, *di mana*, en-dash `–` untuk rentang angka). Seluruh istilah asing/Inggris dimiringkan (`*...*`) secara menyeluruh di paragraf narasi, kepala kolom (*headers*), dan sel data tabel (*cells*).
- **Integritas Bebas Dummy (Zero Dummy Data Policy)**: 
  - Tidak ada data fiktif, volume/halaman palsu, atau DOI fiktif. Naskah submit awal menggunakan format penanda submit baku (`Vol. x, No. x, Page. 1-xx`, `DOI: 10.52436/1.jutif.x.x.xxx`).
  - **Alur Gambar Interaktif**: Jika membutuhkan diagram/gambar, pengguna diberi pilihan: (A) Melampirkan file sendiri ($\ge 300\text{ DPI}$), atau (B) Meminta asisten mengekstrak/men-generate diagram dari file kode sumber/skema riil.
- **Sitasi Otomatis Format IEEE**: Mengurutkan nomor sitasi teks secara berurutan naik (`[1]`, `[2]`, `[3]`) dan menyinkronkannya dengan daftar pustaka.
- **JUTIF Submission Check-List**: Menghasilkan tabel checklist kelayakan naskah resmi JUTIF (General Format, Abstract, Figures, Tables, Equations, References) pada halaman terakhir artikel.
- **Protokol Regresi Menyeluruh (Holistic Regression Protocol)**: Jika terjadi revisi sekecil apa pun, sistem secara otomatis mengaudit ulang seluruh dokumen (EYD, italic tabel, geometri kolom, render rumus, resolusi gambar, dan target kata $\ge 4.000$ kata).

---

## 📁 Struktur Repositori

```text
Informatics-Journal-Report/
├── SKILL.md              # Spesifikasi lengkap AI Agent Skill (Google Antigravity / Claude)
├── jutif_build.py        # Script generator mandiri CLI (JSON -> .docx / .pdf)
├── paper.example.json    # Contoh lengkap konfigurasi naskah JUTIF
├── requirements.txt      # Dependensi pustaka Python
├── LICENSE               # Lisensi MIT
└── README.md             # Dokumentasi panduan penggunaan
```

---

## 🚀 Instalasi & Kebutuhan Sistem

Pastikan Anda menggunakan Python 3.8+ dan install dependensi:

```bash
pip install -r requirements.txt
```

### Dependensi Opsional:
- **Microsoft Office** (Word): Untuk stylesheet bawaan `MML2OMML.XSL` (otomatis terdeteksi pada Windows jika Office 2013/2016/2019/365 terpasang).
- **LibreOffice** (`soffice`) & `poppler-utils` (`pdftoppm`): Jika ingin mengaktifkan kalkulasi halaman otomatis dan ekspor PDF pratinjau (`--pdf`).

---

## 🛠️ Cara Penggunaan

### 1. Sebagai Alat Mandiri (Standalone Python CLI)

Susun naskah Anda ke dalam format JSON (lihat [`paper.example.json`](paper.example.json)), lalu jalankan:

```bash
python jutif_build.py paper.json Naskah_JUTIF.docx
```

Opsi tambahan:
```bash
# Menghasilkan naskah .docx sekaligus PDF pratinjau (membutuhkan LibreOffice)
python jutif_build.py paper.json Naskah_JUTIF.docx --pdf

# Menjalankan build tanpa perhitungan ulang halaman otomatis
python jutif_build.py paper.json Naskah_JUTIF.docx --no-paginate
```

### 2. Sebagai AI Agent Skill (Google Antigravity / Claude Desktop / Cursor)

Salin folder repositori ini atau file `SKILL.md` ke direktori skill agent Anda:

- **Google Antigravity IDE**: Letakkan di `.agents/skills/jutif-journal-report/SKILL.md` di root workspace Anda.
- **Claude Desktop / Cursor**: Referensikan panduan `SKILL.md` sebagai *system instructions* atau *custom skill*.

Agent akan secara interaktif:
1. Menampilkan formulir terstruktur untuk mengumpulkan data naskah, penulis, afiliasi, data pengujian, dan referensi.
2. Memberikan opsi lampiran gambar atau ekstraksi diagram dari kode proyek.
3. Menyusun dan memvalidasi `paper.json` dengan standar EYD V dan pemiringan istilah asing.
4. Menjalankan `jutif_build.py` untuk mengompilasi naskah Word `.docx` final.
5. Menjalankan 8-Point Comprehensive Regression Verification setiap kali user meminta perubahan.

---

## 📋 8-Point Comprehensive Regression Protocol

Setiap kali naskah direvisi, skill mewajibkan verifikasi 8 poin menyeluruh:

1. **Audit EYD V**: Periksa seluruh paragraf dari Judul hingga Kesimpulan (*autentikasi*, *analisis*, *metode*, *kualitas*, *standardisasi*, *respons*, *risiko*, *praktik*, *di mana*, en-dash `–`).
2. **Audit Italic Istilah Asing**: Pastikan seluruh istilah asing dimiringkan di badan teks, header kolom tabel, maupun sel data tabel.
3. **Audit Geometri Tabel**: Pastikan `col_widths` proporsional dan padding sel (`cell_mar=80`, spasi `1.15`, `before/after=2`) rapi tanpa terpotong garis.
4. **Audit Render Rumus OMML**: Pastikan seluruh formula matematika ter-render sebagai `<m:oMath>` native Word, bukan kode LaTeX mentah.
5. **Audit Gambar & Resolusi**: Pastikan gambar memiliki resolusi $\ge 300\text{ DPI}$, bersumber dari data riil, dan caption terletak di bawah gambar.
6. **Audit Zero Dummy Data**: Tidak ada institusi/perusahaan/data fiktif. Header submit menggunakan format penanda submit resmi (`Vol. x, No. x, Page. 1-xx`).
7. **Audit Jumlah Kata**: Target teks tubuh utama (Pendahuluan s.d. Kesimpulan) $\ge 4.000$ kata.
8. **Audit Sitasi & Referensi IEEE**: Nomor sitasi urut naik `[1]`, $\ge 25$ referensi (riset) / $\ge 40$ (review), $\ge 80\%$ jurnal/konferensi $\le 5$ tahun terakhir.

---

## 📄 Lisensi

Proyek ini dilisensikan di bawah lisensi **MIT License** — lihat file [LICENSE](LICENSE) untuk detail lengkap.
