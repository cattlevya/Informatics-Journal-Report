# Informatics Document & Journal Report System

Sistem otomasi pembuatan dokumen dan AI Agent Skill untuk menyusun naskah ilmiah serta laporan akademik resmi di lingkungan Jurusan Informatika, Fakultas Teknik, Universitas Jenderal Soedirman.

Sistem ini mendukung 2 standar format dokumen utama dalam satu generator terpadu:
1. Format Naskah Jurnal Ilmiah (JUTIF Unsoed, Terakreditasi SINTA)
2. Format Laporan Akademik Resmi (Buku Pedoman Jurusan Informatika Unsoed)

---

## Format Dokumen yang Didukung

### 1. Format Laporan Akademik Resmi (Pedoman Informatika Unsoed)

Digunakan untuk:
- Laporan Kerja Praktik (KP)
- Laporan Skripsi / Tugas Akhir (TA)
- Usulan / Proposal Penelitian
- Laporan Proyek / Magang Industri
- Laporan Tugas Besar Mata Kuliah
- Laporan Praktikum / Panduan Teknis Modular

Spesifikasi Teknis Format:
- Kertas dan Margin: Kertas A4 dengan margin 4-4-3-3 (Kiri 4 cm, Atas 4 cm, Kanan 3 cm, Bawah 3 cm).
- Judul Sampul (Cover):
  - Membentuk piramida terbalik (panjang baris mengecil ke bawah: baris 1 paling panjang, baris 2 lebih pendek, baris 3 semakin pendek).
  - Huruf kapital penuh (ALL-CAPS), Times New Roman 12 pt, tebal (bold), rata tengah (center).
  - Istilah asing/Inggris pada judul wajib dicetak miring tebal (bold italic).
  - Terletak tepat di batas margin atas tanpa baris kosong di atasnya.
- Logo Institusi: Logo resmi Unsoed transparan di tengah halaman sampul dengan ukuran 5.0 cm x 5.0 cm.
- Identitas Institusi Sampul: Bagian bawah memuat Kementerian Pendidikan Tinggi, Sains, dan Teknologi, Universitas Jenderal Soedirman, Fakultas Teknik, Jurusan Informatika, Purbalingga, serta tahun penyusunan.
- Penomoran Halaman:
  - Halaman sampul tidak menampilkan nomor halaman.
  - Bagian awal (halaman pengesahan, pernyataan keaslian, kata pengantar, abstrak, daftar isi/tabel/gambar): menggunakan angka Romawi kecil (`i`, `ii`, `iii`, ...) di **tengah bawah (footer center)**.
  - Bagian pokok (BAB I hingga BAB V) dan daftar pustaka: menggunakan angka Arab (`1`, `2`, `3`, ...) dimulai dari `1` pada BAB I di **tengah bawah (footer center)**. Halaman pertama setiap bab menyembunyikan nomor halaman (`different_first_page_header_footer = True`).
  - Seluruh header dikosongkan mutlak (`is_linked_to_previous = False`) untuk mencegah nomor halaman ganda.
- Tipografi & Native Word Styles:
  - Memakai style bawaan Word (`Heading 1`, `Heading 2`, `Heading 3`, `Caption`, `TOC 1-3`, `Table of Figures`) dengan Times New Roman hitam yang seragam.
  - Daftar Isi (`TOC \o "1-3" \h \z \u`), Daftar Tabel (`TOC \h \z \c "Tabel"`), Daftar Gambar (`TOC \h \z \c "Gambar"`), dan Daftar Lampiran (`TOC \h \z \c "Lampiran"`) ter-link otomatis ke heading, caption ber-field `SEQ`, dan rujukan teks (`REF`), serta otomatis diperbarui via Word COM saat build.
- Format Tabel:
  - Tabel tiga garis formal akademik (garis batas atas, garis bawah header, dan garis penutup bawah tabel; tanpa garis vertikal).
  - Header tabel berlatar abu-abu muda (`#F1F5F9`), teks tebal rata tengah, dan berulang di setiap halaman baru (`w:tblHeader`).
  - Baris tabel tidak terpotong di jeda halaman (`w:cantSplit`). Lebar tabel terkalibrasi pas batas margin cetak (14 cm / 7.937 twips).
  - Judul tabel diletakkan di atas tabel.
- Format Gambar:
  - Gambar beresolusi tinggi minimal 300 DPI, diletakkan rata tengah.
  - Judul gambar diletakkan di bawah gambar.
- Persamaan Matematika:
  - Dikonversi dari sintaks LaTeX menjadi objek Microsoft Office Math native (`<m:oMath>`) yang dapat diedit langsung di Word, dengan penomoran rumus rata kanan.
- Sitasi dan Daftar Pustaka:
  - Mengikuti standar APA Style (Author-Date).
  - Terurut alfabetis A–Z, spasi tunggal (1.0), spasi setelah paragraf 6 pt, dan hanging indent 1.27 cm (0.5 inci).

---

### 2. Format Naskah Jurnal Ilmiah (JUTIF Unsoed)

Digunakan untuk:
- Naskah artikel jurnal ilmiah publikasi Jurnal Teknik Informatika (JUTIF, SINTA).

Spesifikasi Teknis Format:
- Tata Letak Halaman:
  - Naskah disusun dalam format dua kolom (two columns) dengan batas margin simetris 2.5 cm di seluruh sisi.
- Header dan Footer:
  - Running title maksimal 5 kata pada header halaman genap/ganjil.
  - Kotak metadata submit baku (Volume, Nomor, Tahun, DOI submission draft) pada halaman pertama.
  - Nomor halaman kontinu di bagian footer dalam kotak bergaris khas template resmi JUTIF.
- Judul dan Penulis:
  - Judul maksimal 20 kata (tersedia dalam bahasa Indonesia dan bahasa Inggris).
  - Nama penulis ditulis lengkap tanpa gelar akademis.
  - Afiliasi institusi lengkap dan alamat email korespondensi.
- Kotak Lisensi:
  - Memuat ketentuan lisensi Creative Commons Attribution (CC-BY).
- Abstrak Dwibahasa:
  - Abstrak bahasa Inggris dan bahasa Indonesia sepanjang 150–200 kata dalam satu paragraf utuh.
  - Tidak memuat sitasi pustaka.
  - Memuat 3–5 kata kunci terurut alfabetis.
- Struktur Naskah:
  - Mengikuti alur IMRaD: 1. Pendahuluan, 2. Metode Penelitian, 3. Hasil dan Pembahasan, 4. Kesimpulan, dan Ucapan Terima Kasih (opsional).
- Format Tabel dan Gambar:
  - Tabel tiga garis formal IEEE, lebar kolom pas batas teks (9070 dxa).
  - Gambar beresolusi tinggi minimal 300 DPI dengan label berbahasa Inggris.
- Persamaan Matematika:
  - Render native Office Math (`<m:oMath>`).
- Sitasi dan Referensi:
  - Mengikuti standar IEEE Style dengan nomor berurutan dalam kurung siku (`[1]`, `[2]`, `[3]–[5]`).
  - Minimal 10–15 referensi primer bereputasi dengan DOI yang valid.
- Halaman Akhir:
  - Dilengkapi Submission Check-List resmi JUTIF.

---

## Perbandingan Spesifikasi Kedua Format

| Komponen | Format Laporan Akademik | Format Jurnal JUTIF |
| :--- | :--- | :--- |
| Peruntukan | KP, Skripsi, TA, Proposal, Tugas Besar, Praktikum | Publikasi artikel ilmiah SINTA |
| Kolom | 1 kolom | 2 kolom |
| Margin Kertas | 4-4-3-3 (Kiri 4 cm, Atas 4 cm, Kanan 3 cm, Bawah 3 cm) | 2.5 cm di seluruh sisi |
| Desain Sampul | Piramida terbalik ALL-CAPS 12 pt bold italic, logo Unsoed 5.0 cm | Kotak judul artikel, lisensi CC-BY, metadata submit |
| Penomoran Halaman | Romawi kecil di tengah bawah (awal), Arab di tengah bawah & hide di halaman 1 tiap BAB | Nomor halaman artikel jurnal di footer bergaris |
| Halaman Pelengkap | Pengesahan, Pernyataan, Kata Pengantar, Daftar Isi/Tabel/Gambar | Tidak ada (langsung naskah jurnal) |
| Gaya Sitasi | APA Style (Author-Date, hanging indent 1.27 cm) | IEEE Style (`[1]`, `[2]`, nomor urut) |
| Persamaan Matematika | Native OMML Word (`<m:oMath>`) | Native OMML Word (`<m:oMath>`) |
| Garis Tabel | Tiga garis formal akademik tanpa garis vertikal | Tiga garis formal standar IEEE |

---

## Struktur Direktori

```text
Informatics-Journal-Report/
├── .agents/skills/
│   ├── informatics-report/
│   │   └── SKILL.md                  # Panduan skill agen dan protokol intake bertahap
│   └── academic-research/
│       └── SKILL.md                  # Protokol riset literatur faktual dan verifikasi pengguna
├── assets/
│   └── unsoed_logo.png               # Logo resmi Unsoed resolusi tinggi
├── references/
│   ├── Buku Pedoman Kerja Praktik Jurusan Informatika Unsoed.pdf
│   ├── Laporan KP 07-22-2026 #1.docx
│   └── general_report_guidelines.md
├── examples/
│   ├── academic_formal_report.example.json   # Contoh input JSON laporan komprehensif
│   ├── academic_lab_report.example.json      # Contoh input JSON laporan praktikum
│   └── jutif_paper.example.json              # Contoh input JSON naskah jurnal JUTIF
├── generators/
│   ├── __init__.py
│   ├── academic_builder.py           # Mesin builder laporan akademik Unsoed (Native Styles & Fields)
│   ├── jutif_builder.py              # Mesin builder naskah jurnal JUTIF
│   ├── word_postprocess.py           # Auto-update TOC/Caption/Page via Word COM
│   └── docx_qa.py                    # Validator OOXML, style, & field links
├── build.py                          # CLI generator terpadu
├── requirements.txt
├── LICENSE
└── README.md
```

---

## Alur Kerja AI Agent Skill

### 1. Skill Dokumen Utama (`informatics-report`)
Skill agen beroperasi menggunakan pohon keputusan interaktif (Interactive Intake Protocol):

1. Node 0 (Pertanyaan Awal):
   Menanyakan format naskah yang diinginkan pengguna:
   - Pilihan A: Format Jurnal Ilmiah (JUTIF Unsoed, SINTA).
   - Pilihan B: Format Laporan Akademik Resmi (Buku Pedoman Informatika Unsoed).

2. Cabang Node A (Format JUTIF):
   Mengumpulkan data judul ID/EN, running title (maksimal 5 kata), data penulis tanpa gelar, email korespondensi, status draft submit, abstrak dwibahasa, isi naskah 2 kolom, tabel/gambar IEEE, rumus matematika, dan daftar pustaka IEEE ber-DOI.

3. Cabang Node B (Format Akademik):
   Mengonfirmasi model laporan (formal komprehensif atau praktikum modular), gaya sampul piramida terbalik, seleksi halaman pelengkap (pengesahan, pernyataan, pengantar, daftar isi), struktur Bab I s.d. Bab V, tabel formal akademik, gambar, rumus matematika native OMML, dan daftar pustaka APA Style.

### 2. Skill Riset Ilmiah & Verifikasi Literatur (`academic-research`)
Diaktifkan ketika data pengguna minim atau pengguna hanya memberikan judul/topik:
- Pencarian Literatur Maksimal 5 Tahun Terakhir: Menelusuri artikel jurnal bereputasi (SINTA, Scopus, IEEE, ACM, Springer, Elsevier, DOAJ) dengan DOI valid yang dapat diverifikasi secara faktual.
- Gerbang Verifikasi Wajib Pengguna (User Verification Gate): Asisten menyajikan daftar kandidat paper dalam format Tabel Verifikasi Literatur (memuat judul, penulis, tahun, nama jurnal/konferensi, tautan DOI aktif, dan relevansi temuan).
- Konfirmasi Sebelum Sitasi: Asisten dilarang menulis atau menyitasi sebelum pengguna memeriksa tautan DOI dan memberikan persetujuan eksplisit.
- Sintesis Pasca-Persetujuan: Menyusun kajian teori (BAB II) atau state-of-the-art (Pendahuluan) berdasarkan temuan faktual paper yang disetujui tanpa rekayasa data.

---

## Prinsip Integritas Naskah

1. Zero Dummy Data: Seluruh data nama, NIM, instansi, hasil pengujian, metrik numerik, dan pustaka harus bersumber dari data riil pengguna atau repositori proyek. Dilarang mengarang entitas instansi fiktif.
2. Penanganan Visual Interaktif: Asisten selalu memberikan 2 pilihan untuk kebutuhan diagram/gambar:
   - Pilihan A: Pengguna melampirkan berkas gambar sendiri (resolusi minimal 300 DPI).
   - Pilihan B: Asisten mengekstrak atau menghasilkan diagram langsung dari kode sumber/basis data proyek.
3. Kepatuhan EYD Edisi V: Menggunakan kata baku bahasa Indonesia (*autentikasi*, *analisis*, *metode*, *kualitas*, *standardisasi*, *respons*, *risiko*, *praktik*, *di mana*, dll.).
4. Pemiringan Istilah Asing: Seluruh istilah bahasa Inggris/asing dicetak miring pada judul cover (*bold italic*), narasi, kepala kolom tabel, sel data tabel, dan keterangan gambar.
5. Huruf Kapital Tabel: Tidak menggunakan huruf kapital seluruhnya (ALL-CAPS) pada isi sel tabel.
6. Protokol Regresi 8-Poin: Setiap kali revisi dilakukan pada satu bagian, verifikasi ulang dilakukan menyeluruh dari halaman sampul hingga halaman akhir.

---

## Instalasi Dependensi

Pastikan Python 3.8 atau lebih baru telah terpasang:

```bash
pip install -r requirements.txt
```

Pustaka utama:
- `python-docx`: Manipulasi dokumen Word tingkat OOXML.
- `Pillow`: Pemrosesan citra resolusi tinggi (>= 300 DPI).
- `latex2mathml` dan `lxml`: Konversi rumus matematika LaTeX ke native OMML.

---

## Cara Penggunaan CLI (`build.py`)

Generator menyediakan perintah baris tunggal di root workspace:

```bash
# Deteksi otomatis format dari berkas input
python build.py examples/academic_formal_report.example.json Laporan_KP.docx
python build.py examples/jutif_paper.example.json Naskah_JUTIF.docx

# Menentukan format secara eksplisit
python build.py academic input.json Laporan_Akademik.docx
python build.py jutif input.json Naskah_JUTIF.docx

# Membangun laporan praktikum modular
python build.py academic examples/academic_lab_report.example.json Laporan_Praktikum.docx

# Membangun laporan dari naskah Markdown (.md)
python build.py naskah_laporan.md Laporan_Akhir.docx
```
