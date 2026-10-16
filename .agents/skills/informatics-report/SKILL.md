---
name: "informatics-report"
description: "Generator terpadu naskah ilmiah dan laporan akademik resmi Jurusan Informatika, Fakultas Teknik, Universitas Jenderal Soedirman. Mendukung 2 format: (1) Jurnal Ilmiah JUTIF (2 kolom, SINTA, sitasi IEEE [1], CC-BY) dan (2) Laporan Akademik Resmi (KP, Skripsi/TA, Laporan Praktikum modular, Proposal, Tugas Besar; margin 4-4-3-3, judul piramida terbalik, Romawi/Arab di header kanan atas bebas duplikasi, sitasi APA). Wajib memulai interaksi dengan pertanyaan awal penentuan format dokumen (Node 0), lalu mengalir ke pertanyaan lanjutan sesuai cabang node yang dipilih."
---

# Informatics Document & Journal Report Builder (Unsoed)

Sistem terpadu generator dokumen ilmiah dan laporan akademik berstandar resmi di lingkungan **Jurusan Informatika, Fakultas Teknik, Universitas Jenderal Soedirman**. Menggabungkan dua standar format publikasi utama dalam satu ekosistem yang bersih, modular, dan otomatis:

1. **Format Naskah Jurnal Ilmiah (JUTIF Unsoed, SINTA Terakreditasi)**:
   - Tata letak **dua kolom (*two columns*)**, margin simetris 2.5 cm.
   - Running title header, metadata submit resmi (*Author Submission Draft*), lisensi Creative Commons (CC-BY).
   - Tabel tiga garis formal standar IEEE, gambar resolusi tinggi ($\ge 300\text{ DPI}$), persamaan matematika native Office Math (OMML `<m:oMath>`), sitasi berurutan gaya **IEEE Style** (`[1]`, `[2]`), serta *Submission Check-List*.

2. **Format Laporan Akademik Resmi (Buku Pedoman Jurusan Informatika Unsoed)**:
   - Tata letak **satu kolom (*single column*)**, kertas A4 dengan **margin 4-4-3-3** (Kiri 4 cm, Atas 4 cm, Kanan 3 cm, Bawah 3 cm).
   - **Judul Sampul Piramida Terbalik (Segitiga ke Bawah)**: Times New Roman 12 pt Bold Center, istilah asing dicetak miring (*Bold Italic*), langsung di batas margin atas tanpa baris kosong di atasnya.
   - Logo resmi Unsoed di tengah ($5.5\text{ cm} \times 5.5\text{ cm}$).
   - **Penomoran Halaman Bebas Duplikasi (Header Kanan Atas)**: Bagian awal angka Romawi kecil (`i, ii, iii...`), bagian pokok angka Arab (`1, 2, 3...`), footer dikosongkan mutlak (`is_linked_to_previous = False`).
   - Ukuran font heading terstandarisasi (**Times New Roman 12 pt Bold** untuk seluruh Heading 1, 2, dan 3; *no oversized heading*).
   - Tabel tiga garis formal akademik (header `#F1F5F9`, `w:cantSplit`, `w:tblHeader`), persamaan matematika native OMML, dan sitasi daftar pustaka standar **APA Style** (*hanging indent* 1.27 cm, terurut A–Z).

---

## 🌳 POHON KEPUTUSAN INTERAKTIF & PROTOKOL INTAKE BERTAHAP (DECISION TREE)

Sebelum menyusun naskah apapun, asisten **WAJIB MEMULAI INTERAKSI DENGAN MENGAJUKAN PERTANYAAN AWAL (NODE 0)** untuk mengunci format dokumen yang diinginkan pengguna, kemudian **MENGAJUKAN PERTANYAAN LANJUTAN SECARA SPESIFIK SESUAI CABANG NODE YANG DIPILIH**:

```
                       [ NODE 0: SELEKSI FORMAT DOKUMEN ]
                                       |
             +-------------------------+-------------------------+
             |                                                   |
      [ CABANG NODE A ]                                   [ CABANG NODE B ]
   Format Jurnal JUTIF (SINTA)                     Format Laporan Akademik (Unsoed)
             |                                                   |
   - A.1: Judul & Running Title                        - B.1: Model Dokumen (Formal / Lab)
   - A.2: Penulis, Afiliasi, Email                     - B.2: Gaya Sampul (Piramida / Lab Box)
   - A.3: Metadata Submit & Bahasa                     - B.3: Checklist Halaman Pelengkap
   - A.4: Abstrak Dwibahasa & Keywords                 - B.4: Struktur Bab Pokok (BAB I-V)
   - A.5: Penanganan Gambar / Tabel / Rumus            - B.5: Penanganan Visual / Tabel / Rumus
   - A.6: Referensi Ilmiah (IEEE Style)                - B.6: Daftar Pustaka (APA Style)
```

---

### 📍 NODE 0: PERTANYAAN AWAL (GERBANG UTAMA - SELEKSI FORMAT)

Asisten **wajib mengajukan pertanyaan seleksi format ini di awal** kepada pengguna:

> **Pertanyaan Seleksi Format**:
> "Format dokumen apa yang ingin Anda buat?"
>
> - **[Pilihan A] Format Naskah Jurnal Ilmiah (JUTIF Unsoed, SINTA)**
>   *Untuk publikasi artikel jurnal ilmiah 2 kolom, sitasi IEEE `[1]`, lisensi CC-BY, tabel IEEE, dan metadata terbitan jurnal.*
>
> - **[Pilihan B] Format Laporan Akademik Resmi (Buku Pedoman Informatika Unsoed)**
>   *Untuk Laporan Kerja Praktik (KP), Tugas Akhir / Skripsi, Proposal Penelitian, Laporan Proyek, Tugas Besar, atau Laporan Praktikum Hands-on (1 kolom, margin 4-4-3-3, cover piramida terbalik, penomoran Romawi/Arab header kanan atas, sitasi APA).*

---

### 🔵 CABANG NODE A: PROTOKOL PERTANYAAN LANJUTAN NASKAH JURNAL JUTIF

Jika pengguna memilih **[Pilihan A] Format Jurnal JUTIF**, ajukan pertanyaan lanjutan terstruktur berikut:

#### Node A.1: Identitas & Judul Naskah
- **Judul Naskah**:
  - Judul dalam Bahasa Indonesia (maksimal 20 kata, informatif, istilah asing dicetak miring).
  - Judul dalam Bahasa Inggris.
- **Running Title (Judul Singkat Header)**:
  - Judul pendek maksimal 5 kata untuk diletakkan pada header genap/ganjil.
- **Data Seluruh Penulis**:
  - Nama lengkap **TANPA gelar akademis** (dilarang mencantumkan S.Kom., M.Kom., Ph.D., dll.).
  - Afiliasi institusi (Program Studi/Jurusan, Fakultas, Universitas, Negara).
  - Alamat email aktif & tanda penulis korespondensi (*corresponding author*).

#### Node A.2: Status Publikasi & Metadata Submit
- Apakah naskah ini merupakan **Draft Submit Awal (*Author Submission Draft*)** atau **Naskah Diterima (*Accepted/Camera Ready*)**?
  - *Catatan Mutlak*: Jika submit awal, metadata menggunakan format baku: `Vol. x, No. x, [Tahun], Page. 1-xx`, DOI: `10.52436/1.jutif.x.x.xxx`, dan `Received: [Tanggal Submit]`.

#### Node A.3: Abstrak Dwibahasa & Kata Kunci
- **Abstrak Bahasa Inggris (*Abstract*)**: 150–200 kata, satu paragraf utuh, mencakup latar belakang ringkas, tujuan, metodologi, hasil utama, dan simpulan. **Dilarang memuat sitasi pustaka**.
- **Kata Kunci (*Keywords*)**: 3–5 istilah penting berurutan alfabetis, dipisahkan koma.
- **Abstrak Bahasa Indonesia**: Terjemahan formal dan presisi dari abstrak bahasa Inggris.
- **Kata Kunci (Bahasa Indonesia)**: 3–5 kata kunci baku.

#### Node A.4: Struktur Isi Naskah (Tata Letak 2 Kolom)
Konfirmasikan detail isi untuk setiap bagian standar IMRaD JUTIF:
1. **1. PENDAHULUAN (*Introduction*)**: Latar belakang, urgensi, studi literatur (*state of the art*), *research gap*, dan tujuan spesifik penelitian.
2. **2. METODE PENELITIAN (*Research Method*)**: Alur penelitian, rancangan sistem/eksperimen, dataset, metrik evaluasi.
3. **3. HASIL DAN PEMBAHASAN (*Results and Discussion*)**: Penyajian data hasil pengukuran, grafik/tabel evaluasi, interpretasi ilmiah, dan komparasi dengan penelitian terdahulu.
4. **4. KESIMPULAN (*Conclusion*)**: Menjawab tujuan penelitian secara kuantitatif/kualitatif, kontribusi, serta limitasi/saran pengembangan.
5. **UCAPAN TERIMA KASIH (*Acknowledgment*)** *(opsional)*: Lembaga pemberi hibah, instansi mitra, atau pihak pendukung.

#### Node A.5: Penanganan Gambar, Tabel, & Rumus Matematika
- **Gambar & Diagram**:
  - *Pilihan A (Lampirkan Sendiri)*: User menyediakan file gambar (PNG/JPG, $\ge 300\text{ DPI}$).
  - *Pilihan B (Ekstraksi dari Proyek)*: Asisten men-generate/mengekstrak arsitektur sistem, flowchart, atau ERD dari kode proyek riil.
  - Caption gambar diletakkan di **bawah gambar** (`Gambar 1. Judul Gambar`).
- **Tabel Standar Tiga Garis IEEE**:
  - Tiga garis horizontal (atas 1/2 pt, bawah header 1/2 pt, bawah tabel 1/2 pt), tanpa garis vertikal. Judul di **atas tabel** (`Tabel 1. Judul Tabel`).
  - Definisi lebar kolom eksplisit (`col_widths`) pas batas teks (9070 dxa), padding sel vertikal 80 dxa, tidak ada huruf kapital sembarangan (*No ALL-CAPS*).
- **Persamaan Matematika (Native OMML)**:
  - Sintaks LaTeX dikonversi menjadi objek matematika Word asli (`<m:oMath>`) dengan penomoran rata kanan `(1)`.

#### Node A.6: Referensi Ilmiah Standar IEEE Style
- Minimal 10–15 referensi primer (minimal 80% artikel jurnal ilmiah bereputasi 5 tahun terakhir).
- Sitasi berurutan sesuai kemunculan dalam teks menggunakan angka dalam kurung siku: `[1]`, `[2]`, `[3]–[5]`.
- Wajib menyertakan DOI yang valid dan dapat ditelusuri. **Dilarang keras mengarang referensi fiktif**.
- **Kondisi Data Minim**: Jika pengguna belum memiliki daftar referensi atau hanya memberikan judul/topik, **asisten WAJIB mengaktifkan skill `academic-research`** untuk menelusuri artikel jurnal ilmiah riil ($\le 5$ tahun terakhir), menyajikan Tabel Verifikasi Literatur kepada pengguna, dan menunggu persetujuan pengguna sebelum melakukan sitasi.

---

### 🟢 CABANG NODE B: PROTOKOL PERTANYAAN LANJUTAN LAPORAN AKADEMIK RESMI

Jika pengguna memilih **[Pilihan B] Format Laporan Akademik Resmi**, ajukan pertanyaan lanjutan terstruktur berikut:

#### Node B.1: Model & Karakteristik Laporan
- **Tipe B.1.1: Laporan Formal / Komprehensif**:
  - Peruntukan: Laporan Kerja Praktik (KP), Skripsi / Tugas Akhir, Laporan Proyek Akhir, Proposal Penelitian, Tugas Besar Komprehensif.
  - Karakteristik: Memiliki halaman sampul penuh, halaman pelengkap awal (pengesahan, pernyataan, kata pengantar, daftar isi/tabel/gambar), dan bab formal (BAB I s.d. BAB V).
- **Tipe B.1.2: Laporan Praktikum / Panduan Hands-on Modular / Langkah Teknis**:
  - Peruntukan: Laporan mingguan praktikum, modul hands-on, tutorial instalasi tools teknis, pengerjaan lab mandiri.
  - Karakteristik: Mengalir cepat dan modular (*Tujuan, Alat & Bahan, Langkah-Langkah Pengerjaan dengan CLI & tangkapan layar, Pengujian, Kesimpulan*).

#### Node B.2: Desain Sampul & Identitas Dokumen
- **Gaya Sampul Penuh (*Full Cover Page*)**:
  - Judul naskah membentuk **piramida terbalik (segitiga ke bawah)**: Times New Roman 12 pt Bold Center, istilah asing miring (*Bold Italic*), baris 1 paling panjang $>$ baris 2 lebih pendek $>$ baris 3 semakin pendek. Tanpa baris kosong di batas margin atas 4 cm.
  - Logo resmi Unsoed transparan di tengah ($5.5\text{ cm} \times 5.5\text{ cm}$).
  - Identitas penyusun ("Oleh:\nNama Lengkap\nNIM").
  - Identitas institusi di bagian bawah (*KEMENTERIAN PENDIDIKAN TINGGI, SAINS, DAN TEKNOLOGI / UNIVERSITAS JENDERAL SOEDIRMAN / FAKULTAS TEKNIK / JURUSAN INFORMATIKA / PURBALINGGA / [TAHUN]*).
- **Gaya Header Identitas Praktikum (*Lab Header Box*)**:
  - Digunakan untuk Tipe B.1.2: Kotak identitas formal di bagian atas halaman 1 (Mata Kuliah, Modul/Praktikum, Nama, NIM, Kelas, Dosen/Asisten) sehingga langsung mengalir ke materi tanpa membuang halaman cover.

#### Node B.3: Seleksi Halaman Pelengkap Awal (Checklist Checklist Ya/Tidak)
*Tanyakan kepada user halaman pelengkap mana saja yang diperlukan*:
- [ ] **Halaman Judul Bagian Dalam** (Ya/Tidak)
- [ ] **Halaman Pernyataan Keaslian** (Ya/Tidak)
- [ ] **Halaman Pengesahan / Persetujuan** (Ya/Tidak)
  - *Jika Ya, minta data*: Nama Pembimbing 1, Pembimbing 2 / Pembimbing Lapangan, NIP, serta Penguji / Ketua Jurusan.
- [ ] **Kata Pengantar** (Ya/Tidak)
- [ ] **Abstrak & Abstract (Dwibahasa)** (Ya/Tidak)
- [ ] **Daftar Isi, Daftar Tabel, Daftar Gambar, Daftar Lampiran** (Secara otomatis di-generate dan divalidasi nomor halamannya).

#### Node B.4: Struktur Bab Pokok (Tata Letak 1 Kolom Margin 4-4-3-3)
1. **BAB I PENDAHULUAN**: Latar Belakang Masalah, Perumusan Masalah, Batasan Masalah, Tujuan, Manfaat.
2. **BAB II LANDASAN TEORI / TINJAUAN PUSTAKA**: Landasan konseptual, kajian pustaka, penelitian terdahulu.
3. **BAB III METODOLOGI PENELITIAN / PELAKSANAAN KERJA PRAKTIK**: Gambaran umum instansi/sistem, metodologi pengembangan, tahapan perancangan, arsitektur.
4. **BAB IV HASIL DAN PEMBAHASAN / IMPLEMENTASI DAN PENGUJIAN**: Implementasi kode/modul, skenario pengujian, tabel hasil uji, analisis performa/kebergunaan.
5. **BAB V KESIMPULAN DAN SARAN**: Kesimpulan objektif dan rekomendasi perbaikan di masa depan.
6. **DAFTAR PUSTAKA**: Standar APA Style.
7. **LAMPIRAN** *(opsional)*: Kode sumber, kuesioner, transkrip wawancara, surat keterangan.

#### Node B.5: Visual, Diagram, Tabel Tiga Garis Akademik, & Rumus
- **Penomoran Halaman Bebas Duplikasi**:
  - Halaman sampul tanpa nomor halaman.
  - Bagian awal: Angka Romawi kecil (`i, ii, iii...`) di sudut kanan atas header. Footer dikosongkan mutlak.
  - Bagian pokok: Angka Arab (`1, 2, 3...`) di sudut kanan atas header. Halaman pertama bab kosong di header. Footer dikosongkan mutlak (`is_linked_to_previous = False`).
- **Tabel Formal Akademik Tiga Garis**:
  - Header abu-abu `#F1F5F9`, teks bold rata tengah, berulang di setiap halaman baru (`w:tblHeader`), baris tidak terbelah (`w:cantSplit`), lebar tabel pas batas margin (7.937 twips / ~14 cm). Judul di atas: `Tabel 1. Judul Tabel`.
- **Gambar & Diagram**:
  - Resolusi $\ge 300\text{ DPI}$, rata tengah, judul di bawah: `Gambar 1. Judul Gambar`.
- **Persamaan Matematika Native OMML**:
  - Render native Word (`<m:oMath>`) dengan penomoran rata kanan `(1)`.

#### Node B.6: Daftar Pustaka Standar APA Style
- Terurut alfabetis (A–Z), spasi tunggal (1.0), *space after* 6 pt, dan *hanging indent* 1.27 cm (720 dxa). Format: `Author, A. A. (Tahun). Judul artikel/buku. *Nama Jurnal/Penerbit*, Volume(Nomor), Halaman. https://doi.org/...`
- **Kondisi Data Minim**: Jika pengguna belum memiliki daftar referensi atau hanya memberikan judul/topik, **asisten WAJIB mengaktifkan skill `academic-research`** untuk menelusuri artikel jurnal ilmiah riil ($\le 5$ tahun terakhir), menyajikan Tabel Verifikasi Literatur kepada pengguna, dan menunggu persetujuan pengguna sebelum melakukan sitasi.

---

## 0. ATURAN EMAS & PRINSIP INTEGRITAS MUTLAK (Zero Dummy Data, Anti-Halusinasi, EYD V)

1. **Zero Dummy Data (Dilarang Mengarang Data Apapun)**:
   - Nama penyusun/penulis, NIM, dosen pembimbing, penguji, instansi mitra, data pengujian, metrik numerik, kutipan, dan daftar pustaka **HANYA boleh bersumber dari informasi langsung pengguna atau kode/data riil di repositori**.
   - Dilarang keras mengarang entitas perusahaan/instansi mitra fiktif (seperti PT PLN, Pertamina, dsb.) jika user tidak menyatakannya secara tertulis. Gunakan penamaan generik/netral jika sistem bersifat independen.
   - Dilarang mengarang NIP, nomor surat, atau tanggal persetujuan. Jika belum tersedia, gunakan placeholder formal titik-titik (`........................ 2026`).

2. **Zero Dummy Gambar & Diagram (Interaktif Wajib 2 Pilihan)**:
   - Dilarang memasukkan gambar placeholder atau gambar buram. Asisten wajib memberikan 2 pilihan eksplisit:
     - **PILIHAN A (Lampirkan Sendiri)**: User melampirkan file gambar/diagram ($\ge 300\text{ DPI}$).
     - **PILIHAN B (Dicarikan / Diekstrak dari Proyek)**: Asisten mengekstrak struktur database, kode sumber, atau data pengujian riil di proyek dan me-render diagram berkualitas tinggi (PNG 300–600 DPI).

3. **Kepatuhan Mutlak EYD Edisi V**:
   - Wajib menggunakan kosakata bahasa Indonesia baku:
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
     - `di bawah ini` (BUKAN *dibawah ini*)
     - `di kemudian hari` (BUKAN *dikemudian hari*)
     - `terdiri atas` (BUKAN *terdiri dari*)
     - `berdasarkan` (BUKAN *berdasarkan pada*)
   - Gunakan tanda pisah *en-dash* (`–`) untuk rentang angka/halaman (contoh: `10–20%`, `hlm. 12–18`).

4. **Pemiringan (*Italic*) Istilah Asing Menyeluruh Tanpa Pengecualian**:
   - Seluruh istilah bahasa Inggris/asing wajib dicetak miring (`*...*`):
     - Pada judul cover (dicetak *Bold Italic*).
     - Pada seluruh paragraf tubuh teks.
     - Pada **kepala kolom tabel (*table headers*)**.
     - Pada **setiap sel data tabel (*table cells*)**.
     - Pada keterangan gambar dan catatan tabel.

5. **Standarisasi Huruf Kapital Tabel (No Arbitrary ALL-CAPS)**:
   - Sel tabel dilarang ditulis menggunakan huruf kapital seluruhnya. Gunakan format kalimat normal atau *title case*.

---

## 1. PROTOKOL REGRESI HOLISTIK 8-POIN (WAJIB SETIAP KALI REVISI)

> [!IMPORTANT]
> Jika pengguna meminta revisi pada satu elemen (misal: "ubah tabel 2", "judul segitiga kebawah belum rapi", atau "kata asing di bab 3 belum miring"), **DILARANG HANYA MENGUBAH ELEMEN TERSEBUT SECARA TERISOLASI**.
> Jalankan verifikasi menyeluruh 8-poin pada seluruh dokumen sebelum menyerahkan file akhir:

1. **[ ] Audit Format Sampul / Header Dokumen**:
   - Format Akademik: Judul di batas margin atas tanpa baris kosong, piramida terbalik (baris 1 > baris 2 > baris 3), TNR 12 pt bold, istilah asing bold italic, logo Unsoed 5.5 cm.
   - Format JUTIF: Judul naskah maks 20 kata, running title header maks 5 kata, penulis tanpa gelar, kotak CC-BY dan metadata submit presisi.
2. **[ ] Audit Penomoran Halaman Bebas Duplikasi**:
   - Format Akademik: Sampul tanpa nomor; bagian awal Romawi kecil (`i, ii...`) di header kanan atas; bab pokok Arab (`1, 2...`) di header kanan atas; footer kosong mutlak (tidak ada nomor ganda di bawah).
   - Format JUTIF: Halaman dimulai dari 1 kontinu di footer kotak bergaris khas JUTIF.
3. **[ ] Audit Ukuran Font Heading (TNR 12 pt Bold)**:
   - Heading 1, 2, dan 3 berukuran tepat 12 pt Bold (tidak membesar berlebihan).
4. **[ ] Audit Kepatuhan EYD V**:
   - Bebas dari kata non-baku (*otentikasi*, *analisa*, *metoda*, *kwalitas*, *standarisasi*, *respon*, *resiko*, *praktek*, *dimana*, dll.).
5. **[ ] Audit Konsistensi Pemiringan Istilah Asing**:
   - Seluruh istilah bahasa Inggris pada teks narasi, header tabel, dan sel isi tabel dicetak miring.
6. **[ ] Audit Geometri & Padding Tabel Tiga Garis**:
   - Tiga garis horizontal tanpa garis vertikal, padding vertikal 80 dxa, `w:cantSplit`, `w:tblHeader`, dan lebar kolom pas margin.
7. **[ ] Audit Gambar & Resolusi Visual**:
   - Resolusi $\ge 300\text{ DPI}$, posisi center, caption presisi (di bawah gambar untuk format standar, di atas untuk tabel).
8. **[ ] Audit Render Rumus Matematika & Daftar Pustaka**:
   - Rumus matematika ter-render sebagai Office Math native (`<m:oMath>`).
   - Format Akademik: Sitasi dan daftar pustaka standar APA Style (hanging indent 1.27 cm, terurut A–Z).
   - Format JUTIF: Sitasi dan daftar pustaka standar IEEE Style (`[1]`, `[2]`, nomor urut kemunculan).

---

## 2. CARA PENGGUNAAN GENERATOR CLI `build.py`

Sistem menyediakan antarmuka baris perintah (CLI) terpadu di root workspace:

```bash
# Otomatis mendeteksi format dari isi file JSON atau Markdown
python build.py input.json [output.docx]

# Membangun Naskah Jurnal JUTIF secara eksplisit
python build.py jutif examples/jutif_paper.example.json Naskah_JUTIF_Final.docx

# Membangun Laporan Akademik Resmi (Format Formal Buku Pedoman)
python build.py academic examples/academic_formal_report.example.json Laporan_KP_Final.docx

# Membangun Laporan Praktikum / Lab Modular
python build.py academic examples/academic_lab_report.example.json Laporan_Praktikum.docx

# Membangun Laporan dari Naskah Markdown (.md)
python build.py academic naskah_laporan.md Laporan_Hasil.docx
```

Struktur berkas repositori:
```text
Informatics-Journal-Report/
├── .agents/skills/informatics-report/SKILL.md  # Panduan master skill ini
├── assets/unsoed_logo.png                      # Logo resmi Unsoed resolusi tinggi
├── references/                                 # Pedoman resmi PDF & contoh naskah riil
├── examples/                                   # File contoh konfigurasi JSON
│   ├── academic_formal_report.example.json
│   ├── academic_lab_report.example.json
│   └── jutif_paper.example.json
├── generators/                                 # Mesin pembuat dokumen python-docx & OMML
│   ├── __init__.py
│   ├── academic_builder.py
│   └── jutif_builder.py
├── build.py                                    # CLI generator terpadu
├── requirements.txt                            # Dependensi pustaka Python
├── LICENSE
└── README.md
```
