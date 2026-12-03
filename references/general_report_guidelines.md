# PANDUAN STANDAR FORMAT LAPORAN AKADEMIK UNSOED
**Jurusan Informatika — Fakultas Teknik, Universitas Jenderal Soedirman**

Pedoman ini mengkodifikasi standar tata letak, tipografi, dan struktur dokumen resmi yang berlaku umum (*general*) untuk seluruh karya akademik mahasiswa:
1. **Laporan Tugas Akhir / Skripsi**
2. **Laporan Kerja Praktik (KP) / Magang Industri**
3. **Laporan Proyek Rekayasa / Perancangan Sistem**
4. **Proposal Penelitian / Usulan Proyek**
5. **Laporan Tugas Besar Mata Kuliah**

---

## 1. Spesifikasi Geometri Kertas dan Margin
- **Ukuran Kertas**: A4 (210 mm × 297 mm / 11.906 dxa × 16.838 dxa).
- **Margin Standar 4-4-3-3 cm**:
  - Batas Kiri (*Left*): **4,0 cm** (2.268 dxa) — alokasi jilid/penjilidan.
  - Batas Atas (*Top*): **4,0 cm** (2.268 dxa).
  - Batas Kanan (*Right*): **3,0 cm** (1.701 dxa).
  - Batas Bawah (*Bottom*): **3,0 cm** (1.701 dxa).
  - Lebar area cetak teks aktif: **14,0 cm** (7.937 dxa).

---

## 2. Standar Tipografi dan Gaya Paragraf
- **Jenis Huruf**: **Times New Roman** untuk seluruh dokumen.
- **Ukuran Font Utama**:
  - Judul Sampul Depan: **12 pt Tebal (*Bold*)** berbentuk **Piramida Terbalik (Segitiga ke Bawah)**. Tepat di batas margin atas tanpa baris kosong di atasnya.
  - Judul Bab (Heading 1): **12 pt Tebal (*Bold*) Rata Tengah (*Center*)**, huruf kapital (*UPPERCASE*).
  - Judul Subbab (Heading 2): **12 pt Tebal (*Bold*) Rata Kiri**.
  - Judul Sub-subbab (Heading 3): **12 pt Tebal (*Bold*) Rata Kiri**.
  - Teks Tubuh (*Body*): **12 pt Normal Rata Kiri-Kanan (*Justify*)**.
  - Teks Tabel dan Keterangan: **10–11 pt**.
  - Catatan Kaki (*Footnote*) jika ada: **10 pt**.
- **Spasi Baris**:
  - Teks tubuh laporan: **1,5 spasi**.
  - Abstrak, kutipan panjang (> 4 baris), judul tabel/gambar, isi sel tabel, dan daftar pustaka: **1,0 spasi (tunggal)**.
- **Indentasi Paragraf**:
  - Alinea baru menjorok ke dalam **1,0–1,2 cm** (7 ketukan / 567 dxa).
  - Daftar pustaka menggunakan *hanging indent* **1,27 cm** (0,5 inci / 720 dxa).

---

## 3. Penomoran Halaman Tengah Bawah & Hide di Awal Bab
- **Sampul Depan (Cover)**: Tanpa nomor halaman (*Different First Page* & header/footer kosong mutlak).
- **Bagian Awal (Pelengkap)**:
  - Angka Romawi kecil (**i, ii, iii, iv, ...**) di **Tengah Bawah (*Footer Center*)**.
  - Header diputus (`is_linked_to_previous = False`) dan dikosongkan mutlak agar tidak muncul nomor halaman ganda di atas.
- **Bagian Pokok (BAB I sampai selesai) & Bagian Akhir**:
  - Angka Arab (**1, 2, 3, ...**) dimulai dari `1` di `BAB I`, diletakkan di **Tengah Bawah (*Footer Center*)**.
  - Halaman pertama setiap bab baru memiliki penomoran tersembunyi (*Different First Page Header/Footer* tanpa nomor di halaman pembuka bab).
  - Header tetap kosong di seluruh bab.
- **Lampiran**:
  - Di header kiri tertulis `Lampiran X.` dan nomor halaman tetap di **Tengah Bawah (*Footer Center*)**, dengan halaman pembuka lampiran disembunyikan (`Different First Page`).

## 3A. Style Bawaan Word & Tautan Otomatis
- **Heading 1 / Heading 2 / Heading 3**: Times New Roman 12 pt Bold hitam, digunakan di seluruh bab dan subbab agar terhubung ke Navigation Pane dan Daftar Isi (`TOC \o "1-3" \h \z \u`).
- **Caption**: Style `Caption` + field `SEQ` (`Gambar`, `Tabel`, `Lampiran`) + Bookmark (`_Ref_...`), terhubung ke Daftar Tabel (`TOC \h \z \c "Tabel"`), Daftar Gambar (`TOC \h \z \c "Gambar"`), Daftar Lampiran (`TOC \h \z \c "Lampiran"`), serta rujukan teks `REF`.
- **TOC 1-3 & Table of Figures**: Dikalibrasi dengan `right_indent` 1,27 cm (720 dxa) dan *dot-leader right tab stop* di 14,0 cm (7.937 dxa) agar judul panjang tidak menabrak nomor halaman.

---

## 4. Format Tabel Tiga Garis Akademik
- Tidak menggunakan garis vertikal (*no vertical borders*).
- Tiga garis horizontal utama: garis atas tabel (1/2–1 pt), garis bawah kepala tabel (1/2–1 pt), dan garis penutup dasar tabel (1/2–1 pt).
- Judul tabel di **atas tabel** rata kiri/tengah: `Tabel 1. Judul Tabel`.
- Properti wajib XML:
  - `<w:tblHeader/>`: Kepala tabel berulang di setiap halaman baru jika tabel memanjang.
  - `<w:cantSplit/>`: Baris tabel tidak terbelah di jeda halaman.
  - Zebra striping: Baris genap `#FFFFFF`, baris ganjil aksen halus `#F8FAFC`.

---

## 5. Gambar dan Ilustrasi
- Gambar beresolusi tinggi ($\ge 300\text{ DPI}$), diletakkan di tengah (*center*).
- Judul gambar diletakkan di **bawah gambar**: `Gambar 1. Judul Gambar`.
- Diagram alir (*flowchart*), diagram arsitektur, dan permodelan UML (*Use Case*, *Class*, *ERD*, *Sequence*) dapat dirender otomatis dari blok kode Mermaid.

---

## 6. Persamaan Matematika Native (OMML)
- Rumus matematika dari sintaks LaTeX dikonversi menjadi objek matematika Word asli (`<m:oMath>`).
- Nomor persamaan berada di margin kanan dalam tanda kurung: `(1)`.

---

## 7. Rujukan dan Daftar Pustaka
- Menggunakan standar **APA Style (7th Edition)**.
- Disusun berurutan secara alfabetis (A–Z), spasi tunggal, *space after* 6 pt, dan *hanging indent* 1,27 cm.

---

## 8. Ragam Struktur Sistematika Berdasarkan Jenis Laporan

### A. Laporan Tugas Akhir / Skripsi
1. Bagian Awal: Halaman Judul, Pernyataan Keaslian, Lembar Pengesahan (Pembimbing I, Pembimbing II, Penguji, Ketua Jurusan), Kata Pengantar, Abstrak (Bahasa Indonesia & English), Daftar Isi, Daftar Tabel, Daftar Gambar, Daftar Lampiran.
2. BAB I PENDAHULUAN (Latar Belakang, Rumusan Masalah, Batasan Masalah, Tujuan Penelitian, Manfaat Penelitian).
3. BAB II LANDASAN TEORI / TINJAUAN PUSTAKA.
4. BAB III METODOLOGI PENELITIAN / PERANCANGAN SISTEM.
5. BAB IV HASIL DAN PEMBAHASAN.
6. BAB V PENUTUP (Kesimpulan dan Saran).
7. DAFTAR PUSTAKA & LAMPIRAN.

### B. Laporan Kerja Praktik (KP)
1. Bagian Awal: Cover, Pernyataan Keaslian, Pengesahan (Dosen Pembimbing, Pembimbing Lapangan, Ketua Jurusan), Kata Pengantar, Abstrak, Daftar Isi, Daftar Gambar, Daftar Tabel.
2. BAB I PENDAHULUAN (Latar Belakang, Rumusan, Batasan, Tujuan, Manfaat, Tempat & Waktu).
3. BAB II TINJAUAN PUSTAKA.
4. BAB III GAMBARAN UMUM INSTANSI & PELAKSANAAN KERJA PRAKTIK.
5. BAB IV PEMBAHASAN / HASIL KERJA PRAKTIK.
6. BAB V PENUTUP (Kesimpulan dan Saran).
7. DAFTAR PUSTAKA & LAMPIRAN.

### C. Laporan Proyek / Tugas Besar Rekayasa
1. Bagian Awal: Cover, Pengesahan Dosen Pengampu, Kata Pengantar, Daftar Isi, Ringkasan Eksekutif.
2. BAB I PENDAHULUAN (Deskripsi Masalah, Ruang Lingkup, Tujuan Proyek).
3. BAB II ANALISIS DAN PERANCANGAN SISTEM (Kebutuhan Pengguna, Arsitektur, UML, Skema Database).
4. BAB III IMPLEMENTASI DAN PENGUJIAN (Fitur Utama, Hasil Testing / UAT, Evaluasi).
5. BAB IV PENUTUP (Capaian dan Rencana Pengembangan).
6. DAFTAR PUSTAKA & LAMPIRAN KODE/DOKUMENTASI.

### D. Proposal Penelitian / Proyek
1. Bagian Awal: Cover, Lembar Persetujuan Usulan, Daftar Isi.
2. BAB I PENDAHULUAN.
3. BAB II TINJAUAN PUSTAKA DAN LANDASAN TEORI.
4. BAB III METODOLOGI DAN JADWAL RENCANA KERJA.
5. DAFTAR PUSTAKA.
