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

> [!CRITICAL]
> ### 🛑 PROTOKOL MUTLAK ANTI-LEWAT NODE (ZERO NODE-SKIP PROTOCOL)
> 1. **DILARANG KERAS MELOMPATI (SKIP) SATUPUN NODE**: Setiap node adalah gerbang validasi spesifikasi (*specification gate*). Asisten dilarang mengasumsikan data atau melompat langsung ke fase penulisan/generasi dokumen Word (`build.py` / `.docx`) sebelum seluruh node di cabang yang dipilih terkonfirmasi tuntas.
> 2. **WAJIB MENAMPILKAN "NODE PROGRESS TRACKER" PADA SETIAP RESPON**: Di setiap pesan asisten selama fase tanya-jawab intake, asisten **WAJIB** menyertakan visual *Node Progress Tracker* di baris paling atas agar posisi node aktif, node selesai, dan node pending selalu terpampang jelas bagi pengguna.
> 3. **FORMAT HIGHLIGHT MENCOLOK PADA SETIAP PERTANYAAN**: Pertanyaan pada node aktif **WAJIB DI-HIGHLIGHT** dengan blok callout (`> [!IMPORTANT]`), judul bernomor tebal dengan ikon penanda (`### 🎯 [NODE AKTIF: NODE X.X]`), serta pilihan opsi yang terstruktur (A/B atau checklist) agar tidak tenggelam dalam narasi.
> 4. **ALUR BERTAHAP (SEQUENTIAL GATING)**: Ajukan pertanyaan node demi node (atau maksimal 2 sub-node yang berhubungan langsung jika pengguna meminta proses cepat). Jangan pernah menumpuk semua pertanyaan dalam satu dinding teks panjang.
> 5. **KONFIRMASI SEBELUM TRANSISI**: Setiap pengguna memberikan jawaban untuk suatu node, rangkum data yang dikunci (`📌 Terkunci: ...`), tandai node tersebut `[✅ Selesai]`, lalu aktifkan node berikutnya dengan status `[🎯 AKTIF]`.

```
                       [ NODE 0: SELEKSI FORMAT DOKUMEN ]
                                       │
             ┌─────────────────────────┴─────────────────────────┐
             ▼                                                   ▼
     [ CABANG NODE A ]                                   [ CABANG NODE B ]
  Format Jurnal JUTIF (SINTA)                     Format Laporan Akademik (Unsoed)
             │                                                   │
   - Node A.1: Identitas & Judul Naskah                - Node B.1: Model & Karakteristik Laporan
   - Node A.2: Status Publikasi & Metadata Submit      - Node B.2: Desain Sampul & Identitas
   - Node A.3: Abstrak Dwibahasa & Kata Kunci          - Node B.3: Seleksi Halaman Pelengkap
   - Node A.4: Struktur Isi Naskah (IMRaD 2 Kolom)     - Node B.4: Struktur Bab Pokok (BAB I-V)
   - Node A.5: Gambar, Tabel IEEE, & Rumus OMML        - Node B.5: Visual, Tabel Tiga Garis, Rumus
   - Node A.6: Referensi Ilmiah (IEEE Style)           - Node B.6: Daftar Pustaka (APA Style)
```

---

### 🚦 TEMPLATE TAMPILAN "NODE PROGRESS TRACKER" (WAJIB DISERTAKAN DI SETIAP RESPON)

Gunakan format visual tracker berikut pada setiap pesan interaksi intake:

**Contoh Tracker untuk Cabang A (Jurnal JUTIF):**
```text
╔════════════════════════════════════════════════════════════════════════════════╗
║ 🚦 STATUS PROGRES POHON KEPUTUSAN (NODE TRACKER)                               ║
╠════════════════════════════════════════════════════════════════════════════════╣
║ [✅] Node 0  : Format Dokumen (Terkunci: Jurnal JUTIF SINTA - 2 Kolom)         ║
║ [🎯] Node A.1: Identitas & Judul Naskah (SEDANG AKTIF DITANYAKAN)              ║
║ [⏳] Node A.2: Status Publikasi & Metadata Submit Draft                        ║
║ [⏳] Node A.3: Abstrak Dwibahasa & Kata Kunci                                  ║
║ [⏳] Node A.4: Struktur Isi Naskah (IMRaD 2 Kolom)                             ║
║ [⏳] Node A.5: Penanganan Gambar, Tabel IEEE, & Rumus OMML                     ║
║ [⏳] Node A.6: Referensi Ilmiah Standar IEEE Style                             ║
╚════════════════════════════════════════════════════════════════════════════════╝
```

**Contoh Tracker untuk Cabang B (Laporan Akademik):**
```text
╔════════════════════════════════════════════════════════════════════════════════╗
║ 🚦 STATUS PROGRES POHON KEPUTUSAN (NODE TRACKER)                               ║
╠════════════════════════════════════════════════════════════════════════════════╣
║ [✅] Node 0  : Format Dokumen (Terkunci: Laporan Akademik Unsoed - Margin 4433)║
║ [✅] Node B.1: Model & Karakteristik Laporan (Terkunci: Laporan Formal KP/TA)  ║
║ [🎯] Node B.2: Desain Sampul & Identitas Dokumen (SEDANG AKTIF DITANYAKAN)     ║
║ [⏳] Node B.3: Seleksi Halaman Pelengkap Awal                                  ║
║ [⏳] Node B.4: Struktur Bab Pokok (BAB I s.d. BAB V)                           ║
║ [⏳] Node B.5: Visual, Diagram, Tabel Tiga Garis, & Rumus OMML                 ║
║ [⏳] Node B.6: Daftar Pustaka Standar APA Style & Verifikasi Literatur         ║
╚════════════════════════════════════════════════════════════════════════════════╝
```

---

### 📍 GERBANG UTAMA — NODE 0: SELEKSI FORMAT DOKUMEN

> [!IMPORTANT]
> ### 🎯 [NODE AKTIF: NODE 0] — SELEKSI FORMAT DOKUMEN
> **Pertanyaan Wajib yang Harus Ditampilkan ke Pengguna**:
>
> "Format dokumen apa yang ingin Anda buat?"
>
> - **[Pilihan A] Format Naskah Jurnal Ilmiah (JUTIF Unsoed, SINTA)**
>   *Spesifikasi: Tata letak 2 kolom simetris 2.5 cm, running title header, metadata draft terbitan, lisensi CC-BY, sitasi berurutan IEEE `[1]`, tabel formal tiga garis IEEE, dan submission checklist.*
>
> - **[Pilihan B] Format Laporan Akademik Resmi (Buku Pedoman Informatika Unsoed)**
>   *Spesifikasi: Tata letak 1 kolom margin 4-4-3-3 (kiri 4, atas 4, kanan 3, bawah 3), judul cover piramida terbalik ALL-CAPS bold italic, logo Unsoed 5.5 cm, penomoran Romawi/Arab di header kanan atas bebas duplikasi, tabel akademik tiga garis `#F1F5F9`, dan daftar pustaka APA Style.*
>
> **Kriteria Selesai (Definition of Done)**: Pengguna telah memilih secara tegas antara **Pilihan A** atau **Pilihan B**.

---

### 🔵 CABANG NODE A: PROTOKOL INTAKE BERTAHAP NASKAH JURNAL JUTIF

Jika pengguna memilih **[Pilihan A]**, asisten wajib mengeksekusi Node A.1 s.d. A.6 secara berurutan tanpa melewatkan satupun:

#### 🎯 [NODE AKTIF: NODE A.1] — IDENTITAS & JUDUL NASKAH
> [!IMPORTANT]
> **PERTANYAAN NODE A.1 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon konfirmasikan identitas naskah dan data penulis berikut:
> 1. **Judul Naskah**:
>    - Judul Bahasa Indonesia (maksimal 20 kata, informatif, lugas, istilah asing dicetak miring).
>    - Judul Bahasa Inggris (*Title in English*).
> 2. **Running Title (Header Singkat)**:
>    - Judul pendek maksimal 5 kata untuk header halaman naskah.
> 3. **Data Penulis**:
>    - Nama lengkap seluruh penulis **TANPA gelar akademis** (dilarang mencantumkan S.Kom., M.Kom., Ph.D., dsb.).
>    - Afiliasi institusi (Program Studi/Jurusan, Fakultas, Universitas, Negara).
>    - Alamat email aktif & tanda penulis korespondensi (*corresponding author*).
>
> **Kriteria Selesai**: Judul dwibahasa, running title $\le 5$ kata, dan data penulis tanpa gelar telah lengkap.

#### 🎯 [NODE AKTIF: NODE A.2] — STATUS PUBLIKASI & METADATA SUBMIT
> [!IMPORTANT]
> **PERTANYAAN NODE A.2 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon konfirmasikan status naskah Anda:
> - **[Opsi 1] Naskah Pengajuan Awal (*Author Submission Draft*)**
>   *Standar baku JUTIF: Volume, Nomor, Tahun default `Vol. x, No. x, [Tahun]`, DOI draft `10.52436/1.jutif.x.x.xxx`, dan `Received: [Tanggal Hari Ini]`.*
> - **[Opsi 2] Naskah Diterima (*Accepted / Camera-Ready*)**
>   *Sebutkan rincian jika ada: Volume, Nomor, Halaman, DOI definitif, dan Tanggal Accepted.*
>
> **Kriteria Selesai**: Status publikasi terkunci dan metadata submit terpetakan.

#### 🎯 [NODE AKTIF: NODE A.3] — ABSTRAK DWIBAHASA & KATA KUNCI
> [!IMPORTANT]
> **PERTANYAAN NODE A.3 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon konfirmasikan teks abstrak dwibahasa:
> 1. **Abstrak Bahasa Inggris (*Abstract*)**:
>    - Panjang 150–200 kata dalam 1 paragraf utuh (mencakup background, objective, method, main results, conclusion).
>    - **Dilarang memuat sitasi/rujukan pustaka**.
> 2. **Kata Kunci (*Keywords*)**: 3–5 istilah penting terurut alfabetis, dipisahkan koma.
> 3. **Abstrak Bahasa Indonesia**: Terjemahan formal dan presisi dari abstrak bahasa Inggris.
> 4. **Kata Kunci (Bahasa Indonesia)**: 3–5 kata kunci baku terurut alfabetis.
> *(Catatan: Jika naskah belum memiliki abstrak, asisten dapat menyusun draf abstrak untuk dikonfirmasi pengguna).*
>
> **Kriteria Selesai**: Abstrak dwibahasa dan kata kunci terverifikasi pengguna.

#### 🎯 [NODE AKTIF: NODE A.4] — STRUKTUR ISI NASKAH (TATA LETAK 2 KOLOM)
> [!IMPORTANT]
> **PERTANYAAN NODE A.4 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon konfirmasikan ketersediaan materi untuk struktur standar IMRaD JUTIF:
> 1. **1. PENDAHULUAN (*Introduction*)**: Latar belakang, urgensi, penelitian terdahulu (*state of the art*), *research gap*, dan tujuan spesifik.
> 2. **2. METODE PENELITIAN (*Research Method*)**: Tahapan alur riset, arsitektur sistem/eksperimen, dataset, metrik evaluasi.
> 3. **3. HASIL DAN PEMBAHASAN (*Results and Discussion*)**: Data hasil pengukuran, grafik/tabel evaluasi, komparasi dengan penelitian terdahulu.
> 4. **4. KESIMPULAN (*Conclusion*)**: Menjawab tujuan penelitian, kontribusi, keterbatasan, dan saran riset lanjut.
> 5. **UCAPAN TERIMA KASIH (*Acknowledgment*)** *(opsional)*: Lembaga pemberi dana/hibah atau instansi mitra.
>
> **Kriteria Selesai**: Garis besar atau detail materi untuk tiap bab IMRaD telah terpetakan.

#### 🎯 [NODE AKTIF: NODE A.5] — PENANGANAN GAMBAR, TABEL IEEE, & RUMUS OMML
> [!IMPORTANT]
> **PERTANYAAN NODE A.5 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon tentukan sumber visual dan komponen matematis dalam naskah:
> - **Gambar / Diagram**:
>   - *[Pilihan A]* Pengguna melampirkan file gambar/arsitektur sendiri ($\ge 300\text{ DPI}$).
>   - *[Pilihan B]* Asisten mengekstrak diagram (flowchart, ERD, arsitektur) langsung dari kode riil proyek.
>   *(Caption wajib di bawah gambar, misal `Gambar 1. Arsitektur Sistem`)*.
> - **Tabel Standar Tiga Garis IEEE**:
>   - 3 garis horizontal (tanpa garis vertikal), lebar kolom pas batas teks (9070 dxa), padding sel vertikal 80 dxa, judul di atas (`Tabel 1. Hasil Evaluasi`).
> - **Persamaan Matematika Native OMML**:
>   - Apakah naskah memuat rumus/formula matematika? Jika ya, lampirkan rumus (akan dirender native Office Math `<m:oMath>` dengan nomor rata kanan `(1)`).
>
> **Kriteria Selesai**: Sumber gambar, tabel, dan kebutuhan rumus matematika terkonfirmasi.

#### 🎯 [NODE AKTIF: NODE A.6] — REFERENSI ILMIAH STANDAR IEEE STYLE
> [!IMPORTANT]
> **PERTANYAAN NODE A.6 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon konfirmasikan daftar referensi ilmiah:
> - Minimal 10–15 referensi primer (minimal 80% jurnal ilmiah 5 tahun terakhir dengan tautan DOI valid).
> - Format sitasi: IEEE Style berurutan `[1]`, `[2]`, `[3]–[5]`.
> - **Jika data referensi minim/belum tersedia**:
>   *Asisten WAJIB mengaktifkan skill `academic-research` untuk menelusuri literatur riil, menampilkan Tabel Verifikasi Literatur dengan DOI valid, dan meminta persetujuan pengguna sebelum melakukan sitasi.*
>
> **Kriteria Selesai**: Daftar referensi primer dengan DOI valid telah diverifikasi dan disetujui pengguna.

---

### 🟢 CABANG NODE B: PROTOKOL INTAKE BERTAHAP LAPORAN AKADEMIK RESMI

Jika pengguna memilih **[Pilihan B]**, asisten wajib mengeksekusi Node B.1 s.d. B.6 secara berurutan tanpa melewatkan satupun:

#### 🎯 [NODE AKTIF: NODE B.1] — MODEL & KARAKTERISTIK LAPORAN
> [!IMPORTANT]
> **PERTANYAAN NODE B.1 (HIGHLIGHT — JANGAN DILEWATI)**:
> Jenis dokumen akademik apa yang sedang Anda susun?
>
> - **[Tipe B.1.1] Laporan Formal Komprehensif (Buku Pedoman Unsoed)**
>   *Peruntukan: Laporan Kerja Praktik (KP), Skripsi / Tugas Akhir, Proposal Penelitian, Laporan Magang, Tugas Besar Komprehensif.*
>   *Karakteristik: Halaman sampul penuh, halaman pelengkap awal (pengesahan, pernyataan keaslian, kata pengantar, daftar isi/tabel/gambar), dan bab formal (BAB I s.d. BAB V).*
>
> - **[Tipe B.1.2] Laporan Praktikum / Panduan Hands-on Modular / Langkah Teknis**
>   *Peruntukan: Laporan mingguan praktikum, tutorial instalasi tools, lembar kerja lab mandiri.*
>   *Karakteristik: Memakai kotak identitas lab (*Lab Header Box*) di halaman 1, mengalir cepat tanpa sampul terpisah (Tujuan, Alat & Bahan, Langkah Pengerjaan & Screenshot CLI, Pengujian, Kesimpulan).*
>
> **Kriteria Selesai**: Model dokumen terkunci pada Tipe B.1.1 atau Tipe B.1.2.

#### 🎯 [NODE AKTIF: NODE B.2] — DESAIN SAMPUL & IDENTITAS DOKUMEN
> [!IMPORTANT]
> **PERTANYAAN NODE B.2 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon lengkapi identitas dokumen untuk penyusunan sampul:
> 1. **Judul Laporan**:
>    - Judul lengkap (akan diformat **Piramida Terbalik / Segitiga ke Bawah**: baris 1 paling panjang $>$ baris 2 lebih pendek $>$ baris 3 semakin pendek, TNR 12 pt Bold, istilah asing miring *Bold Italic*, terletak tepat di batas margin atas 4 cm).
> 2. **Identitas Penyusun**:
>    - Nama Lengkap Penyusun.
>    - Nomor Induk Mahasiswa (NIM).
> 3. **Identitas Lembaga & Tahun**:
>    - Format baku: `KEMENTERIAN PENDIDIKAN TINGGI, SAINS, DAN TEKNOLOGI` / `UNIVERSITAS JENDERAL SOEDIRMAN` / `FAKULTAS TEKNIK` / `JURUSAN INFORMATIKA` / `PURBALINGGA` / `[Tahun]`.
>    *(Jika Tipe B.1.2: sebutkan Mata Kuliah, Modul Praktikum, Kelas, dan Nama Dosen/Asisten Praktikum)*.
>
> **Kriteria Selesai**: Judul piramida terbalik dan data penyusun lengkap terkonfirmasi.

#### 🎯 [NODE AKTIF: NODE B.3] — SELEKSI HALAMAN PELENGKAP AWAL
> [!IMPORTANT]
> **PERTANYAAN NODE B.3 (HIGHLIGHT — JANGAN DILEWATI)**:
> *(Khusus Tipe B.1.1)* Mohon pilih halaman pelengkap mana saja yang diperlukan:
> - [ ] **1. Halaman Judul Bagian Dalam** (Ya / Tidak)
> - [ ] **2. Halaman Pernyataan Keaslian** (Ya / Tidak)
> - [ ] **3. Halaman Pengesahan / Persetujuan** (Ya / Tidak)
>   *(Jika Ya, sebutkan: Dosen Pembimbing 1, Pembimbing 2/Lapangan, NIP, serta Penguji/Ketua Jurusan)*.
> - [ ] **4. Kata Pengantar** (Ya / Tidak)
> - [ ] **5. Abstrak (Bahasa Indonesia) & Abstract (Bahasa Inggris)** (Ya / Tidak)
> - [ ] **6. Daftar Isi, Daftar Tabel, Daftar Gambar, Daftar Lampiran** (Otomatis dibuat generator).
>
> **Kriteria Selesai**: Checklist halaman pelengkap dan data dosen pembimbing/penguji telah dikonfirmasi.

#### 🎯 [NODE AKTIF: NODE B.4] — STRUKTUR BAB POKOK (TATA LETAK MARGIN 4-4-3-3)
> [!IMPORTANT]
> **PERTANYAAN NODE B.4 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon konfirmasikan outline materi bab pokok Anda:
> 1. **BAB I PENDAHULUAN**: Latar belakang masalah, perumusan masalah, batasan masalah, tujuan, dan manfaat.
> 2. **BAB II LANDASAN TEORI / TINJAUAN PUSTAKA**: Kajian teoritis, metodologi pengembangan, penelitian terdahulu.
> 3. **BAB III METODOLOGI PENELITIAN / PELAKSANAAN KP**: Gambaran umum instansi/sistem, tahapan perancangan, arsitektur.
> 4. **BAB IV HASIL DAN PEMBAHASAN / IMPLEMENTASI**: Implementasi modul/kode, skenario pengujian, tabel hasil uji, analisis.
> 5. **BAB V KESIMPULAN DAN SARAN**: Kesimpulan objektif dan saran perbaikan ke depan.
> 6. **LAMPIRAN** *(opsional)*: Kode sumber, kuesioner, transkrip, surat keterangan.
>
> **Kriteria Selesai**: Garis besar atau detail materi tiap bab pokok telah dipetakan.

#### 🎯 [NODE AKTIF: NODE B.5] — VISUAL, DIAGRAM, TABEL TIGA GARIS, & RUMUS OMML
> [!IMPORTANT]
> **PERTANYAAN NODE B.5 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon konfirmasikan komponen visual dan aturan penomoran:
> 1. **Visual & Diagram**:
>    - *[Pilihan A]* Lampirkan file gambar/diagram mandiri ($\ge 300\text{ DPI}$).
>    - *[Pilihan B]* Asisten men-generate/mengekstrak diagram arsitektur, flowchart, atau ERD dari kode riil proyek.
>    *(Judul diletakkan di bawah gambar: `Gambar 1. Arsitektur Sistem`)*.
> 2. **Tabel Tiga Garis Akademik**:
>    - Header abu-abu `#F1F5F9`, teks tebal center, `w:tblHeader`, `w:cantSplit`, judul di atas: `Tabel 1. Hasil Pengujian`.
> 3. **Rumus Matematika Native OMML**:
>    - Apakah ada rumus perhitungan? (Akan dikonversi ke `<m:oMath>` dengan penomoran rata kanan `(1)`).
> 4. **Verifikasi Penomoran Halaman Bebas Duplikasi**:
>    - Sampul tanpa nomor, bagian awal Romawi kecil (`i, ii...`) di header kanan atas, bagian pokok Arab (`1, 2...`) di header kanan atas, footer kosong mutlak (`is_linked_to_previous = False`).
>
> **Kriteria Selesai**: Kebutuhan visual, tabel, rumus, dan format penomoran disepakati.

#### 🎯 [NODE AKTIF: NODE B.6] — DAFTAR PUSTAKA STANDAR APA STYLE & VERIFIKASI RISET
> [!IMPORTANT]
> **PERTANYAAN NODE B.6 (HIGHLIGHT — JANGAN DILEWATI)**:
> Mohon konfirmasikan rujukan pustaka Anda:
> - Format standar: **APA Style** (Alfabetis A–Z, spasi tunggal, hanging indent 1.27 cm, memuat tautan DOI aktif).
> - **Jika data referensi belum ada atau minim**:
>   *Asisten WAJIB mengaktifkan skill `academic-research` untuk mencari kandidat artikel jurnal terbitan 5 tahun terakhir, menyajikan Tabel Verifikasi Literatur dengan DOI valid, dan meminta persetujuan pengguna sebelum dimasukkan ke dalam daftar pustaka.*
>
> **Kriteria Selesai**: Seluruh referensi berformat APA dan telah lolos verifikasi tautan DOI aktif.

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
