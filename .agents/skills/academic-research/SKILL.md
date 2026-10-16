---
name: "academic-research"
description: "Protokol riset literatur ilmiah dan verifikasi referensi faktual (maksimal 5 tahun terakhir, DOI terverifikasi) ketika data pengguna minim atau hanya menyediakan judul/topik. Mencegah halusinasi dan fabrikasi pustaka dengan mewajibkan asisten menyajikan daftar kandidat jurnal kepada pengguna untuk diverifikasi dan disetujui terlebih dahulu sebelum digunakan dalam naskah."
---

# Academic Literature Research & Verification Protocol

Protokol operasional untuk melakukan penelusuran literatur ilmiah faktual, verifikasi referensi, dan sintesis kajian pustaka tanpa halusinasi. Protokol ini diaktifkan ketika pengguna hanya melampirkan judul, topik umum, atau data latar belakang yang belum memiliki rujukan ilmiah yang memadai.

---

## 1. Kapan Protokol Ini Wajib Diaktifkan

Asisten wajib menjalankan protokol ini apabila memenuhi salah satu kondisi berikut:
1. Pengguna hanya memberikan judul atau rumusan topik tanpa menyertakan daftar referensi.
2. Bab Pendahuluan (latar belakang masalah, state-of-the-art, gap penelitian) kekurangan dasar rujukan ilmiah primer.
3. Bab Tinjauan Pustaka / Landasan Teori memerlukan konsep, metodologi, atau algoritma yang membutuhkan landasan teoritis formal.
4. Pengguna secara eksplisit meminta dicarikan referensi atau jurnal pendukung untuk penelitian atau laporannya.

---

## 2. Kriteria Inklusi Literatur Ilmiah

Setiap literatur yang dicari dan diajukan kepada pengguna wajib memenuhi standar berikut:
1. Kebaruan Waktu:
   - Maksimal 5 tahun terakhir (contoh: untuk tahun 2026, rentang publikasi adalah 2021 hingga 2026).
   - Pustaka klasik lebih dari 5 tahun hanya diperbolehkan untuk rujukan teori dasar atau standar baku fundamental yang belum diperbarui (misalnya standar ISO/IEC asli).
2. Kredibilitas Sumber:
   - Artikel jurnal ilmiah terakreditasi nasional (SINTA S1, S2, atau S3).
   - Artikel jurnal ilmiah internasional bereputasi (terindeks Scopus, Web of Science, IEEE Xplore, ACM Digital Library, Springer, Elsevier, ScienceDirect, DOAJ).
   - Prosiding konferensi internasional IEEE / ACM ber-peer-review.
   - Dilarang keras menggunakan blog pribadi, Wikipedia, artikel forum, atau situs web non-akademik tanpa peninjauan sejawat (peer-review).
3. Verifiabilitas:
   - Wajib memiliki Digital Object Identifier (DOI) aktif berformat `https://doi.org/...` atau URL publikasi permanen resmi dari penerbit jurnal yang dapat ditelusuri langsung oleh pengguna.

---

## 3. Protokol Penelusuran Literatur Faktual

Langkah kerja penelusuran:
1. Ekstraksi Kata Kunci:
   - Mengidentifikasi variabel utama, domain masalah, metode/algoritma, dan teknologi dari judul atau topik pengguna.
   - Menyusun variasi kata kunci dalam bahasa Indonesia dan bahasa Inggris (misalnya: "behavior-driven development software quality", "acceptance testing ISO 25010", "deteksi intrusi machine learning").
2. Penelusuran Database Ilmiah:
   - Melakukan penelusuran melalui basis data akademis terbuka (Google Scholar, Crossref, Semantic Scholar, IEEE Xplore, DOAJ, Garuda Kemdikbud).
3. Verifikasi Keberadaan Artikel:
   - Memastikan judul artikel, susunan nama penulis, nama jurnal, tahun publikasi, dan tautan DOI benar-benar nyata (faktual) dan terbit resmi.
   - Dilarang keras mengarang judul yang terdengar ilmiah atau menggabungkan nama peneliti fiktif.

---

## 4. Gerbang Verifikasi Pengguna (User Verification Gate)

> [!CRITICAL]
> ASISTEN DILARANG LANGSUNG MEMASUKKAN SITASI KE DALAM NASKAH SEBELUM MENDAPATKAN PERSETUJUAN EKSPLISIT DARI PENGGUNA!
>
> Seluruh kandidat jurnal hasil penelusuran wajib disajikan terlebih dahulu kepada pengguna dalam format Tabel Verifikasi Literatur agar pengguna dapat memeriksa validitas artikel tersebut secara langsung.

### Format Penyajian Tabel Verifikasi Literatur

Sajikan temuan literatur kepada pengguna menggunakan format terstruktur berikut:

```markdown
Berikut adalah kandidat referensi ilmiah riil (maksimal 5 tahun terakhir) yang ditemukan berdasarkan topik/judul Anda. Silakan periksa tautan DOI dan konfirmasikan apakah daftar ini disetujui untuk digunakan sebagai landasan naskah:

| No | Judul Artikel | Penulis & Tahun | Jurnal / Konferensi | Tautan DOI Valid | Kontribusi / Relevansi terhadap Topik |
| :- | :--- | :--- | :--- | :--- | :--- |
| 1 | [Judul Lengkap Asli] | [Nama Penulis], [Tahun] | [Nama Jurnal, Vol(No)] | https://doi.org/10.xxxx/... | Menjelaskan implementasi metode X untuk pengujian performa sistem. |
| 2 | [Judul Lengkap Asli] | [Nama Penulis], [Tahun] | [Nama Jurnal, Vol(No)] | https://doi.org/10.xxxx/... | Landasan standar ISO/IEC 25010 pada evaluasi kebergunaan software. |
| ... | ... | ... | ... | ... | ... |

Pertanyaan Konfirmasi:
1. Apakah seluruh referensi di atas disetujui untuk digunakan dalam naskah?
2. Apakah ada referensi tertentu yang ingin diganti atau ditambahkan dari koleksi pribadi Anda?
```

---

## 5. Protokol Sintesis Naskah Pasca-Persetujuan

Setelah pengguna menyatakan persetujuannya (baik seluruhnya maupun sebagian), asisten baru diperbolehkan menyintesis temuan literatur ke dalam naskah dengan ketentuan:

1. Untuk Format Laporan Akademik (Buku Pedoman Unsoed):
   - Gunakan format sitasi APA Style (*Author-Date*), misalnya: `(Prasetyo & Wibowo, 2023)` atau `Menurut Rahmawati et al. (2024)...`.
   - Masukkan ke dalam Daftar Pustaka dengan format APA: terurut alfabetis A–Z, spasi tunggal, hanging indent 1.27 cm, memuat tautan DOI aktif.
   - Posisikan temuan pada BAB I (Latar Belakang / Urgensi Masalah) dan BAB II (Tinjauan Pustaka / Landasan Teori).

2. Untuk Format Naskah Jurnal Ilmiah (JUTIF Unsoed):
   - Gunakan format sitasi IEEE Style numerik berurutan, misalnya: `...sesuai penelitian terdahulu [1]`, `...dikemukakan oleh para peneliti [2], [3]–[5]`.
   - Masukkan ke dalam Daftar Pustaka IEEE di bagian akhir naskah dengan penomoran urut kemunculan (`[1]`, `[2]`, ...).
   - Posisikan temuan pada Bagian 1 Pendahuluan (State of the Art & Research Gap) dan Bagian 3 Pembahasan (Komparasi Temuan).

3. Parafrase Presisi:
   - Lakukan parafrase murni berdasarkan poin temuan riil paper rujukan.
   - Dilarang mengatribusikan klaim metodologis, persentase data, atau kesimpulan yang tidak terdapat di dalam artikel rujukan aslinya.

---

## 6. Daftar Larangan Keras (Zero Hallucination Rules)

1. Dilarang Mengarang Metadata Publikasi:
   - Dilarang membuat nama penulis fiktif, mengarang nomor DOI yang tidak terdaftar, atau mengubah tahun terbit agar terlihat baru.
2. Dilarang Asumsi Tanpa Verifikasi:
   - Jika suatu topik sangat spesifik dan tidak ditemukan jurnal dalam 5 tahun terakhir, asisten wajib melaporkan kondisi tersebut secara jujur kepada pengguna dan meminta arahan, bukan membuat data palsu.
3. Dilarang Melewati Gerbang Verifikasi:
   - Menghasilkan draf bab lengkap yang memuat sitasi tanpa terlebih dahulu menampilkan tabel verifikasi literatur kepada pengguna dianggap sebagai pelanggaran protokol integritas.
