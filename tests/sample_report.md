# Rancang Bangun Modul *Telemetry* dan Evaluasi Sistem *Real-Time* Berbasis Web

**LAPORAN KERJA PRAKTIK**

* **Nama**: Ali Muhammad Firdaus
* **NIM**: H1D024102

## PERNYATAAN KEASLIAN

Saya yang bertanda tangan di bawah ini menyatakan dengan sebenar-benarnya bahwa laporan kerja praktik ini merupakan hasil karya sendiri dan bukan merupakan jiplakan hasil karya orang lain.

## KATA PENGANTAR

Puji syukur penulis panjatkan ke hadirat Tuhan Yang Maha Esa atas terselesaikannya laporan kerja praktik ini tepat pada waktunya.

## ABSTRAK

Sistem pemantauan berbasis web memungkinkan pengumpulan data sensor secara *real-time* dan evaluasi status kesehatan perangkat secara otomatis. Hasil pengujian menunjukkan seluruh modul berfungsi sesuai rancangan pada Tabel 1 dan Gambar 1.

## DAFTAR ISI

- HALAMAN JUDUL ... i

## DAFTAR TABEL

- Tabel 1. Ringkasan Uji ... 1

## DAFTAR GAMBAR

- Gambar 1. Arsitektur ... 1

## BAB I. PENDAHULUAN

### 1.1. Latar Belakang

Pengembangan modul *telemetry* memerlukan arsitektur yang terstruktur agar proses pengumpulan data dan validasi berjalan stabil tanpa hambatan.

Pada pengembangan tahap awal, kebutuhan sistem meliputi pencatatan parameter operasional, penyimpanan riwayat pengujian, serta mekanisme pelaporan otomatis bagi *validator* teknis.

### 1.2. Perumusan Masalah

Rumusan masalah pada laporan ini adalah bagaimana merancang modul *telemetry* yang terintegrasi dengan penyimpanan relasional dan antarmuka pemantauan.

### 1.3. Batasan Masalah

Batasan masalah difokuskan pada pemrosesan data uji terstruktur dan tampilan dasbor pemantauan.

### 1.4. Tujuan Kegiatan

Tujuan kegiatan ini adalah mengimplementasikan sistem evaluasi otomatis yang terdokumentasi dengan baik sebagaimana terlihat pada Gambar 1.

### 1.5. Manfaat Kegiatan

Manfaat utama sistem adalah efisiensi proses verifikasi teknis serta penurunan risiko kesalahan pencatatan manual oleh operator lapangan.

## BAB II. HASIL DAN PEMBAHASAN

### 2.1. Rancangan Arsitektur dan Hasil Uji

Arsitektur utama perangkat lunak disajikan pada Gambar 1 di bawah ini.

![Gambar 1. Arsitektur Sistem Pemantauan *Real-Time*](../examples/assets/architecture.png)

Pengujian fungsional dirangkum pada Tabel 1 berikut ini.

Tabel 1. Ringkasan Hasil Pengujian Fungsional Modul *Telemetry*

| Kode | Skenario | Hasil |
| :--- | :--- | :--- |
| T-01 | Pengiriman data sensor | *Passed* |
| T-02 | Validasi ambang batas | *Passed* |

Rumus perhitungan deviasi ditunjukkan pada persamaan berikut:

$$D_i = \frac{|V_u - V_n|}{V_m} \times 100\%$$ (1)

## DAFTAR PUSTAKA

- Pressman, R. S., & Maxim, B. R. (2020). *Software Engineering: A Practitioner's Approach* (9th ed.). New York: McGraw-Hill Education.
- Sommerville, I. (2016). *Software Engineering* (10th ed.). Boston: Pearson Education.
