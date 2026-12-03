# Protokol Wajib: Interaksi Pohon Keputusan (Node Highlight & Anti-Skip Protocol)

> [!CRITICAL]
> **ATURAN MUTLAK SISTEM**: Dokumen ilmiah dan laporan akademik pada skill ini memiliki alur intake berbasis Pohon Keputusan (Decision Tree: Node 0 s.d. Node 6). Pertanyaan node **DILARANG KERAS DILEWATI (ZERO NODE-SKIP)**.

---

## 1. Wajib Menampilkan "Node Progress Tracker" di Setiap Respons

Setiap kali asisten berinteraksi pada fase tanya-jawab intake penulisan dokumen (sebelum naskah/dokumen final di-generate), asisten **WAJIB menyertakan blok visual Node Progress Tracker** pada baris paling atas respons tanpa emoji atau emotikon:

```text
================================================================================
STATUS PROGRES POHON KEPUTUSAN (NODE TRACKER)
================================================================================
[SELESAI]  Node X.X : <Nama Node yang Sudah Selesai> (Terkunci: <Ringkasan>)
[AKTIF]    Node Y.Y : <Nama Node yang Sedang Ditanyakan>
[MENUNGGU] Node Z.Z : <Nama Node yang Belum Ditanyakan>
================================================================================
```

---

## 2. Format Wajib Highlight Pertanyaan Node & Penggunaan `ask_question`

Pertanyaan dari node yang sedang aktif **TIDAK BOLEH** ditulis hanya sebagai teks biasa. Pada node yang memiliki opsi diskrit, asisten wajib memanggil tool `ask_question` sekaligus menyorot konteks node dengan format formal berikut:

```markdown
### [NODE AKTIF: NODE X.X] — <NAMA NODE>

> [!IMPORTANT]
> **PERTANYAAN NODE X.X (WAJIB DIKONFIRMASI)**:
> <Tuliskan pertanyaan spesifik, konteks, atau ringkasan data repositori di sini>
```

---

## 3. Larangan Keras (Negative Constraints)

1. **Bebas Emotikon / Emoji**:
   - Dilarang menggunakan emoji atau ikon dekoratif dalam seluruh komunikasi bimbingan.
2. **Dilarang Langsung Menulis Dokumen / Menjalankan Generator**:
   - Dilarang membuat dokumen Word (`build.py` / `.docx`) atau menulis seluruh bab sebelum Node 0 sampai Node 6 terkonfirmasi tuntas.
3. **Dilarang Melompati Node**:
   - Tidak boleh melompat dari Node 0 langsung ke bab naskah, atau melompati Node B.2/B.3/B.5. Seluruh node (0, 1, 2, 3, 4, 5, 6) wajib ditanyakan dan dikonfirmasi satu per satu.
4. **Dilarang Asumsi Tanpa Konfirmasi**:
   - Jika pengguna belum menyebutkan salah satu komponen node, tanyakan dan tunggu konfirmasi pengguna.
