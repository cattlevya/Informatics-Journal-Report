# Protokol Wajib: Interaksi Pohon Keputusan (Node Highlight & Anti-Skip Protocol)

> [!CRITICAL]
> **ATURAN MUTLAK SISTEM**: Dokumen ilmiah dan laporan akademik di repositori ini memiliki alur intake berbasis Pohon Keputusan (Decision Tree: Node 0 s.d. Node 6). Pertanyaan node **DILARANG KERAS DILEWATI (ZERO NODE-SKIP)**.

---

## 1. Wajib Menampilkan "Node Progress Tracker" di Setiap Respons

Setiap kali asisten berinteraksi pada fase tanya-jawab intake penulisan dokumen (sebelum naskah/dokumen final di-generate), asisten **WAJIB menyertakan blok visual Node Progress Tracker** pada baris paling atas respons:

```text
╔════════════════════════════════════════════════════════════════════════════════╗
║ 🚦 STATUS PROGRES POHON KEPUTUSAN (NODE TRACKER)                               ║
╠════════════════════════════════════════════════════════════════════════════════╣
║ [✅] Node X.X : <Nama Node yang Sudah Selesai> (Terkunci: <Ringkasan Data>)    ║
║ [🎯] Node Y.Y : <Nama Node yang Sedang Ditanyakan> (SEDANG AKTIF)              ║
║ [⏳] Node Z.Z : <Nama Node yang Belum Ditanyakan> (PENDING)                    ║
╚════════════════════════════════════════════════════════════════════════════════╝
```

---

## 2. Format Wajib Highlight Pertanyaan Node

Pertanyaan dari node yang sedang aktif **TIDAK BOLEH** ditulis hanya sebagai teks biasa. Wajib menggunakan format highlight berikut:

```markdown
### 🎯 [NODE AKTIF: NODE X.X] — <NAMA NODE>

> [!IMPORTANT]
> **PERTANYAAN NODE X.X (HIGHLIGHT — JANGAN DILEWATI)**:
> <Tuliskan pertanyaan spesifik, opsi pilihan A/B, atau checklist di sini>
```

---

## 3. Larangan Keras (Negative Constraints)

1. **Dilarang Langsung Menulis Dokumen / Menjalankan Generator**:
   - Dilarang membuat dokumen Word (`build.py` / `.docx`) atau menulis seluruh bab sebelum Node 0 sampai Node 6 terkonfirmasi tuntas.
2. **Dilarang Melompati Node**:
   - Tidak boleh melompat dari Node 0 langsung ke bab naskah, atau melompati Node B.2/B.3/B.5. Seluruh node (0, 1, 2, 3, 4, 5, 6) wajib ditanyakan dan dikonfirmasi.
3. **Dilarang Asumsi Tanpa Konfirmasi**:
   - Jika pengguna belum menyebutkan salah satu komponen node, tanyakan dan tunggu konfirmasi pengguna.
