# Bot WhatsApp & Web Dashboard Kas Kelas 01SIFE006 (S1 – S8)

Sistem pencatatan kas kelas **01SIFE006** (Semester 1 Juli 2026 – Semester 8 Juni 2030) dengan integrasi **WhatsApp Gateway (Fonnte)**, **Gemini AI**, **PostgreSQL**, **Web Dashboard**, serta ekspor otomatis file Excel (`.xlsx`).

## Admin Penginput (Bendahara)
- **Franda:** `085707350344` (`6285707350344`)
- **Airin:** `+62 813-9968-5194` (`6281399685194`)
- **Viola:** `+62 895-0300-8446` (`6289503008446`)

## Panduan Perintah di Grup WhatsApp

### 1. Perintah Semua Anggota Kelas
- `rekap` — Ringkasan kas masuk, pengeluaran, dan sisa saldo S1–S8
- `cek <nama>` — Cek status bayar & tunggakan mahasiswa (contoh: `cek agil`)
- `tunggakan` — Daftar semua mahasiswa berstatus *Belum Lunas*
- `pengeluaran` — Rincian daftar pengeluaran kas kelas
- `analisa kas` — Evaluasi & ringkasan keuangan dari Gemini AI
- `excel` — Unduh file `Laporan_Keuangan_01SIFE006_S1-S8.xlsx` terbaru
- `menu` — Menampilkan panduan lengkap perintah bot

### 2. Input Pemasukan (Khusus Bendahara)
- `franda januari 10k` — Catat bayar 1 bulan (Rp 10.000)
- `airin jan feb 10k` — Catat bayar beberapa bulan sekaligus
- `viola mar apr 20k` — Otomatis dibagi Rp 10.000 per bulan
- `nadia charisma nov des jan 10k` — Otomatis lintas semester (S1 & S2)
- `franda, airin, viola februari 10k` — Input beberapa nama sekaligus
- `franda S3 juli 10k` — Input pada semester tertentu
- `belum agil desember` — Tandai status *Belum Lunas*
- `hapus agil desember` — Kosongkan status bulan
- Paste langsung list `KAS BULAN ...` bertanda `✅` dari WhatsApp

### 3. Pengeluaran & Catatan (Khusus Bendahara)
- `keluar spidol snowman 2 15k` — Catat pengeluaran kas otomatis
- `keluar S2 | Fotokopi Modul | 1 | 25000 | UTS` — Format lengkap dengan semester & keterangan
- `hapus keluar terakhir` atau `hapus keluar 12` — Menghapus entri pengeluaran
- `catatan agil | Lunas minggu depan` — Mengisi kolom Keterangan mahasiswa

### 4. Mode Bahasa Bebas (Gemini AI)
Bendahara juga bisa mengetik kalimat bebas tanpa format baku, misalnya:
- *"tolong catetin daffa bayar kas januari 10rb"*
- *"kemarin beli penghapus papan tulis 2 biji harganya 15k"*

## Keamanan Konfigurasi
Seluruh kredensial (`FONNTE_TOKEN`, `GEMINI_API_KEY`, `DATABASE_URL`) dibaca dari **Environment Variables** dan tidak disimpan di dalam source code GitHub.
