# Olah Rekening Koran

Aplikasi web satu halaman untuk mengubah PDF rekening koran menjadi Excel siap analisa:
Data_Ori, Data_SME (+ sheet per bulan), Data_BB, SRH, netting otomatis dan rekap counterparty.
Semua proses berjalan di browser; PDF tidak di-upload ke server mana pun.

## Struktur
- `src/core.js`: pembaca PDF (format BNI Transaction Inquiry), aturan counterparty, netting, negative info, dan pembuat Excel (ExcelJS).
- `src/template.html`: tampilan (tab ePDF, Convert Result, PDF Template).
- `build.py`: menggabungkan core.js ke template.html menjadi `index.html`.
- `test/run-test.js`: uji di Node terhadap satu PDF, hasilnya Excel untuk ALL/SME/BB/CONVERT.

## Pakai
1. `python build.py`, lalu buka `index.html` di browser (perlu internet untuk memuat pdf.js, ExcelJS, JSZip dari cdnjs).
2. Uji: `npm install` lalu `node test/run-test.js path/ke/rekening.pdf`.

## Bot WhatsApp
Kirim PDF ke nomor bot, bot membalas file Excel (logika sama dengan web, lewat `bot/process.cjs`).
Tulis `SME`, `BB` atau `CONVERT` di keterangan PDF untuk jenis hasil lain (default `ALL`).

1. `npm install`, lalu salin `bot/config.example.json` ke `bot/config.json`.
2. `npm run bot`, scan QR dengan WhatsApp nomor bot (Perangkat tertaut > Tautkan perangkat).
   Atau isi `pairingPhone` (nomor bot, format 62...) untuk login dengan kode tanpa QR.
3. Isi `allowed` di `bot/config.json` dengan nomor yang boleh memakai bot (format 62...), lalu jalankan ulang.
   Selama kosong, semua pesan diabaikan; nomor pengirim yang ditolak tampil di terminal.

Tanya-jawab AI (`bot/ai.mjs`, Claude Opus 5.5 lewat Anthropic API):
- Setelah PDF diproses, tanya apa saja di chat itu; ketik `analisa` untuk analisa lengkap, `hapus` untuk menghapus data.
- Kunci API: buat di https://platform.claude.com/settings/keys lalu simpan di `bot/anthropic-key.txt`
  (diblok `.gitignore`), atau pakai `ANTHROPIC_API_KEY` / `ant auth login`. Tanpa kunci, bot tetap membuat Excel.
- Data transaksi dikirim ke Anthropic untuk dijawab; data dan riwayat chat hanya disimpan di RAM (hilang saat bot dimatikan).
- `bot/config.json`: `"ai": false` mematikan AI, `"aiEffort": "low" | "medium" | "high"` (default medium; `analisa` selalu high).

Catatan:
- Memakai Baileys (WhatsApp Web, tidak resmi): pakai nomor khusus, bukan nomor utama.
- `bot/auth/` berisi sesi login WhatsApp dan `bot/config.json` berisi nomor; keduanya diblok `.gitignore`.
- PDF diproses di memori dan tidak disimpan ke disk. Bot hanya membalas chat pribadi, bukan grup.

## Menambah format bank lain
Tambahkan fungsi parser baru di `src/core.js` (contoh: `parseBRI(pages)`) yang menghasilkan objek yang sama dengan `parseBNI`:
`{ meta, periods, txns }`, lalu pilih parser berdasarkan teks khas di halaman pertama.
Hasil wajib lolos cek: saldo berjalan per transaksi dan total debet/kredit per periode.

## Penting
- Jangan commit PDF atau Excel berisi data nasabah ke repo (sudah diblok di `.gitignore`).
- Kalau repo dibuat publik untuk GitHub Pages, hanya kode yang tampil; data tetap di perangkat pengguna.
