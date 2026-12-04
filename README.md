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

## Menambah format bank lain
Tambahkan fungsi parser baru di `src/core.js` (contoh: `parseBRI(pages)`) yang menghasilkan objek yang sama dengan `parseBNI`:
`{ meta, periods, txns }`, lalu pilih parser berdasarkan teks khas di halaman pertama.
Hasil wajib lolos cek: saldo berjalan per transaksi dan total debet/kredit per periode.

## Penting
- Jangan commit PDF atau Excel berisi data nasabah ke repo (sudah diblok di `.gitignore`).
- Kalau repo dibuat publik untuk GitHub Pages, hanya kode yang tampil; data tetap di perangkat pengguna.
