# Olah Rekening Koran

Aplikasi web satu halaman untuk mengubah PDF rekening koran menjadi Excel siap analisa:
Data_Ori, Data_SME (+ sheet per bulan), Data_BB, SRH, netting otomatis dan rekap counterparty.
Semua proses berjalan di browser; PDF tidak di-upload ke server mana pun.

## Struktur
- `src/core.js`: pembaca PDF (BNI Transaction Inquiry, CIMB Niaga Account Statement, Bank Index Mutasi Rekening, BCA Laporan Mutasi Rekening; `RK.parse` memilih otomatis), aturan counterparty, netting, negative info, dan pembuat Excel (ExcelJS).
- `src/template.html`: tampilan (tab ePDF, Convert Result, PDF Template).
- `build.py`: menggabungkan core.js ke template.html menjadi `index.html`.
- `test/run-test.js`: uji di Node terhadap satu PDF, hasilnya Excel untuk ALL/SME/BB/CONVERT.

## Pakai
1. `python build.py`, lalu buka `index.html` di browser (perlu internet untuk memuat pdf.js, ExcelJS, JSZip dari cdnjs).
2. Uji: `npm install` lalu `node test/run-test.js path/ke/rekening.pdf`.

## Isi template analisa rekening koran
`src/template-fill.js` mengisi template Excel analisa (sheet `Bank 1`..`Bank 10`, Total, Rekapt) dari hasil olah:
identitas rekening, dropdown bulan/jumlah bulan/mata uang, PENGENDAPAN (saldo akhir per tanggal, baris 17–48)
dan MUTASI (daftar debet/kredit, baris 57–380). Transaksi yang dinetting tidak dimasukkan; rumus template
dihitung ulang saat file dibuka di Excel. File diedit di level XML (JSZip) supaya dropdown, proteksi sheet,
gambar dan link eksternal tetap utuh. Maksimal 6 bulan per rekening dan 324 transaksi per sisi per bulan.
Sheet AK diisi dari SLIK OJK (iDeb, PDF digital; `src/slik.js`) kalau ada: tabel rincian kewajiban per fasilitas aktif
(revolving: bunga dari plafon; angsuran: anuitas sisa tenor dari baki debet), fasilitas yang di-take over diganti rencana,
lalu kewajiban MBI/bank lain (D7:D12), limit modal kerja (D17:D18), sales (omset ST!B2) dan worst case dihubungkan
dengan rumus. SLIK dicek: jumlah baki debet semua fasilitas harus sama dengan Ringkasan Fasilitas di halaman 1.
Kartu kredit tidak dimasukkan (dilaporkan terpisah). Posisi piutang/persediaan (`--piutang`, `--stok`) mengisi ARDOH
(D13 = piutang/sales×30) dan INVDOH (D14 = stok/HPP×30) supaya AR dan INV di AK sama dengan posisi itu. Saat ini lewat bot (`rk.cjs proses` lalu `isi-template ... --rencana`).

Sheet ST (setoran tunai) diisi untuk semua rekening (template punya 3 baris bank; untuk rekening ke-4 dst. baris
ditambah di blok mutasi dan blok setoran, rumus total/rasio ikut bergeser): nama debitur, bulan, mutasi kredit (rumus ke sheet Bank)
dan total setoran tunai per bulan (transaksi `SETOR TUNAI` BNI / `CASH DEPOSIT` CIMB, tanpa yang dinetting).
Omset (B2) tetap diisi analis. `calcChain.xml` dibuang supaya Excel menyusunnya ulang.

- Web: proses PDF (bulk: urutan file = Bank 1, Bank 2, ...), ubah netting bila perlu, lalu tab Convert Result →
  **Isi template analisa…** dan pilih file template.
- Bot: kirim file template ke bot (disimpan di `~/.openclaw/workspace-rk/data/template-analisa/`), lalu minta
  "isi template"; bot menanyakan urutan rekening dulu. Netting di bot selalu otomatis.
- Template berisi data debitur, jadi tidak disimpan di repo.

## Skill OpenClaw (cara utama untuk WhatsApp)
Skill `rekening-koran` untuk agen OpenClaw (WSL/Ubuntu, runtime Claude Code dengan langganan Claude):
PDF rekening koran yang dikirim ke bot OpenClaw diolah jadi Excel, lalu agen menjawab pertanyaan dan menganalisa dari datanya.

- Sumber: `openclaw-skill/rekening-koran/` (`SKILL.md`, `scripts/rk.cjs`); logika Node bersama di `src/rk-node.js`.
- Pasang/perbarui (di Ubuntu), juga setiap kali `src/core.js` berubah:
  `bash /mnt/c/Users/User/Documents/PDFXtractor/olah-rekening-koran/openclaw-skill/install.sh`
- Skill dipasang ke agen tersendiri `rk` (workspace `~/.openclaw/workspace-rk`), bukan ke bot lain.
  Agen `rk` punya akun WhatsApp sendiri (`channels.whatsapp.accounts.rk`, nomor khusus, allowlist, grup mati)
  dengan rute `rk <- whatsapp accountId=rk`. Tautkan nomornya: `openclaw channels login --channel whatsapp --account rk`.
- Cek: `openclaw skills info rekening-koran --agent rk`
- Data hasil di `~/.openclaw/workspace-rk/data/rekening-koran/` (diblok `.gitignore` di folder itu).
- Data lebih tua dari 30 hari (atur dengan `RK_RETENSI_HARI`, `0` = mati) dihapus otomatis setiap kali PDF baru
  diproses, beserta PDF masuk dan salinan Excel di `~/.openclaw/media/`. Manual: `rk.cjs bersihkan [hari]`.
- Contoh format bank lain: kirim PDF-nya ke bot, setujui "simpan sebagai contoh" dan sebut banknya.
  Tersimpan di `~/.openclaw/workspace-rk/data/contoh-format/<bank>/` (PDF + info `.json`, diblok `.gitignore`,
  tidak ikut retensi). Dari situ parser baru dibuat di `src/core.js` (lihat "Menambah format bank lain").
- Pembaca tambahan lewat chat (hanya nomor pemilik): agen menulis `<bank>.js` di
  `~/.openclaw/workspace-rk/data/pembaca-bank/` (di luar folder skill yang tetap read-only), menguji dengan
  `rk.cjs uji-pembaca <js> <bank>`, lalu `rk.cjs aktifkan-pembaca <js> <bank>`. Pembaca baru dipakai hanya kalau
  saldo berjalan dan total per bulan cocok di semua PDF contoh bank itu; `aktif.json` menyimpan sha256 file saat
  lolos, jadi file yang diubah sesudahnya tidak dipakai sampai diuji ulang. Pembaca tambahan hanya dicoba untuk
  PDF yang tidak dikenali pembaca bawaan. Yang sudah bagus sebaiknya dipindah ke `src/core.js`.

## Bot WhatsApp mandiri (alternatif, tidak dipakai bila ada OpenClaw)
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
Tambahkan fungsi parser baru di `src/core.js` (contoh: `parseBRI(pages)`) yang menghasilkan objek yang sama dengan `parseBNI`/`parseCIMB` (`{ meta, periods, txns }`),
lalu daftarkan di `parse(pages)` berdasarkan teks khas di halaman pertama.
Hasil wajib lolos cek: saldo berjalan per transaksi, total debet/kredit per periode, dan saldo akhir
(isi `period.endBal` kalau PDF mencantumkannya).

## Penting
- Jangan commit PDF atau Excel berisi data nasabah ke repo (sudah diblok di `.gitignore`).
- Kalau repo dibuat publik untuk GitHub Pages, hanya kode yang tampil; data tetap di perangkat pengguna.
