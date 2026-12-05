# Proposal RSME (Word) – cara menyusun

Panduan ini dipakai saat pemilik bot minta "buat proposal" / "isi template proposal".
Hasilnya file Word dari template **Standard Penyajian Proposal RSME** yang isinya nanti
disalin RO ke LOSCUBES per bagian. Pola di bawah diambil dari proposal yang sudah disetujui
komite; ikuti gaya dan urutannya, **jangan menyalin data debitur lain**.

## 1. Alur kerja

1. Template: `rk simpan-proposal <docx>` (sekali, kalau pemilik mengirim template baru).
2. Kumpulkan bahan: hasil `isi-template` (sheet ST/AK: kewajiban, DSR, WCN, setoran tunai),
   `data.txt` rekening, ringkasan SLIK, taksasi/laporan penilaian, dan info dari pemilik
   (hasil kunjungan, wawancara). Yang tidak diketahui ditulis `[ISI]`, jangan dikarang.
3. `rk peta-proposal` → daftar nomor tabel + isi selnya dan teks paragraf template.
4. Tulis konten JSON (format di bagian 4) ke file di folder kerja, lalu
   `rk isi-proposal <konten.json> --nama "Proposal RSME - <nama debitur>"`.
   Kirim `kirim` ke pemilik. Laporkan `laporan.tidakKetemu` kalau tidak kosong.
5. Revisi: ambil `konten.json` dari folder hasil sebelumnya (`konten` di output), ubah
   bagian yang diminta, jalankan `isi-proposal` lagi. Jangan menulis ulang dari nol.

## 2. Gaya penulisan

- Bahasa laporan bank, singkat dan per poin. Tiap poin utama diawali `❖ `, rincian `- `,
  urutan `1. 2. 3.`, butir kesimpulan `✓ `. Narasi panjang hanya di Call Report, Informasi
  Usaha dan Informasi Produk (2–5 paragraf pendek).
- Angka: `IDR. 6.200 juta`, `Rp. 3.079.300.000,-` atau `Rp 4.379,6 jt` – konsisten dalam satu
  bagian. Persen dengan koma: `72,19%`. Tanggal `dd/mm/yyyy`. Rasio `3,55 kali` / `5,97x`.
- Sebut sumber angka: "berdasarkan hasil interview", "laporan piutang per Juni 2026 dari cadeb",
  "berdasarkan SLIK", "hasil taksasi tgl ...".
- Istilah yang dipakai komite: cadeb (calon debitur), key person, jatem (jatuh tempo),
  OS (outstanding), coll 1 lancar, PRK, PB, take over, top up, FACC/SCCR, HT, WCN, DSR.
- Bagian yang tidak relevan: tulis `N/A` (mis. Informasi Obligor tanpa obligor, Lokasi cabang)
  atau hapus tabelnya (pembelian properti, kontraktor, perpanjangan untuk debitur baru).
- Semua teks panduan template (sorotan kuning, huruf merah/abu-abu, `[ pilih yang sesuai ]`)
  harus hilang: pakai `"bersihkan": true`.

## 3. Isi per bagian (pola dari proposal yang disetujui)

**INFORMASI HASIL SLIK CHECKING**
- `❖ Tanggal SLIK Checking dilakukan : dd/mm/yyyy`
- `❖ Berdasarkan SLIK Checking, seluruh fasilitas debitur dan pihak terkait, dalam 12 bulan terakhir, dengan kolektibilitas lancar.`
- Per orang/badan: `❖ Nama (Jabatan / hubungan) → Coll 1 lancar` lalu per fasilitas
  `- Fasilitas PRK <Bank>, Limit IDR. 7.000 juta dan OS IDR. 6.209 juta (Jatem Tgl 19/05/2027)`.
  Fasilitas lunas: `kondisi lunas di tgl ... dengan historis pembayaran lancar coll 1`.
- Pasangan tanpa data: `Data tidak ditemukan (belum ada historis pinjaman)`.
- Tabel Historical Tunggakan/DPD/Restrukturisasi diisi kalau ada (fasilitas, nama, kolek, bulan,
  nilai & lama), lalu penjelasan dan status sekarang (mis. sudah lunas, bukan pihak terkait).
  Kalau tidak ada: `❖ Historical Tunggakan/ DPD / Restrukturisasi - Debitur & Pihak Terkait : N/A` dan hapus baris tabelnya.

**INFORMASI OBLIGOR**
- `❖ Hubungan debitur & group :` lalu siapa saja (nama, jabatan, plafon, kegunaan, tgl akad).
- Kalau ada usaha lain pengurus: tabel susunan pengurus/saham dan kalimat
  "dijalankan sepenuhnya oleh ... dan tidak ada keterkaitan keuangan antara cadeb dan obligor"
  (hanya kalau memang begitu; kalau rekening menunjukkan transaksi antar grup, sebutkan).
- `❖ Total Limit Group & Debitur Rp. ...` dan `❖ Jaminan yang diparipasu : N/A` (atau rinciannya).
- Tanpa obligor: `❖ N/A`.

**TUJUAN PENGAJUAN**
- `❖ Pengajuan fasilitas : Baru, limit PRK IDR. 6.200 juta dengan jangka waktu 12 bulan.`
  (beberapa fasilitas: daftar 1., 2.).
- `❖ Fasilitas yang diajukan terkait : Take over fasilitas <jenis> di Bank X sebesar IDR. ... sekaligus penambahan sebesar IDR. ..., untuk membiayai seluruh piutang dagang dan persediaan barang dagang debitur.`
- Alasan penambahan dengan bukti: kenaikan kebutuhan modal kerja, utilisasi fasilitas existing
  (rata-rata %), omset, perluasan usaha.
- `❖ Penjelasan Fasilitas Eksisting` (bank lain: plafon, utilisasi rata-rata 6 bulan).
- `❖ Keterangan :` a. biaya dan pricing subject to approval pejabat berwenang; b. biaya yang
  dibebankan (BAK, custodi, advisory fee take over / top up, taksasi) – angka biaya `[ISI]`
  kalau belum diberikan pemilik.
- `❖ Penyimpangan / deviasi yang diajukan` (mis. porsi pembiayaan bank > 80% WCN, negative list
  collateral, TBO dokumen) masing-masing dengan `Justifikasi :` berupa poin angka
  (DSR, DSR pengendapan, utilisasi, FACC, proyeksi omset, SLIK lancar).

**JAMINAN** (kolom catatan jaminan)
- Tabel Jaminan | Kondisi | Digunakan oleh | Digunakan sebagai.
- Hasil kunjungan jaminan per sertifikat (poin): jenis & luas, lokasi dan lingkungan
  (marketable), kondisi bangunan, akses/lebar jalan, banjir, IMB/PBG (nomor & peruntukan).
- `SKMHT / APHT Peringkat I yang akan dipasang pada jaminan SHM No. ... sebesar IDR. ...`
  (umumnya 125% dari plafon), `HT Coverage 125%`, `FACC : ...%`.
- Take over: tabel Sebagian/Seluruh jaminan bank asal + keterangan; bandingkan nilai agunan di
  bank asal (SLIK) vs nilai MBI; kalau naik > 10% jelaskan (umur penilaian lama, bangunan
  bertambah, harga tanah kawasan naik).
- Kalau coverage tipis (< ±110%) atau ada negative list: `Justifikasi terkait rasio agunan ...`
  (agunan marketable, lokasi berkembang, moral obligation / track record baik).

**INFORMASI KUNJUNGAN & USAHA**
- Tabel kunjungan (hari, tanggal, lokasi, alamat, bertemu dengan + jabatan).
- Tabel detail usaha: sejak tahun (dan berapa tahun), bidang usaha, key person (umur, sejak kapan,
  riwayat izin/NIB), lokasi usaha = SIUP, alamat (boleh ditambah keunggulan lokasi per poin),
  status kepemilikan, cabang, jumlah karyawan, ekspansi.
- Pengurus & pemegang saham + `❖ Hubungan Pengurus & Pemegang Saham : Usaha Keluarga` dan
  hubungannya, akta pendirian/perubahan terakhir, suksesor.
- Informasi produk: jenis/merk barang, wilayah pemasaran, alasan permintaan stabil; bahan baku
  (usaha dagang: "tidak melakukan proses produksi"); proses usaha beli → simpan → jual → tagih.
- Tabel asal produk / metode bayar supplier / orientasi penjualan / kategori & metode bayar buyer
  (persen + TOP hari). TOP buyer bisa diturunkan: `ARDOH = AR / Sales × 30`, `TOP = ARDOH / % kredit`.
- Internal & internet checking: tiga ✓ (track record positif; tidak DHN/Blacklist/...; tidak ada
  informasi negatif). Kalau ada berita negatif, tulis apa adanya dan penyelesaiannya.
- Call report (narasi): siapa berkunjung kapan, bertemu siapa, maksud pengajuan, hasil observasi
  (stok, operasional), fasilitas existing dan utilisasinya, kesimpulan kebutuhan modal kerja.
  Kunjungan kedua (mis. penilaian agunan) ditulis paragraf sendiri.
- Surrounding checking: lingkungan usaha, wawancara karyawan/tetangga, pihak yang melakukan.
- Trade checking: 3 buyer + 3 supplier dari rekening (nama, % sales/COGS, frekuensi, nominal per
  bulan dari mutasi); TOP, hubungan sejak, contact person, no telp, karakter = `[ISI]` sampai
  pemilik memberi hasil telepon. Jangan mengisi "Tidak ada informasi negatif" sebelum ditelepon.

**INFORMASI KEUANGAN**
- Tabel interview / LK inhouse / audited (Yes/No).
- `1. Yang dijadikan acuan adalah interview` lalu per variabel dengan sumber:
  omset (interview vs mutasi kredit = % pencerminan), ARDOH (posisi piutang per tgl ...),
  INVDOH (posisi stok per tgl ...), APDOH (pembayaran ke supplier), AEDOH dan SGA.

**ANALISA REKENING KORAN**
- Periode, rata-rata mutasi kredit (setelah netting), pencerminan sales.
- Penjelasan (poin): mengapa tidak 100% (tunai/pembayaran langsung ke supplier), pembayaran buyer
  & supplier terverifikasi di mutasi, rekening yang dilampirkan, utilisasi fasilitas,
  pembayaran kewajiban lancar, ada/tidak OD dan tolakan kliring.
- Top 3 supplier & buyer (nama saja + jenis barang bila tahu).
- Transaksi red alert: satu blok per kejadian – `Transaksi terkait/ terjadi karena ...`,
  `Tgl ...`, `Mutasi kredit/debet sebesar Rp ...`, `Penjelasan : ...`. Setoran tunai > Rp 300 jt,
  transfer ke/dari pengurus atau grup, pencairan pinjaman yang ditarik pengurus, OD.
  Penjelasan debitur yang belum ada → `[ISI]`.
- Setoran tunai: `Setoran tunai rata-rata x% dari total mutasi kredit (< 30%) -> tidak dilakukan
  worstcase` atau (> 30%) jelaskan kenapa tetap dihitung sebagai omset; `Perhitungan netting rekening
  koran telah memperhitungkan setoran tunai`.

**PERHITUNGAN TOTAL KEWAJIBAN & KESIMPULAN**
- Tabel kewajiban sama persis dengan sheet AK (atas nama, bank, fasilitas, plafon/baki, bunga,
  pokok, total; juta). Tambah baris dengan `klonBaris` kalau lebih dari 2.
- Poin asumsi: `❖ Asumsi bunga untuk menghitung kewajiban debitur di Maybank Indonesia: PRK 8,5%`,
  lalu bunga bank lain per fasilitas dan tanggal debet cicilan bila ada.
- Tabel kesimpulan: Baru/Top Up/Renewal, sesuai WCN (Yes kalau total KMK ≤ WCN), DSR sesuai PDA,
  WCN, total KMK, bank financing %, DSR proforma, DSR pengendapan; lalu justifikasi bila ada
  yang di luar batas.

## 4. Format konten JSON

```json
{
  "bersihkan": true,
  "hapusTabel": [7, 8, 27, 28, 29],
  "tabel": [
    { "no": 30, "klonBaris": [2, 2], "sel": { "2,1": "PT ABC", "2,4": "6.200,00", "6,3": "161,93" } },
    { "no": 9, "sel": { "1,0": "SHM No. 123", "1,1": "Dihuni serta terawat" }, "hapusBaris": [2, 3] }
  ],
  "paragraf": [
    { "cari": "Tanggal SLIK Checking dilakukan", "isi": "❖ Tanggal SLIK Checking dilakukan : 02/12/2026" },
    { "cari": "Berdasarkan SLIK Checking, seluruh", "isi": ["❖ Berdasarkan SLIK ...", "❖ Budi (Direktur) → Coll 1 lancar", "- Fasilitas ..."] },
    { "cari": "KHUSUS KONTRAKTOR", "isi": null }
  ]
}
```

- `tabel[].no` = nomor dari `peta-proposal` (nomor asli template, dihitung sebelum ada yang dihapus).
- `sel` kunci `"baris,kolom"` mulai 0; nilai teks atau daftar baris (tiap baris jadi paragraf).
- Urutan per tabel: `klonBaris` → `sel` → `hapusBaris`. `klonBaris: [baris, jumlah]` menyalin baris contoh
  sebelum sel diisi (nomor baris sesudahnya ikut bergeser; `sel` dan `hapusBaris` memakai nomor sesudah klon).
  `hapusBaris` dijalankan terakhir, jadi nomor `sel` tidak terpengaruh baris yang dihapus.
- `paragraf` urut sesuai dokumen; `cari` cukup potongan teks unik; `isi: null` menghapus paragraf.
  Paragraf diganti mewarisi format paragraf template. Kalau paragraf template berbullet: baris yang
  diawali `❖` memakai bullet template (tanda `❖` tidak dobel), baris lain (`- `, `✓`, `a.`, `1.`,
  teks biasa) tanpa bullet dan menjorok sejajar teks. Pakai `"nomor": false` untuk membuang bullet
  di semua baris paragraf itu.
- Baris kosong sisa di akhir kotak dan halaman kosong karena page break dirapikan otomatis.
- Baris `"**...**"` dicetak tebal.
