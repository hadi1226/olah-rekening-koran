#!/usr/bin/env node
/*
 * Alat skill OpenClaw "rekening-koran".
 *
 *   node rk.cjs proses <file.pdf> [ALL|SME|BB|CONVERT]   PDF -> Excel + ringkasan + data.txt
 *   node rk.cjs daftar                                  rekening yang sudah diproses
 *   node rk.cjs hapus <folder|semua>                    hapus data rekening
 *   node rk.cjs bersihkan [hari]                        hapus data yang lebih tua dari N hari
 *   node rk.cjs contoh <pdf> <bank> [keterangan]        simpan PDF format belum didukung sebagai contoh
 *   node rk.cjs daftar-contoh                           jumlah contoh per bank
 *   node rk.cjs simpan-template <file.xlsx>             simpan template "analisa rekening koran" (sheet Bank 1..10)
 *   node rk.cjs isi-template <folder> [folder ...] [--rencana '<json>'] [--bank <bank sendiri>] [--piutang <Rp>] [--stok <Rp>]
 *                                                       isi template: folder rekening ke-1 = Bank 1, dst. (hanya transaksi tanpa
 *                                                       netting); folder SLIK (hasil "proses" PDF SLIK) mengisi tabel kewajiban AK
 *   node rk.cjs simpan-proposal <file.docx>             simpan template Word "Standard Penyajian Proposal RSME"
 *   node rk.cjs peta-proposal                           daftar tabel (nomor, isi sel) dan paragraf template proposal
 *   node rk.cjs isi-proposal <konten.json> [--nama <judul>]  isi template proposal (lihat proposal.md) -> Word
 *   node rk.cjs daftar-pembaca                          pembaca bank tambahan dan statusnya
 *   node rk.cjs uji-pembaca <file.js> <bank>            uji pembaca tambahan ke semua PDF contoh bank itu
 *   node rk.cjs aktifkan-pembaca <file.js> <bank>       uji lalu aktifkan kalau lolos di semua contoh
 *   node rk.cjs nonaktifkan-pembaca <file.js>           berhenti memakai pembaca tambahan
 *
 * Hasil disimpan di $RK_DATA_DIR (default <workspace agen>/data/rekening-koran).
 * Data lebih tua dari $RK_RETENSI_HARI hari (default 30; 0 = mati) dihapus otomatis setiap kali
 * "proses" jalan, beserta PDF masuk dan salinan Excel keluar yang terkait.
 * Output selalu satu baris JSON di stdout supaya mudah dibaca agen.
 */
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const { bacaSlik, RKS, processPdf, pdfInfo, resultTypeFrom, statementText, muatPembaca, ujiPembaca, aktifkanPembaca } = require('../lib/rk-node.js');

// Default: <workspace>/data/rekening-koran, workspace = 3 tingkat di atas file ini (skills/rekening-koran/scripts).
const DATA_DIR = process.env.RK_DATA_DIR || path.join(__dirname, '..', '..', '..', 'data', 'rekening-koran');
const MEDIA_DIR = path.resolve(process.env.RK_MEDIA_DIR || path.join(os.homedir(), '.openclaw', 'media'));
const RETENSI_HARI = Number(process.env.RK_RETENSI_HARI ?? 30);
// Pembaca bank tambahan buatan agen (di luar folder skill). Hanya yang lolos cek saldo yang dimuat.
const PEMBACA_DIR = path.resolve(process.env.RK_PEMBACA_DIR || path.join(DATA_DIR, '..', 'pembaca-bank'));
const PEMBACA = muatPembaca(PEMBACA_DIR);
const out = o => { process.stdout.write(JSON.stringify(o) + '\n'); };
const p2 = n => String(n).padStart(2, '0');
const DAY = 24 * 60 * 60 * 1000;

// File media (PDF masuk, Excel keluar) hanya boleh dihapus kalau memang di dalam folder media OpenClaw.
const diMedia = f => { const r = path.relative(MEDIA_DIR, path.resolve(f)); return !!r && !r.startsWith('..') && !path.isAbsolute(r); };

// Hapus satu folder hasil beserta PDF masuk dan salinan Excel keluar yang tercatat di sumber.json.
function hapusFolder(dir) {
  try {
    const s = JSON.parse(fs.readFileSync(path.join(dir, 'sumber.json'), 'utf8'));
    for (const f of [s.pdf, s.kirim]) if (f && diMedia(f)) fs.rmSync(f, { force: true });
  } catch { /* folder lama tanpa sumber.json */ }
  fs.rmSync(dir, { recursive: true, force: true });
}

// Umur folder dari namanya (YYYYMMDD-HHMMSS-...), cadangan: waktu ubah folder.
function waktuFolder(dir) {
  const m = /^(\d{4})(\d{2})(\d{2})-(\d{2})(\d{2})(\d{2})-/.exec(path.basename(dir));
  return m ? new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5], +m[6]).getTime() : fs.statSync(dir).mtimeMs;
}

function folderData() {
  if (!fs.existsSync(DATA_DIR)) return [];
  return fs.readdirSync(DATA_DIR, { withFileTypes: true }).filter(x => x.isDirectory() && !x.name.startsWith('.')).map(x => path.join(DATA_DIR, x.name));
}

function bersihkanLama(hari) {
  if (!(hari > 0)) return 0;
  const batas = Date.now() - hari * DAY;
  const lama = folderData().filter(d => waktuFolder(d) < batas);
  lama.forEach(hapusFolder);
  return lama.length;
}

// Salin Excel ke folder outbound OpenClaw untuk dikirim lewat MEDIA:, tanpa menimpa file lain.
function salinKeluar(excel, fileName) {
  const outDir = path.join(MEDIA_DIR, 'outbound');
  fs.mkdirSync(outDir, { recursive: true });
  const ext = path.extname(fileName), base = fileName.slice(0, -ext.length || undefined);
  let dest = path.join(outDir, fileName);
  for (let i = 2; fs.existsSync(dest); i++) dest = path.join(outDir, `${base} (${i})${ext}`);
  fs.copyFileSync(excel, dest);
  return dest;
}

function slug(name) {
  return (name.replace(/\.pdf$/i, '') || 'rekening').replace(/[^\w\-]+/g, '-').replace(/-+/g, '-').replace(/^-|-$/g, '').slice(0, 60) || 'rekening';
}

async function proses(pdfPath, typeArg) {
  if (!pdfPath || !fs.existsSync(pdfPath)) return out({ ok: false, error: 'FILE_TIDAK_ADA', pesan: 'File PDF tidak ditemukan: ' + pdfPath });
  const name = path.basename(pdfPath);
  const rt = resultTypeFrom(typeArg);
  let r;
  try {
    r = await processPdf(fs.readFileSync(pdfPath), name, rt);
  } catch (e) {
    let kind = e && (e.message === 'FORMAT' ? 'FORMAT' : e.name);
    // Bukan rekening koran: mungkin SLIK OJK (untuk tabel kewajiban sheet AK).
    if (kind === 'FORMAT') {
      let sl = null;
      try { sl = await bacaSlik(fs.readFileSync(pdfPath)); } catch { /* bukan SLIK */ }
      if (sl) return simpanSlik(pdfPath, name, sl);
    }
    // Bedakan PDF bank/format lain (bisa dijadikan contoh) dari PDF hasil scan (tidak bisa dibaca sama sekali).
    if (kind === 'FORMAT') {
      try { if (!(await pdfInfo(fs.readFileSync(pdfPath))).adaTeks) kind = 'SCAN'; } catch { /* tetap FORMAT */ }
    }
    const pesan = kind === 'FORMAT' ? 'Format belum didukung: bukan rekening koran BNI Transaction Inquiry, CIMB Niaga Account Statement, Bank Index Mutasi Rekening, BCA Laporan Mutasi Rekening, atau bank dari pembaca tambahan yang aktif. Bisa disimpan sebagai contoh format bank baru.'
      : kind === 'SCAN' ? 'PDF ini hasil scan/foto (tidak ada teks), jadi tidak bisa dibaca. Unduh ulang PDF asli dari internet banking.'
      : kind === 'PasswordException' ? 'PDF dikunci kata sandi. Minta pengirim membuka kuncinya dulu.'
      : kind === 'InvalidPDFException' ? 'File PDF rusak atau tidak lengkap.'
      : 'Gagal memproses PDF: ' + (e && e.message || e);
    return out({ ok: false, error: kind || 'ERROR', pesan });
  }
  const d = new Date();
  const dir = path.join(DATA_DIR, `${d.getFullYear()}${p2(d.getMonth() + 1)}${p2(d.getDate())}-${p2(d.getHours())}${p2(d.getMinutes())}${p2(d.getSeconds())}-${slug(name)}`);
  fs.mkdirSync(dir, { recursive: true });
  // Workspace OpenClaw adalah repo git: data nasabah tidak boleh ikut ter-commit.
  const gi = path.join(DATA_DIR, '.gitignore');
  if (!fs.existsSync(gi)) fs.writeFileSync(gi, '# Data rekening nasabah: jangan di-commit\n*\n');
  const excel = path.join(dir, r.fileName);
  const data = path.join(dir, 'data.txt');
  fs.writeFileSync(excel, r.xlsx);
  fs.writeFileSync(data, statementText(r.res, name) + '\n');
  fs.writeFileSync(path.join(dir, 'ringkasan.txt'), r.summary + '\n');
  const kirim = salinKeluar(excel, r.fileName);
  fs.writeFileSync(path.join(dir, 'sumber.json'), JSON.stringify({ pdf: path.resolve(pdfPath), kirim }) + '\n');
  // Data lengkap (termasuk tanda netting) untuk "isi-template".
  fs.writeFileSync(path.join(dir, 'res.json'), JSON.stringify(r.res));
  // Bersihkan data lama setelah yang baru tersimpan; gagal bersih tidak boleh menggagalkan proses.
  let dibersihkan = 0;
  try { dibersihkan = bersihkanLama(RETENSI_HARI); } catch { /* abaikan */ }
  out({ ok: true, cekCocok: r.ok, folder: dir, excel, kirim, data, transaksi: r.res.txns.length, ringkasan: r.summary, dibersihkan, retensiHari: RETENSI_HARI });
}

function folderBaru(name) {
  const d = new Date();
  const dir = path.join(DATA_DIR, `${d.getFullYear()}${p2(d.getMonth() + 1)}${p2(d.getDate())}-${p2(d.getHours())}${p2(d.getMinutes())}${p2(d.getSeconds())}-${slug(name)}`);
  fs.mkdirSync(dir, { recursive: true });
  const gi = path.join(DATA_DIR, '.gitignore');
  if (!fs.existsSync(gi)) fs.writeFileSync(gi, '# Data rekening nasabah: jangan di-commit\n*\n');
  return dir;
}

// SLIK disimpan seperti rekening (ikut retensi dan "hapus"), tanpa Excel: dipakai "isi-template" untuk sheet AK.
function simpanSlik(pdfPath, name, sl) {
  const dir = folderBaru('slik-' + name);
  fs.writeFileSync(path.join(dir, 'slik.json'), JSON.stringify(sl.slik));
  fs.writeFileSync(path.join(dir, 'ringkasan.txt'), sl.ringkasan + '\n');
  fs.writeFileSync(path.join(dir, 'sumber.json'), JSON.stringify({ pdf: path.resolve(pdfPath) }) + '\n');
  let dibersihkan = 0;
  try { dibersihkan = bersihkanLama(RETENSI_HARI); } catch { /* abaikan */ }
  const s = sl.slik;
  out({ ok: s.cek.cocok, jenis: 'SLIK', folder: dir, debitur: s.debitur, posisi: s.posisi, fasilitasAktif: s.fasilitas.filter(f => f.aktif).length,
    cek: s.cek, ringkasan: sl.ringkasan, pesan: s.cek.cocok ? 'SLIK terbaca; pakai folder ini di isi-template untuk tabel kewajiban sheet AK.' : 'Jumlah baki debet tidak cocok dengan ringkasan SLIK; jangan dipakai sebelum dicek.', dibersihkan });
}

// Contoh PDF format bank yang belum didukung, untuk dibuatkan parser nanti. Tidak ikut retensi otomatis.
function contohDir() {
  const dir = path.resolve(process.env.RK_CONTOH_DIR || path.join(DATA_DIR, '..', 'contoh-format'));
  fs.mkdirSync(dir, { recursive: true });
  const gi = path.join(dir, '.gitignore');
  if (!fs.existsSync(gi)) fs.writeFileSync(gi, '# Contoh PDF rekening nasabah: jangan di-commit\n*\n');
  return dir;
}

async function contoh(pdfPath, bank, ...ket) {
  if (!pdfPath || !fs.existsSync(pdfPath)) return out({ ok: false, error: 'FILE_TIDAK_ADA', pesan: 'File PDF tidak ditemukan: ' + pdfPath });
  const b = String(bank || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 30);
  if (!b) return out({ ok: false, error: 'BANK_KOSONG', pesan: 'Sebutkan nama bank, contoh: contoh <pdf> bri "e-statement"' });
  const buf = fs.readFileSync(pdfPath);
  let info;
  try { info = await pdfInfo(buf); } catch (e) { return out({ ok: false, error: 'PDF_RUSAK', pesan: 'PDF tidak bisa dibuka: ' + (e && e.message || e) }); }
  if (!info.adaTeks) return out({ ok: false, error: 'SCAN', pesan: 'PDF ini hasil scan/foto (tidak ada teks), tidak berguna sebagai contoh. Kirim PDF asli dari internet banking.' });
  const hash = require('crypto').createHash('sha256').update(buf).digest('hex');
  const root = contohDir(), dir = path.join(root, b);
  fs.mkdirSync(dir, { recursive: true });
  const ada = fs.readdirSync(dir).filter(f => f.endsWith('.json')).find(f => { try { return JSON.parse(fs.readFileSync(path.join(dir, f), 'utf8')).sha256 === hash; } catch { return false; } });
  if (ada) return out({ ok: true, duplikat: true, bank: b, pesan: 'PDF yang sama sudah tersimpan sebagai contoh ' + b + '.', jumlahContoh: fs.readdirSync(dir).filter(f => f.endsWith('.pdf')).length });
  const d = new Date();
  const base = `${d.getFullYear()}${p2(d.getMonth() + 1)}${p2(d.getDate())}-${p2(d.getHours())}${p2(d.getMinutes())}${p2(d.getSeconds())}-${slug(path.basename(pdfPath))}`;
  fs.writeFileSync(path.join(dir, base + '.pdf'), buf);
  fs.writeFileSync(path.join(dir, base + '.json'), JSON.stringify({ bank: b, keterangan: ket.join(' '), namaAsli: path.basename(pdfPath), halaman: info.halaman, disimpan: d.toISOString(), sha256: hash }, null, 1) + '\n');
  out({ ok: true, bank: b, halaman: info.halaman, jumlahContoh: fs.readdirSync(dir).filter(f => f.endsWith('.pdf')).length });
}

function daftarContoh() {
  const root = contohDir();
  const bank = fs.readdirSync(root, { withFileTypes: true }).filter(x => x.isDirectory()).map(x => {
    const pdf = fs.readdirSync(path.join(root, x.name)).filter(f => f.endsWith('.pdf'));
    return { bank: x.name, jumlah: pdf.length };
  });
  out({ ok: true, folder: root, bank });
}

function bersihkan(arg) {
  const hari = arg === undefined ? RETENSI_HARI : Number(arg);
  if (!(hari > 0)) return out({ ok: false, error: 'HARI', pesan: 'Jumlah hari harus lebih dari 0 (contoh: bersihkan 30).' });
  out({ ok: true, dihapus: bersihkanLama(hari), hari });
}

function daftar() {
  const all = folderData().sort().reverse(), isTpl = d => /-(template-analisa|proposal)$/.test(d);
  const isSlik = d => fs.existsSync(path.join(d, 'slik.json'));
  const ring = dir => { const f = path.join(dir, 'ringkasan.txt'); return fs.existsSync(f) ? fs.readFileSync(f, 'utf8').trim() : ''; };
  const rekening = all.filter(d => !isTpl(d) && !isSlik(d)).map(dir => ({ folder: dir, data: path.join(dir, 'data.txt'), bisaTemplate: fs.existsSync(path.join(dir, 'res.json')), ringkasan: ring(dir) }));
  const slik = all.filter(isSlik).map(dir => ({ folder: dir, ringkasan: ring(dir) }));
  // Hasil "isi-template" sebelumnya (berisi data beberapa rekening; ikut retensi dan "hapus").
  const templateTerisi = all.filter(isTpl);
  out({ ok: true, rekening, slik, templateTerisi, adaTemplate: fs.existsSync(TEMPLATE()), adaTemplateProposal: fs.existsSync(TEMPLATE_PROPOSAL()) });
}

function hapus(target) {
  if (!target) return out({ ok: false, error: 'TARGET_KOSONG', pesan: 'Sebutkan folder atau "semua".' });
  const root = path.resolve(DATA_DIR);
  const dirs = target === 'semua'
    ? (fs.existsSync(root) ? fs.readdirSync(root).filter(f => !f.startsWith('.')).map(f => path.join(root, f)) : [])
    : [path.resolve(target.includes(path.sep) || target.includes('/') ? target : path.join(root, target))];
  for (const d of dirs) {
    // Pengaman: hanya boleh menghapus di dalam folder data rekening koran.
    if (path.dirname(d) !== root) return out({ ok: false, error: 'DI_LUAR_FOLDER', pesan: 'Hanya folder di dalam ' + root + ' yang boleh dihapus.' });
  }
  dirs.forEach(hapusFolder);
  out({ ok: true, dihapus: dirs.length });
}

/* ---------- template analisa rekening koran ---------- */
// Template menyimpan data debitur lain (sheet AK/ST): disimpan di folder data sendiri, diblok git.
function templateDir() {
  const dir = path.resolve(process.env.RK_TEMPLATE_DIR || path.join(DATA_DIR, '..', 'template-analisa'));
  fs.mkdirSync(dir, { recursive: true });
  const gi = path.join(dir, '.gitignore');
  if (!fs.existsSync(gi)) fs.writeFileSync(gi, '# Template berisi data debitur: jangan di-commit\n*\n');
  return dir;
}
const TEMPLATE = () => path.join(templateDir(), 'template.xlsx');

async function simpanTemplate(xlsx) {
  if (!xlsx || !fs.existsSync(xlsx)) return out({ ok: false, error: 'FILE_TIDAK_ADA', pesan: 'File template tidak ditemukan: ' + xlsx });
  const JSZip = require('jszip'), buf = fs.readFileSync(xlsx);
  let names = [];
  try {
    const zip = await JSZip.loadAsync(buf);
    names = ((await zip.file('xl/workbook.xml').async('string')).match(/<sheet\b[^>]*\bname="([^"]+)"/g) || []).map(s => /name="([^"]+)"/.exec(s)[1]);
  } catch { return out({ ok: false, error: 'BUKAN_XLSX', pesan: 'File ini bukan Excel .xlsx yang bisa dibaca.' }); }
  const bank = names.filter(n => /^Bank \d+$/.test(n));
  if (!bank.includes('Bank 1')) return out({ ok: false, error: 'TEMPLATE', pesan: 'Ini bukan template analisa: sheet "Bank 1" tidak ada.' });
  fs.copyFileSync(xlsx, TEMPLATE());
  out({ ok: true, template: TEMPLATE(), sheetBank: bank.length, namaAsli: path.basename(xlsx) });
}

// Rencana fasilitas (JSON satu objek atau array): { atasNama, bank, fasilitas, plafon (Rp), bunga (%), tenor (bulan), angsuran, takeover }
function bacaRencana(teks) {
  if (!teks) return [];
  let r;
  try { r = JSON.parse(teks); } catch { throw new Error('RENCANA'); }
  r = Array.isArray(r) ? r : [r];
  r.forEach(x => { if (!x || !(Number(x.plafon) > 0)) throw new Error('RENCANA'); x.plafon = Number(x.plafon); if (x.bunga != null) x.bunga = Number(x.bunga); if (x.tenor != null) x.tenor = Number(x.tenor); });
  return r;
}

async function isiTemplate(args) {
  const folders = [], opt = {};
  for (let i = 0; i < args.length; i++) {
    if (['--rencana', '--bank', '--piutang', '--stok'].includes(args[i])) opt[args[i].slice(2)] = args[++i];
    else folders.push(args[i]);
  }
  let rencana;
  try { rencana = bacaRencana(opt.rencana); }
  catch { return out({ ok: false, error: 'RENCANA', pesan: 'Format --rencana salah. Contoh: {"atasNama":"PT ABC","bank":"Maybank","fasilitas":"PRK","plafon":6200000000,"bunga":8.5,"tenor":12,"takeover":"BNI"}' }); }
  if (!fs.existsSync(TEMPLATE())) return out({ ok: false, error: 'BELUM_ADA_TEMPLATE', pesan: 'Template belum disimpan. Kirim file template analisa (.xlsx) dulu.' });
  if (!folders.length) return out({ ok: false, error: 'FOLDER_KOSONG', pesan: 'Sebutkan folder rekening (lihat "daftar"); urutan = Bank 1, Bank 2, ...' });
  const root = path.resolve(DATA_DIR), list = [], dipakai = [], sliks = [];
  for (const f of folders) {
    const d = path.resolve(f.includes('/') ? f : path.join(root, f));
    if (path.dirname(d) !== root || !fs.existsSync(d)) return out({ ok: false, error: 'FOLDER', pesan: 'Folder rekening tidak ditemukan: ' + f });
    const sj = path.join(d, 'slik.json');
    if (fs.existsSync(sj)) {
      const s = JSON.parse(fs.readFileSync(sj, 'utf8'));
      if (!s.cek || !s.cek.cocok) return out({ ok: false, error: 'SLIK_TIDAK_COCOK', pesan: 'SLIK ' + path.basename(d) + ' tidak lolos cek ringkasan; tidak dipakai.' });
      sliks.push(s); dipakai.push(path.basename(d)); continue;
    }
    const rj = path.join(d, 'res.json');
    if (!fs.existsSync(rj)) return out({ ok: false, error: 'PROSES_ULANG', pesan: 'Rekening ' + path.basename(d) + ' diproses sebelum fitur template ada; kirim ulang PDF-nya.' });
    list.push(JSON.parse(fs.readFileSync(rj, 'utf8'))); dipakai.push(path.basename(d));
  }
  const RKT = require('../lib/template-fill.js');
  let r;
  if (!list.length) return out({ ok: false, error: 'FOLDER_KOSONG', pesan: 'Sebutkan minimal satu folder rekening koran (SLIK saja tidak cukup).' });
  if (rencana.length && !sliks.length) return out({ ok: false, error: 'TANPA_SLIK', pesan: 'Rencana fasilitas butuh folder SLIK (tabel kewajiban AK).' });
  const kewajiban = sliks.length ? RKS.kewajiban(sliks, { bankSendiri: opt.bank, rencana }) : null;
  // Posisi piutang dan persediaan (Rp) untuk ARDOH/INVDOH di sheet AK; boleh pakai titik ribuan / ",-".
  const rupiah = v => v == null ? null : Number(String(v).trim().replace(/,(-|\d{1,2})?$/, '').replace(/[^\d]/g, '')) || null;
  const keuangan = { piutang: rupiah(opt.piutang), stok: rupiah(opt.stok) };
  if ((opt.piutang && !keuangan.piutang) || (opt.stok && !keuangan.stok)) return out({ ok: false, error: 'ANGKA', pesan: 'Angka --piutang / --stok tidak terbaca. Contoh: --piutang 12375041765 --stok 8713762894' });
  try { r = await RKT.fill(require('jszip'), fs.readFileSync(TEMPLATE()), list, { type: 'nodebuffer', kewajiban, keuangan }); }
  catch (e) {
    const m = String(e && e.message || e);
    if (m === 'TEMPLATE') return out({ ok: false, error: 'TEMPLATE', pesan: 'Template tersimpan rusak atau bukan template analisa; kirim ulang templatenya.' });
    if (/^KEPENUHAN:/.test(m)) { const [, bln, sisi, n] = m.split(':'); return out({ ok: false, error: 'KEPENUHAN', pesan: `${bln}: ${n} transaksi ${sisi} setelah netting, template hanya ${RKT.MUT_ROWS} baris per bulan.` }); }
    throw e;
  }
  // Hasil disimpan seperti hasil proses (ikut retensi), lalu disalin ke outbound untuk dikirim.
  const d = new Date();
  const dir = path.join(DATA_DIR, `${d.getFullYear()}${p2(d.getMonth() + 1)}${p2(d.getDate())}-${p2(d.getHours())}${p2(d.getMinutes())}${p2(d.getSeconds())}-template-analisa`);
  fs.mkdirSync(dir, { recursive: true });
  const name = `analisa rekening koran ${p2(d.getDate())}-${p2(d.getMonth() + 1)}-${d.getFullYear()}.xlsx`, file = path.join(dir, name);
  fs.writeFileSync(file, r.data);
  const kirim = salinKeluar(file, name);
  fs.writeFileSync(path.join(dir, 'sumber.json'), JSON.stringify({ kirim, dari: dipakai }) + '\n');
  out({ ok: true, excel: file, kirim, laporan: r.laporan, setoranTunai: r.st, kewajibanAK: r.ak, peringatan: r.peringatan });
}

/* ---------- proposal Word (Standard Penyajian Proposal RSME) ---------- */
// Template Word disimpan terpisah (dokumen internal bank): diblok git seperti template analisa.
const TEMPLATE_PROPOSAL = () => path.join(templateDir(), 'proposal.docx');

async function simpanProposal(docx) {
  if (!docx || !fs.existsSync(docx)) return out({ ok: false, error: 'FILE_TIDAK_ADA', pesan: 'File template proposal tidak ditemukan: ' + docx });
  const RKP = require('../lib/proposal-fill.js');
  let p;
  try { p = await RKP.peta(require('jszip'), fs.readFileSync(docx)); } catch { return out({ ok: false, error: 'BUKAN_DOCX', pesan: 'File ini bukan Word .docx yang bisa dibaca.' }); }
  if (!p.paragraf.some(t => /INFORMASI HASIL SLIK CHECKING/.test(t))) return out({ ok: false, error: 'TEMPLATE', pesan: 'Ini bukan template Standard Penyajian Proposal: bagian "INFORMASI HASIL SLIK CHECKING" tidak ada.' });
  fs.copyFileSync(docx, TEMPLATE_PROPOSAL());
  out({ ok: true, template: TEMPLATE_PROPOSAL(), jumlahTabel: p.tabel.length, namaAsli: path.basename(docx) });
}

async function petaProposal() {
  if (!fs.existsSync(TEMPLATE_PROPOSAL())) return out({ ok: false, error: 'BELUM_ADA_TEMPLATE', pesan: 'Template proposal belum disimpan. Kirim file Word template-nya dulu.' });
  const p = await require('../lib/proposal-fill.js').peta(require('jszip'), fs.readFileSync(TEMPLATE_PROPOSAL()));
  out(Object.assign({ ok: true, template: TEMPLATE_PROPOSAL() }, p));
}

async function isiProposal(args) {
  let konten = null, nama = null;
  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--nama') nama = args[++i];
    else if (!konten) konten = args[i];
  }
  if (!fs.existsSync(TEMPLATE_PROPOSAL())) return out({ ok: false, error: 'BELUM_ADA_TEMPLATE', pesan: 'Template proposal belum disimpan. Kirim file Word template-nya dulu.' });
  if (!konten || !fs.existsSync(konten)) return out({ ok: false, error: 'FILE_TIDAK_ADA', pesan: 'File konten JSON tidak ditemukan: ' + konten });
  let k;
  try { k = JSON.parse(fs.readFileSync(konten, 'utf8')); } catch (e) { return out({ ok: false, error: 'JSON', pesan: 'Konten bukan JSON yang valid: ' + e.message }); }
  const r = await require('../lib/proposal-fill.js').isi(require('jszip'), fs.readFileSync(TEMPLATE_PROPOSAL()), k);
  const d = new Date();
  const dir = path.join(DATA_DIR, `${d.getFullYear()}${p2(d.getMonth() + 1)}${p2(d.getDate())}-${p2(d.getHours())}${p2(d.getMinutes())}${p2(d.getSeconds())}-proposal`);
  fs.mkdirSync(dir, { recursive: true });
  const bersih = s => String(s).replace(/[\\/:*?"<>|\r\n]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 100);
  const name = (nama ? bersih(nama) : `Proposal RSME ${p2(d.getDate())}-${p2(d.getMonth() + 1)}-${d.getFullYear()}`) + '.docx', file = path.join(dir, name);
  fs.writeFileSync(file, r.data);
  // Konten ikut disimpan supaya revisi berikutnya cukup mengubah sebagian lalu isi ulang.
  fs.copyFileSync(konten, path.join(dir, 'konten.json'));
  const kirim = salinKeluar(file, name);
  fs.writeFileSync(path.join(dir, 'sumber.json'), JSON.stringify({ kirim }) + '\n');
  out({ ok: true, word: file, kirim, konten: path.join(dir, 'konten.json'), laporan: r.laporan });
}

function slugBank(bank) { return String(bank || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 30); }
function pdfContoh(bank) {
  const dir = path.join(contohDir(), slugBank(bank));
  return fs.existsSync(dir) ? fs.readdirSync(dir).filter(f => f.endsWith('.pdf')).sort().map(f => path.join(dir, f)) : [];
}
async function ujiAtauAktifkan(file, bank, aktifkan) {
  if (!file || !fs.existsSync(file)) return out({ ok: false, error: 'FILE_TIDAK_ADA', pesan: 'File pembaca tidak ditemukan: ' + file });
  const pdfs = pdfContoh(bank);
  if (!pdfs.length) return out({ ok: false, error: 'TANPA_CONTOH', pesan: 'Belum ada PDF contoh untuk bank "' + slugBank(bank) + '". Simpan contoh dulu (rk contoh).' });
  fs.mkdirSync(PEMBACA_DIR, { recursive: true });
  const r = aktifkan ? await aktifkanPembaca(PEMBACA_DIR, file, pdfs) : await ujiPembaca(file, pdfs);
  out(Object.assign({ ok: true, folder: PEMBACA_DIR }, r));
}
function nonaktifkan(file) {
  const f = path.join(PEMBACA_DIR, 'aktif.json');
  let a = {}; try { a = JSON.parse(fs.readFileSync(f, 'utf8')); } catch { /* kosong */ }
  const rel = path.relative(PEMBACA_DIR, path.resolve(PEMBACA_DIR, file || ''));
  const ada = !!a[rel]; delete a[rel];
  if (ada) fs.writeFileSync(f, JSON.stringify(a, null, 1) + '\n');
  out({ ok: true, dinonaktifkan: ada, file: rel });
}

const [cmd, a1, a2, ...rest] = process.argv.slice(2);
(async () => {
  if (cmd === 'proses') await proses(a1, a2);
  else if (cmd === 'daftar') daftar();
  else if (cmd === 'hapus') hapus(a1);
  else if (cmd === 'bersihkan') bersihkan(a1);
  else if (cmd === 'contoh') await contoh(a1, a2, ...rest);
  else if (cmd === 'daftar-contoh') daftarContoh();
  else if (cmd === 'simpan-template') await simpanTemplate(a1);
  else if (cmd === 'isi-template') await isiTemplate([a1, a2, ...rest].filter(Boolean));
  else if (cmd === 'simpan-proposal') await simpanProposal(a1);
  else if (cmd === 'peta-proposal') await petaProposal();
  else if (cmd === 'isi-proposal') await isiProposal([a1, a2, ...rest].filter(Boolean));
  else if (cmd === 'daftar-pembaca') out({ ok: true, folder: PEMBACA_DIR, pembaca: PEMBACA, bawaan: ['BNI Transaction Inquiry', 'CIMB Niaga Account Statement', 'Bank Index Mutasi Rekening', 'BCA Laporan Mutasi Rekening'] });
  else if (cmd === 'uji-pembaca') await ujiAtauAktifkan(a1, a2, false);
  else if (cmd === 'aktifkan-pembaca') await ujiAtauAktifkan(a1, a2, true);
  else if (cmd === 'nonaktifkan-pembaca') nonaktifkan(a1);
  else out({ ok: false, error: 'PERINTAH', pesan: 'Pakai: proses <pdf> [ALL|SME|BB|CONVERT] | daftar | hapus <folder|semua> | bersihkan [hari] | contoh <pdf> <bank> [keterangan] | daftar-contoh | simpan-template <xlsx> | isi-template <folder...> | simpan-proposal <docx> | peta-proposal | isi-proposal <konten.json> [--nama <judul>] | daftar-pembaca | uji-pembaca <js> <bank> | aktifkan-pembaca <js> <bank> | nonaktifkan-pembaca <js>' });
})().catch(e => { out({ ok: false, error: 'ERROR', pesan: String(e && e.message || e) }); process.exitCode = 1; });
