#!/usr/bin/env node
/*
 * Alat skill OpenClaw "rekening-koran".
 *
 *   node rk.cjs proses <file.pdf> [ALL|SME|BB|CONVERT]   PDF -> Excel + ringkasan + data.txt
 *   node rk.cjs daftar                                  rekening yang sudah diproses
 *   node rk.cjs hapus <folder|semua>                    hapus data rekening
 *   node rk.cjs bersihkan [hari]                        hapus data yang lebih tua dari N hari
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
const { processPdf, resultTypeFrom, statementText } = require('../lib/rk-node.js');

// Default: <workspace>/data/rekening-koran, workspace = 3 tingkat di atas file ini (skills/rekening-koran/scripts).
const DATA_DIR = process.env.RK_DATA_DIR || path.join(__dirname, '..', '..', '..', 'data', 'rekening-koran');
const MEDIA_DIR = path.resolve(process.env.RK_MEDIA_DIR || path.join(os.homedir(), '.openclaw', 'media'));
const RETENSI_HARI = Number(process.env.RK_RETENSI_HARI ?? 30);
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
    const kind = e && (e.message === 'FORMAT' ? 'FORMAT' : e.name);
    const pesan = kind === 'FORMAT' ? 'Format belum didukung: tabel BNI Transaction Inquiry tidak ditemukan, atau PDF hasil scan/foto.'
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
  // Bersihkan data lama setelah yang baru tersimpan; gagal bersih tidak boleh menggagalkan proses.
  let dibersihkan = 0;
  try { dibersihkan = bersihkanLama(RETENSI_HARI); } catch { /* abaikan */ }
  out({ ok: true, cekCocok: r.ok, folder: dir, excel, kirim, data, transaksi: r.res.txns.length, ringkasan: r.summary, dibersihkan, retensiHari: RETENSI_HARI });
}

function bersihkan(arg) {
  const hari = arg === undefined ? RETENSI_HARI : Number(arg);
  if (!(hari > 0)) return out({ ok: false, error: 'HARI', pesan: 'Jumlah hari harus lebih dari 0 (contoh: bersihkan 30).' });
  out({ ok: true, dihapus: bersihkanLama(hari), hari });
}

function daftar() {
  const rekening = folderData().sort().reverse().map(dir => {
    const ring = path.join(dir, 'ringkasan.txt');
    return { folder: dir, data: path.join(dir, 'data.txt'), ringkasan: fs.existsSync(ring) ? fs.readFileSync(ring, 'utf8').trim() : '' };
  });
  out({ ok: true, rekening });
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

const [cmd, a1, a2] = process.argv.slice(2);
(async () => {
  if (cmd === 'proses') await proses(a1, a2);
  else if (cmd === 'daftar') daftar();
  else if (cmd === 'hapus') hapus(a1);
  else if (cmd === 'bersihkan') bersihkan(a1);
  else out({ ok: false, error: 'PERINTAH', pesan: 'Pakai: proses <pdf> [ALL|SME|BB|CONVERT] | daftar | hapus <folder|semua> | bersihkan [hari]' });
})().catch(e => { out({ ok: false, error: 'ERROR', pesan: String(e && e.message || e) }); process.exitCode = 1; });
