#!/usr/bin/env node
/*
 * Alat skill OpenClaw "rekening-koran".
 *
 *   node rk.cjs proses <file.pdf> [ALL|SME|BB|CONVERT]   PDF -> Excel + ringkasan + data.txt
 *   node rk.cjs daftar                                  rekening yang sudah diproses
 *   node rk.cjs hapus <folder|semua>                    hapus data rekening
 *
 * Hasil disimpan di $RK_DATA_DIR (default <workspace agen>/data/rekening-koran).
 * Output selalu satu baris JSON di stdout supaya mudah dibaca agen.
 */
'use strict';
const fs = require('fs');
const os = require('os');
const path = require('path');
const { processPdf, resultTypeFrom, statementText } = require('../lib/rk-node.js');

// Default: <workspace>/data/rekening-koran, workspace = 3 tingkat di atas file ini (skills/rekening-koran/scripts).
const DATA_DIR = process.env.RK_DATA_DIR || path.join(__dirname, '..', '..', '..', 'data', 'rekening-koran');
const out = o => { process.stdout.write(JSON.stringify(o) + '\n'); };
const p2 = n => String(n).padStart(2, '0');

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
  out({ ok: true, cekCocok: r.ok, folder: dir, excel, data, transaksi: r.res.txns.length, ringkasan: r.summary });
}

function daftar() {
  if (!fs.existsSync(DATA_DIR)) return out({ ok: true, rekening: [] });
  const rekening = fs.readdirSync(DATA_DIR, { withFileTypes: true }).filter(x => x.isDirectory() && !x.name.startsWith('.')).map(x => x.name).sort().reverse().map(f => {
    const dir = path.join(DATA_DIR, f);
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
  dirs.forEach(d => fs.rmSync(d, { recursive: true, force: true }));
  out({ ok: true, dihapus: dirs.length });
}

const [cmd, a1, a2] = process.argv.slice(2);
(async () => {
  if (cmd === 'proses') await proses(a1, a2);
  else if (cmd === 'daftar') daftar();
  else if (cmd === 'hapus') hapus(a1);
  else out({ ok: false, error: 'PERINTAH', pesan: 'Pakai: proses <pdf> [ALL|SME|BB|CONVERT] | daftar | hapus <folder|semua>' });
})().catch(e => { out({ ok: false, error: 'ERROR', pesan: String(e && e.message || e) }); process.exitCode = 1; });
