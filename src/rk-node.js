/*
 * Olah rekening koran di Node: PDF -> Excel + ringkasan + teks data untuk AI.
 * Dipakai bot WhatsApp (bot/) dan skill OpenClaw (openclaw-skill/), dengan logika
 * yang sama seperti tombol Process di web (src/core.js).
 */
'use strict';
// pdf.js memperingatkan modul 'canvas' tidak ada; di sini hanya teks yang dibaca, jadi peringatan itu dibungkam.
const pdfjsLib = (() => {
  const { log, warn } = console;
  console.log = console.warn = (...a) => { if (!/Cannot polyfill/.test(String(a[0]))) log(...a); };
  try { return require('pdfjs-dist/legacy/build/pdf.js'); } finally { console.log = log; console.warn = warn; }
})();
const ExcelJS = require('exceljs');
const RK = require('./core.js');
const RKS = require('./slik.js');

const RESULT_TYPES = ['ALL', 'SME', 'BB', 'CONVERT'];
const p2 = n => String(n).padStart(2, '0');
const stamp = (d = new Date()) => `${p2(d.getDate())}/${p2(d.getMonth() + 1)}/${d.getFullYear()} ${p2(d.getHours())}:${p2(d.getMinutes())}:${p2(d.getSeconds())}`;
const n0 = v => Math.round(v || 0).toLocaleString('id-ID');
const outName = (fn, rt) => (fn.replace(/\.pdf$/i, '') || 'rekening').replace(/[^\w\- .]+/g, ' ').trim() + ' (' + rt.toLowerCase() + ').xlsx';

/** Baca result type dari teks, mis. "sme" atau "BB". Default ALL. */
function resultTypeFrom(text) {
  const w = String(text || '').toUpperCase().match(/\b(ALL|SME|BB|CONVERT)\b/);
  return w ? w[1] : 'ALL';
}

/**
 * @returns {Promise<{xlsx: Buffer, fileName: string, summary: string, ok: boolean, res: object}>} res = hasil RK.parse
 * Melempar Error('FORMAT') kalau PDF bukan format yang didukung (BNI Transaction Inquiry, CIMB Niaga Account Statement) atau hasil scan.
 */
async function processPdf(buffer, pdfName, resultType = 'ALL') {
  const rt = RESULT_TYPES.includes(resultType) ? resultType : 'ALL';
  const pages = await RK.extractPages(pdfjsLib, new Uint8Array(buffer));
  const res = RK.parse(pages);
  res.txns.forEach(t => { t.auto = t.net; t.autoReason = t.netReason; });
  const wb = RK.buildWorkbook(ExcelJS, res, { fileName: pdfName, created: stamp(), resultType: rt });
  const xlsx = Buffer.from(await wb.xlsx.writeBuffer());

  const c = res.checks, P = res.periods, M = res.meta;
  const debit = res.txns.reduce((s, t) => s + t.debit, 0);
  const credit = res.txns.reduce((s, t) => s + t.credit, 0);
  const ok = c.balanceOk && c.totalsOk;
  const summary = [
    `*${M.name || 'Rekening'}* (${M.bank || 'BNI'} ${M.account || ''})`.trim(),
    `Periode ${RK.fmtD(P[0] && P[0].start)} - ${RK.fmtD(P[P.length - 1] && P[P.length - 1].end)}, ${pages.length} hal, ${res.txns.length} transaksi`,
    `Debet Rp ${n0(debit)} | Kredit Rp ${n0(credit)}`,
    `Cek saldo berjalan: ${c.balanceOk ? 'COCOK' : 'SELISIH di ' + c.badRows.length + ' baris'}`,
    `Cek total vs header PDF: ${c.totalsOk ? 'COCOK' : 'ADA SELISIH'}`,
    `Result type: ${rt === 'CONVERT' ? 'CONVERT ONLY' : rt}`
  ].concat(res.pembaca ? [`Dibaca dengan pembaca tambahan "${res.pembaca}" (dibuat lewat chat).`] : []).join('\n');
  return { xlsx, fileName: outName(pdfName, rt), summary, ok, res };
}

/** Teks data rekening (ringkasan per bulan, counterparty, daftar transaksi) untuk dibaca AI. */
function statementText(res, fileName) {
  const M = res.meta, c = res.checks;
  const lines = [];
  lines.push(`=== REKENING: ${fileName} ===`);
  lines.push(`Bank ${M.bank || 'BNI'} | No. rekening ${M.account || '-'} | Nama ${M.name || '-'} | Mata uang ${M.currency || 'IDR'}`);
  lines.push(`Cek saldo berjalan: ${c.balanceOk ? 'COCOK' : 'SELISIH di ' + c.badRows.length + ' baris'} | Cek total vs header PDF: ${c.totalsOk ? 'COCOK' : 'ADA SELISIH'}`);

  lines.push('', 'RINGKASAN PER BULAN (frekuensi, nominal, nominal netting)');
  const sums = RK.summary(res);
  res.periods.forEach((p, i) => {
    const s = sums[i];
    const ending = p.begin - s.nd + s.nk;
    const bals = res.txns.filter(t => t.period === p.idx && t.balance !== null).map(t => t.balance);
    const low = bals.length ? Math.min(p.begin, ...bals) : p.begin;
    lines.push(`${s.label} (${RK.fmtD(p.start)}-${RK.fmtD(p.end)}): saldo awal Rp ${n0(p.begin)}, saldo akhir Rp ${n0(ending)}, saldo terendah Rp ${n0(low)}; ` +
      `debet ${s.fd}x Rp ${n0(s.nd)} (netting Rp ${n0(s.nnd)}); kredit ${s.fk}x Rp ${n0(s.nk)} (netting Rp ${n0(s.nnk)})`);
  });

  const cps = new Map();
  for (const t of res.txns) {
    const k = t.cp || '(tanpa nama)';
    const e = cps.get(k) || { fd: 0, d: 0, fk: 0, k: 0 };
    if (t.debit) { e.fd++; e.d += t.debit; }
    if (t.credit) { e.fk++; e.k += t.credit; }
    cps.set(k, e);
  }
  const top = (key, cnt) => [...cps.entries()].filter(([, e]) => e[key] > 0).sort((a, b) => b[1][key] - a[1][key]).slice(0, 15)
    .map(([nm, e]) => `- ${nm}: ${e[cnt]}x Rp ${n0(e[key])}`);
  lines.push('', 'COUNTERPARTY KREDIT TERBESAR', ...top('k', 'fk'));
  lines.push('', 'COUNTERPARTY DEBET TERBESAR', ...top('d', 'fd'));

  lines.push('', 'DAFTAR TRANSAKSI (no | tanggal | counterparty | keterangan | debet | kredit | saldo | N | NI)');
  for (const t of res.txns) {
    lines.push([t.no, RK.fmtD(t.date), t.cp, t.desc.replace(/\|/g, '/').replace(/\s+/g, ' ').trim(), t.debit ? n0(t.debit) : '', t.credit ? n0(t.credit) : '',
      t.balance === null ? '' : n0(t.balance), t.net ? 'N:' + t.netReason : '', t.neg ? 'NI' : ''].join(' | '));
  }
  return lines.join('\n');
}

/**
 * Info dasar PDF tanpa mengurai formatnya: jumlah halaman dan apakah ada lapisan teks
 * (PDF hasil scan/foto hanya berisi gambar, tidak bisa dibaca parser mana pun).
 * @returns {Promise<{halaman: number, teks: number, adaTeks: boolean}>} teks = jumlah potongan teks
 */
async function pdfInfo(buffer) {
  const pages = await RK.extractPages(pdfjsLib, new Uint8Array(buffer));
  const teks = pages.reduce((a, p) => a + p.items.length, 0);
  return { halaman: pages.length, teks, adaTeks: teks >= 10 * Math.max(1, pages.length) }; // rata-rata ≥10 potongan teks per halaman
}

/* ---------- pembaca bank tambahan (dibuat agen lewat chat) ----------
 * File .js di folder pembaca (di luar folder skill), bentuk:
 *   module.exports = { nama: 'Bank X', cocok(pages) {...}, parse(pages, H) { return { meta, periods, txns } }, counterparty(t) {...} }
 * Pembaca baru dipakai setelah "aktifkan-pembaca" lolos di SEMUA PDF contoh bank itu: saldo berjalan tiap
 * transaksi dan total debet/kredit per bulan sama persis dengan PDF. aktif.json mencatat sidik (sha256) file
 * saat lolos; file yang diubah sesudahnya tidak dipakai sampai diuji ulang.
 */
const crypto = require('crypto'), fsx = require('fs'), pathx = require('path');
const sha = f => crypto.createHash('sha256').update(fsx.readFileSync(f)).digest('hex');
function bacaAktif(dir) { try { return JSON.parse(fsx.readFileSync(pathx.join(dir, 'aktif.json'), 'utf8')); } catch { return {}; } }
function muatModul(file) { delete require.cache[require.resolve(file)]; return require(file); }

/** Daftarkan pembaca tambahan yang aktif dan belum berubah sejak diuji. */
function muatPembaca(dir) {
  const hasil = [];
  if (!dir || !fsx.existsSync(dir)) return hasil;
  for (const [f, info] of Object.entries(bacaAktif(dir))) {
    const file = pathx.join(dir, f);
    let status = 'aktif';
    try {
      if (!fsx.existsSync(file)) status = 'file hilang';
      else if (sha(file) !== info.sha256) status = 'berubah sejak diuji (jalankan aktifkan-pembaca lagi)';
      else RK.addParser(muatModul(file));
    } catch (e) { status = 'gagal dimuat: ' + (e && e.message || e); }
    hasil.push({ file: f, nama: info.nama, status, diuji: info.diuji });
  }
  return hasil;
}

/** Uji satu file pembaca terhadap PDF contoh. Tidak mendaftarkan apa pun. */
async function ujiPembaca(file, pdfs) {
  const p = muatModul(pathx.resolve(file));
  if (!p || !p.nama || typeof p.cocok !== 'function' || typeof p.parse !== 'function') throw new Error('Modul harus mengekspor { nama, cocok(pages), parse(pages, H) }');
  const hasil = [];
  for (const pdf of pdfs) {
    const r = { pdf: pathx.basename(pdf), lolos: false };
    try {
      const pages = await RK.extractPages(pdfjsLib, new Uint8Array(fsx.readFileSync(pdf)));
      r.cocok = !!p.cocok(pages);
      if (!r.cocok) { r.masalah = 'cocok() = false untuk PDF ini'; hasil.push(r); continue; }
      const res = RK.finishExtra(p, pages), c = res.checks;
      r.transaksi = res.txns.length; r.bulan = res.periods.length;
      r.saldoBerjalanCocok = c.balanceOk; r.totalCocok = c.totalsOk;
      r.periode = res.periods.map((q, i) => ({ bulan: RK.periodLabel(q), saldoAwal: q.begin, debetPdf: q.totDebit, kreditPdf: q.totCredit, debetHitung: c.periods[i].debit, kreditHitung: c.periods[i].credit, cocok: c.periods[i].debitOk && c.periods[i].creditOk && c.periods[i].endOk }));
      r.barisSalah = c.badRows.slice(0, 8).map(i => { const t = res.txns[i]; return { no: i + 1, tanggal: RK.fmtD(t.date), desc: t.desc.slice(0, 80), debet: t.debit, kredit: t.credit, saldoPdf: t.balance }; });
      // Total per bulan harus dibaca dari ringkasan PDF; kalau kosong, cek total tidak berarti apa-apa.
      const totalNol = res.periods.every(q => !q.totDebit && !q.totCredit);
      if (totalNol) r.masalah = 'Total debet/kredit per bulan kosong: baca dari ringkasan di PDF.';
      r.lolos = r.transaksi > 0 && c.balanceOk && c.totalsOk && !totalNol;
      r.contohTransaksi = res.txns.slice(0, 3).map(t => ({ tanggal: RK.fmtD(t.date), cp: t.cp, debet: t.debit, kredit: t.credit, saldo: t.balance }));
    } catch (e) { r.masalah = 'Error: ' + String(e && e.stack || e).split('\n').slice(0, 3).join(' | '); }
    hasil.push(r);
  }
  return { nama: p.nama, hasil, lolos: hasil.length > 0 && hasil.every(x => x.lolos) };
}

/** Uji lalu catat di aktif.json kalau lolos di semua contoh; kalau tidak lolos, pembaca itu dinonaktifkan. */
async function aktifkanPembaca(dir, file, pdfs) {
  const rel = pathx.relative(dir, pathx.resolve(file));
  if (!rel || rel.startsWith('..') || pathx.isAbsolute(rel) || !/\.c?js$/.test(rel)) throw new Error('File pembaca harus .js di dalam ' + dir);
  const before = sha(file), u = await ujiPembaca(file, pdfs);
  const aktif = bacaAktif(dir);
  if (u.lolos && sha(file) === before) aktif[rel] = { nama: u.nama, sha256: before, diuji: pdfs.map(f => pathx.basename(f)), waktu: new Date().toISOString() };
  else delete aktif[rel];
  fsx.writeFileSync(pathx.join(dir, 'aktif.json'), JSON.stringify(aktif, null, 1) + '\n');
  return Object.assign(u, { aktif: !!aktif[rel] });
}

/**
 * Baca PDF SLIK (iDeb OJK). Hasil null kalau PDF bukan SLIK.
 * @returns {Promise<null|{slik: object, ringkasan: string}>}
 */
async function bacaSlik(buffer) {
  const pages = await RK.extractPages(pdfjsLib, new Uint8Array(buffer));
  if (!RKS.isSlik(pages)) return null;
  const s = RKS.parse(pages);
  const rp = v => 'Rp ' + n0(v);
  const aktif = s.fasilitas.filter(f => f.aktif);
  const lines = [
    `SLIK ${s.debitur.nama} (${s.debitur.jenis}${s.debitur.identitas ? ', ' + s.debitur.identitas : ''})`,
    `Laporan ${s.laporan}, posisi data ${s.posisi ? RK_BULAN[s.posisi.m - 1] + ' ' + s.posisi.y : '-'}`,
    `Fasilitas kredit: ${s.fasilitas.length} (aktif ${aktif.length}), total baki debet ${rp(s.cek.bakiFasilitas)}` +
      (s.cek.cocok ? ' (cocok dengan ringkasan SLIK)' : ` (TIDAK cocok dengan ringkasan SLIK ${rp(s.cek.bakiRingkasan)})`)
  ];
  aktif.forEach(f => lines.push(`- ${f.bank} | ${f.kartu ? 'Kartu Kredit' : f.penggunaan || f.jenisKredit} | plafon ${rp(f.plafon)} | baki ${rp(f.baki)} | ${f.bunga != null ? f.bunga + '%' : '-'}` +
    ` | jatuh tempo ${f.jatuhTempo ? p2(f.jatuhTempo.d) + '/' + p2(f.jatuhTempo.m) + '/' + f.jatuhTempo.y : '-'} | ${f.kualitas}`));
  s.peringatan.forEach(w => lines.push('Catatan: ' + w));
  return { slik: s, ringkasan: lines.join('\n') };
}
const RK_BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

module.exports = { bacaSlik, RKS, processPdf, pdfInfo, resultTypeFrom, statementText, RESULT_TYPES, muatPembaca, ujiPembaca, aktifkanPembaca };
