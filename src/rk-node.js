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
  ].join('\n');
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

module.exports = { processPdf, pdfInfo, resultTypeFrom, statementText, RESULT_TYPES };
