/* PDF rekening koran -> Excel, dengan logika yang sama seperti tombol Process di web (src/core.js). */
// pdf.js memperingatkan modul 'canvas' tidak ada; bot hanya membaca teks, jadi peringatan itu dibungkam.
const pdfjsLib = (() => {
  const { log, warn } = console;
  console.log = console.warn = (...a) => { if (!/Cannot polyfill/.test(String(a[0]))) log(...a); };
  try { return require('pdfjs-dist/legacy/build/pdf.js'); } finally { console.log = log; console.warn = warn; }
})();
const ExcelJS = require('exceljs');
const RK = require('../src/core.js');

const RESULT_TYPES = ['ALL', 'SME', 'BB', 'CONVERT'];
const p2 = n => String(n).padStart(2, '0');
const stamp = (d = new Date()) => `${p2(d.getDate())}/${p2(d.getMonth() + 1)}/${d.getFullYear()} ${p2(d.getHours())}:${p2(d.getMinutes())}:${p2(d.getSeconds())}`;
const rp = v => (v || 0).toLocaleString('id-ID', { maximumFractionDigits: 0 });
const outName = (fn, rt) => (fn.replace(/\.pdf$/i, '') || 'rekening').replace(/[^\w\- .]+/g, ' ').trim() + ' (' + rt.toLowerCase() + ').xlsx';

/** Baca result type dari keterangan pesan, mis. "sme" atau "BB". Default ALL. */
function resultTypeFrom(text) {
  const w = String(text || '').toUpperCase().match(/\b(ALL|SME|BB|CONVERT)\b/);
  return w ? w[1] : 'ALL';
}

/**
 * @returns {{xlsx: Buffer, fileName: string, summary: string, ok: boolean, res: object}} res = hasil parseBNI
 * Melempar Error('FORMAT') kalau PDF bukan BNI Transaction Inquiry atau hasil scan.
 */
async function processPdf(buffer, pdfName, resultType = 'ALL') {
  const rt = RESULT_TYPES.includes(resultType) ? resultType : 'ALL';
  const pages = await RK.extractPages(pdfjsLib, new Uint8Array(buffer));
  const res = RK.parseBNI(pages);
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
    `Debet Rp ${rp(debit)} | Kredit Rp ${rp(credit)}`,
    `Cek saldo berjalan: ${c.balanceOk ? 'COCOK' : 'SELISIH di ' + c.badRows.length + ' baris'}`,
    `Cek total vs header PDF: ${c.totalsOk ? 'COCOK' : 'ADA SELISIH'}`,
    `Result type: ${rt === 'CONVERT' ? 'CONVERT ONLY' : rt}`
  ].join('\n');
  return { xlsx, fileName: outName(pdfName, rt), summary, ok, res };
}

module.exports = { processPdf, resultTypeFrom, RESULT_TYPES };
