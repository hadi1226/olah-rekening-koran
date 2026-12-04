/*
 * Tanya-jawab dan analisa rekening koran dengan Claude (Anthropic API).
 * Data transaksi hasil src/core.js dikirim sebagai konteks; jawaban diformat untuk WhatsApp.
 *
 * Kredensial: ANTHROPIC_API_KEY (atau login `ant auth login`), dibaca otomatis oleh SDK.
 */
import Anthropic from '@anthropic-ai/sdk';
import { createRequire } from 'node:module';
import { existsSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const require = createRequire(import.meta.url);
const RK = require('../src/core.js');

const MODEL = 'claude-opus-5-5';
const MAX_HISTORY = 10;      // tanya-jawab terakhir yang diingat per chat
const MAX_STATEMENTS = 5;    // rekening koran terakhir yang disimpan per chat

// Kunci API bisa diisi di bot/anthropic-key.txt (diabaikan git). Tanpa file itu,
// SDK memakai ANTHROPIC_API_KEY atau login `ant auth login`.
const KEY_FILE = path.join(path.dirname(fileURLToPath(import.meta.url)), 'anthropic-key.txt');
let client = null;
function getClient() {
  if (!client) {
    const key = existsSync(KEY_FILE) ? readFileSync(KEY_FILE, 'utf8').trim() : '';
    client = key ? new Anthropic({ apiKey: key }) : new Anthropic();
  }
  return client;
}

const SYSTEM = `Kamu adalah asisten analis kredit yang membantu membaca rekening koran bank, diakses lewat chat WhatsApp.
Pengguna adalah analis atau pemilik usaha di Indonesia. Jawab dalam bahasa Indonesia yang lugas.

Sumber kebenaran adalah DATA REKENING di bawah, hasil pembacaan PDF rekening koran oleh sistem (sudah dicek saldo berjalan dan total per periode).
- Jawab berdasarkan data itu. Hitung dengan teliti dari daftar transaksi; sebutkan angka, tanggal dan nama counterparty yang mendukung.
- Kalau jawabannya tidak ada di data, katakan terus terang; jangan menebak angka.
- Kalau belum ada data rekening, jelaskan bahwa pengguna perlu mengirim PDF rekening koran BNI dulu, dan jawab pertanyaan umum seperlunya.
- Kolom N = transaksi yang dinetting otomatis (biaya, bunga, pajak, pindah buku rekening sendiri, koreksi). Kolom NI = negative info (tolakan, retur, denda, tunggakan, saldo tidak cukup).
- Untuk analisa: perhatikan pola arus kas per bulan, counterparty dominan, ketergantungan pada sedikit pihak, setoran tunai, transaksi bolak-balik (round-trip) dengan pihak yang sama, pindah buku ke rekening sendiri, saldo rata-rata/terendah, dan negative info. Beri kesimpulan singkat dan hal yang perlu diverifikasi.
- Kamu membantu analisa, bukan memberi keputusan kredit final.

Format untuk WhatsApp:
- Pakai *tebal* dengan satu bintang, _miring_ dengan garis bawah. Jangan pakai tanda #, tabel markdown, atau **dua bintang**.
- Daftar pakai "- " atau nomor. Rupiah ditulis "Rp 1.234.567" (titik pemisah ribuan).
- Ringkas: jawaban biasa paling banyak sekitar 1.200 karakter; analisa lengkap boleh sampai sekitar 3.000 karakter.`;

export const ANALYZE_PROMPT = 'Buat analisa lengkap rekening koran ini: profil arus kas per bulan (masuk, keluar, netto), saldo terendah dan rata-rata, 5 counterparty kredit dan debit terbesar, tanda bahaya (negative info, setoran tunai besar, round-trip, ketergantungan pada sedikit pihak), lalu kesimpulan dan hal yang perlu diverifikasi.';

const n0 = v => Math.round(v || 0).toLocaleString('id-ID');

/** Ubah hasil parseBNI menjadi teks ringkas untuk konteks Claude. */
export function statementText(res, fileName) {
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

/** Memori per chat: rekening yang sudah dikirim dan riwayat tanya-jawab. Hanya di RAM. */
const chats = new Map();
function chat(jid) {
  if (!chats.has(jid)) chats.set(jid, { statements: [], history: [] });
  return chats.get(jid);
}

export function addStatement(jid, res, fileName) {
  const c = chat(jid);
  c.statements = c.statements.filter(s => s.fileName !== fileName);
  c.statements.push({ fileName, text: statementText(res, fileName) });
  if (c.statements.length > MAX_STATEMENTS) c.statements.shift();
  c.history = [];  // data berubah: mulai percakapan baru supaya konteks tidak tercampur
}

export function clearChat(jid) { chats.delete(jid); }
export function hasStatements(jid) { return chat(jid).statements.length > 0; }

/**
 * Jawab pertanyaan pengguna berdasarkan data rekening chat itu.
 * @returns {Promise<{text: string, usage: object}>}
 */
export async function ask(jid, question, { effort = 'medium' } = {}) {
  const c = chat(jid);
  const data = c.statements.length
    ? 'DATA REKENING\n\n' + c.statements.map(s => s.text).join('\n\n')
    : 'DATA REKENING\n\n(Belum ada rekening koran yang dikirim di chat ini.)';

  const messages = [...c.history, { role: 'user', content: question }];
  const response = await getClient().beta.messages.create({
    model: MODEL,
    max_tokens: 16000,
    betas: ['server-side-fallback-2026-07-01'],
    fallbacks: 'default',
    output_config: { effort },
    // Instruksi tetap + data rekening di-cache: pertanyaan berikutnya di chat yang sama jauh lebih murah.
    system: [
      { type: 'text', text: SYSTEM },
      { type: 'text', text: data, cache_control: { type: 'ephemeral' } }
    ],
    messages
  });

  let text = response.content.filter(b => b.type === 'text').map(b => b.text).join('\n').trim();
  if (response.stop_reason === 'refusal') {
    text = 'Maaf, pertanyaan ini tidak bisa saya jawab. Coba tanyakan dengan cara lain.';
  } else if (response.stop_reason === 'max_tokens') {
    text += '\n\n_(jawaban terpotong, minta lanjutannya kalau perlu)_';
  }
  if (!text) text = 'Maaf, belum ada jawaban. Coba ulangi pertanyaannya.';

  if (response.stop_reason !== 'refusal') {
    c.history.push({ role: 'user', content: question }, { role: 'assistant', content: text });
    if (c.history.length > MAX_HISTORY * 2) c.history.splice(0, c.history.length - MAX_HISTORY * 2);
  }
  return { text, usage: response.usage };
}

/** Pesan error yang ramah untuk WhatsApp, berdasarkan jenis error SDK. */
export function aiErrorText(e) {
  if (e instanceof Anthropic.AuthenticationError) return 'AI belum tersambung: kunci API Anthropic tidak valid. Hubungi admin bot.';
  if (e instanceof Anthropic.PermissionDeniedError) return 'AI belum bisa dipakai: akun Anthropic tidak punya akses. Hubungi admin bot.';
  if (e instanceof Anthropic.RateLimitError) return 'AI sedang sibuk. Coba lagi beberapa menit lagi.';
  if (e instanceof Anthropic.APIConnectionError) return 'AI tidak bisa dihubungi (koneksi internet). Coba lagi sebentar lagi.';
  if (e instanceof Anthropic.APIError) return `AI error (${e.status}). Coba lagi sebentar lagi.`;
  if (e instanceof Anthropic.CredentialsError) return 'AI belum diaktifkan di komputer bot (kunci API belum dipasang). Excel tetap bisa dibuat.';
  return 'Gagal menjawab: ' + (e && e.message || e);
}
