/*
 * Bot WhatsApp Olah Rekening Koran.
 * Kirim PDF rekening koran BNI/CIMB Niaga ke nomor bot -> bot membalas file Excel.
 * Tulis SME, BB atau CONVERT di keterangan PDF untuk jenis hasil lain (default ALL).
 *
 * Jalankan: npm run bot   (pertama kali: scan QR dengan WhatsApp di HP nomor bot)
 * Pengaturan: bot/config.json (salin dari bot/config.example.json)
 */
import { createRequire } from 'node:module';
import { existsSync, readFileSync, rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import makeWASocket, {
  Browsers, DisconnectReason, downloadMediaMessage, fetchLatestBaileysVersion, useMultiFileAuthState
} from 'baileys';
import pino from 'pino';
import qrcode from 'qrcode-terminal';

import { ANALYZE_PROMPT, addStatement, aiErrorText, ask, clearChat, hasStatements } from './ai.mjs';

const require = createRequire(import.meta.url);
const { processPdf, resultTypeFrom } = require('./process.cjs');

const DIR = path.dirname(fileURLToPath(import.meta.url));
const AUTH_DIR = path.join(DIR, 'auth');
const CONFIG_FILE = path.join(DIR, 'config.json');
const MAX_MB = 30;
const XT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const config = existsSync(CONFIG_FILE) ? JSON.parse(readFileSync(CONFIG_FILE, 'utf8')) : {};
const digits = s => String(s || '').replace(/\D/g, '');
// Nomor diizinkan, format internasional tanpa +, mis. 6281234567890.
// Daftar kosong = tidak ada yang dilayani, kecuali "allowAll": true di config.
const allowed = new Set((config.allowed || []).map(digits).filter(Boolean));
const allowAll = config.allowAll === true;

const time = () => new Date().toLocaleTimeString('id-ID', { hour12: false });
const say = (...a) => console.log(`[${time()}]`, ...a);
const logger = pino({ level: 'silent' });

const AI_ON = config.ai !== false;
const AI_EFFORT = (config.aiEffort || 'medium');

const HELP = [
  '*Olah Rekening Koran*',
  'Kirim PDF rekening koran BNI (Transaction Inquiry) atau CIMB Niaga (Account Statement) ke chat ini, nanti saya balas dengan file Excel.',
  'Jenis hasil bisa dipilih lewat keterangan (caption) PDF: *ALL* (default), *SME*, *BB*, atau *CONVERT*.',
  ...(AI_ON ? [
    '',
    'Setelah itu tanya apa saja tentang rekening itu, misalnya:',
    '- _berapa total kredit bulan Maret?_',
    '- _siapa 5 pengirim dana terbesar?_',
    '- _ada transaksi mencurigakan?_',
    'Ketik *analisa* untuk analisa lengkap, *hapus* untuk menghapus data rekening dari bot.',
    '',
    '_Data transaksi dikirim ke Claude (Anthropic) untuk dijawab. PDF tidak disimpan._'
  ] : ['', 'PDF hanya diproses di komputer bot dan tidak disimpan.'])
].join('\n');

// Proses satu per satu supaya komputer tidak berat kalau beberapa PDF datang bersamaan.
let queue = Promise.resolve();
const enqueue = job => (queue = queue.then(job, job));

function senderIds(msg) {
  const k = msg.key;
  return [k.remoteJid, k.remoteJidAlt, k.senderPn, k.participant, k.participantAlt].filter(Boolean);
}
function isAllowed(msg) {
  if (allowAll) return true;
  return senderIds(msg).some(id => allowed.has(digits(id.split('@')[0].split(':')[0])));
}
function pdfOf(m) {
  if (!m) return null;
  const doc = m.documentMessage || m.documentWithCaptionMessage?.message?.documentMessage;
  if (!doc) return null;
  const isPdf = /pdf/i.test(doc.mimetype || '') || /\.pdf$/i.test(doc.fileName || '');
  return isPdf ? doc : null;
}
function textOf(m) {
  return m?.conversation || m?.extendedTextMessage?.text || '';
}

async function handle(sock, msg) {
  const jid = msg.key.remoteJid;
  const m = msg.message;
  const doc = pdfOf(m);

  if (!doc) {
    const text = textOf(m).trim();
    if (!text) return;
    const cmd = text.toLowerCase().replace(/[^\w ]/g, '').trim();
    if (!AI_ON || /^(menu|help|bantuan|halo|hai|hi|start|p)$/.test(cmd)) {
      await sock.sendMessage(jid, { text: HELP }, { quoted: msg });
      return;
    }
    if (/^(hapus|reset|clear)$/.test(cmd)) {
      clearChat(jid);
      await sock.sendMessage(jid, { text: 'Data rekening dan riwayat percakapan di chat ini sudah dihapus dari bot.' }, { quoted: msg });
      return;
    }
    const isAnalyze = /^(analisa|analisis|analyze)$/.test(cmd);
    if (isAnalyze && !hasStatements(jid)) {
      await sock.sendMessage(jid, { text: 'Kirim dulu PDF rekening koran (BNI/CIMB Niaga), lalu ketik *analisa*.' }, { quoted: msg });
      return;
    }
    await sock.sendPresenceUpdate('composing', jid).catch(() => {});
    try {
      const t0 = Date.now();
      const { text: answer, usage } = await ask(jid, isAnalyze ? ANALYZE_PROMPT : text, { effort: isAnalyze ? 'high' : AI_EFFORT });
      await sock.sendMessage(jid, { text: answer }, { quoted: msg });
      say(`AI menjawab (${((Date.now() - t0) / 1000).toFixed(0)} dtk, token masuk ${usage.input_tokens} + cache ${usage.cache_read_input_tokens || 0}/${usage.cache_creation_input_tokens || 0}, keluar ${usage.output_tokens})`);
    } catch (e) {
      say('AI gagal:', e && e.message || e);
      await sock.sendMessage(jid, { text: aiErrorText(e) }, { quoted: msg });
    } finally {
      sock.sendPresenceUpdate('paused', jid).catch(() => {});
    }
    return;
  }

  const name = doc.fileName || 'rekening.pdf';
  const sizeMB = Number(doc.fileLength || 0) / 1048576;
  if (sizeMB > MAX_MB) {
    await sock.sendMessage(jid, { text: `PDF terlalu besar (${sizeMB.toFixed(1)} MB). Maksimal ${MAX_MB} MB.` }, { quoted: msg });
    return;
  }

  const rt = resultTypeFrom(doc.caption);
  say(`PDF diterima: ${name} (${rt})`);
  await sock.sendMessage(jid, { text: `Memproses *${name}* (${rt})...` }, { quoted: msg });

  try {
    const buf = await downloadMediaMessage(msg, 'buffer', {}, { logger, reuploadRequest: sock.updateMediaMessage });
    const out = await processPdf(buf, name, rt);
    if (AI_ON) addStatement(jid, out.res, name);
    await sock.sendMessage(jid, {
      document: out.xlsx, mimetype: XT, fileName: out.fileName,
      caption: out.summary + (out.ok ? '' : '\n\n⚠ Ada selisih, periksa sheet hasil sebelum dipakai.') +
        (AI_ON ? '\n\nSilakan tanya apa saja tentang rekening ini, atau ketik *analisa*.' : '')
    }, { quoted: msg });
    say(`Selesai: ${out.fileName}${out.ok ? '' : ' (ADA SELISIH)'}`);
  } catch (e) {
    const kind = e && (e.message === 'FORMAT' ? 'FORMAT' : e.name);
    const msgText = kind === 'FORMAT' ? 'Format belum didukung: bukan BNI Transaction Inquiry / CIMB Niaga Account Statement, atau PDF hasil scan/foto.'
      : kind === 'PasswordException' ? 'PDF ini dikunci kata sandi. Buka kuncinya dulu lalu kirim ulang.'
      : kind === 'InvalidPDFException' ? 'File PDF rusak atau tidak lengkap. Coba unduh ulang lalu kirim lagi.'
      : 'Gagal memproses PDF: ' + (e && e.message || e);
    say(`Gagal: ${name}: ${e && e.message || e}`);
    await sock.sendMessage(jid, { text: msgText }, { quoted: msg });
  }
}

async function start() {
  const { state, saveCreds } = await useMultiFileAuthState(AUTH_DIR);
  const { version } = await fetchLatestBaileysVersion().catch(() => ({ version: undefined }));
  const sock = makeWASocket({
    auth: state, logger, version,
    browser: Browsers.windows('Olah RK Bot'),
    markOnlineOnConnect: false,
    syncFullHistory: false
  });
  sock.ev.on('creds.update', saveCreds);

  let pairingAsked = false;
  sock.ev.on('connection.update', async u => {
    if (u.qr) {
      if (config.pairingPhone && !pairingAsked && !state.creds.registered) {
        pairingAsked = true;
        try {
          const code = await sock.requestPairingCode(digits(config.pairingPhone));
          say(`Kode tautan: ${code}`);
          say('Di HP nomor bot: WhatsApp > Perangkat tertaut > Tautkan perangkat > Tautkan dengan nomor telepon, lalu masukkan kode di atas.');
        } catch (e) { say('Gagal meminta kode tautan, pakai QR saja:', e && e.message); }
      }
      if (!config.pairingPhone) {
        say('Scan QR ini dengan WhatsApp di HP nomor bot: Perangkat tertaut > Tautkan perangkat');
        qrcode.generate(u.qr, { small: true });
      }
    }
    if (u.connection === 'open') {
      say(`Bot tersambung sebagai ${sock.user && sock.user.id ? digits(sock.user.id.split(':')[0]) : '?'}.`);
      say(allowAll ? 'PERINGATAN: semua nomor dilayani (allowAll: true).'
        : allowed.size ? `Hanya melayani ${allowed.size} nomor di bot/config.json.`
        : 'Belum ada nomor di "allowed" bot/config.json: semua pesan diabaikan. Kirim pesan ke bot, lalu salin nomor yang muncul di sini ke config.');
    }
    if (u.connection === 'close') {
      const code = u.lastDisconnect?.error?.output?.statusCode;
      if (code === DisconnectReason.loggedOut) {
        say('Sesi WhatsApp dikeluarkan dari HP. Menghapus sesi lama, jalankan ulang lalu scan QR baru.');
        rmSync(AUTH_DIR, { recursive: true, force: true });
        process.exit(1);
      }
      say(`Koneksi terputus (${code || 'tanpa kode'}), menyambung ulang...`);
      setTimeout(start, 3000);
    }
  });

  sock.ev.on('messages.upsert', ({ messages, type }) => {
    if (type !== 'notify') return;
    for (const msg of messages) {
      const jid = msg.key.remoteJid || '';
      if (msg.key.fromMe || !msg.message) continue;
      if (jid.endsWith('@g.us') || jid.endsWith('@broadcast') || jid.endsWith('@newsletter')) continue;
      if (!isAllowed(msg)) {
        if (pdfOf(msg.message) || textOf(msg.message)) {
          const ids = [...new Set(senderIds(msg).map(id => digits(id.split('@')[0].split(':')[0])))];
          say(`Pesan dari nomor tidak terdaftar diabaikan: ${ids.join(' / ')} (tambahkan ke "allowed" di bot/config.json)`);
        }
        continue;
      }
      enqueue(() => handle(sock, msg).catch(e => say('Error:', e && e.message || e)));
    }
  });
}

say('Menyalakan bot Olah Rekening Koran...');
start().catch(e => { console.error(e); process.exit(1); });
