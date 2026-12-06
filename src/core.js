/* RK core: parse BNI "Transaction Inquiry" / CIMB Niaga "Account Statement" PDF -> transactions -> Excel. Shared by browser and Node tests. */
var RK = (function () {
  'use strict';
  var MON = { Jan: 0, Feb: 1, Mar: 2, Apr: 3, May: 4, Jun: 5, Jul: 6, Aug: 7, Sep: 8, Oct: 9, Nov: 10, Dec: 11 };
  var BULAN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
  var AMT = /^-?[\d,]+\.\d{2}$/;
  var num = function (s) { return Math.round(parseFloat(String(s).replace(/,/g, '')) * 100) / 100; };
  var r2 = function (v) { return Math.round(v * 100) / 100; };

  async function extractPages(pdfjsLib, data, onProgress) {
    var doc = await pdfjsLib.getDocument({ data: data, verbosity: 0, isEvalSupported: false }).promise;
    var pages = [];
    for (var p = 1; p <= doc.numPages; p++) {
      var page = await doc.getPage(p);
      var vp = page.getViewport({ scale: 1 });
      var tc = await page.getTextContent();
      var items = [];
      tc.items.forEach(function (it) {
        var s = (it.str || '').trim();
        if (!s) return;
        items.push({ x: it.transform[4], y: vp.height - it.transform[5], w: it.width, s: s });
      });
      pages.push({ width: vp.width, height: vp.height, items: items });
      if (onProgress) onProgress(p, doc.numPages);
    }
    return pages;
  }

  function parseDMY(s) { var m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s); return m ? { y: +m[3], m: +m[2], d: +m[1] } : null; }
  function parseDMonY(s) { var m = /(\d{2})-([A-Za-z]{3})-(\d{4})/.exec(s); return m ? { y: +m[3], m: MON[m[2]] + 1, d: +m[1] } : null; }
  function key(d) { return d.y * 10000 + d.m * 100 + d.d; }

  function parseBNI(pages) {
    var meta = null, periods = [], periodByKey = {}, txns = [], last = null, found = false;
    pages.forEach(function (pg, pi) {
      var sx = pg.width / 842;
      var hdr = pg.items.find(function (i) { return i.s === 'No.' && i.x < 60 * sx; });
      if (!hdr) return;
      found = true;
      var hy = hdr.y;
      // header block: label at left, value at x>=215 on (almost) the same line
      var h = {};
      var labs = pg.items.filter(function (i) { return i.y < hy - 3 && i.x < 190 * sx && /^(Account|Period|Beginning|Total)/.test(i.s); });
      var vals = pg.items.filter(function (i) { return i.y < hy - 3 && i.x >= 215 * sx && i.s !== ':'; });
      labs.forEach(function (l) {
        var v = vals.filter(function (x) { return Math.abs(x.y - l.y) < 6 * sx; }).sort(function (a, b) { return a.x - b.x; }).map(function (x) { return x.s; }).join(' ');
        if (v) h[l.s.replace(/\s*:$/, '').replace(/\s+/g, ' ')] = v;
      });
      var perStr = h['Period'] || '';
      var ps = perStr.split(/\s+-\s+/);
      var start = parseDMonY(ps[0] || ''), end = parseDMonY(ps[1] || '');
      if (!meta && h['Account']) {
        var am = /^(\S+)\s*\/\s*(.*?)\s*(?:\(\s*([A-Z]{3})\s*\))?$/.exec(h['Account']);
        meta = { account: am ? am[1] : h['Account'], name: am ? am[2] : '', currency: am && am[3] ? am[3] : 'IDR', bank: 'BNI' };
      }
      var pk = start ? key(start) : 'p' + pi;
      if (!periodByKey[pk]) {
        periodByKey[pk] = { start: start, end: end, begin: num(h['Beginning Balance'] || 0), totDebit: num(h['Total Debit'] || 0), totCredit: num(h['Total Credit'] || 0), idx: periods.length };
        periods.push(periodByKey[pk]);
      }
      var per = periodByKey[pk];
      // body
      var body = pg.items.filter(function (i) { return i.y > hy + 4 * sx; });
      var col = function (i) {
        var x = i.x / sx, r = (i.x + i.w) / sx;
        if (x < 50) return 'no';
        if (x < 145) return 'date';
        if (x < 238) return 'branch';
        if (x < 305) return 'journal';
        if (x >= 720) return 'bal';
        if (x >= 675 && /^[CD]$/.test(i.s)) return 'dc';
        if (AMT.test(i.s) && r > 600) return 'amt';
        return 'desc';
      };
      var anchors = body.filter(function (i) { return col(i) === 'no' && /^\d+$/.test(i.s); }).sort(function (a, b) { return a.y - b.y; });
      var recs = anchors.map(function (a) { return { no: +a.s, y: a.y, per: per, page: pi + 1, parts: { date: [], branch: [], journal: [], desc: [], amt: [], dc: [], bal: [] } }; });
      body.sort(function (a, b) { return a.y - b.y || a.x - b.x; }).forEach(function (i) {
        var c = col(i);
        if (c === 'no' && /^\d+$/.test(i.s)) return;
        var tgt = null;
        for (var k = recs.length - 1; k >= 0; k--) if (recs[k].y <= i.y + 2.5 * sx) { tgt = recs[k]; break; }
        if (!tgt) tgt = last; // continuation from previous page
        if (!tgt) return;
        (tgt.parts[c] || tgt.parts.desc).push(i.s);
      });
      recs.forEach(function (r) { txns.push(r); });
      if (recs.length) last = recs[recs.length - 1];
    });
    if (!found) throw new Error('FORMAT');
    var out = txns.map(function (r) {
      var p = r.parts, date = null, time = '';
      p.date.forEach(function (s) { var d = parseDMY(s); if (d && !date) date = d; else if (/^\d{2}\.\d{2}\.\d{2}$/.test(s)) time = s.replace(/\./g, ':'); });
      var desc = p.desc.join(' ').replace(/\s+/g, ' ').trim();
      var dc = p.dc[0] || '';
      var amount = p.amt.length ? num(p.amt[0]) : 0;
      return {
        no: r.no, page: r.page, period: r.per.idx, date: date, time: time,
        branch: p.branch.join(' ').replace(/\s+/g, ' ').trim(), journal: p.journal.join(' '), desc: desc,
        debit: dc === 'D' ? amount : 0, credit: dc === 'C' ? amount : 0, dc: dc,
        balance: p.bal.length ? num(p.bal[0]) : null
      };
    });
    var res = { meta: meta || { account: '', name: '', currency: 'IDR', bank: 'BNI' }, periods: periods, txns: out };
    enrich(res);
    res.checks = validate(res);
    return res;
  }

  /* ---------- CIMB Niaga "Laporan Transaksi / Account Statement" ---------- */
  // Kertas Letter 612pt. Kolom (pt): tgl txn x<40, uraian 140-295, no. cek 295-360,
  // debet tengah<440, kredit tengah<515, saldo sesudahnya. Satu transaksi = blok baris uraian
  // (tanggal di tengah blok); antar blok berjarak >10.5pt, antar baris dalam blok ±8.4pt.
  var MON_EN = { JAN: 1, FEB: 2, MAR: 3, APR: 4, MAY: 5, MEI: 5, JUN: 6, JUL: 7, AUG: 8, AGU: 8, SEP: 9, OCT: 10, OKT: 10, NOV: 11, DEC: 12, DES: 12 };
  var SWIFT = { BRINIDJA: 'BRI', BMRIIDJA: 'MANDIRI', CENAIDJA: 'BCA', BNINIDJA: 'BNI', BNIAIDJA: 'CIMB NIAGA', DANAIDJ1: 'DANA', BIDXIDJA: 'BANK INDEX', BDINIDJA: 'DANAMON', BBBAIDJA: 'PERMATA', BTANIDJA: 'BTN', BRISIDJA: 'BSI', SYNIIDJ1: 'BSI', BSMDIDJA: 'BSI' };
  function isCIMB(pages) {
    var t = pages.slice(0, 2).map(function (p) { return p.items.map(function (i) { return i.s; }).join(' '); }).join(' ');
    return /CIMB Niaga/i.test(t) && /Account Statement/i.test(t);
  }
  function parseCIMB(pages) {
    var meta = null, periods = [], txns = [], cur = null, issues = [];
    pages.forEach(function (pg, pi) {
      var sx = pg.width / 612, it = pg.items;
      // Judul kolom dua baris ("Saldo" lalu "Balance"): transaksi mulai di bawah baris "Balance".
      var hdr = it.find(function (i) { return i.s === 'Balance' && i.x > 500 * sx; }) || it.find(function (i) { return i.s === 'Saldo' && i.x > 500 * sx; });
      if (!hdr) return;
      var right = function (lab) { // nilai di kanan label "No. Rekening /", "Mata Uang /", dst.
        var l = it.find(function (i) { return lab.test(i.s) && i.x < 60 * sx; });
        var v = l && it.find(function (i) { return Math.abs(i.y - l.y) < 2.5 * sx && i.x > 180 * sx && i.x < 330 * sx; });
        return v ? v.s : '';
      };
      if (!meta) {
        var kepada = it.find(function (i) { return i.s === 'Kepada'; });
        var nm = kepada && it.filter(function (i) { return i.y > kepada.y + 5 * sx && i.x < 60 * sx; }).sort(function (a, b) { return a.y - b.y; })[0];
        meta = { account: right(/^No\. Rekening/), name: nm ? nm.s : '', currency: right(/^Mata Uang/) || 'IDR', bank: 'CIMB Niaga', product: right(/^Nama Produk/) };
      }
      var start = null, end = null;
      it.forEach(function (i) {
        var m = /^(\d{2}) ([A-Z]{3}) (\d{4}) - (\d{2}) ([A-Z]{3}) (\d{4})$/.exec(i.s);
        if (m && !start) { start = { d: +m[1], m: MON_EN[m[2]], y: +m[3] }; end = { d: +m[4], m: MON_EN[m[5]], y: +m[6] }; }
      });
      var body = it.filter(function (i) { return i.y > hdr.y + 4 * sx && i.y < 755 * sx; }).sort(function (a, b) { return a.y - b.y || a.x - b.x; });
      var lines = [];
      body.forEach(function (i) { var L = lines[lines.length - 1]; if (L && Math.abs(L.y - i.y) <= 1.2 * sx) L.items.push(i); else lines.push({ y: i.y, items: [i] }); });
      var blocks = [];
      lines.forEach(function (L) { var B = blocks[blocks.length - 1]; if (B && L.y - B.lastY <= 10.5 * sx) { B.lines.push(L); B.lastY = L.y; } else blocks.push({ lines: [L], lastY: L.y }); });
      blocks.forEach(function (B) {
        var items = [].concat.apply([], B.lines.map(function (L) { return L.items; }));
        var txt = B.lines.map(function (L) { return L.items.map(function (i) { return i.s; }).join(' '); }).join(' / ');
        var mid = function (i) { return (i.x + i.w / 2) / sx; };
        if (/^SALDO AWAL\b/.test(txt)) {
          var b0 = items.find(function (i) { return AMT.test(i.s) && i.x > 515 * sx; });
          cur = { start: start, end: end, begin: b0 ? num(b0.s) : 0, totDebit: 0, totCredit: 0, endBal: null, idx: periods.length, closed: false };
          periods.push(cur); return;
        }
        if (/^SALDO AKHIR\b/.test(txt) && cur) { // biasanya blok sendiri tepat di bawah baris Total
          var b1 = items.find(function (i) { return AMT.test(i.s) && mid(i) >= 515; });
          if (b1) cur.endBal = num(b1.s);
          return;
        }
        if (!cur || cur.closed) return;
        if (/^Total\b/.test(txt)) {
          var sa = items.find(function (i) { return i.s === 'SALDO AKHIR'; });
          items.forEach(function (i) {
            if (!AMT.test(i.s)) return;
            var c = mid(i);
            if (sa && Math.abs(i.y - sa.y) < 2 * sx && c >= 515) cur.endBal = num(i.s);
            else if (c < 440) cur.totDebit = num(i.s); else if (c < 515) cur.totCredit = num(i.s);
          });
          cur.closed = true; return;
        }
        var dates = items.filter(function (i) { return i.x < 40 * sx && /^\d{2}\/\d{2}$/.test(i.s); });
        if (dates.length !== 1) { issues.push({ page: pi + 1, txt: txt }); return; }
        var dm = dates[0].s.split('/'), dd = +dm[0], mm = +dm[1];
        var y = cur.start ? (mm < cur.start.m ? cur.end.y : cur.start.y) : 0;
        var debit = 0, credit = 0, balance = null, cheque = '';
        items.forEach(function (i) {
          var c = mid(i);
          if (AMT.test(i.s) && i.x > 360 * sx) { if (c < 440) debit = num(i.s); else if (c < 515) credit = num(i.s); else balance = num(i.s); }
          else if (i.x > 295 * sx && i.x < 360 * sx && /^\d+$/.test(i.s)) cheque = i.s;
        });
        var descLines = B.lines.map(function (L) { return L.items.filter(function (i) { return i.x >= 140 * sx && i.x < 295 * sx; }).map(function (i) { return i.s; }).join(' '); }).filter(Boolean);
        txns.push({ page: pi + 1, period: cur.idx, date: { y: y, m: mm, d: dd }, time: '', branch: '', journal: cheque,
          desc: descLines.join(' | '), descLines: descLines, debit: debit, credit: credit, dc: debit ? 'D' : credit ? 'C' : '', balance: balance });
      });
    });
    if (!periods.length || !txns.length) throw new Error('FORMAT');
    var cnt = {}; txns.forEach(function (t) { cnt[t.period] = (cnt[t.period] || 0) + 1; t.no = cnt[t.period]; });
    var res = { meta: meta, periods: periods, txns: txns, issues: issues };
    res.txns.forEach(function (t) { enrichCIMB(t, res.meta); });
    res.checks = validate(res);
    return res;
  }
  function swift(code) { return SWIFT[code] || code; }
  function cpCIMB(t) {
    var L = t.descLines, type = (L[0] || '').toUpperCase(), d = t.desc.toUpperCase(), m;
    var after = function (re) { for (var k = 0; k < L.length; k++) { var x = re.exec(L[k]); if (x) return x[1].trim(); } return ''; };
    if (/REMITTANCE COMMISSION|ATM BERSAMA CHARGES|CLEARING CHARGE/.test(type)) return 'BIAYA TRANSFER/KLIRING';
    if (/MONTHLY ADMIN FEE|MISCELLANEOUS CHARGES|STATEMENT/.test(type)) return 'BIAYA ADMIN REKENING';
    if (/INTEREST|BUNGA|JASA GIRO/.test(type)) return 'JASA GIRO/BUNGA';
    if (/TAX|PAJAK|PPH/.test(type)) return 'PAJAK (PPH)';
    if (/^BILL PAYMENT/.test(type)) { m = /(PLN|TELKOM|BPJS|PDAM|INDIHOME)/.exec(d); return 'TAGIHAN ' + (m ? m[1] : 'LAINNYA'); }
    if (/^CASH DEPOSIT/.test(type)) return 'SETOR TUNAI';
    if (/CASH WITHDRAWAL/.test(type)) return 'TARIK TUNAI (CEK)';
    if (/CLRG CHQ DR/.test(type)) { m = /CLEARING ([A-Z0-9]{8})/.exec(d); return 'CEK/BG KELUAR (KLIRING) - ' + (m ? swift(m[1]) : '?'); }
    if (/LOCAL CHQ|CLEARING/.test(type)) { m = /CLEARING ([A-Z0-9]{8})/.exec(d); return 'KLIRING CEK/BG - ' + (m ? swift(m[1]) : '?'); }
    var n = after(/^[A-Z]{2,6} \((?:.{14})\s*(.+)$/) || after(/TRF (?:FR|TO)\s+-?\s*(.+)$/i) || after(/OCTO Biz TO\s+(.+)$/i) || after(/\bUN\s+(.+)$/i) || after(/^[A-Z0-9]{8}\/AP\.\s*(.+)$/i);
    if (!n && /SKN|RTGS/.test(type)) n = (L[2] || '').replace(/^[A-Z0-9]{8}\//, '').replace(/^AP\.\s*/, '');
    n = (n || L[1] || type).replace(/^(PT\.?|CV\.?)\s+/i, function (x) { return x.toUpperCase().replace('.', ''); }).replace(/\s+/g, ' ').trim().toUpperCase();
    var dup = /^(.+?)-\1$/.exec(n); if (dup) n = dup[1];
    return n.slice(0, 45);
  }
  function enrichCIMB(t, meta) {
    var hk = holderKey(meta.name), D = t.desc.toUpperCase(), r = '';
    t.cp = cpCIMB(t); t.cpAcct = '';
    if (/^KLIRING/.test(t.cp) && t.journal) t.cpAcct = 'CEK ' + t.journal;
    if (t.cp === 'BIAYA TRANSFER/KLIRING') r = 'Biaya transaksi';
    else if (t.cp === 'BIAYA ADMIN REKENING') r = 'Biaya admin';
    else if (t.cp === 'JASA GIRO/BUNGA') r = 'Jasa giro/bunga';
    else if (t.cp === 'PAJAK (PPH)') r = 'Pajak';
    else if (hk && t.cp.replace(/^PT\s+/, '').indexOf(hk) === 0) {
      // Pindah buku ke/dari rekening sendiri di bank lain: catat banknya di kolom rekening lawan.
      r = 'Pindah buku rek. sendiri';
      var bm = /\b(BANK [A-Z]+|B INDEX|BCA|BRI|BNI)\s*\|/.exec(D) || /IBI\d+ ([A-Z0-9]{8})/.exec(D) || /BFS FR ([A-Z0-9]{8})/.exec(D) || /(?:FR|BIFAST \| \d{8})\s*([A-Z0-9]{8})/.exec(D) || /\| ([A-Z0-9]{8})\/AP\./.exec(D);
      t.cpAcct = bm ? swift(bm[1]).replace(/^B INDEX$/, 'BANK INDEX') : '';
      t.cp = meta.name.replace(/^PT\.?\s*/i, '').toUpperCase() + ' (REK SENDIRI)';
    }
    else if (/REVERSAL|KOREKSI|PEMBATALAN/.test(D)) r = 'Koreksi/reversal';
    t.netReason = r; t.net = !!r;
    t.neg = /TOLAK|RETUR|DENDA|PENALT|TUNGGAKAN|OVERDRAFT|INSUFFICIENT|DISHONOU?R|RETURN/.test(D);
  }

  /* ---------- Bank Index "Mutasi Rekening" (internet banking) ---------- */
  // Satu PDF berisi beberapa laporan bulanan berurutan ("Page x of n" per bulan). Kolom (pt, lebar 650):
  // tanggal x<100, deskripsi 120-400, status D/C 400-430, nominal (tengah <540), saldo. Satu transaksi =
  // blok baris (deskripsi di atas/bawah baris tanggal), antar baris dalam blok <=7pt.
  // Ringkasan Saldo Awal / Total Kredit / Total Debet / Saldo Akhir ada di halaman pertama dan terakhir tiap bulan.
  function numID(s) { return Math.round(parseFloat(String(s).replace(/\./g, '').replace(',', '.')) * 100) / 100; }
  var AMT_ID = /^-?\d{1,3}(?:\.\d{3})*,\d{2}$/;
  function isIndex(pages) {
    var t = pages.slice(0, 1).map(function (p) { return p.items.map(function (i) { return i.s; }).join(' '); }).join(' ');
    return /Mutasi Rekening/.test(t) && /Bank Index/i.test(t);
  }
  function parseIndex(pages) {
    var periods = [], byKey = {}, txns = [], meta = null, issues = [];
    pages.forEach(function (pg, pi) {
      var sx = (pg.width || 650) / 650, it = pg.items;
      var right = function (lab) {
        var l = it.find(function (i) { return i.s === lab && i.x < 60 * sx; });
        var v = l && it.find(function (i) { return Math.abs(i.y - l.y) < 2.5 * sx && i.x > 150 * sx && i.x < 400 * sx; });
        return v ? v.s.trim() : '';
      };
      var per = /^(\d{2}\/\d{2}\/\d{4}) s\.d\. (\d{2}\/\d{2}\/\d{4})$/.exec(right('Periode'));
      var hdr = it.find(function (i) { return i.s === 'Saldo' && i.x > 560 * sx; });
      if (!per || !hdr) return;
      if (!meta) meta = { account: right('Nomor Rekening'), name: right('Nama'), currency: right('Mata Uang') || 'IDR', bank: 'Bank Index', jenis: right('Jenis Rekening').replace(/\s*-\s*$/, '') };
      var cur = byKey[per[1]];
      if (!cur) { cur = byKey[per[1]] = { start: parseDMY(per[1]), end: parseDMY(per[2]), begin: null, totDebit: null, totCredit: null, endBal: null, idx: periods.length }; periods.push(cur); }
      // Ringkasan bulan (label di kiri, nilai di kanan baris yang sama).
      var sum = { 'Saldo Awal': 'begin', 'Total Kredit': 'totCredit', 'Total Debet': 'totDebit', 'Saldo Akhir': 'endBal' }, foot = Infinity;
      Object.keys(sum).forEach(function (lab) {
        var l = it.find(function (i) { return i.s === lab && i.x < 60 * sx; }); if (!l) return;
        foot = Math.min(foot, l.y);
        var v = it.find(function (i) { return Math.abs(i.y - l.y) < 2.5 * sx && i.x > 150 * sx && AMT_ID.test(i.s); });
        if (v) cur[sum[lab]] = numID(v.s);
      });
      it.forEach(function (i) { if (/^Page \d+ of \d+$/.test(i.s) || /^Apabila kami/.test(i.s)) foot = Math.min(foot, i.y); });
      var body = it.filter(function (i) { return i.y > hdr.y + 4 * sx && i.y < foot - 2 * sx; }).sort(function (a, b) { return a.y - b.y || a.x - b.x; });
      var lines = [];
      body.forEach(function (i) { var L = lines[lines.length - 1]; if (L && Math.abs(L.y - i.y) <= 1.5 * sx) L.items.push(i); else lines.push({ y: i.y, items: [i] }); });
      var blocks = [];
      lines.forEach(function (L) { var B = blocks[blocks.length - 1]; if (B && L.y - B.lastY <= 7.5 * sx) { B.lines.push(L); B.lastY = L.y; } else blocks.push({ lines: [L], lastY: L.y }); });
      blocks.forEach(function (B) {
        var items = [].concat.apply([], B.lines.map(function (L) { return L.items; }));
        var dt = items.filter(function (i) { return i.x < 100 * sx && /^\d{2}\/\d{2}\/\d{4}$/.test(i.s); });
        if (dt.length !== 1) { issues.push('hal ' + (pi + 1) + ': blok tanpa/lebih dari satu tanggal: ' + items.map(function (i) { return i.s; }).join(' ').slice(0, 80)); return; }
        var st = items.find(function (i) { return i.x >= 395 * sx && i.x < 435 * sx && /^[DC]$/.test(i.s); });
        var amts = items.filter(function (i) { return AMT_ID.test(i.s) && i.x > 430 * sx; });
        var nom = amts.find(function (i) { return (i.x + i.w / 2) / sx < 540; }), bal = amts.find(function (i) { return (i.x + i.w / 2) / sx >= 540; });
        var descLines = B.lines.map(function (L) { return L.items.filter(function (i) { return i.x >= 110 * sx && i.x < 395 * sx; }).map(function (i) { return i.s; }).join(' ').trim(); }).filter(Boolean);
        var amount = nom ? numID(nom.s) : 0, dc = st ? st.s : '';
        txns.push({ page: pi + 1, period: cur.idx, date: parseDMY(dt[0].s), time: '', branch: '', journal: '',
          desc: descLines.join(' | '), descLines: descLines, debit: dc === 'D' ? amount : 0, credit: dc === 'C' ? amount : 0, dc: dc, balance: bal ? numID(bal.s) : null });
      });
    });
    if (!periods.length || !txns.length) throw new Error('FORMAT');
    periods.forEach(function (p) { if (p.begin == null || p.totDebit == null || p.totCredit == null) issues.push('Ringkasan bulan ' + (p.idx + 1) + ' tidak lengkap'); p.begin = p.begin || 0; p.totDebit = p.totDebit || 0; p.totCredit = p.totCredit || 0; });
    var cnt = {}; txns.forEach(function (t) { cnt[t.period] = (cnt[t.period] || 0) + 1; t.no = cnt[t.period]; });
    var res = { meta: meta, periods: periods, txns: txns, issues: issues };
    res.txns.forEach(function (t) { enrichIndex(t, res.meta); });
    res.checks = validate(res);
    return res;
  }
  function cpIndex(t) {
    var L = t.descLines, d = t.desc.toUpperCase(), l0 = (L[0] || '').toUpperCase(), m;
    if (/BUNGA|JASA GIRO/.test(d)) return 'JASA GIRO/BUNGA';
    if (/PAJAK|PPH|TAX/.test(d)) return 'PAJAK (PPH)';
    if (/^(BIAYA|ADM|BY )/.test(d)) return 'BIAYA ADMIN REKENING';
    if (/PEMBAYARAN PINJ|^ANG(SURAN)?\b/.test(d)) return 'ANGSURAN PINJAMAN';
    if (/ASKEB|ASURANSI|PREMI/.test(d)) return 'ASURANSI';
    if (/SETOR(AN)? TUNAI|CASH DEP/.test(d)) return 'SETOR TUNAI';
    if (/TARIK(AN)? TUNAI|CASH WD/.test(d)) return 'TARIK TUNAI';
    if (/^TRF MASUK EDC/.test(l0)) return 'TRF MASUK EDC/ATM';
    if ((m = /^(?:BIFAST|TRF|TRANSFER|LLG)\s+([A-Z][A-Z .,&'-]{2,})/.exec(l0))) return m[1].replace(/\s+/g, ' ').trim().slice(0, 45);
    if ((m = /^(SKN|RTGS)\s+(\d{6,})/.exec(l0))) return m[1] + ' KE REK ' + m[2];
    if ((m = /^OB (\d{6,})/.exec(l0))) return 'PINDAH BUKU REK ' + m[1];
    return l0.slice(0, 45);
  }
  function enrichIndex(t, meta) {
    var l0 = (t.descLines[0] || '').toUpperCase(), m = /^(?:OB|SKN|RTGS|KE)\s+(\d{6,})/.exec(l0) || /^(\d{8,})\s+TGL\./.exec(l0), acct = m ? m[1] : '';
    var cp = cpIndex(t);
    // "OB <rek ini> ... - DARI <rek lain, terpotong>": kiriman masuk dari rekening Bank Index lain.
    if (acct && acct === meta.account) { var dm = /DARI\s*\|?\s*(\d+)/.exec(t.desc.toUpperCase()); acct = ''; cp = 'PINDAH BUKU DARI REK ' + (dm ? dm[1] + '…' : '?'); }
    enrichGeneric(t, meta, cp, acct);
  }
  // Netting/negative info umum untuk pembaca yang tidak punya aturan sendiri (Bank Index, pembaca tambahan).
  function enrichGeneric(t, meta, cp, acct) {
    var hk = holderKey(meta.name), D = t.desc.toUpperCase(), r = '';
    t.cp = cp; t.cpAcct = acct || '';
    if (t.cp === 'JASA GIRO/BUNGA') r = 'Jasa giro/bunga';
    else if (t.cp === 'PAJAK (PPH)') r = 'Pajak';
    else if (t.cp === 'BIAYA ADMIN REKENING') r = 'Biaya admin';
    else if (t.cp === 'BIAYA TRANSFER') r = 'Biaya transaksi';
    else if (t.cpAcct && t.cpAcct === meta.account) r = 'Rekening sendiri';
    else if (hk && t.cp.replace(/^(?:PT|CV)\.?\s+/, '').indexOf(hk) === 0) { r = 'Pindah buku rek. sendiri'; t.cp = meta.name.replace(/^(?:PT|CV)\.?\s*/i, '').replace(/\s+(?:PT|CV)$/i, '').toUpperCase() + ' (REK SENDIRI)'; }
    else if (/REVERSAL|KOREKSI|PEMBATALAN/.test(D)) r = 'Koreksi/reversal';
    t.netReason = r; t.net = !!r;
    t.neg = /TOLAK|RETUR|DENDA|PENALT|TUNGGAKAN|OVERDRAFT|INSUFFICIENT|DISHONOU?R/.test(D);
  }

  /* ---------- BCA "Laporan Mutasi Rekening" (e-statement Tahapan/Giro) ---------- */
  // Satu PDF bisa berisi beberapa bulan; tiap bulan diakhiri ringkasan SALDO AWAL / MUTASI CR / MUTASI DB / SALDO AKHIR.
  // Saldo tidak tercetak di setiap baris (hanya sebagian, mis. akhir hari / halaman): baris tanpa saldo tetap
  // terperiksa lewat saldo tercetak berikutnya dan saldo akhir bulan (res.saldoJarang).
  var BULAN_ID = { JANUARI: 1, FEBRUARI: 2, MARET: 3, APRIL: 4, MEI: 5, JUNI: 6, JULI: 7, AGUSTUS: 8, SEPTEMBER: 9, OKTOBER: 10, NOVEMBER: 11, DESEMBER: 12 };
  function isBCA(pages) {
    var t = pages.slice(0, 1).map(function (p) { return p.items.map(function (i) { return i.s; }).join(' '); }).join(' ');
    return /B\s*C\s*A\s*b\s*e\s*r\s*h\s*a\s*k/.test(t) && /NO\. REKENING/.test(t) && /PERIODE/.test(t) && /KETERANGAN/.test(t) && /MUTASI/.test(t);
  }
  function parseBCA(pages) {
    var periods = [], byKey = {}, txns = [], meta = null, issues = [], last = null;
    pages.forEach(function (pg, pi) {
      var sx = (pg.width || 595) / 595, it = pg.items;
      var val = function (lab) {
        var l = it.find(function (i) { return i.s === lab && i.x > 280 * sx && i.x < 400 * sx; });
        var v = l && it.filter(function (i) { return Math.abs(i.y - l.y) < 2.5 * sx && i.x > 425 * sx; }).sort(function (a, b) { return a.x - b.x; });
        return v ? v.map(function (i) { return i.s; }).join(' ').replace(/\s*\/\s*/g, '/').trim() : '';
      };
      var per = /^([A-Z]+)\s+(\d{4})$/.exec(val('PERIODE')), hdr = it.find(function (i) { return i.s === 'TANGGAL' && i.x < 80 * sx; });
      if (!per || !BULAN_ID[per[1]] || !hdr) return;
      var acct = val('NO. REKENING');
      if (!meta) {
        var lr = it.find(function (i) { return i.s === 'NO. REKENING'; });
        var nm = lr && it.find(function (i) { return Math.abs(i.y - lr.y) < 2.5 * sx && i.x < 200 * sx; });
        var jenis = it.find(function (i) { return /^REKENING\s/.test(i.s) && i.y < hdr.y; });
        meta = { account: acct, name: nm ? nm.s.trim() : '', currency: val('MATA UANG') || 'IDR', bank: 'BCA', jenis: jenis ? jenis.s.trim() : '' };
      } else if (acct && acct !== meta.account) issues.push('hal ' + (pi + 1) + ': nomor rekening berbeda (' + acct + ')');
      var y = +per[2], m = BULAN_ID[per[1]], k = per[2] + '-' + m;
      var cur = byKey[k];
      if (!cur) {
        var endD = new Date(Date.UTC(y, m, 0)).getUTCDate();
        cur = byKey[k] = { start: { y: y, m: m, d: 1 }, end: { y: y, m: m, d: endD }, begin: null, totDebit: null, totCredit: null, endBal: null, idx: periods.length };
        periods.push(cur); last = null;
      }
      var body = it.filter(function (i) { return i.y > hdr.y + 3 * sx && !/^Bersambung ke halaman/.test(i.s); }).sort(function (a, b) { return a.y - b.y || a.x - b.x; });
      var lines = [];
      body.forEach(function (i) { var L = lines[lines.length - 1]; if (L && Math.abs(L.y - i.y) <= 1.5 * sx) L.items.push(i); else lines.push({ y: i.y, items: [i] }); });
      var ringkasan = false;
      lines.forEach(function (L) {
        var its = L.items, lab = its.find(function (i) { return i.x > 150 * sx && i.x < 300 * sx && /^(SALDO AWAL|MUTASI CR|MUTASI DB|SALDO AKHIR)$/.test(i.s); });
        if (lab && its.some(function (i) { return i.s === ':'; })) {
          ringkasan = true;
          var v = its.filter(function (i) { return i.x > lab.x + 60 * sx && AMT.test(i.s); }).sort(function (a, b) { return a.x - b.x; })[0];
          if (v) cur[{ 'SALDO AWAL': 'begin', 'MUTASI CR': 'totCredit', 'MUTASI DB': 'totDebit', 'SALDO AKHIR': 'endBal' }[lab.s]] = num(v.s);
          return;
        }
        if (ringkasan) return;
        var dt = its.find(function (i) { return i.x < 80 * sx && /^\d{2}\/\d{2}$/.test(i.s); });
        var amts = its.filter(function (i) { return i.x > 330 * sx && AMT.test(i.s); });
        var nom = amts.find(function (i) { return (i.x + i.w / 2) / sx < 480; }), bal = amts.find(function (i) { return (i.x + i.w / 2) / sx >= 480; });
        var db = its.some(function (i) { return i.s === 'DB' && i.x > 420 * sx && i.x < 490 * sx; });
        var desc = its.filter(function (i) { return i.x >= 80 * sx && i.x < 300 * sx; }).map(function (i) { return i.s; }).join(' ').replace(/\s+/g, ' ').trim();
        var cbg = its.find(function (i) { return i.x >= 300 * sx && i.x < 340 * sx && /^\d{3,4}$/.test(i.s); });
        if (dt) {
          var d = /^(\d{2})\/(\d{2})$/.exec(dt.s), date = { y: +d[2] > m ? y - 1 : y, m: +d[2], d: +d[1] };
          if (/^SALDO AWAL$/.test(desc) && !nom) { if (bal && cur.begin == null) cur.begin = num(bal.s); last = null; return; }
          var amount = nom ? num(nom.s) : 0, dc = nom ? (db ? 'D' : 'C') : '';
          last = { page: pi + 1, period: cur.idx, date: date, time: '', branch: cbg ? cbg.s : '', journal: '', descLines: desc ? [desc] : [],
            debit: dc === 'D' ? amount : 0, credit: dc === 'C' ? amount : 0, dc: dc, balance: bal ? num(bal.s) : null };
          txns.push(last);
          if (!nom) issues.push('hal ' + (pi + 1) + ': baris tanpa nominal: ' + desc.slice(0, 60));
        } else if (last && last.period === cur.idx) {
          if (desc) last.descLines.push(desc);
          if (bal && last.balance === null && !nom) last.balance = num(bal.s);
        }
      });
    });
    if (!periods.length || !txns.length) throw new Error('FORMAT');
    periods.forEach(function (p) {
      if (p.begin == null || p.totDebit == null || p.totCredit == null || p.endBal == null) issues.push('Ringkasan ' + periodLabel(p) + ' tidak lengkap (halaman terakhir bulan itu tidak ada?)');
      p.begin = p.begin || 0; p.totDebit = p.totDebit || 0; p.totCredit = p.totCredit || 0;
    });
    var cnt = {};
    txns.forEach(function (t) { cnt[t.period] = (cnt[t.period] || 0) + 1; t.no = cnt[t.period]; t.desc = t.descLines.join(' | '); });
    var res = { meta: meta, periods: periods, txns: txns, issues: issues, saldoJarang: true };
    res.txns.forEach(function (t) { enrichGeneric(t, res.meta, cpBCA(t), ''); });
    res.checks = validate(res);
    return res;
  }
  function cpBCA(t) {
    var L = t.descLines, l0 = (L[0] || '').toUpperCase(), d = t.desc.toUpperCase(), m;
    if (/^PAJAK/.test(l0)) return 'PAJAK (PPH)';
    if (/^BUNGA|JASA GIRO/.test(l0)) return 'JASA GIRO/BUNGA';
    if (/^BIAYA ADM|^BIAYA ADMIN/.test(l0)) return 'BIAYA ADMIN REKENING';
    if (/^SETORAN|SETOR TUNAI/.test(l0)) return 'SETOR TUNAI';
    if (/^TARIKAN|TARIK TUNAI|^TARIKAN ATM/.test(l0)) return 'TARIK TUNAI';
    if ((m = /MID\s*:\s*(\d+)/.exec(d))) return 'SETTLEMENT EDC/QRIS MID ' + m[1];
    if (/BIF BIAYA TXN/.test(l0)) return 'BIAYA TRANSFER';
    // BI-FAST: [jenis, kode bank, NAMA, berita?]
    if (/^BI-FAST/.test(l0) && L[2] && /[A-Za-z]{2}/.test(L[2])) return L[2].toUpperCase().replace(TITLES, '').trim().slice(0, 45);
    // Nama lawan transaksi biasanya baris terakhir yang berisi huruf (bukan kode referensi / angka).
    for (var i = L.length - 1; i >= 1; i--) {
      var s = L[i].replace(/\s+/g, ' ').trim();
      if (!/[A-Za-z]{2}/.test(s) || /^\d[\d.,]*$/.test(s) || /\/FT[A-Z]+\/|^BIF TRANSFER|^DR \d+$|^MID\b|^\d{4}\/[A-Z]/.test(s)) continue;
      return s.toUpperCase().replace(TITLES, '').slice(0, 45);
    }
    return l0.slice(0, 45);
  }

  /* ---------- pembaca tambahan (dibuat lewat bot, aktif hanya setelah lolos cek saldo) ---------- */
  // p = { nama, cocok(pages) -> bool, parse(pages, H) -> { meta, periods, txns }, counterparty?(t) -> string }
  // periods: { start, end, begin, totDebit, totCredit, endBal? }; txns: { period, date{y,m,d}, desc, debit, credit, dc, balance }.
  var extraParsers = [];
  var HELPERS = { parseDMY: parseDMY, parseDMonY: parseDMonY, numID: numID, num: num, AMT_ID: AMT_ID };
  function addParser(p) {
    if (!p || typeof p.cocok !== 'function' || typeof p.parse !== 'function' || !p.nama) throw new Error('PEMBACA');
    extraParsers = extraParsers.filter(function (x) { return x.nama !== p.nama; }).concat([p]);
  }
  function finishExtra(p, pages) {
    var res = p.parse(pages, HELPERS);
    if (!res || !res.meta || !res.periods || !res.periods.length || !res.txns || !res.txns.length) throw new Error('FORMAT');
    res.meta.bank = res.meta.bank || p.nama; res.meta.currency = res.meta.currency || 'IDR';
    res.periods.forEach(function (q, i) { q.idx = i; });
    var cnt = {};
    res.txns.forEach(function (t) {
      cnt[t.period] = (cnt[t.period] || 0) + 1; t.no = cnt[t.period];
      t.desc = String(t.desc || ''); t.descLines = t.descLines || t.desc.split(' | ');
      t.debit = r2(+t.debit || 0); t.credit = r2(+t.credit || 0); t.dc = t.dc || (t.debit ? 'D' : t.credit ? 'C' : '');
      t.time = t.time || ''; t.branch = t.branch || ''; t.journal = t.journal || '';
      enrichGeneric(t, res.meta, String((p.counterparty ? p.counterparty(t) : cpIndex(t)) || '').toUpperCase().slice(0, 45), '');
    });
    res.pembaca = p.nama; res.issues = res.issues || [];
    res.checks = validate(res);
    return res;
  }

  /** Pilih parser sesuai bank. Melempar Error('FORMAT') kalau tidak ada yang cocok. */
  function parse(pages) {
    if (isCIMB(pages)) return parseCIMB(pages);
    if (isIndex(pages)) return parseIndex(pages);
    if (isBCA(pages)) return parseBCA(pages);
    // BNI dulu (pembaca bawaan); pembaca tambahan hanya dicoba untuk PDF yang tidak dikenali.
    try { return parseBNI(pages); } catch (e) { if (!e || e.message !== 'FORMAT') throw e; }
    for (var k = 0; k < extraParsers.length; k++) {
      var ok = false;
      try { ok = extraParsers[k].cocok(pages); } catch (e) { ok = false; }
      if (ok) return finishExtra(extraParsers[k], pages);
    }
    throw new Error('FORMAT');
  }

  /* ---------- counterparty, netting, negative info ---------- */
  var TITLES = /^(?:Sdri|Sdr|Sdra|Ibu|Bpk|Bapak|Saudara|Saudari|Tn|Ny|Nn|Mr|Mrs|Ms)\.?\s+/i;
  function clean(n) {
    return n.replace(/nullnull/gi, '').replace(/\s+Transfer ke .*$/i, '').replace(/\s+Lainnya\b.*$/i, '').replace(/\s+-\s*$/, '').replace(/\s+/g, ' ').trim();
  }
  function counterparty(t) {
    var d = t.desc.toUpperCase();
    if (/^BY TRX/.test(d)) return { name: 'BIAYA TRANSFER', acct: '' };
    if (/JASA GIRO|^BUNGA/.test(d)) return { name: 'JASA GIRO/BUNGA', acct: '' };
    if (/^PPH\b|PAJAK/.test(d)) return { name: 'PAJAK (PPH)', acct: '' };
    if (/BIAYA ADM/.test(d)) return { name: 'BIAYA ADMIN REKENING', acct: '' };
    if (/SETOR TUNAI \|/.test(d) && !/PEMINDAHAN/.test(d)) return { name: 'SETOR TUNAI - ' + clean(t.desc.split('|').slice(1).join(' ')).toUpperCase(), acct: '' };
    if (/^KREDIT LAIN-LAIN|^DEBET LAIN-LAIN/.test(d)) {
      var rest = t.desc.split('|').slice(1).join(' ').replace(/^\s*\d+\s+/, '').split('/')[0];
      return { name: clean(rest).toUpperCase() || d.split('|')[0].trim(), acct: '' };
    }
    var parts = t.desc.split('|').map(function (s) { return s.trim(); });
    var pi = -1;
    for (var i = 0; i < parts.length; i++) if (/PEMINDAHAN (DARI|KE)/i.test(parts[i])) { pi = i; break; }
    if (pi >= 0) {
      var m = /PEMINDAHAN (?:DARI|KE)\s+(\d{5,})?\s*(.*)$/i.exec(parts[pi]);
      var acct = m && m[1] ? m[1] : '';
      var nm = m ? clean(m[2].replace(TITLES, '')) : '';
      if (!/[A-Za-z]{2}/.test(nm)) {
        // echannel layout: acct | card | name
        nm = '';
        for (var j = pi + 1; j < parts.length; j++) {
          var c = clean(parts[j].replace(TITLES, ''));
          if (/[A-Za-z]{2}/.test(c) && !/^\d+$/.test(c)) { nm = c; break; }
        }
        if (/^(BNI DIRECT|TRF TO:.*)$/i.test(nm)) nm = '';
        if (nm && /^[\d\s]+$/.test(nm)) nm = '';
      }
      return { name: (nm || (acct ? 'REK ' + acct : 'PEMINDAHAN')).toUpperCase(), acct: acct };
    }
    return { name: clean(t.desc.split('|')[0]).toUpperCase().slice(0, 40), acct: '' };
  }
  function holderKey(name) {
    var w = (name || '').toUpperCase().replace(/[,.()]/g, ' ').split(/\s+/).filter(function (x) { return x && !/^(PT|CV|TBK|UD|PD|KOPERASI|IDR)$/.test(x); });
    return w.slice(0, 2).join(' ');
  }
  function netRule(t, meta) {
    var d = t.desc.toUpperCase(), hk = holderKey(meta.name);
    if (/^BY TRX/.test(d)) return 'Biaya transaksi';
    if (/BIAYA ADM/.test(d)) return 'Biaya admin';
    if (/JASA GIRO|^BUNGA/.test(d)) return 'Jasa giro/bunga';
    if (/^PPH\b|PAJAK/.test(d)) return 'Pajak';
    if (/PEMINDAHAN/.test(d)) {
      if (t.cpAcct && t.cpAcct === meta.account) return 'Rekening sendiri';
      if (hk && t.cp.indexOf(hk) === 0) return 'Pindah buku rek. sendiri';
    }
    if (/REVERSAL|KOREKSI|PEMBATALAN/.test(d)) return 'Koreksi/reversal';
    return '';
  }
  function negRule(t) {
    var d = t.desc.toUpperCase();
    return /TOLAK|RETUR|DENDA|PENALT|PINALTI|TUNGGAKAN|OVERDRAFT|SALDO TIDAK CUKUP|DISHONOU?R/.test(d) ? 'x' : '';
  }
  function enrich(res) {
    res.txns.forEach(function (t) {
      var c = counterparty(t); t.cp = c.name; t.cpAcct = c.acct;
      t.netReason = netRule(t, res.meta); t.net = !!t.netReason; t.neg = negRule(t) === 'x';
    });
  }

  function validate(res) {
    var c = { balanceOk: true, badRows: [], periods: [] };
    res.periods.forEach(function (p) {
      var bal = p.begin, d = 0, k = 0, n = 0;
      res.txns.forEach(function (t, i) {
        if (t.period !== p.idx) return;
        n++; bal = r2(bal - t.debit + t.credit); d += t.debit; k += t.credit;
        if (t.balance === null && res.saldoJarang && t.date && t.dc) return;
        if (t.balance === null || Math.abs(bal - t.balance) > 0.005 || !t.date || !t.dc) { c.balanceOk = false; c.badRows.push(i); bal = t.balance === null ? bal : t.balance; }
      });
      // Saldo akhir hanya dicek kalau PDF mencantumkannya (CIMB); BNI tidak punya baris saldo akhir.
      var endOk = p.endBal == null ? !res.saldoJarang : Math.abs(r2(p.begin - d + k) - p.endBal) < 0.01;
      c.periods.push({ idx: p.idx, n: n, debitOk: Math.abs(r2(d) - p.totDebit) < 0.01, creditOk: Math.abs(r2(k) - p.totCredit) < 0.01, endOk: endOk, debit: r2(d), credit: r2(k) });
    });
    c.totalsOk = c.periods.every(function (p) { return p.debitOk && p.creditOk && p.endOk; });
    return c;
  }

  function periodLabel(p) { return p.start ? BULAN[p.start.m - 1] + ' ' + p.start.y : 'Periode ' + (p.idx + 1); }
  function summary(res) {
    return res.periods.map(function (p) {
      var s = { label: periodLabel(p), fd: 0, nd: 0, fk: 0, nk: 0, nfd: 0, nnd: 0, nfk: 0, nnk: 0 };
      res.txns.forEach(function (t) {
        if (t.period !== p.idx) return;
        if (t.debit > 0) { s.fd++; s.nd += t.debit; if (t.net) { s.nfd++; s.nnd += t.debit; } }
        if (t.credit > 0) { s.fk++; s.nk += t.credit; if (t.net) { s.nfk++; s.nnk += t.credit; } }
      });
      return s;
    });
  }

  /* ---------- Excel ---------- */
  function buildWorkbook(ExcelJS, res, opts) {
    opts = opts || {};
    var wb = new ExcelJS.Workbook();
    wb.creator = 'Olah Rekening Koran';
    wb.calcProperties = { fullCalcOnLoad: true };
    var F = { name: 'Arial', size: 10 }, FB = { name: 'Arial', size: 10, bold: true };
    var NUM = '#,##0.00', GREY = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBFBFBF' } };
    var HEAD = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
    var XF = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
    var dt = function (d) { return d ? new Date(Date.UTC(d.y, d.m - 1, d.d)) : null; };
    var M = res.meta;
    var RT = opts.resultType || 'ALL';
    var inOri = RT === 'ALL' || RT === 'CONVERT', inSme = RT === 'ALL' || RT === 'SME', inBB = RT === 'ALL' || RT === 'BB', inSrh = RT !== 'CONVERT';

    // File_Info
    var fi = wb.addWorksheet('File_Info');
    fi.getColumn(2).width = 28; fi.getColumn(3).width = 60;
    var c0 = res.checks;
    [['File Name : ', opts.fileName || ''], ['Bank : ', M.bank], ['No. Rekening : ', M.account], ['Nama Rekening : ', M.name], ['Mata Uang : ', M.currency],
     ['Periode : ', res.periods.length ? fmtD(res.periods[0].start) + ' s/d ' + fmtD(res.periods[res.periods.length - 1].end) : ''],
     ['Jumlah Transaksi : ', res.txns.length], ['Cek Saldo Berjalan : ', c0.balanceOk ? 'COCOK' : 'ADA SELISIH (' + c0.badRows.length + ' baris)'],
     ['Cek Total vs Header PDF : ', c0.totalsOk ? 'COCOK' : 'ADA SELISIH'], ['Dibuat : ', opts.created || '']].forEach(function (r, i) {
      var row = fi.getRow(i + 2); row.getCell(2).value = r[0]; row.getCell(3).value = r[1]; row.getCell(2).font = FB; row.getCell(3).font = F;
    });

    // Data_Ori
    if (inOri) {
    var ori = wb.addWorksheet('Data_Ori');
    var oh = ['NO', 'HALAMAN', 'TANGGAL', 'JAM', 'CABANG', 'JURNAL', 'KETERANGAN', 'NOMINAL', 'DB/CR', 'SALDO'];
    var ow = [6, 9, 12, 9, 28, 10, 70, 18, 7, 18];
    oh.forEach(function (h, i) { var c = ori.getRow(1).getCell(i + 2); c.value = h; c.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = HEAD; ori.getColumn(i + 2).width = ow[i]; });
    res.txns.forEach(function (t, i) {
      var row = ori.getRow(i + 2);
      [t.no, t.page, dt(t.date), t.time, t.branch, t.journal, t.desc, t.debit || t.credit, t.dc, t.balance].forEach(function (v, j) { var c = row.getCell(j + 2); c.value = v; c.font = F; });
      row.getCell(4).numFmt = 'd-mmm-yy'; row.getCell(9).numFmt = NUM; row.getCell(11).numFmt = NUM;
    });
    ori.views = [{ state: 'frozen', ySplit: 1 }];
    }

    // Data_SME rows: per period a "Saldo Awal" row then its transactions
    var smeRows = []; // {kind:'open'|'tx', p, t, ti}
    res.periods.forEach(function (p) {
      smeRows.push({ kind: 'open', p: p });
      res.txns.forEach(function (t, ti) { if (t.period === p.idx) smeRows.push({ kind: 'tx', p: p, t: t, ti: ti }); });
    });
    var HDR = ['TANGGAL', 'KETERANGAN', 'DEBIT', 'KREDIT', 'SALDO (ORI)', 'SALDO (PERHITUNGAN)', 'CHECK_ACCURACY', 'COUNTERPARTY', 'NETTING_OFF', 'NEGATIVE_INFO', 'NO_REK_LAWAN', 'ALASAN_NETTING'];
    var W = [14, 60, 18, 18, 18, 20, 16, 40, 13, 15, 18, 24];
    function headerRow(ws) {
      HDR.forEach(function (h, i) { var c = ws.getRow(1).getCell(i + 2); c.value = h; c.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = HEAD; c.alignment = { vertical: 'middle' }; ws.getColumn(i + 2).width = W[i]; });
      ws.getColumn(1).width = 4;
      ws.views = [{ state: 'frozen', ySplit: 1 }];
    }
    var rowOfTx = {};
    smeRows.forEach(function (o, i) { if (o.kind === 'tx') rowOfTx[o.ti] = i + 2; });
    var sme = inSme ? wb.addWorksheet('Data_SME') : null;
    if (inSme) headerRow(sme);
    if (inSme) smeRows.forEach(function (o, i) {
      var r = i + 2, row = sme.getRow(r);
      if (o.kind === 'open') {
        row.getCell(2).value = dt(o.p.start); row.getCell(3).value = 'Saldo Awal'; row.getCell(4).value = 0; row.getCell(5).value = 0;
        row.getCell(6).value = o.p.begin; row.getCell(7).value = { formula: 'F' + r }; row.getCell(9).value = 'SALDO AWAL';
        for (var k = 2; k <= 13; k++) row.getCell(k).font = FB;
      } else {
        var t = o.t; rowOfTx[o.ti] = r;
        row.getCell(2).value = dt(t.date); row.getCell(3).value = t.desc; row.getCell(4).value = t.debit; row.getCell(5).value = t.credit;
        row.getCell(6).value = t.balance; row.getCell(7).value = { formula: 'ROUND(G' + (r - 1) + '-D' + r + '+E' + r + ',2)' };
        row.getCell(9).value = t.cp; row.getCell(10).value = t.net ? 'x' : null; row.getCell(11).value = t.neg ? 'x' : null;
        row.getCell(12).value = t.cpAcct || null; row.getCell(13).value = t.netReason || null;
        for (var k2 = 2; k2 <= 13; k2++) row.getCell(k2).font = F;
      }
      row.getCell(8).value = { formula: 'ABS(ROUND(F' + r + '-G' + r + ',2))' };
      row.getCell(2).numFmt = 'd-mmm-yy'; [4, 5, 6, 7, 8].forEach(function (k) { row.getCell(k).numFmt = NUM; });
      row.getCell(10).fill = XF; row.getCell(10).alignment = { horizontal: 'center' }; row.getCell(11).alignment = { horizontal: 'center' };
    });
    var lastSme = smeRows.length + 1;

    // SRH (daily end balance)
    var days = [];
    res.periods.forEach(function (p) {
      if (!p.start || !p.end) return;
      var bal = p.begin;
      var txs = res.txns.filter(function (t) { return t.period === p.idx; });
      var j = 0;
      for (var d = Date.UTC(p.start.y, p.start.m - 1, p.start.d); d <= Date.UTC(p.end.y, p.end.m - 1, p.end.d); d += 86400000) {
        var dd = new Date(d), dk = dd.getUTCFullYear() * 10000 + (dd.getUTCMonth() + 1) * 100 + dd.getUTCDate();
        while (j < txs.length && txs[j].date && key(txs[j].date) <= dk) { if (txs[j].balance !== null) bal = txs[j].balance; j++; }
        days.push([dd, bal]);
      }
    });
    var srhLast = days.length + 1;
    var SR = 'SRH!$C$2:$C$' + srhLast, SD = 'SRH!$B$2:$B$' + srhLast;

    function summaryBlock(ws, n, cps, crit, openF, closeF) {
      var R = function (c) { return c + '2:' + c + n; };
      var b = n + 5;
      var put = function (r, label, f, fmt, hdr) {
        var a = ws.getRow(r).getCell(2), v = ws.getRow(r).getCell(3);
        a.value = label; a.font = hdr ? FB : F; if (hdr) a.fill = GREY;
        if (f !== undefined && f !== null) { v.value = typeof f === 'string' ? { formula: f } : f; v.numFmt = fmt || '#,##0'; v.font = FB; }
      };
      put(b, 'Check Accurary', 'COUNTIF(' + R('H') + ',">0.001")', null, true);
      put(b + 1, 'Negative Info Check', 'COUNTIF(' + R('K') + ',"x")', null, true);
      put(b + 3, 'Summary', null, null, true);
      put(b + 4, 'Frekuensi Transaksi Debet', 'COUNTIF(' + R('D') + ',">0")');
      put(b + 5, 'Amount Transaksi Debet', 'SUMIF(' + R('D') + ',">0")', NUM);
      put(b + 6, 'Frekuensi Transaksi Kredit', 'COUNTIF(' + R('E') + ',">0")');
      put(b + 7, 'Amount Transaksi Kredit', 'SUMIF(' + R('E') + ',">0")', NUM);
      put(b + 9, 'Netting Frekuensi Debet', 'COUNTIFS(' + R('D') + ',">0",' + R('J') + ',"x")');
      put(b + 10, 'Netting Amount Debet', 'SUMIFS(' + R('D') + ',' + R('D') + ',">0",' + R('J') + ',"x")', NUM);
      put(b + 11, 'Netting Frekuensi Kredit', 'COUNTIFS(' + R('E') + ',">0",' + R('J') + ',"x")');
      put(b + 12, 'Netting Amount Kredit', 'SUMIFS(' + R('E') + ',' + R('E') + ',">0",' + R('J') + ',"x")', NUM);
      put(b + 14, 'After Netting Frekuensi Transaksi Debet', 'C' + (b + 4) + '-C' + (b + 9));
      put(b + 15, 'After Netting Amount Transaksi Debet', 'C' + (b + 5) + '-C' + (b + 10), NUM);
      put(b + 16, 'After Netting Frekuensi Transaksi Kredit', 'C' + (b + 6) + '-C' + (b + 11));
      put(b + 17, 'After Netting Amount Transaksi Kredit', 'C' + (b + 7) + '-C' + (b + 12), NUM);
      put(b + 19, 'Saldo Awal', openF, NUM);
      put(b + 20, 'Saldo Akhir', closeF, NUM);
      if (crit) {
        put(b + 21, 'Minimum Saldo', 'IFERROR(_xlfn.MINIFS(' + SR + ',' + crit + '),0)', NUM);
        put(b + 22, 'Maksimum Saldo', 'IFERROR(_xlfn.MAXIFS(' + SR + ',' + crit + '),0)', NUM);
        put(b + 23, 'Saldo Rata-rata Debet', 'IFERROR(AVERAGEIFS(' + SR + ',' + SR + ',"<0",' + crit + '),0)', NUM);
        put(b + 24, 'Saldo Rata-rata Kredit', 'IFERROR(AVERAGEIFS(' + SR + ',' + SR + ',">0",' + crit + '),0)', NUM);
      } else {
        put(b + 21, 'Minimum Saldo', 'IFERROR(MIN(' + SR + '),0)', NUM);
        put(b + 22, 'Maksimum Saldo', 'IFERROR(MAX(' + SR + '),0)', NUM);
        put(b + 23, 'Saldo Rata-rata Debet', 'IFERROR(AVERAGEIFS(' + SR + ',' + SR + ',"<0"),0)', NUM);
        put(b + 24, 'Saldo Rata-rata Kredit', 'IFERROR(AVERAGEIFS(' + SR + ',' + SR + ',">0"),0)', NUM);
      }
      put(b + 25, 'Limit PRK');
      ws.getRow(b + 25).getCell(3).fill = XF;
      put(b + 26, 'Utilisasi Kredit', 'IFERROR(C' + (b + 23) + '/C' + (b + 25) + ',0)', '0.0%');
      put(b + 28, 'Frekuensi Negative Info', 'COUNTIF(' + R('K') + ',"x")');
      put(b + 29, 'Total Nominal Negative info', 'SUMIFS(' + R('D') + ',' + R('D') + ',">0",' + R('K') + ',"x")+SUMIFS(' + R('E') + ',' + R('E') + ',">0",' + R('K') + ',"x")', NUM);
      var t0 = b + 31;
      ['Counter Party', 'Name', 'Total Frekuensi Debet', 'Total Nominal Debet', 'Total Frekuensi Kredit', 'Total Nominal Kredit', 'Netting Debet', 'Netting Kredit'].forEach(function (h, i) {
        var c = ws.getRow(t0).getCell(i + 2); c.value = h; c.font = FB; c.fill = GREY; c.alignment = { wrapText: true, vertical: 'middle' };
      });
      cps.forEach(function (name, i) {
        var r = t0 + 1 + i, row = ws.getRow(r);
        row.getCell(2).value = i + 1; row.getCell(3).value = name;
        row.getCell(4).value = { formula: 'COUNTIFS(' + R('I') + ',C' + r + ',' + R('D') + ',">0")' };
        row.getCell(5).value = { formula: 'SUMIFS(' + R('D') + ',' + R('I') + ',C' + r + ',' + R('D') + ',">0")' };
        row.getCell(6).value = { formula: 'COUNTIFS(' + R('I') + ',C' + r + ',' + R('E') + ',">0")' };
        row.getCell(7).value = { formula: 'SUMIFS(' + R('E') + ',' + R('I') + ',C' + r + ',' + R('E') + ',">0")' };
        row.getCell(8).value = { formula: 'SUMIFS(' + R('D') + ',' + R('I') + ',C' + r + ',' + R('J') + ',"x")' };
        row.getCell(9).value = { formula: 'SUMIFS(' + R('E') + ',' + R('I') + ',C' + r + ',' + R('J') + ',"x")' };
        for (var k = 2; k <= 9; k++) { row.getCell(k).font = F; if (k >= 5 && k !== 6) row.getCell(k).numFmt = NUM; }
      });
      return b;
    }
    var cpsAll = uniqSorted(res.txns.map(function (t) { return t.cp; }));
    if (inSme) summaryBlock(sme, lastSme, cpsAll, null, 'F2', 'F' + lastSme);

    // per-month sheets; netting/negative columns follow Data_SME
    if (inSme) res.periods.forEach(function (p) {
      var ws = wb.addWorksheet('SME_' + (p.start ? BULAN[p.start.m - 1] + (res.periods.some(function (q) { return q !== p && q.start && q.start.m === p.start.m; }) ? '_' + p.start.y : '') : (p.idx + 1)));
      headerRow(ws);
      var r = 2;
      var open = ws.getRow(r);
      open.getCell(2).value = dt(p.start); open.getCell(3).value = 'Saldo Awal'; open.getCell(4).value = 0; open.getCell(5).value = 0; open.getCell(6).value = p.begin;
      open.getCell(7).value = { formula: 'F2' }; open.getCell(8).value = { formula: 'ABS(ROUND(F2-G2,2))' }; open.getCell(9).value = 'SALDO AWAL';
      for (var k = 2; k <= 13; k++) open.getCell(k).font = FB;
      open.getCell(2).numFmt = 'd-mmm-yy'; [4, 5, 6, 7, 8].forEach(function (k) { open.getCell(k).numFmt = NUM; });
      var cps = [];
      res.txns.forEach(function (t, ti) {
        if (t.period !== p.idx) return;
        r++; var row = ws.getRow(r), sr = rowOfTx[ti];
        row.getCell(2).value = dt(t.date); row.getCell(3).value = t.desc; row.getCell(4).value = t.debit; row.getCell(5).value = t.credit; row.getCell(6).value = t.balance;
        row.getCell(7).value = { formula: 'ROUND(G' + (r - 1) + '-D' + r + '+E' + r + ',2)' }; row.getCell(8).value = { formula: 'ABS(ROUND(F' + r + '-G' + r + ',2))' };
        row.getCell(9).value = t.cp;
        row.getCell(10).value = { formula: 'IF(Data_SME!J' + sr + '="","",Data_SME!J' + sr + ')', result: t.net ? 'x' : '' };
        row.getCell(11).value = { formula: 'IF(Data_SME!K' + sr + '="","",Data_SME!K' + sr + ')', result: t.neg ? 'x' : '' };
        row.getCell(12).value = t.cpAcct || null; row.getCell(13).value = t.netReason || null;
        for (var k3 = 2; k3 <= 13; k3++) row.getCell(k3).font = F;
        row.getCell(2).numFmt = 'd-mmm-yy'; [4, 5, 6, 7, 8].forEach(function (k) { row.getCell(k).numFmt = NUM; });
        row.getCell(10).alignment = { horizontal: 'center' }; row.getCell(11).alignment = { horizontal: 'center' };
        cps.push(t.cp);
      });
      var crit = p.start && p.end ? SD + ',">="&DATE(' + p.start.y + ',' + p.start.m + ',' + p.start.d + '),' + SD + ',"<="&DATE(' + p.end.y + ',' + p.end.m + ',' + p.end.d + ')' : null;
      summaryBlock(ws, r, uniqSorted(cps), crit, 'F2', 'F' + r);
      ws.getCell('O1').value = 'Kolom NETTING_OFF & NEGATIVE_INFO di sheet ini mengikuti Data_SME. Ubah tanda x di Data_SME.';
      ws.getCell('O1').font = { name: 'Arial', size: 9, italic: true, color: { argb: 'FF7F7F7F' } };
    });

    // Data_BB (signed mutation layout)
    if (inBB) {
      var bb = wb.addWorksheet('Data_BB');
      var BH = ['NAMA', 'BANK', 'CURRENCY', 'EXCHANGE', 'NO REKENING', 'DATE', 'COUNTERPARTY', 'BANK CPTY', 'MUTASI', 'SALDO', 'DESC ORI', 'DEBIT / KREDIT', 'MONTH_DATE', 'NETTING TRANS', 'NEGATIVE INFO'];
      var BW = [34, 11, 10, 10, 14, 12, 38, 12, 18, 18, 60, 9, 11, 9, 9];
      BH.forEach(function (h, i) { var c = bb.getRow(1).getCell(i + 2); c.value = h; c.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = HEAD; bb.getColumn(i + 2).width = BW[i]; });
      bb.getColumn(1).width = 4; bb.views = [{ state: 'frozen', ySplit: 1 }];
      var bankName = 'Bank ' + (M.bank || '');
      smeRows.forEach(function (o, i) {
        var r = i + 2, row = bb.getRow(r);
        var base = [M.name, bankName, M.currency, null, M.account];
        base.forEach(function (v, j) { row.getCell(j + 2).value = v; });
        if (o.kind === 'open') {
          row.getCell(7).value = dt(o.p.start); row.getCell(8).value = 'saldo awal'; row.getCell(10).value = 0; row.getCell(11).value = o.p.begin; row.getCell(12).value = 'Saldo Awal';
        } else {
          var t = o.t, nx = smeRows[i + 1];
          row.getCell(7).value = dt(t.date); row.getCell(8).value = t.cp; row.getCell(9).value = null;
          row.getCell(10).value = r2(t.credit - t.debit);
          var eod = !nx || nx.kind !== 'tx' || !nx.t.date || !t.date || key(nx.t.date) !== key(t.date);
          row.getCell(11).value = eod ? t.balance : null;
          row.getCell(12).value = t.desc;
          if (inSme) {
            row.getCell(15).value = { formula: 'IF(Data_SME!J' + r + '="","",Data_SME!J' + r + ')', result: t.net ? 'x' : '' };
            row.getCell(16).value = { formula: 'IF(Data_SME!K' + r + '="","",Data_SME!K' + r + ')', result: t.neg ? 'x' : '' };
          } else { row.getCell(15).value = t.net ? 'x' : null; row.getCell(16).value = t.neg ? 'x' : null; }
        }
        row.getCell(13).value = { formula: 'IF(J' + r + '<0,"D",IF(J' + r + '>0,"K",""))' };
        row.getCell(14).value = { formula: 'TEXT(G' + r + ',"YYYYMM")' };
        for (var k = 2; k <= 16; k++) row.getCell(k).font = o.kind === 'open' ? FB : F;
        row.getCell(7).numFmt = 'd-mmm-yy'; row.getCell(10).numFmt = NUM; row.getCell(11).numFmt = NUM;
        [13, 14, 15, 16].forEach(function (k) { row.getCell(k).alignment = { horizontal: 'center' }; });
        if (!inSme) row.getCell(15).fill = XF;
      });
      var n = smeRows.length + 1, Rb = function (c) { return c + '2:' + c + n; }, b = n + 5;
      var putb = function (r, label, f, fmt, hdr) {
        var a = bb.getRow(r).getCell(2), v = bb.getRow(r).getCell(3);
        a.value = label; a.font = hdr ? FB : F; if (hdr) a.fill = GREY;
        if (f !== undefined && f !== null) { v.value = typeof f === 'string' ? { formula: f } : f; v.numFmt = fmt || '#,##0'; v.font = FB; }
      };
      putb(b, 'Negative Info Check', 'COUNTIF(' + Rb('P') + ',"x")', null, true);
      putb(b + 2, 'Summary', null, null, true);
      putb(b + 3, 'Frekuensi Transaksi Debet', 'COUNTIF(' + Rb('M') + ',"D")');
      putb(b + 4, 'Amount Transaksi Debet', '-1*SUMIFS(' + Rb('J') + ',' + Rb('M') + ',"D")', NUM);
      putb(b + 5, 'Frekuensi Transaksi Kredit', 'COUNTIF(' + Rb('M') + ',"K")');
      putb(b + 6, 'Amount Transaksi Kredit', 'SUMIFS(' + Rb('J') + ',' + Rb('M') + ',"K")', NUM);
      putb(b + 8, 'Netting Frekuensi Debet', 'COUNTIFS(' + Rb('M') + ',"D",' + Rb('O') + ',"x")');
      putb(b + 9, 'Netting Amount Debet', '-1*SUMIFS(' + Rb('J') + ',' + Rb('M') + ',"D",' + Rb('O') + ',"x")', NUM);
      putb(b + 10, 'Netting Frekuensi Kredit', 'COUNTIFS(' + Rb('M') + ',"K",' + Rb('O') + ',"x")');
      putb(b + 11, 'Netting Amount Kredit', 'SUMIFS(' + Rb('J') + ',' + Rb('M') + ',"K",' + Rb('O') + ',"x")', NUM);
      putb(b + 13, 'After Netting Frekuensi Transaksi Debet', 'C' + (b + 3) + '-C' + (b + 8));
      putb(b + 14, 'After Netting Amount Transaksi Debet', 'C' + (b + 4) + '-C' + (b + 9), NUM);
      putb(b + 15, 'After Netting Frekuensi Transaksi Kredit', 'C' + (b + 5) + '-C' + (b + 10));
      putb(b + 16, 'After Netting Amount Transaksi Kredit', 'C' + (b + 6) + '-C' + (b + 11), NUM);
      var lastTx = res.txns.length ? res.txns[res.txns.length - 1].balance : null;
      putb(b + 18, 'Saldo Awal', 'K2', NUM);
      putb(b + 19, 'Saldo Akhir', lastTx, NUM);
      putb(b + 20, 'Saldo Rata-rata Debet', 'IFERROR(AVERAGEIFS(' + SR + ',' + SR + ',"<0"),0)', NUM);
      putb(b + 21, 'Saldo Rata-rata Kredit', 'IFERROR(AVERAGEIFS(' + SR + ',' + SR + ',">0"),0)', NUM);
      putb(b + 22, 'Limit PRK'); bb.getRow(b + 22).getCell(3).fill = XF;
      putb(b + 23, 'Utilisasi Kredit', 'IFERROR(C' + (b + 20) + '/C' + (b + 22) + ',0)', '0.0%');
      putb(b + 25, 'Frekuensi Negative Info', 'COUNTIF(' + Rb('P') + ',"x")');
      putb(b + 26, 'Total Nominal Negative info', '-1*SUMIFS(' + Rb('J') + ',' + Rb('M') + ',"D",' + Rb('P') + ',"x")+SUMIFS(' + Rb('J') + ',' + Rb('M') + ',"K",' + Rb('P') + ',"x")', NUM);
      var t0 = b + 28;
      ['Counter Party', 'Name', 'Total Frekuensi Debet', 'Total Nominal Debet', 'Total Frekuensi Kredit', 'Total Nominal Kredit'].forEach(function (h, i) { var c = bb.getRow(t0).getCell(i + 2); c.value = h; c.font = FB; c.fill = GREY; c.alignment = { wrapText: true }; });
      cpsAll.forEach(function (name, i) {
        var r = t0 + 1 + i, row = bb.getRow(r);
        row.getCell(2).value = i + 1; row.getCell(3).value = name;
        row.getCell(4).value = { formula: 'COUNTIFS(' + Rb('H') + ',C' + r + ',' + Rb('M') + ',"D")' };
        row.getCell(5).value = { formula: '-1*SUMIFS(' + Rb('J') + ',' + Rb('H') + ',C' + r + ',' + Rb('M') + ',"D")' };
        row.getCell(6).value = { formula: 'COUNTIFS(' + Rb('H') + ',C' + r + ',' + Rb('M') + ',"K")' };
        row.getCell(7).value = { formula: 'SUMIFS(' + Rb('J') + ',' + Rb('H') + ',C' + r + ',' + Rb('M') + ',"K")' };
        for (var k = 2; k <= 7; k++) { row.getCell(k).font = F; if (k === 5 || k === 7) row.getCell(k).numFmt = NUM; }
      });
    }

    if (inSrh) {
    var srh = wb.addWorksheet('SRH');
    srh.getColumn(2).width = 14; srh.getColumn(3).width = 20;
    ['TANGGAL', 'SALDO (SRH)'].forEach(function (h, i) { var c = srh.getRow(1).getCell(i + 2); c.value = h; c.font = FB; c.fill = GREY; });
    days.forEach(function (x, i) { var row = srh.getRow(i + 2); row.getCell(2).value = x[0]; row.getCell(2).numFmt = 'd-mmm-yy'; row.getCell(3).value = x[1]; row.getCell(3).numFmt = NUM; row.getCell(2).font = F; row.getCell(3).font = F; });
    var ar = srh.getRow(srhLast + 1); ar.getCell(2).value = 'Average SRH'; ar.getCell(2).font = FB; ar.getCell(3).value = { formula: 'AVERAGE(C2:C' + srhLast + ')' }; ar.getCell(3).numFmt = NUM; ar.getCell(3).font = FB;
    }
    return wb;
  }
  function uniqSorted(a) { var s = {}; a.forEach(function (x) { if (x) s[x] = 1; }); return Object.keys(s).sort(function (x, y) { return x.localeCompare(y); }); }
  function fmtD(d) { return d ? ('0' + d.d).slice(-2) + '/' + ('0' + d.m).slice(-2) + '/' + d.y : ''; }

  return { extractPages: extractPages, parse: parse, parseBNI: parseBNI, parseCIMB: parseCIMB, isCIMB: isCIMB, parseIndex: parseIndex, isIndex: isIndex, parseBCA: parseBCA, isBCA: isBCA, addParser: addParser, finishExtra: finishExtra, buildWorkbook: buildWorkbook, summary: summary, validate: validate, periodLabel: periodLabel, fmtD: fmtD, netRule: netRule, BULAN: BULAN };
})();
if (typeof module !== 'undefined') module.exports = RK;
