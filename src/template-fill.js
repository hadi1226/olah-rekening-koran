/*
 * Isi template Excel "analisa rekening koran" (sheet "Bank 1".."Bank 10") dari hasil RK.parse.
 * Dipakai di browser (tombol di tab Convert Result) dan Node (skill OpenClaw).
 *
 * File diedit langsung di level XML (JSZip), bukan dibuka-tulis ulang dengan ExcelJS, supaya
 * dropdown (form control), proteksi sheet, gambar, link eksternal dan rumus template tetap utuh.
 *
 * Per sheet Bank N (satu rekening, maksimal 6 bulan):
 *   C1 nama bank, C2 no. rekening, C3 pemilik, C4 jenis rekening, B7 mata uang (dropdown),
 *   E5 jumlah bulan (dropdown), F3:F8 bulan (dropdown), C12/H12/.. label bulan per blok.
 *   PENGENDAPAN (baris 17-48): tanggal + saldo akhir hari itu; baris pertama tgl awal periode,
 *     baris terakhir hari sesudah akhir periode (tanpa saldo) supaya jumlah hari pas.
 *   MUTASI (baris 57-380): daftar nominal debet dan kredit, HANYA transaksi yang tidak dinetting.
 */
(function (root) {
  'use strict';
  var BLOCKS = [ // kolom per blok bulan: tanggal, saldo, debet, kredit (label bulan = kolom saldo baris 12)
    { tgl: 'A', saldo: 'C', deb: 'C', kre: 'D' }, { tgl: 'F', saldo: 'H', deb: 'H', kre: 'I' },
    { tgl: 'K', saldo: 'M', deb: 'M', kre: 'N' }, { tgl: 'P', saldo: 'R', deb: 'R', kre: 'S' },
    { tgl: 'U', saldo: 'W', deb: 'W', kre: 'X' }, { tgl: 'Z', saldo: 'AB', deb: 'AB', kre: 'AC' }
  ];
  var PEN_ROW0 = 17, PEN_ROWS = 32, MUT_ROW0 = 57, MUT_ROWS = 324, MAX_BANK = 10;
  var CURRENCY = { IDR: 2, USD: 3, SGD: 4, GBP: 5, EUR: 6, JPY: 7 }; // urutan Parameter!C4:C10 (C4 kosong = 1)
  var BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

  function colNum(c) { var n = 0; for (var i = 0; i < c.length; i++) n = n * 26 + c.charCodeAt(i) - 64; return n; }
  function splitAddr(a) { var m = /^([A-Z]+)(\d+)$/.exec(a); return { col: m[1], row: +m[2] }; }
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function serial(d) { return Date.UTC(d.y, d.m - 1, d.d) / 86400000 + 25569; } // tanggal Excel (sistem 1900)
  function nextDay(d) { var t = new Date(Date.UTC(d.y, d.m - 1, d.d + 1)); return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() }; }
  function same(a, b) { return a && b && a.y === b.y && a.m === b.m && a.d === b.d; }
  function rel(base, target) { // "xl/worksheets/sheet2.xml" + "../ctrlProps/x.xml" -> "xl/ctrlProps/x.xml"
    if (target.charAt(0) === '/') return target.slice(1);
    var p = base.split('/'); p.pop();
    target.split('/').forEach(function (s) { if (s === '..') p.pop(); else if (s !== '.') p.push(s); });
    return p.join('/');
  }
  function relsOf(xml) {
    var out = {}, re = /<Relationship\b[^>]*>/g, m;
    while ((m = re.exec(xml))) {
      var id = /\bId="([^"]+)"/.exec(m[0]), t = /\bTarget="([^"]+)"/.exec(m[0]), ty = /\bType="([^"]+)"/.exec(m[0]);
      if (id && t) out[id[1]] = { target: t[1], type: ty ? ty[1] : '' };
    }
    return out;
  }

  /* ---------- edit sel di XML sheet ---------- */
  // edits: { "A17": {n: 46143} | {s: "teks"} | null (kosongkan) }, style: { "A17": idxStyleBaru }
  function patchSheet(xml, edits, styleFor, skipped) {
    var a = xml.indexOf('<sheetData'), b = xml.indexOf('</sheetData>');
    if (a < 0) throw new Error('TEMPLATE');
    var open = xml.slice(a, xml.indexOf('>', a) + 1), selfClosing = /\/>$/.test(open);
    var inner = selfClosing ? '' : xml.slice(a + open.length, b);
    var rows = [], byNum = {}, re = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g, m;
    while ((m = re.exec(inner))) {
      var r = { num: +/\br="(\d+)"/.exec(m[1])[1], attrs: m[1], cells: [], dirty: false, raw: m[0] };
      var cre = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, c;
      while ((c = cre.exec(m[2] || ''))) r.cells.push({ ref: /\br="([A-Z]+\d+)"/.exec(c[1])[1], attrs: c[1], body: c[2] || '', raw: c[0] });
      rows.push(r); byNum[r.num] = r;
    }
    Object.keys(edits).forEach(function (addr) {
      var e = edits[addr], p = splitAddr(addr), row = byNum[p.row];
      if (!row) { row = { num: p.row, attrs: ' r="' + p.row + '"', cells: [], dirty: true }; rows.push(row); byNum[p.row] = row; }
      var cell = row.cells.find(function (x) { return x.ref === addr; });
      if (cell && /<f[\s>]/.test(cell.body)) { skipped.push(addr); return; } // jangan timpa rumus template
      var sm = cell && /\bs="(\d+)"/.exec(cell.attrs), s = styleFor && styleFor[addr] != null ? styleFor[addr] : sm ? sm[1] : null;
      var sa = s != null ? ' s="' + s + '"' : '', x;
      if (e == null) x = '<c r="' + addr + '"' + sa + '/>';
      else if (e.n != null) x = '<c r="' + addr + '"' + sa + '><v>' + e.n + '</v></c>';
      else x = '<c r="' + addr + '"' + sa + ' t="inlineStr"><is><t xml:space="preserve">' + esc(e.s) + '</t></is></c>';
      if (cell) { cell.raw = x; } else row.cells.push({ ref: addr, raw: x });
      row.dirty = true;
    });
    rows.sort(function (x, y) { return x.num - y.num; });
    var body = rows.map(function (r) {
      if (!r.dirty) return r.raw;
      r.cells.sort(function (x, y) { return colNum(splitAddr(x.ref).col) - colNum(splitAddr(y.ref).col); });
      var attrs = r.attrs.replace(/\s+spans="[^"]*"/, ''); // spans hanya petunjuk; dibuang karena kolom bisa bertambah
      return r.cells.length ? '<row' + attrs + '>' + r.cells.map(function (c) { return c.raw; }).join('') + '</row>' : '<row' + attrs + '/>';
    }).join('');
    return xml.slice(0, a) + open.replace(/\/>$/, '>') + body + '</sheetData>' + (selfClosing ? xml.slice(a + open.length) : xml.slice(b + '</sheetData>'.length));
  }

  /* ---------- gaya tanggal: salin gaya sel lalu ganti format angka ---------- */
  function dateStyler(stylesXml) {
    var a = stylesXml.indexOf('<cellXfs'), b = stylesXml.indexOf('</cellXfs>');
    var head = stylesXml.slice(a, stylesXml.indexOf('>', a) + 1);
    var xfs = stylesXml.slice(a + head.length, b).match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || [];
    var added = [], cache = {};
    return {
      get: function (s) {
        s = s == null ? 0 : +s;
        if (cache[s] == null) {
          var base = xfs[s] || xfs[0];
          var x = base.replace(/\bnumFmtId="\d+"/, 'numFmtId="14"');
          x = /applyNumberFormat=/.test(x) ? x.replace(/applyNumberFormat="\d"/, 'applyNumberFormat="1"') : x.replace(/^<xf\b/, '<xf applyNumberFormat="1"');
          added.push(x); cache[s] = xfs.length + added.length - 1;
        }
        return cache[s];
      },
      xml: function () {
        if (!added.length) return stylesXml;
        var n = xfs.length + added.length;
        return stylesXml.slice(0, a) + head.replace(/count="\d+"/, 'count="' + n + '"') + xfs.join('') + added.join('') + stylesXml.slice(b);
      }
    };
  }

  /* ---------- isi satu rekening ke satu sheet ---------- */
  function plan(res, warn) {
    var edits = {}, dates = [], P = res.periods.slice();
    if (P.length > BLOCKS.length) { warn.push('Rekening ' + (res.meta.account || '') + ' punya ' + P.length + ' bulan; hanya 6 bulan terakhir yang dimasukkan.'); P = P.slice(-BLOCKS.length); }
    var stat = { bulan: [], pengendapan: 0, debet: 0, kredit: 0, nDebet: 0, nKredit: 0, dibuang: 0 };
    var M = res.meta;
    edits.C1 = { s: M.bank || '' }; edits.C2 = { s: M.account || '' }; edits.C3 = { s: M.name || '' }; edits.C4 = { s: M.product || '' };
    var cur = CURRENCY[(M.currency || 'IDR').toUpperCase()];
    if (!cur) { warn.push('Mata uang ' + M.currency + ' tidak ada di daftar template; pilih manual di sheet.'); cur = 2; }
    else if (cur !== 2) warn.push('Rekening ' + M.currency + ': isi kurs (Rate, sel D6) secara manual.');
    var ctrl = { $B$7: cur, $E$5: P.length + 1 };
    edits.B7 = { n: cur }; edits.E5 = { n: P.length + 1 };
    var lastStart = null;
    BLOCKS.forEach(function (bk, k) {
      var p = P[k];
      // bulan untuk dropdown: nilai = nomor bulan + 1 (Parameter!E4 kosong). Blok kosong melanjutkan bulan sebelumnya.
      var mo = p && p.start ? p.start.m : lastStart ? (lastStart.m % 12) + 1 : k + 1;
      lastStart = p && p.start ? p.start : { m: mo };
      ctrl['$F$' + (3 + k)] = mo + 1; edits['F' + (3 + k)] = { n: mo + 1 };
      edits[bk.saldo + '12'] = p && p.start ? { s: BULAN[p.start.m - 1] + ' ' + p.start.y } : null;
      var pen = [], deb = [], kre = [];
      if (p) {
        var tx = res.txns.filter(function (t) { return t.period === p.idx; });
        var first = p.start || (tx[0] && tx[0].date);
        if (first) {
          var close = {}; tx.forEach(function (t) { if (t.date && t.balance != null) close[serial(t.date)] = t.balance; });
          var s0 = serial(first);
          pen.push({ d: first, v: close[s0] != null ? close[s0] : p.begin });
          Object.keys(close).map(Number).filter(function (s) { return s > s0; }).sort(function (x, y) { return x - y; }).forEach(function (s) {
            var t = tx.find(function (x) { return x.date && serial(x.date) === s; });
            pen.push({ d: t.date, v: close[s] });
          });
          var end = p.end || tx[tx.length - 1].date;
          pen.push({ d: nextDay(end), v: null }); // penutup: jumlah hari baris terakhir = sampai akhir periode
        }
        tx.forEach(function (t) {
          if (t.net) { stat.dibuang++; return; }
          if (t.debit > 0) deb.push(t.debit);
          if (t.credit > 0) kre.push(t.credit);
        });
        if (pen.length > PEN_ROWS) { warn.push('Bulan ' + (k + 1) + ': ' + pen.length + ' tanggal saldo, template hanya ' + PEN_ROWS + ' baris; sisanya tidak masuk.'); pen = pen.slice(0, PEN_ROWS); }
        [['debet', deb], ['kredit', kre]].forEach(function (x) {
          if (x[1].length > MUT_ROWS) throw new Error('KEPENUHAN:' + (p.start ? BULAN[p.start.m - 1] + ' ' + p.start.y : 'bulan ' + (k + 1)) + ':' + x[0] + ':' + x[1].length);
        });
        stat.bulan.push(p.start ? BULAN[p.start.m - 1] + ' ' + p.start.y : 'Periode ' + (k + 1));
        stat.pengendapan += pen.length; stat.nDebet += deb.length; stat.nKredit += kre.length;
        stat.debet += deb.reduce(function (a, v) { return a + v; }, 0); stat.kredit += kre.reduce(function (a, v) { return a + v; }, 0);
      }
      for (var i = 0; i < PEN_ROWS; i++) {
        var r = PEN_ROW0 + i, e = pen[i];
        edits[bk.tgl + r] = e ? { n: serial(e.d), date: true } : null;
        edits[bk.saldo + r] = e && e.v != null ? { n: e.v } : null;
      }
      for (var j = 0; j < MUT_ROWS; j++) {
        var rr = MUT_ROW0 + j;
        edits[bk.deb + rr] = deb[j] != null ? { n: deb[j] } : null;
        edits[bk.kre + rr] = kre[j] != null ? { n: kre[j] } : null;
      }
    });
    stat.debet = Math.round(stat.debet * 100) / 100; stat.kredit = Math.round(stat.kredit * 100) / 100;
    return { edits: edits, ctrl: ctrl, stat: stat };
  }

  /**
   * @param JSZip   konstruktor JSZip
   * @param data    isi file template (ArrayBuffer/Uint8Array/Buffer)
   * @param list    hasil RK.parse per rekening (urutan = Bank 1, Bank 2, ...); netting dari t.net
   * @param opts    { type: 'uint8array' | 'nodebuffer' | 'blob' }
   * @returns Promise<{ data, laporan: [{sheet, bank, rekening, nama, bulan[], pengendapan, nDebet, nKredit, debet, kredit, dibuang}], peringatan: [] }>
   * Error('TEMPLATE') kalau file bukan template analisa (tidak ada sheet "Bank 1"),
   * Error('KEPENUHAN:<bulan>:<debet|kredit>:<n>') kalau satu bulan lebih dari 324 transaksi di satu sisi.
   */
  function fill(JSZip, data, list, opts) {
    opts = opts || {};
    var warn = [], laporan = [];
    if (list.length > MAX_BANK) { warn.push('Template hanya punya ' + MAX_BANK + ' sheet Bank; rekening ke-11 dst. tidak dimasukkan.'); list = list.slice(0, MAX_BANK); }
    return JSZip.loadAsync(data).then(function (zip) {
      var wbFile = zip.file('xl/workbook.xml'), relFile = zip.file('xl/_rels/workbook.xml.rels');
      if (!wbFile || !relFile) throw new Error('TEMPLATE');
      return Promise.all([wbFile.async('string'), relFile.async('string'), zip.file('xl/styles.xml').async('string')]).then(function (x) {
        var wb = x[0], rels = relsOf(x[1]), styler = dateStyler(x[2]);
        var sheets = {};
        (wb.match(/<sheet\b[^>]*>/g) || []).forEach(function (s) {
          var name = /\bname="([^"]+)"/.exec(s)[1], id = /\br:id="([^"]+)"/.exec(s)[1];
          if (rels[id]) sheets[name.replace(/&amp;/g, '&')] = rel('xl/workbook.xml', rels[id].target);
        });
        if (!sheets['Bank 1']) throw new Error('TEMPLATE');
        var jobs = list.map(function (res, i) {
          var name = 'Bank ' + (i + 1), path = sheets[name];
          if (!path) { warn.push('Sheet "' + name + '" tidak ada di template; rekening ' + (res.meta.account || i + 1) + ' dilewati.'); return null; }
          var pl = plan(res, warn), relPath = path.replace(/([^/]+)$/, '_rels/$1.rels');
          return zip.file(path).async('string').then(function (sx) {
            // gaya tanggal untuk kolom tanggal pengendapan
            var styleFor = {};
            Object.keys(pl.edits).forEach(function (a) {
              if (pl.edits[a] && pl.edits[a].date) {
                var m = new RegExp('<c r="' + a + '"[^>]*?\\bs="(\\d+)"').exec(sx);
                styleFor[a] = styler.get(m ? m[1] : 0);
              }
            });
            var skipped = [];
            zip.file(path, patchSheet(sx, pl.edits, styleFor, skipped));
            if (skipped.length) warn.push(name + ': sel berumus tidak ditimpa: ' + skipped.slice(0, 8).join(', ') + (skipped.length > 8 ? ', ...' : ''));
            laporan.push(Object.assign({ sheet: name, bank: res.meta.bank || '', rekening: res.meta.account || '', nama: res.meta.name || '' }, pl.stat));
            // dropdown: pilihan disimpan di ctrlProps (sel) dan VML (x:Sel); samakan dengan nilai sel tertaut
            var rf = zip.file(relPath);
            if (!rf) return null;
            return rf.async('string').then(function (rx) {
              var rr = relsOf(rx), work = [];
              Object.keys(rr).forEach(function (k) {
                var t = rel(path, rr[k].target), f = zip.file(t);
                if (!f) return;
                if (/ctrlProp$/.test(rr[k].type)) work.push(f.async('string').then(function (cx) {
                  var lk = /fmlaLink="([^"]+)"/.exec(cx);
                  if (lk && pl.ctrl[lk[1]] != null) zip.file(t, /\bsel="\d+"/.test(cx) ? cx.replace(/\bsel="\d+"/, 'sel="' + pl.ctrl[lk[1]] + '"') : cx.replace(/<formControlPr\b/, '<formControlPr sel="' + pl.ctrl[lk[1]] + '"'));
                }));
                if (/vmlDrawing$/.test(rr[k].type)) work.push(f.async('string').then(function (vx) {
                  zip.file(t, vx.replace(/<x:ClientData\b[\s\S]*?<\/x:ClientData>/g, function (cd) {
                    var lk = /<x:FmlaLink>([^<]+)<\/x:FmlaLink>/.exec(cd);
                    if (!lk || pl.ctrl[lk[1]] == null) return cd;
                    return /<x:Sel>/.test(cd) ? cd.replace(/<x:Sel>\d+<\/x:Sel>/, '<x:Sel>' + pl.ctrl[lk[1]] + '</x:Sel>') : cd.replace(/<\/x:ClientData>/, '<x:Sel>' + pl.ctrl[lk[1]] + '</x:Sel></x:ClientData>');
                  }));
                }));
              });
              return Promise.all(work);
            });
          });
        });
        return Promise.all(jobs).then(function () {
          zip.file('xl/styles.xml', styler.xml());
          // Nilai rumus yang tersimpan sudah usang: minta Excel menghitung ulang semua saat file dibuka.
          var wb2 = /<calcPr\b/.test(wb) ? wb.replace(/<calcPr\b([^>]*?)\s*(\/?)>/, function (m0, at, sl) { return '<calcPr' + at.replace(/\s*fullCalcOnLoad="[^"]*"/, '') + ' fullCalcOnLoad="1"' + sl + '>'; })
            : wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
          zip.file('xl/workbook.xml', wb2);
          laporan.sort(function (a, b) { return +a.sheet.slice(5) - +b.sheet.slice(5); });
          return zip.generateAsync({ type: opts.type || 'uint8array', compression: 'DEFLATE' });
        }).then(function (out) { return { data: out, laporan: laporan, peringatan: warn }; });
      });
    });
  }

  var RKT = { fill: fill, MAX_BANK: MAX_BANK, MUT_ROWS: MUT_ROWS };
  if (typeof module !== 'undefined' && module.exports) module.exports = RKT; else root.RKT = RKT;
})(typeof self !== 'undefined' ? self : this);
