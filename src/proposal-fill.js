/*
 * Mengisi template Word "Standard Penyajian Proposal RSME" (docx) dari konten JSON.
 *
 * Kode ini hanya menaruh teks di tempatnya; isi proposal (kalimat, angka) disusun agen
 * mengikuti proposal.md. File diedit di level XML (JSZip) supaya format, lebar tabel dan
 * gambar template tetap utuh.
 *
 *   peta(JSZip, buf)            -> { tabel: [{ no, baris: [[teks sel]] }], paragraf: [teks] }
 *   isi(JSZip, buf, konten)     -> { data (Buffer), laporan: { diisi, tidakKetemu: [] } }
 *
 * konten = {
 *   bersihkan: true,        // buang halaman petunjuk di awal + semua teks panduan (sorotan kuning/biru,
 *                           // huruf merah/abu-abu) + kotak yang isinya hanya panduan
 *   tabel: [ { no, sel: { "baris,kolom": "teks" | ["baris 1", "baris 2"] }, klonBaris: [baris, jumlah], hapusBaris: [baris...] } ],
 *   hapusTabel: [no...],    // tabel yang tidak relevan (mis. pembelian properti, kontraktor)
 *   paragraf: [ { cari: "teks di paragraf template", isi: "teks" | ["baris"...] | null } ]  // urut dokumen; null = hapus
 * }
 * Nomor tabel = urutan tabel paling dalam (leaf) seperti di peta(), dihitung SEBELUM pengisian.
 * Baris teks: awali "**" dan akhiri "**" untuk huruf tebal. Semua teks baru Arial 9.
 */
(function (root) {
  'use strict';

  var FONT = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>';
  var SZ = '<w:sz w:val="18"/><w:szCs w:val="18"/>';

  function esc(t) { return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function unesc(t) { return t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); }
  function teks(x) { var o = '', re = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g, m; while ((m = re.exec(x))) o += m[1]; return unesc(o); }

  // Rentang [awal, akhir) elemen <tag> seimbang (boleh bersarang) di s, mulai dari posisi from.
  function spans(s, tag, from, to) {
    var re = new RegExp('<' + tag + '(?=[\\s>/])[^>]*?(/?)>|</' + tag + '>', 'g'), out = [], d = 0, st = 0, m;
    re.lastIndex = from || 0;
    var end = to == null ? s.length : to;
    while ((m = re.exec(s)) && m.index < end) {
      if (m[0].charAt(1) === '/') { d--; if (d === 0) out.push([st, m.index + m[0].length]); }
      else if (m[1] === '/') { if (d === 0) out.push([m.index, m.index + m[0].length]); }
      else { if (d === 0) st = m.index; d++; }
    }
    return out;
  }
  function parts(s, tag) { return spans(s, tag).map(function (r) { return s.slice(r[0], r[1]); }); }

  // Tabel paling dalam (tanpa tabel di dalamnya), urut dokumen.
  function leafTables(s) {
    var out = [], re = /<w:tbl>/g, m;
    while ((m = re.exec(s))) {
      var r = spans(s, 'w:tbl', m.index)[0];
      if (s.slice(r[0], r[1]).split('<w:tbl>').length === 2) out.push(r);
    }
    return out;
  }

  function bodyRange(x) { var a = x.indexOf('<w:body>') + 8; return [a, x.lastIndexOf('</w:body>')]; }
  function topLevel(x) {
    var b = bodyRange(x), out = [], re = /<w:(p|tbl|sectPr)(?=[\s>/])[^>]*?(\/?)>/g, m;
    re.lastIndex = b[0];
    while ((m = re.exec(x)) && m.index < b[1]) {
      if (m[2] === '/') { out.push([m.index, m.index + m[0].length, m[1]]); continue; }
      var r = spans(x, 'w:' + m[1], m.index)[0];
      out.push([r[0], r[1], m[1]]); re.lastIndex = r[1];
    }
    return out;
  }

  var PANDUAN = /<w:highlight\b|<w:color w:val="(?:FF0000|808080)"/;
  function rPr(r) { var m = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(r); return m ? m[0] : ''; }

  // Buang run panduan; paragraf yang tadinya bertulisan lalu jadi kosong ikut dibuang.
  function bersihkanPanduan(xml) {
    return xml.replace(/<w:p(?=[\s>])[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g, function (p) {
      if (p.slice(-2) === '/>' || p.indexOf('<w:tbl>') >= 0) return p;
      var sebelum = teks(p);
      if (!sebelum.trim()) return p;
      var q = p.replace(/<w:r(?=[\s>])[^>]*>[\s\S]*?<\/w:r>/g, function (r) { return PANDUAN.test(rPr(r)) ? '' : r; });
      return teks(q).trim() ? q : (/<w:drawing\b|<w:pict\b/.test(q) ? q : '');
    });
  }

  function bersihkan(x) {
    // 1. Halaman petunjuk: semua elemen sebelum tabel pertama yang berisi "INFORMASI HASIL SLIK CHECKING".
    var top = topLevel(x), mulai = -1;
    for (var i = 0; i < top.length; i++) if (top[i][2] === 'tbl' && /INFORMASI HASIL SLIK CHECKING/.test(teks(x.slice(top[i][0], top[i][1])))) { mulai = i; break; }
    if (mulai > 0) x = x.slice(0, top[0][0]) + x.slice(top[mulai][0]);
    // 2. Teks panduan.
    x = bersihkanPanduan(x);
    // 3. Tabel tingkat atas yang tidak bertulisan lagi (kotak panduan) beserta satu paragraf kosong sesudahnya.
    top = topLevel(x);
    for (var j = top.length - 1; j >= 0; j--) {
      var t = top[j];
      if (t[2] !== 'tbl' || teks(x.slice(t[0], t[1])).trim() || /<w:drawing\b|<w:pict\b/.test(x.slice(t[0], t[1]))) continue;
      var akhir = t[1], n = top[j + 1];
      if (n && n[2] === 'p' && n[0] === akhir && !teks(x.slice(n[0], n[1])).trim()) akhir = n[1];
      x = x.slice(0, t[0]) + x.slice(akhir);
    }
    return x;
  }

  // Properti paragraf (tanpa properti run bawaan paragraf) dan properti run pertama yang bersih.
  function pPr(p, buangNomor) {
    var m = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(p), pp = m ? m[0] : '';
    pp = pp.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/, '');
    if (buangNomor) pp = pp.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, '');
    return pp;
  }
  function runPr(p) {
    var runs = p.match(/<w:r(?=[\s>])[^>]*>[\s\S]*?<\/w:r>/g) || [], r = '';
    for (var i = 0; i < runs.length; i++) { var x = rPr(runs[i]); if (!PANDUAN.test(x) && teks(runs[i]).trim()) { r = x; break; } }
    if (!r) r = '<w:rPr>' + FONT + SZ + '</w:rPr>';
    r = r.replace(/<w:highlight[^>]*\/>|<w:color [^>]*\/>|<w:shd [^>]*\/>|<w:b\/>|<w:bCs\/>|<w:i\/>|<w:iCs\/>|<w:u [^>]*\/>|<w:rFonts [^>]*\/>|<w:sz [^>]*\/>|<w:szCs [^>]*\/>/g, '');
    return r.replace('<w:rPr>', '<w:rPr>' + FONT).replace('</w:rPr>', SZ + '</w:rPr>');
  }
  function paragraf(pp, rp, baris) {
    var t = String(baris), tebal = /^\*\*[\s\S]*\*\*$/.test(t);
    if (tebal) { t = t.slice(2, -2); rp = rp.replace('<w:rPr>', '<w:rPr><w:b/><w:bCs/>'); }
    return '<w:p>' + pp + '<w:r>' + rp + '<w:t xml:space="preserve">' + esc(t) + '</w:t></w:r></w:p>';
  }
  // Paragraf template yang bernomor/berbullet: baris yang diawali "❖" memakai bullet template
  // (tanda "❖" di teks dibuang supaya tidak dobel); baris lain ("-", "✓", "a.", "1.", teks biasa)
  // tanpa bullet, menjorok sejajar teks bullet.
  function barisBernomor(pp, rp, b) {
    if (pp.indexOf('<w:numPr>') < 0) return paragraf(pp, rp, b);
    var t = String(b), tebal = /^\*\*[\s\S]*\*\*$/.test(t), inti = tebal ? t.slice(2, -2) : t;
    if (/^\s*❖/.test(inti)) {
      inti = inti.replace(/^\s*❖\s*/, '');
      return paragraf(pp, rp, tebal ? '**' + inti + '**' : inti);
    }
    var m = /<w:ind [^>]*w:left="(\d+)"/.exec(pp), kiri = m ? +m[1] : 720;
    var pp2 = pp.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, '').replace(/<w:ind [^>]*\/>/, '');
    pp2 = pp2.replace('<w:pPr>', '<w:pPr><w:ind w:left="' + kiri + '"/>');
    // urutan elemen pPr: ind harus setelah numPr/tabs/spacing; taruh sebelum jc/contextualSpacing/rPr kalau ada
    pp2 = pp2.replace(/^(<w:pPr>)(<w:ind [^>]*\/>)([\s\S]*?)(<w:contextualSpacing\/>|<w:jc |<\/w:pPr>)/, '$1$3$2$4');
    return paragraf(pp2, rp, t);
  }
  function daftarBaris(v) { return Array.isArray(v) ? v : [v == null ? '' : v]; }

  function isiSel(cell, v) {
    var ps = spans(cell, 'w:p'), p0 = cell.slice(ps[0][0], ps[0][1]);
    var pp = pPr(p0, true), rp = runPr(p0);
    var baru = daftarBaris(v).map(function (b) { return paragraf(pp, rp, b); }).join('');
    return cell.slice(0, ps[0][0]) + baru + cell.slice(ps[ps.length - 1][1]);
  }

  function editTabel(t, op) {
    // Urutan: klonBaris -> sel -> hapusBaris (nomor baris sel dan hapusBaris = sesudah klon).
    var rows = parts(t, 'w:tr');
    if (op.klonBaris) {
      var src = rows[op.klonBaris[0]], tambah = '';
      for (var k = 0; k < op.klonBaris[1]; k++) tambah += src;
      var at = t.indexOf(src) + src.length;
      t = t.slice(0, at) + tambah + t.slice(at); rows = parts(t, 'w:tr');
    }
    var salah = [];
    Object.keys(op.sel || {}).forEach(function (key) {
      var rc = key.split(',').map(Number), rs = spans(t, 'w:tr'), r = rs[rc[0]];
      if (!r) { salah.push(key); return; }
      var row = t.slice(r[0], r[1]), cs = spans(row, 'w:tc'), c = cs[rc[1]];
      if (!c) { salah.push(key); return; }
      var cell = row.slice(c[0], c[1]), row2 = row.slice(0, c[0]) + isiSel(cell, op.sel[key]) + row.slice(c[1]);
      t = t.slice(0, r[0]) + row2 + t.slice(r[1]);
    });
    if (op.hapusBaris) {
      var rs = spans(t, 'w:tr');
      op.hapusBaris.slice().sort(function (a, b) { return b - a; }).forEach(function (i) {
        if (rs[i]) t = t.slice(0, rs[i][0]) + t.slice(rs[i][1]); else salah.push('hapusBaris ' + i);
      });
    }
    return { t: t, salah: salah };
  }

  function peta(JSZip, buf) {
    return JSZip.loadAsync(buf).then(function (zip) {
      var f = zip.file('word/document.xml');
      if (!f) throw new Error('BUKAN_DOCX');
      return f.async('string').then(function (x) {
        var tabel = leafTables(x).map(function (r, no) {
          return { no: no, baris: parts(x.slice(r[0], r[1]), 'w:tr').map(function (row) { return parts(row, 'w:tc').map(function (c) { return teks(c).replace(/\s+/g, ' ').trim().slice(0, 80); }); }) };
        });
        var paragrafList = [];
        x.replace(/<w:p(?=[\s>])[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g, function (p) { var t = teks(p).trim(); if (t) paragrafList.push(t.slice(0, 120)); return p; });
        return { tabel: tabel, paragraf: paragrafList };
      });
    });
  }

  function isi(JSZip, buf, konten) {
    konten = konten || {};
    return JSZip.loadAsync(buf).then(function (zip) {
      var f = zip.file('word/document.xml');
      if (!f) throw new Error('BUKAN_DOCX');
      return f.async('string').then(function (x) {
        var lap = { tabelDiisi: 0, paragrafDiisi: 0, tidakKetemu: [] };
        // Tabel: dari nomor terbesar supaya posisi tabel sebelumnya tidak bergeser.
        var leaf = leafTables(x), ops = {};
        (konten.tabel || []).forEach(function (op) { (ops[op.no] = ops[op.no] || []).push(op); });
        (konten.hapusTabel || []).forEach(function (no) { (ops[no] = ops[no] || []).push({ hapus: true }); });
        Object.keys(ops).map(Number).sort(function (a, b) { return b - a; }).forEach(function (no) {
          var r = leaf[no];
          if (!r) { lap.tidakKetemu.push('tabel ' + no); return; }
          var t = x.slice(r[0], r[1]), hapus = false;
          ops[no].forEach(function (op) {
            if (op.hapus) { hapus = true; return; }
            var e = editTabel(t, op); t = e.t;
            e.salah.forEach(function (k) { lap.tidakKetemu.push('tabel ' + no + ' sel ' + k); });
          });
          if (hapus) t = '';
          x = x.slice(0, r[0]) + t + x.slice(r[1]); lap.tabelDiisi++;
        });
        // Paragraf: urut dokumen, pencarian dimulai setelah paragraf terakhir yang diganti
        // (dan tidak pernah di halaman petunjuk awal, yang memuat kotak teks bergambar).
        var cur = 0, top = topLevel(x);
        for (var i = 0; i < top.length; i++) if (/INFORMASI HASIL SLIK CHECKING/.test(teks(x.slice(top[i][0], top[i][1])))) { cur = top[i][0]; break; }
        (konten.paragraf || []).forEach(function (op) {
          var re = /<w:p(?=[\s>])[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g, m;
          re.lastIndex = cur;
          while ((m = re.exec(x))) {
            var p = m[0];
            if (p.indexOf('<w:tbl>') >= 0 || teks(p).indexOf(op.cari) < 0) continue;
            var baru = '';
            if (op.isi != null) {
              var pp = pPr(p, op.nomor === false), rp = runPr(p);
              baru = daftarBaris(op.isi).map(function (b) { return barisBernomor(pp, rp, b); }).join('');
            }
            x = x.slice(0, m.index) + baru + x.slice(m.index + p.length);
            cur = m.index + baru.length; lap.paragrafDiisi++;
            return;
          }
          lap.tidakKetemu.push('paragraf "' + op.cari + '"');
        });
        if (konten.bersihkan) x = bersihkan(x);
        // Word menganggap file rusak kalau sel tabel tidak diakhiri paragraf (mis. setelah tabel di dalamnya
        // dihapus atau isinya hanya panduan).
        x = x.replace(/(<\/w:tbl>|<\/w:tcPr>|<w:tc(?:\s[^>]*)?>)(\s*)<\/w:tc>/g, '$1$2<w:p/></w:tc>');
        // Baris kosong di akhir sel (ruang ketik template) dibuang selama sebelumnya masih paragraf,
        // supaya kotak tidak meluber jadi kotak kosong di halaman berikutnya.
        var P0 = '<w:p(?:\\s[^>]*)?>(?:(?!<\\/w:p>|<w:t[ >]|<w:drawing|<w:pict|<w:br |<w:txbxContent)[\\s\\S])*?<\\/w:p>|<w:p\\/>';
        var reEkor = new RegExp('(<\\/w:p>|<w:p\\/>)\\s*(?:' + P0 + ')\\s*(<\\/w:tc>)', 'g'), sblm;
        do { sblm = x; x = x.replace(reEkor, '$1$2'); } while (x !== sblm);
        // Paragraf berisi page break saja (+ baris kosong sebelumnya) diganti "pageBreakBefore" di paragraf
        // berikutnya: kalau kotak sebelumnya pas memenuhi halaman, tidak muncul halaman kosong.
        var reBrk = new RegExp('(?:(?:' + P0 + ')\\s*)*<w:p(?:\\s[^>]*)?>(?:<w:pPr>(?:(?!<\\/w:pPr>)[\\s\\S])*<\\/w:pPr>)?<w:r(?:\\s[^>]*)?>(?:<w:rPr>(?:(?!<\\/w:rPr>)[\\s\\S])*<\\/w:rPr>)?(?:<w:lastRenderedPageBreak\\/>)?<w:br w:type="page"\\/><\\/w:r><\\/w:p>\\s*(<w:p(?:\\s[^>]*)?>)(<w:pPr>(?:<w:pStyle [^>]*\\/>)?(?:<w:keepNext\\/>)?(?:<w:keepLines\\/>)?(?:<w:pageBreakBefore\\/>)?)?', 'g');
        x = x.replace(reBrk, function (m, p, pp) { if (pp && pp.indexOf('pageBreakBefore') >= 0) return p + pp; return p +(pp || '<w:pPr>') + '<w:pageBreakBefore/>' + (pp ? '' : '</w:pPr>'); });
        zip.file('word/document.xml', x);
        return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }).then(function (data) { return { data: data, laporan: lap }; });
      });
    });
  }

  var api = { peta: peta, isi: isi, _teks: teks };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.RKP = api;
})(this);
