/*
 * Pembaca SLIK OJK (iDeb, "Informasi Debitur") dari PDF digital, dan penyusun daftar kewajiban
 * untuk sheet AK template analisa. Dipakai di browser dan Node (skill OpenClaw).
 *
 *   RKS.isSlik(pages)              true kalau PDF adalah laporan iDeb SLIK
 *   RKS.parse(pages)               { debitur, laporan, posisi, ringkasan, fasilitas[], cek, peringatan[] }
 *   RKS.kewajiban(sliks, opts)     baris tabel kewajiban (Rp) + catatan, setelah rencana/take over
 *
 * Pembacaan berdasar label ("Plafon", "Suku Bunga/Imbalan", ...), bukan posisi x, karena posisi kolom
 * sedikit berbeda antar laporan. Hasil dicek ke "Ringkasan Fasilitas" halaman 1: jumlah baki debet
 * semua fasilitas Kredit/Pembiayaan harus sama dengan angka ringkasan.
 */
(function (root) {
  'use strict';
  var BULAN = { januari: 1, februari: 2, maret: 3, april: 4, mei: 5, juni: 6, juli: 7, agustus: 8, september: 9, oktober: 10, november: 11, desember: 12 };
  // Kode pelapor (sandi bank) -> nama singkat untuk kolom Bank
  var BANK = {
    '002': 'BRI', '008': 'Mandiri', '009': 'BNI', '011': 'Danamon', '013': 'Permata', '014': 'BCA', '016': 'Maybank',
    '019': 'Panin', '022': 'CIMB Niaga', '028': 'OCBC', '037': 'Artha Graha', '046': 'DBS', '061': 'ANZ', '087': 'HSBC',
    '097': 'Mayapada', '110': 'BJB', '147': 'Muamalat', '153': 'Sinarmas', '200': 'BTN', '213': 'BTPN', '426': 'Mega',
    '441': 'KB Bukopin', '451': 'BSI', '484': 'KEB Hana', '485': 'MNC', '494': 'BRI Agro', '535': 'SeaBank', '555': 'Bank Index',
    '950': 'Commonwealth', '123': 'Kalbar', '124': 'Kalbar Syariah'
  };
  var LABEL = ['No Rekening', 'Kualitas', 'Sifat Kredit/Pembiayaan', 'Jumlah Hari Tunggakan', 'Jenis Kredit/Pembiayaan', 'Nilai Proyek',
    'Akad Kredit/Pembiayaan', 'Plafon Awal', 'Plafon', 'Frekuensi Perpanjangan Kredit/', 'No Akad Awal', 'Tanggal Akad Awal',
    'No Akad Akhir', 'Tanggal Akad Akhir', 'Tanggal Awal Kredit', 'Tanggal Mulai', 'Tanggal Jatuh Tempo', 'Kategori Debitur',
    'Jenis Penggunaan', 'Sektor Ekonomi', 'Suku Bunga/Imbalan', 'Jenis Suku Bunga/Imbalan', 'Kondisi', 'Tanggal Kondisi',
    'Tunggakan Pokok', 'Tunggakan Bunga', 'Frekuensi Tunggakan', 'Frekuensi Restrukturisasi', 'Valuta', 'Denda',
    'Realisasi/Pencairan Bulan Berjalan', 'Kredit Program Pemerintah', 'Kab/Kota Lokasi Proyek', 'Keterangan', 'Sebab Macet', 'Tanggal Macet'];
  var SECTION = ['Kredit/Pembiayaan', 'Surat Berharga', 'Irrevocable L/C', 'Garansi Yang Diberikan', 'Fasilitas Lain'];

  function rp(s) { var m = /(-?[\d.]+,\d+)/.exec(s || ''); return m ? +m[1].replace(/\./g, '').replace(',', '.') : null; }
  function tgl(s) { var m = /(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/.exec(s || ''); var b = m && BULAN[m[2].toLowerCase()]; return b ? { y: +m[3], m: b, d: +m[1] } : null; }
  function bulanTahun(s) { var m = /([A-Za-z]+)\s+(\d{4})/.exec(s || ''); var b = m && BULAN[m[1].toLowerCase()]; return b ? { y: +m[2], m: b } : null; }
  function pct(s) { var m = /(-?\d+(?:[.,]\d+)?)\s*%/.exec(s || ''); return m ? +m[1].replace(',', '.') : null; }
  function bankDari(pelapor) {
    var m = /^(\d{3})\s*-\s*(.*)$/.exec(pelapor || '');
    if (m && BANK[m[1]]) return BANK[m[1]];
    return (m ? m[2] : pelapor || '').replace(/^PT\.?\s+/i, '').replace(/\s*(Tbk|\(Persero\)).*$/i, '').replace(/^Bank\s+/i, '').trim() || pelapor;
  }

  // Baris teks per halaman: potongan dengan y hampir sama digabung, urut x.
  function lines(pages) {
    var out = [];
    pages.forEach(function (p) {
      var rows = [];
      p.items.slice().sort(function (a, b) { return a.y - b.y || a.x - b.x; }).forEach(function (it) {
        var s = String(it.s).trim(); if (!s) return;
        var r = null;
        for (var i = rows.length - 1; i >= 0 && i >= rows.length - 3; i--) if (Math.abs(rows[i].y - it.y) < 2.5) { r = rows[i]; break; }
        if (!r) rows.push(r = { y: it.y, it: [] });
        r.it.push({ x: it.x, s: s });
      });
      rows.forEach(function (r) { out.push(r.it.sort(function (a, b) { return a.x - b.x; }).map(function (t) { return t.s; })); });
    });
    return out;
  }

  function isSlik(pages) {
    if (!pages || !pages.length) return false;
    var t = pages[0].items.map(function (i) { return i.s; }).join(' ');
    return /Sistem Layanan Informasi Keuangan/.test(t) && /Informasi Debitur/.test(t) && /\/IDEB\//.test(t);
  }

  function parse(pages) {
    if (!isSlik(pages)) throw new Error('BUKAN_SLIK');
    var L = lines(pages), res = { debitur: { nama: '', jenis: '', identitas: '' }, laporan: '', posisi: null, ringkasan: {}, fasilitas: [], peringatan: [] };
    var all = L.map(function (l) { return l.join(' '); }).join('\n');
    var m = /(\d+\/IDEB\/[\d\/]+)/.exec(all); if (m) res.laporan = m[1];
    var mode = null, cur = null, inSub = false;
    for (var i = 0; i < L.length; i++) {
      var t = L[i], j0 = t.join('').replace(/\s+/g, '');
      // Posisi data (catatan kaki tiap halaman): "Posisi Dat a Terakhir | Oktober 2026"
      if (!res.posisi && /^PosisiDataTerakhir/.test(j0) && t.length > 1) res.posisi = bulanTahun(t[1]);
      // Identitas debitur: baris sesudah judul tabel Data Pokok Debitur
      if (!res.debitur.nama && (t[0] === 'Nama Debitur' || t[0] === 'Nama Sesuai Identitas') && L[i + 1]) {
        res.debitur.jenis = t[0] === 'Nama Debitur' ? 'badan usaha' : 'perorangan';
        res.debitur.nama = L[i + 1][0];
        // Badan usaha: tambahkan bentuknya (PT/CV) di depan nama kalau belum ada
        var bu = L[i + 1].join(' ') + ' ' + (L[i + 2] || []).join(' ');
        if (res.debitur.jenis === 'badan usaha' && !/^(PT|CV)\b/i.test(res.debitur.nama)) {
          if (/Perseroan Terbatas/i.test(bu)) res.debitur.nama = 'PT ' + res.debitur.nama;
          else if (/Persekutuan Komanditer|\bCV\b/i.test(bu)) res.debitur.nama = 'CV ' + res.debitur.nama;
        }
        var id = /\b(\d{15,16})\b/.exec((L[i + 1].join(' ') + ' ' + (L[i + 2] || []).join(' ')));
        if (id) res.debitur.identitas = id[1];
      }
      // Ringkasan Fasilitas: kolom pertama Kredit/Pembiayaan, terakhir Total
      if ((t[0] === 'Plafon Efektif' || t[0] === 'Baki Debet') && t.length >= 5 && !res.ringkasan[t[0]]) {
        var v = t.slice(1).map(rp);
        res.ringkasan[t[0]] = { kredit: v[0], total: v[v.length - 1], lain: v.slice(1, -1).reduce(function (a, x) { return a + (x || 0); }, 0) };
        continue;
      }
      if (t.length === 1 && SECTION.indexOf(t[0]) >= 0) { mode = t[0]; cur = null; continue; }
      if (t.length === 1 && (t[0] === 'Agunan' || t[0] === 'Penjamin')) { inSub = true; continue; }
      if (t.indexOf('Pelapor') >= 0 && t.indexOf('Baki Debet') >= 0 && L[i + 1]) {
        var n = L[i + 1], baki = null, k;
        for (k = 0; k < n.length; k++) if (/^Rp\s/.test(n[k])) { baki = rp(n[k]); break; }
        cur = { jenis: mode, pelapor: n[0], cabang: n.length > 1 && !/^Rp\s/.test(n[1]) ? n[1] : '', baki: baki, f: {} };
        if (mode === 'Kredit/Pembiayaan') res.fasilitas.push(cur);
        inSub = false; i++; continue;
      }
      if (!cur || inSub || mode !== 'Kredit/Pembiayaan') continue;
      for (k = 0; k < t.length - 1; k++) if (LABEL.indexOf(t[k]) >= 0 && LABEL.indexOf(t[k + 1]) < 0 && cur.f[t[k]] == null) cur.f[t[k]] = t[k + 1];
    }
    res.fasilitas = res.fasilitas.map(function (c) {
      var f = c.f, kartu = /Kartu Kredit/i.test(f['Jenis Kredit/Pembiayaan'] || '');
      return {
        pelapor: c.pelapor, kode: (/^(\d{3})/.exec(c.pelapor) || [])[1] || '', bank: bankDari(c.pelapor), cabang: c.cabang,
        baki: c.baki || 0, plafon: rp(f.Plafon), plafonAwal: rp(f['Plafon Awal']),
        jenisKredit: f['Jenis Kredit/Pembiayaan'] || '', penggunaan: f['Jenis Penggunaan'] || '', sektor: f['Sektor Ekonomi'] || '',
        akad: f['Akad Kredit/Pembiayaan'] || '', bunga: pct(f['Suku Bunga/Imbalan']), jenisBunga: f['Jenis Suku Bunga/Imbalan'] || '',
        mulai: tgl(f['Tanggal Mulai']), akadAwal: tgl(f['Tanggal Akad Awal']), jatuhTempo: tgl(f['Tanggal Jatuh Tempo']),
        kondisi: f.Kondisi || '', kualitas: f.Kualitas || '', tunggakanPokok: rp(f['Tunggakan Pokok']) || 0, tunggakanBunga: rp(f['Tunggakan Bunga']) || 0,
        aktif: /Fasilitas Aktif/i.test(f.Kondisi || ''), kartu: kartu, syariah: /syariah|\(UUS\)|\bUUS\b/i.test((f['Akad Kredit/Pembiayaan'] || '') + ' ' + c.pelapor)
      };
    });
    var sum = res.fasilitas.reduce(function (a, f) { return a + f.baki; }, 0);
    var rk = res.ringkasan['Baki Debet'];
    res.cek = { bakiFasilitas: Math.round(sum * 100) / 100, bakiRingkasan: rk ? rk.kredit : null, cocok: !!rk && Math.abs(sum - (rk.kredit || 0)) < 1 };
    if (rk && rk.lain > 0) res.peringatan.push('Ada fasilitas selain kredit (surat berharga/LC/garansi/lainnya) Rp ' + rk.lain.toLocaleString('id-ID') + '; belum dibaca otomatis.');
    if (!res.debitur.nama) res.peringatan.push('Nama debitur tidak terbaca.');
    if (!res.posisi) res.peringatan.push('Posisi data tidak terbaca.');
    return res;
  }

  /* ---------- daftar kewajiban untuk sheet AK ---------- */
  function bulanKe(a, b) { return (b.y * 12 + b.m) - (a.y * 12 + a.m); }
  function sama(a, b) { return String(a || '').toUpperCase().replace(/[^A-Z0-9]/g, '') === String(b || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
  function cocokNama(a, b) {
    var x = String(a || '').toUpperCase().replace(/\bPT\b\.?/g, '').replace(/[^A-Z0-9]/g, ''), y = String(b || '').toUpperCase().replace(/\bPT\b\.?/g, '').replace(/[^A-Z0-9]/g, '');
    return !!x && !!y && (x.indexOf(y) >= 0 || y.indexOf(x) >= 0);
  }
  function cocokBank(f, nama) { return sama(f.bank, nama) || cocokNama(f.pelapor, nama) || (nama && String(nama).length <= 4 && sama(f.bank, nama)); }

  // Revolving (PRK/KMK rekening koran): plafon tetap = plafon awal dan jangka <= 24 bulan.
  // Selain itu dianggap angsuran (plafon ikut turun bersama baki, atau jangka panjang).
  function tipe(f) {
    var tetap = f.plafon != null && f.plafonAwal != null && Math.abs(f.plafon - f.plafonAwal) < 1;
    var jangka = f.mulai && f.jatuhTempo ? bulanKe(f.mulai, f.jatuhTempo) : null;
    return tetap && jangka != null && jangka <= 24 && /modal kerja/i.test(f.penggunaan) ? 'revolving' : 'angsuran';
  }
  function labelFasilitas(f, tp) {
    if (/modal kerja/i.test(f.penggunaan)) return tp === 'revolving' ? 'PRK/KMK' : 'KMK Angsuran';
    if (/investasi/i.test(f.penggunaan)) return 'Kredit Investasi';
    if (/rumah/i.test(f.sektor)) return 'KPR';
    if (/kendaraan|bermotor|mobil/i.test(f.sektor)) return 'KKB';
    return 'Konsumtif';
  }

  // sliks: hasil parse(); opts: { bankSendiri: 'Maybank', rencana: [{ atasNama, bank, fasilitas, plafon (Rp), bunga (%), tenor (bulan),
  //   angsuran (bool), takeover: 'BNI' }] }. Hasil: { baris: [...], dikeluarkan: [...], catatan: [...] }
  function kewajiban(sliks, opts) {
    opts = opts || {};
    var rencana = opts.rencana || [], sendiri = opts.bankSendiri || (rencana[0] && rencana[0].bank) || 'Maybank';
    var baris = [], keluar = [], catatan = [], seen = {};
    sliks.forEach(function (s) {
      var pos = s.posisi;
      s.fasilitas.forEach(function (f) {
        if (!f.aktif) return;
        var key = [f.kode, f.cabang, f.akadAwal && serial(f.akadAwal), f.plafonAwal, f.baki].join('|');
        if (seen[key]) return; seen[key] = 1;
        var nama = s.debitur.nama;
        if (f.kartu) { if (f.baki > 0) keluar.push({ atasNama: nama, bank: f.bank, fasilitas: 'Kartu Kredit', baki: f.baki, plafon: f.plafon, alasan: 'kartu kredit (tidak dimasukkan)' }); return; }
        if (!(f.baki > 0) && !(f.plafon > 0)) return;
        var tp = tipe(f), sisa = pos && f.jatuhTempo ? bulanKe(pos, f.jatuhTempo) : null;
        var b = {
          atasNama: nama, bank: f.bank, fasilitas: labelFasilitas(f, tp) + (f.syariah ? ' (Syariah)' : ''), tipe: tp, penggunaan: f.penggunaan,
          nilai: tp === 'revolving' ? (f.plafon || f.baki) : f.baki, plafon: f.plafon, baki: f.baki, bunga: f.bunga, sisaBulan: sisa,
          jatuhTempo: f.jatuhTempo, kualitas: f.kualitas, sendiri: cocokBank(f, sendiri), sumber: 'SLIK ' + nama
        };
        if (tp === 'angsuran' && !(sisa > 0)) { catatan.push(b.bank + ' ' + b.fasilitas + ' a.n. ' + nama + ': jatuh tempo sudah lewat, angsuran dihitung 1 bulan.'); b.sisaBulan = 1; }
        if (tp === 'revolving' && sisa != null && sisa <= 3) catatan.push(b.bank + ' ' + b.fasilitas + ' a.n. ' + nama + ': jatuh tempo ' + fmtTgl(f.jatuhTempo) + ' (≤ 3 bulan dari posisi data), cek perpanjangan.');
        if (b.bunga == null || b.bunga < 3) catatan.push(b.bank + ' ' + b.fasilitas + ' a.n. ' + nama + ': suku bunga/imbalan di SLIK ' + (b.bunga == null ? 'kosong' : b.bunga + '%') + (f.syariah ? ' (akad syariah)' : '') + '; periksa dan ganti kolom J kalau perlu.');
        if (!/^1\b/.test(f.kualitas)) catatan.push(b.bank + ' a.n. ' + nama + ': kualitas ' + f.kualitas + '.');
        baris.push(b);
      });
    });
    rencana.forEach(function (r) {
      if (r.takeover) {
        var kandidat = baris.filter(function (b) { return cocokBank({ bank: b.bank, pelapor: b.bank }, r.takeover) && (!r.atasNama || cocokNama(b.atasNama, r.atasNama)); });
        if (!kandidat.length) catatan.push('Fasilitas yang di-take over (' + r.takeover + (r.atasNama ? ' a.n. ' + r.atasNama : '') + ') tidak ditemukan di SLIK.');
        kandidat.forEach(function (b) { baris.splice(baris.indexOf(b), 1); keluar.push(Object.assign({}, b, { alasan: 'di-take over ' + (r.bank || sendiri) })); });
      }
      var ang = !!r.angsuran || /investasi|angsuran|KI\b/i.test(r.fasilitas || '');
      baris.push({
        atasNama: r.atasNama || (sliks[0] && sliks[0].debitur.nama) || '', bank: r.bank || sendiri, fasilitas: (r.fasilitas || 'PRK') + ' (usulan' + (r.takeover ? ', take over ' + r.takeover : '') + ')',
        tipe: ang ? 'angsuran' : 'revolving', penggunaan: /investasi|KI\b/i.test(r.fasilitas || '') ? 'Investasi' : 'Modal Kerja',
        nilai: r.plafon, plafon: r.plafon, baki: ang ? r.plafon : 0, bunga: r.bunga, sisaBulan: ang ? r.tenor || 12 : null, sendiri: cocokBank({ bank: r.bank || sendiri, pelapor: r.bank || sendiri }, sendiri), usulan: true, sumber: 'rencana'
      });
    });
    // Urutan: bank sendiri dulu, lalu bank lain; usulan di akhir kelompoknya.
    baris.sort(function (a, b) { return (b.sendiri - a.sendiri) || ((a.usulan ? 1 : 0) - (b.usulan ? 1 : 0)); });
    return { baris: baris, dikeluarkan: keluar, catatan: catatan, bankSendiri: sendiri };
  }
  function serial(d) { return d ? d.y * 10000 + d.m * 100 + d.d : ''; }
  function fmtTgl(d) { return d ? ('0' + d.d).slice(-2) + '/' + ('0' + d.m).slice(-2) + '/' + d.y : '-'; }

  var RKS = { isSlik: isSlik, parse: parse, kewajiban: kewajiban, bankDari: bankDari };
  if (typeof module !== 'undefined' && module.exports) module.exports = RKS; else root.RKS = RKS;
})(this);
