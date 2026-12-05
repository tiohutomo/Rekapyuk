// rekapyuk -> Google Sheets (Merkuri). Tempel di Extensions > Apps Script pada spreadsheet-mu.
// Ganti KODE_RAHASIA dengan kata bebas, lalu isi kata yang sama di aplikasi (Setup > Google Sheets).
var KODE_RAHASIA = 'ganti-kode-ini';
var CONFIG = { SHEET: 'Transaksi', HEADER_ROW: 7, COL_TANGGAL: 4, COL_DESKRIPSI: 51 };

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.token !== KODE_RAHASIA) return json_({ ok: false, error: 'Kode rahasia salah.' });
  if (p.aksi === 'saldo') {
    try { return json_(saldoRekening_()); }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  if (p.aksi === 'periksa') {
    try { return json_(periksa_(JSON.parse(p.names || '[]'), p.tgl)); }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  if (p.aksi === 'daftar') {
    try { return json_(daftar_()); }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  if (p.aksi === 'ambil') {
    try { return json_(ambil_(p.dari)); }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  if (p.aksi === 'hapus') {
    try { return json_(hapus_(JSON.parse(p.rows || '[]'))); }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  if (p.rows) {
    try { return json_(tambah_(JSON.parse(p.rows))); }
    catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  var sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET);
  return json_(sh ? { ok: true, versi: 9, sheet: SpreadsheetApp.getActive().getName() } : { ok: false, error: 'Tab "' + CONFIG.SHEET + '" tidak ditemukan.' });
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.token !== KODE_RAHASIA) return json_({ ok: false, error: 'Kode rahasia salah.' });
    return json_(tambah_(body.rows || []));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function tambah_(rows) {
  if (!rows.length) return { ok: false, error: 'Tidak ada transaksi.' };
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(CONFIG.SHEET);
  if (!sh) return { ok: false, error: 'Tab "' + CONFIG.SHEET + '" tidak ditemukan.' };
  var tz = ss.getSpreadsheetTimeZone();

  var from = CONFIG.HEADER_ROW + 1;
  var count = sh.getMaxRows() - CONFIG.HEADER_ROW;
  var vals = sh.getRange(from, CONFIG.COL_TANGGAL, count, 5).getValues();
  var last = 0, have = {};
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i];
    if (v[0] === '' || v[3] === '') continue; // baris dianggap terisi kalau Tanggal dan Jumlah ada; baris setengah jadi akan ditimpa
    last = i + 1;
    if (v[0] instanceof Date) {
      var k = [Utilities.formatDate(v[0], tz, 'yyyy-MM-dd'), String(v[1]).trim(), Number(v[3]), String(v[4]).trim()].join('|');
      have[k] = (have[k] || 0) + 1;
    }
  }

  var send = [], skipped = 0;
  rows.forEach(function (r) {
    var k = [r.t, r.j, Number(r.n), r.r].join('|');
    if (have[k]) { have[k]--; skipped++; } else send.push(r);
  });

  var start = from + last;
  if (send.length) {
    if (start + send.length - 1 > sh.getMaxRows()) return { ok: false, error: 'Baris di tab Transaksi tidak cukup.' };
    var ab = [], cc = [], desc = [];
    send.forEach(function (r) {
      // Tanggal dibuat di zona waktu SPREADSHEET (bukan zona proyek skrip) supaya tidak bergeser sehari.
      ab.push([Utilities.parseDate(r.t, tz, 'yyyy-MM-dd'), r.j]);
      cc.push([r.k || '', Number(r.n), r.r]);
      desc.push([r.d || '']);
    });
    try {
      // Dropdown Kategori bergantung pada kolom Transaksi, jadi tulis dua tahap:
      // 1) Tanggal + Transaksi, 2) Kategori + Jumlah + Rekening (setelah daftar kategori baris itu terbentuk).
      sh.getRange(start, CONFIG.COL_TANGGAL, send.length, 2).setValues(ab);
      SpreadsheetApp.flush();
      var tulis2 = function () {
        sh.getRange(start, CONFIG.COL_TANGGAL + 2, send.length, 3).setValues(cc);
        SpreadsheetApp.flush();
      };
      try { tulis2(); } catch (e1) { Utilities.sleep(1500); tulis2(); }
      sh.getRange(start, CONFIG.COL_DESKRIPSI, send.length, 1).setValues(desc);
      SpreadsheetApp.flush();
    } catch (err) {
      return { ok: false, error: 'Gagal menulis mulai baris ' + start + ': ' + String(err && err.message || err) };
    }
  }
  return { ok: true, sent: send.length, skipped: skipped, firstRow: send.length ? start : 0, lastRow: send.length ? start + send.length - 1 : 0 };
}

// Mencari baris judul tabel REKENING (kolom REKENING dan SALDO SAAT INI) di tab Rekening.
function cariTabelRekening_(vals) {
  for (var i = 0; i < vals.length; i++) {
    for (var c = 0; c < vals[i].length - 1; c++) {
      if (String(vals[i][c]).trim().toUpperCase() !== 'REKENING') continue;
      for (var d = c + 1; d <= c + 3 && d < vals[i].length; d++) {
        if (String(vals[i][d]).trim().toUpperCase() === 'SALDO SAAT INI') return { hr: i, hc: c };
      }
    }
  }
  return null;
}

// Membaca daftar "SALDO SAAT INI" per rekening dari tab Rekening.
function saldoRekening_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Rekening');
  if (!sh) return { ok: false, error: 'Tab "Rekening" tidak ditemukan.' };
  var vals = sh.getDataRange().getValues(), t = cariTabelRekening_(vals), i, c;
  if (!t) return { ok: false, error: 'Tabel REKENING / SALDO SAAT INI tidak ditemukan di tab Rekening.' };
  var out = [];
  for (i = t.hr + 1; i < vals.length; i++) {
    var nama = String(vals[i][t.hc] || '').trim();
    if (!nama) break;
    var saldo = null;
    for (c = t.hc + 1; c <= t.hc + 4 && c < vals[i].length; c++) {
      if (typeof vals[i][c] === 'number') { saldo = vals[i][c]; break; }
    }
    out.push({ n: nama, saldo: saldo === null ? 0 : saldo });
  }
  return { ok: true, rekening: out };
}

// Menulis tanggal ke kolom "TERAKHIR DIPERIKSA" untuk rekening yang saldonya sama.
// Sel yang berisi catatan teks (bukan tanggal) dilewati supaya catatanmu tidak tertimpa.
function periksa_(names, tgl) {
  var sh = SpreadsheetApp.getActive().getSheetByName('Rekening');
  if (!sh) return { ok: false, error: 'Tab "Rekening" tidak ditemukan.' };
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(tgl || '');
  if (!m) return { ok: false, error: 'Tanggal tidak valid.' };
  var tanggal = Utilities.parseDate(tgl, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); // zona waktu spreadsheet, bukan zona proyek skrip
  var vals = sh.getDataRange().getValues(), t = cariTabelRekening_(vals);
  if (!t) return { ok: false, error: 'Tabel REKENING tidak ditemukan di tab Rekening.' };
  var kol = -1, c;
  for (c = 0; c < vals[t.hr].length; c++) {
    if (String(vals[t.hr][c]).trim().toUpperCase() === 'TERAKHIR DIPERIKSA') { kol = c; break; }
  }
  if (kol < 0) return { ok: false, error: 'Kolom TERAKHIR DIPERIKSA tidak ditemukan.' };
  var want = {}; names.forEach(function (n) { want[String(n).trim().toLowerCase()] = 1; });
  var updated = 0, dilewati = [];
  for (var i = t.hr + 1; i < vals.length; i++) {
    var nama = String(vals[i][t.hc] || '').trim();
    if (!nama) break;
    if (!want[nama.toLowerCase()]) continue;
    var cur = vals[i][kol];
    if (cur !== '' && !(cur instanceof Date)) { dilewati.push(nama); continue; }
    sh.getRange(i + 1, kol + 1).setValue(tanggal);
    updated++;
  }
  SpreadsheetApp.flush();
  return { ok: true, updated: updated, dilewati: dilewati };
}

// ---- Sinkron (versi 8) ----
// Membaca tab Transaksi: kolom Tanggal, Transaksi, Kategori, Jumlah, Rekening, dan Deskripsi.
function bacaTransaksi_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(CONFIG.SHEET);
  if (!sh) throw new Error('Tab "' + CONFIG.SHEET + '" tidak ditemukan.');
  var tz = ss.getSpreadsheetTimeZone(), from = CONFIG.HEADER_ROW + 1, count = sh.getMaxRows() - CONFIG.HEADER_ROW;
  var vals = sh.getRange(from, CONFIG.COL_TANGGAL, count, 5).getValues();
  var last = 0, i;
  for (i = 0; i < vals.length; i++) if (vals[i][0] !== '' && vals[i][3] !== '') last = i + 1;
  var desc = last ? sh.getRange(from, CONFIG.COL_DESKRIPSI, last, 1).getValues() : [];
  var out = [];
  for (i = 0; i < last; i++) {
    var v = vals[i];
    if (!(v[0] instanceof Date) || v[3] === '' || isNaN(Number(v[3]))) continue;
    out.push({ i: i, t: Utilities.formatDate(v[0], tz, 'yyyy-MM-dd'), j: String(v[1]).trim(), k: String(v[2]).trim(),
      n: Math.round(Number(v[3]) * 100) / 100, r: String(v[4]).trim(), d: String(desc[i][0]).trim() });
  }
  return { sh: sh, from: from, last: last, rows: out };
}

function ambil_(dari) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dari || '')) return { ok: false, error: 'Tanggal awal tidak valid.' };
  var b = bacaTransaksi_();
  return { ok: true, rows: b.rows.filter(function (x) { return x.t >= dari; }).map(function (x) { return { t: x.t, j: x.j, k: x.k, n: x.n, r: x.r, d: x.d }; }) };
}

// Menghapus baris yang cocok. Baris di bawahnya digeser naik (hanya kolom data; rumus di kolom lain tidak disentuh).
function hapus_(list) {
  if (!list.length) return { ok: true, deleted: 0, notFound: 0 };
  var b = bacaTransaksi_(), sh = b.sh, used = {}, del = [], notFound = 0;
  var key = function (x) { return [x.t, x.j, Math.round(Number(x.n) * 100) / 100, String(x.r).trim()].join('|'); };
  var full = function (x) { return [key(x), String(x.k || '').trim(), String(x.d || '').trim()].join('|'); };
  list.forEach(function (x) {
    var hit = null;
    b.rows.some(function (y) { if (!used[y.i] && full(y) === full(x)) { hit = y; return true; } return false; });
    if (!hit) b.rows.some(function (y) { if (!used[y.i] && key(y) === key(x)) { hit = y; return true; } return false; });
    if (hit) { used[hit.i] = 1; del.push(hit.i); } else notFound++;
  });
  if (!del.length) return { ok: true, deleted: 0, notFound: notFound };
  del.sort(function (a, c) { return a - c; });
  var first = del[0], n = b.last - first, top = b.from + first;
  var rD = sh.getRange(top, CONFIG.COL_TANGGAL, n, 5), rX = sh.getRange(top, CONFIG.COL_DESKRIPSI, n, 1);
  var mix = function (r) { var v = r.getValues(), f = r.getFormulas(); return v.map(function (row, a) { return row.map(function (c, k) { return f[a][k] || c; }); }); };
  var vD = mix(rD), vX = mix(rX), keepD = [], keepX = [];
  for (var a = 0; a < n; a++) { if (used[first + a]) continue; keepD.push(vD[a]); keepX.push(vX[a]); }
  try {
    if (keepD.length) {
      // Dua tahap seperti saat menambah: Tanggal + Transaksi dulu, lalu Kategori + Jumlah + Rekening.
      sh.getRange(top, CONFIG.COL_TANGGAL, keepD.length, 2).setValues(keepD.map(function (r) { return [r[0], r[1]]; }));
      SpreadsheetApp.flush();
      var tulis2 = function () { sh.getRange(top, CONFIG.COL_TANGGAL + 2, keepD.length, 3).setValues(keepD.map(function (r) { return [r[2], r[3], r[4]]; })); SpreadsheetApp.flush(); };
      try { tulis2(); } catch (e1) { Utilities.sleep(1500); tulis2(); }
      sh.getRange(top, CONFIG.COL_DESKRIPSI, keepX.length, 1).setValues(keepX);
    }
    var sisa = top + keepD.length;
    sh.getRange(sisa, CONFIG.COL_TANGGAL, del.length, 5).clearContent();
    sh.getRange(sisa, CONFIG.COL_DESKRIPSI, del.length, 1).clearContent();
    SpreadsheetApp.flush();
  } catch (err) {
    return { ok: false, error: 'Gagal menghapus mulai baris ' + top + ': ' + String(err && err.message || err) };
  }
  return { ok: true, deleted: del.length, notFound: notFound };
}

// ---- Daftar rekening dan kategori (versi 9) ----
// Dibaca dari tab Pengaturan: tabel "DAFTAR REKENING BANK" (kolom REKENING) dan tabel "KATEGORI" (satu kolom per jenis).
function isiKolom_(vals, r, c) {
  var out = [], kosong = 0;
  for (var i = r + 1; i < vals.length && kosong < 5; i++) {
    var x = String(vals[i][c] === undefined ? '' : vals[i][c]).trim();
    if (!x) { kosong++; continue; }
    kosong = 0; out.push(x);
  }
  return out;
}
function daftar_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Pengaturan');
  if (!sh) return { ok: false, error: 'Tab "Pengaturan" tidak ditemukan.' };
  var vals = sh.getDataRange().getValues(), rek = null, kat = {}, i, c, a, b;
  var JENIS = { PENDAPATAN: 'Pendapatan', PENGELUARAN: 'Pengeluaran', TAGIHAN: 'Tagihan', TABUNGAN: 'Tabungan', INVESTASI: 'Investasi', CICILAN: 'Cicilan' };
  for (i = 0; i < vals.length && !rek; i++) for (c = 0; c < vals[i].length && !rek; c++) {
    if (String(vals[i][c]).toUpperCase().indexOf('DAFTAR REKENING') < 0) continue;
    for (a = i + 1; a <= i + 5 && a < vals.length && !rek; a++) for (b = Math.max(0, c - 3); b <= c + 3 && b < vals[a].length; b++) {
      if (String(vals[a][b]).trim().toUpperCase() === 'REKENING') { rek = isiKolom_(vals, a, b); break; }
    }
  }
  for (i = 0; i < vals.length; i++) {
    var hits = 0;
    for (c = 0; c < vals[i].length; c++) if (JENIS[String(vals[i][c]).trim().toUpperCase()]) hits++;
    if (hits < 3) continue;
    for (c = 0; c < vals[i].length; c++) {
      var j = JENIS[String(vals[i][c]).trim().toUpperCase()];
      if (j) kat[j] = isiKolom_(vals, i, c);
    }
    break;
  }
  if (!rek) return { ok: false, error: 'Tabel DAFTAR REKENING BANK tidak ditemukan di tab Pengaturan.' };
  if (!Object.keys(kat).length) return { ok: false, error: 'Tabel KATEGORI tidak ditemukan di tab Pengaturan.' };
  // Saldo awal (kalau ada kolom SALDO AWAL di tabel tab Rekening).
  var awal = {}, shR = ss.getSheetByName('Rekening');
  if (shR) {
    var rv = shR.getDataRange().getValues(), t = cariTabelRekening_(rv);
    if (t) {
      var ka = -1;
      for (c = 0; c < rv[t.hr].length; c++) if (String(rv[t.hr][c]).trim().toUpperCase() === 'SALDO AWAL') { ka = c; break; }
      if (ka >= 0) for (i = t.hr + 1; i < rv.length; i++) {
        var nm = String(rv[i][t.hc] || '').trim(); if (!nm) break;
        if (typeof rv[i][ka] === 'number') awal[nm] = rv[i][ka];
      }
    }
  }
  return { ok: true, rekening: rek, kategori: kat, saldoAwal: awal };
}
