/**
 * ABSENSI PENGAWAS RUANG ASAS - MTs Attaqwa Putra
 * Tempel seluruh isi file ini di Apps Script > Code.gs
 * Pastikan nama sheet persis: JADWAL, SCAN_LOG, PENGATURAN, MASTER_GURU, MASTER_RUANG
 */

var LOGO_FILE_ID = ''; // isi dengan kode file logo di Google Drive (bagian antara /d/ dan /view)
var JUMLAH_BARIS_LOG = 2000;

/* Jadwal mata pelajaran ASAS (dari jadwal resmi). Ubah di sini bila ada perubahan,
   atau isi kolom K di sheet PENGATURAN (baris sesi) untuk menimpa nama mapel suatu sesi.
   Format: [ID sesi, Mata pelajaran, (opsional) waktu untuk baris non-ujian] */
var TIMELINE_UJIAN = [
  ['H1-J1','Nahwu'], ['H1-J2','Sharaf'], ['H1-BRK','Istirahat / Dhuha','09:50 - 10:50'], ['H1-J3','Bahasa Arab'],
  ['H2-J1','Fiqih'], ['H2-J2','Akhlaq'],
  ['H3-J1','Hadits'], ['H3-J2','Tauhid'], ['H3-BRK','Istirahat / Dhuha','09:50 - 10:50'], ['H3-J3','Matematika'],
  ['H4-J1','IPA *'], ['H4-J2','IPS *'], ['H4-BRK','Istirahat / Dhuha','09:50 - 10:50'], ['H4-J3','Program Unggulan','10:50 - 12:00'],
  ['H5-J1','Bahasa Inggris *'], ['H5-J2','Bahasa Indonesia *'], ['H5-BRK','Istirahat / Dhuha','09:50 - 10:50'], ['H5-J3','Program Unggulan','10:50 - 12:00'],
  ['H6-J1','Sirah Nabawiyah'], ['H6-J2','Program Unggulan','08:40 - 09:50']
]; // harus sama dengan jumlah baris berumus di SCAN_LOG

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Absensi QR')
    .addItem('Buat QR Code (guru & ruang)', 'buatQR')
    .addItem('Hapus data uji coba (SCAN_LOG)', 'hapusLogUji')
    .addItem('Siapkan sheet PENGUMUMAN (layar TV)', 'siapkanPengumuman')
    .addItem('Buat file laporan Excel (kehadiran)', 'buatFileLaporan')
    .addToUi();
}

/** Halaman web app (link /exec). ?page=monitor = layar pantau; selain itu = scanner (?g=24 atau ?r=5). */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (String(p.page || '').toLowerCase() === 'monitor') {
    return HtmlService.createHtmlOutputFromFile('Monitor')
      .setTitle('Monitor Absensi Pengawas ASAS')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (p.p) { return halamanPanitia_(p.p); }
  var puw = [];
  try { puw = jendelaPU_(SpreadsheetApp.getActiveSpreadsheet()); } catch (e0) { puw = []; }
  if (p.g) {
    var tNow = Date.now(), dalam = false;
    puw.forEach(function (w) { if (tNow >= w[0] && tNow <= w[1]) dalam = true; });
    if (dalam) {
      var puRes = null;
      try { puRes = catatPU(p.g); } catch (e) { puRes = null; }
      if (puRes && puRes.handled) { return halamanPU_(puRes); }
    }
  }
  if (String(p.page || '').toLowerCase() === 'tv') {
    return HtmlService.createHtmlOutputFromFile('Tv')
      .setTitle('Info Ujian ASAS')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  var init = { g: parseInt(p.g, 10) || '', r: parseInt(p.r, 10) || '', puw: puw, now: Date.now() };
  var t = HtmlService.createTemplateFromFile('Scanner');
  t.init = JSON.stringify(init);
  return t.evaluate()
    .setTitle('Absensi Pengawas ASAS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Cache kecil agar scan tidak membaca Sheet berulang kali. Otomatis dihapus saat sheet terkait diedit (onEdit). */
var DAFTAR_CACHE_ = ['cfg_scan', 'cfg_pu', 'sudah_scan'];

function onEdit(e) {
  try {
    var n = e && e.range ? e.range.getSheet().getName() : '';
    if (['JADWAL', 'PENGATURAN', 'MASTER_GURU', 'PANITIA_SESI', 'PU', 'PU_KODE', 'PU_ABSEN'].indexOf(n) >= 0) {
      CacheService.getScriptCache().removeAll(['cfg_scan', 'cfg_pu']);
    }
    if (n === 'SCAN_LOG') {
      CacheService.getScriptCache().remove('sudah_scan');
      PropertiesService.getScriptProperties().deleteProperty('logNext');
    }
  } catch (err) {}
}

/** Konfigurasi scan pengawas (sesi, jadwal, nama guru). Dibaca dari Sheet sekali, lalu disimpan di cache 2 menit. */
function konfigScan_(ss) {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('cfg_scan');
  if (hit) return JSON.parse(hit);
  var set = ss.getSheetByName('PENGATURAN');
  var buka = Number(set.getRange('B4').getValue()); if (isNaN(buka)) buka = 30;
  var tepat = Number(set.getRange('B5').getValue()); if (isNaN(tepat)) tepat = 15;
  var sesi = [];
  set.getRange(10, 1, 31, 9).getValues().forEach(function (r) {
    if (r[0] && r[7] instanceof Date && r[8] instanceof Date) {
      sesi.push({ id: String(r[0]), hari: String(r[2]), jam: r[4], mulai: r[7].getTime(), selesai: r[8].getTime() });
    }
  });
  var jad = ss.getSheetByName('JADWAL');
  var n = Math.max(jad.getLastRow() - 1, 1);
  var jadwal = {};
  jad.getRange(2, 1, n, 6).getValues().forEach(function (r) { if (r[0]) jadwal[r[0] + '|' + r[4] + '|' + r[5]] = 1; });
  var guru = {};
  ss.getSheetByName('MASTER_GURU').getRange(2, 1, 99, 2).getValues().forEach(function (r) {
    if (typeof r[0] === 'number') guru[r[0]] = String(r[1] || '');
  });
  var cfg = { buka: buka, tepat: tepat, sesi: sesi, jadwal: jadwal, guru: guru };
  cache.put('cfg_scan', JSON.stringify(cfg), 600);
  return cfg;
}

/** Daftar scan sah yang sudah ada ("sesi|ruang|guru"), untuk mendeteksi dobel scan tanpa membaca seluruh log. */
function muatSudah_(ss, cache) {
  var hit = cache.get('sudah_scan');
  if (hit) return JSON.parse(hit);
  var v = ss.getSheetByName('SCAN_LOG').getRange(2, 1, JUMLAH_BARIS_LOG, 8).getValues();
  var m = {};
  v.forEach(function (r) { if (r[0] !== '' && r[7] === 'YA') m[r[5] + '|' + r[2] + '|' + r[1]] = 1; });
  cache.put('sudah_scan', JSON.stringify(m), 21600);
  return m;
}

/** Baris kosong berikutnya di SCAN_LOG (pakai penanda, bukan membaca ribuan baris). */
function barisLogBerikut_(log) {
  var props = PropertiesService.getScriptProperties();
  var r = parseInt(props.getProperty('logNext'), 10) || 2;
  if (r >= 2 && r <= JUMLAH_BARIS_LOG + 1 && log.getRange(r, 1).getValue() === '') {
    props.setProperty('logNext', String(r + 1));
    return r;
  }
  var kolA = log.getRange(2, 1, JUMLAH_BARIS_LOG, 1).getValues();
  for (var i = 0; i < kolA.length; i++) {
    if (kolA[i][0] === '') { props.setProperty('logNext', String(i + 3)); return i + 2; }
  }
  throw new Error('SCAN_LOG penuh. Hubungi panitia.');
}

/**
 * Dipanggil dari halaman scanner setelah QR guru dan QR ruang terbaca.
 * Hasil dihitung langsung di sini (tanpa menunggu rumus Sheet dihitung ulang) supaya respons cepat.
 */
function catatScan(kodeGuru, ruang) {
  kodeGuru = parseInt(kodeGuru, 10);
  ruang = parseInt(ruang, 10);
  if (!(kodeGuru > 0) || !(ruang > 0)) throw new Error('Kode guru atau ruang tidak terbaca.');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cfg = konfigScan_(ss);
  var now = new Date(), t = now.getTime();
  var nama = cfg.guru[kodeGuru] || '(kode tidak dikenal)';

  var kand = cfg.sesi.filter(function (x) { return t >= x.mulai - cfg.buka * 60000 && t <= x.selesai; })
                     .sort(function (a, b) { return a.mulai - b.mulai; });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var cache = CacheService.getScriptCache();
    var sudah = muatSudah_(ss, cache);

    var cocok = kand.filter(function (x) { return cfg.jadwal[x.id + '|' + ruang + '|' + kodeGuru]; });
    var pilih = null;
    if (cocok.length) {
      pilih = cocok.filter(function (x) { return !sudah[x.id + '|' + ruang + '|' + kodeGuru]; })[0] || cocok[0];
    } else if (kand.length) {
      pilih = kand[0];
    }
    var sesiId = pilih ? pilih.id : '';
    var key = sesiId + '|' + ruang + '|' + kodeGuru;

    var ket, valid = false;
    if (!pilih) ket = 'Di luar jam ujian';
    else if (!cfg.jadwal[key]) ket = 'Tidak sesuai jadwal';
    else if (sudah[key]) ket = 'Dobel scan';
    else { valid = true; ket = (t <= pilih.mulai + cfg.tepat * 60000) ? 'Tepat waktu' : 'Terlambat'; }

    var log = ss.getSheetByName('SCAN_LOG');
    var row = barisLogBerikut_(log);
    log.getRange(row, 1, 1, 3).setValues([[now, kodeGuru, ruang]]);
    log.getRange(row, 6).setValue(sesiId);

    if (valid) { sudah[key] = 1; cache.put('sudah_scan', JSON.stringify(sudah), 21600); }
    return { ok: valid, nama: nama, sesi: pilih ? (pilih.hari + ' - Jam ' + pilih.jam) : '', ket: ket, ruang: ruang, kode: kodeGuru };
  } finally {
    lock.releaseLock();
  }
}

/** Membuat gambar QR di MASTER_GURU (kolom D) dan MASTER_RUANG (kolom C). */
function buatQR() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var url = String(ss.getSheetByName('PENGATURAN').getRange('B7').getValue() || '').trim();
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) {
    ui.alert('Isi dulu link Web App (berakhiran /exec) di PENGATURAN sel B7.');
    return;
  }
  var base = 'https://api.qrserver.com/v1/create-qr-code/?size=300x300&margin=4&data=';

  var g = ss.getSheetByName('MASTER_GURU');
  var nG = g.getLastRow() - 1;
  var fG = [];
  for (var i = 0; i < nG; i++) {
    var r = i + 2;
    fG.push(['=IF(A' + r + '="","",IMAGE("' + base + '"&ENCODEURL(C' + r + '),4,110,110))']);
  }
  g.getRange(2, 4, nG, 1).setFormulas(fG);
  g.setRowHeights(2, nG, 115);
  g.setColumnWidth(4, 120);

  var rg = ss.getSheetByName('MASTER_RUANG');
  var nR = rg.getLastRow() - 1;
  var fR = [];
  for (var j = 0; j < nR; j++) {
    var rr = j + 2;
    fR.push(['=IF(A' + rr + '="","",IMAGE("' + base + '"&ENCODEURL(B' + rr + '),4,110,110))']);
  }
  rg.getRange(2, 3, nR, 1).setFormulas(fR);
  rg.setRowHeights(2, nR, 115);
  rg.setColumnWidth(3, 120);

  var pn = ss.getSheetByName('PANITIA');
  if (pn) {
    var nA = pn.getLastRow() - 6;
    if (nA > 0) {
      var kA = pn.getRange(7, 1, nA, 1).getValues();
      kA.forEach(function (v, i) {
        var r = 7 + i;
        if (typeof v[0] === 'number') {
          pn.getRange(r, 4).setFormula('=PENGATURAN!$B$7&"?p="&A' + r);
          pn.getRange(r, 5).setFormula('=IMAGE("' + base + '"&ENCODEURL(D' + r + '),4,90,90)');
          pn.setRowHeight(r, 95);
        }
      });
      pn.setColumnWidth(5, 100);
    }
  }
  ui.alert('Selesai. QR guru, ruang, dan panitia sudah dibuat. Cetak dari sheet MASTER_GURU, MASTER_RUANG, dan PANITIA.');
}

/** Menghapus semua data scan (isi kolom A, B, C, F). Rumus tidak ikut terhapus. */
function hapusLogUji() {
  var ui = SpreadsheetApp.getUi();
  if (ui.alert('Hapus SEMUA data scan di SCAN_LOG?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('SCAN_LOG');
  log.getRange(2, 1, JUMLAH_BARIS_LOG, 3).clearContent();
  log.getRange(2, 6, JUMLAH_BARIS_LOG, 1).clearContent();
  CacheService.getScriptCache().removeAll(['sudah_scan']);
  PropertiesService.getScriptProperties().deleteProperty('logNext');
}


/* ================= MONITOR (hanya baca) ================= */

function fmtJam_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'HH:mm');
  return String(v || '');
}

/** Data untuk layar monitor. sesiPilihan kosong = otomatis (sesi yang sedang/akan berlangsung). */
function ambilDataMonitor(sesiPilihan) {
  sesiPilihan = String(sesiPilihan || '');
  var cache = CacheService.getScriptCache();
  var kunci = 'mon|' + sesiPilihan;
  var hit = cache.get(kunci);
  if (hit) return JSON.parse(hit);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var now = new Date();

  var tab = ss.getSheetByName('PENGATURAN').getRange(10, 1, 31, 11).getValues();
  var sesi = [];
  var ov = {};
  var dasar = {};
  TIMELINE_UJIAN.forEach(function (t) { dasar[t[0]] = t[1]; });
  tab.forEach(function (r) {
    if (r[0] && r[10]) ov[r[0]] = String(r[10]);
    if (r[0] && r[7] instanceof Date && r[8] instanceof Date) {
      sesi.push({ id: r[0], hari: String(r[2]), jam: r[4], mapel: ov[r[0]] || dasar[r[0]] || '',
                  waktu: fmtJam_(r[5], tz) + ' - ' + fmtJam_(r[6], tz),
                  mulai: r[7].getTime(), selesai: r[8].getTime(), jadwal: 0, hadir: 0 });
    }
  });

  var jad = ss.getSheetByName('JADWAL');
  var n = Math.max(jad.getLastRow() - 1, 1);
  var rows = jad.getRange(2, 1, n, 9).getValues(); // A..I
  var idx = {};
  sesi.forEach(function (s) { idx[s.id] = s; });
  var totalJadwal = 0, totalHadir = 0;
  rows.forEach(function (r) {
    if (!r[0] || !idx[r[0]]) return;
    idx[r[0]].jadwal++; totalJadwal++;
    if (r[7] === 'Hadir') { idx[r[0]].hadir++; totalHadir++; }
  });

  // pilih sesi: pilihan manual, atau yang sedang berlangsung, atau yang berikutnya, atau yang terakhir
  var terpilih = '';
  if (sesiPilihan && idx[sesiPilihan]) terpilih = sesiPilihan;
  if (!terpilih) {
    var t = now.getTime();
    var urut = sesi.slice().sort(function (a, b) { return a.mulai - b.mulai; });
    for (var i = 0; i < urut.length; i++) {
      if (t >= urut[i].mulai - 30 * 60000 && t <= urut[i].selesai) { terpilih = urut[i].id; break; }
    }
    if (!terpilih) {
      for (var j = 0; j < urut.length; j++) { if (urut[j].mulai > t) { terpilih = urut[j].id; break; } }
    }
    if (!terpilih && urut.length) terpilih = urut[urut.length - 1].id;
  }

  var ruang = [];
  for (var k = 1; k <= 25; k++) {
    var item = { ruang: k, kode: '', nama: '', status: '-', jam: '' };
    for (var m = 0; m < rows.length; m++) {
      var r2 = rows[m];
      if (r2[0] === terpilih && Number(r2[4]) === k) {
        item.kode = r2[5]; item.nama = String(r2[6]); item.status = String(r2[7]);
        item.jam = (r2[7] === 'Hadir' && r2[8] instanceof Date) ? Utilities.formatDate(r2[8], tz, 'HH:mm:ss') : '';
        break;
      }
    }
    ruang.push(item);
  }

  var berjalan = '';
  sesi.forEach(function (x) { if (now.getTime() >= x.mulai && now.getTime() <= x.selesai) berjalan = x.id; });

  var out = {
    sekarang: now.getTime(),
    sesiBerjalan: berjalan,
    diperbarui: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss'),
    sesiTerpilih: terpilih,
    sesiManual: sesiPilihan,
    total: { jadwal: totalJadwal, hadir: totalHadir },
    sesi: sesi.map(function (s) { return { id: s.id, hari: s.hari, jam: s.jam, waktu: s.waktu, mapel: s.mapel, mulai: s.mulai, selesai: s.selesai, jadwal: s.jadwal, hadir: s.hadir }; }),
    timeline: TIMELINE_UJIAN.map(function (t) { return [t[0], ov[t[0]] || t[1], t[2] || '']; }),
    ruang: ruang
  };
  cache.put(kunci, JSON.stringify(out), 8);
  return out;
}

/** Rekap per pengawas untuk layar monitor. */
function ambilRekapGuru() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('rekapguru');
  if (hit) return JSON.parse(hit);
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('REKAP_GURU');
  var v = sh.getRange(5, 1, 61, 6).getValues(); // A..F
  var out = [];
  v.forEach(function (r) {
    if (Number(r[2]) > 0) out.push({ kode: r[0], nama: String(r[1]), jadwal: r[2], hadir: r[3], belum: r[4] });
  });
  cache.put('rekapguru', JSON.stringify(out), 15);
  return out;
}


/** Jadwal ruang ringkas: [idSesi, ruang, kode, nama, status]. */
function ambilJadwalRuang_() {
  var jad = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('JADWAL');
  var n = Math.max(jad.getLastRow() - 1, 1);
  var v = jad.getRange(2, 1, n, 8).getValues(); // A..H
  var out = [];
  v.forEach(function (r) {
    if (r[0]) out.push([String(r[0]), Number(r[4]), r[5], String(r[6]), String(r[7])]);
  });
  return out;
}

/** Satu panggilan untuk semua kebutuhan layar monitor (hemat kuota). */
function ambilSemuaMonitor(sesiPilihan) {
  var cache = CacheService.getScriptCache();
  var kunci = 'all|' + String(sesiPilihan || '');
  var hit = cache.get(kunci);
  if (hit) return JSON.parse(hit);
  var out = { data: ambilDataMonitor(sesiPilihan), rekap: ambilRekapGuru(), jadwal: ambilJadwalRuang_(), panitia: ambilPanitia_(), syafahi: ambilSyafahi_(), pu: ambilPU_(), rekapPanitia: ambilRekapPanitia_() };
  cache.put(kunci, JSON.stringify(out), 8);
  return out;
}


/** Mengambil logo dari Google Drive (milik Anda) dan mengirimnya sebagai gambar siap tampil. */
function ambilLogo() {
  if (!LOGO_FILE_ID) return '';
  var cache = CacheService.getScriptCache();
  var hit = cache.get('logo');
  if (hit) return hit;
  var f = DriveApp.getFileById(LOGO_FILE_ID);
  var b = f.getThumbnail() || f.getBlob();
  var uri = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
  if (uri.length < 90000) cache.put('logo', uri, 3600);
  return uri;
}


/* ================= LAYAR TV (info untuk siswa) ================= */

var PENGUMUMAN_DEFAULT = [
  'Hadir di ruang ujian 15 menit sebelum ujian dimulai.',
  'Bawa kartu ujian dan alat tulis sendiri.',
  'Dilarang membawa HP dan alat elektronik ke ruang ujian.',
  'Kerjakan dengan jujur. Awali dengan basmalah dan doa.',
  'Siswa kelas Enrichment mengikuti ujian berbasis komputer (CBT) di Laboratorium Komputer untuk mapel bertanda *.'
];

/** Pengumuman dari sheet PENGUMUMAN (kolom A = teks, kolom B = YA/TIDAK). Bila sheet belum ada, pakai bawaan. */
function ambilPengumuman_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('PENGUMUMAN');
  if (!sh) return PENGUMUMAN_DEFAULT.slice();
  var n = Math.max(sh.getLastRow() - 1, 1);
  var v = sh.getRange(2, 1, n, 2).getValues();
  var out = [];
  v.forEach(function (r) {
    var t = String(r[0] || '').trim();
    var tampil = String(r[1] || '').trim().toUpperCase();
    if (t && tampil !== 'TIDAK') out.push(t);
  });
  return out;
}

/** Data untuk layar TV: agenda berurutan (ujian, istirahat, program unggulan) dalam epoch ms. */
function ambilDataTv() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('tv');
  if (hit) { var d = JSON.parse(hit); d.sekarang = Date.now(); return d; }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var m = ambilDataMonitor('');
  var sesiBy = {}, hariBy = {}, tglBy = {};
  m.sesi.forEach(function (x) {
    sesiBy[x.id] = x;
    var p = x.id.split('-')[0];
    if (!hariBy[p]) { hariBy[p] = x.hari; tglBy[p] = Utilities.formatDate(new Date(x.mulai), tz, 'yyyy-MM-dd'); }
  });

  var agenda = [];
  m.timeline.forEach(function (t) {
    var id = t[0], p = id.split('-')[0], x = sesiBy[id];
    if (x) {
      agenda.push({ id: id, tgl: tglBy[p], hari: x.hari, jam: x.jam, mapel: x.mapel, waktu: x.waktu,
                    mulai: x.mulai, selesai: x.selesai, tipe: 'ujian', siap: x.hadir, total: x.jadwal });
    } else {
      var w = String(t[2] || '').split('-');
      var a = (w[0] || '').trim(), b = (w[1] || '').trim();
      if (!tglBy[p] || !a || !b) return;
      agenda.push({ id: id, tgl: tglBy[p], hari: hariBy[p], jam: '', mapel: t[1], waktu: a + ' - ' + b,
                    mulai: Utilities.parseDate(tglBy[p] + ' ' + a, tz, 'yyyy-MM-dd HH:mm').getTime(),
                    selesai: Utilities.parseDate(tglBy[p] + ' ' + b, tz, 'yyyy-MM-dd HH:mm').getTime(),
                    tipe: /^istirahat/i.test(t[1]) ? 'istirahat' : 'program' });
    }
  });
  agenda.sort(function (x, y) { return x.mulai - y.mulai; });

  var out = { agenda: agenda, pengumuman: ambilPengumuman_() };
  cache.put('tv', JSON.stringify(out), 10);
  out.sekarang = Date.now();
  return out;
}

/** Membuat sheet PENGUMUMAN berisi contoh. Edit teksnya kapan saja; layar TV ikut berubah. */
function siapkanPengumuman() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  if (ss.getSheetByName('PENGUMUMAN')) { ui.alert('Sheet PENGUMUMAN sudah ada. Edit langsung isinya.'); return; }
  var sh = ss.insertSheet('PENGUMUMAN');
  sh.getRange(1, 1, 1, 2).setValues([['Pengumuman (tampil di layar TV)', 'Tampilkan? (YA/TIDAK)']]).setFontWeight('bold');
  var rows = PENGUMUMAN_DEFAULT.map(function (t) { return [t, 'YA']; });
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  sh.setColumnWidth(1, 620); sh.setColumnWidth(2, 150);
  ui.alert('Sheet PENGUMUMAN dibuat. Ubah atau tambah baris sesuai kebutuhan. Tulis TIDAK di kolom B untuk menyembunyikan.');
}


/* ================= ABSENSI PANITIA (1x scan QR pribadi) ================= */

/** Dipanggil saat panitia scan QR pribadinya (link ...exec?p=NOMOR). */
function catatPanitia(no) {
  no = parseInt(no, 10);
  if (!(no > 0)) throw new Error('Kode panitia tidak terbaca.');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = ss.getSpreadsheetTimeZone();
    var sh = ss.getSheetByName('PANITIA');
    var pset = ss.getSheetByName('PANITIA_SESI');
    if (!sh || !pset) throw new Error('Sheet PANITIA atau PANITIA_SESI belum dipasang.');
    var now = new Date(), t = now.getTime();
    var buka = Number(pset.getRange('B3').getValue()); if (isNaN(buka)) buka = 60;
    var mode = String(pset.getRange('B4').getValue() || 'HARIAN').toUpperCase();

    var nRow = Math.max(sh.getLastRow() - 6, 1);
    var orang = sh.getRange(7, 1, nRow, 3).getValues();
    var baris = -1, nama = '', jabatan = '';
    for (var i = 0; i < orang.length; i++) {
      if (typeof orang[i][0] === 'number' && orang[i][0] === no) { baris = 7 + i; nama = String(orang[i][1]); jabatan = String(orang[i][2]); break; }
    }
    if (baris < 0) throw new Error('Nomor panitia ' + no + ' tidak ditemukan.');

    var sesi = [];
    pset.getRange(8, 1, 33, 9).getValues().forEach(function (r) {
      if (r[0] && r[7] instanceof Date && r[8] instanceof Date) {
        sesi.push({ id: r[0], mulai: r[7].getTime(), selesai: r[8].getTime(), tgl: Utilities.formatDate(r[7], tz, 'yyyy-MM-dd'), hari: String(r[2]), jam: r[4] });
      }
    });
    var hari = {};
    sesi.forEach(function (x) {
      var h = hari[x.tgl] = hari[x.tgl] || { awal: x.mulai, akhir: x.selesai, daftar: [] };
      h.awal = Math.min(h.awal, x.mulai); h.akhir = Math.max(h.akhir, x.selesai); h.daftar.push(x);
    });
    var hr = null;
    Object.keys(hari).forEach(function (k) {
      var h = hari[k];
      if (t >= h.awal - buka * 60000 && t <= h.akhir) hr = h;
    });
    if (!hr) return { ok: false, nama: nama, jabatan: jabatan, ket: 'Di luar jadwal kegiatan panitia.', slot: '' };

    var urut = hr.daftar.slice().sort(function (a, b) { return a.mulai - b.mulai; });
    var ids = sh.getRange(5, 6, 1, 40).getValues()[0];
    var cur = sh.getRange(baris, 6, 1, 40).getValues()[0];

    var target;
    if (mode === 'PER_SESI') {
      var dlm = urut.filter(function (x) { return t >= x.mulai - buka * 60000 && t <= x.selesai; });
      var pilih = dlm.filter(function (x) { return cur[ids.indexOf(x.id)] !== 'H'; })[0] || dlm[0];
      target = pilih ? [pilih] : [];
    } else {
      target = urut.filter(function (x) { return x.selesai > t; });
    }

    var baru = [], sudah = [];
    target.forEach(function (x) {
      var k = ids.indexOf(x.id);
      if (k < 0) return;
      if (cur[k] === 'H') sudah.push(x);
      else { sh.getRange(baris, 6 + k).setValue('H'); baru.push(x); }
    });
    var tandai = baru.length ? baru : sudah;
    var slotTxt = tandai.length
      ? hr.daftar[0].hari + ', jam ke-' + tandai.map(function (x) { return x.jam; }).join(', ')
      : '';
    var ket = baru.length ? 'Hadir tercatat' : (sudah.length ? 'Sudah tercatat sebelumnya' : 'Tidak ada sesi yang dapat ditandai');

    var log = ss.getSheetByName('PANITIA_LOG');
    if (log) log.appendRow([now, no, nama, baru.map(function (x) { return x.id; }).join(', '), ket]);
    SpreadsheetApp.flush();
    return { ok: baru.length > 0 || sudah.length > 0, nama: nama, jabatan: jabatan, ket: ket, slot: slotTxt };
  } finally {
    lock.releaseLock();
  }
}

function escHtml_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
}

/** Halaman hasil setelah panitia scan QR (tanpa perlu klik apa pun). */
/** Kerangka halaman hasil scan (panitia & penguji PU), tema EdTech. */
function kerangkaHasil_(ok, isi) {
  var w = ok ? ['#1fa855', '#14803e', '#137a3b'] : ['#e5484d', '#b32f34', '#b3262c'];
  var ikon = ok ? 'M26 52l17 17 33-37' : 'M33 33l34 34M67 33L33 67';
  return '<!DOCTYPE html><html><head><base target="_top"><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Fredoka:wght@600&family=Nunito:wght@700;800&display=swap" media="print" onload="this.media=\'all\'"><style>' +
    '*{box-sizing:border-box}body{margin:0;font:700 16px/1.45 Nunito,Arial,sans-serif;color:#17315c;background:linear-gradient(' + w[0] + ' 0 38vh,#f2f8ff 38vh);min-height:100vh;display:flex;align-items:center;justify-content:center;padding:16px}' +
    '.c{background:#fff;border:2px solid #d6e3f5;border-bottom-width:6px;border-radius:28px;text-align:center;padding:26px 20px;width:100%;max-width:400px}' +
    '.ik{width:112px;height:112px;border-radius:50%;background:' + w[0] + ';box-shadow:0 7px 0 ' + w[1] + ';margin:0 auto 22px;display:block}' +
    '.st{font:600 31px/1.15 Fredoka,Nunito,Arial,sans-serif;color:' + w[2] + '}.nm{font-size:22px;font-weight:800;line-height:1.25;margin-top:12px}' +
    '.jb,.sl{font-size:15px;color:#5a6f93;margin-top:4px}.sl2{font-size:19px;font-weight:800;margin-top:12px}.ke{font-size:17px;margin-top:14px;background:#eef5fd;border-radius:16px;padding:12px}.sl{margin-top:10px}' +
    '</style></head><body><div class="c"><svg class="ik" viewBox="0 0 100 100"><path d="' + ikon + '" fill="none" stroke="#fff" stroke-width="11" stroke-linecap="round" stroke-linejoin="round"/></svg>' + isi + '</div></body></html>';
}

function halamanPanitia_(no) {
  var r, galat = '';
  try { r = catatPanitia(no); } catch (e) { galat = String(e && e.message ? e.message : e); }
  var ok = !galat && r && r.ok;
  var isi = galat
    ? '<div class="st">Gagal</div><div class="ke">' + escHtml_(galat) + '</div>'
    : '<div class="st">' + (ok ? 'Hadir tercatat!' : 'Belum tercatat') + '</div><div class="nm">' + escHtml_(r.nama) + '</div><div class="jb">' + escHtml_(r.jabatan) +
      '</div><div class="ke">' + escHtml_(r.ket) + '</div>' + (r.slot ? '<div class="sl">' + escHtml_(r.slot) + '</div>' : '');
  var html = kerangkaHasil_(ok, isi);
  return HtmlService.createHtmlOutput(html).setTitle('Absensi Panitia ASAS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Ringkasan absensi panitia untuk halaman monitor (hari berjalan atau berikutnya). */
function ambilPanitia_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = ss.getSpreadsheetTimeZone();
    var sh = ss.getSheetByName('PANITIA'), pset = ss.getSheetByName('PANITIA_SESI');
    if (!sh || !pset) return null;
    var t = Date.now();
    var buka = Number(pset.getRange('B3').getValue()); if (isNaN(buka)) buka = 60;

    var sesi = [];
    pset.getRange(8, 1, 33, 9).getValues().forEach(function (r) {
      if (r[0] && r[7] instanceof Date && r[8] instanceof Date) {
        sesi.push({ id: r[0], mulai: r[7].getTime(), selesai: r[8].getTime(), tgl: Utilities.formatDate(r[7], tz, 'yyyy-MM-dd'), hari: String(r[2]), jam: r[4] });
      }
    });
    var hari = {}, order = [];
    sesi.forEach(function (x) {
      if (!hari[x.tgl]) { hari[x.tgl] = { awal: x.mulai, akhir: x.selesai, daftar: [], hari: x.hari }; order.push(x.tgl); }
      var h = hari[x.tgl]; h.awal = Math.min(h.awal, x.mulai); h.akhir = Math.max(h.akhir, x.selesai); h.daftar.push(x);
    });
    order.sort(function (a, b) { return hari[a].awal - hari[b].awal; });
    var pilih = null;
    order.forEach(function (k) { var h = hari[k]; if (!pilih && t <= h.akhir) pilih = h; });
    if (!pilih && order.length) pilih = hari[order[order.length - 1]];
    if (!pilih) return null;
    var slots = pilih.daftar.slice().sort(function (a, b) { return a.mulai - b.mulai; });

    var ids = sh.getRange(5, 6, 1, 40).getValues()[0];
    var NS = ids.filter(function (x) { return x !== ''; }).length;
    var n = Math.max(sh.getLastRow() - 6, 1);
    var vals = sh.getRange(7, 1, n, 6 + NS + 5).getValues();
    var orang = [];
    vals.forEach(function (r) {
      if (typeof r[0] !== 'number') return;
      orang.push({
        no: r[0], nama: String(r[1]), jabatan: String(r[2]),
        s: slots.map(function (x) { var k = ids.indexOf(x.id); return k < 0 ? '' : String(r[5 + k]); }),
        hadir: r[5 + NS], izin: r[6 + NS], sakit: r[7 + NS], belum: r[8 + NS]
      });
    });
    // sesi acuan: terakhir yang sudah mulai, atau yang pertama
    var acuan = 0;
    slots.forEach(function (x, i) { if (t >= x.mulai) acuan = i; });
    var hadirAcuan = orang.filter(function (o) { return o.s[acuan] === 'H'; }).length;
    return {
      hari: pilih.hari,
      slot: slots.map(function (x) { return { id: x.id, jam: x.jam, mulai: t >= x.mulai }; }),
      acuan: acuan, hadirAcuan: hadirAcuan, total: orang.length, orang: orang
    };
  } catch (e) {
    return null;
  }
}


/* ================= REKAP UJIAN SYAFAHI (penguji) ================= */

/** Membaca sheet SYAFAHI: nama penguji, kelas, pelajaran, status (H/B/I/S), nama badal untuk 3 hari. */
function ambilSyafahi_() {
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('SYAFAHI');
    if (!sh) return null;
    var hdr = sh.getRange(3, 3, 1, 12).getValues()[0];
    var hari = [String(hdr[0]), String(hdr[4]), String(hdr[8])];
    var n = Math.max(sh.getLastRow() - 4, 1);
    var v = sh.getRange(5, 1, n, 14).getValues();
    var orang = [];
    v.forEach(function (r) {
      if (typeof r[0] !== 'number' || !String(r[1]).trim()) return;
      var h = [];
      for (var d = 0; d < 3; d++) {
        var b = 2 + d * 4;
        h.push({ kelas: String(r[b]), mapel: String(r[b + 1]), st: String(r[b + 2]).toUpperCase(), badal: String(r[b + 3]) });
      }
      orang.push({ no: r[0], nama: String(r[1]), h: h });
    });
    return { hari: hari, orang: orang };
  } catch (e) {
    return null;
  }
}


/* ================= JADWAL PENGUJI PROGRAM UNGGULAN (PU) ================= */

/** Membaca sheet PU: pembagian mapel per hari (L5:R7) dan penguji per kelas (A5:J29). */
function ambilPU_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName('PU');
    if (!sh) return null;
    var waktu = {};
    var ps = ss.getSheetByName('PANITIA_SESI');
    if (ps) {
      ps.getRange(8, 1, 33, 9).getValues().forEach(function (r) {
        if (r[0] && r[7] instanceof Date && r[8] instanceof Date) waktu[String(r[0])] = [r[7].getTime(), r[8].getTime()];
      });
    }
    var tb = sh.getRange(5, 12, 3, 7).getValues();
    var hari = tb.map(function (r) {
      var w = waktu[String(r[3])] || [0, 0];
      return { label: String(r[1]), waktu: String(r[2]), id: String(r[3]), mulai: w[0], selesai: w[1],
               mapel: [String(r[4]), String(r[5]), String(r[6])] };
    });
    var n = Math.min(Math.max(sh.getLastRow() - 4, 1), 40);
    var v = sh.getRange(5, 1, n, 10).getValues();
    var kelas = [];
    v.forEach(function (r) {
      var k = String(r[0]).trim();
      if (!/^[0-9]/.test(k)) return;
      kelas.push({ kelas: k, d: [
        { mapel: String(r[4]), penguji: String(r[5]) },
        { mapel: String(r[6]), penguji: String(r[7]) },
        { mapel: String(r[8]), penguji: String(r[9]) }
      ] });
    });
    var tz = ss.getSpreadsheetTimeZone();
    var ab = ss.getSheetByName('PU_ABSEN');
    var ambil = {};
    if (ab) {
      ab.getRange(7, 1, 40, 7).getValues().forEach(function (r) {
        var k = String(r[0]).trim();
        if (!/^[0-9]/.test(k)) return;
        ambil[k] = [0, 1, 2].map(function (d) {
          var j = r[2 + d * 2];
          return { st: String(r[1 + d * 2]).toUpperCase(), jam: (j instanceof Date) ? Utilities.formatDate(j, tz, 'HH:mm:ss') : '' };
        });
      });
    }
    kelas.forEach(function (k) {
      var a = ambil[k.kelas];
      k.d.forEach(function (x, d) { x.st = a ? a[d].st : ''; x.jam = a ? a[d].jam : ''; });
    });
    return { hari: hari, kelas: kelas, absen: !!ab };
  } catch (e) {
    return null;
  }
}


/* ================= ABSENSI PENGUJI PU (1x scan QR guru) ================= */

function normNama_(x) { return String(x || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

/** Konfigurasi absen penguji PU (jadwal sesi, kode->nama, jadwal per kelas). Cache 2 menit. */
function puCfg_(ss) {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('cfg_pu');
  if (hit) return JSON.parse(hit);
  var pu = ss.getSheetByName('PU'), ab = ss.getSheetByName('PU_ABSEN'), kd = ss.getSheetByName('PU_KODE'), ps = ss.getSheetByName('PANITIA_SESI');
  var cfg = { ada: false };
  if (pu && ab && kd && ps) {
    var buka = Number(ab.getRange('E3').getValue()); if (isNaN(buka)) buka = 15;
    var waktu = {};
    ps.getRange(8, 1, 33, 9).getValues().forEach(function (r) {
      if (r[0] && r[7] instanceof Date && r[8] instanceof Date) waktu[String(r[0])] = [r[7].getTime(), r[8].getTime()];
    });
    var hari = pu.getRange(5, 12, 3, 7).getValues().map(function (r) {
      var w = waktu[String(r[3])] || [0, 0];
      return { label: String(r[1]), mulai: w[0], selesai: w[1] };
    });
    var kode = {};
    kd.getRange(5, 2, 40, 2).getValues().forEach(function (r) {
      if (Number(r[1]) > 0 && String(r[0]).trim()) kode[Number(r[1])] = String(r[0]).trim();
    });
    var n = Math.min(Math.max(pu.getLastRow() - 4, 1), 40);
    var kelas = [];
    pu.getRange(5, 1, n, 10).getValues().forEach(function (r) {
      if (!/^[0-9]/.test(String(r[0]).trim())) return;
      kelas.push({ k: String(r[0]).trim(), m: [String(r[4]), String(r[6]), String(r[8])], p: [normNama_(r[5]), normNama_(r[7]), normNama_(r[9])] });
    });
    var abRow = {};
    ab.getRange(7, 1, 40, 1).getValues().forEach(function (r, i) { var k = String(r[0]).trim(); if (/^[0-9]/.test(k)) abRow[k] = 7 + i; });
    cfg = { ada: true, buka: buka, hari: hari, kode: kode, kelas: kelas, abRow: abRow };
  }
  cache.put('cfg_pu', JSON.stringify(cfg), 600);
  return cfg;
}

/** Jendela waktu absen PU (epoch ms) untuk dipakai halaman scanner dan doGet. */
function jendelaPU_(ss) {
  var c = puCfg_(ss);
  if (!c.ada) return [];
  return c.hari.filter(function (h) { return h.mulai > 0; }).map(function (h) { return [h.mulai - c.buka * 60000, h.selesai]; });
}

/**
 * Dipanggil saat QR guru discan. Jika waktu sedang berada dalam sesi PU dan kode itu terdaftar sebagai
 * penguji PU, kehadiran dicatat (terlambat tetap Hadir). Selain itu mengembalikan {handled:false}
 * agar alur pengawas ruang berjalan seperti biasa.
 */
function catatPU(kode) {
  kode = parseInt(kode, 10);
  if (!(kode > 0)) return { handled: false };
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var c = puCfg_(ss);
    if (!c.ada) return { handled: false };
    var now = new Date(), t = now.getTime();
    var d = -1;
    for (var i = 0; i < 3; i++) {
      var h = c.hari[i];
      if (h && h.mulai > 0 && t >= h.mulai - c.buka * 60000 && t <= h.selesai) { d = i; break; }
    }
    if (d < 0) return { handled: false };
    var nama = c.kode[kode];
    if (!nama) return { handled: false };

    var hariLbl = c.hari[d].label, key = normNama_(nama), kelas = '', mapel = '';
    c.kelas.forEach(function (k) { if (!kelas && k.p[d] === key) { kelas = k.k; mapel = k.m[d]; } });
    if (!kelas) return { handled: true, ok: false, nama: nama, hari: hariLbl, ket: 'Anda tidak terjadwal menguji PU pada hari ini.' };
    var baris = c.abRow[kelas];
    if (!baris) return { handled: true, ok: false, nama: nama, hari: hariLbl, kelas: kelas, mapel: mapel, ket: 'Kelas ' + kelas + ' belum ada di sheet PU_ABSEN.' };

    var ab = ss.getSheetByName('PU_ABSEN');
    var kolSt = 2 + d * 2;
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var cur = String(ab.getRange(baris, kolSt).getValue()).toUpperCase();
      var ket;
      if (cur === 'H') { ket = 'Sudah tercatat sebelumnya'; }
      else { ab.getRange(baris, kolSt, 1, 2).setValues([['H', now]]); ket = 'Hadir tercatat'; }
      return { handled: true, ok: true, nama: nama, hari: hariLbl, kelas: kelas, mapel: mapel, ket: ket };
    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    return { handled: false };
  }
}

/** Halaman hasil setelah penguji PU scan QR guru. */
function halamanPU_(r) {
  var ok = !!r.ok;
  var isi = '<div class="st">' + (ok ? 'Hadir tercatat!' : 'Belum tercatat') + '</div><div class="nm">' + escHtml_(r.nama) + '</div>' +
    '<div class="jb">Penguji Program Unggulan</div>' +
    (r.kelas ? '<div class="sl2">Kelas ' + escHtml_(r.kelas) + ' &middot; ' + escHtml_(r.mapel) + '</div>' : '') +
    '<div class="ke">' + escHtml_(r.ket) + '</div>' + (r.hari ? '<div class="sl">' + escHtml_(r.hari) + '</div>' : '');
  var html = kerangkaHasil_(ok, isi);
  return HtmlService.createHtmlOutput(html).setTitle('Absensi Penguji PU')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


/* ================= REKAP FULL ABSEN PANITIA (lomba lari) ================= */

/**
 * Data mentah seluruh sesi panitia (30 Nov - 9 Des): status tiap sesi per panitia dan
 * kecepatan absen (menit lebih awal dari jam mulai pertama hari itu, dari PANITIA_LOG).
 */
function ambilRekapPanitia_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tz = ss.getSpreadsheetTimeZone();
    var sh = ss.getSheetByName('PANITIA'), ps = ss.getSheetByName('PANITIA_SESI');
    if (!sh || !ps) return null;

    var meta = {};
    ps.getRange(8, 1, 33, 9).getValues().forEach(function (r) {
      if (r[0] && r[7] instanceof Date && r[8] instanceof Date) {
        meta[String(r[0])] = { id: String(r[0]), mulai: r[7].getTime(), selesai: r[8].getTime(),
                               tgl: Utilities.formatDate(r[7], tz, 'yyyy-MM-dd'), label: String(r[2]), jam: r[4] };
      }
    });
    var ids = sh.getRange(5, 6, 1, 40).getValues()[0];
    var NS = ids.filter(function (x) { return x !== ''; }).length;
    var slots = [];
    for (var k = 0; k < NS; k++) {
      var m = meta[String(ids[k])];
      slots.push(m || { id: String(ids[k]), mulai: 0, selesai: 0, tgl: '', label: '', jam: '' });
    }
    var hari = [], idxHari = {};
    slots.slice().sort(function (a, b) { return a.mulai - b.mulai; }).forEach(function (x) {
      if (!x.tgl) return;
      if (idxHari[x.tgl] === undefined) { idxHari[x.tgl] = hari.length; hari.push({ tgl: x.tgl, label: x.label, awal: x.mulai }); }
      else if (x.mulai < hari[idxHari[x.tgl]].awal) hari[idxHari[x.tgl]].awal = x.mulai;
    });

    var awal = {};
    var lg = ss.getSheetByName('PANITIA_LOG');
    if (lg && lg.getLastRow() > 1) {
      lg.getRange(2, 1, lg.getLastRow() - 1, 5).getValues().forEach(function (r) {
        if (!(r[0] instanceof Date) || !String(r[3]).trim()) return;   // hanya scan yang menandai sesi baru
        var tgl = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd'), no = r[1], w = r[0].getTime();
        awal[no] = awal[no] || {};
        if (!awal[no][tgl] || w < awal[no][tgl]) awal[no][tgl] = w;
      });
    }

    var n = Math.max(sh.getLastRow() - 6, 1);
    var vals = sh.getRange(7, 1, n, 5 + NS).getValues();
    var orang = [];
    vals.forEach(function (r) {
      if (typeof r[0] !== 'number' || !String(r[1]).trim()) return;
      var s = []; for (var q = 0; q < NS; q++) s.push(String(r[5 + q]).toUpperCase());
      orang.push({
        no: r[0], nama: String(r[1]), jabatan: String(r[2]), s: s,
        awal: hari.map(function (d) { var w = awal[r[0]] && awal[r[0]][d.tgl]; return w ? Math.round((d.awal - w) / 60000) : null; })
      });
    });
    return { slot: slots, hari: hari, orang: orang, adaLog: !!lg };
  } catch (e) {
    return null;
  }
}


/* ================= LAPORAN EXCEL: KEHADIRAN PER PENGAWAS / PENGUJI ================= */

var KOLOM_REKAP = ['No', 'Kode Guru', 'Nama', 'Syafahi Hadir', 'Syafahi Jadwal', 'Siswa Syafahi (hadir)', 'Ujian Tulis Hadir', 'Ujian Tulis Jadwal',
                   'PU Hadir', 'PU Jadwal', 'Siswa PU (hadir)', 'Total Hadir', 'Total Jadwal', '% Kehadiran', 'Dibadal'];

function normKelas_(k) { return String(k == null ? '' : k).trim().toUpperCase().replace(/^(\d)\.U$/, '$1U'); }
function statusTeks_(st) {
  st = String(st || '').toUpperCase();
  return st === 'H' ? 'Hadir' : st === 'B' ? 'Dibadal' : st === 'I' ? 'Izin' : st === 'S' ? 'Sakit' : 'Belum';
}

/**
 * Menyusun laporan kehadiran dalam beberapa lembar terpisah:
 * Rekap Total (per orang), Ujian Tulis (pengawas ruang), Syafahi (per kelas), PU (per kelas), + Keterangan.
 * Honor Syafahi dan PU mengikuti jumlah siswa per kelas, jadi keduanya dirinci per kelas lengkap dengan kolom Jumlah Siswa
 * (diisi dari sheet JUMLAH_SISWA).
 */
function susunLaporan_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var orang = {};
  function ambil(kode, nama) {
    var k = kode ? 'K' + kode : 'N' + normNama_(nama);
    if (!orang[k]) orang[k] = { key: k, kode: kode || '', nama: nama, sy: [0, 0, 0], tl: [0, 0], pu: [0, 0, 0], bd: 0, hari: {} };
    return orang[k];
  }

  var siswa = {};
  var js = ss.getSheetByName('JUMLAH_SISWA');
  if (js) js.getRange(5, 1, 40, 2).getValues().forEach(function (r) {
    var k = normKelas_(r[0]), n = Number(r[1]);
    if (k && n > 0) siswa[k] = n;
  });

  var guru = {};
  var mg = ss.getSheetByName('MASTER_GURU');
  if (mg) mg.getRange(2, 1, 99, 2).getValues().forEach(function (r) {
    if (typeof r[0] === 'number' && String(r[1]).trim()) guru[r[0]] = String(r[1]).trim();
  });

  // ---- Ujian Tulis (pengawas ruang)
  var labelHari = {}, urutHari = [];
  var pg = ss.getSheetByName('PENGATURAN');
  if (pg) pg.getRange(10, 1, 31, 3).getValues().forEach(function (r) {
    var id = String(r[0]); if (!id) return;
    var p = id.split('-')[0];
    if (!labelHari[p]) { labelHari[p] = String(r[2]).replace(/,/, '').replace(/\s*\d{4}$/, ''); urutHari.push(p); }
  });
  var jd = ss.getSheetByName('JADWAL');
  if (jd) {
    var nJ = Math.max(jd.getLastRow() - 1, 1);
    jd.getRange(2, 1, nJ, 8).getValues().forEach(function (r) {
      var kode = Number(r[5]);
      if (!r[0] || !(kode > 0)) return;
      var o = ambil(kode, guru[kode] || String(r[6]));
      o.tl[1]++;
      if (String(r[7]) === 'Hadir') { o.tl[0]++; var p = String(r[0]).split('-')[0]; o.hari[p] = (o.hari[p] || 0) + 1; }
    });
  }

  var detSy = [], detPu = [];

  // ---- Ujian PU (penguji), per kelas
  var pu = ss.getSheetByName('PU'), ab = ss.getSheetByName('PU_ABSEN'), kd = ss.getSheetByName('PU_KODE');
  if (pu && kd) {
    var puKode = {};
    kd.getRange(5, 2, 40, 2).getValues().forEach(function (r) {
      if (Number(r[1]) > 0 && String(r[0]).trim()) puKode[normNama_(r[0])] = Number(r[1]);
    });
    var abRow = {};
    if (ab) ab.getRange(7, 1, 40, 7).getValues().forEach(function (r) {
      var k = String(r[0]).trim();
      if (/^[0-9]/.test(k)) abRow[k] = [String(r[1]).toUpperCase(), String(r[3]).toUpperCase(), String(r[5]).toUpperCase()];
    });
    var hariPU = pu.getRange(5, 12, 3, 7).getValues().map(function (r) { return String(r[1]); });
    var nP = Math.min(Math.max(pu.getLastRow() - 4, 1), 40);
    pu.getRange(5, 1, nP, 10).getValues().forEach(function (r) {
      var k = String(r[0]).trim();
      if (!/^[0-9]/.test(k)) return;
      [0, 1, 2].forEach(function (d) {
        var nama = String(r[5 + d * 2]).trim();
        if (!nama) return;
        var kode = puKode[normNama_(nama)] || '';
        var o = ambil(kode, (kode && guru[kode]) || nama);
        var st = abRow[k] ? abRow[k][d] : '';
        var sw = siswa[normKelas_(k)] || '';
        o.pu[1]++;
        if (st === 'H') { o.pu[0]++; o.pu[2] += Number(sw) || 0; } else if (st === 'B') { o.bd++; }
        detPu.push({ key: o.key, d: d, kelas: k, row: [o.kode, o.nama, hariPU[d], k, String(r[4 + d * 2]), statusTeks_(st), sw] });
      });
    });
  }

  // ---- Ujian Syafahi (penguji), per kelas
  var sy = ss.getSheetByName('SYAFAHI'), lk = ss.getSheetByName('LAPORAN_KODE');
  if (sy) {
    var syKode = {};
    if (lk) lk.getRange(5, 2, 40, 2).getValues().forEach(function (r) {
      if (Number(r[1]) > 0 && String(r[0]).trim()) syKode[normNama_(r[0])] = Number(r[1]);
    });
    var hdr = sy.getRange(3, 3, 1, 12).getValues()[0];
    var hariSy = [String(hdr[0]), String(hdr[4]), String(hdr[8])];
    var nS = Math.max(sy.getLastRow() - 4, 1);
    sy.getRange(5, 1, nS, 14).getValues().forEach(function (r) {
      if (typeof r[0] !== 'number' || !String(r[1]).trim()) return;
      var nama = String(r[1]).trim();
      var kode = syKode[normNama_(nama)] || '';
      var o = ambil(kode, (kode && guru[kode]) || nama);
      [0, 1, 2].forEach(function (d) {
        var kelas = String(r[2 + d * 4]).trim(), mapel = String(r[3 + d * 4]), st = String(r[4 + d * 4]).toUpperCase(), badal = String(r[5 + d * 4]).trim();
        if (!kelas && !st) return;
        var sw = siswa[normKelas_(kelas)] || '';
        o.sy[1]++;
        if (st === 'H') { o.sy[0]++; o.sy[2] += Number(sw) || 0; }
        else if (st === 'B') {
          o.bd++;
          if (badal) {                                   // pengganti ikut dicatat hadir pada kelas tsb (untuk honor)
            var p2 = ambil('', badal);
            p2.sy[1]++; p2.sy[0]++; p2.sy[2] += Number(sw) || 0;
            detSy.push({ key: p2.key, d: d, kelas: kelas, row: [p2.kode, p2.nama, hariSy[d], kelas, mapel, 'Hadir (badal)', 'Menggantikan: ' + o.nama, sw] });
          }
        }
        detSy.push({ key: o.key, d: d, kelas: kelas, row: [o.kode, o.nama, hariSy[d], kelas, mapel, statusTeks_(st), st === 'B' ? badal : '', sw] });
      });
    });
  }

  // ---- urutan orang
  var daftar = Object.keys(orang).map(function (k) { return orang[k]; }).filter(function (o) {
    return (o.sy[1] + o.tl[1] + o.pu[1]) > 0;
  });
  daftar.sort(function (a, b) {
    if (a.kode && b.kode) return a.kode - b.kode;
    if (a.kode) return -1;
    if (b.kode) return 1;
    return a.nama.localeCompare(b.nama);
  });
  var ord = {};
  daftar.forEach(function (o, i) { ord[o.key] = i; });
  function urut(arr) {
    return arr.slice().sort(function (a, b) {
      return ((ord[a.key] === undefined ? 9999 : ord[a.key]) - (ord[b.key] === undefined ? 9999 : ord[b.key])) || (a.d - b.d) || String(a.kelas).localeCompare(String(b.kelas));
    });
  }

  var tH = 0, tJ = 0;
  var rekap = daftar.map(function (o, i) {
    var h = o.sy[0] + o.tl[0] + o.pu[0], j = o.sy[1] + o.tl[1] + o.pu[1];
    tH += h; tJ += j;
    return [i + 1, o.kode, o.nama, o.sy[0], o.sy[1], o.sy[2] || 0, o.tl[0], o.tl[1], o.pu[0], o.pu[1], o.pu[2] || 0, h, j, j ? Math.round(h * 10000 / j) / 10000 : 0, o.bd];
  });

  var tulis = daftar.filter(function (o) { return o.tl[1] > 0; }).map(function (o, i) {
    var row = [i + 1, o.kode, o.nama, o.tl[0], o.tl[1], o.tl[1] ? Math.round(o.tl[0] * 10000 / o.tl[1]) / 10000 : 0];
    urutHari.forEach(function (p) { row.push(o.hari[p] || 0); });
    return row;
  });
  var kolTulis = ['No', 'Kode Guru', 'Nama', 'Hadir', 'Jadwal', '% Kehadiran'].concat(urutHari.map(function (p) { return labelHari[p]; }));

  var syBaris = urut(detSy).map(function (x, i) { return [i + 1].concat(x.row); });
  var puBaris = urut(detPu).map(function (x, i) { return [i + 1].concat(x.row); });

  var kelasKosong = 0;
  syBaris.concat(puBaris).forEach(function (b) { if (b[b.length - 1] === '') kelasKosong++; });

  return {
    dibuat: Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm'),
    ringkas: { orang: rekap.length, hadir: tH, jadwal: tJ, siswaKosong: kelasKosong, adaSiswa: Object.keys(siswa).length },
    lembar: [
      { nama: 'Rekap Total', kolom: KOLOM_REKAP, baris: rekap, lebar: [5, 10, 34, 13, 13, 20, 16, 16, 10, 10, 17, 12, 13, 14, 9], persen: [13] },
      { nama: 'Ujian Tulis', kolom: kolTulis, baris: tulis, lebar: [5, 10, 34, 9, 9, 14].concat(urutHari.map(function () { return 13; })), persen: [5] },
      { nama: 'Syafahi', kolom: ['No', 'Kode Guru', 'Nama Penguji', 'Hari/Tanggal', 'Kelas', 'Mapel', 'Status', 'Keterangan Badal', 'Jumlah Siswa'], baris: syBaris, lebar: [5, 10, 34, 26, 8, 18, 14, 36, 14], persen: [] },
      { nama: 'PU', kolom: ['No', 'Kode Guru', 'Nama Penguji', 'Hari/Tanggal', 'Kelas', 'Mapel', 'Status', 'Jumlah Siswa'], baris: puBaris, lebar: [5, 10, 34, 26, 8, 18, 14, 14], persen: [] }
    ],
    keterangan: [
      ['Laporan Kehadiran Pengawas/Penguji - ASAS Ganjil 2026/2027'], ['MTs Attaqwa Putra'], [''],
      ['Sheet', 'Isi'],
      ['Rekap Total', 'Satu baris per orang: total hadir dari Ujian Syafahi, Ujian Tulis, dan PU. Kode Guru dipakai sebagai kunci (kosong = belum ada pasangan kode).'],
      ['Ujian Tulis', 'Pengawas ruang 3 - 9 Des 2026: jumlah sesi hadir per orang dan per hari.'],
      ['Syafahi', 'Rincian per kelas per hari (30 Nov - 2 Des 2026) beserta Jumlah Siswa. Honor mengikuti jumlah siswa per kelas.'],
      ['PU', 'Rincian per kelas per hari (7 - 9 Des 2026) beserta Jumlah Siswa. Honor mengikuti jumlah siswa per kelas.'],
      [''],
      ['Status', 'Hadir = hadir sendiri. Dibadal = diwakilkan (nama pengganti di Keterangan Badal). Hadir (badal) = pengganti yang hadir. Izin, Sakit, Belum.'],
      ['Jumlah Siswa', 'Diambil dari sheet JUMLAH_SISWA. Kosong berarti jumlah siswa kelas itu belum diisi.'],
      ['% Kehadiran', 'Total Hadir dibagi Total Jadwal.']
    ]
  };
}

/** Dipanggil dari tombol Unduh Laporan Excel di halaman monitor. */
function ambilLaporan() {
  return susunLaporan_();
}

/** Menu Sheet: membuat file Excel baru berisi laporan saja (semua lembar), lalu menampilkan tautan unduhnya. */
function buatFileLaporan() {
  var ui = SpreadsheetApp.getUi();
  var lap = susunLaporan_();
  var nama = 'Laporan Kehadiran ASAS 2026-2027 (' + lap.dibuat.slice(0, 10).replace(/\//g, '-') + ')';
  var baru = SpreadsheetApp.create(nama);
  lap.lembar.forEach(function (l, i) {
    var sh = i === 0 ? baru.getSheets()[0] : baru.insertSheet();
    sh.setName(l.nama);
    var data = [l.kolom].concat(l.baris);
    sh.getRange(1, 1, data.length, l.kolom.length).setValues(data);
    sh.getRange(1, 1, 1, l.kolom.length).setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff');
    l.persen.forEach(function (c) { sh.getRange(2, c + 1, Math.max(l.baris.length, 1), 1).setNumberFormat('0%'); });
    sh.setFrozenRows(1);
    l.lebar.forEach(function (w, c) { sh.setColumnWidth(c + 1, Math.round(w * 7.5) + 10); });
  });
  var kt = baru.insertSheet('Keterangan');
  var maks = 2;
  var ket = lap.keterangan.map(function (r) { var x = r.slice(); while (x.length < maks) x.push(''); return x; });
  kt.getRange(1, 1, ket.length, maks).setValues(ket);
  kt.setColumnWidth(1, 180); kt.setColumnWidth(2, 700);
  var id = baru.getId();
  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.6">' +
    '<p><b>Laporan siap.</b> ' + lap.ringkas.orang + ' orang, total hadir ' + lap.ringkas.hadir + ' dari ' + lap.ringkas.jadwal + ' jadwal.</p>' +
    (lap.ringkas.siswaKosong ? '<p style="color:#b45309">Perhatian: ' + lap.ringkas.siswaKosong + ' baris Syafahi/PU belum punya Jumlah Siswa. Isi sheet JUMLAH_SISWA lalu buat ulang.</p>' : '') +
    '<p><a target="_blank" href="https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx">Unduh Excel (.xlsx)</a></p>' +
    '<p><a target="_blank" href="https://docs.google.com/spreadsheets/d/' + id + '/edit">Buka file di Google Sheets</a></p></div>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(230), 'Laporan Kehadiran');
}
