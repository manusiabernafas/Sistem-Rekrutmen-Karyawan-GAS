/**
 * Rekrutmen Karyawan — halaman karier, lamaran online, skor otomatis, papan kanban HR, jadwal interview, laporan.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>             halaman karier publik: lowongan, melamar, cek status
 *   <url web app>?page=admin  panel HR (password)
 */

var SH = { cfg: 'Pengaturan', low: 'Lowongan', pel: 'Pelamar' };
var KOL_LOW = ['Kode', 'Posisi', 'Divisi', 'Lokasi', 'Tipe', 'Gaji Min', 'Gaji Max', 'Tampilkan Gaji', 'Deadline', 'Kuota', 'Pendidikan Min', 'Pengalaman Min', 'Deskripsi', 'Kualifikasi', 'Pertanyaan', 'Status'];
var KOL_PEL = ['ID', 'Masuk', 'Lowongan', 'Nama', 'Email', 'No HP', 'Kota', 'Pendidikan', 'Pengalaman', 'Link CV', 'Portofolio', 'Ekspektasi Gaji', 'Sumber', 'Jawaban', 'Motivasi', 'Skor', 'Tahap', 'Rating', 'Catatan', 'Jadwal', 'Riwayat'];
var TAHAP = ['Masuk', 'Screening', 'Interview', 'Penawaran', 'Diterima'];
var PENDIDIKAN = ['SMA/SMK', 'D3', 'S1/D4', 'S2', 'S3'];
var TIPE = ['Full-time', 'Kontrak', 'Magang', 'Paruh waktu'];
var SUMBER = ['Instagram', 'LinkedIn', 'JobStreet', 'Website', 'Teman / Referensi', 'Kampus', 'Lainnya'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'HR · ' : 'Karier · ') + (cfg.nama_perusahaan || 'Perusahaan'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(nama) { return HtmlService.createHtmlOutputFromFile(nama).getContent(); }

// ========================= Setup =========================

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  if (cfg.getLastRow() === 0) {
    var isi = [
      ['Kunci', 'Nilai', 'Keterangan'],
      ['nama_perusahaan', 'PT Rupa Karya Nusantara', 'Tampil di halaman karier'],
      ['tagline', 'Kami membangun produk digital untuk UMKM Indonesia.', 'Satu kalimat tentang perusahaan'],
      ['kota', 'Bandung', 'Kota kantor pusat'],
      ['wa_hr', '6281234567890', 'Nomor WA tim HR (format 62...)'],
      ['email_hr', 'karier@rupakarya.co.id', 'Email HR yang tampil di halaman'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#111111').setFontColor('#f2b705');
    cfg.setFrozenRows(1);
  }
  [[SH.low, KOL_LOW], [SH.pel, KOL_PEL]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#111111').setFontColor('#f2b705');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.low).getRange('A:E').setNumberFormat('@');
  ss.getSheetByName(SH.low).getRange('H:I').setNumberFormat('@');
  ss.getSheetByName(SH.low).getRange('K:K').setNumberFormat('@');
  ss.getSheetByName(SH.low).getRange('M:P').setNumberFormat('@');
  ss.getSheetByName(SH.pel).getRange('A:H').setNumberFormat('@');
  ss.getSheetByName(SH.pel).getRange('J:K').setNumberFormat('@');
  ss.getSheetByName(SH.pel).getRange('M:O').setNumberFormat('@');
  ss.getSheetByName(SH.pel).getRange('Q:Q').setNumberFormat('@');
  ss.getSheetByName(SH.pel).getRange('S:U').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan dan Lowongan, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = teks_(r[1]); });
  return cfg;
}

function teks_(v) {
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, TZ, 'HH:mm') : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

/** Pertanyaan screening: "Pertanyaan?|YA" dipisah ";". Jawaban wajib YA/TIDAK, kosong = bebas. */
function parsePertanyaan_(s) {
  return String(s || '').split(';').map(function (x) { return x.trim(); }).filter(String).slice(0, 5).map(function (x) {
    var p = x.split('|'); return { tanya: p[0].trim(), wajib: (p[1] || '').trim().toUpperCase() };
  });
}

function bacaLowongan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.low);
  if (!sh || sh.getLastRow() < 2) return [];
  var hari = hariIni_();
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_LOW.length).getValues().map(function (r, i) {
    var dl = teks_(r[8]), st = teks_(r[15]) === 'Buka' ? 'Buka' : 'Tutup';
    return {
      baris: i + 2, kode: teks_(r[0]).toUpperCase(), posisi: teks_(r[1]), divisi: teks_(r[2]), lokasi: teks_(r[3]), tipe: TIPE.indexOf(teks_(r[4])) >= 0 ? teks_(r[4]) : 'Full-time',
      gajiMin: Number(r[5]) || 0, gajiMax: Number(r[6]) || 0, tampilGaji: String(r[7]).toUpperCase() === 'YA', deadline: dl, kuota: Math.max(1, Number(r[9]) || 1),
      pendMin: PENDIDIKAN.indexOf(teks_(r[10])), pengMin: Math.max(0, Number(r[11]) || 0), deskripsi: teks_(r[12]),
      kualifikasi: teks_(r[13]).split(';').map(function (x) { return x.trim(); }).filter(String), pertanyaan: parsePertanyaan_(r[14]),
      statusSheet: st, buka: st === 'Buka' && (!dl || dl >= hari),
    };
  }).filter(function (l) { return l.kode && l.posisi; });
}

function bacaPelamar_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.pel);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_PEL.length).getValues().map(function (r, i) {
    var jw = []; try { jw = JSON.parse(r[13] || '[]'); } catch (e) {}
    return {
      baris: i + 2, id: teks_(r[0]), masuk: teks_(r[1]), low: teks_(r[2]), nama: teks_(r[3]), email: teks_(r[4]).toLowerCase(), hp: teks_(r[5]), kota: teks_(r[6]),
      pendidikan: teks_(r[7]), pengalaman: Number(r[8]) || 0, cv: teks_(r[9]), porto: teks_(r[10]), gaji: Number(r[11]) || 0, sumber: teks_(r[12]), jawaban: jw,
      motivasi: teks_(r[14]), skor: Number(r[15]) || 0, tahap: teks_(r[16]) || 'Masuk', rating: Number(r[17]) || 0, catatan: teks_(r[18]), jadwal: teks_(r[19]), riwayat: teks_(r[20]),
    };
  }).filter(function (p) { return p.id; });
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function sekarang_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function selisihHari_(a, b) { return Math.round((new Date(b.slice(0, 10) + 'T12:00:00+07:00') - new Date(a.slice(0, 10) + 'T12:00:00+07:00')) / 86400000); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, maks); }
function paragraf_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u0009\u000b-\u001f<>]/g, '').replace(/\n{3,}/g, '\n\n').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function urlAman_(u) { u = String(u || '').trim(); return /^https:\/\/[^\s"'<>]{4,300}$/.test(u) ? u : ''; }

/** Skor otomatis 0-100: lolos semua pertanyaan wajib, pendidikan, dan pengalaman. Hanya terlihat HR. */
function hitungSkor_(low, pend, peng, jawaban) {
  var gagal = low.pertanyaan.some(function (q, i) { return q.wajib && jawaban[i] !== q.wajib; });
  if (gagal) return 0;
  var s = 40, pi = PENDIDIKAN.indexOf(pend);
  if (low.pendMin < 0 || pi >= low.pendMin) s += 20 + Math.min(10, (pi - Math.max(0, low.pendMin)) * 5);
  if (peng >= low.pengMin) s += 20 + Math.min(10, Math.floor((peng - low.pengMin) * 2));
  return Math.min(100, s);
}

// ========================= Publik =========================

function lowonganPublik_(l, pel) {
  return {
    kode: l.kode, posisi: l.posisi, divisi: l.divisi, lokasi: l.lokasi, tipe: l.tipe, gaji: l.tampilGaji ? { min: l.gajiMin, max: l.gajiMax } : null,
    deadline: l.deadline, kuota: l.kuota, pendidikan: l.pendMin >= 0 ? PENDIDIKAN[l.pendMin] : 'Semua jenjang', pengalaman: l.pengMin, deskripsi: l.deskripsi,
    kualifikasi: l.kualifikasi, pertanyaan: l.pertanyaan.map(function (q) { return q.tanya; }), buka: l.buka,
    pelamar: pel.filter(function (p) { return p.low === l.kode; }).length,
  };
}

function getKarier() {
  var cfg = bacaPengaturan_(), pel = bacaPelamar_(), low = bacaLowongan_().filter(function (l) { return l.buka; });
  return {
    perusahaan: cfg.nama_perusahaan || 'Perusahaan', tagline: cfg.tagline || '', kota: cfg.kota || '', email: cfg.email_hr || '', wa: String(cfg.wa_hr || '').replace(/\D/g, ''),
    hariIni: hariIni_(), pendidikan: PENDIDIKAN, sumber: SUMBER,
    lowongan: low.map(function (l) { return lowonganPublik_(l, pel); }).sort(function (a, b) { return (a.deadline || '9') < (b.deadline || '9') ? -1 : 1; }),
    divisi: low.map(function (l) { return l.divisi; }).filter(function (d, i, a) { return d && a.indexOf(d) === i; }).sort(),
  };
}

function lamar(data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.'); // honeypot
  var low = bacaLowongan_().filter(function (l) { return l.kode === String(data.lowongan || '').toUpperCase(); })[0];
  if (!low) throw new Error('Lowongan tidak ditemukan.');
  if (!low.buka) throw new Error('Lowongan ' + low.posisi + ' sudah ditutup.');
  var nama = bersih_(data.nama, 60), email = bersih_(data.email, 80).toLowerCase(), hp = String(data.hp || '').replace(/\D/g, '').replace(/^0/, '62');
  var kota = bersih_(data.kota, 40), pend = String(data.pendidikan || ''), peng = Math.round(Number(data.pengalaman) * 2) / 2;
  var cv = urlAman_(data.cv), porto = String(data.porto || '').trim() ? urlAman_(data.porto) : '', gaji = Math.round(Number(data.gaji) || 0);
  var sumber = SUMBER.indexOf(data.sumber) >= 0 ? data.sumber : 'Lainnya', mot = paragraf_(data.motivasi, 1500);
  var jawaban = (Array.isArray(data.jawaban) ? data.jawaban : []).map(function (j) { return String(j || '').toUpperCase() === 'YA' ? 'YA' : String(j || '').toUpperCase() === 'TIDAK' ? 'TIDAK' : ''; });
  if (nama.length < 3) throw new Error('Isi nama lengkap.');
  if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/.test(email)) throw new Error('Alamat email tidak valid.');
  if (!/^62\d{8,13}$/.test(hp)) throw new Error('Nomor WhatsApp tidak valid.');
  if (kota.length < 3) throw new Error('Isi kota domisili.');
  if (PENDIDIKAN.indexOf(pend) < 0) throw new Error('Pilih pendidikan terakhir.');
  if (!(peng >= 0 && peng <= 45)) throw new Error('Pengalaman kerja 0 - 45 tahun.');
  if (!cv) throw new Error('Link CV wajib diawali https:// (Google Drive, Dropbox, atau LinkedIn).');
  if (String(data.porto || '').trim() && !porto) throw new Error('Link portofolio wajib diawali https://.');
  if (gaji < 0 || gaji > 1000000000) throw new Error('Ekspektasi gaji tidak valid.');
  if (low.pertanyaan.some(function (q, i) { return !jawaban[i]; })) throw new Error('Jawab semua pertanyaan singkat.');
  if (mot.length < 30) throw new Error('Ceritakan motivasimu minimal 30 karakter.');

  var cache = CacheService.getScriptCache(), kc = 'lamar_' + email, n = Number(cache.get(kc) || 0);
  if (n >= 4) throw new Error('Terlalu banyak lamaran dari email ini. Coba lagi besok.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var semua = bacaPelamar_();
    if (semua.some(function (p) { return p.low === low.kode && (p.email === email || p.hp === hp); })) throw new Error('Kamu sudah melamar posisi ' + low.posisi + '. Cek status lamaranmu.');
    var ada = {}, id; semua.forEach(function (p) { ada[p.id] = true; });
    do { id = 'LM-' + acakKode_(5); } while (ada[id]);
    var kini = sekarang_(), skor = hitungSkor_(low, pend, peng, jawaban);
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.pel);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_PEL.length).setNumberFormat('@').setValues([[
      id, kini, low.kode, nama, email, hp, kota, pend, String(peng), cv, porto, String(gaji), sumber, JSON.stringify(jawaban.slice(0, low.pertanyaan.length)), mot, String(skor), 'Masuk', '', '', '', 'Masuk@' + kini,
    ]]);
    SpreadsheetApp.flush();
    cache.put(kc, String(n + 1), 21600);
    return { id: id, posisi: low.posisi, nama: nama, email: email };
  } finally {
    lock.releaseLock();
  }
}

/** Cek status: kode lamaran + email. Skor, rating, dan catatan internal tidak pernah dikirim. */
function cekLamaran(id, email) {
  id = String(id || '').trim().toUpperCase(); email = String(email || '').trim().toLowerCase();
  var cache = CacheService.getScriptCache(), kc = 'cek_' + id.slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var p = bacaPelamar_().filter(function (x) { return x.id === id; })[0];
  if (!p || p.email !== email) { cache.put(kc, String(n + 1), 900); throw new Error('Kode lamaran atau email tidak cocok.'); }
  var l = bacaLowongan_().filter(function (x) { return x.kode === p.low; })[0] || { posisi: p.low };
  var log = p.riwayat.split('|').filter(String).map(function (s) { var a = s.split('@'); return { tahap: a[0], waktu: a[1] || '' }; });
  return {
    id: p.id, nama: p.nama, posisi: l.posisi, masuk: p.masuk, tahap: p.tahap, urutan: TAHAP.indexOf(p.tahap),
    jadwal: p.tahap === 'Interview' ? p.jadwal : '', riwayat: log.filter(function (x) { return x.tahap !== 'Ditolak'; }).map(function (x) { return { tahap: x.tahap, waktu: x.waktu.slice(0, 10) }; }),
  };
}

// ========================= Token admin =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}

function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

/** Password ikut ditandatangani: mengganti password di sheet langsung membatalkan sesi lama. */
function cek_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

// ========================= HR =========================

function kartu_(p) {
  return { id: p.id, masuk: p.masuk, low: p.low, nama: p.nama, kota: p.kota, pendidikan: p.pendidikan, pengalaman: p.pengalaman, gaji: p.gaji, skor: p.skor, tahap: p.tahap, rating: p.rating, jadwal: p.jadwal, hp: p.hp, email: p.email };
}

function getHR(token) {
  cek_(token);
  var cfg = bacaPengaturan_(), low = bacaLowongan_(), pel = bacaPelamar_(), hari = hariIni_();
  return {
    perusahaan: cfg.nama_perusahaan || 'Perusahaan', hariIni: hari, tahap: TAHAP,
    angka: {
      pelamar: pel.length, minggu: pel.filter(function (p) { return p.masuk.slice(0, 10) > tambahHari_(hari, -7); }).length,
      interview: pel.filter(function (p) { return p.tahap === 'Interview' && p.jadwal && p.jadwal.slice(0, 10) >= hari; }).length,
      diterima: pel.filter(function (p) { return p.tahap === 'Diterima'; }).length, buka: low.filter(function (l) { return l.buka; }).length,
    },
    lowongan: low.map(function (l) {
      var ps = pel.filter(function (p) { return p.low === l.kode; });
      return { kode: l.kode, posisi: l.posisi, divisi: l.divisi, tipe: l.tipe, deadline: l.deadline, kuota: l.kuota, buka: l.buka, statusSheet: l.statusSheet,
        n: ps.length, aktif: ps.filter(function (p) { return p.tahap !== 'Ditolak' && p.tahap !== 'Diterima'; }).length, diterima: ps.filter(function (p) { return p.tahap === 'Diterima'; }).length };
    }),
    pelamar: pel.sort(function (a, b) { return b.skor - a.skor || (a.masuk < b.masuk ? 1 : -1); }).map(kartu_),
    agenda: pel.filter(function (p) { return p.tahap === 'Interview' && p.jadwal && p.jadwal.slice(0, 10) >= hari; }).sort(function (a, b) { return a.jadwal < b.jadwal ? -1 : 1; }).map(kartu_),
  };
}

function getPelamar(token, id) {
  cek_(token);
  var p = bacaPelamar_().filter(function (x) { return x.id === id; })[0];
  if (!p) throw new Error('Pelamar tidak ditemukan.');
  var l = bacaLowongan_().filter(function (x) { return x.kode === p.low; })[0];
  var r = kartu_(p);
  r.cv = p.cv; r.porto = p.porto; r.sumber = p.sumber; r.motivasi = p.motivasi; r.catatan = p.catatan; r.riwayat = p.riwayat;
  r.posisi = l ? l.posisi : p.low;
  r.qa = l ? l.pertanyaan.map(function (q, i) { return { tanya: q.tanya, wajib: q.wajib, jawab: p.jawaban[i] || '-' }; }) : [];
  r.syarat = l ? { pendidikan: l.pendMin >= 0 ? PENDIDIKAN[l.pendMin] : '-', pengalaman: l.pengMin, gajiMax: l.gajiMax } : null;
  return r;
}

/**
 * Pindah tahap: maju satu langkah, atau Ditolak dari tahap aktif mana pun.
 * Saat jumlah Diterima mencapai kuota, lowongan otomatis ditutup.
 */
function setTahap(token, id, tahap) {
  cek_(token);
  if (TAHAP.indexOf(tahap) < 0 && tahap !== 'Ditolak') throw new Error('Tahap tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var semua = bacaPelamar_(), p = semua.filter(function (x) { return x.id === id; })[0];
    if (!p) throw new Error('Pelamar tidak ditemukan.');
    if (p.tahap === 'Diterima' || p.tahap === 'Ditolak') throw new Error('Lamaran ini sudah final (' + p.tahap + ').');
    var dari = TAHAP.indexOf(p.tahap), ke = TAHAP.indexOf(tahap);
    if (tahap !== 'Ditolak' && ke !== dari + 1) throw new Error('Pindahkan satu tahap demi satu tahap (' + p.tahap + ' ke ' + TAHAP[dari + 1] + ').');
    if (tahap === 'Penawaran' && !p.jadwal) throw new Error('Isi jadwal interview dulu sebelum lanjut ke penawaran.');
    var l = bacaLowongan_().filter(function (x) { return x.kode === p.low; })[0], tutup = false;
    if (tahap === 'Diterima' && l) {
      var terima = semua.filter(function (x) { return x.low === p.low && x.tahap === 'Diterima'; }).length;
      if (terima >= l.kuota) throw new Error('Kuota ' + l.posisi + ' (' + l.kuota + ' orang) sudah terpenuhi.');
      if (terima + 1 >= l.kuota && l.statusSheet === 'Buka') { SpreadsheetApp.getActive().getSheetByName(SH.low).getRange(l.baris, 16).setValue('Tutup'); tutup = true; }
    }
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.pel), kini = sekarang_();
    sh.getRange(p.baris, 17).setValue(tahap);
    sh.getRange(p.baris, 21).setValue(p.riwayat + '|' + tahap + '@' + kini);
    SpreadsheetApp.flush();
    return { id: id, tahap: tahap, lowonganDitutup: tutup };
  } finally {
    lock.releaseLock();
  }
}

function setNilai(token, id, rating, catatan) {
  cek_(token);
  var p = bacaPelamar_().filter(function (x) { return x.id === id; })[0];
  if (!p) throw new Error('Pelamar tidak ditemukan.');
  var r = Math.round(Number(rating) || 0);
  if (r < 0 || r > 5) throw new Error('Rating 0 - 5.');
  SpreadsheetApp.getActive().getSheetByName(SH.pel).getRange(p.baris, 18, 1, 2).setValues([[String(r || ''), paragraf_(catatan, 1000)]]);
  return { id: id, rating: r };
}

/** Jadwal interview: tidak boleh bentrok dengan interview lain di menit yang sama (rentang 45 menit). */
function setJadwal(token, id, jadwal, tempat) {
  cek_(token);
  jadwal = String(jadwal || '').trim();
  if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(jadwal)) throw new Error('Format jadwal: yyyy-mm-dd HH:mm.');
  if (jadwal.slice(0, 10) < hariIni_()) throw new Error('Tanggal interview sudah lewat.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var semua = bacaPelamar_(), p = semua.filter(function (x) { return x.id === id; })[0];
    if (!p) throw new Error('Pelamar tidak ditemukan.');
    if (p.tahap !== 'Interview') throw new Error('Jadwal hanya untuk pelamar di tahap Interview.');
    var mnt = function (j) { return new Date(j.slice(0, 16).replace(' ', 'T') + ':00+07:00').getTime() / 60000; }, m = mnt(jadwal);
    var tabrak = semua.filter(function (x) { return x.id !== id && x.tahap === 'Interview' && x.jadwal && Math.abs(mnt(x.jadwal) - m) < 45; })[0];
    if (tabrak) throw new Error('Bentrok dengan interview ' + tabrak.nama + ' pukul ' + tabrak.jadwal.slice(11, 16) + '.');
    var isi = jadwal + (bersih_(tempat, 120) ? ' | ' + bersih_(tempat, 120) : '');
    SpreadsheetApp.getActive().getSheetByName(SH.pel).getRange(p.baris, 20).setValue(isi);
    return { id: id, jadwal: isi };
  } finally {
    lock.releaseLock();
  }
}

function setStatusLowongan(token, kode, buka) {
  cek_(token);
  var l = bacaLowongan_().filter(function (x) { return x.kode === kode; })[0];
  if (!l) throw new Error('Lowongan tidak ditemukan.');
  if (buka && l.deadline && l.deadline < hariIni_()) throw new Error('Deadline sudah lewat. Ubah kolom Deadline di sheet dulu.');
  SpreadsheetApp.getActive().getSheetByName(SH.low).getRange(l.baris, 16).setValue(buka ? 'Buka' : 'Tutup');
  return { kode: kode, buka: !!buka };
}

function getLaporan(token, kode) {
  cek_(token);
  var pel = bacaPelamar_().filter(function (p) { return !kode || p.low === kode; });
  var capai = function (t) { var i = TAHAP.indexOf(t); return pel.filter(function (p) { return p.riwayat.split('|').some(function (s) { return TAHAP.indexOf(s.split('@')[0]) >= i; }); }).length; };
  var funnel = TAHAP.map(function (t) { return { tahap: t, n: capai(t) }; });
  var sumber = SUMBER.map(function (s) {
    var ps = pel.filter(function (p) { return p.sumber === s; });
    return { sumber: s, n: ps.length, lanjut: ps.filter(function (p) { return TAHAP.indexOf(p.tahap) >= 2 || /Interview@/.test(p.riwayat); }).length };
  }).filter(function (s) { return s.n; }).sort(function (a, b) { return b.n - a.n; });
  var hire = pel.filter(function (p) { return p.tahap === 'Diterima'; }).map(function (p) { var m = p.riwayat.match(/Diterima@([\d-]{10})/); return m ? selisihHari_(p.masuk, m[1]) : 0; });
  var mingguan = [], hari = hariIni_();
  for (var w = 7; w >= 0; w--) {
    var a = tambahHari_(hari, -w * 7 - 6), b = tambahHari_(hari, -w * 7);
    mingguan.push({ dari: a, n: pel.filter(function (p) { var t = p.masuk.slice(0, 10); return t >= a && t <= b; }).length });
  }
  return {
    funnel: funnel, sumber: sumber, mingguan: mingguan, ditolak: pel.filter(function (p) { return p.tahap === 'Ditolak'; }).length,
    timeToHire: hire.length ? Math.round(hire.reduce(function (s, x) { return s + x; }, 0) / hire.length) : 0,
    rataSkor: pel.length ? Math.round(pel.reduce(function (s, p) { return s + p.skor; }, 0) / pel.length) : 0,
    pendidikan: PENDIDIKAN.map(function (d) { return { pendidikan: d, n: pel.filter(function (p) { return p.pendidikan === d; }).length }; }),
  };
}

function eksporPelamar(token, kode) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var out = [['ID', 'Masuk', 'Lowongan', 'Nama', 'Email', 'No HP', 'Kota', 'Pendidikan', 'Pengalaman', 'Ekspektasi Gaji', 'Sumber', 'Skor', 'Rating', 'Tahap', 'Jadwal', 'Link CV', 'Catatan'].map(sel).join(';')];
  bacaPelamar_().filter(function (p) { return !kode || p.low === kode; }).forEach(function (p) {
    out.push([p.id, p.masuk, p.low, p.nama, p.email, p.hp, p.kota, p.pendidikan, p.pengalaman, p.gaji, p.sumber, p.skor, p.rating || '', p.tahap, p.jadwal, p.cv, p.catatan].map(sel).join(';'));
  });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), shL = ss.getSheetByName(SH.low), shP = ss.getSheetByName(SH.pel), hari = hariIni_(), s = 9;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  if (shL.getLastRow() < 2) {
    shL.getRange(2, 1, 6, KOL_LOW.length).setValues([
      ['FE01', 'Frontend Developer', 'Engineering', 'Bandung (hybrid)', 'Full-time', 9000000, 14000000, 'YA', tambahHari_(hari, 21), 2, 'S1/D4', 2,
        'Membangun antarmuka aplikasi kasir dan toko online yang dipakai ribuan UMKM. Bekerja dekat dengan desainer produk dan tim backend.',
        'Menguasai JavaScript modern dan salah satu framework (React / Vue);Paham CSS responsif dan aksesibilitas;Terbiasa Git dan code review;Nilai plus: pengalaman dengan TypeScript',
        'Bersedia kerja hybrid 3 hari di kantor Bandung?|YA;Punya portofolio proyek web yang bisa dilihat?|YA', 'Buka'],
      ['BE01', 'Backend Engineer (Golang)', 'Engineering', 'Remote Indonesia', 'Full-time', 12000000, 20000000, 'TIDAK', tambahHari_(hari, 30), 1, 'S1/D4', 3,
        'Merancang API dan layanan pembayaran yang andal untuk transaksi harian UMKM.',
        'Pengalaman produksi dengan Go atau Java;Paham PostgreSQL dan desain skema;Mengerti antrean pesan (Kafka / RabbitMQ)',
        'Pernah menangani sistem dengan lebih dari 1 juta request per hari?|;Bersedia on-call bergiliran?|YA', 'Buka'],
      ['UX01', 'UI/UX Designer', 'Produk', 'Bandung', 'Full-time', 8000000, 12000000, 'YA', tambahHari_(hari, 10), 1, 'D3', 2,
        'Merancang alur aplikasi yang mudah dipakai pemilik warung hingga toko retail.',
        'Mahir Figma dan prototyping;Pernah melakukan riset pengguna;Memahami design system',
        'Portofolio bisa diakses publik?|YA', 'Buka'],
      ['CS01', 'Customer Success Officer', 'Operasional', 'Bandung', 'Kontrak', 5000000, 6500000, 'YA', tambahHari_(hari, 7), 3, 'SMA/SMK', 1,
        'Mendampingi merchant baru agar lancar memakai aplikasi, lewat WhatsApp, telepon, dan kunjungan.',
        'Komunikatif dan sabar;Terbiasa memakai spreadsheet;Bersedia kunjungan ke merchant di Bandung Raya',
        'Punya kendaraan sendiri?|YA;Bersedia kerja shift akhir pekan?|', 'Buka'],
      ['MK01', 'Magang Content Marketing', 'Marketing', 'Bandung', 'Magang', 2000000, 2500000, 'YA', tambahHari_(hari, 14), 2, 'SMA/SMK', 0,
        'Membuat konten Instagram, TikTok, dan blog tentang tips usaha untuk UMKM.',
        'Mahasiswa tingkat akhir atau fresh graduate;Suka menulis dan membuat video pendek;Paham tren media sosial',
        'Bisa magang minimal 6 bulan?|YA', 'Buka'],
      ['FN01', 'Staf Akuntansi', 'Keuangan', 'Bandung', 'Full-time', 6000000, 8000000, 'TIDAK', tambahHari_(hari, -5), 1, 'S1/D4', 1,
        'Mengelola pencatatan keuangan dan pelaporan pajak bulanan.', 'Lulusan Akuntansi;Paham PSAK dan e-Faktur', '', 'Tutup'],
    ]);
  }
  var nama = ['Rizky Ananda', 'Putri Maharani', 'Bagas Wicaksono', 'Nabila Zahra', 'Fikri Hidayat', 'Annisa Rahma', 'Dimas Aryo', 'Salsabila Putri', 'Ilham Saputra', 'Kezia Natalia',
    'Arief Rahman', 'Tiara Kusuma', 'Yudha Pratama', 'Melati Ayu', 'Rendy Kurniawan', 'Sekar Arum', 'Gilang Ramadhan', 'Laras Wening', 'Hafiz Maulana', 'Vania Oktaviani',
    'Kevin Santoso', 'Dinda Amelia', 'Rangga Adi', 'Fitri Handayani', 'Akbar Fauzan', 'Clara Wijaya', 'Hendra Setiadi', 'Nadia Safitri', 'Bayu Nugroho', 'Intan Puspita',
    'Reza Firmansyah', 'Ayu Lestari', 'Galih Prakoso', 'Siti Aisyah', 'Teddy Gunawan', 'Wulan Septiani', 'Fajar Sidik', 'Rania Azzahra', 'Doni Setiawan', 'Mega Pertiwi'];
  var kota = ['Bandung', 'Cimahi', 'Jakarta Selatan', 'Bekasi', 'Yogyakarta', 'Surabaya', 'Bogor', 'Sumedang', 'Garut', 'Semarang'];
  var low = bacaLowongan_(), rows = [], target = { FE01: 14, BE01: 7, UX01: 6, CS01: 10, MK01: 9, FN01: 5 };
  var urut = 0, mot = ['Saya tertarik dengan misi membantu UMKM naik kelas lewat teknologi. Di tempat kerja sebelumnya saya terbiasa bekerja dengan tim lintas fungsi dan target mingguan.',
    'Produk Rupa Karya sudah saya pakai di toko keluarga, jadi saya paham kebutuhan penggunanya. Saya ingin ikut membuatnya lebih mudah dipakai.',
    'Saya sedang mencari lingkungan yang memberi ruang belajar dan tanggung jawab nyata. Lowongan ini sesuai dengan pengalaman dan minat saya.'];
  low.forEach(function (l) {
    for (var k = 0; k < target[l.kode]; k++) {
      var nm = nama[urut++ % nama.length], email = nm.toLowerCase().replace(/[^a-z]+/g, '.') + (k % 3 ? '@gmail.com' : '@yahoo.co.id');
      var pend = PENDIDIKAN[Math.min(4, Math.max(0, Math.max(0, l.pendMin) + [0, 0, 0, 0, 1, 1, -1, 2][rnd(8)]))], peng = Math.max(0, l.pengMin + [0, 0, 1, 1, 2, 3, -1][rnd(7)]);
      var jw = l.pertanyaan.map(function (q) { return q.wajib ? (rnd(8) === 0 ? 'TIDAK' : q.wajib) : (rnd(2) ? 'YA' : 'TIDAK'); });
      var skor = hitungSkor_(l, pend, peng, jw), umur = 1 + rnd(l.buka ? 48 : 60), masuk = tambahHari_(hari, -umur) + ' ' + ('0' + (8 + rnd(12))).slice(-2) + ':' + ('0' + rnd(60)).slice(-2);
      // Tahap akhir: makin lama lamaran masuk, makin jauh prosesnya
      var maju = skor === 0 ? 0 : Math.min(4, Math.max(0, Math.floor(umur / 10) + [-1, 0, 0, 0, 1][rnd(5)]));
      var sudahTerima = rows.filter(function (r) { return r[2] === l.kode && r[16] === 'Diterima'; }).length;
      if (maju === 4 && sudahTerima >= (l.buka ? l.kuota - 1 : l.kuota)) maju = 3;
      var riw = ['Masuk@' + masuk], tahap = 'Masuk', jadwal = '', langkah = Math.max(1, Math.min(6, Math.floor(umur / 6)));
      for (var t = 1; t <= maju; t++) { riw.push(TAHAP[t] + '@' + tambahHari_(masuk.slice(0, 10), Math.min(umur - 1, t * langkah)) + ' 10:00'); tahap = TAHAP[t]; }
      if (skor === 0 || (maju >= 1 && maju < 4 && rnd(4) === 0) || (!l.buka && maju < 4)) { tahap = 'Ditolak'; riw.push('Ditolak@' + tambahHari_(masuk.slice(0, 10), Math.min(umur - 1, maju * langkah + 1)) + ' 09:00'); }
      if (tahap === 'Interview') { jadwal = tambahHari_(hari, 1 + (urut % 5)) + ' ' + ['09:00', '10:30', '13:00', '14:30', '16:00'][Math.floor(urut / 5) % 5] + ' | ' + (urut % 2 ? 'Google Meet' : 'Kantor Bandung, Lt. 3'); }
      if (TAHAP.indexOf(tahap) >= 3 || (tahap === 'Ditolak' && maju >= 2)) jadwal = tambahHari_(masuk.slice(0, 10), 2 * langkah + 1) + ' 10:00 | Kantor Bandung, Lt. 3';
      rows.push(['LM-' + acakKode_(5), masuk, l.kode, nm, email, '62812' + (7000000 + urut * 13711), kota[rnd(kota.length)], pend, String(peng),
        'https://drive.google.com/file/d/' + acakKode_(12) + '/view', l.kode === 'UX01' || l.kode === 'FE01' ? 'https://www.behance.net/' + nm.split(' ')[0].toLowerCase() : '',
        String(Math.round((l.gajiMin + rnd(Math.max(1, l.gajiMax - l.gajiMin) / 500000 + 2) * 500000) / 100000) * 100000), SUMBER[[0, 1, 1, 2, 3, 4, 4, 5][rnd(8)]], JSON.stringify(jw), mot[rnd(3)],
        String(skor), tahap, maju >= 2 ? String(2 + rnd(4)) : '', maju >= 2 ? ['Komunikasi baik, portofolio relevan.', 'Teknis kuat, perlu cek ekspektasi gaji.', 'Antusias, cocok dengan budaya tim.'][rnd(3)] : '', jadwal, riw.join('|')]);
    }
  });
  shP.getRange(shP.getLastRow() + 1, 1, rows.length, KOL_PEL.length).setNumberFormat('@').setValues(rows);
  SpreadsheetApp.flush();
  return low.length + ' lowongan dan ' + rows.length + ' pelamar contoh dibuat.';
}
