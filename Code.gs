/**
 * Sistem Kehadiran & Penerimaan Bantuan - backend Google Apps Script.
 * File ini: pengaturan, setup, router API, login.
 */
// Tempel link Google Spreadsheet di antara tanda kutip.
// Boleh dikosongkan jika script dibuat dari menu Ekstensi > Apps Script di Spreadsheet.
const LINK_SPREADSHEET = 'https://docs.google.com/spreadsheets/d/1k0Nw4fZ33DBQyUyP-2Gm0xytNX1v6-KvNvoCXIHWq3g/edit?gid=0#gid=0';

const SHEET = { UND: 'Undangan', USR: 'Pengguna', SET: 'Pengaturan', LOG: 'Log' };

const COL_UND = ['kode', 'nik', 'nama', 'desa', 'kecamatan', 'kategori', 'tamu_khusus',
  'checkin_at', 'checkin_oleh', 'checkin_foto', 'checkin_lat', 'checkin_lng',
  'bantuan_at', 'bantuan_oleh', 'bantuan_foto', 'bantuan_lat', 'bantuan_lng', 'bantuan_metode'];
const COL_USR = ['email', 'nama', 'role', 'kecamatan', 'password_baru', 'salt', 'hash', 'aktif'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('BAKSOS DINKESPPKB')
    .addItem('1. Setup awal', 'setup')
    .addItem('2. Proses pengguna / reset password', 'prosesPengguna')
    .addItem('3. Buat kode undangan yang kosong', 'buatKodeKosong')
    .addItem('4. Tambah kolom manfaat', 'setupManfaat')
    .addToUi();
}

/** Jalankan SEKALI dari editor Apps Script. Aman dijalankan ulang. */
function setup() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone('Asia/Jakarta');
  const und = sheetBaru_(ss, SHEET.UND, COL_UND);
  // kode & NIK wajib teks, agar 16 digit NIK tidak dibulatkan
  und.getRange('A:B').setNumberFormat('@');
  const usr = sheetBaru_(ss, SHEET.USR, COL_USR);
  const set = sheetBaru_(ss, SHEET.SET, ['kunci', 'nilai']);
  sheetBaru_(ss, SHEET.LOG, ['waktu', 'email', 'aksi', 'kode', 'keterangan']);

  if (set.getLastRow() < 2) {
    set.getRange(2, 1, 4, 2).setValues([
      ['nama_aplikasi', 'BAKSOS DINKESPPKB'],
      ['instansi', 'Pemerintah Kabupaten Jember'],
      ['logo_url', ''],
      ['nama_acara', 'Acara Aktif']
    ]);
  }

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  if (!props.getProperty('FOLDER_ID')) {
    props.setProperty('FOLDER_ID', DriveApp.createFolder('Foto Bukti BAKSOS DINKESPPKB').getId());
  }

  if (usr.getLastRow() < 2) {
    const sandi = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    usr.appendRow(['admin@baksos.local', 'Administrator', 'admin', '', sandi, '', '', 'YA']);
    prosesPengguna();
    Logger.log('AKUN ADMIN: admin@baksos.local  PASSWORD: ' + sandi);
  }
}

function sheetBaru_(ss, nama, kolom) {
  const sh = ss.getSheetByName(nama) || ss.insertSheet(nama);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, kolom.length).setValues([kolom]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Isi kolom password_baru di sheet Pengguna, lalu jalankan ini. */
function prosesPengguna() {
  const sh = sheet_(SHEET.USR);
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const rng = sh.getRange(2, 1, n, COL_USR.length);
  const data = rng.getValues();
  data.forEach(function (r) {
    const sandi = String(r[4]);
    if (!sandi) return;
    r[5] = Utilities.getUuid();
    r[6] = hashSandi_(sandi, r[5]);
    r[4] = '';
  });
  rng.setValues(data);
}

function buatKodeKosong() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_(SHEET.UND);
    const n = sh.getLastRow() - 1;
    if (n < 1) return;
    const data = sh.getRange(2, 1, n, 3).getValues();
    const ada = {};
    data.forEach(function (r) { if (r[0]) ada[r[0]] = true; });
    const kode = data.map(function (r) {
      if (r[0] || !(r[1] || r[2])) return [r[0]];
      let k;
      do { k = kodeAcak_(); } while (ada[k]);
      ada[k] = true;
      return [k];
    });
    sh.getRange(2, 1, n, 1).setNumberFormat('@').setValues(kode);
  } finally {
    lock.releaseLock();
  }
}

function kodeAcak_() {
  return 'BK-' + Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase();
}

/* ---------- Router API ---------- */

function doGet() {
  return HtmlService.createHtmlOutput(
    '<p style="font-family:sans-serif;text-align:center;margin-top:60px">' +
    '<a href="https://dpppakbperencanaan-crypto.github.io/Symbos.dinkesppkb/" target="_top">' +
    'Buka Aplikasi BAKSOS DINKESPPKB</a></p>'
  ).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    out = { ok: true, data: route_(req) };
  } catch (err) {
    console.error(err && err.stack || err);
    out = { ok: false, error: err.pesan || ('Server: ' + err.message), kodeError: err.kodeError || '' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function route_(req) {
  const publik = { info: apiInfo, login: apiLogin, cekUndangan: apiCekUndangan };
  const privat = {
    stats: apiStats, daftar: apiDaftar, lookup: apiLookup, checkin: apiCheckin,
    bantuan: apiBantuan, kandidat: apiKandidat, foto: apiFoto, tamuKhusus: apiTamuKhusus,
    impor: apiImpor, ekspor: apiEkspor,
    manfaatCek: apiManfaatCek, manfaatSimpan: apiManfaatSimpan, manfaatStats: apiManfaatStats,
    daftarFilter: apiDaftarFilter, cariKtp: apiCariKtp, bacaKtp: apiBacaKtp,
    jenisDaftar: apiJenisDaftar, jenisSimpan: apiJenisSimpan, manfaatWarga: apiManfaatWarga,
    laporanInfo: apiLaporanInfo, laporanAtur: apiLaporanAtur, laporanTertunda: apiLaporanTertunda, laporanTulis: apiLaporanTulis, laporanData: apiLaporanData,
    gelombangDaftar: apiGelombangDaftar, gelombangSimpan: apiGelombangSimpan, gelombangBagi: apiGelombangBagi, gelombangPeserta: apiGelombangPeserta
  };
  if (publik.hasOwnProperty(req.action)) return publik[req.action](req);
  if (privat.hasOwnProperty(req.action)) return privat[req.action](req, userDariToken_(req.token));
  throw galat_('Aksi tidak dikenal.');
}

function galat_(pesan, kodeError) {
  const e = new Error(pesan);
  e.pesan = pesan;
  e.kodeError = kodeError;
  return e;
}

/* ---------- Login ---------- */

let SECRET_; // dibaca sekali per eksekusi
function hmac_(teks) {
  const secret = SECRET_ || (SECRET_ = PropertiesService.getScriptProperties().getProperty('SECRET'));
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(teks, secret, Utilities.Charset.UTF_8));
}

function hashSandi_(sandi, salt) {
  let h = salt + '|' + sandi;
  for (let i = 0; i < 100; i++) h = hmac_(h + salt);
  return h;
}

function cariUser_(email) {
  const rows = sheet_(SHEET.USR).getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === email) {
      const u = {};
      COL_USR.forEach(function (k, j) { u[k] = String(rows[i][j]).trim(); });
      u.email = email;
      u.role = u.role.toLowerCase() === 'admin' ? 'admin' : 'petugas';
      return u.aktif.toUpperCase() === 'YA' ? u : null;
    }
  }
  return null;
}

function apiLogin(req) {
  const email = String(req.email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  const kunci = 'gagal:' + email.slice(0, 100);
  const gagal = Number(cache.get(kunci) || 0);
  if (gagal >= 5) throw galat_('Terlalu banyak percobaan. Coba lagi 1 menit lagi.');

  const u = cariUser_(email);
  if (!u || !u.hash || hashSandi_(String(req.password || ''), u.salt) !== u.hash) {
    cache.put(kunci, String(gagal + 1), 900);
    throw galat_('Email atau password salah.');
  }
  cache.remove(kunci);
  const jam = req.ingat ? 24 * 14 : 12;
  const isi = Utilities.base64EncodeWebSafe(JSON.stringify({ e: email, x: Date.now() + jam * 3600000 }),
    Utilities.Charset.UTF_8);
  log_(email, 'login', '', '');
  return { token: isi + '.' + hmac_(isi + u.hash), user: profil_(u) };
}

function profil_(u) {
  return { email: u.email, nama: u.nama, role: u.role, kecamatan: u.kecamatan };
}

function userDariToken_(token) {
  const bagian = String(token || '').split('.');
  try {
    const isi = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(bagian[0])).getDataAsString());
    const u = cariUser_(isi.e);
    // hash ikut ditandatangani: ganti password otomatis membatalkan token lama
    if (u && isi.x > Date.now() && hmac_(bagian[0] + u.hash) === bagian[1]) {
      // petugas tanpa kecamatan tidak boleh melihat semua data
      if (u.role !== 'admin' && !u.kecamatan) throw galat_('Kecamatan petugas belum diisi admin.');
      return u;
    }
  } catch (e) {
    if (e.pesan) throw e;
  }
  throw galat_('Sesi berakhir. Silakan masuk lagi.', 'SESI');
}

/* ---------- Util ---------- */

let SS_;
function ss_() {
  if (SS_) return SS_;
  const link = LINK_SPREADSHEET.trim();
  const id = (/\/d\/([\w-]+)/.exec(link) || [])[1] || link;
  SS_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!SS_) throw new Error('Spreadsheet belum terhubung. Isi LINK_SPREADSHEET di bagian atas Kode.gs.');
  return SS_;
}

function sheet_(nama) {
  return ss_().getSheetByName(nama);
}

/** Cegah teks masukan pengguna dibaca sebagai rumus spreadsheet. */
function aman_(v) {
  const s = String(v == null ? '' : v).trim().slice(0, 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function log_(email, aksi, kode, ket) {
  sheet_(SHEET.LOG).appendRow([new Date(), email, aksi, kode, ket]);
}
function cekSistem() {
  ['Undangan', 'Pengguna', 'Pengaturan', 'Log'].forEach(function (n) {
    console.log(n + ': ' + (sheet_(n) ? 'ADA' : 'TIDAK ADA'));
  });
  console.log(apiInfo());
  console.log(apiStats({ segarkan: true }, { role: 'admin' }));
}
