/**
 * Jenis bantuan dan penerima manfaat. Daftarnya diatur admin lewat menu "Jenis Bantuan".
 * Penerima: kolom kategori menyebut nama jenis atau salah satu kata kunci, atau kolom <id>_hak diisi YA.
 * Isi TIDAK pada kolom hak untuk mengecualikan seseorang.
 */
const SHEET_JENIS = 'JenisBantuan';
const COL_JENIS = ['id', 'nama', 'kata_kunci', 'tipe', 'aktif'];
const JENIS_AWAL = [
  ['bantuan', 'Bantuan', '', 'serah', 'YA'],
  ['kacamata', 'Kacamata', 'kacamata, kaca mata', 'serah', 'YA'],
  ['khitan', 'Khitan Gratis', 'khitan, khitanan, sunat, sunatan', 'layanan', 'YA']
];
const KOLOM_MANFAAT = ['hak', 'at', 'oleh', 'foto', 'lat', 'lng'];

function daftarJenis_() {
  const sh = sheet_(SHEET_JENIS);
  const rows = sh && sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, COL_JENIS.length).getValues() : JENIS_AWAL;
  return rows.filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), nama: String(r[1]), kata: String(r[2]), tipe: String(r[3]), aktif: ya_(r[4]) };
  });
}

function cariJenis_(id) {
  return daftarJenis_().filter(function (j) { return j.id === id; })[0];
}

/** Semua jenis selain bantuan utama (yang punya kolom sendiri di sheet Undangan). */
function idManfaat_() {
  return daftarJenis_().map(function (j) { return j.id; }).filter(function (id) { return id !== 'bantuan'; });
}

/** Tambahkan kolom yang belum ada. Panggil hanya saat memegang lock. */
function pastikanKolom_(ids) {
  const sh = sheet_(SHEET.UND);
  const judul = judulUnd_(sh);
  const baru = [];
  ids.forEach(function (j) {
    KOLOM_MANFAAT.forEach(function (k) {
      if (judul.indexOf(j + '_' + k) < 0) baru.push(j + '_' + k);
    });
  });
  if (!baru.length) return;
  const awal = sh.getLastColumn() + 1;
  const kurang = awal + baru.length - 1 - sh.getMaxColumns();
  if (kurang > 0) sh.insertColumnsAfter(sh.getMaxColumns(), kurang);
  sh.getRange(1, awal, 1, baru.length).setValues([baru]).setFontWeight('bold');
}

/** Jalankan SEKALI dari editor. Aman dijalankan ulang; data lama tidak diubah. */
function setupManfaat() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    pastikanKolom_(idManfaat_());
  } finally {
    lock.releaseLock();
  }
}

function apiJenisDaftar() {
  return daftarJenis_();
}

/** Admin: tambah jenis baru (tanpa id) atau ubah yang sudah ada. */
function apiJenisSimpan(req, user) {
  wajibAdmin_(user);
  const nama = aman_(req.nama).slice(0, 40);
  if (!nama) throw galat_('Nama jenis wajib diisi.');
  const kata = aman_(req.kata);
  const tipe = req.tipe === 'layanan' ? 'layanan' : 'serah';
  const aktif = req.aktif ? 'YA' : 'TIDAK';

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw galat_('Server sibuk. Coba sekali lagi.');
  try {
    const rows = daftarJenis_().map(function (j) { return [j.id, j.nama, j.kata, j.tipe, j.aktif ? 'YA' : 'TIDAK']; });
    const sama = rows.filter(function (r) { return r[1].toLowerCase() === nama.toLowerCase() && r[0] !== req.id; });
    if (sama.length) throw galat_('Nama jenis sudah dipakai.');
    let baris;
    if (req.id) {
      baris = rows.filter(function (r) { return r[0] === req.id; })[0];
      if (!baris) throw galat_('Jenis manfaat tidak dikenal.');
    } else {
      const slug = nama.toLowerCase().replace(/[^a-z0-9]+/g, '').slice(0, 20) || 'jenis';
      let id = 'm_' + slug, i = 2;
      const ada = function (r) { return r[0] === id; };
      while (rows.some(ada)) id = 'm_' + slug + i++;
      baris = [id, '', '', '', ''];
      rows.push(baris);
    }
    baris[1] = nama;
    baris[4] = aktif;
    if (baris[0] !== 'bantuan') { baris[2] = kata; baris[3] = tipe; }

    pastikanKolom_(rows.map(function (r) { return r[0]; }).filter(function (id) { return id !== 'bantuan'; }));
    const sh = sheetBaru_(ss_(), SHEET_JENIS, COL_JENIS);
    sh.getRange(2, 1, rows.length, COL_JENIS.length).setValues(rows);
    SpreadsheetApp.flush();
    log_(user.email, 'jenis', baris[0], nama + ' (' + aktif + ')');
    return daftarJenis_();
  } finally {
    lock.releaseLock();
  }
}

/** Jenis yang berlaku untuk satu warga, untuk tombol lanjutan setelah check-in. */
function apiManfaatWarga(req, user) {
  const d = apiLookup({ q: req.kode }, user);
  const sh = sheet_(SHEET.UND);
  const judul = judulUnd_(sh);
  const k = {};
  judul.forEach(function (n, i) { k[n] = i; });
  const r = sh.getRange(cariBaris_(sh, d.kode), 1, 1, sh.getLastColumn()).getValues()[0];
  return daftarJenis_().filter(function (j) { return j.aktif; }).map(function (j) {
    if (j.id === 'bantuan') return { id: j.id, berhak: true, selesai: !!d.bantuanAt };
    const ada = k[j.id + '_hak'] !== undefined;
    return { id: j.id, berhak: ada && berhak_(r, k, j.id), selesai: ada && !!r[k[j.id + '_at']] };
  });
}

function judulUnd_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
}

/** Nomor kolom (mulai 0) berdasarkan judul. */
function kolomUnd_(sh) {
  const k = {};
  judulUnd_(sh).forEach(function (n, i) { k[n] = i; });
  const kurang = idManfaat_().some(function (j) { return k[j + '_hak'] === undefined; });
  if (kurang) throw galat_('Kolom manfaat belum ada. Admin perlu menjalankan setupManfaat.');
  return k;
}

function jenisSah_(jenis) {
  const j = cariJenis_(jenis);
  if (!j || j.id === 'bantuan') throw galat_('Jenis manfaat tidak dikenal.');
  if (!j.aktif) throw galat_(j.nama + ' sedang dinonaktifkan admin.');
  return j.id;
}

function ya_(v) {
  return String(v).trim().toUpperCase() === 'YA';
}

function berhak_(r, k, jenis, info) {
  const hak = String(r[k[jenis + '_hak']]).trim().toUpperCase();
  if (hak === 'YA' || hak === 'TIDAK') return hak === 'YA';
  const j = info || cariJenis_(jenis);
  // nama jenis ikut menjadi kata kunci, jadi kategori yang sama persis otomatis cocok
  const kata = [j.nama].concat(j.kata.split(',')).map(function (s) {
    return s.trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }).filter(String);
  return kata.length > 0 && new RegExp('\\b(' + kata.join('|') + ')\\b', 'i').test(String(r[k.kategori]));
}

function cariBaris_(sh, kode) {
  const n = sh.getLastRow() - 1;
  const data = n > 0 ? sh.getRange(2, 1, n, 1).getValues() : [];
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(kode)) return i + 2;
  }
  throw galat_('Data warga tidak ditemukan.');
}

/** Cari warga (NIK/kode) beserta status kacamata/khitan. */
function apiManfaatCek(req, user) {
  const jenis = jenisSah_(req.jenis);
  const d = apiLookup(req, user); // pencarian dan batas wilayah sama dengan menu lain
  const sh = sheet_(SHEET.UND);
  const k = kolomUnd_(sh);
  const r = sh.getRange(cariBaris_(sh, d.kode), 1, 1, sh.getLastColumn()).getValues()[0];
  d.berhak = berhak_(r, k, jenis);
  const at = r[k[jenis + '_at']];
  if (at && isNaN(new Date(at).getTime())) {
    // jangan dianggap belum menerima, agar tidak diserahkan dua kali
    throw galat_('Sheet Undangan baris ' + cariBaris_(sh, d.kode) + ', kolom ' + jenis + '_at berisi "' + at + '", bukan tanggal. Minta admin memperbaikinya.');
  }
  d.diterimaAt = at ? new Date(at).toISOString() : '';
  return d;
}

function apiManfaatSimpan(req, user) {
  const jenis = jenisSah_(req.jenis);
  const foto = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(req.foto || ''));
  if (!foto || foto[1].length > 1500000) throw galat_('Foto bukti tidak valid. Ambil ulang.');
  const lat = Number(req.lat), lng = Number(req.lng);
  if (!isFinite(lat) || !isFinite(lng) || req.lat == null || req.lng == null) throw galat_('Lokasi GPS belum ada.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw galat_('Server sibuk. Coba sekali lagi.');
  try {
    const d = apiManfaatCek({ q: req.kode, jenis: jenis }, user);
    if (!d.berhak) throw galat_('Warga ini tidak terdaftar sebagai penerima ' + cariJenis_(jenis).nama + '.');
    if (d.diterimaAt) throw galat_(cariJenis_(jenis).nama + ' sudah tercatat diterima.');
    if (!d.checkinAt) throw galat_('Warga belum check-in.');

    const sh = sheet_(SHEET.UND);
    const k = kolomUnd_(sh);
    const baris = cariBaris_(sh, d.kode);
    const file = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'))
      .createFile(Utilities.newBlob(Utilities.base64Decode(foto[1]), 'image/jpeg', jenis + '-' + d.kode + '.jpg'));
    const sekarang = new Date();
    const isi = { at: sekarang, oleh: user.email, foto: file.getUrl(), lat: lat, lng: lng };
    Object.keys(isi).forEach(function (n) {
      sh.getRange(baris, k[jenis + '_' + n] + 1).setValue(isi[n]);
    });
    SpreadsheetApp.flush();
    log_(user.email, jenis, d.kode, '');
    d.diterimaAt = sekarang.toISOString();
    d.terimaAt = d.terimaAt || d.diterimaAt;
    return d;
  } finally {
    lock.releaseLock();
  }
}

/** Jumlah penerima berhak dan yang sudah menerima, sesuai wilayah petugas. */
function apiManfaatStats(req, user) {
  const jenis = jenisSah_(req.jenis);
  const sh = sheet_(SHEET.UND);
  const k = kolomUnd_(sh);
  const wil = String(user.kecamatan || '').trim().toUpperCase();
  const semua = semuaWilayah_(user);
  let berhak = 0, terima = 0;
  const info = cariJenis_(jenis);
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    if (!semua && String(r[k.kecamatan]).trim().toUpperCase() !== wil) return;
    if (!berhak_(r, k, jenis, info)) return;
    berhak++;
    if (r[k[jenis + '_at']]) terima++;
  });
  return { berhak: berhak, terima: terima, sisa: berhak - terima };
}

/** Daftar Data Undangan dengan filter kecamatan, kategori, status, dan kata kunci. */
function apiDaftarFilter(req, user) {
  const rapi = function (v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); };
  const kunci = function (v) { return rapi(v).toLowerCase(); };
  const unik = function (daftar) {
    const ada = {};
    daftar.forEach(function (v) { if (rapi(v) && !ada[kunci(v)]) ada[kunci(v)] = rapi(v); });
    return Object.keys(ada).sort().map(function (k) { return ada[k]; });
  };

  const milik = semuaUndangan_().filter(function (o) { return (o.nik || o.nama) && dalamWilayah_(o, user, ''); }).map(ringkas_);
  const diKecamatan = milik.filter(function (o) { return !req.kecamatan || kunci(o.kecamatan) === kunci(req.kecamatan); });
  const q = kunci(req.q);
  const cocok = diKecamatan.filter(function (o) {
    if (req.kategori && kunci(o.kategori) !== kunci(req.kategori)) return false;
    if (req.status === 'hadir' && !o.checkinAt) return false;
    if (req.status === 'belum' && o.checkinAt) return false;
    if (req.status === 'terima' && !o.terimaAt) return false;
    return !q || kunci(o.nama + ' ' + o.nik + ' ' + o.kode).indexOf(q) >= 0;
  });

  const jumlahHalaman = Math.max(1, Math.ceil(cocok.length / 50));
  const halaman = Math.min(Math.max(1, Number(req.halaman) || 1), jumlahHalaman);
  return {
    baris: cocok.slice((halaman - 1) * 50, halaman * 50),
    total: cocok.length,
    halaman: halaman,
    jumlahHalaman: jumlahHalaman,
    kecamatan: unik(milik.map(function (o) { return o.kecamatan; })),
    kategori: unik(diKecamatan.map(function (o) { return o.kategori; }))
  };
}

/** Jalankan dari editor: daftar sel waktu (..._at) yang isinya bukan tanggal. Tidak mengubah data. */
function cekTanggal() {
  const rows = sheet_(SHEET.UND).getDataRange().getValues();
  let n = 0;
  rows[0].forEach(function (judul, j) {
    if (!/_at$/.test(String(judul))) return;
    for (let i = 1; i < rows.length; i++) {
      const v = rows[i][j];
      if (v && isNaN(new Date(v).getTime())) {
        n++;
        Logger.log('Baris ' + (i + 1) + ', kolom ' + judul + ': "' + v + '"');
      }
    }
  });
  Logger.log('Selesai. Sel bermasalah: ' + n);
}
