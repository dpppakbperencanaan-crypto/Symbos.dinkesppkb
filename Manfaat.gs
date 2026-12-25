/**
 * Distribusi Kacamata dan Khitan Gratis.
 * Penerima: kolom kategori menyebut kacamata / khitan, atau kacamata_hak / khitan_hak diisi YA.
 * Isi TIDAK pada kolom hak untuk mengecualikan seseorang.
 */
const MANFAAT = { kacamata: 'Kacamata', khitan: 'Khitan Gratis' };
const KOLOM_MANFAAT = ['hak', 'at', 'oleh', 'foto', 'lat', 'lng'];

/** Jalankan SEKALI dari editor. Aman dijalankan ulang; data lama tidak diubah. */
function setupManfaat() {
  const sh = sheet_(SHEET.UND);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const judul = judulUnd_(sh);
    const baru = [];
    Object.keys(MANFAAT).forEach(function (j) {
      KOLOM_MANFAAT.forEach(function (k) {
        if (judul.indexOf(j + '_' + k) < 0) baru.push(j + '_' + k);
      });
    });
    if (!baru.length) return;
    const awal = sh.getLastColumn() + 1;
    const kurang = awal + baru.length - 1 - sh.getMaxColumns();
    if (kurang > 0) sh.insertColumnsAfter(sh.getMaxColumns(), kurang);
    sh.getRange(1, awal, 1, baru.length).setValues([baru]).setFontWeight('bold');
  } finally {
    lock.releaseLock();
  }
}

function judulUnd_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
}

/** Nomor kolom (mulai 0) berdasarkan judul. */
function kolomUnd_(sh) {
  const k = {};
  judulUnd_(sh).forEach(function (n, i) { k[n] = i; });
  if (k.kacamata_hak === undefined || k.khitan_hak === undefined) {
    throw galat_('Kolom kacamata/khitan belum ada. Admin perlu menjalankan setupManfaat.');
  }
  return k;
}

function jenisSah_(jenis) {
  if (!MANFAAT.hasOwnProperty(jenis)) throw galat_('Jenis manfaat tidak dikenal.');
  return jenis;
}

function ya_(v) {
  return String(v).trim().toUpperCase() === 'YA';
}

function berhak_(r, k, jenis) {
  const hak = String(r[k[jenis + '_hak']]).trim().toUpperCase();
  if (hak === 'YA' || hak === 'TIDAK') return hak === 'YA';
  const pola = { kacamata: /\bkaca ?mata\b/i, khitan: /\b(khitan|khitanan|sunat|sunatan)\b/i };
  return pola[jenis].test(String(r[k.kategori]));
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
    if (!d.berhak) throw galat_('Warga ini tidak terdaftar sebagai penerima ' + MANFAAT[jenis] + '.');
    if (d.diterimaAt) throw galat_(MANFAAT[jenis] + ' sudah tercatat diterima.');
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
  const semua = user.role === 'admin' || wil === 'SEMUA';
  let berhak = 0, terima = 0;
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    if (!semua && String(r[k.kecamatan]).trim().toUpperCase() !== wil) return;
    if (!berhak_(r, k, jenis)) return;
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

  const milik = semuaUndangan_().filter(function (o) { return (o.nik || o.nama) && dalamWilayah_(o, user, ''); });
  const diKecamatan = milik.filter(function (o) { return !req.kecamatan || kunci(o.kecamatan) === kunci(req.kecamatan); });
  const q = kunci(req.q);
  const cocok = diKecamatan.filter(function (o) {
    if (req.kategori && kunci(o.kategori) !== kunci(req.kategori)) return false;
    if (req.status === 'hadir' && !o.checkinAt) return false;
    if (req.status === 'belum' && o.checkinAt) return false;
    if (req.status === 'terima' && !o.bantuanAt) return false;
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
