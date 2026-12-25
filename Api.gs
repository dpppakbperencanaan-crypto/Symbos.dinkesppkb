/**
 * Logika bisnis: statistik, pencarian, check-in, distribusi bantuan, foto.
 */

function semuaUndangan_() {
  const sh = sheet_(SHEET.UND);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, COL_UND.length).getValues().map(function (r, i) { return obj_(r, i + 2); });
}

function obj_(r, baris) {
  const o = { baris: baris };
  COL_UND.forEach(function (k, j) {
    o[k] = r[j] instanceof Date ? r[j].toISOString() : String(r[j]);
  });
  return o;
}

function samaKec_(a, b) {
  return String(a).trim().toUpperCase() === String(b).trim().toUpperCase();
}

/** Petugas hanya melihat kecamatannya; admin boleh semua atau memilih. */
function semuaWilayah_(user) {
  return user.role === 'admin' || /^(semua|seluruh)\b/i.test(String(user.kecamatan).trim());
}

function dalamWilayah_(o, user, pilihan) {
  if (!semuaWilayah_(user)) return samaKec_(o.kecamatan, user.kecamatan);
  return !pilihan || samaKec_(o.kecamatan, pilihan);
}

function ringkas_(o) {
  return {
    kode: o.kode, nik: o.nik, nama: o.nama, desa: o.desa, kecamatan: o.kecamatan,
    kategori: o.kategori, tamuKhusus: o.tamu_khusus === 'YA',
    checkinAt: o.checkin_at, bantuanAt: o.bantuan_at, adaFoto: !!o.checkin_foto
  };
}

/** Cari satu undangan lewat kode QR atau NIK tanpa membaca seluruh sheet. */
function cariSatu_(q) {
  q = String(q || '').trim().toUpperCase();
  const kolom = /^\d{16}$/.test(q) ? 2 : /^(BD|BK)-[A-Z0-9]{6,20}$/.test(q) ? 1 : 0;
  if (!kolom) throw galat_('Masukkan 16 digit NIK atau kode undangan (BK-...).');
  const sh = sheet_(SHEET.UND);
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const sel = sh.getRange(2, kolom, n, 1).createTextFinder(q).matchEntireCell(true).findNext();
  if (!sel) return null;
  const baris = sel.getRow();
  return obj_(sh.getRange(baris, 1, 1, COL_UND.length).getValues()[0], baris);
}

function wajibAda_(q, user) {
  const o = cariSatu_(q);
  if (!o) throw galat_('Data tidak ditemukan.', 'KOSONG');
  if (!dalamWilayah_(o, user)) throw galat_('Undangan ini terdaftar di Kecamatan ' + o.kecamatan + '.');
  return o;
}

/* ---------- Publik ---------- */

function apiInfo() {
  const out = {};
  sheet_(SHEET.SET).getDataRange().getValues().slice(1).forEach(function (r) { out[r[0]] = String(r[1]); });
  return out;
}

/** Publik: hanya NIK/kode lengkap, hasil disamarkan. */
function apiCekUndangan(req) {
  const cache = CacheService.getScriptCache();
  const menit = 'publik:' + Math.floor(Date.now() / 60000);
  const n = Number(cache.get(menit) || 0);
  if (n >= 60) throw galat_('Layanan sedang ramai. Coba sebentar lagi.');
  cache.put(menit, String(n + 1), 120);

  const o = cariSatu_(req.q);
  if (!o) throw galat_('Data tidak ditemukan.', 'KOSONG');
  return {
    nama: o.nama.split(' ').map(function (s) { return s.slice(0, 2) + '***'; }).join(' '),
    desa: o.desa, kecamatan: o.kecamatan,
    hadir: !!o.checkin_at, terima: !!o.bantuan_at
  };
}

/* ---------- Petugas ---------- */

function apiStats(req, user) {
  const cache = CacheService.getScriptCache();
  const kunci = 'stats:' + (user.role === 'admin' ? '*' : user.kecamatan.toUpperCase());
  const simpan = !req.segarkan && cache.get(kunci);
  if (simpan) return JSON.parse(simpan);
  const s = { total: 0, hadir: 0, terima: 0, belum: 0 };
  semuaUndangan_().forEach(function (o) {
    if (!dalamWilayah_(o, user) || !(o.nik || o.nama)) return;
    s.total++;
    if (o.checkin_at) s.hadir++;
    if (o.bantuan_at) s.terima++;
  });
  s.belum = s.total - s.hadir;
  cache.put(kunci, JSON.stringify(s), 20);
  return s;
}

function apiDaftar(req, user) {
  const q = String(req.q || '').trim().toUpperCase();
  const desaSet = {}, kecSet = {};
  const hasil = semuaUndangan_().filter(function (o) {
    if (!(o.nik || o.nama)) return false;
    if (dalamWilayah_(o, user)) kecSet[o.kecamatan] = true;
    if (!dalamWilayah_(o, user, req.kecamatan)) return false;
    desaSet[o.desa] = true;
    if (req.desa && o.desa !== req.desa) return false;
    if (req.status === 'hadir' && !o.checkin_at) return false;
    if (req.status === 'belum' && o.checkin_at) return false;
    if (req.status === 'terima' && !o.bantuan_at) return false;
    return !q || (o.nama + ' ' + o.nik + ' ' + o.kode).toUpperCase().indexOf(q) >= 0;
  });
  const per = 50;
  const halaman = Math.max(1, Math.min(Number(req.halaman) || 1, Math.ceil(hasil.length / per) || 1));
  return {
    total: hasil.length, halaman: halaman, jumlahHalaman: Math.ceil(hasil.length / per) || 1,
    desa: Object.keys(desaSet).sort(), kecamatan: Object.keys(kecSet).sort(),
    baris: hasil.slice((halaman - 1) * per, halaman * per).map(ringkas_)
  };
}

function apiLookup(req, user) {
  return ringkas_(wajibAda_(req.q, user));
}

/** Pencocokan wajah visual: warga sudah hadir & belum menerima bantuan. */
function apiKandidat(req, user) {
  const q = String(req.q || '').trim().toUpperCase();
  if (q.length < 3) throw galat_('Ketik minimal 3 huruf nama atau desa.');
  return semuaUndangan_().filter(function (o) {
    return dalamWilayah_(o, user) && o.checkin_at && !o.bantuan_at &&
      (o.nama + ' ' + o.desa).toUpperCase().indexOf(q) >= 0;
  }).slice(0, 12).map(ringkas_);
}

function apiFoto(req, user) {
  const o = wajibAda_(req.kode, user);
  if (!o.checkin_foto) return '';
  const blob = DriveApp.getFileById(o.checkin_foto).getBlob();
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(blob.getBytes());
}

function cekBukti_(req) {
  const lat = Number(req.lat), lng = Number(req.lng);
  if (req.lat === null || req.lng === null || !isFinite(lat) || !isFinite(lng) ||
      Math.abs(lat) > 90 || Math.abs(lng) > 180) {
    throw galat_('Lokasi GPS belum tersedia.');
  }
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(req.foto || '');
  if (!m || m[1].length > 1500000) throw galat_('Foto bukti wajib diambil.');
  return { lat: lat, lng: lng, b64: m[1] };
}

function simpanFoto_(b64, nama) {
  const folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  return folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', nama + '.jpg'));
}

/** Unggah foto di luar lock, lalu periksa ulang & tulis di dalam lock. */
function denganFoto_(bukti, namaFile, tulis) {
  const file = simpanFoto_(bukti.b64, namaFile);
  const lock = LockService.getScriptLock();
  let berhasil = false;
  try {
    if (!lock.tryLock(25000)) throw galat_('Server sibuk. Tekan simpan sekali lagi.');
    const hasil = tulis(file.getId());
    SpreadsheetApp.flush();
    berhasil = true;
    return hasil;
  } finally {
    if (!berhasil) file.setTrashed(true);
    lock.releaseLock();
  }
}

function tulisKolom_(baris, kolomAwal, nilai) {
  sheet_(SHEET.UND).getRange(baris, COL_UND.indexOf(kolomAwal) + 1, 1, nilai.length).setValues([nilai]);
}

function apiCheckin(req, user) {
  const bukti = cekBukti_(req);
  const awal = wajibAda_(req.kode, user);
  if (awal.checkin_at) throw galat_('Warga ini sudah check-in.');
  return denganFoto_(bukti, 'hadir_' + awal.kode, function (fotoId) {
    const o = wajibAda_(req.kode, user);
    if (o.checkin_at) throw galat_('Warga ini sudah check-in.');
    const waktu = new Date();
    tulisKolom_(o.baris, 'checkin_at', [waktu, user.email, fotoId, bukti.lat, bukti.lng]);
    log_(user.email, 'checkin', o.kode, '');
    o.checkin_at = waktu.toISOString();
    o.checkin_foto = fotoId;
    return ringkas_(o);
  });
}

function cekBolehTerima_(o) {
  if (!o.checkin_at) throw galat_('Warga belum check-in. Lakukan check-in dahulu.');
  if (o.bantuan_at) throw galat_('Bantuan sudah pernah diterima warga ini.');
}

function apiBantuan(req, user) {
  const bukti = cekBukti_(req);
  const awal = wajibAda_(req.kode, user);
  cekBolehTerima_(awal);
  return denganFoto_(bukti, 'bantuan_' + awal.kode, function (fotoId) {
    const o = wajibAda_(req.kode, user);
    cekBolehTerima_(o);
    const waktu = new Date();
    const metode = req.metode === 'VISUAL' ? 'VISUAL' : 'NIK/QR';
    tulisKolom_(o.baris, 'bantuan_at', [waktu, user.email, fotoId, bukti.lat, bukti.lng, metode]);
    log_(user.email, 'bantuan', o.kode, metode);
    o.bantuan_at = waktu.toISOString();
    return ringkas_(o);
  });
}

/** Jalur tamu khusus: hadir tetapi tidak ada di daftar undangan. */
function apiTamuKhusus(req, user) {
  const bukti = cekBukti_(req);
  const nik = String(req.nik || '').trim();
  const nama = aman_(req.nama), desa = aman_(req.desa);
  const kec = semuaWilayah_(user) ? aman_(req.kecamatan) : user.kecamatan;
  if (!/^\d{16}$/.test(nik) || !nama || !desa || !kec) throw galat_('Lengkapi NIK 16 digit, nama, desa, kecamatan.');
  const kode = kodeAcak_();
  return denganFoto_(bukti, 'hadir_' + kode, function (fotoId) {
    if (cariSatu_(nik)) throw galat_('NIK ini sudah terdaftar. Gunakan check-in biasa.');
    const waktu = new Date();
    const sh = sheet_(SHEET.UND);
    const baris = sh.getLastRow() + 1;
    const nilai = [kode, nik, nama, desa, kec, 'Tamu Khusus', 'YA',
      waktu, user.email, fotoId, bukti.lat, bukti.lng, '', '', '', '', '', ''];
    if (baris > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
    sh.getRange(baris, 1, 1, 2).setNumberFormat('@');
    sh.getRange(baris, 1, 1, nilai.length).setValues([nilai]);
    log_(user.email, 'tamu_khusus', kode, '');
    return ringkas_(obj_(nilai, baris));
  });
}

/* ---------- Admin: data basis sasaran ---------- */

function wajibAdmin_(user) {
  if (user.role !== 'admin') throw galat_('Hanya admin yang boleh mengelola data sasaran.');
}

/** Tambah sasaran (maks. 500 per panggilan). NIK ganda dilewati, jadi aman diulang. */
function apiImpor(req, user) {
  wajibAdmin_(user);
  const masukan = req.baris;
  if (!Array.isArray(masukan) || !masukan.length || masukan.length > 500) {
    throw galat_('Kirim 1 sampai 500 baris data.');
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw galat_('Server sibuk. Coba impor lagi.');
  try {
    const sh = sheet_(SHEET.UND);
    const nikAda = {}, kodeAda = {};
    semuaUndangan_().forEach(function (o) { nikAda[o.nik.trim()] = true; kodeAda[o.kode] = true; });
    const baru = [], dilewati = [];
    masukan.forEach(function (m, i) {
      m = m || {};
      const nik = String(m.nik || '').trim();
      const nama = aman_(m.nama), desa = aman_(m.desa);
      const kec = aman_(m.kecamatan).toUpperCase();
      const alasan = !/^\d{16}$/.test(nik) ? 'NIK harus 16 digit angka'
        : !nama || !desa || !kec ? 'nama, desa, atau kecamatan kosong'
        : nikAda[nik] ? 'NIK sudah terdaftar' : '';
      if (alasan) { dilewati.push({ urutan: i, nik: nik, alasan: alasan }); return; }
      let kode;
      do { kode = kodeAcak_(); } while (kodeAda[kode]);
      nikAda[nik] = kodeAda[kode] = true;
      const baris = [kode, nik, nama, desa, kec, aman_(m.kategori) || 'Umum', ''];
      while (baris.length < COL_UND.length) baris.push('');
      baru.push(baris);
    });
    if (baru.length) {
      const awal = sh.getLastRow() + 1;
      const kurang = awal + baru.length - 1 - sh.getMaxRows();
      if (kurang > 0) sh.insertRowsAfter(sh.getMaxRows(), kurang);
      sh.getRange(awal, 1, baru.length, 2).setNumberFormat('@');
      sh.getRange(awal, 1, baru.length, COL_UND.length).setValues(baru);
      SpreadsheetApp.flush();
      log_(user.email, 'impor', '', baru.length + ' sasaran');
      const cache = CacheService.getScriptCache();
      cache.remove('stats:*');
      baru.forEach(function (r) { cache.remove('stats:' + r[4]); });
    }
    return {
      masuk: baru.map(function (r) { return { kode: r[0], nik: r[1], nama: r[2], desa: r[3], kecamatan: r[4] }; }),
      dilewati: dilewati
    };
  } finally {
    lock.releaseLock();
  }
}

function apiEkspor(req, user) {
  wajibAdmin_(user);
  return semuaUndangan_().filter(function (o) {
    return (o.nik || o.nama) && dalamWilayah_(o, user, req.kecamatan);
  }).map(function (o) { return [o.kode, o.nik, o.nama, o.desa, o.kecamatan, o.kategori]; });
}
