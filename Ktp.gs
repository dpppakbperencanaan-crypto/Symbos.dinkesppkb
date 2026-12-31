/**
 * Pencarian undangan dari hasil baca KTP (warga tidak membawa kartu undangan).
 * Foto KTP TIDAK dikirim ke server; yang diterima hanya teks NIK dan nama.
 * Hasil baca bisa keliru, jadi NIK/nama yang mirip ikut ditampilkan untuk dipilih petugas.
 */
function apiCariKtp(req, user) {
  const nik = String(req.nik || '').replace(/\D/g, '').slice(0, 20);
  const nama = namaPolos_(req.nama);
  if (nik.length < 4 && nama.length < 3) throw galat_('Ketik minimal 3 huruf nama atau 4 angka NIK.');

  const semua = semuaUndangan_().filter(function (o) { return o.nik || o.nama; });
  const tepat = nik.length === 16 ? semua.filter(function (o) { return o.nik.trim() === nik; })[0] : null;
  if (tepat) {
    if (!dalamWilayah_(tepat, user)) throw galat_('Undangan ini terdaftar di Kecamatan ' + tepat.kecamatan + '.');
    return { tepat: ringkas_(tepat), mirip: [] };
  }

  const mirip = [];
  semua.forEach(function (o) {
    if (!dalamWilayah_(o, user)) return;
    const beda = nik.length >= 12 ? jarak_(nik, o.nik.trim()) : 99;
    const n = namaPolos_(o.nama);
    const sama = nama.length >= 3 && n ? 1 - jarak_(nama, n) / Math.max(nama.length, n.length) : 0;
    // NIK satu keluarga bisa mirip, jadi NIK yang hanya mirip harus didukung nama
    const cocokNik = beda <= 3 && (nama.length < 3 || sama >= 0.5);
    // pencarian ketik: cukup sebagian nama atau sebagian NIK
    const namaMemuat = nama.length >= 3 && nama.split(' ').every(function (k) { return n.indexOf(k) >= 0; });
    const nikMemuat = nik.length >= 4 && nik.length < 16 && o.nik.indexOf(nik) >= 0;
    if (!cocokNik && !namaMemuat && !nikMemuat && sama < 0.75) return;
    const alasan = [];
    if (nikMemuat) alasan.push('NIK memuat ' + nik);
    else if (cocokNik) alasan.push('NIK beda ' + beda + ' digit');
    if (namaMemuat) alasan.push('nama cocok');
    else if (sama >= 0.5) alasan.push('nama mirip ' + Math.round(sama * 100) + '%');
    const d = ringkas_(o);
    d.alasan = alasan.join(', ');
    d.skor = (cocokNik ? 4 - beda : 0) + (nikMemuat ? 3 : 0) + (namaMemuat ? 3 : 0) + sama * 3;
    mirip.push(d);
  });
  mirip.sort(function (a, b) { return b.skor - a.skor; });
  return { tepat: null, mirip: mirip.slice(0, 20), jumlah: mirip.length };
}

function namaPolos_(v) {
  return String(v || '').toUpperCase().replace(/[^A-Z ]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
}

/** Jarak Levenshtein: jumlah huruf/angka yang harus diubah. */
function jarak_(a, b) {
  let lama = [];
  for (let j = 0; j <= b.length; j++) lama[j] = j;
  for (let i = 1; i <= a.length; i++) {
    const baru = [i];
    for (let j = 1; j <= b.length; j++) {
      baru[j] = Math.min(lama[j] + 1, baru[j - 1] + 1, lama[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    }
    lama = baru;
  }
  return lama[b.length];
}

/**
 * Baca teks KTP memakai OCR Google Drive.
 * Perlu: layanan "Drive API" diaktifkan (menu Layanan di editor Apps Script).
 * Foto hanya menjadi dokumen sementara di Drive pemilik script, lalu dihapus permanen.
 */
function apiBacaKtp(req, user) {
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(req.foto || ''));
  if (!m || m[1].length > 2500000) throw galat_('Foto KTP tidak valid. Ambil ulang.');
  if (typeof Drive === 'undefined') throw galat_('Layanan Drive API belum diaktifkan di Apps Script. Hubungi admin.');

  const blob = Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', 'ktp-sementara.jpg');
  const jenis = 'application/vnd.google-apps.document';
  const file = Drive.Files.insert // versi layanan v2 atau v3
    ? Drive.Files.insert({ title: 'ktp-sementara', mimeType: jenis }, blob, { ocr: true, ocrLanguage: 'id' })
    : Drive.Files.create({ name: 'ktp-sementara', mimeType: jenis }, blob, { ocrLanguage: 'id' });
  try {
    return { teks: DocumentApp.openById(file.id).getBody().getText().slice(0, 3000) };
  } finally {
    try { Drive.Files.remove(file.id); }
    catch (e) {
      DriveApp.getFileById(file.id).setTrashed(true);
      log_(user.email, 'ktp_hapus_gagal', '', 'Kosongkan Sampah Drive: ' + file.id);
    }
  }
}

/** Jalankan SEKALI dari editor untuk memberi izin baru (Drive dan Dokumen). */
function izinOcr() {
  Drive.Files.list();
  DocumentApp.getActiveDocument();
  Logger.log('Izin OCR sudah diberikan.');
}
