/**
 * Jadwal kehadiran per gelombang. Diisi petugas/admin, dicetak di kartu undangan.
 * Nomor gelombang tiap peserta disimpan di kolom "gelombang" sheet Undangan.
 */
function daftarGelombang_() {
  return JSON.parse(PropertiesService.getScriptProperties().getProperty('GELOMBANG') || '[]');
}

function apiGelombangDaftar() {
  return daftarGelombang_();
}

function apiGelombangSimpan(req, user) {
  const jam = /^([01]\d|2[0-3]):[0-5]\d$/;
  if (!Array.isArray(req.daftar) || req.daftar.length > 20) throw galat_('Maksimal 20 gelombang.');
  const daftar = req.daftar.map(function (g, i) {
    const mulai = String(g.mulai || ''), selesai = String(g.selesai || '');
    if (!jam.test(mulai) || !jam.test(selesai) || mulai >= selesai) {
      throw galat_('Periksa jam baris ke-' + (i + 1) + ': jam selesai harus setelah jam mulai.');
    }
    return { mulai: mulai, selesai: selesai, kuota: Math.max(0, Math.floor(Number(g.kuota) || 0)) };
  });
  PropertiesService.getScriptProperties().setProperty('GELOMBANG', JSON.stringify(daftar));
  log_(user.email, 'gelombang', '', daftar.length + ' gelombang');
  return daftar;
}

/** Nomor kolom "gelombang" (mulai 1); dibuat bila belum ada. Panggil saat memegang lock. */
function kolomGelombang_(sh) {
  const i = judulUnd_(sh).indexOf('gelombang');
  if (i >= 0) return i + 1;
  const baru = sh.getLastColumn() + 1;
  if (baru > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), 1);
  sh.getRange(1, baru).setValue('gelombang').setFontWeight('bold');
  return baru;
}

/** Bagi peserta di wilayah petugas sesuai kuota, urut kecamatan, desa, nama. */
function apiGelombangBagi(req, user) {
  const daftar = daftarGelombang_();
  if (!daftar.length) throw galat_('Simpan jadwal gelombang terlebih dahulu.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw galat_('Server sibuk. Coba sekali lagi.');
  try {
    const peserta = semuaUndangan_().filter(function (o) { return (o.nik || o.nama) && dalamWilayah_(o, user); });
    if (!peserta.length) return { jumlah: [], sisa: 0 };
    const urut = function (o) { return (o.kecamatan + '|' + o.desa + '|' + o.nama).toUpperCase(); };
    peserta.sort(function (a, b) { return urut(a).localeCompare(urut(b)); });

    const sh = sheet_(SHEET.UND);
    const kolom = kolomGelombang_(sh);
    const rentang = sh.getRange(2, kolom, sh.getLastRow() - 1, 1);
    const nilai = rentang.getValues();
    const jumlah = daftar.map(function () { return 0; });
    let g = 0, sisa = 0;
    peserta.forEach(function (o) {
      // kuota 0 = tanpa batas
      while (g < daftar.length && daftar[g].kuota && jumlah[g] >= daftar[g].kuota) g++;
      if (g < daftar.length) { jumlah[g]++; nilai[o.baris - 2][0] = g + 1; }
      else { sisa++; nilai[o.baris - 2][0] = ''; }
    });
    rentang.setValues(nilai);
    SpreadsheetApp.flush();
    log_(user.email, 'gelombang_bagi', '', peserta.length + ' peserta');
    return { jumlah: jumlah, sisa: sisa };
  } finally {
    lock.releaseLock();
  }
}

/** Jadwal untuk kartu yang akan dicetak: { kode: {nomor, mulai, selesai} }. */
function apiGelombangPeserta(req, user) {
  const daftar = daftarGelombang_();
  const minta = {};
  (Array.isArray(req.kodes) ? req.kodes : []).slice(0, 500).forEach(function (k) { minta[k] = true; });
  const rows = sheet_(SHEET.UND).getDataRange().getValues();
  const judul = rows[0].map(String);
  const iKode = judul.indexOf('kode'), iKec = judul.indexOf('kecamatan'), iGel = judul.indexOf('gelombang');
  const hasil = {};
  if (iGel < 0) return hasil;
  rows.slice(1).forEach(function (r) {
    const n = Number(r[iGel]);
    if (!minta[r[iKode]] || !daftar[n - 1] || !dalamWilayah_({ kecamatan: r[iKec] }, user)) return;
    hasil[r[iKode]] = { nomor: n, mulai: daftar[n - 1].mulai, selesai: daftar[n - 1].selesai };
  });
  return hasil;
}
