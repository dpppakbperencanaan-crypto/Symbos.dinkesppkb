/**
 * Impor dan ekspor data sasaran (khusus admin).
 */

function wajibAdmin_(user) {
  if (user.role !== 'admin') throw galat_('Fitur ini khusus admin.');
}

/** Terima maksimal 500 baris {nik, nama, desa, kecamatan, kategori, lalu satu isian per jenis manfaat}. NIK ganda dilewati. */
function apiImpor(req, user) {
  wajibAdmin_(user);
  const data = req.baris;
  if (!Array.isArray(data) || !data.length || data.length > 500) throw galat_('Kirim 1 sampai 500 baris data.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw galat_('Server sibuk. Coba sekali lagi.');
  try {
    const sh = sheet_(SHEET.UND);
    const terakhir = sh.getLastRow();
    const nikAda = {}, kodeAda = {};
    if (terakhir > 1) {
      sh.getRange(2, 1, terakhir - 1, 2).getValues().forEach(function (r) {
        kodeAda[String(r[0])] = true;
        nikAda[String(r[1]).trim()] = true;
      });
    }

    const kolom = kolomUnd_(sh);
    const masuk = [], dilewati = [], nilai = [];
    const manfaat = idManfaat_();
    data.forEach(function (d, i) {
      const nik = String(d.nik || '').trim();
      const nama = aman_(d.nama), desa = aman_(d.desa), kec = aman_(d.kecamatan), kategori = aman_(d.kategori);
      const alasan = !/^\d{16}$/.test(nik) ? 'NIK harus 16 digit'
        : (!nama || !desa || !kec) ? 'Nama, desa, atau kecamatan kosong'
        : nikAda[nik] ? 'NIK sudah terdaftar' : '';
      if (alasan) {
        dilewati.push({ urutan: i, nik: nik, alasan: alasan });
        return;
      }
      let kode;
      do { kode = kodeAcak_(); } while (kodeAda[kode]);
      kodeAda[kode] = true;
      nikAda[nik] = true;

      const baris = [kode, nik, nama, desa, kec, kategori];
      while (baris.length < sh.getLastColumn()) baris.push('');
      manfaat.forEach(function (j) { if (ya_(d[j])) baris[kolom[j + '_hak']] = 'YA'; });
      nilai.push(baris);
      masuk.push({ kode: kode, nik: nik, nama: nama, desa: desa, kecamatan: kec, kategori: kategori });
    });

    if (nilai.length) {
      const kurang = terakhir + nilai.length - sh.getMaxRows();
      if (kurang > 0) sh.insertRowsAfter(sh.getMaxRows(), kurang);
      sh.getRange(terakhir + 1, 1, nilai.length, 2).setNumberFormat('@');
      sh.getRange(terakhir + 1, 1, nilai.length, sh.getLastColumn()).setValues(nilai);
      SpreadsheetApp.flush();
      log_(user.email, 'impor', '', nilai.length + ' data');
    }
    return { masuk: masuk, dilewati: dilewati };
  } finally {
    lock.releaseLock();
  }
}

/** Baris: kode, nik, nama, desa, kecamatan, kategori. */
function apiEkspor(req, user) {
  wajibAdmin_(user);
  return semuaUndangan_()
    .filter(function (o) { return (o.nik || o.nama) && dalamWilayah_(o, user, req.kecamatan); })
    .map(function (o) { return [o.kode, o.nik, o.nama, o.desa, o.kecamatan, o.kategori]; });
}
