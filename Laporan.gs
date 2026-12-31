/**
 * Daftar penerimaan bantuan, ditulis ke Spreadsheet laporan terpisah.
 * Link diatur admin di menu "Jenis Bantuan".
 * Disimpan di Script Properties (bukan sheet Pengaturan, karena sheet itu terbaca publik).
 */
const SHEET_LAPORAN = 'Penerimaan';
const COL_LAPORAN = ['No', 'Waktu', 'Jenis', 'Nama', 'NIK', 'Desa', 'Kecamatan', 'Petugas', 'TTD Barcode', 'Kode', 'ID Jenis'];

function linkLaporan_() {
  return PropertiesService.getScriptProperties().getProperty('LINK_LAPORAN') || '';
}

function idDariLink_(link) {
  return (/\/d\/([\w-]+)/.exec(link) || [])[1] || '';
}

function sheetLaporan_() {
  return sheetBaru_(SpreadsheetApp.openById(idDariLink_(linkLaporan_())), SHEET_LAPORAN, COL_LAPORAN);
}

/** Kunci "kode|jenis" yang sudah tercatat di laporan. */
function sudahDilaporkan_(sh) {
  const ada = {};
  const n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, COL_LAPORAN.indexOf('Kode') + 1, n, 2).getValues()
    .forEach(function (r) { ada[r[0] + '|' + r[1]] = true; });
  return ada;
}

/** Semua penerimaan yang tercatat di data utama. */
function daftarPenerimaan_() {
  const rows = sheet_(SHEET.UND).getDataRange().getValues();
  const k = {};
  rows[0].forEach(function (n, i) { k[String(n)] = i; });
  const jenis = daftarJenis_();
  const hasil = [];
  rows.slice(1).forEach(function (r) {
    jenis.forEach(function (j) {
      const iAt = k[j.id + '_at'];
      if (iAt === undefined || !r[iAt]) return;
      hasil.push({
        kode: String(r[k.kode]), jenis: j.id, namaJenis: j.nama, at: new Date(r[iAt]),
        oleh: String(r[k[j.id + '_oleh']]), nama: String(r[k.nama]), nik: String(r[k.nik]),
        desa: String(r[k.desa]), kecamatan: String(r[k.kecamatan])
      });
    });
  });
  return hasil;
}

function apiLaporanInfo(req, user) {
  wajibAdmin_(user);
  return { link: linkLaporan_() };
}

function apiLaporanAtur(req, user) {
  wajibAdmin_(user);
  const link = String(req.link || '').trim();
  if (link) {
    const id = idDariLink_(link);
    if (!id) throw galat_('Tempel link Google Spreadsheet yang lengkap.');
    if (id === ss_().getId()) throw galat_('Gunakan Spreadsheet yang berbeda dari data utama.');
    try { SpreadsheetApp.openById(id); }
    catch (e) { throw galat_('Spreadsheet tidak bisa dibuka. Beri akses Editor ke akun pemilik Apps Script.'); }
  }
  PropertiesService.getScriptProperties().setProperty('LINK_LAPORAN', link);
  if (link) sheetLaporan_();
  log_(user.email, 'link_laporan', '', link);
  return { link: link };
}

/** Penerimaan yang belum masuk laporan, maks. 50 per panggilan. */
function apiLaporanTertunda(req, user) {
  wajibAdmin_(user);
  if (!linkLaporan_()) throw galat_('Link Spreadsheet laporan belum diisi.');
  const ada = sudahDilaporkan_(sheetLaporan_());
  return daftarPenerimaan_()
    .filter(function (p) { return !isNaN(p.at) && !ada[p.kode + '|' + p.jenis]; })
    .sort(function (a, b) { return a.at - b.at; })
    .slice(0, 50)
    .map(function (p) { return { kode: p.kode, jenis: p.jenis, nama: p.nama, nik: p.nik }; });
}

/** Tulis satu baris laporan. Data diambil dari sheet utama; dari aplikasi hanya gambar barcode. */
function apiLaporanTulis(req, user) {
  if (!linkLaporan_()) return { lewati: true };
  apiLookup({ q: req.kode }, user); // batas wilayah petugas
  const ttd = String(req.ttd || '');
  if (!/^data:image\/png;base64,[A-Za-z0-9+\/=]+$/.test(ttd) || ttd.length > 60000) throw galat_('Barcode TTD tidak valid.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) throw galat_('Server sibuk. Coba sekali lagi.');
  try {
    const p = daftarPenerimaan_().filter(function (x) { return x.kode === req.kode && x.jenis === req.jenis; })[0];
    if (!p) throw galat_('Penerimaan belum tercatat.');
    if (isNaN(p.at)) throw galat_('Waktu penerimaan di sheet Undangan bukan tanggal. Jalankan cekTanggal.');
    const sh = sheetLaporan_();
    if (sudahDilaporkan_(sh)[p.kode + '|' + p.jenis]) return { sudah: true };
    const baris = sh.getLastRow() + 1;
    if (baris > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
    sh.getRange(baris, COL_LAPORAN.indexOf('NIK') + 1).setNumberFormat('@');
    sh.getRange(baris, 1, 1, COL_LAPORAN.length).setValues([[
      baris - 1, Utilities.formatDate(p.at, 'Asia/Jakarta', 'dd/MM/yyyy HH:mm'), aman_(p.namaJenis),
      aman_(p.nama), p.nik, aman_(p.desa), aman_(p.kecamatan), p.oleh, '', p.kode, p.jenis
    ]]);
    const kolomTtd = COL_LAPORAN.indexOf('TTD Barcode') + 1;
    sh.setRowHeight(baris, 100);
    sh.setColumnWidth(kolomTtd, 100);
    sh.getRange(baris, kolomTtd).setValue(SpreadsheetApp.newCellImage().setSourceUrl(ttd).build());
    SpreadsheetApp.flush();
    return { tercatat: true };
  } finally {
    lock.releaseLock();
  }
}

/** Data untuk menu "Laporan Penerimaan" di aplikasi, sesuai wilayah petugas. */
function apiLaporanData(req, user) {
  return daftarPenerimaan_().filter(function (p) {
    // sel waktu yang bukan tanggal: tetap tampil (Waktu "-"), kecuali saat disaring per tanggal
    const tgl = isNaN(p.at) ? '' : Utilities.formatDate(p.at, 'Asia/Jakarta', 'yyyy-MM-dd');
    if (!tgl && (req.dari || req.sampai)) return false;
    return dalamWilayah_(p, user, req.kecamatan) &&
      (!req.jenis || p.jenis === req.jenis) &&
      (!req.dari || tgl >= req.dari) && (!req.sampai || tgl <= req.sampai);
  }).sort(function (a, b) { return a.at - b.at; }).map(function (p) {
    return { jenis: p.namaJenis, at: isNaN(p.at) ? '' : p.at.toISOString(), nama: p.nama, nik: p.nik,
      desa: p.desa, kecamatan: p.kecamatan, oleh: p.oleh };
  });
}
