/**
 * Pencarian undangan dari hasil baca KTP (warga tidak membawa kartu undangan).
 * Foto KTP TIDAK dikirim ke server; yang diterima hanya teks NIK dan nama.
 * Hasil baca bisa keliru, jadi NIK/nama yang mirip ikut ditampilkan untuk dipilih petugas.
 */
function apiCariKtp(req, user) {
  const nik = String(req.nik || '').replace(/\D/g, '').slice(0, 20);
  const nama = namaPolos_(req.nama);
  if (nik.length < 12 && nama.length < 3) throw galat_('Isi NIK atau nama sesuai KTP.');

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
    if (!cocokNik && sama < 0.75) return;
    const alasan = [];
    if (cocokNik) alasan.push('NIK beda ' + beda + ' digit');
    if (sama >= 0.5) alasan.push('nama mirip ' + Math.round(sama * 100) + '%');
    const d = ringkas_(o);
    d.alasan = alasan.join(', ');
    d.skor = (cocokNik ? 4 - beda : 0) + sama * 3;
    mirip.push(d);
  });
  mirip.sort(function (a, b) { return b.skor - a.skor; });
  return { tepat: null, mirip: mirip.slice(0, 8) };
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
