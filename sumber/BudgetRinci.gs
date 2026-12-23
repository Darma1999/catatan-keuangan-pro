/*************************************************************
 * MODUL BUDGET RINCI (sub-kategori + pembagian dompet Baba/Bubu)
 * - Sheet "Budget Rinci": satu baris = satu sub-kategori budget pada satu periode.
 *   Kolom: ID | Periode (yyyy-MM) | Kategori | Sub Kategori | Budget | Dompet | Untuk | Catatan
 * - Budget sebuah kategori pada suatu periode = jumlah sub-kategorinya.
 *   Kalau kategori itu belum dirinci, dipakai angka lama dari sheet "Budget".
 * - Dompet  = siapa yang memegang uangnya (Baba / Bubu / Bagi 2 = dibagi rata).
 * - Untuk   = keperluan siapa. Daftarnya BEBAS diatur dari dashboard (tombol "Atur nama"),
 *   disimpan di sheet "Untuk Siapa".
 * - Transaksi: setiap item bisa diberi sub-kategori (kolom G) dan "untuk siapa" sendiri (kolom H)
 *   di sheet Item Transaksi. Kalau kolom H kosong, ikut sub-kategorinya di budget.
 * - Tanggal periode budget bisa diatur per bulan (sheet "Periode Budget"), mis. gajian maju/mundur.
 *   Yang tidak diatur tetap memakai BUDGET_CUTOFF_TANGGAL di Code.gs.
 *************************************************************/

const SHEET_BUDGET_RINCI = 'Budget Rinci';
const HEADER_BUDGET_RINCI = ['ID', 'Periode', 'Kategori', 'Sub Kategori', 'Budget', 'Dompet', 'Untuk', 'Catatan'];

const DOMPET_LIST = ['Baba', 'Bubu'];          // pemegang uang
const DOMPET_BAGI = 'Bagi 2';                  // dibagi rata ke semua dompet di atas
const BELUM_DIATUR = 'Belum diatur';

// Isi awal daftar "untuk siapa" (setelah itu diatur dari dashboard / sheet "Untuk Siapa").
const SHEET_UNTUK = 'Untuk Siapa';
const UNTUK_AWAL = [['Baba', '👨'], ['Bubu', '👩'], ['Anak', '🧒'], ['Bersama', '🏠'], ['Orang Tua', '👵'], ['Lainnya', '🤝']];
const IKON_UNTUK_DEFAULT = '👤';

// Tanggal mulai periode yang diatur sendiri (gajian maju/mundur).
const SHEET_PERIODE_BUDGET = 'Periode Budget';
const PERIODE_GESER_MAKS = 13;                 // paling jauh 13 hari dari tanggal biasa

let CACHE_UNTUK_ = null, CACHE_PERIODE_ = null; // hanya berlaku selama satu kali jalan

// Kelompok kebutuhan (struktur budget), sama seperti pengelompokan di Excel:
// Kebutuhan Pokok, Cicilan, Tabungan, Uang Darurat. Kategori lain = Kebutuhan Pokok.
const KELOMPOK_KATEGORI = {
  'Cicilan': 'Cicilan & Utang',
  'Tabungan': 'Tabungan',
  'Lain-lain': 'Darurat & Lain-lain',
  'Lifestyle': 'Gaya Hidup'
};
const KELOMPOK_DEFAULT = 'Kebutuhan Pokok';
const URUTAN_KELOMPOK = ['Kebutuhan Pokok', 'Cicilan & Utang', 'Tabungan', 'Darurat & Lain-lain', 'Gaya Hidup'];

function kunciTeks(s) { return String(s == null ? '' : s).trim().toLowerCase(); }
function kelompokKategori(kat) {
  const k = Object.keys(KELOMPOK_KATEGORI).filter(function (x) { return kunciTeks(x) === kunciTeks(kat); })[0];
  return k ? KELOMPOK_KATEGORI[k] : KELOMPOK_DEFAULT;
}
// Angka dari sel: 1060000, "1060000", "Rp1,060,000", "Rp 1.060.000"
function angkaBudget(v) {
  if (typeof v === 'number') return v;
  const n = Number(String(v || '').replace(/[^0-9-]/g, ''));
  return isNaN(n) ? 0 : n;
}
// Membagi jumlah ke dompet. 'Bagi 2' -> rata ke semua DOMPET_LIST.
function bagiKeDompet(dompet, jumlah) {
  if (dompet === DOMPET_BAGI) {
    return DOMPET_LIST.map(function (d) { return [d, jumlah / DOMPET_LIST.length]; });
  }
  return [[DOMPET_LIST.indexOf(dompet) > -1 ? dompet : BELUM_DIATUR, jumlah]];
}

// ============ TANGGAL PERIODE BUDGET (BISA CUSTOM) ============
function ambilSheetPeriode() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_PERIODE_BUDGET);
  if (!sh) {
    sh = ss.insertSheet(SHEET_PERIODE_BUDGET);
    sh.getRange(1, 1, 1, 2).setValues([['Periode', 'Tanggal Mulai']])
      .setFontWeight('bold').setBackground('#4f46e5').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@');
  }
  return sh;
}

// { 'yyyy-MM': {baris, mulai: Date} } dari sheet "Periode Budget" (kosong bila belum pernah diatur).
function bacaPeriodeCustom() {
  if (CACHE_PERIODE_) return CACHE_PERIODE_;
  const hasil = {};
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PERIODE_BUDGET);
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r, i) {
      const key = normalisasiBulanKey(r[0]);
      if (!/^\d{4}-\d{2}$/.test(key)) return;
      let tgl = null;
      if (r[1] instanceof Date) tgl = tanggalSaja(r[1]);
      else if (/^\d{4}-\d{2}-\d{2}/.test(String(r[1]).trim())) tgl = parseTanggalStr(String(r[1]).trim().substring(0, 10));
      // Tanggal yang terlalu jauh (salah ketik di sheet) diabaikan supaya periode tidak kacau.
      if (!tgl || isNaN(tgl.getTime()) || Math.abs(selisihHari(mulaiPeriodeBiasa(key), tgl)) > PERIODE_GESER_MAKS) return;
      hasil[key] = { baris: i + 2, mulai: tgl };
    });
  }
  CACHE_PERIODE_ = hasil;
  return hasil;
}

function mulaiPeriodeBiasa(key) {
  const p = key.split('-').map(Number);
  return BUDGET_CUTOFF_TANGGAL <= 1 ? new Date(p[0], p[1] - 1, 1) : new Date(p[0], p[1] - 2, BUDGET_CUTOFF_TANGGAL);
}
function mulaiPeriode(key) {
  const c = bacaPeriodeCustom()[key];
  return c ? c.mulai : mulaiPeriodeBiasa(key);
}

function tulisMulaiPeriode(key, tgl) {
  const geser = selisihHari(mulaiPeriodeBiasa(key), tgl);
  if (Math.abs(geser) > PERIODE_GESER_MAKS) {
    throw new Error('Tanggal mulai ' + namaPeriode(key) + ' (' + tglId(tgl) + ') terlalu jauh. Paling jauh ' + PERIODE_GESER_MAKS +
      ' hari dari ' + tglId(mulaiPeriodeBiasa(key)) + '.');
  }
  const sh = ambilSheetPeriode();
  const ada = bacaPeriodeCustom()[key];
  if (geser === 0) {
    if (ada) sh.deleteRow(ada.baris);
  } else {
    const baris = ada ? ada.baris : Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(baris, 1, 1, 2).setNumberFormat('@').setValues([[key, isoTanggal(tgl)]]);
  }
  CACHE_PERIODE_ = null;
}

/**
 * Mengatur tanggal satu periode budget. mulai/akhir: 'yyyy-MM-dd'.
 * Periode berikutnya otomatis mulai sehari setelah "akhir", jadi tidak ada tanggal yang bolong/dobel.
 */
function simpanPeriodeBudget(periode, mulai, akhir) {
  if (!/^\d{4}-\d{2}$/.test(String(periode || ''))) throw new Error('Periode tidak valid.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(mulai || '')) || !/^\d{4}-\d{2}-\d{2}$/.test(String(akhir || ''))) throw new Error('Isi tanggal mulai dan tanggal akhir.');
  const a = parseTanggalStr(mulai), b = parseTanggalStr(akhir), lanjut = periodeBerikutnya(periode);
  if (a.getTime() >= b.getTime()) throw new Error('Tanggal akhir harus setelah tanggal mulai.');
  const mulaiLanjut = tambahHari(b, 1);
  // Cek dua-duanya dulu, supaya tidak tersimpan setengah.
  [[periode, a, 'mulai'], [lanjut, mulaiLanjut, 'akhir']].forEach(function (x) {
    if (Math.abs(selisihHari(mulaiPeriodeBiasa(x[0]), x[1])) > PERIODE_GESER_MAKS) {
      const biasa = x[2] === 'mulai' ? mulaiPeriodeBiasa(x[0]) : tambahHari(mulaiPeriodeBiasa(x[0]), -1);
      throw new Error('Tanggal ' + x[2] + ' terlalu jauh. Biasanya ' + tglId(biasa) + ', paling jauh maju/mundur ' + PERIODE_GESER_MAKS + ' hari.');
    }
  });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    tulisMulaiPeriode(periode, a);
    tulisMulaiPeriode(lanjut, mulaiLanjut);
  } finally {
    lock.releaseLock();
  }
  const r = rentangPeriodeBudget(periode);
  return { success: true, message: namaPeriode(periode) + ': ' + rentangTeksId(r.start, r.end) };
}

/** Simpan tanggal periode sekaligus mengembalikan data dashboard terbaru (satu kali jalan, lebih cepat). */
function simpanPeriodeDanMuat(periode, mulai, akhir, opsi) {
  const r = mulai ? simpanPeriodeBudget(periode, mulai, akhir) : resetPeriodeBudget(periode);
  return { message: r.message, data: getDashboardData(opsi, periode) };
}

/** Mengembalikan satu periode ke tanggal biasa (BUDGET_CUTOFF_TANGGAL). */
function resetPeriodeBudget(periode) {
  const lanjut = periodeBerikutnya(periode);
  return simpanPeriodeBudget(periode, isoTanggal(mulaiPeriodeBiasa(periode)), isoTanggal(tambahHari(mulaiPeriodeBiasa(lanjut), -1)));
}

// ============ DAFTAR "UNTUK SIAPA" (BISA CUSTOM) ============
function ambilSheetUntuk() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_UNTUK);
  if (!sh) {
    sh = ss.insertSheet(SHEET_UNTUK);
    sh.getRange(1, 1, 1, 2).setValues([['Nama', 'Ikon']])
      .setFontWeight('bold').setBackground('#4f46e5').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, UNTUK_AWAL.length, 2).setValues(UNTUK_AWAL);
  }
  return sh;
}

// [{nama, ikon, baris}]
function getDaftarUntuk() {
  if (CACHE_UNTUK_) return CACHE_UNTUK_;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_UNTUK);
  const sudah = {};
  let hasil = [];
  if (sh && sh.getLastRow() >= 2) {
    hasil = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().map(function (r, i) {
      return { nama: String(r[0] || '').trim(), ikon: String(r[1] || '').trim() || IKON_UNTUK_DEFAULT, baris: i + 2 };
    }).filter(function (x) {
      const k = kunciTeks(x.nama);
      if (!k || sudah[k]) return false;
      sudah[k] = true;
      return true;
    });
  }
  if (!hasil.length) hasil = UNTUK_AWAL.map(function (x, i) { return { nama: x[0], ikon: x[1], baris: i + 2 }; });
  CACHE_UNTUK_ = hasil;
  return hasil;
}
function namaUntukList() { return getDaftarUntuk().map(function (x) { return x.nama; }); }
function rapikanNamaUntuk(s) { return String(s || '').replace(/,/g, ' ').replace(/\s+/g, ' ').trim().substring(0, 40); }

// Nama "untuk siapa" yang dipakai; kalau belum ada di daftar, otomatis ditambahkan.
function pastikanUntuk(nama, ikon) {
  nama = rapikanNamaUntuk(nama);
  if (!nama) throw new Error('Isi untuk siapa.');
  if (kunciTeks(nama) === kunciTeks(BELUM_DIATUR)) throw new Error('Nama "' + BELUM_DIATUR + '" tidak bisa dipakai.');
  const ada = getDaftarUntuk().filter(function (x) { return kunciTeks(x.nama) === kunciTeks(nama); })[0];
  if (ada) return ada.nama;
  const sh = ambilSheetUntuk();
  sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, 1, 2).setValues([[nama, String(ikon || '').trim() || IKON_UNTUK_DEFAULT]]);
  CACHE_UNTUK_ = null;
  return nama;
}

// Kolom "Untuk" di Budget Rinci (G) dan Item Transaksi (H).
function kolomUntuk() {
  return [[ambilSheetBudgetRinci(), 7], [ambilItemTransaksiSheet(), 8]].filter(function (x) { return x[0].getLastRow() >= 2; })
    .map(function (x) { return x[0].getRange(2, x[1], x[0].getLastRow() - 1, 1); });
}
function gantiUntukDiData(lama, baru) {
  let n = 0;
  kolomUntuk().forEach(function (rng) {
    let ubah = false;
    const v = rng.getValues().map(function (r) {
      if (kunciTeks(r[0]) !== kunciTeks(lama)) return r;
      ubah = true; n++;
      return [baru];
    });
    if (ubah) rng.setValues(v);
  });
  return n;
}

/** Daftar untuk halaman "Atur nama": [{nama, ikon, dipakai}] */
function getKelolaUntuk() {
  const pakai = {};
  kolomUntuk().forEach(function (rng) {
    rng.getValues().forEach(function (r) { const k = kunciTeks(r[0]); if (k) pakai[k] = (pakai[k] || 0) + 1; });
  });
  return getDaftarUntuk().map(function (x) { return { nama: x.nama, ikon: x.ikon, dipakai: pakai[kunciTeks(x.nama)] || 0 }; });
}

/** Tambah (lama kosong) atau ubah nama/ikon. Data budget & transaksi lama ikut berganti nama. */
function simpanUntuk(data) {
  data = data || {};
  const nama = rapikanNamaUntuk(data.nama), lama = String(data.lama || '').trim();
  if (!nama) throw new Error('Nama wajib diisi.');
  if (kunciTeks(nama) === kunciTeks(BELUM_DIATUR)) throw new Error('Nama itu tidak bisa dipakai.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ambilSheetUntuk();
    CACHE_UNTUK_ = null;
    const list = getDaftarUntuk();
    if (list.some(function (x) { return kunciTeks(x.nama) === kunciTeks(nama) && kunciTeks(x.nama) !== kunciTeks(lama); })) {
      throw new Error('"' + nama + '" sudah ada di daftar.');
    }
    if (!lama) {
      pastikanUntuk(nama, data.ikon);
    } else {
      const x = list.filter(function (y) { return kunciTeks(y.nama) === kunciTeks(lama); })[0];
      if (!x) throw new Error('"' + lama + '" tidak ditemukan. Silakan muat ulang.');
      if (x.nama !== nama) gantiUntukDiData(x.nama, nama);
      sh.getRange(x.baris, 1, 1, 2).setValues([[nama, String(data.ikon || '').trim() || x.ikon]]);
    }
    CACHE_UNTUK_ = null;
    return { success: true, nama: nama, daftar: getKelolaUntuk(), pengaturan: getPengaturanBudget() };
  } finally {
    lock.releaseLock();
  }
}

/** Hapus dari daftar. Kalau masih dipakai, datanya dipindah ke nama lain (pindahKe). */
function hapusUntuk(nama, pindahKe) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ambilSheetUntuk();
    CACHE_UNTUK_ = null;
    const list = getKelolaUntuk();
    const x = list.filter(function (y) { return kunciTeks(y.nama) === kunciTeks(nama); })[0];
    if (!x) throw new Error('"' + nama + '" tidak ditemukan. Silakan muat ulang.');
    if (list.length <= 1) throw new Error('Minimal harus ada satu nama.');
    if (x.dipakai) {
      const ke = list.filter(function (y) { return kunciTeks(y.nama) === kunciTeks(pindahKe) && y.nama !== x.nama; })[0];
      if (!ke) throw new Error('"' + x.nama + '" masih dipakai di ' + x.dipakai + ' data. Pilih dulu mau dipindah ke siapa.');
      gantiUntukDiData(x.nama, ke.nama);
    }
    const baris = getDaftarUntuk().filter(function (y) { return y.nama === x.nama; })[0].baris;
    sh.deleteRow(baris);
    CACHE_UNTUK_ = null;
    return { success: true, daftar: getKelolaUntuk(), pengaturan: getPengaturanBudget() };
  } finally {
    lock.releaseLock();
  }
}

// ============ SHEET ============
function ambilSheetBudgetRinci() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_BUDGET_RINCI);
  if (!sh) {
    sh = ss.insertSheet(SHEET_BUDGET_RINCI);
    sh.getRange(1, 1, 1, HEADER_BUDGET_RINCI.length).setValues([HEADER_BUDGET_RINCI])
      .setFontWeight('bold').setBackground('#4f46e5').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@');   // periode disimpan sebagai teks, bukan tanggal
    sh.getRange('E:E').setNumberFormat('#,##0');
  }
  return sh;
}

function bacaBudgetRinci() {
  const sh = ambilSheetBudgetRinci();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const nilai = sh.getRange(2, 1, last - 1, HEADER_BUDGET_RINCI.length).getValues();
  // Baris yang diketik langsung di Google Sheet (tanpa ID) otomatis diberi ID supaya ikut terbaca.
  nilai.forEach(function (r, i) {
    if (String(r[0] || '').trim() || !String(r[2] || '').trim() || !String(r[3] || '').trim() || !/^\d{4}-\d{2}$/.test(normalisasiBulanKey(r[1]))) return;
    r[0] = 'BR' + Utilities.getUuid().slice(0, 6).toUpperCase();
    sh.getRange(i + 2, 1).setValue(r[0]);
  });
  return nilai
    .map(function (r, i) {
      return {
        baris: i + 2,
        id: String(r[0] || '').trim(),
        periode: normalisasiBulanKey(r[1]),
        kategori: String(r[2] || '').trim(),
        sub: String(r[3] || '').trim(),
        budget: angkaBudget(r[4]),
        kosong: String(r[4] == null ? '' : r[4]).trim() === '',   // nominal belum diisi (beda dengan sengaja Rp0)
        dompet: String(r[5] || '').trim() || BELUM_DIATUR,
        untuk: String(r[6] || '').trim() || BELUM_DIATUR,
        catatan: String(r[7] || '').trim()
      };
    })
    .filter(function (x) { return x.id && x.kategori && x.sub && /^\d{4}-\d{2}$/.test(x.periode); });
}

// ============ PENGATURAN & DAFTAR SUB ============
function getPengaturanBudget() {
  const daftar = getDaftarUntuk(), ikon = {};
  daftar.forEach(function (x) { ikon[x.nama] = x.ikon; });
  return {
    dompet: DOMPET_LIST, bagi: DOMPET_BAGI, untuk: daftar.map(function (x) { return x.nama; }), ikonUntuk: ikon,
    belum: BELUM_DIATUR, kategoriKeluar: getKategoriList('Keluar')
  };
}

/** Semua data yang dibutuhkan halaman Form, dalam satu kali panggil. */
function getDataForm() {
  return { masuk: getKategoriList('Masuk'), keluar: getKategoriList('Keluar'), petaSub: getDaftarSubKategori(), pengaturan: getPengaturanBudget() };
}

/** Tambah sub-kategori langsung dari form transaksi (masuk ke budget periode tanggal transaksi itu). */
function tambahSubDariTransaksi(data) {
  data = data || {};
  const tgl = /^\d{4}-\d{2}-\d{2}$/.test(String(data.tanggal || '')) ? parseTanggalStr(data.tanggal) : new Date();
  const hasil = simpanBudgetRinci({
    periode: bulanKeyDariTanggalCutoff(tgl), kategori: data.kategori, sub: data.sub, budget: data.budget || '',
    dompet: data.dompet, untuk: data.untuk, catatan: ''
  });
  return { success: true, kategori: hasil.kategori, sub: hasil.sub, petaSub: getDaftarSubKategori(), pengaturan: getPengaturanBudget() };
}

/**
 * Daftar sub-kategori per kategori (dari semua periode, yang terbaru diutamakan).
 * Return: { 'Anak': [{nama, dompet, untuk}], ... }
 */
function getDaftarSubKategori() {
  const rows = bacaBudgetRinci().sort(function (a, b) { return a.periode < b.periode ? 1 : (a.periode > b.periode ? -1 : a.baris - b.baris); });
  const hasil = {}, sudah = {};
  rows.forEach(function (r) {
    const k = kunciTeks(r.kategori) + '|' + kunciTeks(r.sub);
    if (sudah[k]) return;
    sudah[k] = true;
    if (!hasil[r.kategori]) hasil[r.kategori] = [];
    hasil[r.kategori].push({ nama: r.sub, dompet: r.dompet, untuk: r.untuk });
  });
  Object.keys(hasil).forEach(function (k) {
    hasil[k].sort(function (a, b) { return a.nama.localeCompare(b.nama); });
  });
  return hasil;
}

// ============ EDITOR BUDGET (dashboard) ============
function getBudgetEditor(periode) {
  if (!/^\d{4}-\d{2}$/.test(String(periode || ''))) periode = bulanKeyDariTanggalCutoff(new Date());
  const semua = bacaBudgetRinci();
  const rinci = semua.filter(function (r) { return r.periode === periode; });
  const katRinci = {};
  rinci.forEach(function (r) { if (!r.kosong) katRinci[kunciTeks(r.kategori)] = true; });
  const legacy = getBudgetBulan(periode).filter(function (b) { return !katRinci[kunciTeks(b.kategori)] && angkaBudget(b.budget) > 0; });
  const lalu = periodeSebelumnya(periode);
  const r = rentangPeriodeBudget(periode);
  return {
    periode: periode,
    nama: namaPeriode(periode),
    rentang: rentangTeksId(r.start, r.end),
    items: rinci.map(function (x) {
      return { id: x.id, kategori: x.kategori, sub: x.sub, budget: x.budget, kosong: x.kosong, dompet: x.dompet, untuk: x.untuk, catatan: x.catatan };
    }),
    legacy: legacy.map(function (b) { return { kategori: b.kategori, budget: angkaBudget(b.budget) }; }),
    periodeLalu: lalu,
    namaPeriodeLalu: namaPeriode(lalu),
    jumlahLalu: semua.filter(function (x) { return x.periode === lalu; }).length,
    saranSub: getDaftarSubKategori(),
    pengaturan: getPengaturanBudget()
  };
}

// Memastikan kategori pengeluaran ada di sheet Kategori (kolom B). Return nama yang dipakai.
function pastikanKategoriKeluar(nama) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_KATEGORI);
  if (!sh) {
    sh = ss.insertSheet(SHEET_KATEGORI);
    sh.appendRow(['Kategori Pemasukan', 'Kategori Pengeluaran']);
  }
  const last = Math.max(sh.getLastRow(), 1);
  const kolom = sh.getRange(1, 2, last, 1).getValues();
  let barisKosong = -1;
  for (let i = 1; i < kolom.length; i++) {
    const v = String(kolom[i][0] || '').trim();
    if (kunciTeks(v) === kunciTeks(nama)) return v;
    if (!v && barisKosong === -1) barisKosong = i + 1;
  }
  sh.getRange(barisKosong === -1 ? last + 1 : barisKosong, 2).setValue(nama);
  return nama;
}

/**
 * Tambah / ubah satu sub-kategori budget.
 * data = { id? , periode, kategori, sub, budget, dompet, untuk, catatan }
 * Mengubah "kategori" = memindahkan sub ke kategori lain. Kategori baru otomatis ditambahkan.
 */
function simpanBudgetRinci(data) {
  data = data || {};
  const periode = normalisasiBulanKey(data.periode);
  if (!/^\d{4}-\d{2}$/.test(periode)) throw new Error('Periode tidak valid.');
  let kategori = String(data.kategori || '').trim().replace(/,/g, ' ');
  if (!kategori) throw new Error('Kategori wajib diisi.');
  const sub = String(data.sub || '').trim().replace(/,/g, ' ').replace(/\s+/g, ' ');
  if (!sub) throw new Error('Nama sub-kategori wajib diisi.');
  const budgetKosong = data.budget === '' || data.budget == null;
  const budget = budgetKosong ? 0 : Math.round(Number(data.budget));
  if (isNaN(budget) || budget < 0) throw new Error('Nominal budget tidak valid.');
  const dompet = String(data.dompet || '').trim();
  if (DOMPET_LIST.indexOf(dompet) === -1 && dompet !== DOMPET_BAGI) throw new Error('Pilih dompet: ' + DOMPET_LIST.join(', ') + ' atau ' + DOMPET_BAGI + '.');
  let untuk = String(data.untuk || '').trim();
  if (!untuk) throw new Error('Pilih untuk siapa.');
  const catatan = String(data.catatan || '').trim();

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    kategori = pastikanKategoriKeluar(kategori);
    const sh = ambilSheetBudgetRinci();
    const rows = bacaBudgetRinci();
    const id = String(data.id || '').trim();
    const dobel = rows.filter(function (r) {
      return r.periode === periode && kunciTeks(r.kategori) === kunciTeks(kategori) && kunciTeks(r.sub) === kunciTeks(sub) && r.id !== id;
    })[0];
    if (dobel) throw new Error('Sub-kategori "' + sub + '" sudah ada di kategori ' + kategori + ' pada periode ini.');

    untuk = pastikanUntuk(untuk);   // nama baru otomatis masuk daftar
    const nilai = [periode, kategori, sub, budgetKosong ? '' : budget, dompet, untuk, catatan];
    if (id) {
      const lama = rows.filter(function (r) { return r.id === id; })[0];
      if (!lama) throw new Error('Sub-kategori tidak ditemukan (mungkin sudah dihapus). Silakan muat ulang.');
      sh.getRange(lama.baris, 2).setNumberFormat('@');
      sh.getRange(lama.baris, 2, 1, nilai.length).setValues([nilai]);
      // Ganti nama sub: transaksi di periode ini ikut berganti nama.
      if (lama.sub !== sub && kunciTeks(lama.kategori) === kunciTeks(kategori)) gantiNamaSubDiTransaksi(periode, kategori, lama.sub, sub);
      return { success: true, id: id, kategori: kategori, sub: sub };
    }
    const idBaru = 'BR' + Utilities.getUuid().slice(0, 6).toUpperCase();
    const baris = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(baris, 2).setNumberFormat('@');
    sh.getRange(baris, 1, 1, nilai.length + 1).setValues([[idBaru].concat(nilai)]);
    return { success: true, id: idBaru, kategori: kategori, sub: sub };
  } finally {
    lock.releaseLock();
  }
}

function gantiNamaSubDiTransaksi(periode, kategori, subLama, subBaru) {
  const sh = ambilItemTransaksiSheet();
  const items = ambilItemTransaksi();
  if (!items.length) return;
  const r = rentangPeriodeBudget(periode);
  let ubah = false;
  const kolom = items.map(function (it) {
    if (it.jenis === 'Keluar' && kunciTeks(it.kategori) === kunciTeks(kategori) && kunciTeks(it.sub) === kunciTeks(subLama) && dalamRentang(it.tanggal, r.start, r.end)) {
      ubah = true;
      return [subBaru];
    }
    return [it.sub];
  });
  if (ubah) sh.getRange(2, 7, kolom.length, 1).setValues(kolom);
}

function hapusBudgetRinci(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const r = bacaBudgetRinci().filter(function (x) { return x.id === String(id); })[0];
    if (!r) throw new Error('Sub-kategori tidak ditemukan. Silakan muat ulang.');
    ambilSheetBudgetRinci().deleteRow(r.baris);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

/** Menyalin rincian budget dari satu periode ke periode lain (yang sudah ada tidak ditimpa). */
function salinBudgetRinci(dari, ke) {
  dari = normalisasiBulanKey(dari); ke = normalisasiBulanKey(ke);
  if (!/^\d{4}-\d{2}$/.test(dari) || !/^\d{4}-\d{2}$/.test(ke)) throw new Error('Periode tidak valid.');
  if (dari === ke) throw new Error('Periode asal dan tujuan sama.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rows = bacaBudgetRinci();
    const asal = rows.filter(function (r) { return r.periode === dari; });
    if (!asal.length) throw new Error('Periode ' + namaPeriode(dari) + ' belum punya rincian budget.');
    const ada = {};
    rows.filter(function (r) { return r.periode === ke; }).forEach(function (r) { ada[kunciTeks(r.kategori) + '|' + kunciTeks(r.sub)] = true; });
    const baru = asal
      .filter(function (r) { return !ada[kunciTeks(r.kategori) + '|' + kunciTeks(r.sub)]; })
      .map(function (r) { return ['BR' + Utilities.getUuid().slice(0, 6).toUpperCase(), ke, r.kategori, r.sub, r.kosong ? '' : r.budget, r.dompet, r.untuk, r.catatan]; });
    if (baru.length) {
      const sh = ambilSheetBudgetRinci();
      const mulai = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(mulai, 2, baru.length, 1).setNumberFormat('@');
      sh.getRange(mulai, 1, baru.length, HEADER_BUDGET_RINCI.length).setValues(baru);
    }
    return {
      success: true, jumlah: baru.length,
      message: baru.length
        ? baru.length + ' sub-kategori disalin dari ' + namaPeriode(dari) + '.'
        : 'Semua sub-kategori ' + namaPeriode(dari) + ' sudah ada di periode ini.'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============ PENENTU DOMPET/UNTUK UNTUK ITEM TRANSAKSI ============
/**
 * Mengembalikan fungsi(item) -> { dompet, untuk, cocok } berdasarkan sub-kategori item.
 * Urutan: sub di periode transaksi -> sub yang sama di periode terbaru ->
 * kalau semua sub di kategori itu punya dompet/untuk yang sama, pakai itu -> "Belum diatur".
 * "Untuk siapa" yang diisi langsung di transaksi (it.untuk) selalu diutamakan.
 */
function buatPenentuBudget(rinciSemua) {
  const perSub = {}, perSubAkhir = {}, perKat = {}, perKatAkhir = {};
  rinciSemua.forEach(function (r) {
    const ks = kunciTeks(r.kategori) + '|' + kunciTeks(r.sub);
    perSub[r.periode + '|' + ks] = r;
    if (!perSubAkhir[ks] || perSubAkhir[ks].periode <= r.periode) perSubAkhir[ks] = r;
    const kk = r.periode + '|' + kunciTeks(r.kategori);
    if (!perKat[kk]) perKat[kk] = { periode: r.periode, kat: kunciTeks(r.kategori), dompet: {}, untuk: {} };
    perKat[kk].dompet[r.dompet] = true;
    perKat[kk].untuk[r.untuk] = true;
  });
  Object.keys(perKat).forEach(function (k) {
    const v = perKat[k];
    if (!perKatAkhir[v.kat] || perKatAkhir[v.kat].periode < v.periode) perKatAkhir[v.kat] = v;
  });
  function tunggal(obj) { const k = Object.keys(obj); return k.length === 1 ? k[0] : BELUM_DIATUR; }
  return function (it) {
    const p = dariBudget(it);
    if (it.untuk) p.untuk = it.untuk;
    return p;
  };
  function dariBudget(it) {
    const periode = bulanKeyDariTanggalCutoff(it.tanggal);
    if (it.sub) {
      const ks = kunciTeks(it.kategori) + '|' + kunciTeks(it.sub);
      const r = perSub[periode + '|' + ks] || perSubAkhir[ks];
      if (r) return { dompet: r.dompet, untuk: r.untuk, cocok: true };
    }
    const k = perKat[periode + '|' + kunciTeks(it.kategori)] || perKatAkhir[kunciTeks(it.kategori)];
    return { dompet: k ? tunggal(k.dompet) : BELUM_DIATUR, untuk: k ? tunggal(k.untuk) : BELUM_DIATUR, cocok: false };
  }
}

// ============ ANALISA BUDGET SATU PERIODE ============
function hitungAnalisaBudget(periodeKey, allItems, hariIni, rinciSemua) {
  const rentang = rentangPeriodeBudget(periodeKey);
  const items = allItems.filter(function (it) { return it.jenis === 'Keluar' && dalamRentang(it.tanggal, rentang.start, rentang.end); });
  const rinci = rinciSemua.filter(function (r) { return r.periode === periodeKey; });
  const penentu = buatPenentuBudget(rinciSemua);

  const kat = {}, urutKat = [];
  function ambilKat(nama) {
    const k = kunciTeks(nama);
    if (!kat[k]) { kat[k] = { kategori: nama, budget: 0, lama: 0, terpakai: 0, subs: [], tanpaSub: 0, dirinci: false }; urutKat.push(k); }
    return kat[k];
  }
  rinci.forEach(function (r) {
    const k = ambilKat(r.kategori);
    k.dirinci = true;
    k.subs.push({ id: r.id, nama: r.sub, budget: r.budget, kosong: r.kosong, dompet: r.dompet, untuk: r.untuk, catatan: r.catatan, terpakai: 0 });
  });
  getBudgetBulan(periodeKey).forEach(function (b) {
    const k = ambilKat(b.kategori);
    k.lama += angkaBudget(b.budget);
  });
  Object.keys(kat).forEach(function (k) {
    const totalSub = kat[k].subs.reduce(function (s, x) { return s + x.budget; }, 0);
    // Sub yang nominalnya belum diisi tidak menghapus budget kategori lama; sub yang sengaja Rp0 tetap dihitung Rp0.
    kat[k].pakaiLama = kat[k].lama > 0 && kat[k].subs.every(function (x) { return x.kosong; });
    kat[k].budget = kat[k].pakaiLama ? kat[k].lama : totalSub;
  });
  items.forEach(function (it) {
    const k = ambilKat(it.kategori);
    k.terpakai += it.harga;
    if (!it.sub) { k.tanpaSub += it.harga; return; }
    let s = k.subs.filter(function (x) { return kunciTeks(x.nama) === kunciTeks(it.sub); })[0];
    if (!s) {
      // Sub dipakai di transaksi tapi belum ada di budget periode ini: tetap tampil sebagai baris sendiri.
      const p = penentu({ tanggal: it.tanggal, kategori: it.kategori, sub: it.sub });
      s = { id: '', nama: it.sub, budget: 0, dompet: p.dompet, untuk: p.untuk, catatan: '', terpakai: 0, diluarBudget: true };
      k.subs.push(s);
    }
    s.terpakai += it.harga;
  });

  // ---- Pembagian dompet, untuk siapa, kelompok ----
  const dompet = {}, untuk = {}, kelompok = {};
  DOMPET_LIST.forEach(function (d) { dompet[d] = { nama: d, budget: 0, terpakai: 0, kelompok: {} }; });
  const urutanUntuk = namaUntukList();
  urutanUntuk.forEach(function (u) { untuk[u] = { nama: u, budget: 0, terpakai: 0 }; });
  function tambahDompet(nama, field, jumlah, kel) {
    bagiKeDompet(nama, jumlah).forEach(function (p) {
      if (!dompet[p[0]]) dompet[p[0]] = { nama: p[0], budget: 0, terpakai: 0, kelompok: {} };
      dompet[p[0]][field] += p[1];
      if (field === 'budget' && kel) dompet[p[0]].kelompok[kel] = (dompet[p[0]].kelompok[kel] || 0) + p[1];
    });
  }
  function tambahUntuk(nama, field, jumlah) {
    if (!untuk[nama]) untuk[nama] = { nama: nama, budget: 0, terpakai: 0 };
    untuk[nama][field] += jumlah;
  }
  urutKat.forEach(function (k) {
    const K = kat[k];
    const kel = kelompokKategori(K.kategori);
    if (!kelompok[kel]) kelompok[kel] = { nama: kel, budget: 0, terpakai: 0 };
    kelompok[kel].budget += K.budget;
    kelompok[kel].terpakai += K.terpakai;
    if (!K.pakaiLama) {
      K.subs.forEach(function (s) {
        tambahDompet(s.dompet, 'budget', s.budget, kel);
        tambahUntuk(s.untuk, 'budget', s.budget);
      });
    } else {
      tambahDompet(BELUM_DIATUR, 'budget', K.budget, kel);
      tambahUntuk(BELUM_DIATUR, 'budget', K.budget);
    }
  });
  // Pengeluaran: ikut isian di transaksi, lalu sub-kategorinya, lalu aturan kategorinya.
  items.forEach(function (it) {
    const p = penentu(it);
    tambahDompet(p.dompet, 'terpakai', it.harga);
    tambahUntuk(p.untuk, 'terpakai', it.harga);
  });

  // ---- Daftar kategori untuk ditampilkan ----
  const daftar = urutKat.map(function (k) { return kat[k]; })
    .filter(function (K) { return K.budget > 0 || K.terpakai > 0; })
    .map(function (K) {
      return {
        kategori: K.kategori, kelompok: kelompokKategori(K.kategori), dirinci: K.dirinci && !K.pakaiLama,
        budget: K.budget, terpakai: K.terpakai, sisa: K.budget - K.terpakai,
        persen: K.budget > 0 ? Math.round(K.terpakai / K.budget * 100) : 0,
        tanpaBudget: K.budget === 0,
        terpakaiTanpaSub: K.tanpaSub,
        subs: K.subs
          .filter(function (s) { return s.budget > 0 || s.terpakai > 0; })
          .sort(function (a, b) { return b.budget - a.budget || b.terpakai - a.terpakai; })
          .map(function (s) {
            return Object.assign({}, s, { sisa: s.budget - s.terpakai, persen: s.budget > 0 ? Math.round(s.terpakai / s.budget * 100) : 0 });
          })
      };
    });

  // ---- Konsentrasi: pos (sub-kategori / kategori tanpa rincian) terbesar ----
  const pos = [];
  urutKat.map(function (k) { return kat[k]; }).forEach(function (K) {
    if (!K.pakaiLama) K.subs.forEach(function (s) { if (s.budget > 0) pos.push({ nama: s.nama, kategori: K.kategori, budget: s.budget, terpakai: s.terpakai, dompet: s.dompet, untuk: s.untuk }); });
    else if (K.budget > 0) pos.push({ nama: K.kategori, kategori: K.kategori, budget: K.budget, terpakai: K.terpakai, dompet: BELUM_DIATUR, untuk: BELUM_DIATUR, kategoriSaja: true });
  });
  pos.sort(function (a, b) { return b.budget - a.budget; });
  const totalBudget = daftar.reduce(function (s, K) { return s + K.budget; }, 0);
  const totalTerpakai = daftar.reduce(function (s, K) { return s + K.terpakai; }, 0);
  let kumulatif = 0, n80 = 0;
  for (let i = 0; i < pos.length; i++) {
    kumulatif += pos[i].budget;
    n80 = i + 1;
    if (totalBudget > 0 && kumulatif / totalBudget >= 0.8) break;
  }
  const top = pos.slice(0, 6).map(function (p) { return Object.assign({}, p, { persen: totalBudget > 0 ? p.budget / totalBudget * 100 : 0 }); });

  const sisaHari = (hariIni.getTime() >= rentang.start.getTime() && hariIni.getTime() <= rentang.end.getTime())
    ? selisihHari(hariIni, rentang.end) + 1 : 0;

  function keDaftar(map, urutan) {
    return Object.keys(map).map(function (k) { return map[k]; })
      .filter(function (x) { return x.budget > 0 || x.terpakai > 0 || DOMPET_LIST.indexOf(x.nama) > -1; })
      .sort(function (a, b) {
        const ia = urutan.indexOf(a.nama), ib = urutan.indexOf(b.nama);
        return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
      })
      .map(function (x) {
        const o = { nama: x.nama, budget: Math.round(x.budget), terpakai: Math.round(x.terpakai), sisa: Math.round(x.budget - x.terpakai) };
        if (x.kelompok) {
          o.kelompok = Object.keys(x.kelompok).map(function (n) { return { nama: n, budget: Math.round(x.kelompok[n]) }; })
            .filter(function (g) { return g.budget > 0; })
            .sort(function (a, b) { return URUTAN_KELOMPOK.indexOf(a.nama) - URUTAN_KELOMPOK.indexOf(b.nama); });
        }
        return o;
      });
  }

  return {
    budget: daftar,
    total: { budget: totalBudget, terpakai: totalTerpakai, sisa: totalBudget - totalTerpakai, sisaHari: sisaHari,
      hariTotal: selisihHari(rentang.start, rentang.end) + 1 },
    dompet: keDaftar(dompet, DOMPET_LIST.concat([BELUM_DIATUR])),
    untuk: keDaftar(untuk, urutanUntuk.concat([BELUM_DIATUR])).filter(function (x) { return x.budget > 0 || x.terpakai > 0; }),
    kelompok: keDaftar(kelompok, URUTAN_KELOMPOK).filter(function (x) { return x.budget > 0 || x.terpakai > 0; }),
    konsentrasi: { top: top, jumlahPos: pos.length, pos80: n80 },
    adaRincian: rinci.length > 0
  };
}

// ============ REALISASI PER SUB / UNTUK / DOMPET (rentang dashboard) ============
function hitungRealisasiGrup(itemsKeluar, penentu) {
  const sub = {}, untuk = {}, dompet = {};
  itemsKeluar.forEach(function (it) {
    const kSub = it.kategori + '\u0001' + (it.sub || '');
    if (!sub[kSub]) sub[kSub] = { kunci: kSub, kategori: it.kategori, sub: it.sub || '', jumlah: 0 };
    sub[kSub].jumlah += it.harga;
    const p = penentu(it);
    untuk[p.untuk] = (untuk[p.untuk] || 0) + it.harga;
    bagiKeDompet(p.dompet, it.harga).forEach(function (x) { dompet[x[0]] = (dompet[x[0]] || 0) + x[1]; });
  });
  function urut(map) {
    return Object.keys(map).map(function (k) { return { kunci: k, label: k, jumlah: Math.round(map[k]) }; })
      .filter(function (x) { return x.jumlah !== 0; })
      .sort(function (a, b) { return b.jumlah - a.jumlah; });
  }
  return {
    perSub: Object.keys(sub).map(function (k) { return sub[k]; })
      .sort(function (a, b) { return b.jumlah - a.jumlah; })
      .map(function (x) { return { kunci: x.kunci, label: x.sub || (x.kategori + ' (tanpa sub)'), kategori: x.kategori, sub: x.sub, jumlah: x.jumlah }; }),
    perUntuk: urut(untuk),
    perDompet: urut(dompet)
  };
}

/**
 * Rincian item untuk satu grup.
 * dimensi: 'kategori' | 'sub' | 'untuk' | 'dompet'
 * nilai: nama kategori / kunci sub ("Kategori\u0001Sub") / nama untuk / nama dompet
 */
function getRincianItemGrup(dimensi, nilai, opsi, jenis) {
  jenis = jenis === 'Masuk' ? 'Masuk' : 'Keluar';
  const rentang = rentangDariOpsi(opsi);
  const penentu = buatPenentuBudget(bacaBudgetRinci());
  const hasil = [];
  ambilItemTransaksi().forEach(function (it) {
    if (it.jenis !== jenis || !dalamRentang(it.tanggal, rentang.start, rentang.end)) return;
    let harga = it.harga, catatan = '';
    if (dimensi === 'kategori') {
      if (String(it.kategori) !== String(nilai)) return;
    } else if (dimensi === 'sub') {
      const p = String(nilai).split('\u0001');
      if (kunciTeks(it.kategori) !== kunciTeks(p[0]) || kunciTeks(it.sub) !== kunciTeks(p[1] || '')) return;
    } else if (dimensi === 'untuk') {
      if (penentu(it).untuk !== nilai) return;
    } else if (dimensi === 'dompet') {
      const d = penentu(it).dompet;
      if (d === DOMPET_BAGI && DOMPET_LIST.indexOf(nilai) > -1) { harga = it.harga / DOMPET_LIST.length; catatan = '½ dari ' + formatRupiah(it.harga); }
      else if (d !== nilai) return;
    } else {
      throw new Error('Dimensi tidak dikenal.');
    }
    hasil.push({ idTransaksi: it.idTransaksi, nama: it.nama, sub: it.sub, kategori: it.kategori, harga: Math.round(harga), catatan: catatan, waktu: it.tanggal.getTime(), tanggal: tglId(it.tanggal) });
  });
  hasil.sort(function (a, b) { return b.waktu - a.waktu; });
  return hasil;
}
