/*************************************************************
 * MODUL INVESTASI v4 (multi akun, alokasi langsung, penarikan tabungan
 * + pencatatan otomatis ke sheet Transaksi sebagai pemasukan)
 * - Dana investasi = total item kategori "Tabungan" (jenis Keluar) di sheet Item Transaksi.
 * - Dana tersedia = total Tabungan - total modal seluruh akun - total penarikan.
 * - Penarikan dicatat di sheet "Penarikan Tabungan" dan (opsional) otomatis
 *   dibuat sebagai transaksi Masuk kategori "Penarikan Tabungan".
 * - Setiap akun (mis. Keluarga, Anak) punya daftar aset sendiri.
 * - Alokasi: pilih akun + aset + nominal (boleh banyak baris).
 * - Harga live: Yahoo Finance (saham, emas, kripto, valas) atau manual.
 *************************************************************/

const SHEET_AKUN_INV      = 'Akun Investasi';
const SHEET_ASET          = 'Aset Investasi';
const SHEET_RIWAYAT_INV   = 'Riwayat Investasi';
const SHEET_TARIK         = 'Penarikan Tabungan';
const KATEGORI_TABUNGAN   = 'Tabungan';
const KATEGORI_MASUK_TARIK = 'Penarikan Tabungan';
const CACHE_HARGA_DETIK   = 300; // harga di-cache 5 menit

const HEADER_AKUN = ['ID', 'Nama', 'Ikon'];
// Kolom H (Porsi) sudah tidak dipakai, dipertahankan agar sheet lama tetap kompatibel.
const HEADER_ASET = ['Kode', 'Nama', 'Tipe', 'Sumber', 'Simbol', 'Faktor', 'Harga Manual', 'Porsi (%)', 'Unit', 'Modal (Rp)', 'Premi Beli (%)', 'Spread Jual (%)', 'Akun'];
const HEADER_RIWAYAT_INV = ['ID', 'Tanggal', 'Kode', 'Nominal (Rp)', 'Harga/Unit', 'Unit', 'Akun', 'Jenis'];
const HEADER_TARIK = ['ID', 'Tanggal', 'Nominal (Rp)', 'Keterangan', 'Dicatat Pada', 'ID Transaksi'];

const AKUN_DEFAULT = [
  ['KELUARGA', 'Investasi Keluarga', '👨‍👩‍👧'],
  ['ANAK', 'Investasi Anak', '🧸']
];

// Contoh aset awal (masuk ke akun KELUARGA). Ubah/tambah dari dashboard.
const ASET_DEFAULT = [
  ['EMAS', 'Emas Pluang (per gram)', 'Emas',      'yahoo',  'GC=F',    1 / 31.1035, '',   0, 0, 0, 0, 3.3, 'KELUARGA'],
  ['BBCA', 'Bank BCA (BBCA)',        'Saham',     'yahoo',  'BBCA.JK', 1,           '',   0, 0, 0, 0, 0,   'KELUARGA'],
  ['BTC',  'Bitcoin',                'Kripto',    'yahoo',  'BTC-USD', 1,           '',   0, 0, 0, 0, 0,   'KELUARGA'],
  ['RDPU', 'Reksadana Pasar Uang',   'Reksadana', 'manual', '',        1,           1000, 0, 0, 0, 0, 0,   'KELUARGA']
];

// ============ SETUP ============
function setupInvestasi() {
  ambilSheetAkun();
  ambilSheetAset();
  ambilSheetRiwayatInv();
  ambilSheetTarik();
  SpreadsheetApp.getUi().alert(
    'Setup investasi selesai!\n\n' +
    'Sheet "' + SHEET_AKUN_INV + '", "' + SHEET_ASET + '", "' + SHEET_RIWAYAT_INV + '", dan "' + SHEET_TARIK + '" siap dipakai.\n' +
    'Aset lama otomatis masuk ke akun pertama (Investasi Keluarga).\n' +
    'Penarikan dana otomatis tercatat sebagai pemasukan di sheet Transaksi.\n' +
    'Buka halaman ?page=investasi pada link web app untuk mengelola akun, aset, alokasi, dan penarikan dana.'
  );
}

function pastikanKolom(sh, jumlah) {
  const max = sh.getMaxColumns();
  if (max < jumlah) sh.insertColumnsAfter(max, jumlah - max);
}

function ambilSheetAkun() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_AKUN_INV);
  if (!sh) {
    sh = ss.insertSheet(SHEET_AKUN_INV);
    sh.getRange(1, 1, 1, HEADER_AKUN.length).setValues([HEADER_AKUN])
      .setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, AKUN_DEFAULT.length, 3).setValues(AKUN_DEFAULT);
    sh.autoResizeColumns(1, 3);
  }
  return sh;
}

function bacaAkun() {
  const sh = ambilSheetAkun();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 3).getValues()
    .map(function (r, i) {
      return { baris: i + 2, id: String(r[0] || '').trim(), nama: String(r[1] || '').trim(), ikon: String(r[2] || '💼').trim() };
    })
    .filter(function (a) { return a.id; });
}

function idAkunDefault() {
  const l = bacaAkun();
  return l.length ? l[0].id : 'KELUARGA';
}

function ambilSheetAset() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ambilSheetAkun();
  let sh = ss.getSheetByName(SHEET_ASET);
  if (!sh) {
    sh = ss.insertSheet(SHEET_ASET);
    pastikanKolom(sh, HEADER_ASET.length);
    sh.getRange(1, 1, 1, HEADER_ASET.length).setValues([HEADER_ASET])
      .setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, ASET_DEFAULT.length, HEADER_ASET.length).setValues(ASET_DEFAULT);
    sh.autoResizeColumns(1, HEADER_ASET.length);
    return sh;
  }
  // Migrasi sheet lama: pastikan kolom & header K, L, M ada.
  pastikanKolom(sh, HEADER_ASET.length);
  if (String(sh.getRange(1, 11).getValue() || '').trim() !== HEADER_ASET[10] ||
      String(sh.getRange(1, 12).getValue() || '').trim() !== HEADER_ASET[11] ||
      String(sh.getRange(1, 13).getValue() || '').trim() !== HEADER_ASET[12]) {
    sh.getRange(1, 11, 1, 3).setValues([[HEADER_ASET[10], HEADER_ASET[11], HEADER_ASET[12]]])
      .setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
  // Baris tanpa akun -> masuk akun pertama.
  const last = sh.getLastRow();
  if (last >= 2) {
    const col = sh.getRange(2, 13, last - 1, 1).getValues();
    const def = idAkunDefault();
    let ubah = false;
    col.forEach(function (r) {
      if (!String(r[0] || '').trim()) { r[0] = def; ubah = true; }
    });
    if (ubah) sh.getRange(2, 13, last - 1, 1).setValues(col);
  }
  return sh;
}

function ambilSheetRiwayatInv() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_RIWAYAT_INV);
  if (!sh) {
    sh = ss.insertSheet(SHEET_RIWAYAT_INV);
    pastikanKolom(sh, HEADER_RIWAYAT_INV.length);
    sh.getRange(1, 1, 1, HEADER_RIWAYAT_INV.length).setValues([HEADER_RIWAYAT_INV])
      .setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    return sh;
  }
  pastikanKolom(sh, HEADER_RIWAYAT_INV.length);
  if (String(sh.getRange(1, 7).getValue() || '').trim() !== 'Akun' ||
      String(sh.getRange(1, 8).getValue() || '').trim() !== 'Jenis') {
    sh.getRange(1, 7, 1, 2).setValues([['Akun', 'Jenis']])
      .setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
  return sh;
}

function ambilSheetTarik() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_TARIK);
  if (!sh) {
    sh = ss.insertSheet(SHEET_TARIK);
    pastikanKolom(sh, HEADER_TARIK.length);
    sh.getRange(1, 1, 1, HEADER_TARIK.length).setValues([HEADER_TARIK])
      .setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, HEADER_TARIK.length);
    return sh;
  }
  // Migrasi sheet lama (v3): tambahkan kolom F "ID Transaksi".
  pastikanKolom(sh, HEADER_TARIK.length);
  if (String(sh.getRange(1, 6).getValue() || '').trim() !== HEADER_TARIK[5]) {
    sh.getRange(1, 6).setValue(HEADER_TARIK[5])
      .setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
  return sh;
}

// ============ NAVIGASI ============
function getLinkNavigasi() {
  const base = ScriptApp.getService().getUrl();
  const key = PropertiesService.getScriptProperties().getProperty(DASHBOARD_KEY_PROP);
  const suffix = key ? '&key=' + encodeURIComponent(key) : '';
  return {
    form: base,
    dashboard: base + '?page=dashboard' + suffix,
    investasi: base + '?page=investasi' + suffix
  };
}

// ============ BACA ASET ============
function bacaAset() {
  const sh = ambilSheetAset();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const data = sh.getRange(2, 1, last - 1, HEADER_ASET.length).getValues();
  return data
    .map(function (r, i) {
      return {
        baris: i + 2,
        kode: String(r[0] || '').trim(),
        nama: String(r[1] || '').trim(),
        tipe: String(r[2] || 'Lainnya').trim(),
        sumber: String(r[3] || 'manual').trim().toLowerCase(),
        simbol: String(r[4] || '').trim(),
        faktor: Number(r[5]) || 1,
        hargaManual: Number(r[6]) || 0,
        unit: Number(r[8]) || 0,
        modal: Number(r[9]) || 0,
        premi: Number(r[10]) || 0,
        spread: Number(r[11]) || 0,
        akun: String(r[12] || '').trim()
      };
    })
    .filter(function (a) { return a.kode; });
}

// ============ HARGA LIVE ============
function ambilHargaYahoo(symbols) {
  const cache = CacheService.getScriptCache();
  const hasil = {};
  const perluFetch = [];

  symbols.forEach(function (s) {
    const c = cache.get('yf_' + s);
    if (c) hasil[s] = JSON.parse(c); else perluFetch.push(s);
  });

  if (perluFetch.length) {
    const reqs = perluFetch.map(function (s) {
      return {
        url: 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(s) + '?interval=1d&range=1d',
        muteHttpExceptions: true,
        headers: { 'User-Agent': 'Mozilla/5.0' }
      };
    });
    let res = [];
    try {
      res = UrlFetchApp.fetchAll(reqs);
    } catch (e) {
      perluFetch.forEach(function (s) { hasil[s] = { error: 'Gagal terhubung ke sumber harga' }; });
      return hasil;
    }
    res.forEach(function (r, i) {
      const s = perluFetch[i];
      try {
        if (r.getResponseCode() !== 200) throw new Error('status ' + r.getResponseCode());
        const meta = JSON.parse(r.getContentText()).chart.result[0].meta;
        const o = {
          harga: Number(meta.regularMarketPrice),
          mata: meta.currency,
          prev: Number(meta.chartPreviousClose) || 0
        };
        if (!o.harga) throw new Error('harga kosong');
        hasil[s] = o;
        cache.put('yf_' + s, JSON.stringify(o), CACHE_HARGA_DETIK);
      } catch (err) {
        hasil[s] = { error: 'Simbol "' + s + '" tidak ditemukan / gagal dimuat' };
      }
    });
  }
  return hasil;
}

function ambilHargaUntuk(asetList) {
  const symbols = [];
  asetList.forEach(function (a) {
    if (a.sumber === 'yahoo' && a.simbol && symbols.indexOf(a.simbol) === -1) symbols.push(a.simbol);
  });
  if (symbols.length && symbols.indexOf('USDIDR=X') === -1) symbols.push('USDIDR=X');
  const yf = symbols.length ? ambilHargaYahoo(symbols) : {};
  const kurs = yf['USDIDR=X'] && !yf['USDIDR=X'].error ? yf['USDIDR=X'].harga : 0;
  return { yf: yf, kurs: kurs };
}

// Mengembalikan { harga (Rp per unit), perubahan (desimal) } atau { error }
function hitungHargaIDR(a, yf, kurs) {
  if (a.sumber === 'manual') {
    return a.hargaManual > 0 ? { harga: a.hargaManual, perubahan: 0 } : { error: 'Harga manual belum diisi' };
  }
  const p = yf[a.simbol];
  if (!p || p.error) return { error: (p && p.error) || 'Harga tidak tersedia' };
  let pengali;
  if (p.mata === 'IDR') pengali = 1;
  else if (p.mata === 'USD') {
    if (!kurs) return { error: 'Kurs USD/IDR tidak tersedia' };
    pengali = kurs;
  } else return { error: 'Mata uang ' + p.mata + ' belum didukung' };

  return {
    harga: p.harga * pengali * a.faktor,
    perubahan: p.prev > 0 ? (p.harga / p.prev - 1) : 0
  };
}

function infoAset(a, yf, kurs) {
  const h = hitungHargaIDR(a, yf, kurs);
  const hargaDasar = h.error ? 0 : h.harga;
  const harga = hargaDasar * (1 + a.premi / 100);   // harga beli
  const hargaJual = harga * (1 - a.spread / 100);   // harga jual/buyback
  const nilai = h.error ? a.modal : a.unit * hargaJual;
  return {
    akun: a.akun, kode: a.kode, nama: a.nama, tipe: a.tipe, sumber: a.sumber, simbol: a.simbol,
    faktor: a.faktor, hargaManual: a.hargaManual,
    unit: a.unit, modal: a.modal, premi: a.premi, spread: a.spread,
    hargaDasar: hargaDasar, harga: harga, hargaJual: hargaJual, nilai: nilai,
    pl: nilai - a.modal,
    plPersen: a.modal > 0 ? (nilai - a.modal) / a.modal * 100 : 0,
    perubahanHari: (h.perubahan || 0) * 100,
    error: h.error || ''
  };
}

// ============ DANA TABUNGAN: TOTAL, DITARIK, TERSEDIA ============
function hitungTotalTabungan() {
  return ambilItemTransaksi()
    .filter(function (it) {
      return it.jenis === 'Keluar' && String(it.kategori).toLowerCase() === KATEGORI_TABUNGAN.toLowerCase();
    })
    .reduce(function (s, it) { return s + it.harga; }, 0);
}

function hitungTotalPenarikan() {
  const sh = ambilSheetTarik();
  const last = sh.getLastRow();
  if (last < 2) return 0;
  return sh.getRange(2, 3, last - 1, 1).getValues()
    .reduce(function (s, r) { return s + (Number(r[0]) || 0); }, 0);
}

// Dana tersedia = total Tabungan - modal semua akun - total penarikan.
function hitungTersedia(semuaAset) {
  const aset = semuaAset || bacaAset();
  const totalModal = aset.reduce(function (s, a) { return s + a.modal; }, 0);
  return hitungTotalTabungan() - totalModal - hitungTotalPenarikan();
}

// ============ DATA DASHBOARD INVESTASI ============
function getInvestasiData() {
  const tz = Session.getScriptTimeZone();
  const akunList = bacaAkun();
  const aset = bacaAset();
  const harga = ambilHargaUntuk(aset);

  let totalNilai = 0, totalModal = 0;
  const akunOut = akunList.map(function (ak) {
    const daftar = aset
      .filter(function (a) { return a.akun === ak.id; })
      .map(function (a) { return infoAset(a, harga.yf, harga.kurs); });
    const nilai = daftar.reduce(function (s, a) { return s + a.nilai; }, 0);
    const modal = daftar.reduce(function (s, a) { return s + a.modal; }, 0);
    totalNilai += nilai;
    return {
      id: ak.id, nama: ak.nama, ikon: ak.ikon,
      nilai: nilai, modal: modal, pl: nilai - modal,
      plPersen: modal > 0 ? (nilai - modal) / modal * 100 : 0,
      aset: daftar
    };
  });
  // Modal dihitung dari SEMUA aset (termasuk yang akunnya tak dikenal) agar dana tersedia akurat.
  aset.forEach(function (a) { totalModal += a.modal; });

  const totalTabungan = hitungTotalTabungan();
  const totalDitarik = hitungTotalPenarikan();
  return {
    totalTabungan: totalTabungan,
    totalModal: totalModal,
    totalDitarik: totalDitarik,
    tersedia: totalTabungan - totalModal - totalDitarik,
    totalNilai: totalNilai,
    totalPL: totalNilai - totalModal,
    kurs: harga.kurs,
    akun: akunOut,
    diperbarui: Utilities.formatDate(new Date(), tz, 'dd MMM yyyy HH:mm')
  };
}

function getRiwayatInvestasi(akunId) {
  const tz = Session.getScriptTimeZone();
  const sh = ambilSheetRiwayatInv();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const def = idAkunDefault();
  const akunMap = {};
  bacaAkun().forEach(function (a) { akunMap[a.id] = a.nama; });
  const namaAset = {};
  bacaAset().forEach(function (a) { namaAset[a.akun + '|' + a.kode] = a.nama; });

  const data = sh.getRange(2, 1, last - 1, HEADER_RIWAYAT_INV.length).getValues();
  const rows = data.map(function (r) {
    const akun = String(r[6] || '').trim() || def;
    return {
      waktu: (r[1] instanceof Date) ? r[1].getTime() : 0,
      tanggal: (r[1] instanceof Date) ? Utilities.formatDate(r[1], tz, 'dd MMM yyyy HH:mm') : String(r[1]),
      akunId: akun,
      akun: akunMap[akun] || akun,
      kode: String(r[2] || ''),
      nama: namaAset[akun + '|' + r[2]] || String(r[2] || ''),
      nominal: Number(r[3]) || 0,
      harga: Number(r[4]) || 0,
      unit: Number(r[5]) || 0,
      jenis: String(r[7] || '').trim() || 'Beli'
    };
  }).filter(function (x) {
    return !akunId || akunId === 'SEMUA' || x.akunId === akunId;
  });
  rows.sort(function (a, b) { return b.waktu - a.waktu; });
  return rows.slice(0, 40);
}

// ============ PENARIKAN DANA TABUNGAN (+ pencatatan otomatis ke Transaksi) ============

// Memastikan nama kategori ada di daftar Kategori Pemasukan (kolom A sheet Kategori).
// Mengembalikan nama kategori yang dipakai ('Lain-lain' bila sheet Kategori tidak ada).
function pastikanKategoriMasuk(nama) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_KATEGORI);
  if (!sh) return 'Lain-lain';
  const last = Math.max(sh.getLastRow(), 1);
  const kolom = sh.getRange(1, 1, last, 1).getValues();
  let barisKosong = -1;
  for (let i = 1; i < kolom.length; i++) {
    const v = String(kolom[i][0] || '').trim();
    if (v.toLowerCase() === nama.toLowerCase()) return v;
    if (!v && barisKosong === -1) barisKosong = i + 1;
  }
  sh.getRange(barisKosong === -1 ? last + 1 : barisKosong, 1).setValue(nama);
  return nama;
}

// Membuat transaksi Masuk dari penarikan. Mengembalikan ID transaksi.
function catatPenarikanSebagaiPemasukan(tanggalStr, nominal, keterangan) {
  const kategori = pastikanKategoriMasuk(KATEGORI_MASUK_TARIK);
  const items = [{ nama: keterangan, harga: nominal, kategori: kategori }];
  const toko = 'Penarikan Tabungan';
  const res = saveTransaction({
    tanggal: tanggalStr,
    jenis: 'Masuk',
    kategori: kategori,
    deskripsi: susunDeskripsiItemHarga(toko, bersihkanItemsManual(items)),
    jumlah: nominal,
    toko: toko,
    items: items
  });
  return res.id;
}

// data = { nominal, tanggal (yyyy-MM-dd), keterangan, catatTransaksi (boolean, default true) }
function tarikDanaTabungan(data) {
  const nominal = Math.round(Number(data && data.nominal) || 0);
  if (nominal <= 0) throw new Error('Nominal penarikan harus lebih dari 0.');
  const keterangan = String((data && data.keterangan) || '').trim().replace(/[\r\n]+/g, ' ');
  if (!keterangan) throw new Error('Keterangan wajib diisi (untuk apa dana ini ditarik).');
  const catat = !(data && data.catatTransaksi === false);

  const tz = Session.getScriptTimeZone();
  let tanggal = new Date();
  if (data && data.tanggal && /^\d{4}-\d{2}-\d{2}/.test(String(data.tanggal))) {
    tanggal = parseTanggalStr(String(data.tanggal).substring(0, 10));
  }
  const tanggalStr = Utilities.formatDate(tanggal, tz, 'yyyy-MM-dd');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const tersedia = hitungTersedia();
    if (nominal > tersedia + 0.5) {
      throw new Error('Nominal (' + formatRupiah(nominal) + ') melebihi dana tersedia (' + formatRupiah(tersedia) + ').');
    }

    // 1) Catat pemasukan di sheet Transaksi dulu.
    let idTransaksi = '';
    if (catat) idTransaksi = catatPenarikanSebagaiPemasukan(tanggalStr, nominal, keterangan);

    // 2) Catat penarikan. Kalau gagal, batalkan transaksi supaya tidak ada data yatim.
    const id = Utilities.getUuid().slice(0, 8);
    try {
      ambilSheetTarik().appendRow([id, tanggal, nominal, keterangan, new Date(), idTransaksi]);
    } catch (e) {
      if (idTransaksi) { try { hapusTransaksi(idTransaksi); } catch (e2) {} }
      throw e;
    }

    return {
      success: true,
      id: id,
      idTransaksi: idTransaksi,
      message: 'Berhasil menarik ' + formatRupiah(nominal) + ' untuk "' + keterangan + '".' +
        (catat ? ' Otomatis tercatat sebagai pemasukan di transaksi.' : '') +
        ' Sisa dana tersedia ' + formatRupiah(tersedia - nominal) + '.'
    };
  } finally {
    lock.releaseLock();
  }
}

function getRiwayatPenarikan() {
  const tz = Session.getScriptTimeZone();
  const sh = ambilSheetTarik();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const data = sh.getRange(2, 1, last - 1, HEADER_TARIK.length).getValues();
  const rows = data
    .map(function (r) {
      const tgl = (r[1] instanceof Date) ? r[1] : null;
      const dicatat = (r[4] instanceof Date) ? r[4].getTime() : 0;
      return {
        id: String(r[0] || ''),
        urut: tgl ? tgl.getTime() : 0,
        dicatat: dicatat,
        tanggal: tgl ? Utilities.formatDate(tgl, tz, 'dd MMM yyyy') : String(r[1] || ''),
        nominal: Number(r[2]) || 0,
        keterangan: String(r[3] || ''),
        tercatat: !!String(r[5] || '').trim()
      };
    })
    .filter(function (x) { return x.id; });
  rows.sort(function (a, b) { return (b.urut - a.urut) || (b.dicatat - a.dicatat); });
  return rows.slice(0, 30);
}

// Membatalkan penarikan (dana kembali tersedia; transaksi pemasukan terkait ikut dihapus).
function batalkanPenarikan(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ambilSheetTarik();
    const last = sh.getLastRow();
    if (last < 2) throw new Error('Penarikan tidak ditemukan. Silakan refresh.');
    const data = sh.getRange(2, 1, last - 1, HEADER_TARIK.length).getValues();
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) {
        const idTransaksi = String(data[i][5] || '').trim();
        sh.deleteRow(i + 2);
        let catatan = '';
        if (idTransaksi) {
          try {
            hapusTransaksi(idTransaksi);
            catatan = ' Transaksi pemasukan terkait juga dihapus.';
          } catch (e) {
            catatan = ' (Transaksi pemasukan terkait sudah tidak ada / sudah dihapus sebelumnya.)';
          }
        }
        return { success: true, message: 'Penarikan dibatalkan. Dana kembali menjadi tersedia.' + catatan };
      }
    }
    throw new Error('Penarikan tidak ditemukan (mungkin sudah dibatalkan). Silakan refresh.');
  } finally {
    lock.releaseLock();
  }
}

// ============ KELOLA AKUN ============
// data = {nama, ikon}; idLama kosong = akun baru
function simpanAkun(data, idLama) {
  const nama = String((data && data.nama) || '').trim();
  const ikon = String((data && data.ikon) || '').trim() || '💼';
  if (!nama) throw new Error('Nama akun wajib diisi.');
  const sh = ambilSheetAkun();
  const list = bacaAkun();
  if (list.some(function (a) { return a.nama.toLowerCase() === nama.toLowerCase() && a.id !== idLama; })) {
    throw new Error('Nama akun "' + nama + '" sudah dipakai.');
  }
  if (idLama) {
    const a = list.filter(function (x) { return x.id === idLama; })[0];
    if (!a) throw new Error('Akun tidak ditemukan. Silakan refresh.');
    sh.getRange(a.baris, 2, 1, 2).setValues([[nama, ikon]]);
    return { success: true, id: idLama };
  }
  const id = 'AK' + Utilities.getUuid().slice(0, 6).toUpperCase();
  sh.appendRow([id, nama, ikon]);
  return { success: true, id: id };
}

function hapusAkun(id) {
  const sh = ambilSheetAkun();
  const list = bacaAkun();
  const a = list.filter(function (x) { return x.id === id; })[0];
  if (!a) throw new Error('Akun tidak ditemukan. Silakan refresh.');
  if (list.length <= 1) throw new Error('Minimal harus ada 1 akun investasi.');
  if (bacaAset().some(function (x) { return x.akun === id; })) {
    throw new Error('Akun masih punya aset. Hapus dulu semua asetnya (atau jual lalu hapus).');
  }
  sh.deleteRow(a.baris);
  return { success: true };
}

// ============ ALOKASIKAN DANA ============
// daftar = [{kode, nominal, harga (opsional: harga beli aktual per unit, Rp)}]
function alokasikanDana(akunId, daftar) {
  if (!Array.isArray(daftar) || !daftar.length) throw new Error('Isi minimal 1 baris alokasi.');
  const akun = bacaAkun().filter(function (a) { return a.id === akunId; })[0];
  if (!akun) throw new Error('Akun tidak ditemukan. Silakan refresh.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const semuaAset = bacaAset();
    const tersedia = hitungTersedia(semuaAset);

    const baris = daftar
      .map(function (d) {
        return { kode: String(d.kode || '').trim(), nominal: Math.round(Number(d.nominal) || 0), harga: Number(d.harga) || 0 };
      })
      .filter(function (d) { return d.nominal > 0; });
    if (!baris.length) throw new Error('Nominal harus lebih dari 0.');

    const total = baris.reduce(function (s, d) { return s + d.nominal; }, 0);
    if (total > tersedia + 0.5) {
      throw new Error('Total alokasi (' + formatRupiah(total) + ') melebihi dana tersedia (' + formatRupiah(tersedia) + ').');
    }

    const asetAkun = semuaAset.filter(function (a) { return a.akun === akunId; });
    const perluHarga = [];
    baris.forEach(function (d) {
      const a = asetAkun.filter(function (x) { return x.kode === d.kode; })[0];
      if (!a) throw new Error('Aset "' + d.kode + '" tidak ada di akun ' + akun.nama + '.');
      if (!(d.harga > 0)) perluHarga.push(a);
    });
    const hg = ambilHargaUntuk(perluHarga);

    // Hitung semua dulu; kalau ada yang gagal, batalkan semuanya.
    const rencana = baris.map(function (d) {
      const a = asetAkun.filter(function (x) { return x.kode === d.kode; })[0];
      let hargaBeli = d.harga;
      if (!(hargaBeli > 0)) {
        const h = hitungHargaIDR(a, hg.yf, hg.kurs);
        if (h.error) throw new Error('Harga ' + a.nama + ' gagal dimuat: ' + h.error + '. Alokasi dibatalkan (atau isi harga beli aktual manual).');
        hargaBeli = h.harga * (1 + a.premi / 100);
      }
      return { a: a, bagian: d.nominal, harga: hargaBeli, unit: d.nominal / hargaBeli };
    });

    const sh = ambilSheetAset();
    const riwayat = ambilSheetRiwayatInv();
    const now = new Date();
    rencana.forEach(function (r) {
      r.a.unit += r.unit;      // a diubah berurutan, aman bila kode yang sama muncul 2x
      r.a.modal += r.bagian;
      sh.getRange(r.a.baris, 9).setValue(r.a.unit);
      sh.getRange(r.a.baris, 10).setValue(r.a.modal);
      riwayat.appendRow([Utilities.getUuid().slice(0, 8), now, r.a.kode, r.bagian, r.harga, r.unit, akunId, 'Beli']);
    });

    return {
      success: true,
      message: 'Berhasil mengalokasikan ' + formatRupiah(total) + ' ke ' + rencana.length + ' baris di ' + akun.nama + '.'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============ JUAL / TARIK ASET ============
// hargaJual (opsional) = harga jual aktual per unit dalam Rp.
function jualAset(akunId, kode, unitJual, hargaJual) {
  unitJual = Number(unitJual) || 0;
  hargaJual = Number(hargaJual) || 0;
  if (unitJual <= 0) throw new Error('Jumlah unit yang dijual harus lebih dari 0.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const a = bacaAset().filter(function (x) { return x.akun === akunId && x.kode === kode; })[0];
    if (!a) throw new Error('Aset tidak ditemukan. Silakan refresh.');
    if (unitJual > a.unit * 1.000001) throw new Error('Unit yang dijual melebihi unit dimiliki.');

    let hargaPerUnit = hargaJual;
    if (!(hargaPerUnit > 0)) {
      const hg = ambilHargaUntuk([a]);
      const h = hitungHargaIDR(a, hg.yf, hg.kurs);
      if (h.error) throw new Error('Harga ' + a.nama + ' gagal dimuat: ' + h.error + '. Isi harga jual manual.');
      hargaPerUnit = h.harga * (1 + a.premi / 100) * (1 - a.spread / 100);
    }

    const semua = unitJual >= a.unit * 0.999999;
    const fraksi = semua ? 1 : unitJual / a.unit;
    const modalKeluar = semua ? a.modal : Math.round(a.modal * fraksi);
    const hasil = Math.round(unitJual * hargaPerUnit);

    const sh = ambilSheetAset();
    sh.getRange(a.baris, 9).setValue(semua ? 0 : a.unit - unitJual);
    sh.getRange(a.baris, 10).setValue(semua ? 0 : a.modal - modalKeluar);
    ambilSheetRiwayatInv().appendRow([Utilities.getUuid().slice(0, 8), new Date(), a.kode, -hasil, hargaPerUnit, -unitJual, akunId, 'Jual']);

    const pl = hasil - modalKeluar;
    return {
      success: true,
      message: 'Terjual ' + formatRupiah(hasil) + ' (modal ' + formatRupiah(modalKeluar) + ', ' + (pl >= 0 ? 'untung ' : 'rugi ') + formatRupiah(Math.abs(pl)) +
        '). Modal ' + formatRupiah(modalKeluar) + ' kembali menjadi dana tersedia.'
    };
  } finally {
    lock.releaseLock();
  }
}

// ============ KELOLA ASET ============
// data = {kode, nama, tipe, sumber, simbol, faktor, hargaManual, unit, modal, premi, spread}; kodeLama kosong = aset baru
function simpanAset(akunId, data, kodeLama) {
  if (!bacaAkun().some(function (a) { return a.id === akunId; })) throw new Error('Akun tidak valid.');
  const kode = String(data.kode || '').trim().toUpperCase().replace(/\s+/g, '');
  if (!kode) throw new Error('Kode aset wajib diisi.');
  if (!String(data.nama || '').trim()) throw new Error('Nama aset wajib diisi.');
  const sumber = data.sumber === 'yahoo' ? 'yahoo' : 'manual';
  if (sumber === 'yahoo' && !String(data.simbol || '').trim()) throw new Error('Simbol Yahoo wajib diisi untuk sumber "yahoo".');
  if (sumber === 'manual' && !(Number(data.hargaManual) > 0)) throw new Error('Harga manual wajib diisi (> 0) untuk sumber "manual".');

  const sh = ambilSheetAset();
  const aset = bacaAset().filter(function (a) { return a.akun === akunId; });
  const lama = kodeLama ? aset.filter(function (a) { return a.kode === kodeLama; })[0] : null;
  if (kodeLama && !lama) throw new Error('Aset tidak ditemukan. Silakan refresh.');
  if (aset.some(function (a) { return a.kode === kode && (!lama || a.baris !== lama.baris); })) {
    throw new Error('Kode "' + kode + '" sudah dipakai aset lain di akun ini.');
  }

  const baris = [
    kode,
    String(data.nama).trim(),
    String(data.tipe || 'Lainnya').trim(),
    sumber,
    String(data.simbol || '').trim(),
    Number(data.faktor) > 0 ? Number(data.faktor) : 1,
    sumber === 'manual' ? Number(data.hargaManual) : '',
    0,
    Math.max(0, Number(data.unit) || 0),
    Math.max(0, Number(data.modal) || 0),
    Number(data.premi) || 0,
    Math.min(Math.max(Number(data.spread) || 0, 0), 50),
    akunId
  ];
  if (lama) sh.getRange(lama.baris, 1, 1, baris.length).setValues([baris]);
  else sh.appendRow(baris);
  return { success: true };
}

function hapusAset(akunId, kode) {
  const sh = ambilSheetAset();
  const a = bacaAset().filter(function (x) { return x.akun === akunId && x.kode === kode; })[0];
  if (!a) throw new Error('Aset tidak ditemukan. Silakan refresh.');
  sh.deleteRow(a.baris);
  return { success: true };
}