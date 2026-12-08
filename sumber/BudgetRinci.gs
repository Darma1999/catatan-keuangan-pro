/*************************************************************
 * MODUL BUDGET RINCI (sub-kategori + pembagian dompet Baba/Bubu)
 * - Sheet "Budget Rinci": satu baris = satu sub-kategori budget pada satu periode.
 *   Kolom: ID | Periode (yyyy-MM) | Kategori | Sub Kategori | Budget | Dompet | Untuk | Catatan
 * - Budget sebuah kategori pada suatu periode = jumlah sub-kategorinya.
 *   Kalau kategori itu belum dirinci, dipakai angka lama dari sheet "Budget".
 * - Dompet  = siapa yang memegang uangnya (Baba / Bubu / Bagi 2 = dibagi rata).
 * - Untuk   = keperluan siapa (Baba, Bubu, Anak, Bersama, Orang Tua, Lainnya).
 * - Transaksi: setiap item bisa diberi sub-kategori (kolom G "Sub Kategori" di sheet Item Transaksi).
 *   Dompet & Untuk transaksi mengikuti sub-kategorinya di budget.
 * Nama dompet/untuk bisa diubah di konstanta di bawah ini.
 *************************************************************/

const SHEET_BUDGET_RINCI = 'Budget Rinci';
const HEADER_BUDGET_RINCI = ['ID', 'Periode', 'Kategori', 'Sub Kategori', 'Budget', 'Dompet', 'Untuk', 'Catatan'];

const DOMPET_LIST = ['Baba', 'Bubu'];          // pemegang uang
const DOMPET_BAGI = 'Bagi 2';                  // dibagi rata ke semua dompet di atas
const UNTUK_LIST = ['Baba', 'Bubu', 'Anak', 'Bersama', 'Orang Tua', 'Lainnya'];
const BELUM_DIATUR = 'Belum diatur';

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
  return sh.getRange(2, 1, last - 1, HEADER_BUDGET_RINCI.length).getValues()
    .map(function (r, i) {
      return {
        baris: i + 2,
        id: String(r[0] || '').trim(),
        periode: normalisasiBulanKey(r[1]),
        kategori: String(r[2] || '').trim(),
        sub: String(r[3] || '').trim(),
        budget: angkaBudget(r[4]),
        dompet: String(r[5] || '').trim() || BELUM_DIATUR,
        untuk: String(r[6] || '').trim() || BELUM_DIATUR,
        catatan: String(r[7] || '').trim()
      };
    })
    .filter(function (x) { return x.id && x.kategori && x.sub && /^\d{4}-\d{2}$/.test(x.periode); });
}

// ============ PENGATURAN & DAFTAR SUB ============
function getPengaturanBudget() {
  return { dompet: DOMPET_LIST, bagi: DOMPET_BAGI, untuk: UNTUK_LIST, belum: BELUM_DIATUR, kategoriKeluar: getKategoriList('Keluar') };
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
  rinci.forEach(function (r) { katRinci[kunciTeks(r.kategori)] = true; });
  const legacy = getBudgetBulan(periode).filter(function (b) { return !katRinci[kunciTeks(b.kategori)] && angkaBudget(b.budget) > 0; });
  const lalu = periodeSebelumnya(periode);
  const r = rentangPeriodeBudget(periode);
  return {
    periode: periode,
    nama: namaPeriode(periode),
    rentang: rentangTeksId(r.start, r.end),
    items: rinci.map(function (x) {
      return { id: x.id, kategori: x.kategori, sub: x.sub, budget: x.budget, dompet: x.dompet, untuk: x.untuk, catatan: x.catatan };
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
  const budget = Math.round(Number(data.budget));
  if (isNaN(budget) || budget < 0) throw new Error('Nominal budget tidak valid.');
  const dompet = String(data.dompet || '').trim();
  if (DOMPET_LIST.indexOf(dompet) === -1 && dompet !== DOMPET_BAGI) throw new Error('Pilih dompet: ' + DOMPET_LIST.join(', ') + ' atau ' + DOMPET_BAGI + '.');
  const untuk = String(data.untuk || '').trim();
  if (UNTUK_LIST.indexOf(untuk) === -1) throw new Error('Pilih untuk siapa: ' + UNTUK_LIST.join(', ') + '.');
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

    const nilai = [periode, kategori, sub, budget, dompet, untuk, catatan];
    if (id) {
      const lama = rows.filter(function (r) { return r.id === id; })[0];
      if (!lama) throw new Error('Sub-kategori tidak ditemukan (mungkin sudah dihapus). Silakan muat ulang.');
      sh.getRange(lama.baris, 2).setNumberFormat('@');
      sh.getRange(lama.baris, 2, 1, nilai.length).setValues([nilai]);
      return { success: true, id: id, kategori: kategori };
    }
    const idBaru = 'BR' + Utilities.getUuid().slice(0, 6).toUpperCase();
    const baris = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(baris, 2).setNumberFormat('@');
    sh.getRange(baris, 1, 1, nilai.length + 1).setValues([[idBaru].concat(nilai)]);
    return { success: true, id: idBaru, kategori: kategori };
  } finally {
    lock.releaseLock();
  }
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
      .map(function (r) { return ['BR' + Utilities.getUuid().slice(0, 6).toUpperCase(), ke, r.kategori, r.sub, r.budget, r.dompet, r.untuk, r.catatan]; });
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
    const periode = bulanKeyDariTanggalCutoff(it.tanggal);
    if (it.sub) {
      const ks = kunciTeks(it.kategori) + '|' + kunciTeks(it.sub);
      const r = perSub[periode + '|' + ks] || perSubAkhir[ks];
      if (r) return { dompet: r.dompet, untuk: r.untuk, cocok: true };
    }
    const k = perKat[periode + '|' + kunciTeks(it.kategori)] || perKatAkhir[kunciTeks(it.kategori)];
    return { dompet: k ? tunggal(k.dompet) : BELUM_DIATUR, untuk: k ? tunggal(k.untuk) : BELUM_DIATUR, cocok: false };
  };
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
    if (!kat[k]) { kat[k] = { kategori: nama, budget: 0, terpakai: 0, subs: [], tanpaSub: 0, dirinci: false }; urutKat.push(k); }
    return kat[k];
  }
  rinci.forEach(function (r) {
    const k = ambilKat(r.kategori);
    k.dirinci = true;
    k.subs.push({ id: r.id, nama: r.sub, budget: r.budget, dompet: r.dompet, untuk: r.untuk, catatan: r.catatan, terpakai: 0 });
  });
  getBudgetBulan(periodeKey).forEach(function (b) {
    const k = ambilKat(b.kategori);
    if (!k.dirinci) k.budget += angkaBudget(b.budget);
  });
  Object.keys(kat).forEach(function (k) {
    if (kat[k].dirinci) kat[k].budget = kat[k].subs.reduce(function (s, x) { return s + x.budget; }, 0);
  });
  items.forEach(function (it) {
    const k = ambilKat(it.kategori);
    k.terpakai += it.harga;
    const s = it.sub ? k.subs.filter(function (x) { return kunciTeks(x.nama) === kunciTeks(it.sub); })[0] : null;
    if (s) s.terpakai += it.harga; else k.tanpaSub += it.harga;
  });

  // ---- Pembagian dompet, untuk siapa, kelompok ----
  const dompet = {}, untuk = {}, kelompok = {};
  DOMPET_LIST.forEach(function (d) { dompet[d] = { nama: d, budget: 0, terpakai: 0, kelompok: {} }; });
  UNTUK_LIST.forEach(function (u) { untuk[u] = { nama: u, budget: 0, terpakai: 0 }; });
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
    if (K.dirinci) {
      K.subs.forEach(function (s) {
        tambahDompet(s.dompet, 'budget', s.budget, kel);
        tambahDompet(s.dompet, 'terpakai', s.terpakai);
        tambahUntuk(s.untuk, 'budget', s.budget);
        tambahUntuk(s.untuk, 'terpakai', s.terpakai);
      });
    } else {
      tambahDompet(BELUM_DIATUR, 'budget', K.budget, kel);
      tambahUntuk(BELUM_DIATUR, 'budget', K.budget);
    }
  });
  // Pengeluaran tanpa sub-kategori: ikut aturan kategori (kalau semua sub di kategori itu sama).
  items.forEach(function (it) {
    const K = kat[kunciTeks(it.kategori)];
    const s = it.sub && K ? K.subs.filter(function (x) { return kunciTeks(x.nama) === kunciTeks(it.sub); })[0] : null;
    if (s) return;
    const p = penentu(it);
    tambahDompet(p.dompet, 'terpakai', it.harga);
    tambahUntuk(p.untuk, 'terpakai', it.harga);
  });

  // ---- Daftar kategori untuk ditampilkan ----
  const daftar = urutKat.map(function (k) { return kat[k]; })
    .filter(function (K) { return K.budget > 0 || K.terpakai > 0; })
    .map(function (K) {
      return {
        kategori: K.kategori, kelompok: kelompokKategori(K.kategori), dirinci: K.dirinci,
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
  daftar.forEach(function (K) {
    if (K.dirinci) K.subs.forEach(function (s) { if (s.budget > 0) pos.push({ nama: s.nama, kategori: K.kategori, budget: s.budget, terpakai: s.terpakai, dompet: s.dompet, untuk: s.untuk }); });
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
    total: { budget: totalBudget, terpakai: totalTerpakai, sisa: totalBudget - totalTerpakai, sisaHari: sisaHari },
    dompet: keDaftar(dompet, DOMPET_LIST.concat([BELUM_DIATUR])),
    untuk: keDaftar(untuk, UNTUK_LIST.concat([BELUM_DIATUR])).filter(function (x) { return x.budget > 0 || x.terpakai > 0; }),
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