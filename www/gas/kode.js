/* Dibuat otomatis oleh tools/bangun.py dari sumber/*.gs. Jangan diedit langsung. */
/*************************************************************
 * APLIKASI PENCATATAN KEUANGAN
 * Form web publik + foto bukti (AI per-item + kategori) + dashboard
 * + budget per periode (cut-off tgl 25) + edit & hapus dari dashboard
 *
 * PATCH TERBARU (v8):
 * - Sub-kategori bisa ditambah langsung dari form transaksi, edit transaksi, dan tab Budget.
 * - "Untuk siapa" bebas diatur (tambah/ubah/hapus) dan bisa dipilih per item transaksi
 *   (kolom H "Untuk" di sheet Item Transaksi).
 * - Tanggal periode budget bisa diatur per bulan mengikuti tanggal gajian (sheet "Periode Budget").
 * - Dashboard dibagi tab: Ringkasan, Budget, Analisa, Transaksi + kartu Sorotan.
 *
 * PATCH (v7):
 * - Baca nota memakai beberapa penyedia AI dengan cadangan otomatis:
 *   Mistral (gratis, tanpa kartu kredit) → Gemini flash → flash-lite → 2.5-flash.
 * - Menu baru: "Setup API Key AI (Mistral - Gratis)" dan "Tes Koneksi AI".
 * - Opsi OpenRouter: kalau ada saldo → Gemini 3.1 Flash Lite (±Rp25 per nota) dipakai PERTAMA.
 *   Tanpa top-up tetap bisa: router gratis "openrouter/free" dipakai sesudah Mistral.
 *
 * PATCH (v6):
 * - Budget rinci per sub-kategori + pembagian dompet Orang 1/Orang 2 + "untuk siapa" (file BudgetRinci.gs).
 * - Item transaksi punya sub-kategori (kolom G "Sub Kategori" di sheet Item Transaksi).
 * - getDashboardData: analisa budget (dompet, untuk siapa, struktur, konsentrasi) dan
 *   komposisi pengeluaran per sub-kategori / untuk siapa / dompet.
 * - AI baca nota juga mengisi sub-kategori bila cocok.
 * - Menu "Salin Budget Periode Lalu" ikut menyalin rincian sub-kategori.
 *
 * PATCH (v5):
 * - Deskripsi tidak ditampilkan lagi di form & dashboard (tetap disimpan otomatis di sheet).
 * - Daftar transaksi menampilkan toko + nama item, dan tombol lihat nota (foto bukti).
 * - Baru: getFotoNota(idTransaksi) sebagai cadangan menampilkan foto nota.
 *
 * PATCH (v4):
 * - Tema baru (modern, terang/gelap) untuk Form, Dashboard, dan Investasi.
 *   Gaya bersama ada di file Tema.html, dipasang lewat include('Tema').
 * - doGet & showForm memakai HtmlService.createTemplateFromFile (agar include jalan).
 * - Dashboard: pilihan periode Hari Ini, Minggu Ini, Bulan Ini, Bulan Lalu,
 *   Pilih Bulan (periode mana saja), Custom (tanggal bebas), Semua Waktu.
 * - getDashboardData(opsi, bulanBudget) sekarang mengembalikan juga grafik arus kas,
 *   grafik saldo kumulatif, perbandingan periode sebelumnya, kategori pemasukan,
 *   daftar periode, dan ringkasan budget.
 * - getDaftarTransaksi(opsi, cariTeks, jenis) mengikuti rentang yang sama.
 * - Baru: getRincianItemKategori(kategori, opsi, jenis).
 *
 * PATCH (v3):
 * - Tambah halaman Dashboard Investasi (?page=investasi), kode di Investasi.gs + Investasi.html
 * - doGet: routing halaman investasi (memakai kunci akses yang sama dengan dashboard)
 * - Menu: "Setup Dashboard Investasi"; tampilkanLinkWebApp menampilkan link investasi
 *
 * PATCH (v2):
 * A. AI hanya menghasilkan 1 item -> prompt diperketat, dipakai
 *    responseSchema (array items wajib), maxOutputTokens dinaikkan,
 *    dan pengecekan respons terpotong (MAX_TOKENS).
 * B. Total Jumlah, Kategori, dan Deskripsi transaksi sekarang SELALU
 *    dihitung ulang di server dari rincian item (saveTransaction &
 *    updateTransaksiLengkap). Ubah harga/kategori item -> total ikut.
 *************************************************************/

// ============ KONFIGURASI ============
const SHEET_TRANSAKSI      = 'Transaksi';
const SHEET_DASHBOARD      = 'Dashboard';
const SHEET_KATEGORI       = 'Kategori';
const SHEET_BUDGET         = 'Budget';
const SHEET_ITEM_TRANSAKSI = 'Item Transaksi';

const FOLDER_PROP_KEY    = 'FOLDER_FOTO_ID';
const GEMINI_KEY_PROP    = 'GEMINI_API_KEY';
const DASHBOARD_KEY_PROP = 'DASHBOARD_ACCESS_KEY';

const GEMINI_MODEL = 'gemini-flash-latest';

// Tanggal mulai periode budget yang BIASA. 25 = periode 25 bulan lalu s/d 24 bulan ini. Isi 1 untuk bulan kalender biasa.
// Kalau suatu bulan gajian maju/mundur, tidak perlu ubah ini: atur dari dashboard (tab Budget > Ubah tanggal).
const BUDGET_CUTOFF_TANGGAL = 25;

const BUDGET_SARAN_AWAL = {
  'Anak': 0,
  'Biaya Bank': 0,
  'Cicilan': 0,
  'Internet': 0,
  'Kendaraan': 0,
  'Kesehatan': 0,
  'Liburan': 0,
  'Lifestyle': 0,
  'Makanan': 0,
  'Orang Tua': 0,
  'Perawatan Dasar': 0,
  'Perawatan Diri': 0,
  'Rumah Tangga': 0,
  'Sedekah': 0,
  'Snack': 0,
  'Tabungan': 0,
  'Transportasi': 0,
  'Utilitas': 0,
  'Lain-lain': 0
};

// ============ MENU DI SPREADSHEET ============
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💰 Keuangan')
    .addItem('🚀 Setup Awal (jalankan sekali)', 'setupAwal')
    .addItem('📋 Reset Kategori & Isi Budget Periode Ini', 'terapkanKategoriBudgetFix')
    .addItem('📅 Salin Budget Periode Lalu ke Periode Ini', 'salinBudgetBulanLalu')
    .addItem('🛠️ Perbaiki Format Bulan di Sheet Budget', 'perbaikiFormatBulanBudget')
    .addItem('🤖 Setup API Key AI (Mistral - Gratis)', 'setupApiKeyMistral')
    .addItem('🤖 Setup API Key AI (Gemini - Cadangan)', 'setupApiKeyAI')
    .addItem('💳 Setup API Key AI (OpenRouter - Berbayar)', 'setupApiKeyOpenRouter')
    .addItem('🧪 Tes Koneksi AI', 'tesKoneksiAI')
    .addSeparator()
    .addItem('📝 Input Transaksi (sidebar)', 'showForm')
    .addItem('📊 Generate / Update Dashboard', 'generateDashboard')
    .addSeparator()
    .addItem('📈 Setup Dashboard Investasi', 'setupInvestasi')
    .addItem('🌐 Lihat Link Web App Publik', 'tampilkanLinkWebApp')
    .addItem('🔑 Atur Kunci Akses Dashboard Web', 'aturKunciDashboard')
    .addToUi();
}

// ============ SETUP API KEY GEMINI ============
function setupApiKeyAI() {
  const ui = SpreadsheetApp.getUi();
  const info = ui.alert(
    'Setup API Key Gemini AI',
    'Untuk fitur identifikasi foto otomatis, Anda butuh API Key gratis dari Google.\n\n' +
    '1. Buka https://aistudio.google.com/apikey\n' +
    '2. Login dengan akun Google, klik "Create API Key"\n' +
    '3. Copy API Key yang muncul\n\n' +
    'Klik OK jika sudah siap menempelkan API Key.',
    ui.ButtonSet.OK_CANCEL
  );
  if (info !== ui.Button.OK) return;

  const response = ui.prompt('Tempel API Key Gemini Anda di bawah ini:', ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() === ui.Button.OK) {
    const key = response.getResponseText().trim();
    if (key) {
      PropertiesService.getScriptProperties().setProperty(GEMINI_KEY_PROP, key);
      ui.alert('API Key berhasil disimpan!');
    }
  }
}

// ============ SETUP AWAL ============
function setupAwal() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone();

  let sh = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!sh) sh = ss.insertSheet(SHEET_TRANSAKSI);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['ID', 'Tanggal', 'Jenis', 'Kategori', 'Deskripsi', 'Jumlah', 'Foto (Link)', 'Dicatat Pada', 'Toko']);
    sh.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, 9);
  }
  pastikanKolomToko(sh);

  let shk = ss.getSheetByName(SHEET_KATEGORI);
  const kategoriKeluarDefault = Object.keys(BUDGET_SARAN_AWAL);
  if (!shk) {
    shk = ss.insertSheet(SHEET_KATEGORI);
    shk.appendRow(['Kategori Pemasukan', 'Kategori Pengeluaran']);
    const masuk = ['Gaji', 'Bonus', 'Penjualan', 'Investasi', 'Lain-lain'];
    const max = Math.max(masuk.length, kategoriKeluarDefault.length);
    for (let i = 0; i < max; i++) {
      shk.appendRow([masuk[i] || '', kategoriKeluarDefault[i] || '']);
    }
    shk.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }

  let shd = ss.getSheetByName(SHEET_DASHBOARD);
  if (!shd) shd = ss.insertSheet(SHEET_DASHBOARD);

  let shb = ss.getSheetByName(SHEET_BUDGET);
  if (!shb) {
    shb = ss.insertSheet(SHEET_BUDGET);
    shb.appendRow(['Bulan (Periode 25-25)', 'Kategori', 'Budget Bulanan (Rp)']);
    shb.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
    const periodeIni = bulanKeyDariTanggalCutoff(new Date());
    shb.getRange(2, 1, kategoriKeluarDefault.length, 1).setNumberFormat('@');
    kategoriKeluarDefault.forEach(function (kat) {
      shb.appendRow([periodeIni, kat, BUDGET_SARAN_AWAL[kat]]);
    });
    shb.autoResizeColumns(1, 3);
  }

  let shi = ss.getSheetByName(SHEET_ITEM_TRANSAKSI);
  if (!shi) {
    shi = ss.insertSheet(SHEET_ITEM_TRANSAKSI);
    shi.appendRow(['ID Transaksi', 'Tanggal', 'Jenis', 'Nama Item', 'Harga', 'Kategori', 'Sub Kategori', 'Untuk']);
    shi.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
    shi.autoResizeColumns(1, 8);
  }

  const props = PropertiesService.getScriptProperties();
  let folderId = props.getProperty(FOLDER_PROP_KEY);
  if (!folderId) {
    const folder = DriveApp.createFolder('Foto Nota - Catatan Keuangan');
    folderId = folder.getId();
    props.setProperty(FOLDER_PROP_KEY, folderId);
  }

  const contohRentang = rentangPeriodeBudget(bulanKeyDariTanggalCutoff(new Date()));
  SpreadsheetApp.getUi().alert(
    'Setup selesai!\n\n' +
    'Periode berjalan saat ini: ' +
    Utilities.formatDate(contohRentang.start, tz, 'dd MMM yyyy') + ' s/d ' + Utilities.formatDate(contohRentang.end, tz, 'dd MMM yyyy') + '.\n\n' +
    'Langkah berikutnya:\n' +
    '1. Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).\n' +
    '2. (Opsional) Menu Keuangan > Setup API Key AI.\n' +
    '3. Sebaiknya kunci dashboard lewat menu "Atur Kunci Akses Dashboard Web" karena dashboard bisa edit/hapus data.\n' +
    '4. (Opsional) Menu Keuangan > Setup Dashboard Investasi.'
  );
}

// ============ RESET KATEGORI & ISI BUDGET PERIODE INI ============
function terapkanKategoriBudgetFix() {
  const ui = SpreadsheetApp.getUi();
  const tz = Session.getScriptTimeZone();
  const periodeIni = bulanKeyDariTanggalCutoff(new Date());
  const rentang = rentangPeriodeBudget(periodeIni);

  const konfirmasi = ui.alert(
    'Reset Kategori Pengeluaran & Isi Budget Periode Ini?',
    'Ini akan:\n' +
    '1. Mengganti daftar "Kategori Pengeluaran" di sheet Kategori jadi:\n   ' + Object.keys(BUDGET_SARAN_AWAL).join(', ') + '\n' +
    '2. Mengisi/menimpa budget periode ' + periodeIni + ' (' +
    Utilities.formatDate(rentang.start, tz, 'dd MMM') + ' - ' + Utilities.formatDate(rentang.end, tz, 'dd MMM yyyy') +
    ') sesuai angka saran awal.\n\n' +
    'Transaksi yang sudah tercatat TIDAK dihapus/diubah.\n\nLanjutkan?',
    ui.ButtonSet.YES_NO
  );
  if (konfirmasi !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const kategoriBaru = Object.keys(BUDGET_SARAN_AWAL);

  let shk = ss.getSheetByName(SHEET_KATEGORI);
  if (!shk) {
    shk = ss.insertSheet(SHEET_KATEGORI);
    shk.appendRow(['Kategori Pemasukan', 'Kategori Pengeluaran']);
    shk.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
  const lastRowKategori = shk.getLastRow();
  if (lastRowKategori > 1) {
    shk.getRange(2, 2, lastRowKategori - 1, 1).clearContent();
  }
  shk.getRange(2, 2, kategoriBaru.length, 1).setValues(kategoriBaru.map(function (k) { return [k]; }));
  shk.autoResizeColumns(1, 2);

  const shb = ambilBudgetSheet();
  const lastRowBudget = shb.getLastRow();
  if (lastRowBudget > 1) {
    shb.getRange(2, 1, lastRowBudget - 1, 1).setNumberFormat('@');
  }
  const data = shb.getDataRange().getValues();
  const existingRow = {};
  for (let i = 1; i < data.length; i++) {
    const periodeNorm = normalisasiBulanKey(data[i][0]);
    if (periodeNorm && data[i][1]) existingRow[periodeNorm + '|' + String(data[i][1]).toLowerCase()] = i + 1;
  }
  kategoriBaru.forEach(function (kat) {
    const nominal = BUDGET_SARAN_AWAL[kat];
    const key = periodeIni + '|' + kat.toLowerCase();
    const rowNum = existingRow[key];
    if (rowNum) {
      shb.getRange(rowNum, 1).setNumberFormat('@').setValue(periodeIni);
      shb.getRange(rowNum, 3).setValue(nominal);
    } else {
      const rowBaru = shb.getLastRow() + 1;
      shb.getRange(rowBaru, 1).setNumberFormat('@');
      shb.appendRow([periodeIni, kat, nominal]);
    }
  });
  shb.autoResizeColumns(1, 3);

  ui.alert('Selesai!\n\nKategori pengeluaran & budget periode ' + periodeIni + ' sudah diterapkan.');
}

// ============ SALIN BUDGET PERIODE LALU ============
function salinBudgetBulanLalu() {
  const ui = SpreadsheetApp.getUi();
  const periodeIni = bulanKeyDariTanggalCutoff(new Date());
  const periodeLalu = periodeSebelumnya(periodeIni);

  const sh = ambilBudgetSheet();
  const data = sh.getDataRange().getValues();
  const budgetPeriodeLalu = {};
  const sudahAdaPeriodeIni = {};
  for (let i = 1; i < data.length; i++) {
    const periode = normalisasiBulanKey(data[i][0]);
    const kat = data[i][1], nom = data[i][2];
    if (!kat) continue;
    if (periode === periodeLalu) budgetPeriodeLalu[kat] = Number(nom) || 0;
    if (periode === periodeIni) sudahAdaPeriodeIni[kat] = true;
  }

  const kategoriDisalin = Object.keys(budgetPeriodeLalu).filter(function (k) { return !sudahAdaPeriodeIni[k]; });
  kategoriDisalin.forEach(function (k) {
    const rowBaru = sh.getLastRow() + 1;
    sh.getRange(rowBaru, 1).setNumberFormat('@');
    sh.appendRow([periodeIni, k, budgetPeriodeLalu[k]]);
  });
  if (kategoriDisalin.length) sh.autoResizeColumns(1, 3);

  // Rincian sub-kategori (sheet Budget Rinci) ikut disalin.
  let pesanRinci = '';
  try { pesanRinci = salinBudgetRinci(periodeLalu, periodeIni).message; } catch (e) { pesanRinci = ''; }

  if (!kategoriDisalin.length && !pesanRinci) {
    ui.alert('Tidak ada yang disalin.\n\nBudget periode ' + periodeIni + ' sudah ada semua, atau belum ada data budget di periode lalu (' + periodeLalu + ').');
    return;
  }
  ui.alert('Budget kategori disalin: ' + kategoriDisalin.length + ' kategori dari ' + periodeLalu + ' ke ' + periodeIni + '.' +
    (pesanRinci ? '\nRincian sub-kategori: ' + pesanRinci : ''));
}

// ============ PERBAIKI FORMAT BULAN DI SHEET BUDGET ============
function perbaikiFormatBulanBudget() {
  const ui = SpreadsheetApp.getUi();
  const sh = ambilBudgetSheet();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) {
    ui.alert('Belum ada data di sheet Budget.');
    return;
  }
  sh.getRange(2, 1, lastRow - 1, 1).setNumberFormat('@');
  const data = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  const diperbaiki = data.map(function (r) { return [normalisasiBulanKey(r[0])]; });
  sh.getRange(2, 1, diperbaiki.length, 1).setValues(diperbaiki);
  ui.alert('Selesai! Kolom Bulan di sheet Budget sudah diperbaiki.');
}

// ============ WEB APP ============
function doGet(e) {
  const page = (e.parameter && e.parameter.page) || 'form';

  if (page === 'dashboard' || page === 'investasi') {
    const requiredKey = PropertiesService.getScriptProperties().getProperty(DASHBOARD_KEY_PROP);
    const givenKey = e.parameter && e.parameter.key;
    if (requiredKey && requiredKey !== givenKey) {
      return HtmlService.createHtmlOutput(
        '<body style="margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;' +
        'font-family:system-ui,sans-serif;background:#f4f6fb;color:#475569;text-align:center;padding:24px">' +
        '<div><div style="font-size:40px">🔒</div><p style="font-size:15px;font-weight:600;color:#0f172a">Akses ditolak</p>' +
        '<p style="font-size:13px">Link dashboard butuh kunci akses yang benar.</p></div></body>'
      ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
    const isInvestasi = page === 'investasi';
    return buatHalaman(isInvestasi ? 'DashboardInvestasi' : 'Dashboard', isInvestasi ? 'Dashboard Investasi' : 'Dashboard Keuangan');
  }

  return buatHalaman('Form', 'Input Transaksi Keuangan');
}

// Halaman web dibuat dari template supaya bisa memakai include('Tema').
function buatHalaman(namaFile, judul) {
  return HtmlService.createTemplateFromFile(namaFile)
    .evaluate()
    .setTitle(judul)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Dipakai di file HTML: <?!= include('Tema'); ?>
function include(namaFile) {
  return HtmlService.createHtmlOutputFromFile(namaFile).getContent();
}

function tampilkanLinkWebApp() {
  const ui = SpreadsheetApp.getUi();
  const url = ScriptApp.getService().getUrl();
  if (!url) {
    ui.alert('Web App belum di-deploy.\n\nJalankan: Deploy > New deployment > Web app\n(Execute as: Me, Who has access: Anyone), lalu buka menu ini lagi.');
    return;
  }
  ui.alert(
    'Link Form Input (publik):\n' + url +
    '\n\nLink Dashboard:\n' + url + '?page=dashboard' +
    '\n\nLink Dashboard Investasi:\n' + url + '?page=investasi' +
    '\n\n(Jika dashboard dikunci, tambahkan &key=KATA_SANDI_ANDA di akhir link.)'
  );
}

function aturKunciDashboard() {
  const ui = SpreadsheetApp.getUi();
  const current = PropertiesService.getScriptProperties().getProperty(DASHBOARD_KEY_PROP);
  const info = current
    ? 'Dashboard saat ini DIKUNCI.\n\nKosongkan lalu OK untuk membuka kembali, atau isi kata sandi baru.'
    : 'Dashboard saat ini TERBUKA (siapa pun dengan link bisa lihat, edit, dan hapus transaksi).\n\nIsi kata sandi untuk mengunci.';
  const resp = ui.prompt('Atur Kunci Akses Dashboard', info, ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const kata = resp.getResponseText().trim();
  const props = PropertiesService.getScriptProperties();
  if (kata) {
    props.setProperty(DASHBOARD_KEY_PROP, kata);
    ui.alert('Dashboard sekarang terkunci (berlaku juga untuk Dashboard Investasi).\n\nLink akses: ' + ScriptApp.getService().getUrl() + '?page=dashboard&key=' + encodeURIComponent(kata));
  } else {
    props.deleteProperty(DASHBOARD_KEY_PROP);
    ui.alert('Dashboard sekarang terbuka tanpa kunci.');
  }
}

// ============ RENTANG WAKTU DASHBOARD ============
const NAMA_BULAN_ID = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const NAMA_BULAN_PENDEK_ID = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

function tanggalSaja(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function tambahHari(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
function selisihHari(a, b) { return Math.round((tanggalSaja(b).getTime() - tanggalSaja(a).getTime()) / 86400000); }
function isoTanggal(d) {
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}
function tglId(d, denganTahun) {
  return d.getDate() + ' ' + NAMA_BULAN_PENDEK_ID[d.getMonth()] + (denganTahun === false ? '' : ' ' + d.getFullYear());
}
function rentangTeksId(start, end) {
  if (selisihHari(start, end) === 0) return tglId(start);
  return tglId(start, start.getFullYear() !== end.getFullYear()) + ' – ' + tglId(end);
}
function awalMinggu(d) {
  const hari = d.getDay();
  return tambahHari(tanggalSaja(d), -(hari === 0 ? 6 : hari - 1));
}
function namaPeriode(periodeKey) {
  const p = periodeKey.split('-').map(Number);
  return NAMA_BULAN_ID[p[1] - 1] + ' ' + p[0];
}

/**
 * opsi = 'bulanan' (cara lama) atau
 * { tipe: 'harian'|'mingguan'|'bulanan'|'bulanlalu'|'periode'|'custom'|'semua',
 *   periode: 'yyyy-MM' (untuk tipe periode), mulai/akhir: 'yyyy-MM-dd' (untuk custom) }
 */
function normalisasiOpsiRentang(opsi) {
  if (!opsi || typeof opsi === 'string') opsi = { tipe: opsi || 'bulanan' };
  return {
    tipe: String(opsi.tipe || 'bulanan').toLowerCase(),
    periode: String(opsi.periode || ''),
    mulai: String(opsi.mulai || ''),
    akhir: String(opsi.akhir || '')
  };
}

function rentangDariOpsi(opsi, semuaRows) {
  const o = normalisasiOpsiRentang(opsi);
  const hariIni = tanggalSaja(new Date());
  let start, end, judul, periodeKey = '';

  if (o.tipe === 'harian') {
    start = end = hariIni;
    judul = 'Hari Ini';
  } else if (o.tipe === 'mingguan') {
    start = awalMinggu(hariIni);
    end = tambahHari(start, 6);
    judul = 'Minggu Ini';
  } else if (o.tipe === 'bulanan' || o.tipe === 'bulanlalu' || o.tipe === 'periode') {
    if (o.tipe === 'periode') {
      if (!/^\d{4}-\d{2}$/.test(o.periode)) throw new Error('Periode tidak valid.');
      periodeKey = o.periode;
    } else {
      periodeKey = bulanKeyDariTanggalCutoff(hariIni);
      if (o.tipe === 'bulanlalu') periodeKey = periodeSebelumnya(periodeKey);
    }
    const r = rentangPeriodeBudget(periodeKey);
    start = r.start; end = r.end;
    judul = o.tipe === 'bulanan' ? 'Bulan Ini' : (o.tipe === 'bulanlalu' ? 'Bulan Lalu' : namaPeriode(periodeKey));
  } else if (o.tipe === 'custom') {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(o.mulai) || !/^\d{4}-\d{2}-\d{2}$/.test(o.akhir)) {
      throw new Error('Isi tanggal mulai dan tanggal akhir.');
    }
    start = parseTanggalStr(o.mulai);
    end = parseTanggalStr(o.akhir);
    if (start.getTime() > end.getTime()) { const t = start; start = end; end = t; }
    judul = 'Custom';
  } else if (o.tipe === 'semua') {
    const rows = semuaRows || ambilSemuaTransaksi();
    start = hariIni; end = hariIni;
    rows.forEach(function (r) {
      if (r.tanggal.getTime() < start.getTime()) start = tanggalSaja(r.tanggal);
      if (r.tanggal.getTime() > end.getTime()) end = tanggalSaja(r.tanggal);
    });
    judul = 'Semua Waktu';
  } else {
    throw new Error('Tipe periode tidak dikenali: ' + o.tipe);
  }

  return {
    tipe: o.tipe, start: start, end: end, periodeKey: periodeKey,
    judul: judul, label: rentangTeksId(start, end)
  };
}

// Rentang pembanding (periode sebelumnya dengan panjang yang sama).
function rentangPembanding(r) {
  if (r.tipe === 'semua') return null;
  if (r.periodeKey) {
    const key = periodeSebelumnya(r.periodeKey);
    const p = rentangPeriodeBudget(key);
    return { start: p.start, end: p.end, judul: namaPeriode(key) };
  }
  const panjang = selisihHari(r.start, r.end) + 1;
  const end = tambahHari(r.start, -1);
  const start = tambahHari(end, -(panjang - 1));
  const judul = r.tipe === 'harian' ? 'Kemarin' : (r.tipe === 'mingguan' ? 'Minggu Lalu' : rentangTeksId(start, end));
  return { start: start, end: end, judul: judul };
}

function tentukanGranularitas(start, end) {
  const hari = selisihHari(start, end) + 1;
  if (hari <= 45) return 'hari';
  if (hari <= 210) return 'minggu';
  return 'bulan';
}

function kunciBucket(tgl, granularitas) {
  if (granularitas === 'hari') return isoTanggal(tgl);
  if (granularitas === 'minggu') return isoTanggal(awalMinggu(tgl));
  return bulanKeyDariTanggalCutoff(tgl);
}

// Daftar bucket berurutan untuk grafik: [{kunci, label, labelPanjang}]
function daftarBucket(start, end, granularitas) {
  const hasil = [];
  if (granularitas === 'hari') {
    for (let d = start; d.getTime() <= end.getTime(); d = tambahHari(d, 1)) {
      hasil.push({ kunci: isoTanggal(d), label: d.getDate() + '', labelPanjang: tglId(d) });
    }
  } else if (granularitas === 'minggu') {
    for (let d = awalMinggu(start); d.getTime() <= end.getTime(); d = tambahHari(d, 7)) {
      const akhir = tambahHari(d, 6);
      hasil.push({ kunci: isoTanggal(d), label: tglId(d, false), labelPanjang: rentangTeksId(d, akhir) });
    }
  } else {
    let key = bulanKeyDariTanggalCutoff(start);
    const keyAkhir = bulanKeyDariTanggalCutoff(end);
    let jaga = 0;
    while (key <= keyAkhir && jaga++ < 600) {
      const p = key.split('-').map(Number);
      hasil.push({ kunci: key, label: NAMA_BULAN_PENDEK_ID[p[1] - 1] + ' ' + String(p[0]).slice(2), labelPanjang: namaPeriode(key) });
      key = periodeBerikutnya(key);
    }
  }
  return hasil;
}

function periodeBerikutnya(periodeKey) {
  const parts = periodeKey.split('-').map(Number);
  let tahun = parts[0], bulan = parts[1];
  bulan += 1;
  if (bulan > 12) { bulan = 1; tahun += 1; }
  return tahun + '-' + String(bulan).padStart(2, '0');
}

// Daftar periode (cut-off) dari transaksi pertama sampai 3 periode ke depan, terbaru di atas.
function buatDaftarPeriode(semuaRows) {
  const sekarang = bulanKeyDariTanggalCutoff(new Date());
  let awal = sekarang;
  semuaRows.forEach(function (r) {
    const k = bulanKeyDariTanggalCutoff(r.tanggal);
    if (k < awal) awal = k;
  });
  let akhir = sekarang;
  for (let i = 0; i < 3; i++) akhir = periodeBerikutnya(akhir);
  const hasil = [];
  let key = awal, jaga = 0;
  while (key <= akhir && jaga++ < 600) {
    const r = rentangPeriodeBudget(key);
    hasil.push({ key: key, nama: namaPeriode(key), rentang: rentangTeksId(r.start, r.end), sekarang: key === sekarang,
      mulai: isoTanggal(r.start), akhir: isoTanggal(r.end), custom: !!(bacaPeriodeCustom()[key] || bacaPeriodeCustom()[periodeBerikutnya(key)]) });
    key = periodeBerikutnya(key);
  }
  return hasil.reverse();
}

// ============ DATA UNTUK DASHBOARD WEB ============
/**
 * opsi: lihat normalisasiOpsiRentang. bulanBudget: 'yyyy-MM' (opsional; default ikut periode yang dipilih).
 */
function getDashboardData(opsi, bulanBudget) {
  const allRows = ambilSemuaTransaksi();
  const allItems = ambilItemTransaksi();
  const rentang = rentangDariOpsi(opsi, allRows);
  const hariIni = tanggalSaja(new Date());

  // ---- Ringkasan periode terpilih + pembanding ----
  function ringkas(start, end) {
    let masuk = 0, keluar = 0, jumlah = 0;
    allRows.forEach(function (r) {
      if (!dalamRentang(r.tanggal, start, end)) return;
      jumlah++;
      if (r.jenis === 'Masuk') masuk += r.jumlah; else keluar += r.jumlah;
    });
    return { masuk: masuk, keluar: keluar, saldo: masuk - keluar, jumlahTransaksi: jumlah };
  }
  const ringkasan = ringkas(rentang.start, rentang.end);
  const rp = rentangPembanding(rentang);
  const pembanding = rp ? Object.assign({ judul: rp.judul, label: rentangTeksId(rp.start, rp.end) }, ringkas(rp.start, rp.end)) : null;

  // Rata-rata pengeluaran per hari (hanya hari yang sudah lewat).
  const akhirHitung = rentang.end.getTime() > hariIni.getTime() ? hariIni : rentang.end;
  const hariBerjalan = Math.max(1, selisihHari(rentang.start, akhirHitung) + 1);
  ringkasan.rataKeluarHarian = rentang.start.getTime() > hariIni.getTime() ? 0 : ringkasan.keluar / hariBerjalan;
  ringkasan.hariBerjalan = rentang.start.getTime() > hariIni.getTime() ? 0 : hariBerjalan;
  ringkasan.jumlahHari = selisihHari(rentang.start, rentang.end) + 1;

  // ---- Per kategori (dari rincian item) ----
  const perKategoriKeluarMap = {}, perKategoriMasukMap = {};
  const itemsKeluarRentang = [];
  let terbesar = null;
  const tanpaSub = { item: 0, jumlah: 0 };
  allItems.forEach(function (it) {
    if (!dalamRentang(it.tanggal, rentang.start, rentang.end)) return;
    if (it.jenis === 'Keluar') {
      itemsKeluarRentang.push(it);
      if (!it.sub) { tanpaSub.item++; tanpaSub.jumlah += it.harga; }
      perKategoriKeluarMap[it.kategori] = (perKategoriKeluarMap[it.kategori] || 0) + it.harga;
      if (!terbesar || it.harga > terbesar.harga) terbesar = it;
    } else if (it.jenis === 'Masuk') {
      perKategoriMasukMap[it.kategori] = (perKategoriMasukMap[it.kategori] || 0) + it.harga;
    }
  });
  function keDaftar(map) {
    return Object.keys(map)
      .filter(function (k) { return map[k] !== 0; })
      .sort(function (a, b) { return map[b] - map[a]; })
      .map(function (k) { return { kategori: k, jumlah: map[k] }; });
  }

  // ---- Grafik arus kas & saldo kumulatif ----
  const granularitas = tentukanGranularitas(rentang.start, rentang.end);
  const buckets = daftarBucket(rentang.start, rentang.end, granularitas);
  const idxBucket = {};
  buckets.forEach(function (b, i) { b.masuk = 0; b.keluar = 0; idxBucket[b.kunci] = i; });
  let saldoAwal = 0;
  allRows.forEach(function (r) {
    const net = r.jenis === 'Masuk' ? r.jumlah : -r.jumlah;
    if (tanggalSaja(r.tanggal).getTime() < rentang.start.getTime()) { saldoAwal += net; return; }
    if (!dalamRentang(r.tanggal, rentang.start, rentang.end)) return;
    const i = idxBucket[kunciBucket(r.tanggal, granularitas)];
    if (i === undefined) return;
    if (r.jenis === 'Masuk') buckets[i].masuk += r.jumlah; else buckets[i].keluar += r.jumlah;
  });
  let berjalan = saldoAwal;
  const kunciHariIni = kunciBucket(hariIni, granularitas);
  buckets.forEach(function (b) {
    berjalan += b.masuk - b.keluar;
    b.saldo = berjalan;
    b.masaDepan = b.kunci > kunciHariIni;
  });

  // ---- Tren 6 periode (berakhir di periode terpilih) ----
  const periodeAkhirTren = rentang.periodeKey || bulanKeyDariTanggalCutoff(
    rentang.end.getTime() > hariIni.getTime() ? hariIni : rentang.end);
  const kunciTren = [periodeAkhirTren];
  while (kunciTren.length < 6) kunciTren.unshift(periodeSebelumnya(kunciTren[0]));
  const trenMap = {};
  kunciTren.forEach(function (k) { trenMap[k] = { masuk: 0, keluar: 0 }; });
  allRows.forEach(function (r) {
    const k = bulanKeyDariTanggalCutoff(r.tanggal);
    if (!trenMap[k]) return;
    if (r.jenis === 'Masuk') trenMap[k].masuk += r.jumlah; else trenMap[k].keluar += r.jumlah;
  });
  const perBulan = kunciTren.map(function (k) {
    const p = k.split('-').map(Number);
    return { bulan: k, label: NAMA_BULAN_PENDEK_ID[p[1] - 1] + ' ' + String(p[0]).slice(2), labelPanjang: namaPeriode(k), masuk: trenMap[k].masuk, keluar: trenMap[k].keluar };
  });

  // ---- Budget (rinci per sub-kategori, lihat BudgetRinci.gs) ----
  const bulanBudgetKey = (bulanBudget && /^\d{4}-\d{2}$/.test(bulanBudget))
    ? bulanBudget
    : (rentang.periodeKey || bulanKeyDariTanggalCutoff(hariIni));
  const rentangBudget = rentangPeriodeBudget(bulanBudgetKey);
  const rinciSemua = bacaBudgetRinci();
  const analisa = hitungAnalisaBudget(bulanBudgetKey, allItems, hariIni, rinciSemua);
  const realisasi = hitungRealisasiGrup(itemsKeluarRentang, buatPenentuBudget(rinciSemua));

  return {
    opsi: normalisasiOpsiRentang(opsi),
    tipe: rentang.tipe,
    judul: rentang.judul,
    labelRentang: rentang.label,
    mulai: isoTanggal(rentang.start),
    akhir: isoTanggal(rentang.end),
    periodeKey: rentang.periodeKey,
    ringkasan: ringkasan,
    pembanding: pembanding,
    perKategori: keDaftar(perKategoriKeluarMap),
    perKategoriMasuk: keDaftar(perKategoriMasukMap),
    perSub: realisasi.perSub,
    perUntuk: realisasi.perUntuk,
    perDompet: realisasi.perDompet,
    tanpaSub: tanpaSub,
    terbesar: terbesar ? { nama: terbesar.nama, harga: terbesar.harga, kategori: terbesar.kategori, tanggal: tglId(terbesar.tanggal) } : null,
    granularitas: granularitas,
    arusKas: buckets,
    saldoAwal: saldoAwal,
    saldoAkhir: berjalan,
    perBulan: perBulan,
    daftarPeriode: buatDaftarPeriode(allRows),
    bulanBudget: bulanBudgetKey,
    bulanBudgetNama: namaPeriode(bulanBudgetKey),
    bulanBudgetLabel: rentangTeksId(rentangBudget.start, rentangBudget.end),
    budget: analisa.budget,
    budgetTotal: analisa.total,
    budgetDompet: analisa.dompet,
    budgetUntuk: analisa.untuk,
    budgetKelompok: analisa.kelompok,
    budgetKonsentrasi: analisa.konsentrasi,
    budgetDirinci: analisa.adaRincian,
    pengaturanBudget: getPengaturanBudget(),
    diperbarui: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm')
  };
}

// ============ FORM SIDEBAR ============
function showForm() {
  const html = HtmlService.createTemplateFromFile('Form')
    .evaluate()
    .setTitle('Input Transaksi Keuangan')
    .setWidth(380);
  SpreadsheetApp.getUi().showSidebar(html);
}

function getKategoriList(jenis) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_KATEGORI);
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  const colIndex = jenis === 'Masuk' ? 0 : 1;
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const val = data[i][colIndex];
    if (val) list.push(val);
  }
  return list;
}

// ============ IDENTIFIKASI FOTO DENGAN AI (OpenRouter + Mistral + Gemini, cadangan otomatis) ============
// Urutan percobaan: OpenRouter (berbayar, paling stabil) → Mistral (gratis) → beberapa model Gemini (gratis).
// Penyedia yang API key-nya belum diisi otomatis dilewati.
const MISTRAL_KEY_PROP = 'MISTRAL_API_KEY';
const MISTRAL_MODEL = 'mistral-small-latest';
const OPENROUTER_KEY_PROP = 'OPENROUTER_API_KEY';
// Model dicoba berurutan oleh OpenRouter sendiri (fallback di sisi server mereka).
const OPENROUTER_MODELS = ['google/gemini-3.1-flash-lite', 'google/gemini-2.5-flash'];
// Router gratis OpenRouter (tanpa top-up, ±50 permintaan/hari, model dipilih otomatis yang bisa baca gambar).
const OPENROUTER_MODEL_GRATIS = 'openrouter/free';
const GEMINI_MODEL_CADANGAN = ['gemini-flash-lite-latest', 'gemini-2.5-flash'];
const AI_BATAS_WAKTU_MS = 240000; // berhenti mencoba setelah ±4 menit (batas Apps Script 6 menit)

const FORMAT_JSON_AI =
  '\nBalas HANYA dengan JSON valid tanpa teks lain, dengan bentuk persis: ' +
  '{"tanggal":"yyyy-MM-dd","jenis":"Keluar","toko":"","items":[{"nama":"","harga":0,"kategori":"","subKategori":""}],"jumlah":0}';

/**
 * Return: { tanggal, jenis, kategori, deskripsi, jumlah, toko, items: [{nama, harga, kategori, subKategori}], sumberAI }
 */
function analisisFotoAI(base64Data, mimeType) {
  const props = PropertiesService.getScriptProperties();
  const kunciMistral = props.getProperty(MISTRAL_KEY_PROP);
  const kunciGemini = props.getProperty(GEMINI_KEY_PROP);
  const kunciOpenRouter = props.getProperty(OPENROUTER_KEY_PROP);
  if (!kunciMistral && !kunciGemini && !kunciOpenRouter) {
    throw new Error('Fitur baca nota dengan AI belum aktif untuk akun ini. Hubungi penjual lewat WhatsApp untuk mengaktifkan, atau isi transaksi secara manual.');
  }

  const cleanBase64 = base64Data.indexOf(',') > -1 ? base64Data.split(',')[1] : base64Data;
  const mime = mimeType || 'image/jpeg';

  const kategoriKeluar = getKategoriList('Keluar');
  const kategoriMasuk = getKategoriList('Masuk');
  const daftarKategoriKeluarStr = (kategoriKeluar.length ? kategoriKeluar : ['Lain-lain']).join(', ');
  const daftarKategoriMasukStr = (kategoriMasuk.length ? kategoriMasuk : ['Lain-lain']).join(', ');
  const petaSub = getDaftarSubKategori();
  const daftarSubStr = Object.keys(petaSub).map(function (k) {
    return k + ': ' + petaSub[k].map(function (x) { return x.nama; }).join(' / ');
  }).join('; ');

  const prompt =
    'Anda adalah asisten pencatatan keuangan. Lihat gambar ini (struk belanja, nota, invoice, atau bukti transfer bank).\n' +
    'ATURAN PALING PENTING: tulis SETIAP baris barang/jasa yang tercetak di struk/nota sebagai objek TERPISAH di array "items". ' +
    'JANGAN menggabungkan beberapa barang menjadi satu, JANGAN meringkas, JANGAN hanya mengambil item pertama atau item termahal. ' +
    'Kalau di struk ada 12 baris barang maka "items" harus berisi 12 objek. Baca struk dari atas sampai bawah sampai tuntas.\n' +
    'Satu struk BISA berisi barang dari kategori berbeda (misal makanan, obat, dan pulsa di 1 struk minimarket), ' +
    'jadi tentukan kategori untuk SETIAP item secara terpisah, jangan disamaratakan.\n' +
    'Field: tanggal (yyyy-MM-dd), jenis ("Masuk" atau "Keluar"), toko (nama toko/merchant/pengirim, singkat, tanpa koma), ' +
    'items (array {nama, harga, kategori}), jumlah (total akhir yang dibayar/diterima, integer).\n' +
    'Jika gambar adalah struk belanja/pembayaran maka jenis = "Keluar". Jika bukti transfer masuk/gaji/pendapatan maka jenis = "Masuk". ' +
    'Jika tanggal tidak terlihat jelas, gunakan tanggal hari ini (' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd') + '). ' +
    '"nama" = nama barang singkat tanpa harga/qty. "harga" = harga total baris itu (harga satuan x qty bila qty > 1), integer murni tanpa titik/koma/Rp. ' +
    'Jika jenis = "Keluar", "kategori" tiap item WAJIB salah satu dari: ' + daftarKategoriKeluarStr + '. ' +
    'Jika jenis = "Masuk", "kategori" tiap item WAJIB salah satu dari: ' + daftarKategoriMasukStr + '. ' +
    'Jika tidak yakin, pakai "Lain-lain". ' +
    'Total semua "harga" idealnya mendekati "jumlah" (boleh beda sedikit karena pajak/diskon/ongkir). ' +
    'Jika bukti transfer/gaji tanpa rincian barang, isi "items" dengan satu objek saja. ' +
    (daftarSubStr ? 'Untuk pengeluaran, isi juga "subKategori" tiap item HANYA jika jelas cocok dengan salah satu sub-kategori milik kategorinya berikut ini, ' +
      'tulis persis sama; jika tidak ada yang cocok isi string kosong. Daftar sub-kategori per kategori: ' + daftarSubStr + '. ' : '') +
    'Jangan pakai tanda koma di dalam nama toko maupun nama item.';

  const percobaan = [];
  if (kunciOpenRouter) {
    percobaan.push({ nama: 'OpenRouter', jalan: function () { return panggilOpenRouter(kunciOpenRouter, prompt + FORMAT_JSON_AI, mime, cleanBase64, false); } });
  }
  if (kunciMistral) {
    percobaan.push({ nama: 'Mistral', jalan: function () { return panggilMistral(kunciMistral, prompt + FORMAT_JSON_AI, mime, cleanBase64); } });
  }
  if (false) {
    percobaan.push({ nama: 'OpenRouter gratis', jalan: function () { return panggilOpenRouter(kunciOpenRouter, prompt + FORMAT_JSON_AI, mime, cleanBase64, true); } });
  }
  if (kunciGemini) {
    [GEMINI_MODEL].concat(GEMINI_MODEL_CADANGAN)
      .filter(function (m, i, a) { return a.indexOf(m) === i; })
      .forEach(function (m) {
        percobaan.push({ nama: 'Gemini (' + m + ')', jalan: function () { return panggilGemini(kunciGemini, m, prompt, mime, cleanBase64); } });
      });
  }

  const mulai = Date.now();
  const gagal = [];
  let hasil = null, sumber = '';
  for (let i = 0; i < percobaan.length && !hasil; i++) {
    if (Date.now() - mulai > AI_BATAS_WAKTU_MS) { gagal.push('waktu habis'); break; }
    try {
      const teks = percobaan[i].jalan();
      hasil = bacaJsonAI(teks);
      sumber = percobaan[i].nama;
    } catch (e) {
      gagal.push(percobaan[i].nama + ': ' + e.message);
    }
  }
  if (!hasil) {
    throw new Error('Semua layanan AI sedang gagal, coba lagi sebentar atau isi manual. (' + gagal.join(' | ').substring(0, 400) + ')');
  }

  hasil.jumlah = Number(String(hasil.jumlah).replace(/[^0-9]/g, '')) || 0;
  if (hasil.jenis !== 'Masuk' && hasil.jenis !== 'Keluar') hasil.jenis = 'Keluar';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(hasil.tanggal || ''))) hasil.tanggal = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const daftarKategoriValid = hasil.jenis === 'Masuk' ? kategoriMasuk : kategoriKeluar;
  const itemsRinci = bersihkanItemsAI(hasil.items, daftarKategoriValid, hasil.jenis === 'Keluar' ? petaSub : {});

  hasil.kategori = ringkasKategoriItems(itemsRinci, 'Lain-lain');
  hasil.deskripsi = susunDeskripsiItemHarga(hasil.toko, itemsRinci);
  hasil.items = itemsRinci;
  hasil.sumberAI = sumber;
  return hasil;
}

// Mengambil objek JSON dari jawaban AI (membuang ```json ... ``` bila ada).
function bacaJsonAI(teks) {
  let t = String(teks || '').trim();
  const pagar = t.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (pagar) t = pagar[1].trim();
  const awal = t.indexOf('{'), akhir = t.lastIndexOf('}');
  if (awal === -1 || akhir <= awal) throw new Error('jawaban bukan JSON');
  const obj = JSON.parse(t.substring(awal, akhir + 1));
  if (!obj || !Array.isArray(obj.items)) throw new Error('JSON tanpa daftar items');
  return obj;
}

function pesanErrorSingkat(status, teks) {
  let pesan = '';
  try { const j = JSON.parse(teks); pesan = (j.error && (j.error.message || j.error)) || j.message || j.detail || ''; } catch (e) {}
  if (typeof pesan !== 'string') pesan = JSON.stringify(pesan);
  pesan = String(pesan || teks || '').replace(/\s+/g, ' ').substring(0, 140);
  if (status === 401 || status === 403) return 'API key ditolak (' + status + ')';
  if (status === 402) return 'saldo/kredit habis (402)';
  if (status === 429) return 'kena limit/kuota (429)';
  if (status === 503 || status === 502 || status === 500) return 'server sibuk (' + status + ')';
  if (status === 404) return 'model tidak ditemukan (404)';
  return 'status ' + status + ': ' + pesan;
}

// Satu kali coba ulang untuk error sementara (sibuk/limit).
function ambilDenganCobaUlang(url, options) {
  let res;
  for (let k = 1; k <= 2; k++) {
    res = UrlFetchApp.fetch(url, options);
    const st = res.getResponseCode();
    if (st === 200 || [429, 500, 502, 503].indexOf(st) === -1 || k === 2) return res;
    Utilities.sleep(1500);
  }
  return res;
}

function panggilMistral(apiKey, prompt, mime, base64) {
  const payload = {
    model: MISTRAL_MODEL,
    messages: [{
      role: 'user',
      content: [
        { type: 'text', text: prompt },
        { type: 'image_url', image_url: 'data:' + mime + ';base64,' + base64 }
      ]
    }],
    response_format: { type: 'json_object' },
    temperature: 0.1,
    max_tokens: 8192
  };
  const res = ambilDenganCobaUlang('https://api.mistral.ai/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const status = res.getResponseCode(), teks = res.getContentText();
  if (status !== 200) throw new Error(pesanErrorSingkat(status, teks));
  return teksDariChoices(JSON.parse(teks));
}

// Ambil teks dari jawaban format OpenAI (dipakai Mistral & OpenRouter).
function teksDariChoices(j) {
  if (j && j.error) throw new Error(String(j.error.message || j.error).substring(0, 140));
  const pilihan = j.choices && j.choices[0];
  if (!pilihan) throw new Error('jawaban kosong');
  if (pilihan.finish_reason === 'length') throw new Error('jawaban terpotong (nota terlalu panjang)');
  const isi = pilihan.message && pilihan.message.content;
  if (Array.isArray(isi)) {
    return isi.filter(function (c) { return c && c.type === 'text'; }).map(function (c) { return c.text || ''; }).join('');
  }
  return String(isi || '');
}

function panggilOpenRouter(apiKey, prompt, mime, base64, gratis) {
  const payload = {
    messages: [{
      role: 'user',
      content: [
        { type: 'text', text: prompt },
        { type: 'image_url', image_url: { url: 'data:' + mime + ';base64,' + base64 } }
      ]
    }],
    temperature: 0.1,
    max_tokens: 8192
  };
  if (gratis) {
    payload.model = OPENROUTER_MODEL_GRATIS; // tanpa response_format agar lebih banyak model gratis bisa dipilih
  } else {
    payload.models = OPENROUTER_MODELS;
    payload.response_format = { type: 'json_object' };
  }
  const res = ambilDenganCobaUlang('https://openrouter.ai/api/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey, 'X-Title': 'Catatan Keuangan' },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const status = res.getResponseCode(), teks = res.getContentText();
  if (status !== 200) throw new Error(pesanErrorSingkat(status, teks));
  const j = JSON.parse(teks);
  const hasil = teksDariChoices(j);
  if (gratis && j.model) console.log('OpenRouter gratis memakai model: ' + j.model);
  return hasil;
}

function panggilGemini(apiKey, model, prompt, mime, base64) {
  const payload = {
    contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: mime, data: base64 } }] }],
    generationConfig: {
      responseMimeType: 'application/json',
      responseSchema: {
        type: 'OBJECT',
        properties: {
          tanggal: { type: 'STRING' },
          jenis: { type: 'STRING' },
          toko: { type: 'STRING' },
          items: {
            type: 'ARRAY',
            items: {
              type: 'OBJECT',
              properties: {
                nama: { type: 'STRING' },
                harga: { type: 'INTEGER' },
                kategori: { type: 'STRING' },
                subKategori: { type: 'STRING' }
              },
              required: ['nama', 'harga', 'kategori']
            }
          },
          jumlah: { type: 'INTEGER' }
        },
        required: ['tanggal', 'jenis', 'toko', 'items', 'jumlah']
      },
      maxOutputTokens: 8192,
      temperature: 0.1
    }
  };
  const res = ambilDenganCobaUlang('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const status = res.getResponseCode(), teks = res.getContentText();
  if (status !== 200) throw new Error(pesanErrorSingkat(status, teks));
  const j = JSON.parse(teks);
  if (!j.candidates || !j.candidates.length) {
    const blok = j.promptFeedback && j.promptFeedback.blockReason;
    throw new Error(blok ? 'foto diblokir filter (' + blok + ')' : 'jawaban kosong');
  }
  const kandidat = j.candidates[0];
  if (kandidat.finishReason === 'MAX_TOKENS') throw new Error('jawaban terpotong (nota terlalu panjang)');
  return ((kandidat.content && kandidat.content.parts) || []).map(function (p) { return p.text || ''; }).join('');
}

// ============ SETUP & TES AI ============
function setupApiKeyMistral() {
  const ui = SpreadsheetApp.getUi();
  const info = ui.alert(
    'Setup API Key Mistral (gratis, tanpa kartu kredit)',
    '1. Buka https://console.mistral.ai lalu daftar/login.\n' +
    '2. Verifikasi nomor HP dan pilih paket gratis (Free / Experiment).\n' +
    '3. Buka menu API Keys > Create new key, lalu salin key-nya.\n\n' +
    'Klik OK jika sudah siap menempelkan API Key.',
    ui.ButtonSet.OK_CANCEL
  );
  if (info !== ui.Button.OK) return;
  const resp = ui.prompt('Tempel API Key Mistral di bawah ini (kosongkan untuk menghapus):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const key = resp.getResponseText().trim();
  const props = PropertiesService.getScriptProperties();
  if (key) { props.setProperty(MISTRAL_KEY_PROP, key); ui.alert('API Key Mistral tersimpan. Jalankan menu "Tes Koneksi AI" untuk mengecek.'); }
  else { props.deleteProperty(MISTRAL_KEY_PROP); ui.alert('API Key Mistral dihapus.'); }
}

function setupApiKeyOpenRouter() {
  const ui = SpreadsheetApp.getUi();
  const info = ui.alert(
    'Setup API Key OpenRouter (berbayar, opsional)',
    'Tanpa top-up: dipakai model GRATIS (±50 nota/hari) sebagai cadangan sesudah Mistral.\n' +
    'Kalau ada saldo: Gemini 3.1 Flash Lite dipakai PERTAMA (±Rp25 per nota).\n\n' +
    '1. Buka https://openrouter.ai lalu daftar/login (bisa pakai akun Google).\n' +
    '2. (Opsional) Menu Credits > Add Credits untuk isi saldo.\n' +
    '3. Menu Keys > Create Key, lalu salin key-nya.\n\n' +
    'Klik OK jika sudah siap menempelkan API Key.',
    ui.ButtonSet.OK_CANCEL
  );
  if (info !== ui.Button.OK) return;
  const resp = ui.prompt('Tempel API Key OpenRouter di bawah ini (kosongkan untuk menghapus):', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const key = resp.getResponseText().trim();
  const props = PropertiesService.getScriptProperties();
  if (key) { props.setProperty(OPENROUTER_KEY_PROP, key); ui.alert('API Key OpenRouter tersimpan. Jalankan menu "Tes Koneksi AI" untuk mengecek.'); }
  else { props.deleteProperty(OPENROUTER_KEY_PROP); ui.alert('API Key OpenRouter dihapus. AI kembali memakai Mistral/Gemini gratis.'); }
}

// Mengecek setiap penyedia AI dengan permintaan teks kecil (tanpa foto).
function tesKoneksiAI() {
  const ui = SpreadsheetApp.getUi();
  const hasil = cekKoneksiAI();
  ui.alert('Tes Koneksi AI', hasil.map(function (h) { return (h.ok ? '✅ ' : '❌ ') + h.nama + ' — ' + h.ket; }).join('\n') ||
    'Belum ada API key. Isi lewat menu Setup API Key AI.', ui.ButtonSet.OK);
}

function cekKoneksiAI() {
  const props = PropertiesService.getScriptProperties();
  const kunciMistral = props.getProperty(MISTRAL_KEY_PROP);
  const kunciGemini = props.getProperty(GEMINI_KEY_PROP);
  const kunciOpenRouter = props.getProperty(OPENROUTER_KEY_PROP);
  const hasil = [];
  function uji(nama, fn) {
    const t0 = Date.now();
    try { fn(); hasil.push({ nama: nama, ok: true, ket: 'OK (' + ((Date.now() - t0) / 1000).toFixed(1) + ' dtk)' }); }
    catch (e) { hasil.push({ nama: nama, ok: false, ket: e.message }); }
  }
  if (kunciOpenRouter) {
    uji('OpenRouter (' + OPENROUTER_MODELS[0] + ')', function () {
      const res = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + kunciOpenRouter, 'X-Title': 'Catatan Keuangan' },
        payload: JSON.stringify({ models: OPENROUTER_MODELS, messages: [{ role: 'user', content: 'Balas satu kata: OK' }], max_tokens: 16 })
      });
      if (res.getResponseCode() !== 200) throw new Error(pesanErrorSingkat(res.getResponseCode(), res.getContentText()));
    });
    // Info sisa saldo (kalau tersedia); gagal di sini tidak dianggap error.
    try {
      const r = UrlFetchApp.fetch('https://openrouter.ai/api/v1/credits', { headers: { Authorization: 'Bearer ' + kunciOpenRouter }, muteHttpExceptions: true });
      if (r.getResponseCode() === 200) {
        const d = JSON.parse(r.getContentText()).data || {};
        const sisa = Number(d.total_credits || 0) - Number(d.total_usage || 0);
        if (isFinite(sisa)) hasil[hasil.length - 1].ket += ' · sisa saldo $' + sisa.toFixed(2);
      }
    } catch (e) {}
    uji('OpenRouter gratis (' + OPENROUTER_MODEL_GRATIS + ')', function () {
      const res = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + kunciOpenRouter, 'X-Title': 'Catatan Keuangan' },
        payload: JSON.stringify({ model: OPENROUTER_MODEL_GRATIS, messages: [{ role: 'user', content: 'Balas satu kata: OK' }], max_tokens: 16 })
      });
      if (res.getResponseCode() !== 200) throw new Error(pesanErrorSingkat(res.getResponseCode(), res.getContentText()));
    });
  }
  if (kunciMistral) {
    uji('Mistral (' + MISTRAL_MODEL + ')', function () {
      const res = UrlFetchApp.fetch('https://api.mistral.ai/v1/chat/completions', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + kunciMistral },
        payload: JSON.stringify({ model: MISTRAL_MODEL, messages: [{ role: 'user', content: 'Balas satu kata: OK' }], max_tokens: 5 })
      });
      if (res.getResponseCode() !== 200) throw new Error(pesanErrorSingkat(res.getResponseCode(), res.getContentText()));
    });
  }
  if (kunciGemini) {
    [GEMINI_MODEL].concat(GEMINI_MODEL_CADANGAN).forEach(function (m) {
      uji('Gemini (' + m + ')', function () {
        const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          headers: { 'x-goog-api-key': kunciGemini },
          payload: JSON.stringify({ contents: [{ parts: [{ text: 'Balas satu kata: OK' }] }], generationConfig: { maxOutputTokens: 5 } })
        });
        if (res.getResponseCode() !== 200) throw new Error(pesanErrorSingkat(res.getResponseCode(), res.getContentText()));
      });
    });
  }
  return hasil;
}

function bersihkanItemsAI(items, daftarKategoriValid, petaSub) {
  petaSub = petaSub || {};
  if (!Array.isArray(items)) return [];
  const daftarValid = (daftarKategoriValid && daftarKategoriValid.length) ? daftarKategoriValid : ['Lain-lain'];
  return items
    .map(function (it) {
      if (!it || typeof it !== 'object') {
        return { nama: String(it || '').trim().replace(/,/g, ''), harga: 0, kategori: daftarValid[0], subKategori: '' };
      }
      const nama = String(it.nama || it.name || '').trim().replace(/,/g, '');
      const hargaMentah = it.harga != null ? it.harga : (it.price != null ? it.price : 0);
      const harga = Number(String(hargaMentah).replace(/[^0-9]/g, '')) || 0;
      let kategori = String(it.kategori || it.category || '').trim();
      const cocok = daftarValid.filter(function (k) { return String(k).toLowerCase() === kategori.toLowerCase(); });
      kategori = cocok.length ? cocok[0] : (daftarValid.indexOf('Lain-lain') > -1 ? 'Lain-lain' : daftarValid[0]);
      // Sub-kategori hanya dipakai bila persis ada di daftar sub kategori tersebut.
      const subMentah = String(it.subKategori || '').trim().toLowerCase();
      const subValid = (petaSub[kategori] || []).filter(function (x) { return x.nama.toLowerCase() === subMentah; })[0];
      return { nama: nama, harga: harga, kategori: kategori, subKategori: subValid ? subValid.nama : '' };
    })
    .filter(function (it) { return it.nama.length > 0; });
}

/**
 * Kategori ringkasan dari item: 1 kategori unik -> itu; >1 -> "Multi Kategori".
 */
function ringkasKategoriItems(items, fallback) {
  const unik = [];
  (items || []).forEach(function (it) {
    if (it && it.kategori && unik.indexOf(it.kategori) === -1) unik.push(it.kategori);
  });
  if (unik.length === 1) return unik[0];
  if (unik.length > 1) return 'Multi Kategori';
  return fallback || 'Lain-lain';
}

function susunDeskripsiItemHarga(toko, items) {
  const namaToko = (toko || '').toString().trim().replace(/,/g, '');
  const bagianItem = (items || [])
    .filter(function (it) { return it && it.nama; })
    .map(function (it) { return it.nama + ' (' + formatRupiah(it.harga) + ')'; });

  const parts = [];
  if (namaToko) parts.push(namaToko);
  parts.push.apply(parts, bagianItem);
  return parts.join(', ');
}

// ============ SIMPAN TRANSAKSI ============
/**
 * data = { tanggal, jenis, kategori, deskripsi, jumlah, fotoBase64?, fotoMime?, fotoNama?, fotoUrl?, items? }
 * Jumlah & kategori ringkasan selalu dihitung ulang dari items.
 */
function saveTransaction(data) {
  let fotoUrl = data.fotoUrl || '';
  if (!fotoUrl && data.fotoBase64) {
    fotoUrl = simpanFotoKeDrive(data.fotoBase64, data.fotoMime, data.fotoNama);
  }

  const items = (data.items && data.items.length)
    ? bersihkanItemsManual(data.items)
    : [{ nama: data.deskripsi || data.kategori || 'Transaksi', harga: Number(data.jumlah) || 0, kategori: data.kategori || 'Lain-lain' }];

  const totalItems = items.reduce(function (s, it) { return s + (Number(it.harga) || 0); }, 0);
  const jumlahFinal = totalItems > 0 ? totalItems : (Number(data.jumlah) || 0);
  const kategoriFinal = ringkasKategoriItems(items, data.kategori);

  const hasil = appendTransaksiRow({
    tanggal: data.tanggal,
    jenis: data.jenis,
    kategori: kategoriFinal,
    deskripsi: data.deskripsi,
    jumlah: jumlahFinal,
    fotoUrl: fotoUrl,
    toko: data.toko
  });

  simpanItemTransaksi(hasil.id, data.tanggal, data.jenis, items);
  return hasil;
}

function appendTransaksiRow(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!sh) throw new Error('Sheet Transaksi belum ada. Jalankan Setup Awal dulu.');

  pastikanKolomToko(sh);
  const id = Utilities.getUuid().slice(0, 8);
  const now = new Date();

  sh.appendRow([
    id,
    data.tanggal,
    data.jenis,
    data.kategori,
    data.deskripsi,
    Number(data.jumlah),
    data.fotoUrl || '',
    now,
    String(data.toko || '').trim().replace(/,/g, '')
  ]);

  return { success: true, message: 'Transaksi berhasil disimpan!', id: id };
}

/**
 * Memastikan sheet Transaksi punya header kolom I "Toko" (untuk spreadsheet lama
 * yang dibuat sebelum kolom ini ada). Aman dipanggil berulang.
 */
function pastikanKolomToko(sh) {
  if (String(sh.getRange(1, 9).getValue() || '').trim() !== 'Toko') {
    sh.getRange(1, 9).setValue('Toko').setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
}

function simpanItemTransaksi(idTransaksi, tanggal, jenis, items) {
  if (!items || !items.length) return;
  const sh = ambilItemTransaksiSheet();
  const baris = items
    .map(function (it) {
      const nama = it && (it.nama || it.name) ? String(it.nama || it.name).trim() : '';
      const harga = Number(it && (it.harga != null ? it.harga : it.price)) || 0;
      const kategori = it && it.kategori ? String(it.kategori).trim() : 'Lain-lain';
      const sub = it && (it.subKategori || it.sub) ? String(it.subKategori || it.sub).trim() : '';
      const untuk = jenis === 'Keluar' && it && String(it.untuk || '').trim() ? pastikanUntuk(it.untuk) : '';
      return nama ? [idTransaksi, tanggal, jenis, nama, harga, kategori, sub, untuk] : null;
    })
    .filter(function (r) { return r !== null; });

  if (baris.length) {
    sh.getRange(sh.getLastRow() + 1, 1, baris.length, 8).setValues(baris);
  }
}

function ambilItemTransaksiSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_ITEM_TRANSAKSI);
  if (!sh) {
    sh = ss.insertSheet(SHEET_ITEM_TRANSAKSI);
    sh.appendRow(['ID Transaksi', 'Tanggal', 'Jenis', 'Nama Item', 'Harga', 'Kategori', 'Sub Kategori', 'Untuk']);
    sh.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
  // Sheet lama: tambahkan header kolom G "Sub Kategori".
  if (String(sh.getRange(1, 7).getValue() || '').trim() !== 'Sub Kategori') {
    sh.getRange(1, 7).setValue('Sub Kategori').setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
  // Kolom H "Untuk" (untuk siapa, diisi hanya bila dipilih sendiri di transaksi).
  if (String(sh.getRange(1, 8).getValue() || '').trim() !== 'Untuk') {
    sh.getRange(1, 8).setValue('Untuk').setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
  return sh;
}

function ambilItemTransaksi() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_ITEM_TRANSAKSI);
  if (!sh || sh.getLastRow() < 2) return [];
  const data = sh.getDataRange().getValues();
  const rows = data.slice(1);
  return rows.map(function (r) {
    let tgl = r[1];
    if (!(tgl instanceof Date)) {
      tgl = parseTanggalStr(String(tgl).substring(0, 10));
    }
    return {
      idTransaksi: r[0],
      tanggal: tgl,
      jenis: r[2],
      nama: r[3],
      harga: Number(r[4]) || 0,
      kategori: r[5] || 'Lain-lain',
      sub: String(r[6] || '').trim(),
      untuk: String(r[7] || '').trim()
    };
  });
}

function getRincianItem(idTransaksi) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_ITEM_TRANSAKSI);
  if (!sh || sh.getLastRow() < 2) return [];
  const data = sh.getDataRange().getValues();
  const hasil = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(idTransaksi)) {
      hasil.push({ nama: data[i][3], harga: Number(data[i][4]) || 0, kategori: data[i][5] || 'Lain-lain', subKategori: String(data[i][6] || '').trim(), untuk: String(data[i][7] || '').trim() });
    }
  }
  return hasil;
}

function getRincianItemBudget(kategori, bulanBudget) {
  const bulanBudgetKey = (bulanBudget && /^\d{4}-\d{2}$/.test(bulanBudget))
    ? bulanBudget
    : bulanKeyDariTanggalCutoff(new Date());
  return getRincianItemKategori(kategori, { tipe: 'periode', periode: bulanBudgetKey }, 'Keluar');
}

// Rincian item satu kategori pada rentang dashboard yang dipilih (terbaru di atas).
function getRincianItemKategori(kategori, opsi, jenis) {
  jenis = jenis === 'Masuk' ? 'Masuk' : 'Keluar';
  const rentang = rentangDariOpsi(opsi);
  const items = ambilItemTransaksi().filter(function (it) {
    return it.jenis === jenis &&
      String(it.kategori) === String(kategori) &&
      dalamRentang(it.tanggal, rentang.start, rentang.end);
  });
  items.sort(function (a, b) { return b.tanggal.getTime() - a.tanggal.getTime(); });
  return items.map(function (it) {
    return { idTransaksi: it.idTransaksi, nama: it.nama, harga: it.harga, tanggal: tglId(it.tanggal) };
  });
}

function simpanFotoKeDrive(base64Data, mimeType, fileName) {
  const props = PropertiesService.getScriptProperties();
  const folderId = props.getProperty(FOLDER_PROP_KEY);
  const folder = DriveApp.getFolderById(folderId);

  const cleanBase64 = base64Data.indexOf(',') > -1 ? base64Data.split(',')[1] : base64Data;
  const bytes = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', fileName || ('bukti_' + new Date().getTime() + '.jpg'));

  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

// ============ EDIT & HAPUS TRANSAKSI ============
function cariBarisById(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function urutkanTransaksiTerbaru(rows) {
  return rows.slice().sort(function (a, b) {
    const tA = a.tanggal.getTime(), tB = b.tanggal.getTime();
    if (tB !== tA) return tB - tA;
    const dA = (a.dicatatPada instanceof Date) ? a.dicatatPada.getTime() : 0;
    const dB = (b.dicatatPada instanceof Date) ? b.dicatatPada.getTime() : 0;
    if (dB !== dA) return dB - dA;
    return (b.baris || 0) - (a.baris || 0);
  });
}

/**
 * opsi: sama dengan getDashboardData (string lama 'bulanan' dsb tetap didukung).
 * jenis: '' / 'Semua' | 'Masuk' | 'Keluar' | 'TanpaSub' (pengeluaran yang item-nya belum punya sub-kategori)
 */
function getDaftarTransaksi(opsi, cariTeks, jenis) {
  const semua = ambilSemuaTransaksi();
  const rentang = rentangDariOpsi(opsi, semua);

  let rows = semua.filter(function (r) {
    return dalamRentang(r.tanggal, rentang.start, rentang.end);
  });

  if (jenis === 'Masuk' || jenis === 'Keluar') {
    rows = rows.filter(function (r) { return r.jenis === jenis; });
  }

  // Nama item & sub-kategori per transaksi (untuk ditampilkan menggantikan deskripsi).
  const namaItem = {}, subItem = {}, kurangSub = {};
  ambilItemTransaksi().forEach(function (it) {
    const k = String(it.idTransaksi);
    if (!namaItem[k]) { namaItem[k] = []; subItem[k] = []; }
    if (it.nama) namaItem[k].push(String(it.nama));
    if (it.sub && subItem[k].indexOf(it.sub) === -1) subItem[k].push(it.sub);
    if (!it.sub && it.jenis === 'Keluar') kurangSub[k] = true;
  });

  if (jenis === 'TanpaSub') rows = rows.filter(function (r) { return kurangSub[String(r.id)]; });

  const q = (cariTeks || '').trim().toLowerCase();
  if (q) {
    rows = rows.filter(function (r) {
      const teks = [r.deskripsi, r.kategori, r.jenis, r.toko, (namaItem[String(r.id)] || []).join(' '), (subItem[String(r.id)] || []).join(' ')].join(' ').toLowerCase();
      return teks.indexOf(q) > -1;
    });
  }

  rows = urutkanTransaksiTerbaru(rows);

  return rows.slice(0, 300).map(function (r) {
    return {
      id: r.id,
      tanggal: tglId(r.tanggal),
      tanggalIso: isoTanggal(r.tanggal),
      jenis: r.jenis,
      kategori: r.kategori,
      toko: r.toko,
      item: (namaItem[String(r.id)] || []).join(', '),
      sub: (subItem[String(r.id)] || []).join(', '),
      fotoUrl: r.fotoUrl,
      fotoId: idFileDrive(r.fotoUrl),
      jumlah: r.jumlah
    };
  });
}

// ID file Google Drive dari link (…/d/ID/… atau …?id=ID).
function idFileDrive(url) {
  const s = String(url || '');
  const m = s.match(/\/d\/([-\w]{20,})/) || s.match(/[?&]id=([-\w]{20,})/);
  return m ? m[1] : '';
}

/**
 * Foto nota sebuah transaksi (cadangan bila gambar dari Drive tidak bisa tampil langsung).
 * Hanya file yang tercatat di kolom Foto transaksi itu yang bisa diambil.
 */
function getFotoNota(idTransaksi) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_TRANSAKSI);
  if (!sh) throw new Error('Sheet Transaksi belum ada.');
  const rowNum = cariBarisById(sh, idTransaksi);
  if (rowNum === -1) throw new Error('Transaksi tidak ditemukan.');
  const url = String(sh.getRange(rowNum, 7).getValue() || '').trim();
  const fileId = idFileDrive(url);
  if (!fileId) throw new Error('Transaksi ini tidak punya foto nota.');
  const blob = DriveApp.getFileById(fileId).getBlob();
  const bytes = blob.getBytes();
  if (bytes.length > 9 * 1024 * 1024) throw new Error('Foto terlalu besar untuk ditampilkan. Buka lewat Google Drive.');
  return { mime: blob.getContentType() || 'image/jpeg', data: Utilities.base64Encode(bytes), url: url };
}

function getDetailTransaksi(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!sh) throw new Error('Sheet Transaksi belum ada.');

  const rowNum = cariBarisById(sh, id);
  if (rowNum === -1) throw new Error('Transaksi tidak ditemukan (mungkin sudah dihapus/diubah di tempat lain). Silakan refresh daftar.');

  const row = sh.getRange(rowNum, 1, 1, 9).getValues()[0];
  const tz = Session.getScriptTimeZone();
  let tgl = row[1];
  tgl = (tgl instanceof Date) ? Utilities.formatDate(tgl, tz, 'yyyy-MM-dd') : String(tgl).substring(0, 10);

  return {
    id: row[0],
    tanggal: tgl,
    jenis: row[2],
    kategori: row[3],
    deskripsi: row[4],
    jumlah: Number(row[5]) || 0,
    fotoUrl: row[6] || '',
    toko: String(row[8] || '').trim(),
    items: getRincianItem(id)
  };
}

function bersihkanItemsManual(items) {
  if (!Array.isArray(items)) return [];
  return items
    .map(function (it) {
      const nama = String((it && (it.nama || it.name)) || '').trim().replace(/,/g, '');
      const hargaMentah = it && (it.harga != null ? it.harga : it.price);
      const harga = Number(String(hargaMentah == null ? 0 : hargaMentah).replace(/[^0-9]/g, '')) || 0;
      const kategori = String((it && it.kategori) || 'Lain-lain').trim();
      const subKategori = String((it && (it.subKategori || it.sub)) || '').trim().replace(/,/g, ' ');
      return { nama: nama, harga: harga, kategori: kategori, subKategori: subKategori, untuk: String((it && it.untuk) || '').trim() };
    })
    .filter(function (it) { return it.nama.length > 0; });
}

function hapusItemTransaksiById(id) {
  const sh = ambilItemTransaksiSheet();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;
  const data = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = data.length - 1; i >= 0; i--) {
    if (String(data[i][0]) === String(id)) {
      sh.deleteRow(i + 2);
    }
  }
}

/**
 * Perbarui transaksi dari form edit Dashboard.
 * data = { tanggal, jenis, kategori, deskripsi, toko, items: [{nama,harga,kategori}] }
 * TOTAL, KATEGORI, dan (kalau kosong) DESKRIPSI selalu dihitung ulang dari items,
 * jadi mengubah harga/kategori satu item otomatis mengubah total transaksi.
 */
function updateTransaksiLengkap(id, data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!sh) throw new Error('Sheet Transaksi belum ada.');

  const rowNum = cariBarisById(sh, id);
  if (rowNum === -1) throw new Error('Transaksi tidak ditemukan (mungkin sudah dihapus/diubah di tempat lain). Silakan refresh daftar.');

  if (!data || !data.tanggal || !data.jenis) {
    throw new Error('Tanggal dan jenis wajib diisi.');
  }

  const items = bersihkanItemsManual(data.items);
  if (!items.length) {
    throw new Error('Minimal harus ada 1 rincian item (nama item wajib diisi).');
  }

  const jumlahFinal = items.reduce(function (s, it) { return s + (Number(it.harga) || 0); }, 0);
  const kategoriFinal = ringkasKategoriItems(items, data.kategori);
  const deskripsiFinal = (data.deskripsi && String(data.deskripsi).trim())
    ? String(data.deskripsi).trim()
    : susunDeskripsiItemHarga(data.toko, items);

  sh.getRange(rowNum, 2, 1, 5).setValues([[
    data.tanggal, data.jenis, kategoriFinal, deskripsiFinal, jumlahFinal
  ]]);

  pastikanKolomToko(sh);
  sh.getRange(rowNum, 9).setValue(String(data.toko || '').trim().replace(/,/g, ''));

  hapusItemTransaksiById(id);
  simpanItemTransaksi(id, data.tanggal, data.jenis, items);

  return { success: true, message: 'Transaksi berhasil diperbarui!', jumlah: jumlahFinal, kategori: kategoriFinal };
}

function hapusTransaksi(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!sh) throw new Error('Sheet Transaksi belum ada.');

  const rowNum = cariBarisById(sh, id);
  if (rowNum === -1) throw new Error('Transaksi tidak ditemukan (mungkin sudah dihapus di tempat lain). Silakan refresh daftar.');

  sh.deleteRow(rowNum);
  hapusItemTransaksiById(id);

  return { success: true, message: 'Transaksi berhasil dihapus.' };
}

// ============ GENERATE DASHBOARD (di Spreadsheet) ============
function generateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shTrans = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!shTrans || shTrans.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('Belum ada data transaksi untuk dibuatkan dashboard.');
    return;
  }

  let shDash = ss.getSheetByName(SHEET_DASHBOARD);
  if (!shDash) shDash = ss.insertSheet(SHEET_DASHBOARD);

  shDash.clear();
  shDash.getCharts().forEach(function (c) { shDash.removeChart(c); });

  const tz = Session.getScriptTimeZone();
  const data = shTrans.getDataRange().getValues();
  const rows = data.slice(1);

  let totalMasuk = 0, totalKeluar = 0;
  const perBulan = {};

  rows.forEach(function (r) {
    const tanggal = r[1];
    const jenis = r[2];
    const jumlah = Number(r[5]) || 0;

    let bulanKey = 'Tidak diketahui';
    if (tanggal instanceof Date) {
      bulanKey = bulanKeyDariTanggalCutoff(tanggal);
    } else if (typeof tanggal === 'string' && tanggal.length >= 7) {
      bulanKey = bulanKeyDariTanggalCutoff(parseTanggalStr(tanggal.substring(0, 10)));
    }
    if (!perBulan[bulanKey]) perBulan[bulanKey] = { masuk: 0, keluar: 0 };

    if (jenis === 'Masuk') {
      totalMasuk += jumlah;
      perBulan[bulanKey].masuk += jumlah;
    } else {
      totalKeluar += jumlah;
      perBulan[bulanKey].keluar += jumlah;
    }
  });

  const perKategoriKeluar = {};
  ambilItemTransaksi().forEach(function (it) {
    if (it.jenis !== 'Masuk') {
      perKategoriKeluar[it.kategori] = (perKategoriKeluar[it.kategori] || 0) + it.harga;
    }
  });

  const saldo = totalMasuk - totalKeluar;

  shDash.getRange('A1').setValue('📊 DASHBOARD KEUANGAN').setFontSize(18).setFontWeight('bold');
  shDash.getRange('A2').setValue('Terakhir diperbarui: ' + Utilities.formatDate(new Date(), tz, 'dd MMM yyyy HH:mm'));
  shDash.getRange('A2').setFontColor('#666666');

  shDash.getRange('A4').setValue('RINGKASAN').setFontWeight('bold').setBackground('#4a86e8').setFontColor('white');
  shDash.getRange('A4:B4').merge();

  shDash.getRange('A5').setValue('Total Pemasukan');
  shDash.getRange('B5').setValue(totalMasuk).setNumberFormat('Rp #,##0').setFontColor('#0b8043');

  shDash.getRange('A6').setValue('Total Pengeluaran');
  shDash.getRange('B6').setValue(totalKeluar).setNumberFormat('Rp #,##0').setFontColor('#d32f2f');

  shDash.getRange('A7').setValue('Saldo');
  shDash.getRange('B7').setValue(saldo).setNumberFormat('Rp #,##0').setFontWeight('bold')
    .setFontColor(saldo >= 0 ? '#0b8043' : '#d32f2f');

  shDash.getRange('A5:A7').setFontWeight('bold');

  let startRow = 9;
  shDash.getRange(startRow, 1).setValue('REKAP PENGELUARAN PER KATEGORI').setFontWeight('bold').setBackground('#4a86e8').setFontColor('white');
  shDash.getRange(startRow, 1, 1, 2).merge();
  startRow++;
  shDash.getRange(startRow, 1).setValue('Kategori').setFontWeight('bold');
  shDash.getRange(startRow, 2).setValue('Jumlah').setFontWeight('bold');
  startRow++;
  const kategoriKeluarStart = startRow;
  Object.keys(perKategoriKeluar).sort(function (a, b) { return perKategoriKeluar[b] - perKategoriKeluar[a]; }).forEach(function (kat) {
    shDash.getRange(startRow, 1).setValue(kat);
    shDash.getRange(startRow, 2).setValue(perKategoriKeluar[kat]).setNumberFormat('Rp #,##0');
    startRow++;
  });
  const kategoriKeluarEnd = startRow - 1;

  let startRow2 = 9;
  const colBulan = 4;
  shDash.getRange(startRow2, colBulan).setValue('REKAP PER PERIODE BUDGET').setFontWeight('bold').setBackground('#4a86e8').setFontColor('white');
  shDash.getRange(startRow2, colBulan, 1, 3).merge();
  startRow2++;
  shDash.getRange(startRow2, colBulan).setValue('Periode').setFontWeight('bold');
  shDash.getRange(startRow2, colBulan + 1).setValue('Pemasukan').setFontWeight('bold');
  shDash.getRange(startRow2, colBulan + 2).setValue('Pengeluaran').setFontWeight('bold');
  startRow2++;
  const bulanStart = startRow2;
  Object.keys(perBulan).sort().forEach(function (bln) {
    shDash.getRange(startRow2, colBulan).setValue(bln);
    shDash.getRange(startRow2, colBulan + 1).setValue(perBulan[bln].masuk).setNumberFormat('Rp #,##0');
    shDash.getRange(startRow2, colBulan + 2).setValue(perBulan[bln].keluar).setNumberFormat('Rp #,##0');
    startRow2++;
  });
  const bulanEnd = startRow2 - 1;

  shDash.autoResizeColumns(1, 6);

  if (kategoriKeluarEnd >= kategoriKeluarStart) {
    const rangeKategori = shDash.getRange(kategoriKeluarStart - 1, 1, kategoriKeluarEnd - kategoriKeluarStart + 2, 2);
    const pieChart = shDash.newChart()
      .setChartType(Charts.ChartType.PIE)
      .addRange(rangeKategori)
      .setPosition(kategoriKeluarEnd + 3, 1, 0, 0)
      .setOption('title', 'Proporsi Pengeluaran per Kategori')
      .setOption('width', 500)
      .setOption('height', 350)
      .build();
    shDash.insertChart(pieChart);
  }

  if (bulanEnd >= bulanStart) {
    const rangeBulan = shDash.getRange(bulanStart - 1, colBulan, bulanEnd - bulanStart + 2, 3);
    const colChart = shDash.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(rangeBulan)
      .setPosition(kategoriKeluarEnd + 3, 4, 0, 0)
      .setOption('title', 'Pemasukan vs Pengeluaran per Periode')
      .setOption('width', 500)
      .setOption('height', 350)
      .build();
    shDash.insertChart(colChart);
  }

  ss.setActiveSheet(shDash);
  SpreadsheetApp.getUi().alert('Dashboard berhasil diperbarui!');
}

// ============ HELPER DATA & FORMAT ============
function ambilSemuaTransaksi() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_TRANSAKSI);
  if (!sh || sh.getLastRow() < 2) return [];
  const data = sh.getDataRange().getValues();
  const rows = data.slice(1);
  return rows.map(function (r, idx) {
    let tgl = r[1];
    if (!(tgl instanceof Date)) {
      tgl = parseTanggalStr(String(tgl).substring(0, 10));
    }
    let dicatatPada = r[7];
    if (!(dicatatPada instanceof Date)) dicatatPada = null;
    return {
      id: r[0],
      tanggal: tgl,
      jenis: r[2],
      kategori: r[3] || 'Lain-lain',
      deskripsi: r[4],
      jumlah: Number(r[5]) || 0,
      dicatatPada: dicatatPada,
      fotoUrl: String(r[6] || '').trim(),
      toko: String(r[8] || '').trim(),
      baris: idx
    };
  }).filter(function (r) { return r.tanggal instanceof Date && !isNaN(r.tanggal.getTime()); });
}

function parseTanggalStr(str) {
  const parts = str.split('-');
  return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
}

function formatTanggalIndo(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd MMM yyyy');
}

function formatRupiah(n) {
  const neg = n < 0;
  n = Math.abs(Math.round(n));
  let s = String(n);
  let result = '';
  let count = 0;
  for (let i = s.length - 1; i >= 0; i--) {
    result = s[i] + result;
    count++;
    if (count % 3 === 0 && i !== 0) result = '.' + result;
  }
  return (neg ? '-' : '') + 'Rp' + result;
}

function dalamRentang(tgl, start, end) {
  const t = new Date(tgl.getFullYear(), tgl.getMonth(), tgl.getDate()).getTime();
  const s = new Date(start.getFullYear(), start.getMonth(), start.getDate()).getTime();
  const e = new Date(end.getFullYear(), end.getMonth(), end.getDate()).getTime();
  return t >= s && t <= e;
}

/**
 * (Cara lama, tetap disimpan untuk kompatibilitas.)
 * tipe: 'harian' | 'mingguan' | 'bulanan' | 'custom'
 * 'bulanan' memakai periode cut-off (sama dengan Evaluasi Budget).
 */
function hitungRentangLaporan(tipe, args) {
  let start, end, judul;
  const today = new Date();

  if (tipe === 'harian') {
    const tgl = args[1] ? parseTanggalStr(args[1]) : today;
    start = end = tgl;
    judul = 'Laporan Harian — ' + formatTanggalIndo(tgl);
  } else if (tipe === 'mingguan') {
    const acuan = args[1] ? parseTanggalStr(args[1]) : today;
    const hari = acuan.getDay();
    const offsetKeSenin = hari === 0 ? 6 : hari - 1;
    start = new Date(acuan.getFullYear(), acuan.getMonth(), acuan.getDate() - offsetKeSenin);
    end = new Date(start.getFullYear(), start.getMonth(), start.getDate() + 6);
    judul = 'Laporan Mingguan — ' + formatTanggalIndo(start) + ' s/d ' + formatTanggalIndo(end);
  } else if (tipe === 'bulanan') {
    let periodeKey;
    if (args[1] && /^\d{4}-\d{2}$/.test(args[1])) {
      periodeKey = args[1];
    } else {
      periodeKey = bulanKeyDariTanggalCutoff(today);
    }
    const rentangBulan = rentangPeriodeBudget(periodeKey);
    start = rentangBulan.start;
    end = rentangBulan.end;
    judul = 'Laporan Bulanan — ' + formatTanggalIndo(start) + ' s/d ' + formatTanggalIndo(end);
  } else if (tipe === 'custom') {
    if (!args[1] || !args[2]) {
      return { error: 'Format tanggal custom tidak lengkap.' };
    }
    start = parseTanggalStr(args[1]);
    end = parseTanggalStr(args[2]);
    judul = 'Laporan Custom — ' + formatTanggalIndo(start) + ' s/d ' + formatTanggalIndo(end);
  } else {
    return { error: 'Tipe laporan tidak dikenali. Gunakan: harian, mingguan, bulanan, atau custom.' };
  }

  return { start: start, end: end, judul: judul };
}

// ============ BUDGET (PER PERIODE CUT-OFF) ============
function ambilBudgetSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_BUDGET);
  if (!sh) {
    sh = ss.insertSheet(SHEET_BUDGET);
    sh.appendRow(['Bulan (Periode 25-25)', 'Kategori', 'Budget Bulanan (Rp)']);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#4a86e8').setFontColor('#ffffff');
  }
  return sh;
}

function normalisasiBulanKey(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM');
  }
  const s = String(val || '').trim();
  const m = s.match(/^(\d{4})-(\d{1,2})/);
  if (m) return m[1] + '-' + String(m[2]).padStart(2, '0');
  return s;
}

function rentangPeriodeBudget(bulanKey) {
  // Tanggal mulai bisa diatur per periode (lihat BudgetRinci.gs); akhir = sehari sebelum periode berikutnya.
  return { start: mulaiPeriode(bulanKey), end: tambahHari(mulaiPeriode(periodeBerikutnya(bulanKey)), -1) };
}

function bulanKeyDariTanggalCutoff(tgl) {
  let tahun = tgl.getFullYear();
  let bulan = tgl.getMonth();
  if (BUDGET_CUTOFF_TANGGAL > 1 && tgl.getDate() >= BUDGET_CUTOFF_TANGGAL) {
    bulan += 1;
    if (bulan > 11) { bulan = 0; tahun += 1; }
  }
  const key = tahun + '-' + String(bulan + 1).padStart(2, '0');
  // Sesuaikan bila tanggal periode ini / berikutnya diatur sendiri.
  if (Object.keys(bacaPeriodeCustom()).length) {
    const t = tanggalSaja(tgl).getTime();
    if (t < mulaiPeriode(key).getTime()) return periodeSebelumnya(key);
    const lanjut = periodeBerikutnya(key);
    if (t >= mulaiPeriode(lanjut).getTime()) return lanjut;
  }
  return key;
}

function periodeSebelumnya(periodeKey) {
  const parts = periodeKey.split('-').map(Number);
  let tahun = parts[0], bulan = parts[1] - 1;
  bulan -= 1;
  if (bulan < 0) { bulan = 11; tahun -= 1; }
  return tahun + '-' + String(bulan + 1).padStart(2, '0');
}

function getBudgetBulan(bulanKey) {
  const sh = ambilBudgetSheet();
  const data = sh.getDataRange().getValues();
  const hasil = [];
  for (let i = 1; i < data.length; i++) {
    const bln = normalisasiBulanKey(data[i][0]);
    const kat = data[i][1], nom = data[i][2];
    if (bln === bulanKey && kat) hasil.push({ kategori: kat, budget: angkaBudget(nom) });
  }
  return hasil;
}


// ===== investasi.gs =====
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

// ===== BudgetRinci.gs =====
/*************************************************************
 * MODUL BUDGET RINCI (sub-kategori + pembagian dompet Orang 1/Orang 2)
 * - Sheet "Budget Rinci": satu baris = satu sub-kategori budget pada satu periode.
 *   Kolom: ID | Periode (yyyy-MM) | Kategori | Sub Kategori | Budget | Dompet | Untuk | Catatan
 * - Budget sebuah kategori pada suatu periode = jumlah sub-kategorinya.
 *   Kalau kategori itu belum dirinci, dipakai angka lama dari sheet "Budget".
 * - Dompet  = siapa yang memegang uangnya (Orang 1 / Orang 2 / Bagi 2 = dibagi rata).
 * - Untuk   = keperluan siapa. Daftarnya BEBAS diatur dari dashboard (tombol "Atur nama"),
 *   disimpan di sheet "Untuk Siapa".
 * - Transaksi: setiap item bisa diberi sub-kategori (kolom G) dan "untuk siapa" sendiri (kolom H)
 *   di sheet Item Transaksi. Kalau kolom H kosong, ikut sub-kategorinya di budget.
 * - Tanggal periode budget bisa diatur per bulan (sheet "Periode Budget"), mis. gajian maju/mundur.
 *   Yang tidak diatur tetap memakai BUDGET_CUTOFF_TANGGAL di Code.gs.
 *************************************************************/

const SHEET_BUDGET_RINCI = 'Budget Rinci';
const HEADER_BUDGET_RINCI = ['ID', 'Periode', 'Kategori', 'Sub Kategori', 'Budget', 'Dompet', 'Untuk', 'Catatan'];

const DOMPET_LIST = ['Orang 1', 'Orang 2'];          // pemegang uang
const DOMPET_BAGI = 'Bagi 2';                  // dibagi rata ke semua dompet di atas
const BELUM_DIATUR = 'Belum diatur';

// Isi awal daftar "untuk siapa" (setelah itu diatur dari dashboard / sheet "Untuk Siapa").
const SHEET_UNTUK = 'Untuk Siapa';
const UNTUK_AWAL = [['Orang 1', '👨'], ['Orang 2', '👩'], ['Anak', '🧒'], ['Bersama', '🏠'], ['Orang Tua', '👵'], ['Lainnya', '🤝']];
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


function awalJalan_() { CACHE_UNTUK_ = null; CACHE_PERIODE_ = null; }
