# Catatan Keuangan (versi jual)

Aplikasi Android untuk dijual lewat Mine Software. Setiap pembeli masuk dengan akun Google-nya,
lalu aplikasi membuat spreadsheet **"Catatan Keuangan"** di Google Drive pembeli sendiri.
Penjual tidak bisa melihat data pembeli.

- `sumber/` — salinan kode Apps Script asli (aplikasi pribadi). Jangan diubah di sini kecuali untuk ikut memperbarui fitur.
- `tools/bangun.py` — membuat `www/form.html`, `www/dashboard.html`, `www/investasi.html`, `www/gas/kode.js` dari `sumber/` (Baba/Bubu → Orang 1/Orang 2, budget awal 0, dll).
- `www/gas/runtime.js` — pengganti layanan Apps Script (SpreadsheetApp, DriveApp, UrlFetchApp, …) yang bekerja lewat Google Sheets API & Drive API dengan izin `drive.file`.
- `www/index.html` — lisensi → masuk Google → tab Catat / Dashboard / Investasi.
- `native/MainActivity.java` — login Google + jembatan HTTP sinkron.

Memperbarui fitur dari aplikasi pribadi: salin ulang file Apps Script ke `sumber/`, commit, push. Actions membangun APK baru.

Secret repo yang dibutuhkan: `CK_KEYSTORE_B64`, `CK_KEYSTORE_PASS` (kunci tanda tangan tetap; SHA-1 terdaftar di Google Cloud).

## Pembaruan di dalam aplikasi (otomatis)
- Commit dengan judul `updatevX.Y: <ringkasan>` → Actions membangun APK, lalu menerbitkan `CatatanKeuangan.apk` +
  `catatan-keuangan-update.json` ke Release di repo publik `Darma1999/catatan-keuangan-update` (secret `CK_UPDATE_TOKEN`).
- Commit lain tetap dibangun (Releases repo ini) tapi **tidak** ditawarkan ke pengguna.
- Aplikasi memeriksa `https://github.com/Darma1999/catatan-keuangan-update/releases/latest/download/catatan-keuangan-update.json`
  tiap 6 jam (atau menu Atur ▸ Periksa pembaruan). `versionCode` = nomor run Actions.
- Link unduhan untuk pembeli: `https://github.com/Darma1999/catatan-keuangan-update/releases/latest/download/CatatanKeuangan.apk`
