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

## Pembaruan di dalam aplikasi
Setiap build menghasilkan `CatatanKeuangan.apk` dan `catatan-keuangan-update.json` (Releases repo ini).
Agar HP pengguna mendapat tawaran update, salin keduanya ke repo `website_ds` di folder `unduh/`.
Aplikasi memeriksa `https://darma1999.github.io/website_ds/unduh/catatan-keuangan-update.json` (tiap 6 jam, atau lewat menu Atur ▸ Periksa pembaruan).
Nomor build = nomor run Actions (versionCode).
