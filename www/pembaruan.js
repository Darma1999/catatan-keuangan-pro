/* Catatan Keuangan — pembaruan di dalam aplikasi.
 *
 * Sumber: Release terbaru di repo publik Darma1999/catatan-keuangan-update (diterbitkan otomatis oleh
 *   .github/workflows/build-apk.yml untuk commit "updatevX.Y"), berkas catatan-keuangan-update.json
 *   { build, ver, apk: { url, size }, notes, date }
 * Bila build di server > versionCode aplikasi, muncul tawaran "Perbarui sekarang".
 * APK diunduh di dalam aplikasi lalu installer Android dibuka (plugin native CKUpdate).
 * APK baru ditandatangani kunci yang sama, jadi terpasang menimpa: lisensi & akun tetap,
 * data tetap aman di Google Drive pengguna.
 * Tidak ada yang dipasang tanpa diketuk pengguna.
 */
(function () {
  'use strict';
  var MANIFEST = 'https://github.com/Darma1999/catatan-keuangan-update/releases/latest/download/catatan-keuangan-update.json';
  var KUNCI = 'ck-upd', CEK_MS = 6 * 3600 * 1000;
  var CAP = window.Capacitor;
  var NATIVE = !!(CAP && CAP.isNativePlatform && CAP.isNativePlatform());
  function P(n) { return CAP && CAP.Plugins && CAP.Plugins[n]; }
  function baca() { try { return JSON.parse(localStorage.getItem(KUNCI) || '{}') || {}; } catch (e) { return {}; } }
  function tulis(o) { try { localStorage.setItem(KUNCI, JSON.stringify(o)); } catch (e) {} }
  function mb(n) { return (n / 1048576).toFixed(1) + ' MB'; }
  function esc(t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function kabar(t) { if (window.toast) window.toast(t); }

  var sibuk = false, info = null, versiApp = { build: 0, ver: '-' };

  async function ambilVersi() {
    try { var i = await P('App').getInfo(); versiApp = { build: Number(i.build) || 0, ver: i.version || '-' }; } catch (e) {}
    return versiApp;
  }

  async function ambilManifest() {
    var H = P('CapacitorHttp');
    if (NATIVE && H) {
      var r = await H.request({ url: MANIFEST + '?t=' + Date.now(), method: 'GET', headers: { 'Cache-Control': 'no-cache' }, connectTimeout: 15000, readTimeout: 20000 });
      if (r.status == 404) throw new Error('belum ada pembaruan yang diterbitkan');
      if (r.status >= 400) throw new Error('server membalas ' + r.status);
      return typeof r.data == 'string' ? JSON.parse(r.data) : r.data;
    }
    var f = await fetch(MANIFEST + '?t=' + Date.now(), { cache: 'no-store' });
    if (!f.ok) throw new Error('server membalas ' + f.status);
    return f.json();
  }

  async function cek(manual) {
    if (!NATIVE) { if (manual) kabar('Pembaruan hanya tersedia di aplikasi Android.'); return null; }
    if (navigator.onLine === false) { if (manual) kabar('Tidak ada internet.'); return null; }
    var st = baca(); st.chk = Date.now(); tulis(st);
    await ambilVersi();
    var m = await ambilManifest();
    if (!m || !m.build || !m.apk || !m.apk.url) throw new Error('data pembaruan tidak lengkap');
    if (Number(m.build) <= versiApp.build) {
      info = null;
      if (manual) kabar('Catatan Keuangan sudah versi terbaru (v' + versiApp.ver + ').');
      return null;
    }
    info = m;
    return m;
  }

  async function unduh(url, path, size) {
    var F = P('Filesystem'), h = null, akhir = 0;
    try {
      h = await F.addListener('progress', function (e) {
        var now = Date.now(); if (now - akhir < 700) return; akhir = now;
        var t = e.contentLength > 0 ? e.contentLength : size;
        if (t) kabar('Mengunduh pembaruan… ' + Math.min(99, Math.round(e.bytes / t * 100)) + '%');
      });
    } catch (e) {}
    try { await F.mkdir({ path: 'upd', directory: 'DATA', recursive: true }); } catch (e) {}
    try { await F.downloadFile({ url: url, path: path, directory: 'DATA', progress: true }); }
    finally { try { h && h.remove(); } catch (e) {} }
    return (await F.getUri({ path: path, directory: 'DATA' })).uri;
  }

  async function perbarui() {
    if (sibuk) return kabar('Pembaruan sedang berjalan…');
    sibuk = true;
    try {
      var m = info || await cek(true); if (!m) return;
      var U = P('CKUpdate');
      if (!U) throw new Error('versi ini belum bisa memasang otomatis. Unduh APK terbaru dari website sekali saja.');
      kabar('Mengunduh pembaruan…');
      var uri = await unduh(m.apk.url, 'upd/CatatanKeuangan-b' + m.build + '.apk', m.apk.size);
      var r = await U.install({ path: uri });
      if (r && r.perm === false) kabar('Izinkan "Instal aplikasi tidak dikenal" untuk Catatan Keuangan, kembali ke aplikasi, lalu ketuk Perbarui lagi.');
      else kabar('Ikuti layar pemasangan Android. Akun & data tetap aman.');
    } catch (e) {
      kabar('Pembaruan gagal: ' + (e.message || e));
    } finally { sibuk = false; }
  }

  function tawarkan(m) {
    if (document.getElementById('ckUpd') || document.getElementById('mmLic')) return;
    var d = document.createElement('div'); d.id = 'ckUpd';
    d.style.cssText = 'position:fixed;left:10px;right:10px;bottom:calc(78px + env(safe-area-inset-bottom));z-index:40;background:var(--surface);color:var(--text);' +
      'border:1px solid var(--primary);border-radius:16px;padding:14px;box-shadow:0 12px 30px rgba(15,23,42,.25);font:14px/1.45 system-ui,sans-serif';
    var catatan = String(m.notes || '').split('\n')[0].slice(0, 160);
    d.innerHTML = '<b>🔄 Catatan Keuangan v' + esc(m.ver || m.build) + ' tersedia</b>' +
      '<div style="font-size:12.5px;color:var(--muted);margin:4px 0 10px">' + (catatan ? esc(catatan) + '<br>' : '') +
      'Unduhan ' + mb(m.apk.size || 0) + '. Akun, lisensi & data tetap.</div>' +
      '<div style="display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap">' +
      '<button class="btn abu" style="min-height:38px;padding:0 12px;font-size:13px" data-u="skip">Lewati</button>' +
      '<button class="btn abu" style="min-height:38px;padding:0 12px;font-size:13px" data-u="no">Nanti</button>' +
      '<button class="btn" style="min-height:38px;padding:0 14px;font-size:13px" data-u="ok">Perbarui sekarang</button></div>';
    d.onclick = function (e) {
      var k = e.target.getAttribute('data-u'); if (!k) return;
      d.remove();
      if (k === 'ok') perbarui();
      else if (k === 'skip') { var st = baca(); st.skip = m.build; tulis(st); kabar('Versi ini dilewati. Tetap bisa dipasang lewat menu Atur.'); }
    };
    document.body.appendChild(d);
  }

  async function cekOtomatis() {
    if (!NATIVE || document.getElementById('mmLic')) return;
    var st = baca(); if (Date.now() - (st.chk || 0) < CEK_MS) return;
    try { var m = await cek(false); if (m && st.skip !== m.build) tawarkan(m); } catch (e) { /* offline: diam */ }
  }

  async function bersihkan() {
    try {
      var r = await P('Filesystem').readdir({ path: 'upd', directory: 'DATA' });
      for (var i = 0; i < (r.files || []).length; i++) {
        var f = r.files[i], n = typeof f == 'string' ? f : f.name;
        if (/\.apk$/.test(n)) { try { await P('Filesystem').deleteFile({ path: 'upd/' + n, directory: 'DATA' }); } catch (e) {} }
      }
    } catch (e) {}
  }

  window.ckUpdate = {
    versi: function () { return versiApp; },
    periksa: function () {
      return cek(true).then(function (m) { if (m) { var b = document.getElementById('ckUpd'); if (b) b.remove(); tawarkan(m); } })
        .catch(function (e) { kabar('Gagal memeriksa pembaruan: ' + (e.message || e)); });
    },
    perbarui: perbarui
  };
  ambilVersi();
  if (NATIVE) { bersihkan(); setTimeout(cekOtomatis, 12000); setInterval(cekOtomatis, 3600000); }
})();
