/* Catatan Keuangan — aktivasi lisensi
 * Layar ini menutup aplikasi sampai kode lisensi yang valid dimasukkan.
 * - Aktivasi butuh internet sekali.
 * - Saat online, lisensi dicek ulang diam-diam setiap aplikasi dibuka (sekaligus mengambil kunci AI). Bila lisensi dinonaktifkan,
 *   kedaluwarsa, atau dipindah ke HP lain, aplikasi kembali meminta kode.
 * - Gangguan jaringan TIDAK pernah mengunci aplikasi.
 */
(function () {
  'use strict';
  const API = 'https://script.google.com/macros/s/AKfycbxvWq2TDIHSs9rasyh9V6lA6HcfmHAL3LY2TkC0D-w7fjzu11G8ZjDouKiorK4a4wzp/exec';
  const PRODUK = 'Catatan Keuangan';
  const WEBSITE = 'https://darma1999.github.io/website_ds/#catatan-keuangan';
  const WA = 'https://wa.me/6285706760859?text=' + encodeURIComponent('Halo Mine Software, saya butuh bantuan lisensi Catatan Keuangan.');
  const SIMPAN = 'ck_lisensi';
  const ID_CADANGAN = 'ck_device_id';
  const CEK_ULANG_MS = 0;
  let siapResolve; const siap = new Promise((r) => { siapResolve = r; });
  const pendengarAI = [];
  const kabariAI = (k) => pendengarAI.forEach((f) => { try { f(k || ''); } catch (e) {} });
  const KODE_GAGAL_KERAS = ['NOT_FOUND', 'WRONG_PRODUCT', 'INACTIVE', 'EXPIRED', 'NOT_ACTIVATED'];

  const baca = () => { try { return JSON.parse(localStorage.getItem(SIMPAN) || 'null'); } catch (e) { return null; } };
  const tulis = (o) => { try { o ? localStorage.setItem(SIMPAN, JSON.stringify(o)) : localStorage.removeItem(SIMPAN); } catch (e) {} };

  async function idPerangkat() {
    try {
      const D = window.Capacitor && Capacitor.Plugins && Capacitor.Plugins.Device;
      if (D && D.getId) {
        const r = await D.getId();
        const id = r && (r.identifier || r.uuid);
        if (id) return 'AND-' + id;
      }
    } catch (e) {}
    let id = '';
    try { id = localStorage.getItem(ID_CADANGAN) || ''; } catch (e) {}
    if (!id) {
      id = 'WEB-' + (crypto.randomUUID ? crypto.randomUUID() : (Date.now().toString(36) + Math.random().toString(36).slice(2)));
      try { localStorage.setItem(ID_CADANGAN, id); } catch (e) {}
    }
    return id;
  }

  async function namaPerangkat() {
    try {
      const D = window.Capacitor && Capacitor.Plugins && Capacitor.Plugins.Device;
      if (D && D.getInfo) { const i = await D.getInfo(); return [i.manufacturer, i.model].filter(Boolean).join(' '); }
    } catch (e) {}
    return '';
  }

  async function panggil(action, key) {
    const q = new URLSearchParams({ action, key, deviceId: await idPerangkat(), product: PRODUK, deviceName: await namaPerangkat() });
    const ctl = new AbortController();
    const t = setTimeout(() => ctl.abort(), 20000);
    try {
      const r = await fetch(API + '?' + q.toString(), { signal: ctl.signal });
      return await r.json();
    } finally { clearTimeout(t); }
  }

  const masihBerlaku = (st) => st && st.key && (!st.exp || Date.now() < new Date(st.exp).getTime());

  /* ---------- tampilan ---------- */
  const css = `
#mmLic{position:fixed;inset:0;z-index:2147483647;background:radial-gradient(120% 80% at 50% 0%,#2b2a7a 0,#0a0f1c 65%);color:#e8f0f6;
 font:15px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;display:flex;align-items:center;justify-content:center;
 padding:max(20px,env(safe-area-inset-top)) 18px max(20px,env(safe-area-inset-bottom));overflow-y:auto}
#mmLic *{box-sizing:border-box}
#mmLic .box{width:100%;max-width:380px;text-align:center}
#mmLic img{width:84px;height:84px;border-radius:22px;box-shadow:0 12px 30px #0008;margin-bottom:14px}
#mmLic h1{font-size:22px;margin:0 0 4px;font-weight:800;letter-spacing:-.01em}
#mmLic p{margin:0;color:#9fb0c0}
#mmLic .in{margin:22px 0 10px;width:100%;font:700 18px/1 ui-monospace,Consolas,monospace;letter-spacing:1.5px;text-align:center;text-transform:uppercase;
 padding:15px 12px;border-radius:14px;border:1.5px solid #2a3d52;background:#0f1b2b;color:#fff;outline:none}
#mmLic .in:focus{border-color:#8b93ff;box-shadow:0 0 0 3px #8b93ff44}
#mmLic .go{width:100%;min-height:50px;border:0;border-radius:14px;background:#4f46e5;color:#fff;font:800 16px system-ui,sans-serif;cursor:pointer}
#mmLic .go[disabled]{opacity:.6}
#mmLic .msg{min-height:22px;margin:10px 0 4px;font-size:14px;font-weight:600}
#mmLic .msg.err{color:#ff8a7a}#mmLic .msg.ok{color:#5eead4}
#mmLic .links{display:flex;gap:10px;justify-content:center;flex-wrap:wrap;margin-top:18px}
#mmLic .links a{color:#cfe3f3;text-decoration:none;font-size:14px;font-weight:600;padding:10px 14px;border:1px solid #2a3d52;border-radius:12px}
#mmLic .hint{font-size:12px;margin-top:16px;color:#7f93a7}`;

  function tampilkan(pesanAwal) {
    if (document.getElementById('mmLic')) return;
    const st = document.createElement('style'); st.id = 'mmLicCss'; st.textContent = css; document.head.appendChild(st);
    const el = document.createElement('div');
    el.id = 'mmLic';
    el.setAttribute('role', 'dialog');
    el.setAttribute('aria-modal', 'true');
    el.innerHTML = `<div class="box">
      <img src="icon-192.png" alt="Catatan Keuangan">
      <h1>Aktivasi Catatan Keuangan</h1>
      <p>Masukkan kode lisensi dari email pembelian Anda.</p>
      <input class="in" id="mmLicKey" placeholder="CKEU-XXXX-XXXX-XXXX" autocomplete="off" autocapitalize="characters" spellcheck="false" maxlength="24" inputmode="text">
      <button class="go" id="mmLicGo" type="button">Aktifkan</button>
      <div class="msg" id="mmLicMsg" role="alert"></div>
      <div class="links"><a href="${WEBSITE}" target="_blank" rel="noopener">Beli lisensi</a><a href="${WA}" target="_blank" rel="noopener">Bantuan WhatsApp</a></div>
      <p class="hint">Butuh internet sekali saat aktivasi. Setelah aktif, data Anda tetap tersimpan di Google Drive Anda sendiri.</p>
    </div>`;
    (document.body || document.documentElement).appendChild(el);
    const inp = el.querySelector('#mmLicKey'), go = el.querySelector('#mmLicGo'), msg = el.querySelector('#mmLicMsg');
    const pesan = (t, cls) => { msg.textContent = t || ''; msg.className = 'msg ' + (cls || ''); };
    if (pesanAwal) pesan(pesanAwal, 'err');

    inp.addEventListener('input', () => {
      const raw = inp.value.toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 16);
      inp.value = raw.match(/.{1,4}/g) ? raw.match(/.{1,4}/g).join('-') : '';
      pesan('');
    });
    inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') go.click(); });

    go.addEventListener('click', async () => {
      const key = inp.value.trim().toUpperCase();
      if (!/^[A-Z0-9]{4}(-[A-Z0-9]{4}){3}$/.test(key)) { pesan('Format kode: XXXX-XXXX-XXXX-XXXX (16 huruf/angka).', 'err'); inp.focus(); return; }
      if (navigator.onLine === false) { pesan('Tidak ada internet. Aktivasi butuh koneksi sekali saja.', 'err'); return; }
      go.disabled = true; go.textContent = 'Memeriksa…'; pesan('');
      try {
        const r = await panggil('activate', key);
        if (r && r.ok) {
          tulis({ key, product: r.product, name: r.name || '', exp: r.expiresAt || '', free: !!r.free, ai: r.aiKey || '', at: Date.now(), chk: Date.now() });
          kabariAI(r.aiKey);
          pesan('Berhasil! Aplikasi aktif' + (r.name ? ' atas nama ' + r.name : '') + '.', 'ok');
          setTimeout(tutup, 900);
        } else {
          pesan((r && r.error) || 'Kode tidak dapat diaktifkan.', 'err');
        }
      } catch (e) {
        pesan('Gagal terhubung ke server lisensi. Periksa internet lalu coba lagi.', 'err');
      } finally {
        go.disabled = false; go.textContent = 'Aktifkan';
      }
    });
    setTimeout(() => inp.focus(), 300);
  }

  function tutup() {
    const el = document.getElementById('mmLic'); if (el) el.remove();
    const c = document.getElementById('mmLicCss'); if (c) c.remove();
    tambahInfo();
    siapResolve(baca());
  }

  /* Baris "Lisensi" di popup info (i) aplikasi */
  function tambahInfo() {
    const st = baca(); if (!st) return;
    const ik = document.querySelector('.ik'); if (!ik || document.getElementById('mmLicInfo')) return;
    const d = document.createElement('div'); d.id = 'mmLicInfo';
    const exp = st.exp ? ' · s/d ' + new Date(st.exp).toLocaleDateString('id-ID') : '';
    d.innerHTML = '<span class=k>Lisensi</span><b></b>';
    d.querySelector('b').textContent = st.key + exp;
    ik.appendChild(d);
  }

  async function cekUlang(st) {
    if (navigator.onLine === false || Date.now() - (st.chk || 0) < CEK_ULANG_MS) return;
    try {
      const r = await panggil('check', st.key);
      if (r && r.ok) { st.chk = Date.now(); st.exp = r.expiresAt || ''; st.name = r.name || st.name; const lama = st.ai || ''; st.ai = r.aiKey || ''; tulis(st); if (st.ai !== lama) kabariAI(st.ai); return; }
      if (r && KODE_GAGAL_KERAS.indexOf(r.code) !== -1) { tulis(null); tampilkan(r.error || 'Lisensi tidak berlaku lagi.'); }
    } catch (e) { /* offline / server sibuk: tetap boleh dipakai */ }
  }

  function mulai() {
    const st = baca();
    if (masihBerlaku(st)) { tambahInfo(); siapResolve(st); cekUlang(st); return; }
    if (st && st.exp) { tulis(null); tampilkan('Masa berlaku lisensi sudah habis. Hubungi kami untuk memperpanjang.'); return; }
    tampilkan('');
  }

  window.MMLisensi = { info: baca, siap: () => siap, kunciAI: () => (baca() || {}).ai || '', padaKunciAI: (f) => pendengarAI.push(f), reset: () => { tulis(null); tampilkan(''); } };
  mulai(); // langsung: layar aktivasi menutup aplikasi sebelum pustaka berat selesai dimuat
})();
