/* Pengganti google.script.run di halaman (form/dashboard/investasi).
   Panggilan diteruskan ke mesin Apps Script di jendela utama aplikasi (window.top.GAS). */
(function () {
  function mesin() {
    try { if (window.top && window.top.GAS) return window.top.GAS; } catch (e) {}
    throw new Error('Mesin aplikasi belum siap.');
  }
  function pelari(cfg) {
    return new Proxy({}, {
      get: function (_, nama) {
        if (nama === 'withSuccessHandler') return function (f) { return pelari(Object.assign({}, cfg, { ok: f })); };
        if (nama === 'withFailureHandler') return function (f) { return pelari(Object.assign({}, cfg, { gagal: f })); };
        if (nama === 'withUserObject') return function (o) { return pelari(Object.assign({}, cfg, { user: o })); };
        if (typeof nama !== 'string' || nama === 'then') return undefined;
        return function () {
          var args = Array.prototype.slice.call(arguments);
          var p;
          try { p = mesin().run(nama, args); } catch (e) { p = Promise.reject(e); }
          p.then(function (hasil) {
            if (cfg.ok) cfg.ok(hasil == null ? hasil : JSON.parse(JSON.stringify(hasil)), cfg.user);
          }, function (err) {
            var e = new Error((err && err.message) || String(err));
            if (cfg.gagal) cfg.gagal(e, cfg.user); else console.error(e);
          });
        };
      }
    });
  }
  window.google = window.google || {};
  window.google.script = {
    run: pelari({}),
    host: { close: function () {}, setHeight: function () {}, setWidth: function () {}, editor: { focus: function () {} } },
    url: { getLocation: function (cb) { cb({ hash: '', parameter: {}, parameters: {} }); } },
    history: { push: function () {}, replace: function () {}, setChangeHandler: function () {} }
  };
})();
