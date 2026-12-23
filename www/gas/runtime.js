/*
 * Runtime pengganti Google Apps Script di dalam aplikasi.
 * Kode server asli (Code.gs, investasi.gs, BudgetRinci.gs) dijalankan di HP, sedangkan
 * datanya dibaca/ditulis ke spreadsheet milik pengguna di Google Drive-nya sendiri
 * lewat Google Sheets API & Drive API (izin drive.file: hanya file buatan aplikasi ini).
 *
 * Cara kerja:
 *  - Saat mulai, seluruh isi spreadsheet dimuat ke memori (satu permintaan).
 *  - Fungsi server dijalankan sinkron terhadap salinan di memori (cepat).
 *  - Setiap perubahan dicatat lalu dikirim ke Google Sheets dalam satu batchUpdate
 *    setelah fungsi selesai.
 *  - Permintaan jaringan yang harus sinkron (AI, harga saham, foto di Drive) memakai
 *    jembatan native Android (window.NativeHttp) agar tidak kena batasan CORS.
 */
(function (global) {
  'use strict';

  var TZ = (function () { try { return Intl.DateTimeFormat().resolvedOptions().timeZone || 'Asia/Jakarta'; } catch (e) { return 'Asia/Jakarta'; } })();
  var SHEETS = 'https://sheets.googleapis.com/v4/spreadsheets';
  var DRIVE = 'https://www.googleapis.com/drive/v3/files';
  var UPLOAD = 'https://www.googleapis.com/upload/drive/v3/files';
  var NAMA_SETELAN = '_Setelan';
  var APP_URL = 'https://script.google.com/macros/s/APLIKASI/exec';

  var st = {
    token: null,          // fungsi async yang mengembalikan access token
    tokenNow: null,       // token terakhir (untuk panggilan sinkron)
    ssId: null,
    ssName: 'Catatan Keuangan',
    sheets: [],           // { id, title, rows: [[...]], gridRows, gridCols, numFmt: {col: fmt} }
    ops: [],              // permintaan batchUpdate yang belum dikirim
    overlayProps: {},     // properti dari server lisensi (mis. kunci OpenRouter), tidak disimpan
    email: ''
  };

  // ===================================================================
  // HTTP
  // ===================================================================
  function httpSync(req) {
    if (global.NativeHttp && global.NativeHttp.request) {
      var out = global.NativeHttp.request(JSON.stringify(req));
      return JSON.parse(out);
    }
    // Cadangan (browser/desktop): XHR sinkron, hanya untuk alamat yang mengizinkan CORS.
    var x = new XMLHttpRequest();
    x.open(req.method || 'GET', req.url, false);
    if (req.responseBase64) x.overrideMimeType('text/plain; charset=x-user-defined');
    var h = req.headers || {};
    Object.keys(h).forEach(function (k) { try { x.setRequestHeader(k, h[k]); } catch (e) {} });
    try {
      if (req.bodyBase64) x.send(base64KeBytesU8(req.bodyBase64));
      else x.send(req.body == null ? null : req.body);
    } catch (e) {
      return { status: 0, body: '', error: String(e && e.message || e) };
    }
    var res = { status: x.status, contentType: x.getResponseHeader('content-type') || '' };
    if (req.responseBase64) {
      var s = x.responseText, b = new Uint8Array(s.length);
      for (var i = 0; i < s.length; i++) b[i] = s.charCodeAt(i) & 255;
      res.bodyBase64 = u8KeBase64(b);
    } else res.body = x.responseText;
    return res;
  }

  function googleSync(method, url, body, extra) {
    var req = { method: method, url: url, headers: { Authorization: 'Bearer ' + st.tokenNow } };
    if (extra) Object.keys(extra).forEach(function (k) { if (k === 'headers') Object.assign(req.headers, extra.headers); else req[k] = extra[k]; });
    if (body !== undefined && body !== null) {
      req.headers['Content-Type'] = 'application/json';
      req.body = JSON.stringify(body);
    }
    var r = httpSync(req);
    if (r.status < 200 || r.status >= 300) {
      throw new Error('Google Drive menolak permintaan (' + r.status + '). ' + ringkasError(r.body));
    }
    return r;
  }

  async function googleAsync(method, url, body, ulang) {
    var tok = await st.token();
    var opt = { method: method, headers: { Authorization: 'Bearer ' + tok } };
    if (body !== undefined) { opt.headers['Content-Type'] = 'application/json'; opt.body = JSON.stringify(body); }
    var r = await fetch(url, opt);
    if (r.status === 401 && !ulang && st.tokenDitolak) {
      await st.tokenDitolak();
      return googleAsync(method, url, body, true);
    }
    var teks = await r.text();
    if (!r.ok) {
      var e = new Error('Google (' + r.status + '): ' + ringkasError(teks));
      e.status = r.status;
      throw e;
    }
    return teks ? JSON.parse(teks) : {};
  }

  function ringkasError(teks) {
    try { var j = JSON.parse(teks); return (j.error && (j.error.message || j.error.status)) || String(teks).slice(0, 200); }
    catch (e) { return String(teks || '').slice(0, 200); }
  }

  // ===================================================================
  // Base64 & byte array gaya Apps Script (angka -128..127)
  // ===================================================================
  function base64KeBytesU8(b64) {
    var bin = atob(String(b64).replace(/\s/g, '')), u = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
    return u;
  }
  function u8KeBase64(u8) {
    var s = '', CH = 0x8000;
    for (var i = 0; i < u8.length; i += CH) s += String.fromCharCode.apply(null, u8.subarray(i, i + CH));
    return btoa(s);
  }
  function keU8(bytes) {
    if (bytes instanceof Uint8Array) return bytes;
    if (typeof bytes === 'string') return new TextEncoder().encode(bytes);
    var u = new Uint8Array(bytes.length);
    for (var i = 0; i < bytes.length; i++) u[i] = bytes[i] & 255;
    return u;
  }
  function keGasBytes(u8) {
    var a = new Array(u8.length);
    for (var i = 0; i < u8.length; i++) a[i] = u8[i] > 127 ? u8[i] - 256 : u8[i];
    return a;
  }

  // ===================================================================
  // Tanggal (serial Google Sheets <-> Date, zona waktu perangkat)
  // ===================================================================
  var EPOCH = Date.UTC(1899, 11, 30);
  function serialKeDate(s) {
    var ms = Math.round(s * 86400000) + EPOCH, u = new Date(ms);
    return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes(), u.getUTCSeconds(), u.getUTCMilliseconds());
  }
  function dateKeSerial(d) {
    return (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds(), d.getMilliseconds()) - EPOCH) / 86400000;
  }

  // ===================================================================
  // MODEL SPREADSHEET
  // ===================================================================
  function kosong(v) { return v === '' || v === null || v === undefined; }

  function nilaiDariCell(c) {
    if (!c) return '';
    var ev = c.effectiveValue;
    if (!ev) return '';
    if (ev.numberValue !== undefined) {
      var nf = c.effectiveFormat && c.effectiveFormat.numberFormat;
      if (nf && (nf.type === 'DATE' || nf.type === 'DATE_TIME' || nf.type === 'TIME')) return serialKeDate(ev.numberValue);
      return ev.numberValue;
    }
    if (ev.stringValue !== undefined) return ev.stringValue;
    if (ev.boolValue !== undefined) return ev.boolValue;
    if (ev.errorValue) return '#ERROR!';
    return '';
  }

  function buatSheetObj(p, rows) {
    return {
      id: p.sheetId, title: p.title, rows: rows || [],
      gridRows: (p.gridProperties && p.gridProperties.rowCount) || 1000,
      gridCols: (p.gridProperties && p.gridProperties.columnCount) || 26,
      hidden: !!p.hidden, numFmt: {}
    };
  }

  async function muatSpreadsheet() {
    var url = SHEETS + '/' + encodeURIComponent(st.ssId) +
      '?includeGridData=true&fields=' + encodeURIComponent(
        'properties(title,timeZone),sheets(properties(sheetId,title,index,hidden,gridProperties(rowCount,columnCount)),' +
        'data(rowData(values(effectiveValue,effectiveFormat/numberFormat))))');
    var j = await googleAsync('GET', url);
    st.ssName = (j.properties && j.properties.title) || st.ssName;
    st.sheets = (j.sheets || []).map(function (s) {
      var rows = [];
      (s.data || []).forEach(function (d) {
        (d.rowData || []).forEach(function (rd) {
          rows.push((rd.values || []).map(nilaiDariCell));
        });
      });
      // buang baris kosong di ujung
      while (rows.length && rows[rows.length - 1].every(kosong)) rows.pop();
      return buatSheetObj(s.properties, rows);
    });
    st.ops = [];
  }

  function cellData(v, sh, col) {
    if (v instanceof Date) {
      if (isNaN(v.getTime())) return { userEnteredValue: { stringValue: '' } };
      var adaJam = v.getHours() || v.getMinutes() || v.getSeconds();
      return {
        userEnteredValue: { numberValue: dateKeSerial(v) },
        userEnteredFormat: { numberFormat: adaJam ? { type: 'DATE_TIME', pattern: 'yyyy-mm-dd hh:mm:ss' } : { type: 'DATE', pattern: 'yyyy-mm-dd' } }
      };
    }
    var fmt = sh.numFmt[col];
    if (typeof v === 'number') {
      if (!isFinite(v)) return { userEnteredValue: { stringValue: String(v) } };
      var c = { userEnteredValue: { numberValue: v } };
      if (fmt) c.userEnteredFormat = { numberFormat: fmt };
      return c;
    }
    if (typeof v === 'boolean') return { userEnteredValue: { boolValue: v } };
    if (kosong(v)) return {};
    var s = { userEnteredValue: { stringValue: String(v) } };
    if (fmt && fmt.type === 'TEXT') s.userEnteredFormat = { numberFormat: fmt };
    return s;
  }

  function pastikanGrid(sh, barisAkhir, kolomAkhir) {
    if (barisAkhir > sh.gridRows) {
      var tambah = barisAkhir - sh.gridRows + 200;
      st.ops.push({ appendDimension: { sheetId: sh.id, dimension: 'ROWS', length: tambah } });
      sh.gridRows += tambah;
    }
    if (kolomAkhir > sh.gridCols) {
      var t2 = kolomAkhir - sh.gridCols + 2;
      st.ops.push({ appendDimension: { sheetId: sh.id, dimension: 'COLUMNS', length: t2 } });
      sh.gridCols += t2;
    }
  }

  function tulis(sh, r0, c0, vals) {
    // r0, c0: 0-based
    var nr = vals.length, nc = nr ? vals[0].length : 0;
    if (!nr || !nc) return;
    pastikanGrid(sh, r0 + nr, c0 + nc);
    for (var i = 0; i < nr; i++) {
      var r = r0 + i;
      while (sh.rows.length <= r) sh.rows.push([]);
      var row = sh.rows[r];
      for (var j = 0; j < nc; j++) {
        var v = vals[i][j];
        if (v === undefined || v === null) v = '';
        while (row.length < c0 + j) row.push('');
        row[c0 + j] = (v instanceof Date) ? new Date(v.getTime()) : v;
      }
    }
    var rowsData = vals.map(function (rv) {
      return { values: rv.map(function (v, j) { return cellData(v, sh, c0 + j); }) };
    });
    st.ops.push({
      updateCells: {
        range: { sheetId: sh.id, startRowIndex: r0, endRowIndex: r0 + nr, startColumnIndex: c0, endColumnIndex: c0 + nc },
        rows: rowsData,
        fields: 'userEnteredValue,userEnteredFormat.numberFormat'
      }
    });
  }

  function barisTerakhir(sh) {
    for (var i = sh.rows.length - 1; i >= 0; i--) {
      if (sh.rows[i] && !sh.rows[i].every(kosong)) return i + 1;
    }
    return 0;
  }
  function kolomTerakhir(sh) {
    var m = 0;
    sh.rows.forEach(function (r) {
      for (var j = r.length - 1; j >= 0; j--) { if (!kosong(r[j])) { if (j + 1 > m) m = j + 1; break; } }
    });
    return m;
  }

  // Objek dengan metode tak dikenal: setX/… mengembalikan dirinya (format kosmetik diabaikan).
  function denganCadangan(obj, nama) {
    return new Proxy(obj, {
      get: function (t, p) {
        if (p in t) return t[p];
        if (typeof p !== 'string' || p === 'then' || p === 'toJSON') return undefined;
        if (/^(set|add|remove|clear|insert|delete|auto|hide|show|merge|activate|protect|apply|copy)/.test(p)) {
          return function () { return global.__proxyKembali__(t, p); };
        }
        console.warn('[GAS] ' + nama + '.' + p + ' belum didukung');
        return undefined;
      }
    });
  }
  global.__proxyKembali__ = function (t) { return t.__proxy || t; };

  function kolomKeAngka(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n; }
  function angkaKeKolom(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

  function Range(sh, r, c, nr, nc) {
    var self = {
      __sh: sh, __r: r, __c: c, __nr: nr, __nc: nc,
      getRow: function () { return r; }, getColumn: function () { return c; },
      getLastRow: function () { return r + nr - 1; }, getLastColumn: function () { return c + nc - 1; },
      getNumRows: function () { return nr; }, getNumColumns: function () { return nc; },
      getSheet: function () { return Sheet(sh); },
      getA1Notation: function () { return angkaKeKolom(c) + r + ((nr > 1 || nc > 1) ? ':' + angkaKeKolom(c + nc - 1) + (r + nr - 1) : ''); },
      getValues: function () {
        var out = [];
        for (var i = 0; i < nr; i++) {
          var row = sh.rows[r - 1 + i] || [], o = [];
          for (var j = 0; j < nc; j++) {
            var v = row[c - 1 + j];
            o.push(v === undefined || v === null ? '' : (v instanceof Date ? new Date(v.getTime()) : v));
          }
          out.push(o);
        }
        return out;
      },
      getDisplayValues: function () { return self.getValues().map(function (rw) { return rw.map(function (v) { return v instanceof Date ? formatDate(v, TZ, 'yyyy-MM-dd') : String(v); }); }); },
      getValue: function () { return self.getValues()[0][0]; },
      getDisplayValue: function () { return self.getDisplayValues()[0][0]; },
      setValues: function (vals) {
        if (!vals || vals.length !== nr || (vals[0] || []).length !== nc) {
          throw new Error('Jumlah baris/kolom data (' + (vals ? vals.length : 0) + 'x' + ((vals && vals[0]) ? vals[0].length : 0) +
            ') tidak sama dengan range (' + nr + 'x' + nc + ').');
        }
        tulis(sh, r - 1, c - 1, vals);
        return p;
      },
      setValue: function (v) {
        var vals = [];
        for (var i = 0; i < nr; i++) { var rw = []; for (var j = 0; j < nc; j++) rw.push(v); vals.push(rw); }
        tulis(sh, r - 1, c - 1, vals);
        return p;
      },
      clearContent: function () {
        var vals = [];
        for (var i = 0; i < nr; i++) { var rw = []; for (var j = 0; j < nc; j++) rw.push(''); vals.push(rw); }
        tulis(sh, r - 1, c - 1, vals);
        return p;
      },
      clear: function () { return self.clearContent(); },
      setNumberFormat: function (f) {
        var fmt = null;
        if (f === '@') fmt = { type: 'TEXT', pattern: '@' };
        else if (/[yd]/i.test(f) && !/#|0/.test(f)) fmt = null;   // format tanggal: biarkan otomatis
        else fmt = { type: 'NUMBER', pattern: f };
        if (!fmt) return p;
        for (var j = 0; j < nc; j++) sh.numFmt[c - 1 + j] = fmt;
        pastikanGrid(sh, Math.min(r + nr - 1, sh.gridRows), c + nc - 1);
        st.ops.push({
          repeatCell: {
            range: { sheetId: sh.id, startRowIndex: r - 1, endRowIndex: Math.min(r - 1 + nr, sh.gridRows), startColumnIndex: c - 1, endColumnIndex: c - 1 + nc },
            cell: { userEnteredFormat: { numberFormat: fmt } }, fields: 'userEnteredFormat.numberFormat'
          }
        });
        return p;
      },
      setNumberFormats: function () { return p; },
      offset: function (dr, dc, nnr, nnc) { return Range(sh, r + dr, c + dc, nnr || nr, nnc || nc); }
    };
    var p = denganCadangan(self, 'Range');
    self.__proxy = p;
    return p;
  }

  function parseA1(sh, a1) {
    a1 = String(a1).replace(/\$/g, '').toUpperCase();
    if (a1.indexOf('!') > -1) a1 = a1.split('!').pop();
    var bag = a1.split(':');
    function titik(s) {
      var m = /^([A-Z]*)(\d*)$/.exec(s);
      if (!m) throw new Error('Range tidak dikenal: ' + a1);
      return { c: m[1] ? kolomKeAngka(m[1]) : null, r: m[2] ? Number(m[2]) : null };
    }
    var a = titik(bag[0]), b = bag[1] ? titik(bag[1]) : a;
    var r1 = a.r || 1, c1 = a.c || 1;
    var r2 = b.r || (a.r && !bag[1] ? a.r : sh.gridRows);
    var c2 = b.c || (a.c && !bag[1] ? a.c : sh.gridCols);
    return Range(sh, r1, c1, r2 - r1 + 1, c2 - c1 + 1);
  }

  function Sheet(sh) {
    if (sh.__api) return sh.__api;
    var self = {
      getName: function () { return sh.title; },
      getSheetName: function () { return sh.title; },
      getSheetId: function () { return sh.id; },
      getIndex: function () { return st.sheets.indexOf(sh) + 1; },
      getLastRow: function () { return barisTerakhir(sh); },
      getLastColumn: function () { return kolomTerakhir(sh); },
      getMaxRows: function () { return sh.gridRows; },
      getMaxColumns: function () { return sh.gridCols; },
      getParent: function () { return Spreadsheet(); },
      getRange: function (a, b, c, d) {
        if (typeof a === 'string') return parseA1(sh, a);
        if (!(a >= 1) || !(b >= 1)) throw new Error('Koordinat range tidak valid (' + a + ', ' + b + ').');
        var nr = c === undefined ? 1 : c, nc = d === undefined ? 1 : d;
        if (nr < 1 || nc < 1) throw new Error('Jumlah baris/kolom range harus minimal 1.');
        return Range(sh, a, b, nr, nc);
      },
      getDataRange: function () { return Range(sh, 1, 1, Math.max(barisTerakhir(sh), 1), Math.max(kolomTerakhir(sh), 1)); },
      appendRow: function (arr) {
        tulis(sh, barisTerakhir(sh), 0, [arr.slice()]);
        return p;
      },
      deleteRow: function (r) { return self.deleteRows(r, 1); },
      deleteRows: function (r, n) {
        sh.rows.splice(r - 1, n);
        st.ops.push({ deleteDimension: { range: { sheetId: sh.id, dimension: 'ROWS', startIndex: r - 1, endIndex: r - 1 + n } } });
        sh.gridRows -= n;
        return p;
      },
      insertRowAfter: function (r) { return self.insertRowsAfter(r, 1); },
      insertRowsAfter: function (r, n) {
        var kos = []; for (var i = 0; i < n; i++) kos.push([]);
        Array.prototype.splice.apply(sh.rows, [r, 0].concat(kos));
        st.ops.push({ insertDimension: { range: { sheetId: sh.id, dimension: 'ROWS', startIndex: r, endIndex: r + n }, inheritFromBefore: r > 0 } });
        sh.gridRows += n;
        return p;
      },
      insertColumnsAfter: function (c, n) {
        sh.rows.forEach(function (row) {
          while (row.length < c) row.push('');
          var kos = []; for (var i = 0; i < n; i++) kos.push('');
          Array.prototype.splice.apply(row, [c, 0].concat(kos));
        });
        st.ops.push({ insertDimension: { range: { sheetId: sh.id, dimension: 'COLUMNS', startIndex: c, endIndex: c + n }, inheritFromBefore: true } });
        sh.gridCols += n;
        var baru = {};
        Object.keys(sh.numFmt).forEach(function (k) { var kk = Number(k); baru[kk >= c ? kk + n : kk] = sh.numFmt[k]; });
        sh.numFmt = baru;
        return p;
      },
      setFrozenRows: function (n) {
        st.ops.push({ updateSheetProperties: { properties: { sheetId: sh.id, gridProperties: { frozenRowCount: n } }, fields: 'gridProperties.frozenRowCount' } });
        return p;
      },
      clear: function () {
        sh.rows = [];
        st.ops.push({ updateCells: { range: { sheetId: sh.id }, fields: 'userEnteredValue' } });
        return p;
      },
      clearContents: function () { return self.clear(); },
      getCharts: function () { return []; },
      newChart: function () { return chartBuilder(); },
      insertChart: function () { return p; },
      removeChart: function () { return p; },
      hideSheet: function () {
        st.ops.push({ updateSheetProperties: { properties: { sheetId: sh.id, hidden: true }, fields: 'hidden' } });
        return p;
      }
    };
    var p = denganCadangan(self, 'Sheet');
    self.__proxy = p;
    sh.__api = p;
    return p;
  }

  function chartBuilder() {
    var b = new Proxy({}, { get: function (t, k) { return k === 'build' ? function () { return {}; } : function () { return b; }; } });
    return b;
  }

  var _ssApi = null;
  function Spreadsheet() {
    if (_ssApi) return _ssApi;
    var self = {
      getId: function () { return st.ssId; },
      getName: function () { return st.ssName; },
      getUrl: function () { return 'https://docs.google.com/spreadsheets/d/' + st.ssId + '/edit'; },
      getSpreadsheetTimeZone: function () { return TZ; },
      getSheets: function () { return st.sheets.filter(function (s) { return s.title !== NAMA_SETELAN; }).map(Sheet); },
      getSheetByName: function (n) {
        for (var i = 0; i < st.sheets.length; i++) if (st.sheets[i].title === n) return Sheet(st.sheets[i]);
        return null;
      },
      insertSheet: function (nama) {
        if (typeof nama !== 'string' || !nama) nama = 'Sheet' + (st.sheets.length + 1);
        if (self.getSheetByName(nama)) throw new Error('Sheet bernama "' + nama + '" sudah ada.');
        var id = Math.floor(Math.random() * 2000000000) + 1;
        var sh = buatSheetObj({ sheetId: id, title: nama, gridProperties: { rowCount: 200, columnCount: 26 } }, []);
        st.sheets.push(sh);
        st.ops.push({ addSheet: { properties: { sheetId: id, title: nama, gridProperties: { rowCount: 200, columnCount: 26 } } } });
        return Sheet(sh);
      },
      deleteSheet: function (s) {
        var id = s.getSheetId();
        st.sheets = st.sheets.filter(function (x) { return x.id !== id; });
        st.ops.push({ deleteSheet: { sheetId: id } });
      },
      getActiveSheet: function () { return self.getSheets()[0] || null; },
      setActiveSheet: function (s) { return s; },
      toast: function () {}
    };
    _ssApi = denganCadangan(self, 'Spreadsheet');
    return _ssApi;
  }

  // ===================================================================
  // Layanan Apps Script
  // ===================================================================
  var Button = { OK: 'OK', CANCEL: 'CANCEL', YES: 'YES', NO: 'NO', CLOSE: 'CLOSE' };
  var ui = {
    Button: Button,
    ButtonSet: { OK: 'OK', OK_CANCEL: 'OK_CANCEL', YES_NO: 'YES_NO', YES_NO_CANCEL: 'YES_NO_CANCEL' },
    alert: function (a, b, set) {
      console.log('[GAS alert]', a, typeof b === 'string' ? b : '');
      return set === 'YES_NO' || set === 'YES_NO_CANCEL' ? Button.YES : Button.OK;
    },
    prompt: function () { return { getSelectedButton: function () { return Button.CANCEL; }, getResponseText: function () { return ''; } }; },
    createMenu: function () { var m = { addItem: function () { return m; }, addSeparator: function () { return m; }, addSubMenu: function () { return m; }, addToUi: function () {} }; return m; },
    showSidebar: function () {}, showModalDialog: function () {}, showModelessDialog: function () {}
  };

  global.SpreadsheetApp = {
    getActiveSpreadsheet: Spreadsheet, getActive: Spreadsheet,
    openById: function (id) { if (id !== st.ssId) throw new Error('Spreadsheet lain tidak bisa dibuka.'); return Spreadsheet(); },
    getUi: function () { return ui; },
    flush: function () {},
    newDataValidation: function () { return chartBuilder(); }
  };
  global.Charts = { ChartType: new Proxy({}, { get: function (t, k) { return String(k); } }) };

  // ---------- Properties (disimpan di sheet tersembunyi "_Setelan") ----------
  function sheetSetelan(buat) {
    for (var i = 0; i < st.sheets.length; i++) if (st.sheets[i].title === NAMA_SETELAN) return st.sheets[i];
    if (!buat) return null;
    Spreadsheet().insertSheet(NAMA_SETELAN);
    var sh = st.sheets[st.sheets.length - 1];
    tulis(sh, 0, 0, [['Kunci', 'Nilai']]);
    st.ops.push({ updateSheetProperties: { properties: { sheetId: sh.id, hidden: true }, fields: 'hidden' } });
    return sh;
  }
  // Properti yang tidak berlaku di aplikasi (kunci AI lain & kunci dashboard web).
  var PROP_DIABAIKAN = { DASHBOARD_ACCESS_KEY: 1, GEMINI_API_KEY: 1, MISTRAL_API_KEY: 1 };
  var props = {
    getProperty: function (k) {
      if (Object.prototype.hasOwnProperty.call(st.overlayProps, k)) return st.overlayProps[k] || null;
      if (PROP_DIABAIKAN[k]) return null;
      var sh = sheetSetelan(false);
      if (!sh) return null;
      for (var i = 1; i < sh.rows.length; i++) if (sh.rows[i] && sh.rows[i][0] === k) return kosong(sh.rows[i][1]) ? null : String(sh.rows[i][1]);
      return null;
    },
    setProperty: function (k, v) {
      if (Object.prototype.hasOwnProperty.call(st.overlayProps, k) || PROP_DIABAIKAN[k]) return props;
      var sh = sheetSetelan(true);
      for (var i = 1; i < sh.rows.length; i++) {
        if (sh.rows[i] && sh.rows[i][0] === k) { tulis(sh, i, 1, [[String(v)]]); return props; }
      }
      tulis(sh, barisTerakhir(sh), 0, [[k, String(v)]]);
      return props;
    },
    deleteProperty: function (k) {
      var sh = sheetSetelan(false);
      if (!sh) return props;
      for (var i = 1; i < sh.rows.length; i++) if (sh.rows[i] && sh.rows[i][0] === k) tulis(sh, i, 1, [['']]);
      return props;
    },
    getProperties: function () {
      var o = {}, sh = sheetSetelan(false);
      if (sh) for (var i = 1; i < sh.rows.length; i++) if (sh.rows[i] && sh.rows[i][0]) o[sh.rows[i][0]] = String(sh.rows[i][1] || '');
      Object.keys(st.overlayProps).forEach(function (k) { if (st.overlayProps[k]) o[k] = st.overlayProps[k]; });
      return o;
    },
    setProperties: function (o) { Object.keys(o).forEach(function (k) { props.setProperty(k, o[k]); }); return props; }
  };
  global.PropertiesService = { getScriptProperties: function () { return props; }, getUserProperties: function () { return props; }, getDocumentProperties: function () { return props; } };

  // ---------- Cache & Lock ----------
  var cacheMap = {};
  var cache = {
    get: function (k) { var c = cacheMap[k]; if (!c) return null; if (c.exp < Date.now()) { delete cacheMap[k]; return null; } return c.v; },
    put: function (k, v, detik) { cacheMap[k] = { v: String(v), exp: Date.now() + 1000 * (detik || 600) }; },
    remove: function (k) { delete cacheMap[k]; },
    getAll: function (ks) { var o = {}; ks.forEach(function (k) { var v = cache.get(k); if (v !== null) o[k] = v; }); return o; },
    putAll: function (o, d) { Object.keys(o).forEach(function (k) { cache.put(k, o[k], d); }); },
    removeAll: function (ks) { ks.forEach(function (k) { delete cacheMap[k]; }); }
  };
  global.CacheService = { getScriptCache: function () { return cache; }, getUserCache: function () { return cache; }, getDocumentCache: function () { return cache; } };
  var lock = { waitLock: function () {}, tryLock: function () { return true; }, releaseLock: function () {}, hasLock: function () { return true; } };
  global.LockService = { getScriptLock: function () { return lock; }, getUserLock: function () { return lock; }, getDocumentLock: function () { return lock; } };

  // ---------- Utilities ----------
  var BULAN_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  var HARI_EN = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  function bagianTanggal(d, tz) {
    var f = new Intl.DateTimeFormat('en-US', { timeZone: tz || TZ, year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric', second: 'numeric', hourCycle: 'h23', weekday: 'short' });
    var o = {};
    f.formatToParts(d).forEach(function (x) { o[x.type] = x.value; });
    var wd = { Sun: 0, Mon: 1, Tue: 2, Wed: 3, Thu: 4, Fri: 5, Sat: 6 }[o.weekday];
    return { y: +o.year, M: +o.month, d: +o.day, H: (+o.hour) % 24, m: +o.minute, s: +o.second, w: wd, ms: d.getMilliseconds() };
  }
  function pad(n, w) { n = String(n); while (n.length < w) n = '0' + n; return n; }
  function formatDate(d, tz, pola) {
    if (!(d instanceof Date)) d = new Date(d);
    if (isNaN(d.getTime())) throw new Error('Tanggal tidak valid untuk formatDate.');
    var t;
    try { t = bagianTanggal(d, tz); } catch (e) { t = bagianTanggal(d, TZ); }
    var out = '', i = 0;
    while (i < pola.length) {
      var ch = pola[i];
      if (ch === "'") {
        var j = pola.indexOf("'", i + 1);
        if (j === i + 1) { out += "'"; i += 2; continue; }
        if (j < 0) j = pola.length;
        out += pola.substring(i + 1, j); i = j + 1; continue;
      }
      if (!/[A-Za-z]/.test(ch)) { out += ch; i++; continue; }
      var n = 1; while (pola[i + n] === ch) n++;
      switch (ch) {
        case 'y': out += n === 2 ? pad(t.y % 100, 2) : pad(t.y, n); break;
        case 'M': case 'L': out += n >= 4 ? BULAN_EN[t.M - 1] : n === 3 ? BULAN_EN[t.M - 1].slice(0, 3) : pad(t.M, n); break;
        case 'd': out += pad(t.d, n); break;
        case 'H': out += pad(t.H, n); break;
        case 'k': out += pad(t.H || 24, n); break;
        case 'h': out += pad(t.H % 12 || 12, n); break;
        case 'K': out += pad(t.H % 12, n); break;
        case 'm': out += pad(t.m, n); break;
        case 's': out += pad(t.s, n); break;
        case 'S': out += pad(t.ms, 3).slice(0, n); break;
        case 'a': out += t.H < 12 ? 'AM' : 'PM'; break;
        case 'E': out += n >= 4 ? HARI_EN[t.w] : HARI_EN[t.w].slice(0, 3); break;
        case 'u': out += t.w || 7; break;
        case 'Z': case 'X': case 'z': {
          var off = -new Date(d.getTime()).getTimezoneOffset(), sg = off >= 0 ? '+' : '-'; off = Math.abs(off);
          out += sg + pad(Math.floor(off / 60), 2) + (ch === 'X' ? ':' : '') + pad(off % 60, 2); break;
        }
        default: out += pola.substr(i, n);
      }
      i += n;
    }
    return out;
  }

  function Blob(u8, mime, name) {
    var b = {
      __u8: u8,
      getBytes: function () { return keGasBytes(u8); },
      getContentType: function () { return mime || 'application/octet-stream'; },
      setContentType: function (m) { mime = m; return b; },
      getName: function () { return name || null; },
      setName: function (n) { name = n; return b; },
      getDataAsString: function () { return new TextDecoder().decode(u8); },
      getBlob: function () { return b; },
      copyBlob: function () { return Blob(u8.slice(), mime, name); }
    };
    return b;
  }

  global.Utilities = {
    formatDate: formatDate,
    getUuid: function () {
      if (global.crypto && crypto.randomUUID) return crypto.randomUUID();
      return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) { var r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
    },
    sleep: function (ms) { var akhir = Date.now() + Math.min(ms || 0, 3000); while (Date.now() < akhir) { /* tunggu */ } },
    base64Encode: function (data) { return u8KeBase64(keU8(data && data.__u8 ? data.__u8 : data)); },
    base64EncodeWebSafe: function (data) { return global.Utilities.base64Encode(data).replace(/\+/g, '-').replace(/\//g, '_'); },
    base64Decode: function (s) { return keGasBytes(base64KeBytesU8(s)); },
    base64DecodeWebSafe: function (s) { return keGasBytes(base64KeBytesU8(String(s).replace(/-/g, '+').replace(/_/g, '/'))); },
    newBlob: function (data, mime, name) { return Blob(keU8(data || ''), mime, name); },
    Charset: { UTF_8: 'UTF-8' }
  };

  global.Session = {
    getScriptTimeZone: function () { return TZ; },
    getActiveUser: function () { return { getEmail: function () { return st.email; } }; },
    getEffectiveUser: function () { return { getEmail: function () { return st.email; } }; },
    getTemporaryActiveUserKey: function () { return st.email; }
  };

  global.Logger = { log: function () { console.log.apply(console, ['[GAS]'].concat([].slice.call(arguments))); return global.Logger; } };

  // ---------- UrlFetchApp ----------
  function HTTPResponse(r, url) {
    return {
      getResponseCode: function () { return r.status; },
      getContentText: function () {
        if (r.body !== undefined) return r.body;
        return r.bodyBase64 ? new TextDecoder().decode(base64KeBytesU8(r.bodyBase64)) : '';
      },
      getContent: function () { return r.bodyBase64 ? keGasBytes(base64KeBytesU8(r.bodyBase64)) : keGasBytes(new TextEncoder().encode(r.body || '')); },
      getBlob: function () { return Blob(r.bodyBase64 ? base64KeBytesU8(r.bodyBase64) : new TextEncoder().encode(r.body || ''), r.contentType); },
      getHeaders: function () { return r.headers || { 'Content-Type': r.contentType || '' }; },
      getAllHeaders: function () { return r.headers || {}; }
    };
  }
  function fetchSync(url, opt) {
    opt = opt || {};
    var req = { url: url, method: String(opt.method || 'get').toUpperCase(), headers: Object.assign({}, opt.headers || {}) };
    if (opt.payload !== undefined && opt.payload !== null) {
      if (typeof opt.payload === 'string') {
        req.body = opt.payload;
        req.headers['Content-Type'] = opt.contentType || req.headers['Content-Type'] || 'application/x-www-form-urlencoded';
      } else if (opt.payload.__u8) {
        req.bodyBase64 = u8KeBase64(opt.payload.__u8);
        req.headers['Content-Type'] = opt.contentType || opt.payload.getContentType();
      } else {
        req.body = Object.keys(opt.payload).map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(opt.payload[k]); }).join('&');
        req.headers['Content-Type'] = opt.contentType || 'application/x-www-form-urlencoded';
      }
      if (req.method === 'GET') req.method = 'POST';
    }
    var r = httpSync(req);
    if (!r.status) throw new Error('Tidak bisa terhubung ke ' + url.split('/')[2] + '. Periksa koneksi internet.' + (r.error ? ' (' + r.error + ')' : ''));
    var res = HTTPResponse(r, url);
    if (r.status >= 400 && !opt.muteHttpExceptions) {
      throw new Error('Request failed for ' + url.split('?')[0] + ' returned code ' + r.status + '. Truncated server response: ' + res.getContentText().slice(0, 300));
    }
    return res;
  }
  global.UrlFetchApp = {
    fetch: fetchSync,
    fetchAll: function (reqs) { return reqs.map(function (q) { return typeof q === 'string' ? fetchSync(q) : fetchSync(q.url, q); }); }
  };

  // ---------- DriveApp (lewat Drive API, hanya file buatan aplikasi) ----------
  function FileObj(meta) {
    var f = {
      getId: function () { return meta.id; },
      getName: function () { return meta.name; },
      getMimeType: function () { return meta.mimeType; },
      getUrl: function () { return 'https://drive.google.com/file/d/' + meta.id + '/view?usp=drivesdk'; },
      setSharing: function () { return f; },   // foto tetap privat milik pengguna
      setDescription: function () { return f; },
      setName: function (n) { googleSync('PATCH', DRIVE + '/' + meta.id, { name: n }); meta.name = n; return f; },
      setTrashed: function (t) { googleSync('PATCH', DRIVE + '/' + meta.id, { trashed: !!t }); return f; },
      getBlob: function () {
        var r = googleSync('GET', DRIVE + '/' + meta.id + '?alt=media', null, { responseBase64: true });
        return Blob(base64KeBytesU8(r.bodyBase64 || ''), r.contentType || meta.mimeType, meta.name);
      },
      getSize: function () { return Number(meta.size) || 0; }
    };
    return f;
  }
  function FolderObj(meta) {
    return {
      getId: function () { return meta.id; },
      getName: function () { return meta.name; },
      getUrl: function () { return 'https://drive.google.com/drive/folders/' + meta.id; },
      createFile: function (blob) {
        var batas = 'ck' + Date.now().toString(36) + Math.random().toString(36).slice(2);
        var info = { name: blob.getName() || ('file_' + Date.now()), parents: [meta.id], mimeType: blob.getContentType() };
        var depan = new TextEncoder().encode('--' + batas + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(info) +
          '\r\n--' + batas + '\r\nContent-Type: ' + blob.getContentType() + '\r\n\r\n');
        var belakang = new TextEncoder().encode('\r\n--' + batas + '--');
        var isi = blob.__u8, semua = new Uint8Array(depan.length + isi.length + belakang.length);
        semua.set(depan, 0); semua.set(isi, depan.length); semua.set(belakang, depan.length + isi.length);
        var r = googleSync('POST', UPLOAD + '?uploadType=multipart&fields=id,name,mimeType,size', null,
          { bodyBase64: u8KeBase64(semua), headers: { 'Content-Type': 'multipart/related; boundary=' + batas } });
        return FileObj(JSON.parse(r.body));
      },
      createFolder: function (n) { return buatFolder(n, meta.id); }
    };
  }
  function buatFolder(nama, induk) {
    var body = { name: nama, mimeType: 'application/vnd.google-apps.folder' };
    if (induk) body.parents = [induk];
    var r = googleSync('POST', DRIVE + '?fields=id,name', body);
    return FolderObj(JSON.parse(r.body));
  }
  global.DriveApp = {
    Access: { ANYONE: 'ANYONE', ANYONE_WITH_LINK: 'ANYONE_WITH_LINK', PRIVATE: 'PRIVATE', DOMAIN: 'DOMAIN', DOMAIN_WITH_LINK: 'DOMAIN_WITH_LINK' },
    Permission: { VIEW: 'VIEW', EDIT: 'EDIT', COMMENT: 'COMMENT', NONE: 'NONE' },
    createFolder: function (n) { return buatFolder(n, null); },
    getFolderById: function (id) {
      if (!id) throw new Error('Folder foto belum dibuat. Tutup lalu buka lagi aplikasi.');
      return FolderObj({ id: id, name: '' });
    },
    getFileById: function (id) {
      var r = googleSync('GET', DRIVE + '/' + encodeURIComponent(id) + '?fields=id,name,mimeType,size');
      return FileObj(JSON.parse(r.body));
    },
    getRootFolder: function () { return FolderObj({ id: 'root', name: 'My Drive' }); }
  };

  // ---------- HtmlService / ScriptApp (tidak dipakai di aplikasi) ----------
  global.HtmlService = {
    XFrameOptionsMode: { ALLOWALL: 'ALLOWALL', DEFAULT: 'DEFAULT' },
    createHtmlOutput: function (h) { var o = { getContent: function () { return h || ''; }, setTitle: function () { return o; }, setXFrameOptionsMode: function () { return o; }, addMetaTag: function () { return o; }, setWidth: function () { return o; }, setHeight: function () { return o; } }; return o; },
    createHtmlOutputFromFile: function () { return global.HtmlService.createHtmlOutput(''); },
    createTemplateFromFile: function () { return { evaluate: function () { return global.HtmlService.createHtmlOutput(''); } }; }
  };
  global.ScriptApp = { getService: function () { return { getUrl: function () { return APP_URL; } }; }, getScriptId: function () { return 'aplikasi'; } };

  // ===================================================================
  // Menjalankan fungsi server & mengirim perubahan
  // ===================================================================
  var antrean = Promise.resolve();
  var siapResolve, siap = new Promise(function (r) { siapResolve = r; });

  async function kirimPerubahan() {
    if (!st.ops.length) return;
    var ops = st.ops; st.ops = [];
    var url = SHEETS + '/' + encodeURIComponent(st.ssId) + ':batchUpdate';
    var potong = 400, coba = 0;
    for (var i = 0; i < ops.length; i += potong) {
      var bagian = ops.slice(i, i + potong);
      for (;;) {
        try { await googleAsync('POST', url, { requests: bagian }); break; }
        catch (e) {
          coba++;
          if (coba >= 3 || (e.status && e.status >= 400 && e.status < 500 && e.status !== 401 && e.status !== 429)) {
            // Data di memori sudah tidak sama dengan di Drive: muat ulang dari Drive.
            try { await muatSpreadsheet(); } catch (e2) {}
            throw new Error('Gagal menyimpan ke Google Drive. Periksa internet lalu coba lagi. (' + e.message + ')');
          }
          await new Promise(function (r) { setTimeout(r, 800 * coba); });
        }
      }
    }
  }

  function salinJson(v) {
    if (v === undefined) return null;
    return JSON.parse(JSON.stringify(v, function (k, x) { return x === undefined ? null : x; }));
  }

  function jalankan(nama, args) {
    var tugas = antrean.then(async function () {
      await siap;
      st.tokenNow = await st.token();
      var fn = global[nama];
      if (typeof fn !== 'function' || nama.charAt(nama.length - 1) === '_') throw new Error('Fungsi ' + nama + ' tidak ditemukan.');
      await new Promise(function (r) { setTimeout(r, 30); });   // beri waktu tampilan memuat
      var hasil, galat = null;
      if (typeof global.awalJalan_ === 'function') global.awalJalan_();   // kosongkan cache antar-panggilan
      try { hasil = fn.apply(null, salinJson(args || [])); }
      catch (e) { galat = e; }
      try { await kirimPerubahan(); }
      catch (e) { if (!galat) galat = e; }
      if (galat) throw (galat instanceof Error ? galat : new Error(String(galat)));
      return salinJson(hasil);
    });
    antrean = tugas.catch(function () {});
    return tugas;
  }

  global.GAS = {
    run: jalankan,
    siap: function () { return siap; },
    /**
     * opsi: { ssId, email, token: async () => accessToken, props: {OPENROUTER_API_KEY: ...} }
     */
    mulai: async function (opsi) {
      st.ssId = opsi.ssId; st.email = opsi.email || ''; st.token = opsi.token; st.tokenDitolak = opsi.tokenDitolak || null;
      st.overlayProps = Object.assign({ OPENROUTER_API_KEY: '' }, opsi.props || {});
      st.tokenNow = await st.token();
      await muatSpreadsheet();
      siapResolve();
    },
    muatUlang: function () {
      var t = antrean.then(async function () { st.tokenNow = await st.token(); await muatSpreadsheet(); });
      antrean = t.catch(function () {});
      return t;
    },
    aturProp: function (o) { Object.assign(st.overlayProps, o || {}); },
    infoSheet: function () { return { id: st.ssId, nama: st.ssName, url: 'https://docs.google.com/spreadsheets/d/' + st.ssId + '/edit' }; },
    _st: st,
    _formatDate: formatDate
  };
})(window);
