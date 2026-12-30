/* Thay google.script.run / google.script.url của Apps Script bằng gọi /api/rpc (bản Vercel).
   Giao diện (JavaScript.html, Realtime.html) giữ nguyên, không cần sửa. */
(function () {
  var g = window.google = window.google || {};
  var XLSX_URL = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
  var PLAN_COLUMNS = ['Resource Name', 'JO No', 'Color Code', 'Cust Color Desc', 'Act Ex-FTY'];

  function encode(v) {
    if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v.getTime()) ? '' : { $d: v.toISOString() };
    return v;
  }
  function loadXlsx() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    return new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = XLSX_URL;
      s.onload = function () { resolve(window.XLSX); };
      s.onerror = function () { reject(new Error('Không tải được thư viện đọc Excel — kiểm tra mạng.')); };
      document.head.appendChild(s);
    });
  }
  /** Form đồng bộ Plan: đọc sheet "Plan" ngay trên máy (file .xlsm có thể rất nặng), chỉ gửi các cột cần. */
  function formToArg(form) {
    var token = form.token ? form.token.value : '';
    var file = form.plan_file && form.plan_file.files ? form.plan_file.files[0] : null;
    if (!file) return Promise.resolve({ token: token, plan_file: { __plan: null } });
    return loadXlsx().then(function (XLSX) {
      return file.arrayBuffer().then(function (buf) {
        var wb = XLSX.read(buf, { type: 'array', cellDates: true, sheets: ['Plan'] });
        var ws = wb.Sheets['Plan'];
        if (!ws) return { token: token, plan_file: { __plan: null } };
        var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: false });
        if (!aoa.length) return { token: token, plan_file: { __plan: [[]] } };
        var header = aoa[0].map(function (h) { return String(h).trim(); });
        var idx = [];
        header.forEach(function (h, i) { if (PLAN_COLUMNS.indexOf(h) > -1) idx.push(i); });
        var rows = aoa.map(function (r, n) {
          return idx.map(function (i) { return n === 0 ? header[i] : encode(r[i] === undefined ? '' : r[i]); });
        });
        return { token: token, plan_file: { __plan: rows } };
      });
    });
  }
  function rpc(fn, args) {
    return Promise.all(args.map(function (a) {
      return (a && a.tagName === 'FORM') ? formToArg(a) : a;
    })).then(function (realArgs) {
      return fetch('/api/rpc', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ fn: fn, args: realArgs })
      });
    }).then(function (r) {
      return r.json().catch(function () { throw new Error('Máy chủ lỗi (' + r.status + ')'); });
    }).then(function (d) {
      if (d && d.error) throw new Error(d.error);
      return d ? d.r : undefined;
    }, function (e) {
      throw new Error(e && /fetch|network/i.test(e.message) ? 'Mất kết nối mạng — thử lại.' : (e && e.message) || String(e));
    });
  }
  function makeRunner(ok, fail) {
    return new Proxy({}, {
      get: function (_, name) {
        if (name === 'withSuccessHandler') return function (f) { return makeRunner(f, fail); };
        if (name === 'withFailureHandler') return function (f) { return makeRunner(ok, f); };
        if (name === 'withUserObject') return function () { return makeRunner(ok, fail); };
        if (typeof name !== 'string') return undefined;
        return function () {
          var args = Array.prototype.slice.call(arguments);
          rpc(name, args).then(function (res) { if (ok) ok(res); }, function (err) { if (fail) fail(err); else console.error(err); });
        };
      }
    });
  }
  var params = {};
  new URLSearchParams(window.location.search).forEach(function (v, k) { params[k] = v; });
  g.script = {
    get run() { return makeRunner(null, null); },
    url: { getLocation: function (cb) { cb({ parameter: params, parameters: {}, hash: (window.location.hash || '').slice(1) }); } },
    host: { close: function () {}, setHeight: function () {}, setWidth: function () {} }
  };
})();
