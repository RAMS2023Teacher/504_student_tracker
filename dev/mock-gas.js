/* Fake Google Apps Script services so Code.gs + App.html can run in a plain browser for testing. */
(function () {
  var qs = new URLSearchParams(location.search);
  var OWNER = 'coordinator@school.example';
  window.MOCK_USER = qs.get('as') || OWNER;
  window.MOCK_MAIL = [];
  var sheets = {};
  function Sheet(name) { this.name = name; this.rows = []; }
  function clean(v) { return typeof v === 'string' && v.charAt(0) === "'" ? v.slice(1) : (v === undefined ? '' : v); }
  Sheet.prototype = {
    getLastColumn: function () { return this.rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0); },
    getLastRow: function () { return this.rows.length; },
    appendRow: function (r) { this.rows.push(r.map(clean)); },
    deleteRow: function (n) { this.rows.splice(n - 1, 1); },
    deleteRows: function (n, count) { this.rows.splice(n - 1, count); },
    setFrozenRows: function () {},
    getDataRange: function () { return this.getRange(1, 1, Math.max(1, this.rows.length), Math.max(1, this.getLastColumn())); },
    getRange: function (r, c, nr, nc) {
      var sh = this; nr = nr || 1; nc = nc || 1;
      return {
        getValues: function () {
          var out = [];
          for (var i = 0; i < nr; i++) { var row = []; for (var j = 0; j < nc; j++) { var v = (sh.rows[r - 1 + i] || [])[c - 1 + j]; row.push(v === undefined ? '' : v); } out.push(row); }
          return out;
        },
        setValues: function (vals) {
          vals.forEach(function (row, i) { row.forEach(function (v, j) { sh.rows[r - 1 + i] = sh.rows[r - 1 + i] || []; var R = sh.rows[r - 1 + i]; while (R.length < c - 1 + j) R.push(''); R[c - 1 + j] = clean(v); }); });
          return this;
        },
        setValue: function (v) { return this.setValues([[v]]); },
        setFontWeight: function () { return this; },
      };
    },
  };
  var ss = {
    getSheetByName: function (n) { return sheets[n] || null; },
    insertSheet: function (n) { return (sheets[n] = new Sheet(n)); },
    getUrl: function () { return 'https://docs.google.com/spreadsheets/d/DEMO'; },
    getSpreadsheetTimeZone: function () { return 'America/New_York'; },
  };
  window.MOCK_SHEETS = sheets;
  window.SpreadsheetApp = { getActiveSpreadsheet: function () { return ss; }, getUi: function () { return { alert: function () {} }; } };
  window.Session = {
    getActiveUser: function () { return { getEmail: function () { return window.MOCK_USER; } }; },
    getEffectiveUser: function () { return { getEmail: function () { return OWNER; } }; },
  };
  window.MailApp = { sendEmail: function (m) { window.MOCK_MAIL.push(m); } };
  window.LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
  window.ScriptApp = {
    getService: function () { return { getUrl: function () { return 'https://script.google.com/macros/s/DEMO/exec'; } }; },
    getProjectTriggers: function () { return []; }, deleteTrigger: function () {},
    newTrigger: function () { var c = { timeBased: function () { return c; }, everyDays: function () { return c; }, atHour: function () { return c; }, create: function () {} }; return c; },
  };
  window.Utilities = {
    getUuid: function () { return crypto.randomUUID(); },
    formatDate: function (d, tz, f) {
      if (f === 'u') return String(d.getDay() || 7);
      if (f === 'yyyy-MM-dd') return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
      return d.toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric' });
    },
  };
  function noDates(v, path) {
    if (v instanceof Date) throw new Error('Date returned to client at ' + path + ' (real Apps Script would fail)');
    if (v && typeof v === 'object') Object.keys(v).forEach(function (k) { noDates(v[k], path + '.' + k); });
  }
  function runner(ok, fail) {
    return new Proxy({}, { get: function (_, fn) {
      if (fn === 'withSuccessHandler') return function (f) { return runner(f, fail); };
      if (fn === 'withFailureHandler') return function (f) { return runner(ok, f); };
      return function (arg) {
        setTimeout(function () {
          var res;
          try { res = window[fn](arg === undefined ? undefined : JSON.parse(JSON.stringify(arg))); noDates(res, fn); }
          catch (e) { console.warn('server error in ' + fn + ': ' + e.message); if (fail) fail(e); return; }
          if (ok) ok(res === undefined ? null : JSON.parse(JSON.stringify(res)));
        }, 30);
      };
    } });
  }
  window.google = { script: { run: runner(null, null), url: { getLocation: function (cb) {
    var p = {}; qs.forEach(function (v, k) { p[k] = v; }); setTimeout(function () { cb({ parameter: p }); }, 10);
  } } } };
  window.MOCK_INIT = function () {
    setupCore_();
    saveSettingValue_('School Name', 'Sample Middle School');
    saveSettingValue_('Web App URL', 'https://script.google.com/macros/s/DEMO/exec');
    if (!qs.get('empty')) loadSampleData();
  };
})();
