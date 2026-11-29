/* Test double for office.js (NOT part of the add-in). Works in Node and in a browser.
   Every property read returns another recording proxy, every call and assignment is appended to a log,
   so a test can assert exactly which Office API operations a command performed.
     Node:     require(...).install('Word', { selection, data, supported }) -> { log }
     Browser:  served at /lib/office/office.js by the test server; the host comes from ?host=Word,
               the log is window.__ops and the selection is window.__selection. */
(function (root) {
  'use strict';
  var SKIP = /\.(load|sync)$/;

  function recorder(log, data) {
    var cache = {};
    function node(p) {
      if (cache[p]) return cache[p];
      var f = function () {};
      return (cache[p] = new Proxy(f, {
        get: function (_, k) {
          if (typeof k === 'symbol' || k === 'toJSON') return undefined;
          if (k === 'then') {
            // ctx.sync() returns a promise; everything else must not look like one
            return /\.sync\(\)$/.test(p) ? function (ok) { return Promise.resolve().then(ok); } : undefined;
          }
          if (k in data) return typeof data[k] === 'function' ? data[k](p) : data[k];
          if (k === 'items') return cache[p + '.items#'] || (cache[p + '.items#'] = [node(p + '[0]'), node(p + '[1]')]);
          return node(p + '.' + String(k));
        },
        set: function (_, k, v) { log.push(p + '.' + String(k) + ' = ' + JSON.stringify(v)); return true; },
        apply: function (_, self, args) {
          var a = Array.prototype.map.call(args, function (x) { return typeof x === 'function' ? '<obj>' : JSON.stringify(x); }).join(', ');
          if (!SKIP.test(p)) log.push(p + '(' + a + ')');
          return node(p + '(' + a.slice(0, 40) + ')');
        }
      }));
    }
    return node;
  }

  var DEFAULTS = {
    text: 'تقرير المبيعات السنوي. قام محمد بزيارة الفرع الرئيسي في الرياض. بلغت المبيعات 120 ألف ريال في الربع الأول و150 ألف ريال في الربع الثاني.',
    values: [['المنتج', 'السعر', 'الكمية'], ['قلم', 2.5, 10], ['دفتر', 7, 4]],
    formulas: [['المنتج', 'السعر', 'الكمية'], ['قلم', 2.5, '=B2*4'], ['دفتر', 7, '=SUM(B2:B3)']],
    address: 'Sheet1!A1:C3', rowCount: 3, columnCount: 3, rowIndex: 0, columnIndex: 0, name: 'Table1', id: 'id-1',
    changeTrackingMode: 'Off', content: 'Please check this number', authorName: 'Sara', resolved: false
  };

  function install(host, opts) {
    opts = opts || {};
    var log = opts.log || [], data = {}, k;
    for (k in DEFAULTS) data[k] = DEFAULTS[k];
    for (k in (opts.data || {})) data[k] = opts.data[k];
    var node = recorder(log, data);
    function run(prefix) { return function (fn) { return Promise.resolve().then(function () { return fn(node(prefix)); }); }; }
    root.Word = { run: run('word') };
    root.Excel = { run: run('excel') };
    root.PowerPoint = { run: run('ppt') };
    root.Office = {
      HostType: { Word: 'Word', Excel: 'Excel', PowerPoint: 'PowerPoint' },
      CoercionType: { Text: 'text', Matrix: 'matrix' }, AsyncResultStatus: { Succeeded: 'succeeded' },
      onReady: function (fn) { setTimeout(function () { if (fn) fn({ host: host }); }, 0); return Promise.resolve({ host: host }); },
      context: {
        host: host,
        displayLanguage: opts.language || 'en-US',
        contentLanguage: opts.language || 'en-US',
        diagnostics: { host: host, platform: 'PC', version: '16.0.17928.20114 (fake)' },
        requirements: { isSetSupported: function (s, v) { return opts.supported ? opts.supported(s, v) : true; } },
        document: {
          getSelectedDataAsync: function (t, cb) {
            var sel = typeof root.__selection === 'string' ? root.__selection : (opts.selection || '');
            cb({ status: 'succeeded', value: sel });
          },
          setSelectedDataAsync: function (text, o, cb) { log.push('common.setSelectedData(' + JSON.stringify(text) + ')'); cb({ status: 'succeeded' }); }
        }
      }
    };
    return { log: log };
  }

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { install: install, DEFAULTS: DEFAULTS };
  } else {
    var q = {};
    String(root.location.search || '').replace(/^\?/, '').split('&').forEach(function (kv) {
      var i = kv.indexOf('='); if (i > 0) q[decodeURIComponent(kv.slice(0, i))] = decodeURIComponent(kv.slice(i + 1));
    });
    root.__ops = [];
    if (q.host && q.host !== 'none') {
      install(q.host, {
        log: root.__ops, language: q.lang || 'en-US', selection: q.sel || '',
        supported: q.old ? function (s, v) { return Number(v) <= 1.1; } : null
      });
    }
  }
})(typeof window !== 'undefined' ? window : globalThis);
