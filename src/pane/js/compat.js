/* Midad - compatibility layer. Loaded first.
   The pane is written in plain ES5 so it also runs in the old web views some Office builds still use
   (Internet Explorer 11 "Trident" in volume-licensed Office 2016/2019, EdgeHTML in early Microsoft 365).
   Rules for every file in this folder: no arrow functions, let/const, template strings, async/await,
   classes, for-of, spread, default parameters, Object.assign, Array.find/includes, String.includes. */
(function () {
  'use strict';
  var M = window.Midad = window.Midad || {};

  M.extend = function (to) {
    for (var i = 1; i < arguments.length; i++) {
      var from = arguments[i];
      if (from) for (var k in from) if (Object.prototype.hasOwnProperty.call(from, k)) to[k] = from[k];
    }
    return to;
  };
  M.has = function (v) { return v !== undefined && v !== null && v !== ''; };
  M.contains = function (str, part) { return String(str).indexOf(part) !== -1; };

  // Settings live in the web view's own storage for https://localhost (per Windows user, never in the document).
  M.store = {
    get: function (k, d) { try { var v = window.localStorage.getItem('midad_' + k); return v === null || v === undefined ? d : v; } catch (e) { return d; } },
    set: function (k, v) { try { window.localStorage.setItem('midad_' + k, String(v)); } catch (e) {} }
  };

  // First strongly-directional character decides, as dir="auto" would (IE 11 has no dir="auto").
  M.dirOf = function (text) {
    var m = /[A-Za-zÀ-ɏЀ-ӿ]|[֐-ࣿיִ-﷿ﹰ-ﻼ]/.exec(String(text || ''));
    if (!m) return '';
    return /[֐-ࣿיִ-﷿ﹰ-ﻼ]/.test(m[0]) ? 'rtl' : 'ltr';
  };

  // Minimal Promise for web views without one (IE 11). Office.js brings its own, but only after it loads.
  if (typeof window.Promise !== 'function') {
    (function () {
      function P(fn) {
        var self = this; self._s = 0; self._v = undefined; self._q = [];
        try { fn(function (v) { settle(self, 1, v); }, function (e) { settle(self, 2, e); }); } catch (e) { settle(self, 2, e); }
      }
      function settle(p, s, v) {
        if (p._s) return;
        if (s === 1 && v && (typeof v === 'object' || typeof v === 'function')) {
          var then;
          try { then = v.then; } catch (e) { return settle(p, 2, e); }
          if (typeof then === 'function') {
            var called = false;
            try {
              then.call(v, function (x) { if (!called) { called = true; settle(p, 1, x); } },
                function (e) { if (!called) { called = true; settle(p, 2, e); } });
            } catch (e2) { if (!called) settle(p, 2, e2); }
            return;
          }
        }
        p._s = s; p._v = v;
        var q = p._q; p._q = [];
        for (var i = 0; i < q.length; i++) run(p, q[i]);
      }
      function run(p, h) {
        setTimeout(function () {
          var cb = p._s === 1 ? h.ok : h.fail;
          if (typeof cb !== 'function') return p._s === 1 ? h.res(p._v) : h.rej(p._v);
          try { h.res(cb(p._v)); } catch (e) { h.rej(e); }
        }, 0);
      }
      P.prototype.then = function (ok, fail) {
        var p = this;
        return new P(function (res, rej) {
          var h = { ok: ok, fail: fail, res: res, rej: rej };
          if (p._s) run(p, h); else p._q.push(h);
        });
      };
      P.prototype['catch'] = function (fail) { return this.then(null, fail); };
      P.resolve = function (v) { return new P(function (res) { res(v); }); };
      P.reject = function (e) { return new P(function (_, rej) { rej(e); }); };
      P.all = function (list) {
        return new P(function (res, rej) {
          var out = [], left = list.length;
          if (!left) return res(out);
          for (var i = 0; i < list.length; i++) (function (i) {
            P.resolve(list[i]).then(function (v) { out[i] = v; if (!--left) res(out); }, rej);
          })(i);
        });
      };
      window.Promise = P;
    })();
  }

  // Run fn(item, index) -> promise over a list, one after the other. Resolves to the list of results.
  M.series = function (list, fn) {
    var out = [], i = 0;
    function next() {
      if (i >= list.length) return Promise.resolve(out);
      var k = i++;
      return Promise.resolve(fn(list[k], k)).then(function (v) { out.push(v); return next(); });
    }
    return next();
  };

  // Script errors go to the local server's log: old web views have no developer tools.
  // Only the error text and its location are sent - never document or chat content.
  var reported = 0;
  M.report = function (msg) {
    if (reported++ > 10) return;
    try {
      var x = new XMLHttpRequest();
      x.open('POST', '/api/client-log', true);
      x.setRequestHeader('Content-Type', 'application/json');
      x.send(JSON.stringify({ msg: String(msg).slice(0, 600), ua: navigator.userAgent }));
    } catch (e) {}
  };
  window.onerror = function (msg, src, line, col) {
    M.report('onerror: ' + msg + ' @ ' + String(src || '').replace(/^.*\//, '') + ':' + line + ':' + col);
  };
})();
