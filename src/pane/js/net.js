/* Midad - network helpers. XMLHttpRequest only: it streams in every web view Office uses,
   including the ones without fetch() (Internet Explorer 11). All requests go to this add-in's own
   local server; the pane's content-security policy forbids anything else. ES5 only (see compat.js). */
(function () {
  'use strict';
  var M = window.Midad = window.Midad || {};

  function httpError(x) {
    var body = '', msg = '', code = '';
    try { body = x.responseText || ''; } catch (e) {}
    try { var j = JSON.parse(body); msg = (j.error && (j.error.message || j.error)) || j.message || ''; code = (j.error && j.error.code) || ''; } catch (e2) {}
    var err = new Error(msg ? String(msg) : 'HTTP ' + x.status + (body ? ' ' + body.slice(0, 200) : ''));
    err.status = x.status; err.body = body; err.code = String(code || '');
    return err;
  }

  // -> Promise of the parsed JSON
  function json(method, url, body, timeout) {
    return new Promise(function (resolve, reject) {
      var x = new XMLHttpRequest();
      x.open(method, url, true);
      if (body !== undefined && body !== null) x.setRequestHeader('Content-Type', 'application/json');
      x.timeout = timeout || 20000;
      x.onreadystatechange = function () {
        if (x.readyState !== 4) return;
        if (x.status >= 200 && x.status < 300) {
          try { resolve(x.responseText ? JSON.parse(x.responseText) : null); } catch (e) { reject(new Error('Bad JSON from ' + url)); }
        } else if (x.status) reject(httpError(x));
      };
      x.onerror = function () { var e = new Error('network'); e.code = 'network'; reject(e); };
      x.ontimeout = function () { var e = new Error('timeout'); e.code = 'timeout'; reject(e); };
      x.send(body !== undefined && body !== null ? JSON.stringify(body) : null);
    });
  }

  /* One streamed chat completion (OpenAI-compatible server-sent events).
     on.text(delta), on.thinking() are called while it streams.
     Returns { promise, abort() }; the promise resolves to { content, reasoning, finish, aborted }
     (finish = the server's finish_reason, e.g. "length" when the context window ran out) and keeps partial text on abort. */
  function chat(url, body, on) {
    var x = new XMLHttpRequest(), seen = 0, buf = '', content = '', reasoning = '', finish = '', aborted = false, settled = false;
    function onLine(ln) {
      ln = ln.replace(/^\s+|\s+$/g, '');
      if (ln.indexOf('data:') !== 0) return;
      var d = ln.slice(5).replace(/^\s+/, '');
      if (!d || d === '[DONE]') return;
      var j, c;
      try { j = JSON.parse(d); } catch (e) { return; }
      c = j.choices && j.choices[0] && (j.choices[0].delta || j.choices[0].message);
      if (!c) return;
      if (j.choices[0].finish_reason) finish = String(j.choices[0].finish_reason);
      if (c.content) { content += c.content; if (on && on.text) on.text(c.content, content); }
      else if (c.reasoning || c.reasoning_content) { reasoning += String(c.reasoning || c.reasoning_content); if (on && on.thinking) on.thinking(); }
    }
    function pump(final) {
      var text;
      try { text = x.responseText; } catch (e) { return; }
      if (!text || text.length <= seen) { if (final && buf) { onLine(buf); buf = ''; } return; }
      buf += text.slice(seen); seen = text.length;
      var lines = buf.split('\n'); buf = lines.pop();
      for (var i = 0; i < lines.length; i++) onLine(lines[i]);
      if (final && buf) { onLine(buf); buf = ''; }
    }
    var promise = new Promise(function (resolve, reject) {
      function done(fn, v) { if (!settled) { settled = true; fn(v); } }
      x.open('POST', url, true);
      x.setRequestHeader('Content-Type', 'application/json');
      x.setRequestHeader('Accept', 'text/event-stream');
      x.onprogress = function () { if (x.status === 200) pump(false); };
      x.onreadystatechange = function () {
        if (x.readyState === 3 && x.status === 200) pump(false);
        if (x.readyState !== 4) return;
        if (aborted) return done(resolve, { content: content, reasoning: reasoning, finish: finish, aborted: true });
        if (x.status === 200) {
          pump(true);
          // A server that ignored "stream" answers with one JSON object instead of events.
          if (!content && seen) {
            try {
              var j = JSON.parse(x.responseText), m = j.choices && j.choices[0] && j.choices[0].message;
              if (m && m.content) content = m.content;
            } catch (e) {}
          }
          return done(resolve, { content: content, reasoning: reasoning, finish: finish, aborted: false });
        }
        if (x.status) return done(reject, httpError(x));
      };
      x.onerror = function () { var e = new Error('network'); e.code = 'network'; done(reject, e); };
      x.onabort = function () { done(resolve, { content: content, reasoning: reasoning, finish: finish, aborted: true }); };
      x.send(JSON.stringify(body));
    });
    return { promise: promise, abort: function () { aborted = true; try { x.abort(); } catch (e) {} } };
  }

  M.net = { json: json, chat: chat };
})();
