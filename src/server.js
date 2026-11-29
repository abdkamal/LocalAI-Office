// Midad local server. Zero dependencies: Node built-ins only.
//
// It does two things, for this PC only (it listens on 127.0.0.1):
//   1. serves the task pane over HTTPS, which Office requires for add-ins;
//   2. forwards the pane's chat requests to a local model server (Ollama, LM Studio, llama.cpp, ...),
//      because a web page cannot call those servers directly (CORS).
//
// Privacy: request and response bodies are never written to disk or logged.
//
//   node server.js [--data <dir>] [--port <n>] [--http] [--office-lib <dir>]
//     --data        folder holding config.json, cert/ and logs/   (default: ../data next to the app)
//     --http        plain HTTP, for development and automated tests only
//     --office-lib  folder served at /lib/office/ (tests use a fake office.js)
'use strict';
const https = require('https');
const http = require('http');
const fs = require('fs');
const path = require('path');

const APP = __dirname;

function arg(name, dflt) {
  const i = process.argv.indexOf('--' + name);
  return i > 0 && i + 1 < process.argv.length ? process.argv[i + 1] : dflt;
}
const flag = name => process.argv.includes('--' + name);

function readJson(file, dflt) {
  try { return JSON.parse(fs.readFileSync(file, 'utf8').replace(/^﻿/, '')); } catch (e) { return dflt; }
}

const product = readJson(path.join(APP, 'product.json'), null) || readJson(path.join(APP, '..', 'product.json'), {});
if (!product.version) product.version = (readJson(path.join(APP, '..', 'package.json'), {}).version) || '0.0.0-dev';
const NAME = product.name || 'Midad';

const DATA = path.resolve(arg('data', path.join(APP, '..', 'data')));
const HTTP_ONLY = flag('http');

// Model servers known out of the box. Every one speaks the OpenAI-compatible /v1 API.
const DEFAULT_BACKENDS = {
  ollama: { label: 'Ollama', url: 'http://127.0.0.1:11434' },
  lmstudio: { label: 'LM Studio', url: 'http://127.0.0.1:1234' },
  llamacpp: { label: 'llama.cpp', url: 'http://127.0.0.1:8080' },
  jan: { label: 'Jan', url: 'http://127.0.0.1:1337' }
};

function loadConfig() {
  const file = path.join(DATA, 'config.json');
  const raw = readJson(file, {});
  const cfg = {
    port: Number(process.env.PORT || arg('port', raw.port || product.defaultPort || 3443)),
    pfxPassword: raw.pfxPassword || '',
    defaultBackend: raw.defaultBackend || 'ollama',
    officeJs: raw.officeJs === 'cdn' ? 'cdn' : 'local',
    strictHeaders: raw.strictHeaders !== false,
    backends: {}
  };
  const src = raw.backends && Object.keys(raw.backends).length ? raw.backends : DEFAULT_BACKENDS;
  for (const id of Object.keys(src)) {
    const b = src[id];
    if (!/^[\w-]{1,40}$/.test(id) || !b || b.enabled === false) continue;
    let u;
    try { u = new URL(String(b.url)); } catch (e) { continue; }
    if (u.protocol !== 'http:' && u.protocol !== 'https:') continue;
    cfg.backends[id] = {
      label: String(b.label || id).slice(0, 60),
      url: u,
      apiKey: b.apiKey ? String(b.apiKey) : '',
      // "remote" is shown in the pane so nobody sends a document to another machine by accident
      remote: !/^(localhost|127\.\d+\.\d+\.\d+|\[::1\])$/i.test(u.hostname)
    };
  }
  if (!cfg.backends[cfg.defaultBackend]) cfg.defaultBackend = Object.keys(cfg.backends)[0] || '';
  return cfg;
}
const cfg = loadConfig();
const PORT = cfg.port;
const ORIGIN = (HTTP_ONLY ? 'http' : 'https') + '://localhost:' + PORT;
const HOSTS = ['localhost:' + PORT, '127.0.0.1:' + PORT];
const PANE = path.join(APP, 'pane');
const OFFICE_LIB = path.resolve(arg('office-lib', path.join(APP, 'lib', 'office')));
const OFFICE_CDN = 'https://appsforoffice.microsoft.com';

// ------------------------------------------------------------------ logging
const LOG_DIR = path.join(DATA, 'logs');
const LOG = path.join(LOG_DIR, 'server.log');
try { fs.mkdirSync(LOG_DIR, { recursive: true }); } catch (e) {}
try { if (fs.statSync(LOG).size > 1024 * 1024) fs.renameSync(LOG, LOG + '.1'); } catch (e) {}
function log(msg) {
  const line = new Date().toISOString() + ' ' + msg;
  try { fs.appendFileSync(LOG, line + '\n'); } catch (e) {}
  if (!flag('quiet')) console.log(line);
}
// One broken request must never take the server down.
process.on('uncaughtException', e => log('ERROR ' + (e && e.stack || e)));
process.on('unhandledRejection', e => log('ERROR ' + (e && e.stack || e)));

// ------------------------------------------------------------------ helpers
const MIME = {
  '.html': 'text/html; charset=utf-8', '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8', '.png': 'image/png', '.json': 'application/json; charset=utf-8',
  '.xml': 'application/xml; charset=utf-8', '.svg': 'image/svg+xml', '.ico': 'image/x-icon',
  '.woff': 'font/woff', '.woff2': 'font/woff2', '.txt': 'text/plain; charset=utf-8'
};
const MAX_BODY = 16 * 1024 * 1024;       // a long document plus the conversation fits many times over
const PROBE_TIMEOUT = 2500;              // ms, per model server, when checking which ones are running
const CONNECT_TIMEOUT = Number(arg('connect-timeout', 15000));   // ms to reach a model server (tests shorten it)
const IDLE_TIMEOUT = 15 * 60 * 1000;     // ms without a single byte from the model (big models load slowly)
// Only these upstream paths are ever forwarded.
const ALLOWED = [/^\/v1\/(models|chat\/completions)$/, /^\/api\/(tags|version)$/];

function baseHeaders(extra) {
  const h = {
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer',
    'Cache-Control': 'no-store'
  };
  return Object.assign(h, extra || {});
}
function csp() {
  // The pane may only talk to this server. Office.js needs inline/eval in some hosts, so scripts stay
  // limited by origin, not by hash. In "cdn" mode Microsoft's CDN is allowed for office.js alone.
  const cdn = cfg.officeJs === 'cdn' ? ' ' + OFFICE_CDN : '';
  return "default-src 'self'; script-src 'self' 'unsafe-inline' 'unsafe-eval'" + cdn +
    "; style-src 'self' 'unsafe-inline'; img-src 'self' data:" + cdn + "; font-src 'self' data:; connect-src 'self'" + cdn +
    "; object-src 'none'; base-uri 'none'; form-action 'none'";
}
function send(res, code, body, type, extra) {
  if (res.headersSent) return res.destroy();           // already streaming: nothing left to say
  res.writeHead(code, baseHeaders(Object.assign({ 'Content-Type': type || 'text/plain; charset=utf-8' }, extra || {})));
  res.end(body);
}
const sendJson = (res, code, obj) => send(res, code, JSON.stringify(obj), MIME['.json']);
// Refuse a request whose body we are not going to read: answer, then drop the connection.
function refuse(req, res, code, body) {
  res.on('finish', () => req.destroy());
  send(res, code, body, undefined, { Connection: 'close' });
}

function readBody(req, limit) {
  return new Promise((resolve, reject) => {
    const chunks = []; let n = 0;
    req.on('data', c => {
      n += c.length;
      if (n > limit) { reject(Object.assign(new Error('too large'), { code: 413 })); req.pause(); } else chunks.push(c);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

// ------------------------------------------------------------------ static files
function serveStatic(req, res, urlPath) {
  let base = PANE, rel = urlPath;
  if (urlPath.startsWith('/lib/office/')) { base = OFFICE_LIB; rel = urlPath.slice('/lib/office'.length); }
  if (rel === '/') rel = '/taskpane.html';
  let file;
  try { file = path.normalize(path.join(base, decodeURIComponent(rel))); } catch (e) { return send(res, 400, 'Bad request'); }
  if (file.indexOf('\0') >= 0) return send(res, 400, 'Bad request');
  if (!file.startsWith(base + path.sep)) return send(res, 403, 'Forbidden');
  fs.stat(file, (err, st) => {
    if (err || !st.isFile()) return send(res, 404, 'Not found');
    const ext = path.extname(file).toLowerCase();
    const type = MIME[ext] || 'application/octet-stream';
    // Revalidate on every load so an upgrade takes effect at once, but answer 304 to keep the pane fast.
    const tag = '"' + st.size.toString(36) + '-' + Math.floor(st.mtimeMs).toString(36) + '-' + product.version + '"';
    const headers = { 'Content-Type': type, 'Cache-Control': 'no-cache', ETag: tag };
    if (ext === '.html' && cfg.strictHeaders) headers['Content-Security-Policy'] = csp();
    if (req.headers['if-none-match'] === tag) { res.writeHead(304, baseHeaders(headers)); return res.end(); }
    fs.readFile(file, (e2, data) => {
      if (e2) return send(res, 404, 'Not found');
      if (ext === '.html') {
        let html = data.toString('utf8').replace(/\{\{VERSION\}\}/g, product.version);
        html = html.replace(/\{\{REPO\}\}/g, /^https:\/\/[\w.\/-]+$/.test(product.repo || '') ? product.repo : '');
        if (cfg.officeJs === 'cdn') html = html.replace('/lib/office/office.js', OFFICE_CDN + '/lib/1/hosted/office.js');
        data = Buffer.from(html, 'utf8');
      }
      res.writeHead(200, baseHeaders(headers));
      res.end(req.method === 'HEAD' ? undefined : data);
    });
  });
}

// ------------------------------------------------------------------ model servers
function upstreamOptions(b, upstreamPath, method, headers) {
  const u = b.url;
  const prefix = u.pathname.replace(/\/+$/, '');         // a server mounted under a sub-path keeps it
  if (b.apiKey) headers.Authorization = 'Bearer ' + b.apiKey;
  return {
    lib: u.protocol === 'https:' ? https : http,
    opts: {
      hostname: u.hostname.replace(/^\[|\]$/g, ''), port: u.port || (u.protocol === 'https:' ? 443 : 80),
      path: prefix + upstreamPath, method, headers
    }
  };
}

function proxy(req, res, backendName, upstreamPath) {
  const b = cfg.backends[backendName];
  if (!b) return sendJson(res, 404, { error: { message: 'Unknown model server "' + backendName + '"', code: 'unknown_backend' } });
  const q = upstreamPath.indexOf('?');
  const pathOnly = q >= 0 ? upstreamPath.slice(0, q) : upstreamPath;
  if (!ALLOWED.some(r => r.test(pathOnly))) return send(res, 403, 'Path not allowed');
  if (req.method !== 'GET' && req.method !== 'POST') return send(res, 405, 'Method not allowed');
  const headers = { Accept: req.headers.accept || '*/*' };
  if (req.method === 'POST') {
    // A cross-site form cannot send JSON without a preflight, and this server answers no preflight.
    if (!/^application\/json\b/i.test(req.headers['content-type'] || '')) return refuse(req, res, 415, 'JSON only');
    if (Number(req.headers['content-length'] || 0) > MAX_BODY) return refuse(req, res, 413, 'Request too large');
    headers['Content-Type'] = 'application/json';
    if (req.headers['content-length']) headers['Content-Length'] = req.headers['content-length'];
  }
  const { lib, opts } = upstreamOptions(b, upstreamPath, req.method, headers);
  let done = false, sent = 0;
  const fail = (code, key, detail) => {
    if (done) return; done = true;
    log('PROXY ' + backendName + ' ' + pathOnly + ' -> ' + key + (detail ? ' ' + detail : ''));
    sendJson(res, code, { error: { message: b.label + ': ' + key + (detail ? ' (' + detail + ')' : ''), code: key, backend: backendName } });
  };
  const up = lib.request(opts, ur => {
    done = true;
    up.setTimeout(IDLE_TIMEOUT);
    const type = ur.headers['content-type'] || 'application/json';
    res.writeHead(ur.statusCode, baseHeaders({
      // Old web views guess the charset of an event stream; say it.
      'Content-Type': /charset=/i.test(type) ? type : type + '; charset=utf-8',
      'X-Accel-Buffering': 'no'
    }));
    ur.on('error', () => res.destroy());                // model server dropped mid-stream
    ur.pipe(res);
  });
  // Two different waits. Reaching the model server must be quick. Its first byte may take minutes:
  // it answers only after the model is loaded into memory and has produced its first word.
  const connectTimer = setTimeout(() => { fail(504, 'model_server_timeout', 'no connection'); up.destroy(); }, CONNECT_TIMEOUT);
  up.on('socket', s => { if (s.connecting) s.once('connect', () => clearTimeout(connectTimer)); else clearTimeout(connectTimer); });
  up.on('close', () => clearTimeout(connectTimer));
  up.setTimeout(IDLE_TIMEOUT, () => { fail(504, 'model_server_timeout', 'no answer'); up.destroy(); });
  up.on('error', e => fail(502, 'unreachable', e.code || e.message));
  res.on('close', () => up.destroy());                  // the user pressed Stop: stop generating too
  req.on('data', c => { sent += c.length; if (sent > MAX_BODY) { fail(413, 'too_large'); up.destroy(); } });
  req.pipe(up);
}

// Is this model server Ollama? Only Ollama answers /api/version. The pane needs to know because Ollama
// switches a model's "thinking" off with its own request field.
function isOllama(b) {
  return new Promise(resolve => {
    const { lib, opts } = upstreamOptions(b, '/api/version', 'GET', { Accept: 'application/json' });
    const r = lib.request(opts, ur => {
      const chunks = [];
      ur.on('data', c => { if (chunks.length < 8) chunks.push(c); });
      ur.on('end', () => {
        try { resolve(ur.statusCode === 200 && typeof JSON.parse(Buffer.concat(chunks).toString('utf8')).version === 'string'); } catch (e) { resolve(false); }
      });
      ur.on('error', () => resolve(false));
    });
    r.setTimeout(PROBE_TIMEOUT, () => { r.destroy(); resolve(false); });
    r.on('error', () => resolve(false));
    r.end();
  });
}

// Ask one model server which models it has. Always resolves.
function probe(id) {
  const b = cfg.backends[id];
  const out = { id, label: b.label, remote: b.remote, ok: false, models: [] };
  return probeModels(b, out).then(o => {
    if (!o.ok) return o;
    return isOllama(b).then(yes => { o.kind = yes ? 'ollama' : 'openai'; return o; });
  });
}
function probeModels(b, out) {
  return new Promise(resolve => {
    const { lib, opts } = upstreamOptions(b, '/v1/models', 'GET', { Accept: 'application/json' });
    const t0 = Date.now();
    const r = lib.request(opts, ur => {
      const chunks = []; let n = 0;
      ur.on('data', c => { n += c.length; if (n < 2 * 1024 * 1024) chunks.push(c); });
      ur.on('end', () => {
        out.ms = Date.now() - t0;
        if (ur.statusCode !== 200) { out.error = 'HTTP ' + ur.statusCode; return resolve(out); }
        try {
          const j = JSON.parse(Buffer.concat(chunks).toString('utf8'));
          out.models = (j.data || j.models || []).map(m => String(m.id || m.name || '')).filter(Boolean).slice(0, 500);
          out.ok = true;
        } catch (e) { out.error = 'bad_json'; }
        resolve(out);
      });
      ur.on('error', () => { out.error = 'dropped'; resolve(out); });
    });
    r.setTimeout(PROBE_TIMEOUT, () => { out.error = 'timeout'; r.destroy(); resolve(out); });
    r.on('error', e => { out.error = out.error || e.code || 'unreachable'; resolve(out); });
    r.end();
  });
}

function publicConfig() {
  const backends = {};
  for (const id of Object.keys(cfg.backends)) backends[id] = { label: cfg.backends[id].label, remote: cfg.backends[id].remote };
  return { name: NAME, version: product.version, defaultBackend: cfg.defaultBackend, backends };
}

// ------------------------------------------------------------------ router
// Midad.exe stops this service when no Office application is open and nobody has used it for a while.
// It learns about use from this file's timestamp (touched at most every 20 s; it holds nothing).
const ACTIVITY = path.join(DATA, 'activity');
let lastTouch = 0;
function touch() {
  const now = Date.now();
  if (now - lastTouch < 20000) return;
  lastTouch = now;
  fs.writeFile(ACTIVITY, '', () => {});
}

// A small notebook for the pane, kept in data/store on this PC: the conversation, so it is still there
// after Office is closed, and a short look at what is open in each Office application, so that the pane
// in PowerPoint can use numbers from the workbook open in Excel. The pane decides what goes in (the user
// can switch both off); it never leaves this PC, and uninstalling deletes it.
const STORE = path.join(DATA, 'store');
const STORE_MAX = 2 * 1024 * 1024;
function store(req, res, key) {
  const file = path.join(STORE, key + '.json');
  if (req.method === 'GET') {
    return fs.readFile(file, (e, data) => send(res, 200, e ? 'null' : data, MIME['.json']));
  }
  if (req.method === 'DELETE') {
    return fs.unlink(file, () => send(res, 204, ''));
  }
  if (req.method !== 'PUT') return send(res, 405, 'Method not allowed');
  if (!/^application\/json\b/i.test(req.headers['content-type'] || '')) return refuse(req, res, 415, 'JSON only');
  if (Number(req.headers['content-length'] || 0) > STORE_MAX) return refuse(req, res, 413, 'Too large');
  readBody(req, STORE_MAX).then(buf => {
    try { JSON.parse(buf.toString('utf8')); } catch (e) { return send(res, 400, 'Not JSON'); }
    fs.mkdir(STORE, { recursive: true }, () => fs.writeFile(file, buf, e => send(res, e ? 500 : 204, '')));
  }, () => refuse(req, res, 413, 'Too large'));
}

let clientLogs = 0;
setInterval(() => { clientLogs = 0; }, 60000).unref();

// Whatever goes wrong inside a request, the client gets an answer and the server keeps running.
function handler(req, res) {
  try { return route(req, res); } catch (e) {
    log('ERROR ' + req.method + ' ' + String(req.url).split('?')[0].slice(0, 200) + ' ' + (e && e.stack || e));
    send(res, 500, 'Internal error');
  }
}
function route(req, res) {
  // DNS-rebinding guard: a page on another site that resolves its own name to 127.0.0.1 still sends its own Host.
  const host = String(req.headers.host || '').toLowerCase();
  if (!HOSTS.includes(host)) return send(res, 421, 'Wrong host');
  // Cross-site guard: browsers attach Origin to cross-site requests; ours comes from this server only.
  const origin = req.headers.origin;
  if (origin && origin !== ORIGIN && origin !== ORIGIN.replace('localhost', '127.0.0.1')) return send(res, 403, 'Bad origin');
  if (req.headers['sec-fetch-site'] === 'cross-site') return send(res, 403, 'Cross-site request');

  const url = req.url || '/';
  const pathOnly = url.split('?')[0];

  if (pathOnly === '/api/health') return sendJson(res, 200, { ok: true, name: NAME, version: product.version });
  touch();
  if (pathOnly === '/api/config') return sendJson(res, 200, publicConfig());
  if (pathOnly === '/api/status') {
    return Promise.all(Object.keys(cfg.backends).map(probe)).then(list => {
      sendJson(res, 200, Object.assign(publicConfig(), {
        node: process.version, platform: process.platform + '-' + process.arch, officeJs: cfg.officeJs,
        uptime: Math.round(process.uptime()), status: list
      }));
    });
  }
  if (pathOnly === '/api/client-log' && req.method === 'POST') {
    // The pane reports its own script errors here (old web views have no dev tools). Never document text.
    if (++clientLogs > 30) return send(res, 429, 'Too many');
    return readBody(req, 4096).then(buf => {
      log('PANE ' + buf.toString('utf8').replace(/[\r\n]+/g, ' ').slice(0, 2000));
      send(res, 204, '');
    }, () => refuse(req, res, 413, 'Too large'));
  }
  const st = pathOnly.match(/^\/api\/store\/([a-z0-9-]{1,40})$/);
  if (st) return store(req, res, st[1]);
  const m = url.match(/^\/llm\/([\w-]+)(\/.*)$/);
  if (m) return proxy(req, res, m[1], m[2]);
  if (req.method !== 'GET' && req.method !== 'HEAD') return send(res, 405, 'Method not allowed');
  serveStatic(req, res, pathOnly);
}

// ------------------------------------------------------------------ start
let server;
if (HTTP_ONLY) {
  server = http.createServer(handler);
} else {
  const pfxPath = path.join(DATA, 'cert', 'localhost.pfx');
  if (!fs.existsSync(pfxPath)) {
    log('FATAL certificate missing: ' + pfxPath + ' - run the installer (or use --http for development).');
    process.exit(2);
  }
  try {
    server = https.createServer({ pfx: fs.readFileSync(pfxPath), passphrase: cfg.pfxPassword, minVersion: 'TLSv1.2' }, handler);
  } catch (e) {
    log('FATAL cannot load the certificate: ' + e.message + ' - run the installer again to repair.');
    process.exit(2);
  }
}
server.on('error', e => {
  log('FATAL cannot listen on port ' + PORT + ': ' + e.code + (e.code === 'EADDRINUSE' ? ' (another program, or another copy of ' + NAME + ', is using it)' : ''));
  process.exit(e.code === 'EADDRINUSE' ? 3 : 1);
});
server.listen(PORT, '127.0.0.1', () => {
  log(NAME + ' ' + product.version + ' listening on ' + ORIGIN + ' (node ' + process.version + ', data ' + DATA + ')');
});
for (const sig of ['SIGINT', 'SIGTERM']) process.on(sig, () => { log('stopping (' + sig + ')'); server.close(); process.exit(0); });
