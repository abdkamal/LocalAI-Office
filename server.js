// Local AI add-in server: serves the task pane over HTTPS (localhost only)
// and proxies /llm/<backend>/... to Ollama / LM Studio (avoids CORS).
// Zero dependencies - only Node built-ins.
const https = require('https');
const http = require('http');
const fs = require('fs');
const path = require('path');

const ROOT = __dirname;
const cfg = JSON.parse(fs.readFileSync(path.join(ROOT, 'config.json'), 'utf8'));
const PORT = Number(process.env.PORT || cfg.port || 3443);
const MIME = {
  '.html': 'text/html; charset=utf-8', '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8', '.png': 'image/png', '.json': 'application/json',
  '.xml': 'application/xml', '.svg': 'image/svg+xml', '.woff': 'font/woff', '.woff2': 'font/woff2'
};
// Only these upstream paths are proxied.
const ALLOWED = [/^\/v1\/(models|chat\/completions)$/, /^\/api\/(tags|version)$/];

// The server runs hidden, so everything worth knowing goes to server.log.
const LOG = path.join(ROOT, 'server.log');
try { if (fs.statSync(LOG).size > 1024 * 1024) fs.unlinkSync(LOG); } catch (e) {}
function log(msg) {
  try { fs.appendFileSync(LOG, new Date().toISOString() + ' ' + msg + '\n'); } catch (e) {}
  console.log(msg);
}
// One broken request must never take the whole server down.
process.on('uncaughtException', e => log('ERROR ' + (e && e.stack || e)));

function send(res, code, body, type) {
  if (res.headersSent) return res.destroy(); // already streaming: nothing left to say
  res.writeHead(code, { 'Content-Type': type || 'text/plain; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(body);
}

function serveStatic(req, res, urlPath) {
  let base = path.join(ROOT, 'public');
  let rel = urlPath;
  if (urlPath.startsWith('/lib/office/')) { base = path.join(ROOT, 'lib', 'office'); rel = urlPath.slice('/lib/office'.length); }
  if (rel === '/') rel = '/taskpane.html';
  const file = path.normalize(path.join(base, decodeURIComponent(rel)));
  if (!file.startsWith(base + path.sep)) return send(res, 403, 'Forbidden');
  fs.readFile(file, (err, data) => {
    if (err) return send(res, 404, 'Not found');
    send(res, 200, data, MIME[path.extname(file).toLowerCase()] || 'application/octet-stream');
  });
}

function proxy(req, res, backendName, upstreamPath) {
  const b = cfg.backends[backendName];
  if (!b) return send(res, 404, 'Unknown backend');
  const qIdx = upstreamPath.indexOf('?');
  const pathOnly = qIdx >= 0 ? upstreamPath.slice(0, qIdx) : upstreamPath;
  if (!ALLOWED.some(r => r.test(pathOnly))) return send(res, 403, 'Path not allowed');
  const u = new URL(b.url);
  const lib = u.protocol === 'https:' ? https : http;
  const headers = { 'Content-Type': req.headers['content-type'] || 'application/json' };
  const up = lib.request({
    hostname: u.hostname, port: u.port || (u.protocol === 'https:' ? 443 : 80),
    path: upstreamPath, method: req.method, headers
  }, ur => {
    res.writeHead(ur.statusCode, {
      'Content-Type': ur.headers['content-type'] || 'application/json',
      'Cache-Control': 'no-store', 'X-Accel-Buffering': 'no'
    });
    ur.on('error', () => res.destroy()); // upstream dropped mid-stream (or the user pressed stop)
    ur.pipe(res);
  });
  up.on('error', e => send(res, 502, JSON.stringify({ error: { message: 'تعذر الاتصال بـ ' + b.label + ' (' + e.code + ')' } }), 'application/json'));
  res.on('close', () => up.destroy()); // client aborted -> stop generation upstream
  req.pipe(up);
}

function handler(req, res) {
  // reject cross-site pages talking to the proxy
  const origin = req.headers.origin;
  if (origin && origin !== 'https://localhost:' + PORT) return send(res, 403, 'Bad origin');
  const url = req.url || '/';
  if (url === '/config') {
    return send(res, 200, JSON.stringify({
      defaultBackend: cfg.defaultBackend,
      backends: Object.fromEntries(Object.entries(cfg.backends).map(([k, v]) => [k, v.label]))
    }), 'application/json');
  }
  const m = url.match(/^\/llm\/([\w-]+)(\/.*)$/);
  if (m) return proxy(req, res, m[1], m[2]);
  if (req.method !== 'GET' && req.method !== 'HEAD') return send(res, 405, 'Method not allowed');
  serveStatic(req, res, url.split('?')[0]);
}

const pfxPath = path.join(ROOT, 'cert', 'localhost.pfx');
if (!fs.existsSync(pfxPath)) {
  log('Certificate missing - run install.bat first. / الشهادة غير موجودة. شغّل install.bat أولاً.');
  process.exit(1);
}
const server = https.createServer({ pfx: fs.readFileSync(pfxPath), passphrase: cfg.pfxPassword }, handler);
server.on('error', e => { log('FATAL cannot listen on port ' + PORT + ': ' + e.code); process.exit(1); });
server.listen(PORT, '127.0.0.1', () => log('Local AI add-in server running: https://localhost:' + PORT));
