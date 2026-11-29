// Starts the real add-in server (src/server.js) for a test: plain HTTP, a temporary data folder,
// and the fake office.js. Returns { base, port, data, logFile, stop() }.
'use strict';
const { spawn } = require('child_process');
const fs = require('fs'), os = require('os'), path = require('path'), net = require('net'), http = require('http');
const ROOT = path.join(__dirname, '..', '..');

function freePort() {
  return new Promise(resolve => { const s = net.createServer(); s.listen(0, '127.0.0.1', () => { const p = s.address().port; s.close(() => resolve(p)); }); });
}
function get(url, headers) {
  return new Promise((resolve, reject) => {
    http.get(url, { headers: headers || {} }, res => {
      const c = []; res.on('data', d => c.push(d)); res.on('end', () => resolve({ status: res.statusCode, headers: res.headers, body: Buffer.concat(c).toString('utf8') }));
    }).on('error', reject);
  });
}
async function startServer(config, extraArgs) {
  const port = await freePort();
  const data = fs.mkdtempSync(path.join(os.tmpdir(), 'midad-test-'));
  fs.writeFileSync(path.join(data, 'config.json'), JSON.stringify(Object.assign({ port }, config || {})));
  const child = spawn(process.execPath, [path.join(ROOT, 'src', 'server.js'), '--http', '--quiet', '--data', data,
    '--office-lib', path.join(ROOT, 'tests', 'fake-office')].concat(extraArgs || []), { stdio: ['ignore', 'pipe', 'pipe'] });
  let err = '';
  child.stderr.on('data', d => { err += d; });
  const base = 'http://localhost:' + port;
  for (let i = 0; i < 100; i++) {
    try { const r = await get(base + '/api/health'); if (r.status === 200) break; } catch (e) {}
    if (child.exitCode !== null) throw new Error('server exited: ' + err);
    await new Promise(ok => setTimeout(ok, 50));
  }
  return {
    base, port, data, logFile: path.join(data, 'logs', 'server.log'),
    stop() { child.kill(); try { fs.rmSync(data, { recursive: true, force: true }); } catch (e) {} }
  };
}
module.exports = { startServer, freePort, get, ROOT };
