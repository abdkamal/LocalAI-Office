// Downloads the two third-party runtimes Midad ships with - the Node.js executable for Windows and
// Microsoft's Office JavaScript library - into vendor/, verifying each against the checksum pinned in
// build/deps.json. They are not stored in git (about 170 MB unpacked).
//   node build/fetch-deps.js [--arch x64|x86|arm64] [--force]
// Behind a proxy: set HTTPS_PROXY and NODE_USE_ENV_PROXY=1.
'use strict';
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const { unzip, untar } = require('./archive');
const ROOT = path.join(__dirname, '..'), VENDOR = path.join(ROOT, 'vendor');
const deps = JSON.parse(fs.readFileSync(path.join(__dirname, 'deps.json'), 'utf8'));
const arg = (n, d) => { const i = process.argv.indexOf('--' + n); return i > 0 ? process.argv[i + 1] : d; };
const force = process.argv.includes('--force');

async function download(url) {
  for (let attempt = 1; ; attempt++) {
    try {
      const r = await fetch(url);
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return Buffer.from(await r.arrayBuffer());
    } catch (e) {
      if (attempt >= 4) throw new Error('cannot download ' + url + ': ' + (e.cause && e.cause.code || e.message));
      await new Promise(ok => setTimeout(ok, 2000 * attempt));
    }
  }
}
function write(file, data) { fs.mkdirSync(path.dirname(file), { recursive: true }); fs.writeFileSync(file, data); }

async function node(arch) {
  const d = deps.node, dir = path.join(VENDOR, 'node-' + arch), stamp = path.join(dir, 'VERSION');
  if (!d.sha256[arch]) throw new Error('no pinned checksum for Node.js on ' + arch);
  if (!force && fs.existsSync(stamp) && fs.readFileSync(stamp, 'utf8') === d.version && fs.existsSync(path.join(dir, 'node.exe'))) return console.log('node ' + d.version + ' ' + arch + ': already there');
  const url = d.url.replace(/\{version\}/g, d.version).replace('{arch}', arch);
  console.log('downloading ' + url);
  const zip = await download(url);
  const sum = crypto.createHash('sha256').update(zip).digest('hex');
  if (sum !== d.sha256[arch]) throw new Error('checksum mismatch for ' + url + '\n  expected ' + d.sha256[arch] + '\n  got      ' + sum);
  const files = unzip(zip, n => /^[^/]+\/(node\.exe|LICENSE)$/.test(n));
  const pick = name => { const k = Object.keys(files).find(n => n.endsWith('/' + name)); if (!k) throw new Error(name + ' not found in the Node.js zip'); return files[k]; };
  write(path.join(dir, 'node.exe'), pick('node.exe'));
  write(path.join(dir, 'LICENSE'), pick('LICENSE'));
  write(stamp, d.version);
  console.log('node ' + d.version + ' ' + arch + ': ok (' + (pick('node.exe').length / 1048576).toFixed(0) + ' MB)');
}

async function officeJs() {
  const d = deps.officeJs, dir = path.join(VENDOR, 'office-js'), stamp = path.join(dir, 'VERSION');
  if (!force && fs.existsSync(stamp) && fs.readFileSync(stamp, 'utf8') === d.version && fs.existsSync(path.join(dir, 'dist', 'office.js'))) return console.log('office.js ' + d.version + ': already there');
  const url = d.url.replace(/\{version\}/g, d.version);
  console.log('downloading ' + url);
  const tgz = await download(url);
  const sum = 'sha512-' + crypto.createHash('sha512').update(tgz).digest('base64');
  if (sum !== d.integrity) throw new Error('checksum mismatch for ' + url + '\n  expected ' + d.integrity + '\n  got      ' + sum);
  // The library is shipped exactly as Microsoft published it: no file is changed or left out.
  const files = untar(tgz, n => /^package\/(dist\/|LICENSE)/.test(n));
  fs.rmSync(dir, { recursive: true, force: true });
  let n = 0, bytes = 0;
  for (const name of Object.keys(files)) { write(path.join(dir, name.replace(/^package\//, '')), files[name]); n++; bytes += files[name].length; }
  if (!fs.existsSync(path.join(dir, 'dist', 'office.js')) || !fs.existsSync(path.join(dir, 'LICENSE.md'))) throw new Error('unexpected layout of the office-js package');
  write(stamp, d.version);
  console.log('office.js ' + d.version + ': ok (' + n + ' files, ' + (bytes / 1048576).toFixed(0) + ' MB)');
}

(async () => {
  const arch = arg('arch', 'x64');
  for (const a of arch.split(',')) await node(a);
  await officeJs();
})().catch(e => { console.error('ERROR ' + e.message); process.exit(1); });
