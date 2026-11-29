// Builds the release package:  dist/Midad-<version>-win-<arch>/  and the matching .zip and .sha256.
//   node build/package.js [--arch x64|x86|arm64] [--no-zip]
// Run `node build/fetch-deps.js --arch <arch>` first (it downloads node.exe and office.js into vendor/).
// Works on Windows, Linux and macOS; needs no dependencies.
'use strict';
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const { zip } = require('./archive');
const { normalize } = require('./winfiles');
const ROOT = path.join(__dirname, '..');
const arg = (n, d) => { const i = process.argv.indexOf('--' + n); return i > 0 ? process.argv[i + 1] : d; };

const pkg = JSON.parse(fs.readFileSync(path.join(ROOT, 'package.json'), 'utf8'));
const product = Object.assign(JSON.parse(fs.readFileSync(path.join(ROOT, 'product.json'), 'utf8')), { version: pkg.version });
const deps = JSON.parse(fs.readFileSync(path.join(__dirname, 'deps.json'), 'utf8'));
const arch = arg('arch', 'x64');
const name = product.name + '-' + product.version + '-win-' + arch;
const OUT = path.join(ROOT, 'dist', name);

const entries = [];       // { name: path inside the package, data: Buffer }
function add(rel, data) { entries.push({ name: rel.replace(/\\/g, '/'), data: normalize(Buffer.isBuffer(data) ? data : Buffer.from(data, 'utf8'), rel) }); }
function addFile(rel, src) { add(rel, fs.readFileSync(src)); }
function addDir(rel, src, skip) {
  for (const e of fs.readdirSync(src, { withFileTypes: true }).sort((a, b) => a.name < b.name ? -1 : 1)) {
    const s = path.join(src, e.name), r = rel + '/' + e.name;
    if (skip && skip(r)) continue;
    if (e.isDirectory()) addDir(r, s, skip); else addFile(r, s);
  }
}
function need(p, hint) { if (!fs.existsSync(p)) { console.error('ERROR missing ' + path.relative(ROOT, p) + ' - ' + hint); process.exit(1); } return p; }
const fill = text => text.replace(/\{\{VERSION\}\}/g, product.version).replace(/\{\{REPO\}\}/g, product.repo);
const bom = text => '﻿' + text.replace(/\r?\n/g, '\r\n');      // Notepad on older Windows needs both

const nodeDir = need(path.join(ROOT, 'vendor', 'node-' + arch), 'run: node build/fetch-deps.js --arch ' + arch);
const officeDir = need(path.join(ROOT, 'vendor', 'office-js'), 'run: node build/fetch-deps.js');

// --- the application
addFile('app/server.js', path.join(ROOT, 'src', 'server.js'));
add('app/product.json', JSON.stringify(product, null, 2) + '\n');
addFile('app/manifest.template.xml', path.join(ROOT, 'src', 'manifest.template.xml'));
addDir('app/pane', path.join(ROOT, 'src', 'pane'));
addDir('app/windows', path.join(ROOT, 'src', 'windows'));
// --- the two small Windows programs built by build/native.js
const nativeDir = need(path.join(ROOT, 'dist', 'native'), 'run: node build/native.js');
addFile('app/Midad.exe', need(path.join(nativeDir, 'Midad.exe'), 'run: node build/native.js'));
addFile('app/Midad.Starter.dll', path.join(nativeDir, 'Midad.Starter.dll'));
// --- third-party runtimes, unmodified, with their licences next to them
addFile('app/runtime/node.exe', need(path.join(nodeDir, 'node.exe'), 'fetch-deps'));
addFile('app/runtime/LICENSE', path.join(nodeDir, 'LICENSE'));
addDir('app/lib/office', path.join(officeDir, 'dist'));
addFile('app/lib/office/LICENSE.md', path.join(officeDir, 'LICENSE.md'));
// --- what the user sees first
addFile('Install.cmd', path.join(ROOT, 'src', 'package', 'Install.cmd'));
addFile('Uninstall.cmd', path.join(ROOT, 'src', 'package', 'Uninstall.cmd'));
add('README.txt', bom(fill(fs.readFileSync(path.join(ROOT, 'src', 'package', 'README.txt'), 'utf8'))));
add('LICENSE.txt', bom(fs.readFileSync(path.join(ROOT, 'LICENSE'), 'utf8')));
add('THIRD-PARTY-NOTICES.txt', bom(fs.readFileSync(path.join(ROOT, 'THIRD-PARTY-NOTICES.md'), 'utf8') +
  '\n\nVersions in this package: Node.js ' + deps.node.version + ' (' + arch + '), office.js ' + deps.officeJs.version + '.\n'));

fs.rmSync(OUT, { recursive: true, force: true });
let bytes = 0;
for (const e of entries) {
  const f = path.join(OUT, e.name);
  fs.mkdirSync(path.dirname(f), { recursive: true });
  fs.writeFileSync(f, e.data);
  bytes += e.data.length;
}
console.log(name + ': ' + entries.length + ' files, ' + (bytes / 1048576).toFixed(0) + ' MB  ->  ' + path.relative(ROOT, OUT));

if (!process.argv.includes('--no-zip')) {
  const data = zip(entries.map(e => ({ name: name + '/' + e.name, data: e.data })));
  const file = OUT + '.zip', sum = crypto.createHash('sha256').update(data).digest('hex');
  fs.writeFileSync(file, data);
  fs.writeFileSync(file + '.sha256', sum + '  ' + name + '.zip\n');
  console.log(path.relative(ROOT, file) + ': ' + (data.length / 1048576).toFixed(1) + ' MB, sha256 ' + sum);
}
