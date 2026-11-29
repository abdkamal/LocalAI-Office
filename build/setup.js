// Builds the single-file installer  dist/Midad-Setup-<version>.exe  from the package folder made by
// build/package.js, using NSIS (https://nsis.sourceforge.io):
//   Linux:   apt-get install nsis      macOS: brew install makensis      Windows: choco install nsis
//   node build/setup.js [--arch x64]
'use strict';
const fs = require('fs'), path = require('path'), crypto = require('crypto'), { execFileSync } = require('child_process');
const ROOT = path.join(__dirname, '..');
const arg = (n, d) => { const i = process.argv.indexOf('--' + n); return i > 0 ? process.argv[i + 1] : d; };
const pkg = JSON.parse(fs.readFileSync(path.join(ROOT, 'package.json'), 'utf8'));
const product = JSON.parse(fs.readFileSync(path.join(ROOT, 'product.json'), 'utf8'));
const arch = arg('arch', 'x64');
const src = path.join(ROOT, 'dist', product.name + '-' + pkg.version + '-win-' + arch);
if (!fs.existsSync(path.join(src, 'app', 'Midad.exe'))) { console.error('ERROR ' + path.relative(ROOT, src) + ' is missing - run: node build/package.js --arch ' + arch); process.exit(1); }
const out = path.join(ROOT, 'dist', product.name + '-Setup-' + pkg.version + (arch === 'x64' ? '' : '-' + arch) + '.exe');
const version = pkg.version.replace(/[^0-9.].*$/, '');
const D = process.platform === 'win32' ? '/D' : '-D';
execFileSync('makensis', [process.platform === 'win32' ? '/INPUTCHARSET' : '-INPUTCHARSET', 'UTF8', process.platform === 'win32' ? '/V2' : '-V2',
  D + 'VERSION=' + version, D + 'SRC=' + src, D + 'OUTFILE=' + out, D + 'ICON=' + path.join(ROOT, 'src', 'pane', 'assets', 'midad.ico'),
  path.join(__dirname, 'setup.nsi')], { stdio: 'inherit' });
const data = fs.readFileSync(out), sum = crypto.createHash('sha256').update(data).digest('hex');
fs.writeFileSync(out + '.sha256', sum + '  ' + path.basename(out) + '\n');
console.log(path.relative(ROOT, out) + ': ' + (data.length / 1048576).toFixed(1) + ' MB, sha256 ' + sum);
