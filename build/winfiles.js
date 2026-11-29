// Windows script files must have CRLF line ends, and .ps1 files with non-ASCII text need a UTF-8 BOM
// (Windows PowerShell 5.1 reads a BOM-less file in the system's ANSI code page and garbles Arabic).
// Editors and git on other systems tend to lose both, so this is enforced in one place:
//   node build/winfiles.js          fix the files in src/ in place
//   node build/winfiles.js --check  exit 1 if a file needs fixing (used by the tests)
// build/package.js applies the same function to everything it packs.
'use strict';
const fs = require('fs'), path = require('path');
const BOM = Buffer.from([0xEF, 0xBB, 0xBF]);

function normalize(buf, file) {
  const ext = path.extname(file).toLowerCase();
  if (!['.ps1', '.cmd', '.bat'].includes(ext)) return buf;
  const hadBom = buf.slice(0, 3).equals(BOM);
  let text = (hadBom ? buf.slice(3) : buf).toString('utf8').replace(/\r\n/g, '\n').replace(/\n/g, '\r\n');
  const body = Buffer.from(text, 'utf8');
  // .cmd files stay ASCII and BOM-less: cmd.exe would print the BOM as garbage.
  const needBom = ext === '.ps1' && body.some(b => b > 127);
  if (ext !== '.ps1' && body.some(b => b > 127)) throw new Error(file + ': batch files must be plain ASCII');
  return needBom ? Buffer.concat([BOM, body]) : body;
}

function list(dir) {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap(e => e.isDirectory() ? list(path.join(dir, e.name)) : [path.join(dir, e.name)]);
}

if (require.main === module) {
  const check = process.argv.includes('--check');
  let bad = 0;
  for (const dir of ['src/windows', 'src/package']) {
    for (const file of list(path.join(__dirname, '..', dir))) {
      const before = fs.readFileSync(file), after = normalize(before, file);
      if (before.equals(after)) continue;
      bad++;
      if (check) console.log('needs fixing: ' + path.relative(process.cwd(), file));
      else { fs.writeFileSync(file, after); console.log('fixed: ' + path.relative(process.cwd(), file)); }
    }
  }
  if (check && bad) process.exit(1);
}
module.exports = { normalize };
