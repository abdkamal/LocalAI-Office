// Compiles the two small Windows programs in src/native/ (C#, .NET Framework 4.5+):
//   Midad.exe          starts the local service without a window and stops it when idle
//   Midad.Starter.dll  Office add-in that asks for the service when Word, Excel or PowerPoint opens
// into dist/native/. Uses the C# compiler that is already on the machine:
//   Windows       csc.exe of the .NET Framework (present on every Windows 10 / 11)
//   Linux, macOS  mcs from Mono (apt-get install mono-mcs  /  brew install mono)
'use strict';
const fs = require('fs'), path = require('path'), { execFileSync } = require('child_process');
const ROOT = path.join(__dirname, '..'), SRC = path.join(ROOT, 'src', 'native'), OUT = path.join(ROOT, 'dist', 'native');
const icon = path.join(ROOT, 'src', 'pane', 'assets', 'midad.ico');

function compiler() {
  if (process.platform === 'win32') {
    for (const dir of ['Framework64', 'Framework']) {
      const csc = path.join(process.env.WINDIR || 'C:\\Windows', 'Microsoft.NET', dir, 'v4.0.30319', 'csc.exe');
      if (fs.existsSync(csc)) return { cmd: csc, pre: ['/nologo'] };
    }
    throw new Error('csc.exe of the .NET Framework 4 was not found');
  }
  return { cmd: 'mcs', pre: [] };
}

fs.mkdirSync(OUT, { recursive: true });
const { cmd, pre } = compiler();
const run = args => execFileSync(cmd, pre.concat(args), { stdio: 'inherit' });
run(['-target:winexe', '-optimize+', '-platform:anycpu', '-win32icon:' + icon, '-out:' + path.join(OUT, 'Midad.exe'), path.join(SRC, 'Midad.cs')]);
run(['-target:library', '-optimize+', '-platform:anycpu', '-out:' + path.join(OUT, 'Midad.Starter.dll'), path.join(SRC, 'Starter.cs')]);
for (const f of ['Midad.exe', 'Midad.Starter.dll']) console.log(f + ': ' + fs.statSync(path.join(OUT, f)).size + ' bytes');
