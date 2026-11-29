// Renders the brand assets from src/pane/assets/logo.svg with headless Chromium:
//   src/pane/assets/icon-{16,32,64,80,128}.png, midad.ico   (ribbon button, Apps & features, shortcuts)
//   docs/assets/logo.svg, logo-512.png, social-preview.png     (README, landing page, link previews)
//   docs/assets/screens/*.png                                   (real screenshots of the pane; --screens)
// The outputs are committed, so building a release does not need a browser.
//   node build/make-assets.js [--screens]
// Needs Playwright (a dev tool): npm i --no-save playwright && npx playwright install chromium
'use strict';
const fs = require('fs'), path = require('path');
const ROOT = path.join(__dirname, '..');
const ASSETS = path.join(ROOT, 'src', 'pane', 'assets'), DOCS = path.join(ROOT, 'docs', 'assets');
const svg = fs.readFileSync(path.join(ASSETS, 'logo.svg'), 'utf8');
const product = JSON.parse(fs.readFileSync(path.join(ROOT, 'product.json'), 'utf8'));

// .ico that simply wraps PNG images (supported since Windows Vista)
function ico(pngs) {
  const head = Buffer.alloc(6 + 16 * pngs.length);
  head.writeUInt16LE(1, 2); head.writeUInt16LE(pngs.length, 4);
  let offset = head.length;
  pngs.forEach((p, i) => {
    const o = 6 + 16 * i;
    head[o] = p.size >= 256 ? 0 : p.size; head[o + 1] = p.size >= 256 ? 0 : p.size;
    head.writeUInt16LE(1, o + 4); head.writeUInt16LE(32, o + 6);
    head.writeUInt32LE(p.data.length, o + 8); head.writeUInt32LE(offset, o + 12);
    offset += p.data.length;
  });
  return Buffer.concat([head].concat(pngs.map(p => p.data)));
}

(async () => {
  const { chromium } = require('playwright');
  const browser = await chromium.launch();
  const page = await browser.newPage();
  async function png(size) {
    await page.setViewportSize({ width: size, height: size });
    await page.setContent('<style>html,body{margin:0;background:transparent}svg{display:block;width:' + size + 'px;height:' + size + 'px}</style>' + svg);
    return page.screenshot({ omitBackground: true, clip: { x: 0, y: 0, width: size, height: size } });
  }
  for (const s of [16, 32, 64, 80, 128]) fs.writeFileSync(path.join(ASSETS, 'icon-' + s + '.png'), await png(s));
  const icoSizes = [];
  for (const s of [16, 24, 32, 48, 64, 256]) icoSizes.push({ size: s, data: await png(s) });
  fs.writeFileSync(path.join(ASSETS, 'midad.ico'), ico(icoSizes));

  fs.mkdirSync(path.join(DOCS, 'screens'), { recursive: true });
  fs.writeFileSync(path.join(DOCS, 'logo.svg'), svg);
  fs.writeFileSync(path.join(DOCS, 'logo-512.png'), await png(512));
  fs.writeFileSync(path.join(DOCS, 'favicon.png'), await png(64));

  // Link preview card (GitHub social preview, Open Graph): 1280 x 640
  await page.setViewportSize({ width: 1280, height: 640 });
  await page.setContent(`<style>
    html,body{margin:0}
    body{width:1280px;height:640px;display:flex;align-items:center;background:linear-gradient(135deg,#141A44 0%,#26318F 70%,#3442B5 100%);color:#fff;font-family:Inter,"Segoe UI",Arial,sans-serif}
    .in{padding:0 96px}
    .row{display:flex;align-items:center;gap:28px}
    svg{width:132px;height:132px;border-radius:30px;box-shadow:0 12px 40px rgba(0,0,0,.35)}
    h1{margin:0;font-size:104px;letter-spacing:-2px;font-weight:700}
    p{margin:36px 0 0;font-size:44px;line-height:1.25;font-weight:500;max-width:1000px}
    small{display:block;margin-top:30px;font-size:27px;color:#F3CE7A;font-weight:500}
  </style><div class="in"><div class="row">${svg}<h1>${product.name}</h1></div>
  <p>Private AI inside Word, Excel and PowerPoint.</p>
  <small>Runs entirely on your PC · Ollama · LM Studio · llama.cpp · free and open source</small></div>`);
  fs.writeFileSync(path.join(DOCS, 'social-preview.png'), await page.screenshot());
  await browser.close();

  if (process.argv.includes('--screens')) await require('./screens').run(path.join(DOCS, 'screens'));
  console.log('assets written');
})().catch(e => { console.error(e); process.exit(1); });
