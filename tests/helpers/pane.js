// Opens the real task pane in headless Chromium against the real server, a fake Office host and a
// scripted model server. Used by the end-to-end tests and by build/make-assets.js (screenshots).
'use strict';
const { startServer, freePort } = require('./server');
const mockLlm = require('./mock-llm');

let browserPromise = null;
function browser() {
  if (!browserPromise) browserPromise = require('playwright').chromium.launch();
  return browserPromise;
}
async function closeBrowser() { if (browserPromise) { (await browserPromise).close(); browserPromise = null; } }

/* opts.ollama: the scripted model server identifies itself as Ollama.
   opts: { host: 'Word'|'Excel'|'PowerPoint'|'none', lang, old (Office with only the 1.1 APIs), models, noBackend,
           width, height, scale, storage: { key: value } (saved settings), selection, theme } */
async function openPane(opts) {
  opts = opts || {};
  // opts.with: another open pane whose service and model server this one shares (two Office applications on one PC)
  const llm = opts.with ? opts.with.llm : await mockLlm.start({ models: opts.models, ollama: opts.ollama });
  const dead = await freePort();
  const backends = { ollama: { label: 'Ollama', url: opts.noBackend ? 'http://127.0.0.1:' + dead : llm.url }, lmstudio: { label: 'LM Studio', url: 'http://127.0.0.1:' + dead } };
  const srv = opts.with ? opts.with.srv : await startServer({ defaultBackend: 'ollama', backends });
  const b = await browser();
  const ctx = await b.newContext({
    viewport: { width: opts.width || 350, height: opts.height || 720 }, deviceScaleFactor: opts.scale || 1,
    colorScheme: opts.theme === 'dark' ? 'dark' : 'light'
  });
  const page = await ctx.newPage();
  const errors = [];
  page.on('pageerror', e => errors.push('pageerror: ' + e.message));
  page.on('console', m => { if (m.type() === 'error' && !/Failed to load resource/.test(m.text())) errors.push('console: ' + m.text()); });
  const storage = Object.assign({}, opts.storage || {});
  await page.addInitScript(([s, sel]) => {
    for (const k of Object.keys(s)) window.localStorage.setItem('midad_' + k, s[k]);
    window.__selection = sel;
  }, [storage, opts.selection || '']);
  const q = '?host=' + (opts.host || 'Word') + '&lang=' + (opts.lang || 'en-US') + (opts.old ? '&old=1' : '');
  await page.goto(srv.base + '/taskpane.html' + q);
  await page.waitForFunction(() => window.Midad && window.Midad.app && window.Midad.app.state.status !== undefined && document.getElementById('modelText').textContent !== '');
  if (!opts.noBackend) await page.waitForSelector('.dot.ok');
  return {
    page, llm, srv, errors,
    ops: () => page.evaluate(() => window.__ops.slice()),
    clearOps: () => page.evaluate(() => { window.__ops.length = 0; }),
    select: text => page.evaluate(t => { window.__selection = t; }, text),
    ask: async text => { await page.fill('#prompt', text); await page.press('#prompt', 'Enter'); },
    idle: () => page.waitForFunction(() => !window.Midad.app.state.busy),
    lastRequest: () => llm.requests[llm.requests.length - 1],
    async close() { await ctx.close(); if (!opts.with) { srv.stop(); await llm.close(); } }
  };
}
// The fenced block a model writes to run a command.
function tool(name, args) { return '```tool\n' + JSON.stringify({ name, args }) + '\n```'; }

module.exports = { openPane, closeBrowser, tool };
