// Model evaluation: runs real requests through the real pane, the real local server and a real model
// server (Ollama / LM Studio / ...) on this machine, against a fake Office host that records what the
// model's commands would have changed. This is how to answer "does model X work with Midad?".
//
//   node tests/eval/run.js --model qwen3:4b [--backend http://127.0.0.1:11434] [--only wd-] [--ids a,b] [--think] [--timeout 300] [--json out.json]
//
// Needs Playwright (a dev tool, not part of the add-in): npm i --no-save playwright && npx playwright install chromium
'use strict';
const fs = require('fs'), path = require('path');
const { startServer } = require('../helpers/server');

function arg(name, dflt) { const i = process.argv.indexOf('--' + name); return i > 0 ? (process.argv[i + 1] || true) : dflt; }

(async () => {
  const model = arg('model'), backendUrl = arg('backend', 'http://127.0.0.1:11434'), only = arg('only', '');
  if (!model) { console.error('usage: node tests/eval/run.js --model <name> [--backend url] [--only id-prefix] [--think] [--json file]'); process.exit(2); }
  const scenarios = JSON.parse(fs.readFileSync(path.join(__dirname, 'scenarios.json'), 'utf8')).filter(s => s.id.startsWith(only))
    .filter(s => !arg('ids') || String(arg('ids')).split(',').includes(s.id));
  const srv = await startServer({ defaultBackend: 'eval', backends: { eval: { label: 'Model server', url: backendUrl } } });
  const browser = await require('playwright').chromium.launch();
  const results = [];
  for (const sc of scenarios) {
    const ctx = await browser.newContext({ viewport: { width: 350, height: 720 } });
    const page = await ctx.newPage();
    await page.addInitScript(([m, think, sel]) => {
      localStorage.setItem('midad_model_eval', m); localStorage.setItem('midad_askEdit', '0');
      localStorage.setItem('midad_think', think ? '1' : '0'); localStorage.setItem('midad_temp', '0.2');
      // every scenario starts from nothing: no remembered conversation, nothing shared between applications
      localStorage.setItem('midad_remember', '0'); localStorage.setItem('midad_share', '0');
      window.__selection = sel;
    }, [model, !!arg('think', false), sc.selection || '']);
    await page.goto(srv.base + '/taskpane.html?host=' + sc.host);
    const r = { id: sc.id, host: sc.host, prompt: sc.prompt, pass: false, why: [] };
    try {
      await page.waitForSelector('.dot.ok', { timeout: 15000 });
      const t0 = Date.now();
      await page.fill('#prompt', sc.prompt);
      await page.press('#prompt', 'Enter');
      await page.waitForFunction(() => !window.Midad.app.state.busy, null, { timeout: Number(arg('timeout', 300)) * 1000 });
      r.seconds = +((Date.now() - t0) / 1000).toFixed(1);
      r.ops = await page.evaluate(() => window.__ops.slice());
      r.log = await page.$$eval('#log .msg', list => list.map(n => '[' + n.className.replace('msg ', '') + '] ' + n.textContent.replace(/\s+/g, ' ').slice(0, 300)));
      r.steps = await page.evaluate(() => window.Midad.app.state.history.filter(m => m.role === 'assistant').length);
      const answer = r.log.filter(l => l.startsWith('[ai]')).join(' ');
      const edits = r.ops.filter(o => / = |insert|delete\(|\.add\(|addTextBox|setSelectedData|clear\(\)|autofit/i.test(o) && !/\.load\(/.test(o));
      const e = sc.expect || {};
      for (const re of e.ops || []) if (!r.ops.some(o => new RegExp(re).test(o))) r.why.push('missing op /' + re + '/');
      for (const re of e.notOps || []) if (r.ops.some(o => new RegExp(re).test(o))) r.why.push('unwanted op /' + re + '/');
      if (e.answer && !new RegExp(e.answer, 'i').test(answer)) r.why.push('answer does not match /' + e.answer + '/');
      if (e.noEdits && edits.length) r.why.push('edited the document on a question: ' + edits[0]);
      if (r.log.some(l => l.startsWith('[err]'))) r.why.push('error shown');
      r.pass = !r.why.length;
    } catch (err) { r.why.push(String(err.message).split('\n')[0]); }
    results.push(r);
    console.log((r.pass ? 'PASS ' : 'FAIL ') + sc.id.padEnd(26) + String(r.seconds || '?').padStart(6) + ' s  ' + (r.why.join('; ') || ''));
    if (!r.pass || arg('verbose', false)) { (r.log || []).forEach(l => console.log('       ' + l)); (r.ops || []).slice(0, 12).forEach(o => console.log('       op: ' + o.slice(0, 160))); }
    await ctx.close();
  }
  await browser.close(); srv.stop();
  const passed = results.filter(r => r.pass).length;
  console.log('\n' + model + ': ' + passed + '/' + results.length + ' scenarios passed');
  if (arg('json')) fs.writeFileSync(arg('json'), JSON.stringify({ model, passed, total: results.length, results }, null, 2));
  process.exit(0);
})().catch(e => { console.error(e); process.exit(1); });
