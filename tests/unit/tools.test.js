'use strict';
const test = require('node:test'), assert = require('node:assert'), fs = require('fs');
const { main, GOLDEN } = require('../tools-mock');
const { pane } = require('../helpers/load');

test('every document command performs exactly the recorded Office operations', async () => {
  const now = await main();
  assert.strictEqual(now, fs.readFileSync(GOLDEN, 'utf8'), 'output differs from tests/golden/tools-mock.txt (run: node tests/tools-mock.js --update after an intended change)');
});

test('read mode exposes only commands that change nothing', () => {
  for (const host of ['Word', 'Excel', 'PowerPoint']) {
    const { M } = pane(host, {});
    const read = M.tools.names('read'), edit = M.tools.names('edit');
    assert.ok(read.length >= 1 && read.length < edit.length, host);
    for (const n of read) assert.strictEqual(M.tools.mutates(n), false, n);
    assert.ok(read.every(n => /^(read_|trace_|find_)/.test(n)), host + ': ' + read);
    assert.ok(M.tools.examples('read').length === 0, 'examples in read mode must not show edits');
    assert.ok(M.tools.examples('edit').every(e => edit.includes(e.name)));
  }
});

test('labels exist in both languages for every command', () => {
  for (const lang of ['en', 'ar']) for (const host of ['Word', 'Excel', 'PowerPoint']) {
    const { M } = pane(host, { lang });
    for (const n of M.tools.names('edit')) {
      const label = M.tools.label(n, { match: 'x', find: 'a', replace: 'b', address: 'A1', slide: 1, title: 't' });
      assert.ok(label && !/^tool\./.test(label), lang + ' ' + n + ' -> ' + label);
    }
  }
});

test('diagnostics report the host and the highest requirement sets', async () => {
  const { M } = pane('Word', { supported: (s, v) => s === 'WordApi' && Number(v) <= 1.3 });
  const d = M.tools.diagnostics();
  assert.strictEqual(d.host, 'Word');
  assert.strictEqual(d.sets.WordApi, '1.3');
  assert.strictEqual(d.sets.ExcelApi, undefined);
  const r = await M.tools.readTest();
  assert.strictEqual(r.ok, true);
});

test('a command that throws inside Office comes back as an error text, never as an exception', async () => {
  const { M } = pane('Word', {});
  globalThis.Word.run = () => Promise.reject(Object.assign(new Error('GeneralException'), { debugInfo: { errorLocation: 'Body.search' } }));
  const r = await M.tools.run('replace_text', { find: 'a', replace: 'b' });
  assert.deepStrictEqual(r, { ok: false, text: 'Error: GeneralException (Body.search)' });
  assert.strictEqual(await M.tools.snapshot(100), null);
});

test('Word edits are recorded as tracked changes, and the user\'s own setting is restored even when the edit fails', async () => {
  const { M, log } = pane('Word', {});
  assert.strictEqual(M.tools.canTrack(), true);
  let r = await M.tools.run('replace_text', { find: 'محمد', replace: 'أحمد' });
  assert.match(r.text, /^Done: replaced 2 occurrence\(s\)\. Recorded as a tracked change/);
  assert.strictEqual(log[0], 'word.document.changeTrackingMode = "TrackAll"');
  assert.strictEqual(log[log.length - 1], 'word.document.changeTrackingMode = "Off"');
  log.length = 0;
  r = await M.tools.run('format_text', {});
  assert.strictEqual(r.ok, false);
  assert.deepStrictEqual(log, ['word.document.changeTrackingMode = "TrackAll"', 'word.document.changeTrackingMode = "Off"']);
  log.length = 0;
  await M.tools.run('read_document', {});
  assert.ok(!log.some(l => /changeTrackingMode/.test(l)), 'reading changes nothing');
  M.tools.trackChanges = false;
  r = await M.tools.run('replace_text', { find: 'محمد', replace: 'أحمد' });
  assert.ok(!/tracked/.test(r.text));
  const old = pane('Word', { supported: (s, v) => !(s === 'WordApi' && Number(v) > 1.3) }).M;
  assert.strictEqual(old.tools.canTrack(), false);
  assert.ok(!old.tools.names('edit').includes('read_comments'), 'comment commands are not offered where Word lacks them');
});

test('Excel: a plain value never silently replaces a formula; formula references are found', async () => {
  const { M, log } = pane('Excel', {});
  let r = await M.tools.run('write_range', { address: 'A1', values: [['a', 1, 2], ['b', 3, 4]] });
  assert.strictEqual(r.ok, false);
  assert.match(r.text, /Cell C2 holds the formula =B2\*4/);
  assert.ok(!log.some(l => /\.values = /.test(l)), 'nothing was written');
  r = await M.tools.run('write_range', { address: 'A1', values: [['a', 1, 2], ['b', 3, '=B2*5']] });
  assert.strictEqual(r.ok, true, 'a formula may replace a formula');
  r = await M.tools.run('trace_cells', { address: 'C2' });
  assert.match(r.text, /C2 = 10   formula: =B2\*4\n    uses B2/);
  assert.match(r.text, /C3 = 4   formula: =SUM\(B2:B3\)\n    uses B2:B3   \(a range/);
});
