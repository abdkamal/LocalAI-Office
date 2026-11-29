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
    assert.ok(read.every(n => /^read_/.test(n)), host + ': ' + read);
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
