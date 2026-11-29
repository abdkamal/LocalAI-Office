'use strict';
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), path = require('path');
const { pane, PANE } = require('../helpers/load');
const M = pane('Word', {}).M;

test('every text exists in every language, with the same placeholders', () => {
  for (const key of Object.keys(M.strings)) {
    const e = M.strings[key];
    for (const lang of M.languages) {
      assert.ok(typeof e[lang] === 'string' && e[lang].length, key + ' is missing "' + lang + '"');
      assert.deepStrictEqual((e[lang].match(/\{\d\}/g) || []).sort(), (e.en.match(/\{\d\}/g) || []).sort(), key + ' placeholders differ in ' + lang);
    }
  }
});

test('every key used in the pane exists', () => {
  const used = new Set();
  const html = fs.readFileSync(path.join(PANE, '..', 'taskpane.html'), 'utf8');
  for (const m of html.matchAll(/data-i18n(?:-title|-ph)?="([^"]+)"/g)) used.add(m[1]);
  for (const f of ['app.js', 'tools.js']) {
    const src = fs.readFileSync(path.join(PANE, f), 'utf8');
    for (const m of src.matchAll(/\bt\(\s*'([\w.]+)'/g)) used.add(m[1]);
    for (const m of src.matchAll(/'((?:ex|chip|welcome|err|diag|set|chat|act|ask|bar|tool)\.[\w]+)'/g)) used.add(m[1]);
  }
  const missing = [...used].filter(k => !k.endsWith('.') && !M.strings[k]);
  assert.deepStrictEqual(missing, []);
  const unused = Object.keys(M.strings).filter(k => !used.has(k) && !/^(lang\.|chip\.|brand$)/.test(k));
  assert.deepStrictEqual(unused, [], 'texts nobody uses');
});

test('language choice and direction', () => {
  assert.strictEqual(M.initLang('auto', 'ar-SA'), 'ar'); assert.strictEqual(M.dir(), 'rtl');
  assert.strictEqual(M.initLang('auto', 'fr-FR'), 'en'); assert.strictEqual(M.dir(), 'ltr');
  assert.strictEqual(M.initLang('ar', 'en-US'), 'ar');
  assert.strictEqual(M.t('tool.replace', 'a', 'b'), 'استبدال «a» بـ «b»');
  assert.strictEqual(M.tOr('lang.Klingon', 'Klingon'), 'Klingon');
  assert.strictEqual(M.dirOf('  123 مرحبا world'), 'rtl');
  assert.strictEqual(M.dirOf('Hello مرحبا'), 'ltr');
  M.initLang('en', 'en');
});
