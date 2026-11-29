// Loads the pane's browser scripts into Node (they attach to window.Midad) for unit tests.
'use strict';
const fs = require('fs'), path = require('path'), vm = require('vm');
const PANE = path.join(__dirname, '..', '..', 'src', 'pane', 'js');

function load(names) {
  globalThis.window = globalThis;
  for (const n of names) vm.runInThisContext(fs.readFileSync(path.join(PANE, n + '.js'), 'utf8'), { filename: n + '.js' });
  return globalThis.Midad;
}
// A fresh pane environment inside a fake Office host. Returns { M, log }.
function pane(host, opts) {
  delete globalThis.Midad;
  const fake = require('../fake-office/office.js').install(host, opts);
  const M = load(['compat', 'i18n', 'protocol', 'markdown', 'tools']);
  M.initLang((opts && opts.lang) || 'en', 'en');
  return { M, log: fake.log };
}
module.exports = { load, pane, PANE };
