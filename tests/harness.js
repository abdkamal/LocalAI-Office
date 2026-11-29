// Test harness (not part of the add-in). Loads the real tools.js / taskpane.js against a fake Office + fake DOM.
//   node harness.js mock                      -> run every tool of every host against a recording mock
//   node --use-system-ca harness.js e2e <scenarios.json> -> real pane loop + real model through the real proxy
'use strict';
const fs = require('fs'), path = require('path');
const PUB = path.join(__dirname, '..', 'public');
const BASE = process.env.LAI_BASE || 'https://localhost:3443';   // the add-in's own server (proxy to Ollama / LM Studio)
const SKIP = /\.(load|sync)$/;

function recorder(log, data) {
  const cache = {};
  function node(p) {
    if (cache[p]) return cache[p];
    const f = function () {};
    return cache[p] = new Proxy(f, {
      get(_, k) {
        if (typeof k === 'symbol' || k === 'then' || k === 'toJSON') return undefined;
        if (k in data) return typeof data[k] === 'function' ? data[k](p) : data[k];
        if (k === 'items') return cache[p + '.items#'] || (cache[p + '.items#'] = [node(p + '[0]'), node(p + '[1]')]);
        return node(p + '.' + k);
      },
      set(_, k, v) { log.push(p + '.' + String(k) + ' = ' + JSON.stringify(v)); return true; },
      apply(_, t, args) {
        const a = args.map(x => (typeof x === 'function' ? '<obj>' : JSON.stringify(x))).join(', ');
        if (!SKIP.test(p)) log.push(p + '(' + a + ')');
        return node(p + '(' + a.slice(0, 40) + ')');
      }
    });
  }
  return node;
}

function installOffice(host, log, opts) {
  opts = opts || {};
  const data = Object.assign({
    text: 'تقرير المبيعات السنوي. قام محمد بزيارة الفرع الرئيسي في الرياض. بلغت المبيعات 120 ألف ريال في الربع الأول و150 ألف ريال في الربع الثاني.',
    values: [['المنتج', 'السعر', 'الكمية'], ['قلم', 2.5, 10], ['دفتر', 7, 4]],
    address: 'Sheet1!A1:C3', rowCount: 3, columnCount: 3, rowIndex: 0, columnIndex: 0, name: 'Table1'
  }, opts.data || {});
  const node = recorder(log, data);
  const run = prefix => async fn => fn(node(prefix));
  globalThis.window = globalThis;
  globalThis.Word = { run: run('word') };
  globalThis.Excel = { run: run('excel') };
  globalThis.PowerPoint = { run: run('ppt') };
  globalThis.Office = {
    HostType: { Word: 'Word', Excel: 'Excel', PowerPoint: 'PowerPoint' },
    CoercionType: { Text: 'text' }, AsyncResultStatus: { Succeeded: 'succeeded' },
    onReady(fn) { setTimeout(fn, 0); },
    context: {
      host: host,
      requirements: { isSetSupported: (s, v) => (opts.supported ? opts.supported(s, v) : true) },
      document: {
        getSelectedDataAsync(t, cb) { cb({ status: 'succeeded', value: opts.selection || '' }); },
        setSelectedDataAsync(text, o, cb) { log.push('common.setSelectedData(' + JSON.stringify(text) + ')'); cb({ status: 'succeeded' }); }
      }
    }
  };
}
function loadScript(name) { (0, eval)(fs.readFileSync(path.join(PUB, name), 'utf8')); }

async function mock() {
  const cases = {
    Word: [
      ['read_document', {}], ['read_document', { scope: 'selection' }],
      ['format_text', { color: 'red' }], ['format_text', { scope: 'document', color: '#ff0000', bold: 'true', size: '14', align: 'center', style: 'heading1' }],
      ['format_text', { scope: 'match', match: 'محمد', highlight: 'أصفر', underline: true }], ['format_text', { scope: 'selection', color: 'الأزرق', highlight: 'none' }],
      ['format_text', {}], ['format_text', { color: 'chartreuse-ish' }],
      ['replace_text', { find: 'محمد', replace: 'أحمد' }], ['replace_text', { find: 'x', replace: '' }],
      ['insert_text', { text: 'سطر أول\nسطر ثان' }], ['insert_text', { text: 'عنوان', location: 'document_start', style: 'title' }], ['insert_text', { text: 'a', location: 'replace_selection' }],
      ['insert_table', { rows: [['الاسم', 'العمر'], ['علي', 30], ['سارة']] }], ['insert_table', { rows: '[["a","b"]]', location: 'after_selection', header: false }], ['insert_table', { rows: [] }],
      ['nope', {}]
    ],
    Excel: [
      ['read_range', {}], ['read_range', { address: 'Sheet2!B2:C5' }],
      ['write_range', { address: 'A1', values: [['Item', 'Price'], ['Pen', 2.5], ['Total', '=SUM(B2:B2)']] }], ['write_range', { address: 'D1', values: ['a', 'b'] }],
      ['format_range', { address: 'A1:C1', fill: 'yellow', bold: true, align: 'center', number_format: '0.00', autofit: true }], ['format_range', { fill: 'none', color: 'red' }], ['format_range', {}],
      ['create_table', { address: 'used' }], ['add_chart', { address: 'A1:B3', type: 'pie', title: 'المبيعات' }], ['add_chart', { type: 'radar' }]
    ],
    PowerPoint: [
      ['read_selection', {}], ['insert_text', { text: 'مرحبا' }], ['read_presentation', {}], ['read_presentation', { slide: 2 }], ['read_presentation', { slide: 9 }],
      ['format_text', { color: 'red', bold: true }], ['format_text', { slide: 1, size: 28 }], ['replace_text', { find: 'محمد', replace: 'أحمد' }],
      ['add_slide', { title: 'الخلاصة', body: 'نقطة 1\nنقطة 2' }], ['add_text_box', { text: 'ملاحظة' }], ['add_text_box', { text: 'ملاحظة', slide: 1 }]
    ]
  };
  for (const host of Object.keys(cases)) {
    const log = [];
    installOffice(host, log, { selection: 'نص محدد' });
    loadScript('tools.js');
    const T = globalThis.LAI_TOOLS;
    console.log('\n===== ' + host + ' : tools = ' + T.schemas().map(s => s.function.name).join(', ') + '  (schema JSON ' + JSON.stringify(T.schemas()).length + ' chars)');
    for (const [name, args] of cases[host]) {
      log.length = 0;
      const r = await T.run(name, args);
      console.log('\n' + (r.ok ? '[ok] ' : '[--] ') + name + ' ' + JSON.stringify(args) + '\n   label: ' + T.label(name, args) + '\n   -> ' + r.text.replace(/\n/g, '\n      ').slice(0, 330));
      log.forEach(l => console.log('   op: ' + l.slice(0, 200)));
    }
  }
  // limited builds
  const log = [];
  installOffice('PowerPoint', log, { supported: (s) => s !== 'PowerPointApi' });
  loadScript('tools.js');
  console.log('\n===== PowerPoint without PowerPointApi: ' + globalThis.LAI_TOOLS.schemas().map(s => s.function.name).join(', '));
  installOffice('Word', log, { supported: (s, v) => !(s === 'WordApi' && Number(v) > 1.1) });
  loadScript('tools.js');
  let r = await globalThis.LAI_TOOLS.run('insert_table', { rows: [['a']] }); console.log('Word 1.1 insert_table -> ' + r.text);
  r = await globalThis.LAI_TOOLS.run('format_text', { color: 'red' }); console.log('Word 1.1 format_text color -> ' + r.text);
  installOffice('Outlook', log); loadScript('tools.js');
  console.log('===== unknown host tools: ' + globalThis.LAI_TOOLS.schemas().length);
}

// ---------------------------------------------------------------- e2e
function makeDom() {
  const els = {};
  function el(id) {
    return {
      id, value: '', checked: true, hidden: false, textContent: '', className: '', innerHTML: '', children: [], parentNode: null,
      appendChild(c) { this.children.push(c); c.parentNode = this; return c; },
      removeChild(c) { this.children = this.children.filter(x => x !== c); c.parentNode = null; },
      setAttribute() {}, getAttribute() { return null; }, scrollIntoView() {}, select() {},
      get selectedOptions() { return [{ textContent: this.value }]; }
    };
  }
  globalThis.document = {
    getElementById: id => els[id] || (els[id] = el(id)),
    createElement: () => el(''), querySelectorAll: () => [], addEventListener() {}, body: el('body'), execCommand() {}
  };
  const store = {};
  globalThis.localStorage = { getItem: k => (k in store ? store[k] : null), setItem: (k, v) => { store[k] = String(v); } };
  return els;
}
const sleep = ms => new Promise(r => setTimeout(r, ms));

async function e2e(file) {
  const scenarios = JSON.parse(fs.readFileSync(file, 'utf8').replace(/^\uFEFF/, ''));
  const realFetch = globalThis.fetch;
  let lastBody = null;
  globalThis.fetch = (u, o) => { if (o && o.body) lastBody = o.body; return realFetch(BASE + u, o); };
  for (const sc of scenarios) {
    const log = [];
    installOffice(sc.host, log, { selection: sc.selection || '', data: sc.data });
    const els = makeDom();
    loadScript('tools.js');
    const calls = [], realRun = globalThis.LAI_TOOLS.run;
    globalThis.LAI_TOOLS.run = async (n, a) => { const r = await realRun(n, a); calls.push(n + ' ' + JSON.stringify(a) + '  =>  ' + r.text.replace(/\n/g, ' ⏎ ').slice(0, 160)); return r; };
    loadScript('taskpane.js');
    await sleep(1500);                                   // init: /config + model list
    const $ = id => document.getElementById(id);
    $('model').value = sc.model; $('temp').value = '0.2';
    if (sc.think) $('think').checked = true;
    sc._calls = calls;
    if (sc.noTools) $('useTools').checked = false;
    console.log('\n===== [' + sc.host + ' | ' + sc.model + '] ' + sc.prompt + '   (status: ' + $('status').textContent + ')');
    const t0 = Date.now();
    $('prompt').value = sc.prompt; $('btnSend').onclick();
    await sleep(300);
    while ($('btnStop').hidden === false) {
      if (Date.now() - t0 > (sc.timeout || 240) * 1000) { console.log('   !! TIMEOUT -> stop'); $('btnStop').onclick(); await sleep(2000); break; }
      await sleep(250);
    }
    console.log('   time: ' + ((Date.now() - t0) / 1000).toFixed(1) + ' s   insert-button visible: ' + !$('actions').hidden);
    $('log').children.forEach(m => console.log('   [' + m.className.replace('msg ', '') + '] ' + m.textContent.replace(/\n/g, ' ⏎ ').slice(0, 400)));
    sc._calls.forEach(l => console.log('   call: ' + l.slice(0, 420)));
    log.forEach(l => console.log('   op: ' + l.slice(0, 220)));
    if (sc.showRequest && lastBody) { const b = JSON.parse(lastBody); console.log('   last request: ' + b.messages.length + ' messages, roles = ' + b.messages.map(m => m.role).join(',') + ', tools = ' + (b.tools ? b.tools.length : 0) + ', bytes = ' + lastBody.length); }
  }
}

(async () => {
  const mode = process.argv[2];
  if (mode === 'mock') await mock(); else if (mode === 'e2e') await e2e(process.argv[3]); else console.log('usage: mock | e2e <file>');
})().catch(e => { console.error('HARNESS ERROR', e); process.exit(1); });
