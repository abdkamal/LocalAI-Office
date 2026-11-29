// Runs every document command of every host against the recording fake Office and prints what happened.
// `node tests/tools-mock.js` shows it; tests/unit/tools.test.js compares it with tests/golden/tools-mock.txt
// (`node tests/tools-mock.js --update` rewrites the golden file after an intended change).
'use strict';
const fs = require('fs'), path = require('path');
const { pane } = require('./helpers/load');

const CASES = {
  Word: [
    ['read_document', {}], ['read_document', { scope: 'selection' }], ['read_document', { start: 50 }], ['read_document', { start: 9999 }],
    ['format_text', { color: 'red' }], ['format_text', { scope: 'document', color: '#ff0000', bold: 'true', size: '14', align: 'center', style: 'heading1' }],
    ['format_text', { scope: 'match', match: 'محمد', highlight: 'أصفر', underline: true }], ['format_text', { scope: 'selection', color: 'الأزرق', highlight: 'none' }],
    ['format_text', { match: 'المبيعات', bold: true, highlight: 'yellow' }],
    ['format_text', {}], ['format_text', { color: 'chartreuse-ish' }],
    ['replace_text', { find: 'محمد', replace: 'أحمد' }], ['replace_text', { find: 'x', replace: '' }],
    ['insert_text', { text: 'سطر أول\nسطر ثان' }], ['insert_text', { text: 'عنوان', location: 'document_start', style: 'title' }], ['insert_text', { text: 'a', location: 'replace_selection' }],
    ['insert_table', { rows: [['الاسم', 'العمر'], ['علي', 30], ['سارة']] }], ['insert_table', { rows: '[["a","b"]]', location: 'after_selection', header: false }], ['insert_table', { rows: [] }],
    ['rewrite_document', { text: '# تقرير المبيعات\nبلغت المبيعات 270 ألف ريال.\n## الخلاصة\nنمو جيد.' }], ['rewrite_document', { text: '  ' }],
    ['read_comments', {}], ['reply_comment', { comment: 1, text: 'Changed 120 to 125: the Q1 figure was revised.', resolve: true }], ['reply_comment', { comment: 7, text: 'x' }],
    ['add_comment', { match: 'الرياض', text: 'هل المقصود الفرع الرئيسي؟' }], ['add_comment', { text: 'Selection note' }],
    ['nope', {}]
  ],
  Excel: [
    ['read_range', {}], ['read_range', { address: 'Sheet2!B2:C5' }],
    ['write_range', { address: 'A1', values: [['Item', 'Price'], ['Pen', 2.5], ['Total', '=SUM(B2:B2)']] }], ['write_range', { address: 'D1', values: ['a', 'b'] }],
    ['format_range', { address: 'A1:C1', fill: 'yellow', bold: true, align: 'center', number_format: '0.00', autofit: true }], ['format_range', { fill: 'none', color: 'red' }], ['format_range', {}],
    ['write_range', { address: 'A1', values: [['a', 1, 2], ['b', 3, 4], ['c', 5, 6]] }], ['write_range', { address: 'A1', values: [['a', 1, 2], ['b', 3, 4], ['c', 5, 6]], replace_formulas: true }],
    ['trace_cells', { address: 'C2:C3' }], ['trace_cells', {}], ['find_errors', {}],
    ['create_pivot_table', { rows: ['المنتج'], values: ['الكمية'] }], ['create_pivot_table', { source: 'A1:C3', rows: 'المنتج', values: ['السعر'], columns: ['الكمية'] }], ['create_pivot_table', { rows: [], values: ['x'] }],
    ['create_table', { address: 'used' }], ['add_chart', { address: 'A1:B3', type: 'pie', title: 'المبيعات' }], ['add_chart', { type: 'radar' }]
  ],
  PowerPoint: [
    ['read_selection', {}], ['insert_text', { text: 'مرحبا' }], ['read_presentation', {}], ['read_presentation', { slide: 2 }], ['read_presentation', { slide: 9 }],
    ['format_text', { color: 'red', bold: true }], ['format_text', { slide: 1, size: 28 }], ['replace_text', { find: 'محمد', replace: 'أحمد' }],
    ['add_slide', { title: 'الخلاصة', body: 'نقطة 1\nنقطة 2' }], ['add_slide', { title: 'With layout', layout: 'table1' }],
    ['create_slides', { slides: [{ title: 'One', body: 'a\nb' }, { title: 'Two' }] }], ['create_slides', { slides: [] }],
    ['add_shape', { shape: 'right_arrow', text: 'Next', fill: 'gold', slide: 1 }], ['add_shape', { shape: 'blob' }], ['add_table', { rows: [['Quarter', 'Sales'], ['Q1', '120']] }], ['add_text_box', { text: 'ملاحظة' }], ['add_text_box', { text: 'ملاحظة', slide: 1 }]
  ]
};

async function main() {
  const out = [];
  const say = s => out.push(s);
  for (const host of Object.keys(CASES)) {
    const { M, log } = pane(host, { selection: 'نص محدد', lang: 'ar' });
    const T = M.tools;
    T.trackChanges = false;          // tracked changes are exercised separately below
    say('\n===== ' + host + ' : commands = ' + T.names('edit').join(', ') + '   read-only = ' + T.names('read').join(', '));
    for (const [name, args] of CASES[host]) {
      log.length = 0;
      const r = await T.run(name, args);
      say('\n' + (r.ok ? '[ok] ' : '[--] ') + name + ' ' + JSON.stringify(args) + '\n   label: ' + T.label(name, args) + '\n   -> ' + r.text.replace(/\n/g, '\n      ').slice(0, 330));
      log.forEach(l => say('   op: ' + l.slice(0, 200)));
    }
    log.length = 0;
    const snap = await T.snapshot(120);
    say('\n[snapshot] ' + JSON.stringify(snap));
    log.forEach(l => say('   op: ' + l.slice(0, 200)));
  }
  // Word edits recorded as tracked changes
  {
    const { M, log } = pane('Word', { lang: 'ar' });
    say('\n===== Word, tracked changes on (can track: ' + M.tools.canTrack() + ')');
    for (const [name, args] of [['replace_text', { find: 'محمد', replace: 'أحمد' }], ['read_document', {}], ['format_text', {}]]) {
      log.length = 0;
      const r = await M.tools.run(name, args);
      say((r.ok ? '[ok] ' : '[--] ') + name + ' -> ' + r.text.replace(/\n/g, ' ⏎ ').slice(0, 200));
      log.forEach(l => say('   op: ' + l.slice(0, 200)));
    }
  }
  // Office builds with fewer features
  let p = pane('PowerPoint', { supported: s => s !== 'PowerPointApi' });
  say('\n===== PowerPoint without PowerPointApi: ' + p.M.tools.names('edit').join(', '));
  say('[snapshot] ' + JSON.stringify(await p.M.tools.snapshot(120)));
  p = pane('Word', { supported: (s, v) => !(s === 'WordApi' && Number(v) > 1.1) });
  let r = await p.M.tools.run('insert_table', { rows: [['a']] }); say('Word 1.1 insert_table -> ' + r.text);
  r = await p.M.tools.run('format_text', { color: 'red' }); say('Word 1.1 format_text color -> ' + r.text);
  p = pane('Outlook', {});
  say('===== unknown host commands: ' + p.M.tools.names('edit').length + ', snapshot: ' + JSON.stringify(await p.M.tools.snapshot(100)));
  return out.join('\n').replace(/MidadPivot\d+/g, 'MidadPivot#') + '\n';
}

const GOLDEN = path.join(__dirname, 'golden', 'tools-mock.txt');
if (require.main === module) {
  main().then(text => {
    if (process.argv.includes('--update')) { fs.writeFileSync(GOLDEN, text); console.log('updated ' + GOLDEN); }
    else process.stdout.write(text);
  }).catch(e => { console.error(e); process.exit(1); });
}
module.exports = { main, GOLDEN };
