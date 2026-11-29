// Takes the screenshots used by the README and the landing page: the real task pane, in headless
// Chromium, with a fake Office host and a scripted model (tests/helpers). Nothing here is a mock-up.
// The pane uses Segoe UI on Windows; these pictures are rendered with open fonts (Inter and IBM Plex
// Sans Arabic) because Segoe UI may not be redistributed.   node build/make-assets.js --screens
'use strict';
const fs = require('fs'), path = require('path');
const { openPane, closeBrowser, tool } = require('../tests/helpers/pane');
const FONT_DIR = path.join(__dirname, '..', 'docs', 'assets', 'fonts');

function fontCss() {
  const face = (w) => "@font-face{font-family:'Plex Arabic';font-weight:" + w + ";src:url(data:font/woff2;base64," +
    fs.readFileSync(path.join(FONT_DIR, 'ibm-plex-sans-arabic-arabic-' + w + '-normal.woff2')).toString('base64') + ") format('woff2');unicode-range:U+0600-06FF,U+0750-077F,U+FB50-FDFF,U+FE70-FEFF}";
  return face(400) + face(600) + "body,button,select,textarea,input{font-family:Inter,'Plex Arabic',sans-serif!important}";
}

async function shot(dir, name, opts, play) {
  const p = await openPane(Object.assign({ width: 360, height: 720, scale: 2 }, opts));
  try {
    await p.page.addStyleTag({ content: fontCss() });
    await play(p);
    await p.page.evaluate(() => document.fonts.ready);
    await p.page.waitForTimeout(150);
    await p.page.screenshot({ path: path.join(dir, name + '.png') });
    console.log('  ' + name + '.png');
  } finally { await p.close(); }
}

async function run(dir) {
  fs.mkdirSync(dir, { recursive: true });
  const models = ['qwen3:4b', 'gemma3:4b'];

  await shot(dir, 'welcome-en', { host: 'Word', models }, async () => {});
  await shot(dir, 'welcome-ar', { host: 'Word', models, lang: 'ar-SA' }, async () => {});

  await shot(dir, 'answer-en', { host: 'Word', models }, async p => {
    p.llm.queue.push('**In short:** sales grew from 120k in the first quarter to 150k in the second, after a visit to the main branch in Riyadh.\n\n- Q1: 120,000\n- Q2: 150,000\n- Growth: 25%');
    await p.ask('Summarize this document in three points');
    await p.idle();
  });

  await shot(dir, 'confirm-en', { host: 'Word', models }, async p => {
    p.llm.queue.push(tool('format_text', { scope: 'match', match: 'sales', bold: true, highlight: 'yellow' }));
    await p.ask('Make the word “sales” bold and highlight it in yellow');
    await p.page.waitForSelector('.msg.ask');
  });

  await shot(dir, 'edit-ar', { host: 'Word', models, lang: 'ar-SA', storage: { askEdit: '0' } }, async p => {
    p.llm.queue.push(tool('format_text', { scope: 'match', match: 'المبيعات', bold: true, highlight: 'yellow' }) + '\n' + tool('format_text', { scope: 'document', align: 'center' }));
    p.llm.queue.push('جعلتُ كلمة «المبيعات» عريضة ومظلّلة بالأصفر، ووسّطتُ كل الفقرات.');
    await p.ask('اجعل كلمة المبيعات عريضة ومظللة بالأصفر، ثم وسّط كل الفقرات');
    await p.idle();
  });

  await shot(dir, 'excel-en', { host: 'Excel', models, storage: { askEdit: '0' } }, async p => {
    p.llm.queue.push(tool('format_range', { address: 'A1:C1', fill: 'yellow', bold: true }) + '\n' + tool('write_range', { address: 'D1', values: [['Total'], ['=B2*C2'], ['=B3*C3']] }));
    p.llm.queue.push('The header row is now bold with a yellow fill, and column D holds **price × quantity** for each row.');
    await p.ask('Make the header row yellow and bold, then add a Total column');
    await p.idle();
  });

  await shot(dir, 'setup-en', { host: 'Word', noBackend: true }, async () => {});

  await shot(dir, 'selfcheck-en', { host: 'Word', models }, async p => {
    p.llm.queue.push(tool('set_value', { value: 42 }));
    await p.page.click('#btnSettings');
    await p.page.click('#btnDiag');
    await p.page.waitForFunction(() => !document.getElementById('btnDiagRun').disabled && document.querySelectorAll('.check').length >= 8);
  });

  await shot(dir, 'settings-en', { host: 'Word', models }, async p => { await p.page.click('#btnSettings'); });

  await shot(dir, 'dark-en', { host: 'PowerPoint', models, theme: 'dark', storage: { askEdit: '0' } }, async p => {
    p.llm.queue.push(tool('add_slide', { title: 'Thank you', body: 'Follow up within a week\nShare the summary with the team' }));
    p.llm.queue.push('I added a closing slide titled **Thank you** with two follow-up points.');
    await p.ask('Add a closing slide with two points about following up');
    await p.idle();
  });
  await closeBrowser();
}
module.exports = { run };
