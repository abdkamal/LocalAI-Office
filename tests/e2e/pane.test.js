// End-to-end tests: the real pane in a real browser engine (headless Chromium), the real local server,
// a fake Office host that records every API call, and a scripted model server.
'use strict';
const test = require('node:test'), assert = require('node:assert');
const { openPane, closeBrowser, tool } = require('../helpers/pane');

test.after(closeBrowser);
const texts = (page, sel) => page.$$eval(sel, list => list.map(n => n.textContent));

test('first run without a model server: guided setup, then ready after "Check again"', async () => {
  const p = await openPane({ noBackend: true });
  try {
    assert.match(await p.page.textContent('#welcome'), /One step left: a model/);
    assert.match(await p.page.textContent('#welcome'), /ollama pull/);
    assert.strictEqual(await p.page.getAttribute('#dot', 'class'), 'dot bad');
    // sending without a model explains instead of failing silently
    await p.ask('hello');
    assert.match(await p.page.textContent('#status'), /Choose a model first/);
    assert.deepStrictEqual(p.errors, []);
  } finally { await p.close(); }
});

test('Word: an edit request runs commands only after the user confirms', async () => {
  const p = await openPane({ host: 'Word' });
  try {
    p.llm.queue.push('I will do that.\n' + tool('format_text', { scope: 'match', match: 'sales', bold: true, highlight: 'yellow' }));
    p.llm.queue.push('The word "sales" is now bold and highlighted.');
    await p.ask('Make the word sales bold and highlighted in yellow');
    await p.page.waitForSelector('.msg.ask');
    assert.match(await p.page.textContent('.msg.ask'), /Midad wants to:.*Format every “sales”/);
    assert.deepStrictEqual((await p.ops()).filter(o => /font\./.test(o)), [], 'nothing changes before the user agrees');
    await p.page.click('.msg.ask button.primary');
    await p.idle();
    const ops = await p.ops();
    assert.ok(ops.includes('word.document.body.search("sales", {"matchCase":false})[0].font.bold = true'), ops.join('\n'));
    assert.ok(ops.some(o => /\[1\]\.font\.highlightColor = "#FFFF00"/.test(o)));
    assert.ok(!ops.some(o => /font\.color/.test(o)), 'highlight must not become font colour');
    assert.deepStrictEqual(await texts(p.page, '.msg.tool.ok'), ['Format every “sales”']);
    assert.deepStrictEqual(await texts(p.page, '.msg.ai'), ['I will do that.', 'The word "sales" is now bold and highlighted.']);
    assert.strictEqual(await p.page.$('.actions'), null, 'no Insert button after a direct edit');

    // what the model was sent
    assert.strictEqual(p.llm.requests.length, 2);
    const first = p.llm.requests[0], second = p.llm.requests[1];
    assert.strictEqual(first.tools, undefined, 'no native tool calling');
    assert.strictEqual(first.reasoning_effort, 'none');
    assert.match(first.messages[0].content, /- format_text:/);
    assert.match(first.messages[1].content, /^Make the word sales bold[\s\S]*\[Context[\s\S]*Open Word document: 136 characters[\s\S]*تقرير المبيعات/);
    assert.deepStrictEqual(second.messages.map(m => m.role), ['system', 'user', 'assistant', 'user']);
    assert.ok(second.messages.every(m => m.role !== 'tool'));
    assert.match(second.messages[3].content, /^\[Command results\]\n1\. format_text -> Done: formatting applied to 2 occurrence/);
    assert.deepStrictEqual(p.errors, []);
  } finally { await p.close(); }
});

test('Word: Skip leaves the document untouched and tells the model', async () => {
  const p = await openPane({ host: 'Word' });
  try {
    p.llm.queue.push(tool('replace_text', { find: 'محمد', replace: 'أحمد' }));
    p.llm.queue.push('Nothing was changed.');
    await p.ask('replace the name');
    await p.page.waitForSelector('.msg.ask');
    await p.page.click('.msg.ask .row button:not(.primary)');
    await p.idle();
    assert.ok(!(await p.ops()).some(o => /insertText|search/.test(o)));
    assert.match(p.lastRequest().messages[3].content, /chose not to apply/);
    assert.deepStrictEqual(await texts(p.page, '.msg.tool.fail'), ['Replace “محمد” with “أحمد” — skipped']);
  } finally { await p.close(); }
});

test('Word: with "ask first" off, several commands run straight away; a failing one is reported back', async () => {
  const p = await openPane({ host: 'Word', storage: { askEdit: '0' } });
  try {
    p.llm.queue.push(tool('format_text', { match: 'المبيعات', bold: true }) + '\n' + tool('format_text', { color: 'not-a-colour' }) + '\n' + tool('format_text', { scope: 'document', align: 'center' }));
    p.llm.queue.push('Done.');
    await p.ask('اجعل كلمة المبيعات عريضة ثم وسّط كل الفقرات');
    await p.idle();
    assert.strictEqual(await p.page.$('.msg.ask'), null);
    const ops = await p.ops();
    assert.ok(ops.some(o => /search\("المبيعات".*font\.bold = true/.test(o)));
    assert.ok(ops.some(o => /paragraphs\[0\]\.alignment = "Centered"/.test(o)));
    assert.strictEqual((await texts(p.page, '.msg.tool.ok')).length, 2);
    assert.match((await texts(p.page, '.msg.tool.fail'))[0], /Unknown color/);
    assert.match(p.lastRequest().messages[3].content, /2\. format_text -> Error: Unknown color/);
    assert.match(await p.page.textContent('#status'), /Ctrl\+Z/);
    assert.strictEqual(await p.page.getAttribute('.msg.user', 'dir'), 'rtl');
  } finally { await p.close(); }
});

test('"Let Midad edit" off: the model only gets read commands and cannot change anything', async () => {
  const p = await openPane({ host: 'Word', storage: { useEdit: '0' } });
  try {
    p.llm.queue.push(tool('replace_text', { find: 'a', replace: 'b' }));       // a model that ignores the rules
    p.llm.queue.push('I cannot edit here.');
    await p.ask('replace a with b');
    await p.idle();
    const sys = p.llm.requests[0].messages[0].content;
    assert.match(sys, /- read_document:/);
    assert.ok(!/- replace_text:/.test(sys));
    assert.ok(!(await p.ops()).some(o => /insertText|delete/.test(o)), 'an edit command outside the allowed set is never run');
  } finally { await p.close(); }
});

test('a question about the document is answered from the attached context, with Insert and Copy', async () => {
  const p = await openPane({ host: 'Word', selection: '' });
  try {
    p.llm.queue.push('**Summary:** sales grew.\n\n- Q1: 120k\n- Q2: 150k');
    await p.ask('Summarize the document in one sentence');
    await p.idle();
    assert.strictEqual(p.llm.requests.length, 1, 'no extra round trip to read the document');
    assert.strictEqual(await p.page.$eval('.msg.ai strong', n => n.textContent), 'Summary:');
    assert.strictEqual((await p.page.$$('.msg.ai li')).length, 2);
    await p.clearOps();
    await p.page.click('.actions button:first-child');
    await p.page.waitForFunction(() => /Inserted/.test(document.getElementById('status').textContent));
    const ops = await p.ops();
    assert.ok(ops.some(o => /getSelection\(\)\.insertHtml\("<p dir=\\"ltr\\"><b>Summary:<\/b> sales grew\.<\/p><ul/.test(o)), ops.join('\n'));
  } finally { await p.close(); }
});

test('quick actions work on the selection, send no commands, and need a selection', async () => {
  const p = await openPane({ host: 'Word' });
  try {
    await p.page.click('#chips button:first-child');
    assert.match(await p.page.textContent('#status'), /Select some text/);
    assert.strictEqual(p.llm.requests.length, 0);
    await p.select('The quarterly report shows growth.');
    p.llm.queue.push('Growth this quarter.');
    await p.page.click('#chips button:first-child');
    await p.idle();
    const req = p.lastRequest();
    assert.ok(!/```tool|Commands/.test(req.messages[0].content));
    assert.match(req.messages[1].content, /^Summarize the following text[\s\S]*"""\nThe quarterly report shows growth\.\n"""$/);
    assert.match(await p.page.textContent('.msg.user'), /^Summarize — The quarterly report/);
    assert.ok(await p.page.$('.actions'));
    // plain text answer -> plain insert
    await p.page.click('.actions button:first-child');
    await p.page.waitForFunction(() => /Inserted/.test(document.getElementById('status').textContent));
    assert.ok((await p.ops()).includes('common.setSelectedData("Growth this quarter.")'));
  } finally { await p.close(); }
});

test('Stop keeps the partial answer; a new conversation clears everything', async () => {
  const p = await openPane({ host: 'Word' });
  try {
    p.llm.queue.push({ text: 'Partial answer that never ends', hang: true });
    await p.ask('write something long');
    await p.page.waitForFunction(() => /never ends/.test(document.getElementById('log').textContent));
    await p.page.click('#btnStop');
    await p.idle();
    assert.deepStrictEqual(await texts(p.page, '.msg.ai p'), ['Partial answer that never ends']);
    assert.strictEqual(await p.page.isVisible('#btnSend'), true);
    await p.page.click('#btnNew');
    assert.strictEqual((await p.page.$$('.msg')).length, 0);
    assert.strictEqual(await p.page.isVisible('#welcome'), true);
    p.llm.queue.push('fresh');
    await p.ask('again');
    await p.idle();
    assert.strictEqual(p.lastRequest().messages.length, 2, 'history was cleared');
  } finally { await p.close(); }
});

test('errors are explained in plain words; an unsupported "reasoning_effort" is retried without it', async () => {
  const p = await openPane({ host: 'Word' });
  try {
    p.llm.queue.push({ status: 400, body: { error: { message: 'unknown field "reasoning_effort"' } } });
    p.llm.queue.push('fine');
    await p.ask('hi');
    await p.idle();
    assert.deepStrictEqual(await texts(p.page, '.msg.ai p'), ['fine']);
    assert.strictEqual(p.llm.requests[1].reasoning_effort, undefined);
    p.llm.queue.push('still fine');
    await p.ask('again');
    await p.idle();
    assert.strictEqual(p.lastRequest().reasoning_effort, undefined, 'remembered for this model');

    p.llm.queue.push({ status: 404, body: { error: { message: 'model "test-model:latest" not found' } } });
    await p.ask('hi');
    await p.idle();
    assert.match(await p.page.textContent('.msg.err'), /The model "test-model:latest" is not available/);
    p.llm.queue.push({ status: 400, body: { error: { message: 'input exceeds the context length' } } });
    await p.ask('hi');
    await p.idle();
    assert.match((await texts(p.page, '.msg.err'))[1], /larger than this model's context window/);
    await p.llm.close();
    await p.ask('hi');
    await p.idle();
    assert.match((await texts(p.page, '.msg.err'))[2], /Ollama is not answering/);
  } finally { await p.close(); }
});

test('model output is shown as text, never run as HTML', async () => {
  const p = await openPane({ host: 'Word' });
  try {
    p.llm.queue.push('<img src=x onerror="window.__pwned=1"> <script>window.__pwned=2</script> **<b onclick=1>x</b>**');
    await p.ask('hi');
    await p.idle();
    assert.strictEqual(await p.page.evaluate(() => window.__pwned), undefined);
    assert.strictEqual(await p.page.$('.msg.ai img, .msg.ai script, .msg.ai b'), null);
    assert.match(await p.page.textContent('.msg.ai'), /<img src=x onerror=/);
  } finally { await p.close(); }
});

test('a model that loops on the same command is stopped', async () => {
  const p = await openPane({ host: 'Word', storage: { askEdit: '0' } });
  try {
    for (let i = 0; i < 12; i++) p.llm.queue.push(tool('format_text', { color: 'red' }));
    await p.ask('make it red');
    await p.idle();
    assert.strictEqual(p.llm.requests.length, 2);
    assert.strictEqual((await p.ops()).filter(o => /font\.color = "#FF0000"/.test(o)).length, 1);
    assert.deepStrictEqual(await texts(p.page, '.msg.ai'), ['Done.']);
  } finally { await p.close(); }
});

test('Arabic interface: right-to-left, translated, Arabic command labels', async () => {
  const p = await openPane({ host: 'Word', lang: 'ar-SA' });
  try {
    assert.strictEqual(await p.page.getAttribute('html', 'dir'), 'rtl');
    assert.strictEqual(await p.page.textContent('#brandName'), 'مداد');
    assert.strictEqual(await p.page.getAttribute('#prompt', 'placeholder'), 'اسأل، أو اطلب من مداد تعديلًا…');
    assert.deepStrictEqual((await texts(p.page, '#chips button')).slice(0, 2), ['تلخيص', 'إعادة صياغة']);
    p.llm.queue.push(tool('insert_table', { rows: [['أ', 'ب'], ['1', '2']] }));
    p.llm.queue.push('تم إدراج الجدول.');
    await p.ask('أدرج جدولًا');
    await p.page.waitForSelector('.msg.ask');
    assert.match(await p.page.textContent('.msg.ask'), /مداد يريد أن ينفّذ:.*إدراج جدول/);
    await p.page.click('.msg.ask button.link');        // "apply without asking from now on"
    await p.idle();
    assert.ok((await p.ops()).some(o => /insertTable\(2, 2, "End"/.test(o)));
    assert.strictEqual(await p.page.evaluate(() => localStorage.getItem('midad_askEdit')), '0');
    // switch to English from the settings
    await p.page.click('#btnSettings');
    await p.page.selectOption('#lang', 'en');
    assert.strictEqual(await p.page.getAttribute('html', 'dir'), 'ltr');
    assert.strictEqual(await p.page.textContent('#viewSettings h2'), 'Settings');
    assert.deepStrictEqual(p.errors, []);
  } finally { await p.close(); }
});

test('Excel: its own quick actions, context with the sheet, and cell commands', async () => {
  const p = await openPane({ host: 'Excel', storage: { askEdit: '0' } });
  try {
    assert.deepStrictEqual((await texts(p.page, '#chips button')).slice(0, 3), ['Explain', 'Insights', 'Suggest a formula']);
    p.llm.queue.push(tool('format_range', { address: 'A1:C1', fill: 'yellow', bold: true }) + tool('write_range', { address: 'D1', values: [['Total'], ['=B2*C2'], ['=B3*C3']] }));
    p.llm.queue.push('Header formatted and totals added.');
    await p.ask('Make the header row yellow and bold, then add a Total column');
    await p.idle();
    const ops = await p.ops();
    assert.ok(ops.includes('excel.workbook.worksheets.getActiveWorksheet().getRange("A1:C1").format.fill.color = "#FFFF00"'), ops.join('\n'));
    assert.ok(ops.some(o => /\.formulas = \[\["Total"\],\["=B2\*C2"\],\["=B3\*C3"\]\]/.test(o)));
    assert.match(p.llm.requests[0].messages[1].content, /Open Excel workbook\. Active sheet[\s\S]*1\tالمنتج\tالسعر\tالكمية/);
    assert.match(p.llm.requests[0].messages[0].content, /inside Microsoft Excel[\s\S]*- write_range:/);
  } finally { await p.close(); }
});

test('PowerPoint: slide commands; an old Office build falls back to the basic ones', async () => {
  let p = await openPane({ host: 'PowerPoint', storage: { askEdit: '0' } });
  try {
    p.llm.queue.push(tool('add_slide', { title: 'Thank you', body: 'Follow up\nStay in touch' }));
    p.llm.queue.push('Added a closing slide.');
    await p.ask('Add a closing slide');
    await p.idle();
    const ops = await p.ops();
    assert.ok(ops.includes('ppt.presentation.slides.add()'), ops.join('\n'));
    assert.ok(ops.some(o => /textRange\.text = "Thank you"/.test(o)));
    assert.match(p.llm.requests[0].messages[1].content, /Open PowerPoint presentation: 2 slide/);
  } finally { await p.close(); }
  p = await openPane({ host: 'PowerPoint', old: true });
  try {
    p.llm.queue.push('ok');
    await p.ask('hello');
    await p.idle();
    const sys = p.lastRequest().messages[0].content;
    assert.match(sys, /- read_selection:[\s\S]*- insert_text:/);
    assert.ok(!/- add_slide:/.test(sys));
    assert.deepStrictEqual(p.errors, []);
  } finally { await p.close(); }
});

test('outside Office the pane is a plain private chat', async () => {
  const p = await openPane({ host: 'none' });
  try {
    assert.strictEqual(await p.page.isVisible('#editRow'), false);
    p.llm.queue.push('Hello!');
    await p.ask('hi');
    await p.idle();
    const req = p.lastRequest();
    assert.ok(!/Commands|\[Context/.test(JSON.stringify(req.messages)));
    assert.deepStrictEqual(await texts(p.page, '.actions button'), ['Copy']);
  } finally { await p.close(); }
});

test('self-check: every part is tested and the report holds no document text', async () => {
  const p = await openPane({ host: 'Word' });
  try {
    p.llm.queue.push(tool('set_value', { value: 42 }));
    await p.page.click('#btnSettings');
    await p.page.click('#btnDiag');
    await p.page.waitForFunction(() => !document.getElementById('btnDiagRun').disabled && document.querySelectorAll('.check').length >= 8);
    const rows = await p.page.$$eval('.check', list => list.map(n => n.className.replace('check ', '') + ' | ' + n.textContent));
    const find = re => rows.find(r => re.test(r)) || '';
    assert.match(find(/Midad local service/), /^ok/);
    assert.match(find(/Office application/), /^ok.*Word 16\.0/);
    assert.match(find(/Web view/), /^ok.*Chromium/);
    assert.match(find(/Office features/), /^ok.*WordApi 1\.9.*5 document command/);
    assert.match(find(/Reading the open document/), /^ok.*136 characters/);
    assert.match(find(/Model server: Ollama/), /^ok.*2 model/);
    assert.match(find(/Model server: LM Studio/), /^warn.*not running/);
    assert.match(find(/Model answers/), /^ok.*answered in/);
    assert.match(find(/Model can edit documents/), /^ok.*follows Midad/);
    const report = await p.page.evaluate(() => window.Midad.app.state.lastDiag);
    assert.match(report, /\[OK\]\s+Midad local service/);
    assert.ok(!/تقرير|المبيعات/.test(report), 'no document text in the report');

    // a model that cannot follow the format is flagged, not failed
    p.llm.queue.push('Sure, I stored 42 for you!');
    await p.page.click('#btnDiagRun');
    await p.page.waitForFunction(() => !document.getElementById('btnDiagRun').disabled && document.querySelectorAll('.check').length >= 8);
    const again = await p.page.$$eval('.check', list => list.map(n => n.className + ' | ' + n.textContent));
    assert.match(again.find(r => /Model can edit documents/.test(r)), /warn.*unreliable/);
    assert.deepStrictEqual(p.errors, []);
  } finally { await p.close(); }
});

test('settings persist: model choice, thinking, context size and standing instructions', async () => {
  const p = await openPane({ host: 'Word', models: ['alpha:1b', 'beta:7b', 'nomic-embed-text'] });
  try {
    await p.page.click('#modelBar');
    assert.deepStrictEqual(await texts(p.page, '#model option'), ['alpha:1b', 'beta:7b'], 'embedding models are not offered for chat');
    await p.page.selectOption('#model', 'beta:7b');
    await p.page.check('#think');
    await p.page.fill('#custom', 'Always answer formally.');
    await p.page.dispatchEvent('#custom', 'change');
    await p.page.selectOption('#ctx', 'large');
    await p.page.click('[data-back]');
    assert.match(await p.page.textContent('#modelText'), /Ollama · beta:7b/);
    p.llm.queue.push('Certainly.');
    await p.ask('hi');
    await p.idle();
    const req = p.lastRequest();
    assert.strictEqual(req.model, 'beta:7b');
    assert.strictEqual(req.reasoning_effort, undefined, 'thinking on: the field is not sent');
    assert.match(req.messages[0].content, /## Instructions from the user\nAlways answer formally\./);
    await p.page.reload();
    await p.page.waitForSelector('.dot.ok');
    assert.match(await p.page.textContent('#modelText'), /beta:7b/);
    assert.strictEqual(await p.page.isChecked('#think'), true);
    assert.strictEqual(await p.page.inputValue('#ctx'), 'large');
  } finally { await p.close(); }
});

test('Ollama gets "think": false instead of "reasoning_effort" (which leaks thinking into answers there)', async () => {
  const p = await openPane({ host: 'Word', ollama: true });
  try {
    p.llm.queue.push({ reasoning: 'First, the user asked...', text: '42' });
    await p.ask('17+25?');
    await p.idle();
    const req = p.lastRequest();
    assert.strictEqual(req.think, false);
    assert.strictEqual(req.reasoning_effort, undefined);
    assert.deepStrictEqual(await texts(p.page, '.msg.ai p'), ['42'], 'reasoning is never shown as the answer');
    await p.page.click('#btnSettings');
    await p.page.check('#think');
    await p.page.click('[data-back]');
    p.llm.queue.push('ok');
    await p.ask('again');
    await p.idle();
    assert.strictEqual(p.lastRequest().think, undefined, 'deep thinking on: the model decides');
  } finally { await p.close(); }
});
