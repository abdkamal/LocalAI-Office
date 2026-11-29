'use strict';
const test = require('node:test'), assert = require('node:assert');
const { pane } = require('../helpers/load');
const { M } = pane('Word', {});
const P = M.protocol, NAMES = M.tools.names('edit');
const parse = s => P.parse(s, NAMES);

test('a ```tool block is found and removed from the visible text', () => {
  const r = parse('Sure.\n```tool\n{"name": "format_text", "args": {"scope": "match", "match": "sales", "bold": true}}\n```');
  assert.deepStrictEqual(r.calls, [{ name: 'format_text', args: { scope: 'match', match: 'sales', bold: true } }]);
  assert.strictEqual(r.text, 'Sure.');
  assert.deepStrictEqual(r.errors, []);
});

test('several blocks, Arabic arguments, and an unterminated last fence', () => {
  const r = parse('```tool\n{"name":"format_text","args":{"match":"المبيعات","highlight":"yellow"}}\n```\n```tool\n{"name":"format_text","args":{"scope":"document","align":"center"}}');
  assert.strictEqual(r.calls.length, 2);
  assert.strictEqual(r.calls[0].args.match, 'المبيعات');
  assert.strictEqual(r.calls[1].args.align, 'center');
  assert.strictEqual(r.text, '');
});

test('sloppy model output still parses', () => {
  const cases = {
    'json fence': '```json\n{"name": "replace_text", "arguments": {"find": "a", "replace": "b"}}\n```',
    'bare json': 'I will do it: {"name": "replace_text", "args": {"find": "a", "replace": "b"}}',
    'tool_call tags': '<tool_call>\n{"name": "replace_text", "arguments": {"find": "a", "replace": "b"}}\n</tool_call>',
    'arguments as a string': '```tool\n{"name": "replace_text", "arguments": "{\\"find\\": \\"a\\", \\"replace\\": \\"b\\"}"}\n```',
    'openai shape': '```tool\n{"type":"function","function":{"name":"replace_text","arguments":{"find":"a","replace":"b"}}}\n```',
    'single quotes': "```tool\n{'name': 'replace_text', 'args': {'find': 'a', 'replace': 'b'}}\n```",
    'trailing comma': '```tool\n{"name": "replace_text", "args": {"find": "a", "replace": "b",},}\n```',
    'flat arguments': '```tool\n{"name": "replace_text", "find": "a", "replace": "b"}\n```',
    'tool key': '```tool\n{"tool": "replace_text", "parameters": {"find": "a", "replace": "b"}}\n```',
    'name as key': '```tool\n{"replace_text": {"find": "a", "replace": "b"}}\n```',
    'call syntax': 'replace_text({"find": "a", "replace": "b"})',
    'array': '```tool\n[{"name": "replace_text", "args": {"find": "a", "replace": "b"}}]\n```',
    'smart quotes': '```tool\n{“name”: “replace_text”, “args”: {“find”: “a”, “replace”: “b”}}\n```',
    'think block first': '<think>the user wants {"name": "insert_text"} maybe</think>```tool\n{"name": "replace_text", "args": {"find": "a", "replace": "b"}}\n```'
  };
  for (const k of Object.keys(cases)) {
    const r = parse(cases[k]);
    assert.deepStrictEqual(r.calls, [{ name: 'replace_text', args: { find: 'a', replace: 'b' } }], k);
    assert.ok(!/replace_text/.test(r.text), k + ': command text leaked into the answer: ' + r.text);
  }
});

test('ordinary answers are not mistaken for commands', () => {
  for (const s of [
    'The document says sales were 120.',
    'Here is JSON you asked for:\n```json\n{"name": "Ali", "age": 30}\n```',
    'Use {"find": "x"} in your config.',
    'A function named format_text(color) exists in many libraries.',
    '```python\nprint({"name": "x"})\n```'
  ]) {
    const r = parse(s);
    assert.strictEqual(r.calls.length, 0, s);
    assert.strictEqual(r.errors.length, 0, s);
    assert.strictEqual(r.text, s.trim());
  }
});

test('a broken or unknown ```tool block becomes an error the model can fix', () => {
  let r = parse('```tool\n{"name": "format_text", "args": {"bold": tru\n```');
  assert.strictEqual(r.calls.length, 0);
  assert.strictEqual(r.errors.length, 1);
  r = parse('```tool\n{"name": "delete_everything", "args": {}}\n```');
  assert.strictEqual(r.calls.length, 0);
  assert.match(r.errors[0], /Unknown command "delete_everything"/);
});

test('streaming view hides a command as soon as it starts', () => {
  assert.deepStrictEqual(P.visible('Working.\n```tool\n{"name": "form'), { text: 'Working.', working: true });
  assert.deepStrictEqual(P.visible('<think>hmm</think>Hello'), { text: 'Hello', working: false });
  assert.deepStrictEqual(P.visible('<think>still thinking'), { text: '', working: false });
});

test('system prompt lists the commands of the mode and never offers edits in read mode', () => {
  const edit = P.systemPrompt({ host: 'Word', tools: M.tools.schemas('edit'), canEdit: true, examples: M.tools.examples('edit'), custom: 'Be formal.' });
  for (const n of NAMES) assert.ok(edit.includes('- ' + n + ':'), n);
  assert.ok(edit.includes('```tool'));
  assert.ok(edit.includes('Be formal.'));
  const read = P.systemPrompt({ host: 'Word', tools: M.tools.schemas('read'), canEdit: false, examples: [] });
  assert.ok(read.includes('- read_document:'));
  assert.ok(!read.includes('- format_text:'));
  assert.ok(/cannot change/.test(read));
  const none = P.systemPrompt({ host: '', tools: [] });
  assert.ok(!none.includes('```tool') && !/Commands/.test(none));
  assert.ok(edit.length < 6500, 'prompt must stay small for 4k-context models: ' + edit.length);
});

test('context block: selection first, document start only when the selection is short', () => {
  const snap = { summary: 'Open Word document: 900 characters.', label: 'Beginning of the document', text: 'DOCSTART', truncated: true };
  let c = P.contextBlock(snap, '', { selection: 100 });
  assert.ok(c.includes('DOCSTART') && c.includes('(truncated)') && !c.includes('Selected by the user'));
  c = P.contextBlock(snap, 'x'.repeat(500), { selection: 100 });
  assert.ok(c.includes('first 100 of 500 characters') && !c.includes('DOCSTART'));
  assert.strictEqual(P.contextBlock(null, '', {}), '');
});

test('history trimming keeps the newest turns and starts on a user message', () => {
  const h = [];
  for (let i = 0; i < 10; i++) { h.push({ role: 'user', content: 'q' + i + 'x'.repeat(100) }); h.push({ role: 'assistant', content: 'a' + i + 'y'.repeat(100) }); }
  h.push({ role: 'user', content: 'last' });
  const t = P.trimHistory(h, 450);
  assert.strictEqual(t[t.length - 1].content, 'last');
  assert.strictEqual(t[0].role, 'user');
  assert.ok(t.length < h.length && t.length >= 3);
  assert.strictEqual(P.trimHistory([{ role: 'user', content: 'z'.repeat(9999) }], 10).length, 1);
});

test('results message numbers each command and carries protocol errors', () => {
  const m = P.resultsMessage([{ name: 'format_text', ok: true, text: 'Done: x.' }], ['bad block']);
  assert.match(m, /^\[Command results\]\n1\. format_text -> Done: x\.\nError: bad block/);
});

test('a model that parrots the add-in\'s own blocks does not get them shown to the user', () => {
  const r = parse('Added the column. [Context - added automatically by the add-in, the user did not type this]\nOpen Excel workbook...');
  assert.strictEqual(r.text, 'Added the column.');
  assert.strictEqual(P.stripThink('Done.\n[Command results]\n1. x -> y'), 'Done.');
  assert.strictEqual(P.stripThink('See [Context] in the menu.'), 'See [Context] in the menu.');
});
