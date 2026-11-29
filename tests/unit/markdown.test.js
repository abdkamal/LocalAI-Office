'use strict';
const test = require('node:test'), assert = require('node:assert');
const { pane } = require('../helpers/load');
const md = pane('Word', {}).M.md;

test('model output can never become live HTML', () => {
  const evil = 'Hi <img src=x onerror=alert(1)> **<script>alert(2)</script>**\n\n| a | <b>b</b> |\n|---|---|\n| `<i>` | x |';
  const html = md.toHtml(evil);
  assert.ok(!/<img|<script|<i>|onerror=[^&]/.test(html.replace(/&lt;[^&]*&gt;/g, '')), html);
  assert.ok(html.includes('&lt;img src=x onerror=alert(1)&gt;'));
});

test('markdown to HTML for Word', () => {
  assert.strictEqual(md.toHtml('# Title\n\nSome **bold** and *italic* and `code`.'),
    '<h1 dir="ltr">Title</h1><p dir="ltr">Some <b>bold</b> and <i>italic</i> and <span style="font-family:Consolas,monospace">code</span>.</p>');
  assert.strictEqual(md.toHtml('- واحد\n- اثنان'), '<ul dir="rtl"><li>واحد</li><li>اثنان</li></ul>');
  assert.strictEqual(md.toHtml('1. a\n2. b'), '<ol dir="ltr"><li>a</li><li>b</li></ol>');
  assert.match(md.toHtml('| A | B |\n|---|---|\n| 1 | 2 |'), /<table[^>]*><tr><th>A<\/th><th>B<\/th><\/tr><tr><td>1<\/td><td>2<\/td><\/tr><\/table>/);
});

test('plain text for Excel and PowerPoint drops the markup', () => {
  assert.strictEqual(md.toPlain('## Head\n\n**Bold** text\n\n- a\n- b\n\n1. x\n2. y'), 'Head\nBold text\n• a\n• b\n1. x\n2. y');
  assert.strictEqual(md.toPlain('| A | B |\n|---|---|\n| 1 | 2 |'), 'A\tB\n1\t2');
});

test('hasMarkup tells plain answers from formatted ones', () => {
  assert.strictEqual(md.hasMarkup('Just a sentence.\nAnother line.'), false);
  assert.strictEqual(md.hasMarkup('snake_case_name and 2*3*4'), false);
  assert.strictEqual(md.hasMarkup('A **bold** word'), true);
  assert.strictEqual(md.hasMarkup('- item'), true);
});
