'use strict';
// The pane must also load in the Internet Explorer 11 web view of older Office builds, where ONE piece of
// newer syntax stops the whole script. This is a lint, not a parser: it strips comments, strings and
// regular expressions, then looks for syntax and APIs that IE 11 does not have.
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), path = require('path');
const { PANE } = require('../helpers/load');

function strip(src) {
  let out = '', i = 0, prev = '';
  while (i < src.length) {
    const c = src[i], d = src[i + 1];
    if (c === '/' && d === '/') { while (i < src.length && src[i] !== '\n') i++; continue; }
    if (c === '/' && d === '*') { i = src.indexOf('*/', i + 2) + 2; continue; }
    if (c === '"' || c === '\'') {
      let j = i + 1;
      while (j < src.length && src[j] !== c) { if (src[j] === '\\') j++; j++; }
      out += '""'; i = j + 1; prev = '"'; continue;
    }
    if (c === '/' && /[(,=:[!&|?{};\n]|^$/.test(prev)) {                 // a regular expression literal
      let j = i + 1, cls = false;
      while (j < src.length && (src[j] !== '/' || cls)) { if (src[j] === '\\') j++; else if (src[j] === '[') cls = true; else if (src[j] === ']') cls = false; j++; }
      j++; while (/[a-z]/.test(src[j] || '')) j++;
      out += '/re/'; i = j; prev = '/'; continue;
    }
    out += c;
    if (!/\s/.test(c)) prev = c;
    i++;
  }
  return out;
}

const BANNED = [
  [/=>/, 'arrow function'], [/`/, 'template string'], [/\b(let|const)\s+[\w$[{]/, 'let / const'],
  [/\basync\s+function|\bawait\s/, 'async / await'], [/\bclass\s+\w+/, 'class'], [/\.\.\./, 'spread / rest'],
  [/\bfor\s*\([^)]*\sof\s/, 'for-of'], [/\?\.|\?\?/, 'optional chaining / nullish'],
  [/function\s*\w*\s*\([^)]*=[^)]*\)\s*\{/, 'default parameter'],
  [/\bObject\.(assign|entries|values|fromEntries)\b/, 'Object.assign/entries/values'],
  [/\.(includes|startsWith|endsWith|padStart|padEnd|repeat|find|findIndex|flat|flatMap|trimStart|trimEnd)\(/, 'ES2015+ method'],
  [/\.trim\(\)/, 'String.trim is fine in IE 11 but the code base uses replace() for consistency'],
  [/\bArray\.(from|of)\b|\bnew\s+(Map|Set|WeakMap|Symbol)\b|\bSymbol\(/, 'ES2015 built-in'],
  [/\bfetch\s*\(|\bnew\s+(AbortController|TextDecoder|URL|URLSearchParams)\b/, 'web API missing in IE 11'],
  [/\b(?:var|,)\s*\{[^}]*\}\s*=|\b(?:var|,)\s*\[[^\]]*\]\s*=/, 'destructuring']
];

test('pane scripts use only what Internet Explorer 11 understands', () => {
  const problems = [];
  for (const f of fs.readdirSync(PANE).filter(n => n.endsWith('.js'))) {
    const lines = strip(fs.readFileSync(path.join(PANE, f), 'utf8')).split('\n');
    lines.forEach((line, n) => {
      for (const [re, what] of BANNED) if (re.test(line)) problems.push(f + ':' + (n + 1) + '  ' + what + '  ->  ' + line.trim().slice(0, 90));
    });
  }
  assert.deepStrictEqual(problems, []);
});

test('the lint itself catches modern syntax', () => {
  const bad = strip('var a = () => 1; // => in a comment is fine\nvar s = "=> in a string is fine"; let b = `x`;\nfoo(...args); x?.y; var r = /=>/.test(s);');
  const hits = BANNED.filter(([re]) => re.test(bad)).map(x => x[1]);
  assert.deepStrictEqual(hits, ['arrow function', 'template string', 'let / const', 'spread / rest', 'optional chaining / nullish']);
});

test('the stylesheet avoids what the old web views lack', () => {
  const css = fs.readFileSync(path.join(PANE, '..', 'taskpane.css'), 'utf8').replace(/\/\*[\s\S]*?\*\//g, '');
  assert.ok(!/var\(--/.test(css), 'CSS custom properties');
  assert.ok(!/(^|[;{\s])gap\s*:/.test(css), 'flex gap');
  assert.ok(!/\bgrid\b/.test(css), 'CSS grid');
});
