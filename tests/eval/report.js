// Turns result files written by run.js (--json) into the Markdown table used in docs/models.md.
//   node tests/eval/report.js a.json b.json ...
'use strict';
const fs = require('fs');
const runs = process.argv.slice(2).map(f => JSON.parse(fs.readFileSync(f, 'utf8')));
const ids = [...new Set(runs.flatMap(r => r.results.map(x => x.id)))];
const prompts = {};
for (const r of runs) for (const x of r.results) prompts[x.id] = x.prompt;
const cell = (r, id) => { const x = r.results.find(y => y.id === id); return !x ? '–' : x.pass ? '✓' : '✗'; };
console.log('| Scenario | ' + runs.map(r => '`' + r.model + '`').join(' | ') + ' |');
console.log('|---|' + runs.map(() => ':-:').join('|') + '|');
for (const id of ids) console.log('| ' + id + ' — ' + prompts[id].replace(/\|/g, '/').slice(0, 70) + ' | ' + runs.map(r => cell(r, id)).join(' | ') + ' |');
console.log('| **Passed** | ' + runs.map(r => '**' + r.passed + ' / ' + r.total + '**').join(' | ') + ' |');
const med = r => { const t = r.results.filter(x => x.seconds).map(x => x.seconds).sort((a, b) => a - b); return t.length ? t[Math.floor(t.length / 2)] + ' s' : '–'; };
console.log('| Median time per request | ' + runs.map(med).join(' | ') + ' |');
