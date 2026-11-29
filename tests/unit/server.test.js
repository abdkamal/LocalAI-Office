'use strict';
const test = require('node:test'), assert = require('node:assert'), http = require('http'), fs = require('fs');
const { startServer, get, freePort } = require('../helpers/server');
const mockLlm = require('../helpers/mock-llm');

let srv, llm, deadPort;
function request(method, path, opts) {
  opts = opts || {};
  return new Promise((resolve, reject) => {
    const req = http.request({ host: '127.0.0.1', port: srv.port, path, method, agent: false, headers: Object.assign({ Host: 'localhost:' + srv.port }, opts.headers || {}) }, res => {
      const c = []; res.on('data', d => c.push(d)); res.on('end', () => resolve({ status: res.statusCode, headers: res.headers, body: Buffer.concat(c).toString('utf8') }));
    });
    req.on('error', reject);
    if (opts.body !== undefined) req.write(opts.body);
    req.end();
  });
}
const json = (method, path, body, headers) => request(method, path, { body: JSON.stringify(body), headers: Object.assign({ 'Content-Type': 'application/json' }, headers || {}) });

test.before(async () => {
  llm = await mockLlm.start();
  deadPort = await freePort();
  srv = await startServer({
    defaultBackend: 'up',
    backends: {
      up: { label: 'Mock', url: llm.url, apiKey: 'sk-test-SECRET' },
      down: { label: 'Down', url: 'http://127.0.0.1:' + deadPort },
      lan: { label: 'LAN box', url: 'http://192.168.77.77:11434', enabled: false },
      blackhole: { label: 'Black hole', url: 'http://10.255.255.1:9' },
      'bad id!': { url: 'http://127.0.0.1:1' },
      ftp: { url: 'ftp://127.0.0.1/' }
    }
  }, ['--connect-timeout', '400']);
});
test.after(async () => { srv.stop(); await llm.close(); });

test('health, config and status', async () => {
  let r = await get(srv.base + '/api/health');
  assert.strictEqual(r.status, 200);
  assert.strictEqual(JSON.parse(r.body).ok, true);
  r = await get(srv.base + '/api/config');
  const cfg = JSON.parse(r.body);
  assert.deepStrictEqual(Object.keys(cfg.backends), ['up', 'down', 'blackhole'], 'disabled and invalid model servers are dropped');
  assert.ok(!r.body.includes('SECRET'), 'API keys never reach the pane');
  r = await get(srv.base + '/api/status');
  const st = JSON.parse(r.body);
  assert.ok(!r.body.includes('SECRET'));
  assert.deepStrictEqual(st.status.map(b => [b.id, b.ok, b.models.length]), [['up', true, 2], ['down', false, 0], ['blackhole', false, 0]]);
  assert.strictEqual(st.status[0].kind, 'openai', 'a server without /api/version is not Ollama');
  assert.match(st.version, /^\d+\.\d+\.\d+/);
});

test('static files: the pane, its security headers, caching and path traversal', async () => {
  let r = await get(srv.base + '/');
  assert.strictEqual(r.status, 200);
  assert.match(r.headers['content-security-policy'], /connect-src 'self'/);
  assert.strictEqual(r.headers['x-content-type-options'], 'nosniff');
  assert.ok(!/\{\{(VERSION|REPO)\}\}/.test(r.body), 'placeholders are filled');
  const again = await get(srv.base + '/taskpane.html', { 'If-None-Match': r.headers.etag });
  assert.strictEqual(again.status, 304);
  assert.strictEqual((await get(srv.base + '/lib/office/office.js')).status, 200);
  assert.strictEqual((await get(srv.base + '/js/app.js')).headers['content-type'], 'application/javascript; charset=utf-8');
  for (const p of ['/../package.json', '/..%2f..%2fpackage.json', '/%2e%2e/%2e%2e/package.json', '/lib/office/..%2f..%2f..%2fproduct.json', '/js/%00', '/nope.js']) {
    const x = await request('GET', p);
    assert.ok([400, 403, 404].includes(x.status), p + ' -> ' + x.status);
    assert.ok(!x.body.includes('"name"'), p + ' leaked a file');
  }
  assert.strictEqual((await request('POST', '/taskpane.html')).status, 405);
});

test('requests from other sites are refused', async () => {
  assert.strictEqual((await request('GET', '/api/health', { headers: { Host: 'evil.example:' + srv.port } })).status, 421, 'DNS rebinding');
  assert.strictEqual((await request('GET', '/api/health', { headers: { Host: 'localhost' } })).status, 421);
  assert.strictEqual((await request('GET', '/api/status', { headers: { Origin: 'https://evil.example' } })).status, 403);
  assert.strictEqual((await request('GET', '/llm/up/v1/models', { headers: { 'Sec-Fetch-Site': 'cross-site' } })).status, 403);
  assert.strictEqual((await request('GET', '/api/health', { headers: { Origin: 'http://localhost:' + srv.port } })).status, 200);
  // a cross-site HTML form can only post these content types, never JSON
  for (const type of ['text/plain', 'application/x-www-form-urlencoded', 'multipart/form-data; boundary=x']) {
    const r = await request('POST', '/llm/up/v1/chat/completions', { body: '{"model":"x","messages":[]}', headers: { 'Content-Type': type } });
    assert.strictEqual(r.status, 415, type);
  }
});

test('proxy: only the model API, to configured servers, with the key added on the server side', async () => {
  let r = await get(srv.base + '/llm/up/v1/models');
  assert.strictEqual(r.status, 200);
  assert.strictEqual(JSON.parse(r.body).data.length, 2);
  assert.strictEqual(llm.headers[llm.headers.length - 1].authorization, 'Bearer sk-test-SECRET');
  llm.queue.push('مرحبا world');
  r = await json('POST', '/llm/up/v1/chat/completions', { model: 'm', messages: [{ role: 'user', content: 'MARKER-7f3a' }], stream: true });
  assert.strictEqual(r.status, 200);
  assert.match(r.headers['content-type'], /text\/event-stream; charset=utf-8/);
  const text = r.body.split('\n').filter(l => l.startsWith('data: {')).map(l => JSON.parse(l.slice(6)).choices[0].delta.content).join('');
  assert.strictEqual(text, 'مرحبا world');
  assert.strictEqual(llm.requests[llm.requests.length - 1].messages[0].content, 'MARKER-7f3a');
  for (const p of ['/llm/up/v1/embeddings', '/llm/up/api/pull', '/llm/up/api/delete', '/llm/up/v1/../api/pull', '/llm/up/']) {
    assert.strictEqual((await json('POST', p, {})).status, 403, p);
  }
  assert.strictEqual((await get(srv.base + '/llm/nope/v1/models')).status, 404);
  assert.strictEqual((await request('DELETE', '/llm/up/v1/models')).status, 405);
  r = await get(srv.base + '/llm/down/v1/models');
  assert.strictEqual(r.status, 502);
  assert.strictEqual(JSON.parse(r.body).error.code, 'unreachable');
  r = await request('POST', '/llm/up/v1/chat/completions', { headers: { 'Content-Type': 'application/json', 'Content-Length': String(17 * 1024 * 1024) } });
  assert.strictEqual(r.status, 413);
});

test('a model that takes long to load is waited for; only an unreachable server times out', async () => {
  // the test server is started with --connect-timeout 400
  llm.queue.push({ text: 'loaded at last', wait: 1500 });
  const r = await json('POST', '/llm/up/v1/chat/completions', { model: 'm', messages: [], stream: true });
  assert.strictEqual(r.status, 200);
  assert.match(r.body, /loaded at last|"content":"loaded/);
  const slow = await get(srv.base + '/llm/blackhole/v1/models');       // an address that never answers the connection
  assert.ok([502, 504].includes(slow.status), 'status ' + slow.status);
  assert.match(JSON.parse(slow.body).error.code, /model_server_timeout|unreachable/);
});

test('privacy: nothing the user sends or receives is written to the log', async () => {
  llm.queue.push('SECRET-ANSWER-91c2');
  await json('POST', '/llm/up/v1/chat/completions', { model: 'm', messages: [{ role: 'user', content: 'SECRET-DOC-55ab' }], stream: true });
  await get(srv.base + '/llm/down/v1/models');          // an error path does log something
  const log = fs.readFileSync(srv.logFile, 'utf8');
  assert.match(log, /PROXY down/);
  assert.ok(!/SECRET-DOC|SECRET-ANSWER|sk-test/.test(log), log);
});

test('pane error reports are size- and rate-limited', async () => {
  let r = await json('POST', '/api/client-log', { msg: 'onerror: boom @ app.js:1:1' });
  assert.strictEqual(r.status, 204);
  assert.match(fs.readFileSync(srv.logFile, 'utf8'), /PANE .*boom/);
  assert.strictEqual((await json('POST', '/api/client-log', { msg: 'x'.repeat(9000) })).status, 413);
  let last;
  for (let i = 0; i < 40; i++) last = await json('POST', '/api/client-log', { msg: 'again' });
  assert.strictEqual(last.status, 429);
});

test('the pane\'s notebook: stored on this PC only, JSON only, limited in size, removable', async () => {
  assert.strictEqual((await get(srv.base + '/api/store/chat-word')).body, 'null');
  let r = await json('PUT', '/api/store/chat-word', { history: [{ role: 'user', content: 'مرحبا' }] });
  assert.strictEqual(r.status, 204);
  assert.deepStrictEqual(JSON.parse((await get(srv.base + '/api/store/chat-word')).body), { history: [{ role: 'user', content: 'مرحبا' }] });
  assert.ok(fs.existsSync(require('path').join(srv.data, 'store', 'chat-word.json')));
  assert.strictEqual((await request('PUT', '/api/store/chat-word', { body: 'x=1', headers: { 'Content-Type': 'text/plain' } })).status, 415);
  assert.strictEqual((await request('PUT', '/api/store/chat-word', { body: '{broken', headers: { 'Content-Type': 'application/json' } })).status, 400);
  assert.strictEqual((await json('PUT', '/api/store/big', { x: 'y'.repeat(3 * 1024 * 1024) })).status, 413);
  for (const bad of ['/api/store/..%2f..%2fconfig', '/api/store/Config.JSON', '/api/store/a/b', '/api/store/']) {
    const x = await json('PUT', bad, { a: 1 });
    assert.ok([403, 404, 405].includes(x.status), bad + ' -> ' + x.status);
  }
  assert.strictEqual((await request('PUT', '/api/store/chat-word', { body: '{}', headers: { 'Content-Type': 'application/json', Origin: 'https://evil.example' } })).status, 403);
  assert.strictEqual((await request('DELETE', '/api/store/chat-word')).status, 204);
  assert.strictEqual((await get(srv.base + '/api/store/chat-word')).body, 'null');
  assert.ok(!/مرحبا/.test(fs.readFileSync(srv.logFile, 'utf8')), 'the log still holds no content');
});
