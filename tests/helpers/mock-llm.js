// A scripted OpenAI-compatible model server for tests. It answers /v1/models and streams
// /v1/chat/completions from a queue of prepared replies, and remembers every request it received.
//   reply: 'text'                      -> streamed in small pieces
//          { text, reasoning }         -> "reasoning" deltas first (a thinking model)
//          { status, body }            -> an HTTP error
//          { text, wait: ms }          -> answers only after a pause (a model being loaded)
//          { text, hang: true }        -> streams the text, then never finishes (to test Stop)
//          function (requestBody)      -> any of the above, computed from the request
'use strict';
const http = require('http');

function start(opts) {
  opts = opts || {};
  const state = { queue: [], requests: [], headers: [], models: opts.models || ['test-model:latest', 'nomic-embed-text'], open: new Set() };
  const server = http.createServer((req, res) => {
    const url = req.url.split('?')[0];
    state.headers.push(req.headers);
    if (url === '/v1/models') {
      res.writeHead(200, { 'Content-Type': 'application/json' });
      return res.end(JSON.stringify({ object: 'list', data: state.models.map(id => ({ id, object: 'model' })) }));
    }
    if (url === '/api/version' && opts.ollama) {
      res.writeHead(200, { 'Content-Type': 'application/json' });
      return res.end(JSON.stringify({ version: '0.40.19' }));
    }
    if (url !== '/v1/chat/completions') { res.writeHead(404); return res.end('nope'); }
    const chunks = [];
    req.on('data', c => chunks.push(c));
    req.on('end', async () => {
      const body = JSON.parse(Buffer.concat(chunks).toString('utf8'));
      state.requests.push(body);
      let r = state.queue.length ? state.queue.shift() : 'OK';
      if (typeof r === 'function') r = r(body);
      if (typeof r === 'string') r = { text: r };
      if (r.wait) await new Promise(ok => setTimeout(ok, r.wait));     // a model being loaded: no byte for a while
      if (r.status) { res.writeHead(r.status, { 'Content-Type': 'application/json' }); return res.end(JSON.stringify(r.body || { error: { message: 'mock error' } })); }
      res.writeHead(200, { 'Content-Type': 'text/event-stream' });       // no charset, like real servers
      state.open.add(res);
      res.on('close', () => state.open.delete(res));
      const sendDelta = d => res.write('data: ' + JSON.stringify({ choices: [{ index: 0, delta: d }] }) + '\n\n');
      const sleep = ms => new Promise(ok => setTimeout(ok, ms));
      if (r.reasoning) { sendDelta({ reasoning: r.reasoning }); await sleep(20); }
      const text = String(r.text || ''), step = r.chunk || 9;
      for (let i = 0; i < text.length; i += step) { sendDelta({ content: text.slice(i, i + step) }); if (r.slow) await sleep(r.slow); }
      if (r.hang) return;
      if (r.finish) res.write('data: ' + JSON.stringify({ choices: [{ index: 0, delta: {}, finish_reason: r.finish }] }) + '\n\n');
      res.write('data: [DONE]\n\n');
      res.end();
    });
  });
  return new Promise(resolve => server.listen(opts.port || 0, '127.0.0.1', () => {
    state.port = server.address().port;
    state.url = 'http://127.0.0.1:' + state.port;
    state.close = () => new Promise(ok => { for (const r of state.open) r.destroy(); server.close(() => ok()); server.closeAllConnections && server.closeAllConnections(); });
    resolve(state);
  }));
}
module.exports = { start };
