/* Midad - the task pane. Works in Word, Excel and PowerPoint through Office.js, and talks to a model
   server on this PC (Ollama, LM Studio, llama.cpp...) through the add-in's own local server.
   ES5 only (see compat.js). */
(function () {
  'use strict';
  var M = window.Midad, t = M.t, P = M.protocol, T = M.tools;
  function $(id) { return document.getElementById(id); }

  var MAX_STEPS = 8;                         // model calls per request while it is running commands
  // Budgets in characters. "small" has to fit a 4,000-token context window together with the command
  // list (about 1,400 tokens) and leave room for the answer; Arabic needs roughly one token per two characters.
  var CTX = {
    small: { doc: 1200, selection: 4000, history: 4000, read: 4000 },
    medium: { doc: 5000, selection: 16000, history: 24000, read: 12000 },
    large: { doc: 16000, selection: 48000, history: 96000, read: 40000 }
  };
  var LANG_NAMES = { ar: 'Arabic', fr: 'French', es: 'Spanish', de: 'German', tr: 'Turkish', ur: 'Urdu', fa: 'Persian', id: 'Indonesian',
    ms: 'Malay', pt: 'Portuguese', it: 'Italian', ru: 'Russian', zh: 'Chinese', ja: 'Japanese', ko: 'Korean', hi: 'Hindi', bn: 'Bengali',
    nl: 'Dutch', pl: 'Polish', sv: 'Swedish', he: 'Hebrew', el: 'Greek', uk: 'Ukrainian', vi: 'Vietnamese', th: 'Thai' };

  // Quick actions: instructions for the model (always English; the answer follows the language of the text).
  var PROMPTS = {
    summarize: 'Summarize the following text briefly and clearly, in the same language as the text.',
    rewrite: 'Rewrite the following text so it is clearer and more professional, keeping its meaning and its language. Output only the rewritten text.',
    proofread: 'Correct the spelling, grammar and punctuation of the following text, keeping its language and wording. Output only the corrected text, with no explanation.',
    shorten: 'Shorten the following text to about half its length, keeping the main ideas and its language. Output only the shortened text.',
    expand: 'Expand the following text with fitting details and examples, keeping its style and its language. Output only the expanded text.',
    toEnglish: 'Translate the following text into English. Output only the translation.',
    points: 'Extract the key points of the following text as a short bulleted list, in the same language as the text.',
    explain: 'Explain the following spreadsheet cells in simple terms: what they contain, and what any formula does. Answer in the language of the content.',
    insights: 'Look at the following spreadsheet data and give the three most useful observations (totals, trends, outliers). Be specific and brief.',
    formula: 'Suggest one useful Excel formula for the following cells. Give the formula with English function names, then one sentence explaining it.'
  };

  var S = {
    status: null,          // last /api/status answer
    history: [],           // [{ role, content, ctx?, kind? }]
    busy: false,
    stream: null,          // running request: { abort() }
    stopped: false,
    noEffort: {},          // "backend|model" pairs that rejected "reasoning_effort"
    view: [],              // what the conversation shows, for restoring it next time
    others: {},            // what other Office applications' panes have shared
    attach: null,          // { name, text } of a file attached to the next message
    xl: null,              // size of the Excel sheet, for linking cell references
    lastDiag: ''
  };

  // ------------------------------------------------------------------ small helpers
  function setStatus(text, err) { var s = $('status'); s.textContent = text || ''; s.className = 'status' + (err ? ' err' : ''); }
  function el(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text !== undefined && text !== null) n.textContent = text;
    return n;
  }
  function drop(n) { if (n && n.parentNode) n.parentNode.removeChild(n); }
  function scrollDown() { var l = $('log'); l.scrollTop = l.scrollHeight; }
  function addMsg(cls, text) {
    var d = el('div', 'msg ' + cls, text), dir = M.dirOf(text);
    if (dir) d.setAttribute('dir', dir);
    $('welcome').hidden = true;
    $('log').appendChild(d);
    scrollDown();
    return d;
  }
  function setText(box, text) {
    box.textContent = text;
    var dir = M.dirOf(text);
    if (dir) box.setAttribute('dir', dir);
    scrollDown();
  }
  function openExternal(url) {
    try {
      if (window.Office && Office.context && Office.context.ui && Office.context.ui.openBrowserWindow) return Office.context.ui.openBrowserWindow(url);
    } catch (e) {}
    try { window.open(url, '_blank'); } catch (e2) {}
  }
  function copyText(text) {
    var ta = document.createElement('textarea');
    ta.value = text; ta.setAttribute('readonly', ''); ta.style.position = 'fixed'; ta.style.top = '-1000px';
    document.body.appendChild(ta); ta.select();
    var ok = false;
    try { ok = document.execCommand('copy'); } catch (e) {}
    document.body.removeChild(ta);
    return ok;
  }
  function backendId() { return $('backend').value; }
  function modelId() { return $('model').value; }
  function backendInfo(id) {
    var list = (S.status && S.status.status) || [];
    for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i];
    return null;
  }
  function ctxLimits() { return CTX[$('ctx').value] || CTX.small; }

  // ------------------------------------------------------------------ model servers
  function fillSelect(sel, items, value) {
    sel.innerHTML = '';
    for (var i = 0; i < items.length; i++) {
      var o = document.createElement('option');
      o.value = items[i].value; o.textContent = items[i].text;
      sel.appendChild(o);
    }
    if (value !== undefined && value !== null) sel.value = value;
    if (sel.selectedIndex < 0 && items.length) sel.selectedIndex = 0;
  }
  function chatModels(info) {
    var all = (info && info.models) || [];
    var chat = all.filter(function (m) { return !/embed|bge-|minilm|rerank|whisper|clip/i.test(m); });
    return chat.length ? chat : all;
  }
  function fillModels() {
    var info = backendInfo(backendId()), models = chatModels(info);
    var saved = M.store.get('model_' + backendId(), '');
    fillSelect($('model'), models.map(function (m) { return { value: m, text: m }; }), models.indexOf(saved) >= 0 ? saved : (models[0] || ''));
    var note = $('backendNote');
    note.hidden = !(info && info.remote);
    if (info && info.remote) note.textContent = t('set.remote');
    updateBar();
  }
  function updateBar() {
    var info = backendInfo(backendId()), dot = $('dot'), text;
    if (!S.status) { dot.className = 'dot'; text = t('bar.searching'); }
    else if (!info || !info.ok) { dot.className = 'dot bad'; text = t('bar.noServer'); }
    else if (!modelId()) { dot.className = 'dot warn'; text = t('bar.noModel', info.label); }
    else { dot.className = 'dot ok'; text = info.label + ' · ' + modelId(); }
    $('modelText').textContent = text;
    var s = $('setStatus');
    if (!S.status) { s.textContent = ''; }
    else if (!info || !info.ok) { s.textContent = t('set.notRunning', info ? info.label : backendId()); s.className = 'status err'; }
    else { s.textContent = t('set.connected', chatModels(info).length); s.className = 'status'; }
    renderWelcome();
  }
  // Ask the local server which model servers are running, and pick a usable one.
  function refresh() {
    setStatus('');
    return M.net.json('GET', '/api/status', null, 15000).then(function (st) {
      S.status = st;
      var list = st.status || [], saved = M.store.get('backend', '');
      function ok(id) { var b = backendInfo(id); return b && b.ok && b.models.length; }
      var pick = ok(saved) ? saved : ok(st.defaultBackend) ? st.defaultBackend : '';
      if (!pick) for (var i = 0; i < list.length && !pick; i++) if (ok(list[i].id)) pick = list[i].id;
      if (!pick) for (var k = 0; k < list.length && !pick; k++) if (list[k].ok) pick = list[k].id;
      if (!pick) pick = backendInfo(saved) ? saved : st.defaultBackend;
      fillSelect($('backend'), list.map(function (b) {
        return { value: b.id, text: b.label + (b.ok ? '' : ' — ' + t('set.off')) };
      }), pick);
      $('aboutVer').textContent = st.version;
      fillModels();
      return st;
    }, function (e) {
      S.status = null;
      $('dot').className = 'dot bad';
      $('modelText').textContent = t('bar.noAddinServer');
      setStatus(t('err.addinServer'), true);
      renderWelcome();
      throw e;
    });
  }

  // ------------------------------------------------------------------ welcome / first run
  function renderWelcome() {
    var w = $('welcome'), info = backendInfo(backendId()), host = T.host();
    if ($('log').children.length > 1) return;       // a conversation is on screen
    w.innerHTML = '';
    w.hidden = false;
    function step(text, cmd) {
      var li = el('li', null, text);
      if (cmd) {
        var code = el('code', 'cmd', cmd), b = el('button', 'mini', t('common.copy'));
        b.type = 'button';
        b.onclick = function () { if (copyText(cmd)) b.textContent = t('common.copied'); };
        li.appendChild(document.createElement('br')); li.appendChild(code); li.appendChild(b);
      }
      return li;
    }
    function retry() {
      var b = el('button', 'primary', t('welcome.retry'));
      b.type = 'button';
      b.onclick = function () { b.disabled = true; refresh().then(null, function () {}); };
      return b;
    }
    if (!S.status) {
      w.appendChild(el('p', 'muted', $('status').className.indexOf('err') >= 0 ? t('err.addinServer') : t('bar.searching')));
      return;
    }
    if (!info || !info.ok) {
      w.appendChild(el('h3', null, t('welcome.noServerTitle')));
      w.appendChild(el('p', null, t('welcome.noServerText')));
      w.appendChild(el('p', 'easy', t('welcome.easy')));
      w.appendChild(el('p', 'muted', t('welcome.manual')));
      var ol = el('ol');
      var li1 = el('li', null, t('welcome.step1') + ' ');
      var a = el('a', null, 'ollama.com/download'); a.href = '#';
      a.onclick = function () { openExternal('https://ollama.com/download'); return false; };
      li1.appendChild(a);
      ol.appendChild(li1);
      ol.appendChild(step(t('welcome.step2'), 'ollama pull gemma3:4b'));
      ol.appendChild(el('li', null, t('welcome.step3')));
      w.appendChild(ol);
      w.appendChild(el('p', 'muted', t('welcome.others')));
      w.appendChild(retry());
      return;
    }
    if (!modelId()) {
      w.appendChild(el('h3', null, t('welcome.noModelTitle', info.label)));
      w.appendChild(el('p', null, t('welcome.noModelText')));
      w.appendChild(el('p', 'easy', t('welcome.easy')));
      w.appendChild(el('p', 'muted', t('welcome.manual')));
      var ol2 = el('ol');
      ol2.appendChild(step(t('welcome.step2'), 'ollama pull gemma3:4b'));
      ol2.appendChild(el('li', null, t('welcome.step3')));
      w.appendChild(ol2);
      w.appendChild(retry());
      return;
    }
    w.appendChild(el('h3', null, t('welcome.readyTitle')));
    w.appendChild(el('p', 'muted', t(host ? 'welcome.readyText' : 'welcome.readyNoHost')));
    var keys = host === 'Excel' ? ['ex.xl1', 'ex.xl2', 'ex.xl3'] : host === 'PowerPoint' ? ['ex.pp1', 'ex.pp2', 'ex.pp3'] : ['ex.wd1', 'ex.wd2', 'ex.wd3'];
    keys.forEach(function (k) {
      var b = el('button', 'example', t(k));
      b.type = 'button';
      b.setAttribute('dir', M.dir());
      b.onclick = function () { $('prompt').value = t(k); $('prompt').focus(); };
      w.appendChild(b);
    });
  }

  // ------------------------------------------------------------------ quick actions
  var CHIPS = {
    text: ['summarize', 'rewrite', 'proofread', 'shorten', 'expand', 'toEnglish', 'toLang2', 'points'],
    Excel: ['explain', 'insights', 'formula', 'toEnglish', 'toLang2']
  };
  function renderChips() {
    var box = $('chips'), host = T.host(), list = CHIPS[host === 'Excel' ? 'Excel' : 'text'];
    box.innerHTML = '';
    list.forEach(function (id) {
      var b = el('button', 'chip', id === 'toLang2' ? (M.dir() === 'rtl' ? '← ' : '→ ') + M.tOr('lang.' + lang2(), lang2()) : t('chip.' + id));
      b.type = 'button';
      b.onclick = function () { quick(id); };
      box.appendChild(b);
    });
  }
  function lang2() { return $('lang2').value.replace(/^\s+|\s+$/g, '') || 'Arabic'; }
  function quick(id) {
    if (S.busy) return;
    var instr = id === 'toLang2' ? 'Translate the following text into ' + lang2() + '. Output only the translation.' : PROMPTS[id];
    T.selection().then(function (sel) {
      if (!sel.replace(/\s+/g, '')) { setStatus(t(T.host() === 'Excel' ? 'err.selectCells' : 'err.selectText'), true); return; }
      var limit = ctxLimits().selection;
      // Quick actions only produce text; the user decides whether to insert it.
      send(instr + '\n\n"""\n' + sel.slice(0, limit) + '\n"""', { mode: 'none',
        // afterwards the conversation keeps only the start of the text: the answer is what later turns need
        compact: instr + '\n\n"""\n' + sel.slice(0, 400) + (sel.length > 400 ? ' …[the rest of the text is left out here]' : '') + '\n"""',
        shown: t(id === 'toLang2' ? 'chip.translate' : 'chip.' + id) + ' — ' + sel.slice(0, 160) + (sel.length > 160 ? '…' : '') });
    });
  }

  // ------------------------------------------------------------------ one model call
  function chatOnce(messages, box, state) {
    var key = backendId() + '|' + modelId();
    var body = { model: modelId(), messages: messages, stream: true, temperature: Number($('temp').value) };
    var fast = state.noFast ? false : fastMode(body, key);
    var h = M.net.chat('/llm/' + backendId() + '/v1/chat/completions', body, {
      text: function (_, all) {
        state.content = all;
        var v = P.visible(all);
        setText(box, v.text || (v.working ? t('chat.working') : '…'));
      },
      thinking: function () { if (!state.content) setText(box, t('chat.thinking')); }
    });
    S.stream = h;
    return h.promise.then(function (r) {
      state.content = r.content;
      return r;
    }, function (e) {
      if (fast && e.status === 400 && /reasoning|effort|think|unknown field|unrecognized/i.test(e.body || e.message || '')) {
        S.noEffort[key] = true;
        return chatOnce(messages, box, state);
      }
      throw e;
    });
  }

  // Thinking models answer several times faster with thinking off. Each server has its own switch:
  // Ollama takes "think": false (its "reasoning_effort": "none" leaks the thinking into the answer with
  // some models); other OpenAI-compatible servers take "reasoning_effort", and one that does not know
  // the field rejects it once and is remembered. Returns true when a field was added.
  function fastMode(body, key) {
    if ($('think').checked || S.noEffort[key]) return false;
    var info = backendInfo(backendId());
    if (info && info.kind === 'ollama') body.think = false;
    else body.reasoning_effort = 'none';
    return true;
  }

  function friendlyError(e) {
    var info = backendInfo(backendId()), label = info ? info.label : backendId(), text = (e && (e.body || e.message)) || String(e);
    if (e && !e.status && (e.code === 'network' || e.code === 'timeout')) return t('err.addinServer');
    if (e && (e.code === 'unreachable' || e.code === 'model_server_timeout' || e.status === 502 || e.status === 504)) return t('err.backendDown', label);
    if (e && e.status === 404 && /model/i.test(text)) return t('err.modelMissing', modelId());
    if (/context|too long|maximum.*tokens|exceed/i.test(text)) return t('err.context');
    if (/memory|out of memory|oom|requires more system memory/i.test(text)) return t('err.memory', modelId());
    return t('err.generic') + ' ' + String((e && e.message) || e).slice(0, 300);
  }

  // The messages sent to the model: system prompt, trimmed history, and the document context attached
  // to the newest message the user typed (older turns do not carry their context again).
  function buildMessages(mode) {
    var host = T.host(), tools = mode === 'none' ? [] : T.schemas(mode);
    var sys = P.systemPrompt({
      host: mode === 'none' ? '' : host, tools: tools, canEdit: mode === 'edit',
      examples: mode === 'none' ? [] : T.examples(mode), custom: $('custom').value.replace(/^\s+|\s+$/g, '')
    });
    var hist = P.trimHistory(S.history, ctxLimits().history), lastCtx = -1, i;
    for (i = hist.length - 1; i >= 0; i--) if (hist[i].ctx) { lastCtx = i; break; }
    var out = [{ role: 'system', content: sys }];
    for (i = 0; i < hist.length; i++) {
      out.push({ role: hist[i].role, content: hist[i].content + (i === lastCtx ? '\n\n' + hist[i].ctx : '') });
    }
    return out;
  }

  // Shows what the assistant wants to change and waits for the user. Resolves to 'apply' | 'skip'.
  function confirmEdit(label) {
    return new Promise(function (resolve) {
      var card = el('div', 'msg ask');
      card.appendChild(el('div', 'ask-title', t('ask.wants')));
      var what = el('div', 'ask-what', label), dir = M.dirOf(label);
      if (dir) what.setAttribute('dir', dir);
      card.appendChild(what);
      var row = el('div', 'row');
      var yes = el('button', 'primary', t('ask.apply')), no = el('button', null, t('ask.skip')), always = el('button', 'link', t('ask.always'));
      yes.type = no.type = always.type = 'button';
      function done(v) { drop(card); S.pendingAsk = null; resolve(v); }
      yes.onclick = function () { done('apply'); };
      no.onclick = function () { done('skip'); };
      always.onclick = function () { $('askEdit').checked = false; M.store.set('askEdit', '0'); done('apply'); };
      row.appendChild(yes); row.appendChild(no);
      card.appendChild(row); card.appendChild(always);
      $('log').appendChild(card);
      scrollDown();
      S.pendingAsk = function () { done('skip'); };
      try { yes.focus(); } catch (e) {}
    });
  }

  function answerActions(box, text) {
    var row = el('div', 'actions');
    var ins = el('button', 'mini', t('act.insert')), cp = el('button', 'mini', t('act.copy'));
    ins.type = cp.type = 'button';
    ins.onclick = function () {
      T.insertAnswer(text).then(function () { setStatus(t('act.inserted')); }, function (e) { setStatus(t('act.insertFailed') + ' ' + (e && e.message || e), true); });
    };
    cp.onclick = function () { setStatus(copyText(M.md.toPlain(text)) ? t('common.copied') : t('act.copyFailed')); };
    if (T.host()) row.appendChild(ins);
    row.appendChild(cp);
    box.appendChild(row);
  }

  // ------------------------------------------------------------------ memory, other apps, attached files
  // All three use the local service's small notebook (data/store on this PC). Nothing leaves the PC.
  var APPS = ['word', 'excel', 'powerpoint'];
  var APP_NAMES = { word: 'Word', excel: 'Excel', powerpoint: 'PowerPoint' };
  function hostKey() { return (T.host() || 'none').toLowerCase(); }
  function storeUrl(key) { return '/api/store/' + key; }

  // What is shown in the conversation, kept so it can be drawn again next time: [{ c: class, t: text }]
  function note(cls, text) {
    S.view.push({ c: cls, t: String(text) });
    if (S.view.length > 120) S.view.splice(0, S.view.length - 120);
  }
  function saveChat() {
    if (!$('remember').checked) return;
    var hist = P.trimHistory(S.history, 60000).map(function (m) {
      var o = { role: m.role, content: m.content };
      if (m.kind) o.kind = m.kind;
      return o;
    });
    M.net.json('PUT', storeUrl('chat-' + hostKey()), { v: 1, at: new Date().getTime(), history: hist, view: S.view }, 10000).then(null, function () {});
  }
  function forgetChat() { M.net.json('DELETE', storeUrl('chat-' + hostKey()), null, 10000).then(null, function () {}); }
  function restoreChat() {
    if (!$('remember').checked) return Promise.resolve();
    return M.net.json('GET', storeUrl('chat-' + hostKey()), null, 10000).then(function (d) {
      if (!d || !d.history || !d.history.length || !d.view || S.history.length) return;
      S.history = d.history;
      S.view = d.view;
      d.view.forEach(function (v) {
        var box = addMsg(v.c, v.t);
        if (v.c === 'ai') { M.md.render(box, v.t); linkCells(box); answerActions(box, v.t); }
      });
      addMsg('sep', t('chat.restored'));
    }, function () {});
  }

  // A short look at what is open here, left for Midad's panes in the other Office applications.
  function shareOpen(snap) {
    if (!snap || !T.host() || !$('share').checked) return;
    if (snap.rows) S.xl = { rows: snap.rows, cols: snap.cols };
    var sig = snap.summary + '|' + (snap.text || '').length + '|' + (snap.text || '').slice(0, 200);
    if (sig === S.sharedSig) return;
    S.sharedSig = sig;
    M.net.json('PUT', storeUrl('open-' + hostKey()), {
      at: new Date().getTime(), summary: snap.summary, label: snap.label || '', text: String(snap.text || '').slice(0, 6000)
    }, 10000).then(null, function () {});
  }
  function refreshShared() {
    if (!T.host()) return Promise.resolve();
    return T.snapshot(6000).then(function (snap) { shareOpen(snap); }, function () {});
  }
  // Offers "use what is open in Excel" etc. when another application's pane has shared something recently.
  function loadOthers() {
    var box = $('others'), mine = hostKey();
    var wanted = APPS.filter(function (a) { return a !== mine; });
    return Promise.all(wanted.map(function (a) {
      return M.net.json('GET', storeUrl('open-' + a), null, 8000).then(function (d) { return d; }, function () { return null; });
    })).then(function (list) {
      var now = new Date().getTime(), keep = {};
      Array.prototype.forEach.call(box.querySelectorAll('input'), function (i) { if (i.checked) keep[i.value] = true; });
      box.innerHTML = '';
      S.others = {};
      list.forEach(function (d, k) {
        var app = wanted[k];
        if (!d || !d.at || now - d.at > 12 * 3600 * 1000 || !(d.text || d.summary)) return;
        S.others[app] = d;
        var label = el('label', 'chk'), input = document.createElement('input');
        input.type = 'checkbox'; input.value = app; input.checked = !!keep[app];
        label.appendChild(input);
        label.appendChild(el('span', null, ' ' + t('other.use', APP_NAMES[app])));
        box.appendChild(label);
      });
      box.hidden = !box.firstChild;
    });
  }
  function othersContext() {
    var out = [];
    Array.prototype.forEach.call($('others').querySelectorAll('input'), function (i) {
      var d = S.others && S.others[i.value];
      if (!i.checked || !d) return;
      out.push('Also open in ' + APP_NAMES[i.value] + ' on this PC (the user chose to include it): ' + d.summary +
        (d.text ? '\n' + (d.label || 'Content') + ':\n"""\n' + String(d.text).slice(0, ctxLimits().selection) + '\n"""' : ''));
    });
    return out.join('\n');
  }

  // --- files attached to the next message. Text formats everywhere; .docx where the web view can unzip.
  function setAttachment(a) {
    S.attach = a;
    var chip = $('attachChip');
    chip.hidden = !a;
    if (a) $('attachName').textContent = a.name + ' (' + Math.max(1, Math.round(a.text.length / 1000)) + 'k)';
  }
  function docxText(buffer) {
    // A .docx is a zip; the text is in word/document.xml. Find it through the zip's directory and inflate it.
    var view = new DataView(buffer), bytes = new Uint8Array(buffer), end = bytes.length - 22;
    while (end >= 0 && view.getUint32(end, true) !== 0x06054b50) end--;
    if (end < 0) return Promise.reject(new Error('not a zip'));
    var count = view.getUint16(end + 10, true), p = view.getUint32(end + 16, true);
    for (var i = 0; i < count; i++) {
      var method = view.getUint16(p + 10, true), size = view.getUint32(p + 20, true);
      var nameLen = view.getUint16(p + 28, true), extra = view.getUint16(p + 30, true), comment = view.getUint16(p + 32, true), local = view.getUint32(p + 42, true);
      var name = '';
      for (var k = 0; k < nameLen; k++) name += String.fromCharCode(bytes[p + 46 + k]);
      if (name === 'word/document.xml') {
        var start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
        var data = bytes.subarray(start, start + size);
        var stream = new Blob([data]).stream();
        if (method === 8) stream = stream.pipeThrough(new DecompressionStream('deflate-raw'));
        return new Response(stream).text().then(function (xml) {
          return xml.replace(/<\/w:p>/g, '\n').replace(/<w:tab\/>/g, '\t').replace(/<w:br\/>/g, '\n').replace(/<[^>]+>/g, '')
            .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, '\'').replace(/&amp;/g, '&');
        });
      }
      p += 46 + nameLen + extra + comment;
    }
    return Promise.reject(new Error('no document text'));
  }
  function attachFile(file) {
    if (!file) return;
    var name = String(file.name || 'file'), ext = (/\.([a-z0-9]+)$/i.exec(name) || ['', ''])[1].toLowerCase();
    if (file.size > 5 * 1024 * 1024) { setStatus(t('attach.tooBig'), true); return; }
    var textLike = /^(txt|csv|tsv|md|json|xml|html?|log|ini|ya?ml|rtf|sql|py|js|ts|css)$/.test(ext) || /^text\//.test(file.type || '');
    var docx = ext === 'docx' && typeof DecompressionStream !== 'undefined' && typeof Response !== 'undefined';
    if (!textLike && !docx) { setStatus(t('attach.unsupported'), true); return; }
    var reader = new FileReader();
    reader.onerror = function () { setStatus(t('attach.unsupported'), true); };
    reader.onload = function () {
      var done = function (text) {
        text = String(text || '').replace(/\u0000/g, '');
        if (!text.replace(/\s+/g, '')) { setStatus(t('attach.unsupported'), true); return; }
        setAttachment({ name: name, text: text });
        setStatus('');
      };
      if (docx) docxText(reader.result).then(done, function () { setStatus(t('attach.unsupported'), true); });
      else done(reader.result);
    };
    if (docx) reader.readAsArrayBuffer(file); else reader.readAsText(file);
  }

  // --- Excel: cell references in an answer become buttons that select the cell.
  var CELL = /((?:[A-Za-z0-9_]+|'[^']+')!)?\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})(:\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6})?/g;
  function colNumber(letters) { var n = 0; for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64); return n; }
  function linkCells(box) {
    if (T.host() !== 'Excel') return;
    var maxCol = (S.xl ? S.xl.cols : 8) + 3, maxRow = (S.xl ? S.xl.rows : 200) + 100;
    var nodes = [], walk = function (n) {
      for (var c = n.firstChild; c; c = c.nextSibling) {
        if (c.nodeType === 3) nodes.push(c);
        else if (c.nodeType === 1 && !/^(PRE|BUTTON|A)$/.test(c.tagName) && c.className !== 'actions') walk(c);
      }
    };
    walk(box);
    nodes.forEach(function (node) {
      var text = node.nodeValue, last = 0, m, frag = null;
      CELL.lastIndex = 0;
      while ((m = CELL.exec(text))) {
        var before = m.index > 0 ? text.charAt(m.index - 1) : '', after = text.charAt(CELL.lastIndex);
        // "Q1" the quarter, "A4" the paper: only link what can be a cell of this sheet
        if (/[A-Za-z0-9_]/.test(before) || /[A-Za-z0-9_(]/.test(after)) continue;
        if (!m[1] && (colNumber(m[2]) > maxCol || Number(m[3]) > maxRow)) continue;
        if (!frag) frag = document.createDocumentFragment();
        if (m.index > last) frag.appendChild(document.createTextNode(text.slice(last, m.index)));
        var b = el('button', 'cell', m[0]);
        b.type = 'button';
        b.setAttribute('title', t('cell.goto', m[0]));
        b.onclick = (function (ref) {
          return function () { T.goTo(ref.replace(/\$/g, '')).then(function () { setStatus(''); }, function () { setStatus(t('cell.failed', ref), true); }); };
        })(m[0]);
        frag.appendChild(b);
        last = CELL.lastIndex;
      }
      if (!frag) return;
      if (last < text.length) frag.appendChild(document.createTextNode(text.slice(last)));
      node.parentNode.replaceChild(frag, node);
    });
  }

  // ------------------------------------------------------------------ a chat turn
  /* opts.mode: 'edit' | 'read' | 'none' (default: from the pane's checkbox); opts.shown: what to show as the user's message */
  function send(userText, opts) {
    opts = opts || {};
    if (S.busy || !userText.replace(/\s+/g, '')) return Promise.resolve();
    if (!modelId()) { setStatus(t('err.pickModel'), true); return Promise.resolve(); }
    setStatus('');
    var host = T.host();
    var mode = opts.mode || (host && T.names('read').length + T.names('edit').length ? ($('useEdit').checked ? 'edit' : 'read') : 'none');
    if (mode !== 'none' && !T.names(mode).length) mode = 'none';
    var names = mode === 'none' ? [] : T.names(mode);
    var mark = S.history.length;                         // roll back to here if the turn produced nothing
    var shown = opts.shown || (userText.length > 600 ? userText.slice(0, 600) + '…' : userText);
    addMsg('user', shown);
    note('user', shown);
    var box = addMsg('ai', '…');
    setBusy(true);
    S.stopped = false;

    var edited = false, ranAny = false, state = { content: '' }, lastSig = '', badSteps = 0;

    function finish(text) {
      box.className = 'msg ai';
      M.md.render(box, text);
      var dir = M.dirOf(text); if (dir) box.setAttribute('dir', dir);
      S.history.push({ role: 'assistant', content: text });
      linkCells(box);
      if (!edited) answerActions(box, text);             // nothing to insert after a direct edit
      note('ai', text);
      scrollDown();
    }
    function fail(e) {
      box.className = 'msg err';
      setText(box, friendlyError(e));
      note('err', friendlyError(e));
      if (!ranAny) S.history.length = mark;
    }

    function runCalls(calls, errors) {
      var results = [];
      return M.series(calls, function (c) {
        var label = T.label(c.name, c.args), line = addMsg('tool', label + ' …');
        function record(res) {
          line.className = 'msg tool' + (res.ok ? ' ok' : ' fail');
          setText(line, label + (res.ok ? '' : ' — ' + (res.shown || res.text).slice(0, 200)));
          note('tool ' + (res.ok ? 'ok' : 'fail'), line.textContent);
          results.push({ name: c.name, ok: res.ok, text: res.text });
        }
        if (S.stopped) return record({ ok: false, text: 'Cancelled by the user.', shown: t('chat.cancelled') });
        var gate = Promise.resolve('apply');
        if (T.mutates(c.name) && $('askEdit').checked) {
          drop(line);
          gate = confirmEdit(label + (T.trackChanges && T.canTrack() ? ' ' + t('ask.tracked') : '')).then(function (v) { $('log').appendChild(line); return v; });
        }
        return gate.then(function (v) {
          if (v !== 'apply') return record({ ok: false, text: 'The user chose not to apply this change. Do not try it again; tell the user it was not applied.', shown: t('chat.skipped') });
          return T.run(c.name, c.args).then(function (res) {
            if (res.ok && T.mutates(c.name)) edited = true;
            ranAny = true;
            record(res);
          });
        });
      }).then(function () {
        // Small models tend to stop after the first command and to answer in the document's language.
        // Putting the request itself next to the results fixes both more reliably than a rule does.
        var asked = userText.split('\n\n"""')[0].slice(0, 400);
        S.history.push({ role: 'user', kind: 'results', content: P.resultsMessage(results, errors,
          'The user\'s request was: "' + asked + '"\n' +
          'If every part of that request is now done, reply with one short sentence, in the language of that request, and no command. ' +
          'If a part is still missing, run the command for it now. Never say that something was done unless a result above confirms it.') });
        if (edited && !S.undoHintShown) { S.undoHintShown = true; setStatus(t('chat.undoHint')); }
      });
    }

    function step(n) {
      if (n >= MAX_STEPS) { finish(t('chat.maxSteps', MAX_STEPS)); return Promise.resolve(); }
      state.content = '';
      return chatOnce(buildMessages(mode), box, state).then(function (r) {
        var raw = P.stripThink(r.content).replace(/^\s+|\s+$/g, '');
        if (r.aborted || S.stopped) {
          var part = names.length ? P.parse(raw, names).text : raw;
          if (part) finish(part); else { drop(box); if (!ranAny) S.history.length = mark; }
          return;
        }
        var parsed = names.length ? P.parse(raw, names) : { calls: [], text: raw, errors: [] };
        if (!parsed.calls.length && !parsed.errors.length) {
          if (parsed.text) finish(parsed.text);
          else if (ranAny) finish(t('chat.done'));
          else {
            // Nothing came back. Say why, as far as it can be known, instead of a bare "nothing".
            var why = '';
            if (r.finish === 'length') why = t('err.cutOff');
            else if (!state.noFast && !$('think').checked) {
              // Perhaps this model cannot answer with its thinking switched off: once more, its own way.
              state.noFast = true;
              setText(box, t('chat.retrying'));
              return step(n);
            } else why = r.reasoning ? t('err.onlyThinking') : t('err.empty');
            box.className = 'msg err'; setText(box, why); note('err', why);
            S.history.length = mark;
          }
          return;
        }
        // Twice in a row nothing but malformed command blocks: this model cannot do it; do not burn minutes retrying.
        if (!parsed.calls.length) { if (++badSteps >= 2) { finish(parsed.text || t('chat.badFormat')); return; } } else badSteps = 0;
        // The same commands again right after they succeeded: the model is looping, stop here.
        var sig = JSON.stringify(parsed.calls);
        if (sig === lastSig && parsed.calls.length) { finish(parsed.text || t('chat.done')); return; }
        lastSig = sig;
        S.history.push({ role: 'assistant', content: raw });
        if (parsed.text) { box.className = 'msg ai'; M.md.render(box, parsed.text); linkCells(box); note('ai', parsed.text); } else drop(box);
        return runCalls(parsed.calls, parsed.errors).then(function () {
          if (S.stopped) return;
          box = addMsg('ai', '…');
          return step(n + 1);
        });
      });
    }

    // Look at the document first (selection + a short snapshot), then start.
    var useSel = $('useSel').checked;
    var prep = host && opts.mode !== 'none'
      ? Promise.all([useSel ? T.selection() : '', T.snapshot(Math.max(ctxLimits().doc, 6000))])
      : Promise.resolve(['', null]);
    return prep.then(function (r) {
      var snap = r[1], limit = ctxLimits().doc;
      shareOpen(snap);                                  // the full look goes to the other applications' panes...
      if (snap && snap.text && snap.text.length > limit) {  // ...this request carries only what the setting allows
        snap = M.extend({}, snap, { text: snap.text.slice(0, limit), truncated: true });
      }
      var ctx = P.contextBlock(snap, r[0], ctxLimits()), extra = [];
      if (opts.mode !== 'none') {
        var others = othersContext();
        if (others) extra.push(others);
        if (S.attach) {
          extra.push('File attached by the user, "' + S.attach.name + '"' + (S.attach.text.length > ctxLimits().selection ? ' (beginning only)' : '') +
            ':\n"""\n' + S.attach.text.slice(0, ctxLimits().selection) + '\n"""');
          setAttachment(null);
        }
      }
      if (extra.length) ctx = (ctx || '[Context - added automatically by the add-in, the user did not type this]') + '\n' + extra.join('\n');
      var msg = { role: 'user', content: userText };
      if (ctx) msg.ctx = ctx;
      S.history.push(msg);
      return step(0);
    }).then(null, fail).then(function () {
      setBusy(false);
      S.stream = null;
      if (opts.compact && S.history[mark] && S.history[mark].role === 'user') S.history[mark].content = opts.compact;
      saveChat();
    });
  }

  function setBusy(b) {
    S.busy = b;
    $('btnSend').hidden = b; $('btnStop').hidden = !b;
    $('app').className = b ? 'busy' : '';
  }
  function stop() {
    S.stopped = true;
    if (S.pendingAsk) S.pendingAsk();
    if (S.stream) S.stream.abort();
  }
  function newChat() {
    if (S.busy) stop();
    S.history = [];
    S.view = [];
    setAttachment(null);
    forgetChat();
    var log = $('log'), w = $('welcome');
    while (log.lastChild && log.lastChild !== w) log.removeChild(log.lastChild);
    setStatus('');
    renderWelcome();
  }
  function onSend() {
    var p = $('prompt').value.replace(/^\s+|\s+$/g, '');
    if (!p || S.busy) return;
    $('prompt').value = '';
    send(p);
  }

  // ------------------------------------------------------------------ self-check
  function runDiag() {
    var list = $('diagList'), report = [], model = modelId(), backend = backendId();
    list.innerHTML = '';
    $('diagStatus').textContent = '';
    function row(state, title, detail) {
      var r = el('div', 'check ' + state);
      r.appendChild(el('span', 'mark', state === 'ok' ? '✓' : state === 'bad' ? '✗' : state === 'warn' ? '!' : '…'));
      var body = el('div', 'check-body');
      body.appendChild(el('div', 'check-title', title));
      if (detail) body.appendChild(el('div', 'check-detail', detail));
      r.appendChild(body);
      list.appendChild(r);
      return r;
    }
    function note(state, title, detail) {
      report.push((state === 'ok' ? '[OK]  ' : state === 'bad' ? '[FAIL]' : '[WARN]') + ' ' + title + (detail ? ' — ' + detail : ''));
      return row(state, title, detail);
    }
    function pending(title) { return row('wait', title); }

    $('btnDiagRun').disabled = true;
    var d = T.diagnostics();
    report.push('Midad self-check — ' + new Date().toISOString());

    // 1. the add-in's own server
    var p1 = pending(t('diag.server'));
    return refresh().then(function (st) {
      drop(p1);
      note('ok', t('diag.server'), 'Midad ' + st.version + ' · Node ' + st.node + ' · ' + st.platform + ' · office.js: ' + st.officeJs);
      return st;
    }, function () { drop(p1); note('bad', t('diag.server'), t('err.addinServer')); return null; }).then(function (st) {
      // 2. Office
      if (d.host === 'none') note('warn', t('diag.office'), t('diag.noHost'));
      else note('ok', t('diag.office'), d.host + ' ' + (d.officeVersion || '?') + ' · ' + (d.platform || '?') + ' · ' + (d.language || '?'));
      note(/Trident|EdgeHTML/.test(d.webView) ? 'warn' : 'ok', t('diag.webview'), d.webView + (/Trident|EdgeHTML/.test(d.webView) ? ' — ' + t('diag.oldWebview') : ''));
      var sets = [];
      for (var k in d.sets) if (d.sets.hasOwnProperty(k)) sets.push(k + ' ' + d.sets[k]);
      note(d.commands.length ? 'ok' : 'warn', t('diag.apis'), (sets.join(', ') || '—') + ' · ' + t('diag.commands', d.commands.length) + (d.commands.length ? ': ' + d.commands.join(', ') : ''));
      // 3. reading the document
      var p3 = pending(t('diag.read'));
      return T.readTest().then(function (r) {
        drop(p3);
        note(r.ok ? 'ok' : (d.host === 'none' ? 'warn' : 'bad'), t('diag.read'), r.text.replace(/"[^"]*"/g, '"…"'));   // sheet names stay out of the report
        return st;
      });
    }).then(function (st) {
      // 4. model servers
      ((st && st.status) || []).forEach(function (b) {
        note(b.ok ? 'ok' : (b.id === backend ? 'bad' : 'warn'), t('diag.backend', b.label),
          b.ok ? t('diag.models', b.models.length) + (b.remote ? ' · ' + t('diag.remote') : '') : t('diag.notRunning') + (b.error ? ' (' + b.error + ')' : ''));
      });
      if (!st || !model) { note('bad', t('diag.model'), t('err.pickModel')); return; }
      // 5. the selected model: does it answer, and does it follow the command format?
      var p5 = pending(t('diag.modelTest', model)), t0 = new Date().getTime();
      var probe = [{ type: 'function', 'function': { name: 'set_value', description: 'Store a number.', parameters: { type: 'object', properties: { value: { type: 'integer', description: 'The number to store.' } }, required: ['value'] } } }];
      var body = {
        model: model, stream: true, temperature: 0,
        messages: [
          { role: 'system', content: P.systemPrompt({ host: '', tools: probe, canEdit: true, examples: [{ name: 'set_value', args: { value: 1 } }] }) },
          { role: 'user', content: 'Store the number 42.' }
        ]
      };
      var fast = fastMode(body, backend + '|' + model);
      function ask() { var h = M.net.chat('/llm/' + backend + '/v1/chat/completions', body, {}); S.stream = h; return h.promise; }
      return ask().then(null, function (e) {
        if (fast && e.status === 400) { S.noEffort[backend + '|' + model] = true; delete body.reasoning_effort; delete body.think; return ask(); }
        throw e;
      }).then(function (r) {
        drop(p5);
        var secs = ((new Date().getTime() - t0) / 1000).toFixed(1), calls = P.parse(r.content, ['set_value']).calls;
        note('ok', t('diag.modelTest', model), t('diag.answered', secs));
        var good = calls.length && Number(calls[0].args.value) === 42;
        note(good ? 'ok' : 'warn', t('diag.protocol'), good ? t('diag.protocolOk') : t('diag.protocolBad'));
      }, function (e) {
        drop(p5);
        note('bad', t('diag.modelTest', model), friendlyError(e));
      });
    }).then(function () {
      S.stream = null;
      report.push('Web view: ' + d.userAgent);
      S.lastDiag = report.join('\n');
      $('btnDiagRun').disabled = false;
    });
  }

  // ------------------------------------------------------------------ views, settings, start
  function show(view) {
    ['viewChat', 'viewSettings', 'viewDiag'].forEach(function (id) { $(id).hidden = id !== view; });
    $('modelBar').hidden = view !== 'viewChat';
  }
  function applyLanguage() {
    M.applyLang(document);
    $('brandName').textContent = t('brand');
    $('aboutName').textContent = t('brand');
    renderChips();
    updateBar();
  }
  function detectTheme() {
    var dark = false;
    try {
      var th = Office.context.officeTheme, bg = th && th.bodyBackgroundColor;
      if (bg && /^#[0-9a-f]{6}$/i.test(bg)) {
        var r = parseInt(bg.substr(1, 2), 16), g = parseInt(bg.substr(3, 2), 16), b = parseInt(bg.substr(5, 2), 16);
        dark = (0.299 * r + 0.587 * g + 0.114 * b) < 110;
      } else if (window.matchMedia) dark = window.matchMedia('(prefers-color-scheme: dark)').matches;
    } catch (e) {
      try { dark = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches; } catch (e2) {}
    }
    document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light');
  }
  function defaultLang2() {
    var codes = [];
    try { codes.push(Office.context.contentLanguage, Office.context.displayLanguage); } catch (e) {}
    codes.push(navigator.language || navigator.userLanguage || '');
    for (var i = 0; i < codes.length; i++) {
      var c = String(codes[i] || '').slice(0, 2).toLowerCase();
      if (c && c !== 'en' && LANG_NAMES[c]) return LANG_NAMES[c];
    }
    return 'Arabic';
  }

  function init() {
    var officeLang = '';
    try { officeLang = Office.context.displayLanguage || ''; } catch (e) {}
    M.initLang(M.store.get('lang', 'auto'), officeLang || navigator.language || navigator.userLanguage || 'en');
    detectTheme();

    function bindCheck(id, key, dflt) {
      $(id).checked = M.store.get(key, dflt) === '1';
      $(id).onchange = function () { M.store.set(key, this.checked ? '1' : '0'); };
    }
    bindCheck('think', 'think', '0');
    bindCheck('askEdit', 'askEdit', '1');
    bindCheck('useSel', 'useSel', '1');
    bindCheck('useEdit', 'useEdit', '1');
    bindCheck('remember', 'remember', '1');
    bindCheck('share', 'share', '1');
    bindCheck('track', 'track', '1');
    T.trackChanges = $('track').checked;
    $('track').onchange = function () { M.store.set('track', this.checked ? '1' : '0'); T.trackChanges = this.checked; };
    $('remember').onchange = function () { M.store.set('remember', this.checked ? '1' : '0'); if (this.checked) saveChat(); else forgetChat(); };
    $('trackRow').hidden = !T.canTrack();
    $('btnAttach').onclick = function () { $('file').click(); };
    $('file').onchange = function () { attachFile(this.files && this.files[0]); this.value = ''; };
    $('attachRemove').onclick = function () { setAttachment(null); };
    $('temp').value = M.store.get('temp', '0.4'); $('tempVal').textContent = $('temp').value;
    $('temp').oninput = $('temp').onchange = function () { $('tempVal').textContent = this.value; M.store.set('temp', this.value); };
    $('ctx').value = M.store.get('ctx', 'small'); if ($('ctx').selectedIndex < 0) $('ctx').value = 'small';
    $('ctx').onchange = function () { M.store.set('ctx', this.value); T.readLimit = ctxLimits().read; };
    T.readLimit = ctxLimits().read;
    $('custom').value = M.store.get('custom', '');
    $('custom').onchange = function () { M.store.set('custom', this.value); };
    $('lang2').value = M.store.get('lang2', '') || defaultLang2();
    $('lang2').onchange = function () { M.store.set('lang2', this.value); renderChips(); };
    $('lang').value = M.store.get('lang', 'auto');
    $('lang').onchange = function () {
      M.store.set('lang', this.value);
      M.initLang(this.value, officeLang || navigator.language || 'en');
      applyLanguage();
    };
    $('backend').onchange = function () { M.store.set('backend', this.value); fillModels(); };
    $('model').onchange = function () { M.store.set('model_' + backendId(), this.value); updateBar(); };
    $('btnRefresh').onclick = function () { refresh().then(null, function () {}); };

    $('btnSettings').onclick = function () { show($('viewSettings').hidden ? 'viewSettings' : 'viewChat'); };
    $('modelBar').onclick = function () { show('viewSettings'); refresh().then(null, function () {}); };
    Array.prototype.forEach.call(document.querySelectorAll('[data-back]'), function (b) {
      b.onclick = function () { show($('viewDiag').hidden ? 'viewChat' : 'viewSettings'); };
    });
    $('btnDiag').onclick = function () { show('viewDiag'); runDiag(); };
    $('btnDiagRun').onclick = function () { runDiag(); };
    $('btnDiagCopy').onclick = function () { $('diagStatus').textContent = S.lastDiag && copyText(S.lastDiag) ? t('common.copied') : t('act.copyFailed'); };
    var meta = document.querySelector('meta[name="midad-repo"]'), repo = (meta && meta.getAttribute('content')) || '';
    if (/^https:\/\//.test(repo)) {
      $('aboutLink').textContent = repo.replace(/^https?:\/\//, '');
      $('aboutLink').onclick = function () { openExternal(repo); return false; };
    }

    $('btnSend').onclick = onSend;
    $('btnStop').onclick = stop;
    $('btnNew').onclick = newChat;
    $('prompt').onkeydown = function (e) {
      e = e || window.event;
      if (e.keyCode === 13 && !e.shiftKey && !e.isComposing && e.keyCode !== 229) {
        if (e.preventDefault) e.preventDefault();
        onSend();
        return false;
      }
    };
    if (!T.host()) { $('selRow').hidden = true; $('editRow').hidden = true; $('shareRow').hidden = true; }
    else if (!T.names('edit').length) $('editRow').hidden = true;

    applyLanguage();
    show('viewChat');
    refresh().then(null, function () {});
    // The local service stops itself when nobody uses it. An open pane (or chat page) is "in use":
    // say so once a minute, so it is not stopped under someone who is reading or typing.
    setInterval(function () {
      M.net.json('GET', '/api/config', null, 10000).then(null, function () {});
      if (!S.busy) { refreshShared(); loadOthers(); }
    }, 60000);
    restoreChat().then(function () { return refreshShared(); }).then(function () { return loadOthers(); }).then(null, function () {});
    M.app = { send: send, refresh: refresh, runDiag: runDiag, loadOthers: loadOthers, refreshShared: refreshShared, state: S };   // for the self-check and automated tests
  }

  var started = false;
  function start() { if (!started) { started = true; try { init(); } catch (e) { M.report('init: ' + (e && e.stack || e)); throw e; } } }
  if (window.Office && Office.onReady) {
    Office.onReady(function () { start(); });
    setTimeout(start, 6000);              // office.js never answered (opened in a plain browser): still show the pane
  } else if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
  else start();
})();
