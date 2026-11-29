/* Local AI task pane - works in Word, Excel and PowerPoint via the common Office.js API.
   Talks to Ollama / LM Studio through the local proxy (OpenAI-compatible /v1 API). */
(function () {
  'use strict';
  var $ = function (id) { return document.getElementById(id); };
  var LS = {
    get: function (k, d) { try { var v = localStorage.getItem('lai_' + k); return v === null ? d : v; } catch (e) { return d; } },
    set: function (k, v) { try { localStorage.setItem('lai_' + k, v); } catch (e) {} }
  };
  var DEFAULT_SYSTEM = 'أنت مساعد كتابة داخل Microsoft Office. أجب بنفس لغة المستخدم ما لم يُطلب غير ذلك. عند طلب تعديل نص، أعد النص المعدّل فقط دون مقدمات أو شرح.';
  var history = [];      // chat messages (without system)
  var lastAnswer = '';
  var controller = null;
  var busy = false;
  var MAX_STEPS = 8;     // model calls per user request when tools are in use
  var noEffort = {};     // backends that rejected "reasoning_effort"

  function setStatus(t, err) { var s = $('status'); s.textContent = t || ''; s.className = 'status' + (err ? ' err' : ''); }

  function addMsg(cls, text) {
    var d = document.createElement('div');
    d.className = 'msg ' + cls; d.setAttribute('dir', 'auto'); d.textContent = text;
    $('log').appendChild(d);
    d.scrollIntoView(false);
    return d;
  }

  function base() { return '/llm/' + $('backend').value; }

  function loadConfig() {
    return fetch('/config').then(function (r) { return r.json(); }).then(function (c) {
      var sel = $('backend'); sel.innerHTML = '';
      Object.keys(c.backends).forEach(function (k) {
        var o = document.createElement('option'); o.value = k; o.textContent = c.backends[k]; sel.appendChild(o);
      });
      sel.value = LS.get('backend', c.defaultBackend);
      if (!sel.value) sel.value = c.defaultBackend;
    });
  }

  function loadModels() {
    setStatus('جارٍ جلب النماذج…');
    var sel = $('model');
    return fetch(base() + '/v1/models').then(function (r) {
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.json();
    }).then(function (j) {
      var ids = (j.data || []).map(function (m) { return m.id; });
      sel.innerHTML = '';
      ids.forEach(function (id) { var o = document.createElement('option'); o.value = id; o.textContent = id; sel.appendChild(o); });
      var saved = LS.get('model_' + $('backend').value, '');
      if (saved && ids.indexOf(saved) >= 0) sel.value = saved;
      setStatus(ids.length ? 'متصل — ' + ids.length + ' نموذج' : 'لا توجد نماذج. شغّل الخادم وحمّل نموذجًا.', !ids.length);
    }).catch(function (e) {
      sel.innerHTML = '';
      setStatus('تعذر الاتصال بالخادم المحلي: تأكد من تشغيل ' + $('backend').selectedOptions[0].textContent + ' (' + e.message + ')', true);
    });
  }

  function getSelection() {
    return new Promise(function (resolve) {
      try {
        Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, function (r) {
          resolve(r.status === Office.AsyncResultStatus.Succeeded ? String(r.value || '') : '');
        });
      } catch (e) { resolve(''); }
    });
  }

  function insertText(text) {
    return new Promise(function (resolve, reject) {
      Office.context.document.setSelectedDataAsync(text, { coercionType: Office.CoercionType.Text }, function (r) {
        r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error.message));
      });
    });
  }

  function clean(t) { return t.replace(/<think>[\s\S]*?(<\/think>|$)/g, '').replace(/^\s+/, ''); }

  function setBusy(b) {
    busy = b;
    $('btnSend').hidden = b; $('btnStop').hidden = !b;
  }

  function toolsOn() {
    return !!(window.LAI_TOOLS && $('useTools').checked && window.LAI_TOOLS.schemas().length);
  }

  // One streamed model call. Fills state.content while streaming (kept if the user stops) and
  // resolves to the tool calls the model asked for: [{ id, name, args (JSON text) }].
  async function chatOnce(messages, tools, box, state) {
    var body = { model: $('model').value, messages: messages, stream: true, temperature: Number($('temp').value) };
    if (tools.length) body.tools = tools;
    // Thinking models (qwen3, deepseek-r1…) answer several times faster with thinking off; measured here 12 s vs 52 s.
    var fast = !$('think').checked && !noEffort[$('backend').value];
    if (fast) body.reasoning_effort = 'none';
    var r = await fetch(base() + '/v1/chat/completions', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      signal: controller ? controller.signal : undefined,
      body: JSON.stringify(body)
    });
    if (!r.ok) {
      var t = await r.text(), err = new Error('HTTP ' + r.status + ' ' + t.slice(0, 300));
      if (fast && r.status === 400 && /reasoning|effort|think/i.test(t)) {   // a server that rejects the field: never send it again
        noEffort[$('backend').value] = true;
        return chatOnce(messages, tools, box, state);
      }
      err.status = r.status; err.body = t;
      throw err;
    }
    var reader = r.body.getReader(), dec = new TextDecoder('utf-8'), buf = '', calls = [], lastAt = {};
    function onLine(ln) {
      ln = ln.trim();
      if (ln.indexOf('data:') !== 0) return;
      var d = ln.slice(5).trim();
      if (!d || d === '[DONE]') return;
      var c;
      try { var j = JSON.parse(d); c = j.choices && j.choices[0] && j.choices[0].delta; } catch (e) { return; }
      if (!c) return;
      if (c.content) { state.content += c.content; box.textContent = clean(state.content) || '…'; box.scrollIntoView(false); }
      else if ((c.reasoning || c.reasoning_content) && !state.content) { box.textContent = 'يفكّر…'; } // thinking models: show it is alive
      (c.tool_calls || []).forEach(function (tc) {
        // LM Studio streams one call in pieces (same index, id only in the first piece);
        // Ollama sends each call whole and may reuse index 0, so a new id always opens a new call.
        var i = typeof tc.index === 'number' ? tc.index : 0, f = tc['function'] || {}, slot = null;
        if (tc.id) slot = calls.filter(function (x) { return x.id === tc.id; })[0] || null;
        else slot = lastAt[i] || null;
        if (!slot) { slot = { id: tc.id || ('call_' + (calls.length + 1)), name: '', args: '' }; calls.push(slot); lastAt[i] = slot; }
        if (f.name) slot.name = f.name;
        if (typeof f.arguments === 'string') slot.args += f.arguments;
        else if (f.arguments) slot.args = JSON.stringify(f.arguments);
        if (!state.content) box.textContent = '⚙ …';
      });
    }
    for (;;) {
      var x = await reader.read();
      if (x.done) break;
      buf += dec.decode(x.value, { stream: true });
      var lines = buf.split('\n'); buf = lines.pop();
      lines.forEach(onLine);
    }
    if (buf) onLine(buf);
    return calls.filter(function (x) { return x.name; });
  }

  function drop(el) { if (el && el.parentNode) el.parentNode.removeChild(el); }

  // Chat turn. With tools enabled this is a loop: the model may call tools that edit the document,
  // gets their results back, and continues until it answers in plain text.
  async function send(userText, opts) {
    if (busy || !userText.trim()) return;
    if (!$('model').value) { setStatus('اختر نموذجًا من الإعدادات أولاً.', true); $('settings').hidden = false; return; }
    var mark = history.length;                 // roll back to here if the turn produced nothing
    history.push({ role: 'user', content: userText });
    var shown = userText.length > 600 ? userText.slice(0, 600) + '…' : userText;
    addMsg('user', shown);
    var box = addMsg('ai', '…');
    $('actions').hidden = true; lastAnswer = '';
    setBusy(true);
    controller = (typeof AbortController !== 'undefined') ? new AbortController() : null;

    var T = window.LAI_TOOLS;
    var tools = (opts && opts.noTools) || !toolsOn() ? [] : T.schemas();
    var usedTools = false, toolless = false, state = { content: '' };
    function stopped() { return !!(controller && controller.signal.aborted); }
    function finish(text) {
      box.textContent = text;
      history.push({ role: 'assistant', content: text });
      if (!usedTools) { lastAnswer = text; $('actions').hidden = false; }   // nothing to insert after a direct edit
    }

    try {
      for (var step = 0; step < MAX_STEPS; step++) {
        state.content = '';
        var sys = ($('system').value || DEFAULT_SYSTEM) + (tools.length ? '\n\n' + T.systemPrompt()
          : toolless ? '\n\nتنبيه: لا تملك وسيلة لتعديل المستند بنفسك. لا تقل إنك نفّذت التعديل؛ اشرح للمستخدم بإيجاز كيف ينفّذه.' : '');
        var calls;
        try {
          calls = await chatOnce([{ role: 'system', content: sys }].concat(history), tools, box, state);
        } catch (e) {
          if (tools.length && e.status === 400 && /tool/i.test(e.body || '')) {   // e.g. Ollama: "... does not support tools"
            tools = []; toolless = true;
            drop(box);
            addMsg('tool fail', '✗ النموذج «' + $('model').value + '» لا يدعم الأدوات، فلن يعدّل المستند. اختر من ⚙ نموذجًا يدعمها (مثل qwen3).');
            box = addMsg('ai', '…');
            step--;
            continue;
          }
          throw e;
        }
        var text = clean(state.content).trim();
        if (!calls.length) {
          if (text) finish(text);
          else if (usedTools) finish('تم.');
          else { box.textContent = '(لم يُرجع النموذج نصًا)'; history.length = mark; }
          return;
        }

        history.push({
          role: 'assistant', content: text,
          tool_calls: calls.map(function (c) { return { id: c.id, type: 'function', 'function': { name: c.name, arguments: c.args || '{}' } }; })
        });
        if (text) box.textContent = text; else drop(box);
        for (var i = 0; i < calls.length; i++) {
          var c = calls[i], args = null, res;
          try { args = c.args ? JSON.parse(c.args) : {}; } catch (e2) { args = null; }
          var label = T.label(c.name, args), line = addMsg('tool', '⚙ ' + label + ' …');
          if (stopped()) res = { ok: false, text: 'Cancelled by the user.' };
          else if (args === null) res = { ok: false, text: 'Error: the arguments were not valid JSON.' };
          else res = await T.run(c.name, args);
          line.className = 'msg tool' + (res.ok ? '' : ' fail');
          line.textContent = (res.ok ? '✓ ' : '✗ ') + label + (res.ok ? '' : ' — ' + res.text.slice(0, 200));
          history.push({ role: 'tool', tool_call_id: c.id, content: res.text });
        }
        usedTools = true;
        if (stopped()) return;
        box = addMsg('ai', '…');
      }
      finish('توقفت بعد ' + MAX_STEPS + ' خطوات دون إجابة نهائية. راجع المستند وأعد الطلب بصيغة أدق.');
    } catch (e) {
      if (e && e.name === 'AbortError') {
        var part = clean(state.content).trim();
        if (part) finish(part);
        else { drop(box); if (!usedTools) history.length = mark; }
      } else {
        box.className = 'msg err'; box.textContent = 'خطأ: ' + (e && e.message || e);
        if (!usedTools) history.length = mark;
      }
    } finally {
      setBusy(false); controller = null;
    }
  }

  function onSend(extra) {
    var p = $('prompt').value.trim();
    var instr = extra || p;
    if (!instr) return;
    var useSel = $('useSel').checked;
    (useSel ? getSelection() : Promise.resolve('')).then(function (sel) {
      var text = instr;
      if (sel.trim()) text += '\n\n"""\n' + sel + '\n"""';
      else if (extra) { setStatus('حدّد نصًا في المستند أولاً.', true); return; }
      send(text, { noTools: !!extra });   // quick buttons only rewrite text; they never edit the document
      if (!extra) $('prompt').value = '';
    });
  }

  function init() {
    $('system').value = LS.get('system', DEFAULT_SYSTEM);
    $('temp').value = LS.get('temp', '0.7'); $('tempVal').textContent = $('temp').value;

    $('btnSettings').onclick = function () { $('settings').hidden = !$('settings').hidden; };
    $('btnRefresh').onclick = loadModels;
    $('backend').onchange = function () { LS.set('backend', this.value); loadModels(); };
    $('model').onchange = function () { LS.set('model_' + $('backend').value, this.value); };
    $('temp').oninput = function () { $('tempVal').textContent = this.value; LS.set('temp', this.value); };
    $('system').onchange = function () { LS.set('system', this.value); };
    $('think').checked = LS.get('think', '0') === '1';
    $('think').onchange = function () { LS.set('think', this.checked ? '1' : '0'); };
    $('useTools').checked = LS.get('tools', '1') === '1';
    $('useTools').onchange = function () { LS.set('tools', this.checked ? '1' : '0'); };
    if (!(window.LAI_TOOLS && window.LAI_TOOLS.schemas().length)) $('useToolsRow').hidden = true;   // not inside Word/Excel/PowerPoint
    $('btnSend').onclick = function () { onSend(); };
    $('btnStop').onclick = function () { if (controller) controller.abort(); };
    $('btnNew').onclick = function () { history = []; $('log').innerHTML = ''; $('actions').hidden = true; };
    $('prompt').onkeydown = function (e) { if (e.ctrlKey && e.keyCode === 13) onSend(); };
    Array.prototype.forEach.call(document.querySelectorAll('#quick button'), function (b) {
      b.onclick = function () { onSend(b.getAttribute('data-p')); };
    });
    $('btnInsert').onclick = function () {
      insertText(lastAnswer).then(function () { setStatus('تم الإدراج.'); }).catch(function (e) { setStatus('فشل الإدراج: ' + e.message, true); });
    };
    $('btnCopy').onclick = function () {
      var ta = document.createElement('textarea'); ta.value = lastAnswer; document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); setStatus('تم النسخ.'); } catch (e) {} document.body.removeChild(ta);
    };
    loadConfig().then(loadModels);
  }

  function start() { init(); }
  if (window.Office && Office.onReady) Office.onReady(start); else document.addEventListener('DOMContentLoaded', start);
})();
