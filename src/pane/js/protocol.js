/* Midad - the text command protocol.
   The pane does not rely on a model's native "tool calling" (many local models have none, and each server
   streams it differently). Instead the system prompt lists the commands and the model answers with

       ```tool
       {"name": "format_text", "args": {"scope": "match", "match": "sales", "bold": true}}
       ```

   This file builds that prompt, finds the commands in whatever the model wrote (models are sloppy: wrong
   fence language, bare JSON, single quotes, <tool_call> tags...), and formats the results sent back.
   Pure functions, no DOM and no Office: it is unit-tested in Node. ES5 only (see compat.js). */
(function (root) {
  'use strict';
  var M = root.Midad = root.Midad || {};

  // ------------------------------------------------------------ prompt
  function typeOf(p) {
    if (p['enum']) return p['enum'].map(function (v) { return JSON.stringify(v); }).join('|');
    if (p.type === 'array') return 'array';
    return p.type || 'any';
  }
  // One compact block per command: small models read signatures better than JSON schema.
  function describe(tool) {
    var f = tool['function'], props = (f.parameters && f.parameters.properties) || {}, req = (f.parameters && f.parameters.required) || [];
    var lines = ['- ' + f.name + ': ' + f.description];
    for (var k in props) if (Object.prototype.hasOwnProperty.call(props, k)) {
      lines.push('    ' + k + (req.indexOf(k) >= 0 ? ' (required, ' : ' (') + typeOf(props[k]) + ')' + (props[k].description ? ': ' + props[k].description : ''));
    }
    return lines.join('\n');
  }

  var DOC_WORD = { Word: 'document', Excel: 'workbook', PowerPoint: 'presentation' };

  /* opts: { host, tools: [openai-style schemas], canEdit: bool, examples: [{name,args}], custom: string } */
  function systemPrompt(opts) {
    var host = opts.host || '', doc = DOC_WORD[host] || 'document', tools = opts.tools || [];
    var out = [];
    out.push('You are Midad, a writing and data assistant that runs locally on the user\'s PC' + (host ? ', inside Microsoft ' + host : '') + '.');
    out.push('Always reply in the language the user writes in, unless asked otherwise. Be concise.');
    out.push('When asked to rewrite, correct, translate or shorten a text that the user pasted or quoted, output only the resulting text, with no introduction and no explanation.');
    if (host) {
      out.push('Each user message may end with a [Context] section added automatically by the add-in: it shows the open ' + doc + ' (its beginning, and the user\'s selection if any). Use it to answer questions about the ' + doc + '. Never tell the user that you cannot see the ' + doc + '.');
    }
    if (tools.length) {
      out.push('');
      out.push('## Commands');
      out.push('You can ' + (opts.canEdit ? 'read and change' : 'read') + ' the open ' + doc + ' yourself with commands. To run a command, write a fenced block exactly like this:');
      var ex = (opts.examples && opts.examples[0]) || { name: tools[0]['function'].name, args: {} };
      out.push('```tool\n' + JSON.stringify(ex) + '\n```');
      out.push('Rules:');
      if (opts.canEdit) out.push('- When the user asks for a change in the ' + doc + ' (formatting, replacing, inserting, a table...), run the commands straight away. Never describe manual steps and never ask the user to do it.');
      else out.push('- You cannot change the ' + doc + ' in this conversation. If the user asks for a change, give them the text to insert, or tell them to enable "Let Midad edit" in the pane.');
      if (opts.canEdit) out.push('- A request to replace, fix, format or insert something in the ' + doc + ' is carried out with commands. Do not print the changed text instead.');
      out.push('- One block per command. You may write several blocks in one reply. The JSON must be valid: double quotes, no comments.');
      out.push('- Give only the arguments the user\'s request needs. Leave every other argument out.');
      out.push('- After your command blocks, stop writing. The results come back in the next message; then run more commands, or finish with one short sentence saying what was done.');
      out.push('- Never claim a change was made unless a command result confirmed it. If a command returns an error, fix the arguments and try again.');
      out.push('- For plain questions, summaries or rewriting text the user gave you, just answer in text with no command.');
      out.push('');
      out.push('Available commands:');
      out.push(tools.map(describe).join('\n'));
      if (opts.examples && opts.examples.length > 1) {
        out.push('');
        out.push('More examples:');
        for (var i = 1; i < opts.examples.length; i++) out.push('```tool\n' + JSON.stringify(opts.examples[i]) + '\n```');
      }
    } else if (host) {
      out.push('You cannot change the ' + doc + ' yourself. Never say that you changed it. Give the user the text to insert, or short steps to do it.');
    }
    if (opts.custom) { out.push(''); out.push('## Instructions from the user'); out.push(String(opts.custom)); }
    return out.join('\n');
  }

  // ------------------------------------------------------------ lenient JSON
  // Reads the balanced {...} or [...] that starts at text[i]; returns its end index (exclusive) or -1.
  function balanced(text, i) {
    var open = text.charAt(i), close = open === '{' ? '}' : ']', depth = 0, str = null;
    for (var j = i; j < text.length; j++) {
      var c = text.charAt(j);
      if (str) {
        if (c === '\\') j++;
        else if (c === str) str = null;
      } else if (c === '"' || c === '\'') str = c;
      else if (c === '{' || c === '[') depth++;
      else if (c === '}' || c === ']') { depth--; if (!depth) return c === close ? j + 1 : -1; }
    }
    return -1;
  }
  function loose(text) {
    try { return JSON.parse(text); } catch (e) {}
    var s = String(text)
      .replace(/[“”„«»]/g, '"').replace(/[‘’]/g, '\'')
      .replace(/,\s*([}\]])/g, '$1')                                   // trailing commas
      .replace(/([{,]\s*)([A-Za-z_][\w]*)(\s*:)/g, '$1"$2"$3')         // unquoted keys
      .replace(/:\s*True\b/g, ': true').replace(/:\s*False\b/g, ': false').replace(/:\s*None\b/g, ': null');
    try { return JSON.parse(s); } catch (e2) {}
    if (s.indexOf('"') < 0) { try { return JSON.parse(s.replace(/'/g, '"')); } catch (e3) {} }
    else {
      // 'single-quoted' strings mixed with double-quoted ones
      try { return JSON.parse(s.replace(/'((?:[^'\\]|\\.)*)'/g, function (_, body) { return '"' + body.replace(/"/g, '\\"') + '"'; })); } catch (e4) {}
    }
    return undefined;
  }
  // Every top-level JSON value found in a piece of text: [{ value, start, end }]
  function jsonValues(text) {
    var out = [], i = 0;
    while (i < text.length) {
      var c = text.charAt(i);
      if (c === '{' || c === '[') {
        var end = balanced(text, i);
        if (end > 0) {
          var v = loose(text.slice(i, end));
          if (v !== undefined) { out.push({ value: v, start: i, end: end }); i = end; continue; }
        }
      }
      i++;
    }
    return out;
  }

  // ------------------------------------------------------------ call shapes
  var ARG_KEYS = ['args', 'arguments', 'parameters', 'params', 'input', 'kwargs'];
  var NAME_KEYS = ['name', 'tool', 'command', 'tool_name', 'function', 'action'];

  // Turns one parsed JSON value into zero or more { name, args }. known: { toolName: true }
  function toCalls(v, known, out) {
    out = out || [];
    if (!v || typeof v !== 'object') return out;
    if (Object.prototype.toString.call(v) === '[object Array]') {
      for (var i = 0; i < v.length; i++) toCalls(v[i], known, out);
      return out;
    }
    if (v.tool_calls) return toCalls(v.tool_calls, known, out);
    if (v['function'] && typeof v['function'] === 'object') return toCalls(v['function'], known, out);   // OpenAI shape
    var name = null, nameKey = null, k;
    for (k = 0; k < NAME_KEYS.length; k++) {
      if (typeof v[NAME_KEYS[k]] === 'string') { name = v[NAME_KEYS[k]].replace(/^\s+|\s+$/g, ''); nameKey = NAME_KEYS[k]; break; }
    }
    if (!name) {
      // {"format_text": {...}}
      var keys = [];
      for (var kk in v) if (Object.prototype.hasOwnProperty.call(v, kk)) keys.push(kk);
      if (keys.length === 1 && known[keys[0]] && v[keys[0]] && typeof v[keys[0]] === 'object') out.push({ name: keys[0], args: v[keys[0]] });
      return out;
    }
    var args = null;
    for (k = 0; k < ARG_KEYS.length; k++) {
      var a = v[ARG_KEYS[k]];
      if (a === undefined) continue;
      if (typeof a === 'string') { a = loose(a); }
      if (a && typeof a === 'object') { args = a; break; }
      if (a === null || a === '') { args = {}; break; }
    }
    if (!args) {
      // {"name": "format_text", "bold": true}: the arguments were written next to the name
      args = {};
      for (var p in v) if (Object.prototype.hasOwnProperty.call(v, p) && p !== nameKey && p !== 'type' && p !== 'id') args[p] = v[p];
    }
    out.push({ name: name, args: args });
    return out;
  }

  // Removes a model's thinking, and the add-in's own blocks when a small model parrots them back.
  function stripThink(t) {
    return String(t).replace(/<think>[\s\S]*?(<\/think>|$)/g, '')
      .replace(/\n?\[(Context - added automatically|Command results\])[\s\S]*$/, '');
  }

  /* Finds the commands in a model reply.
     names: array of known command names.
     Returns { calls: [{name, args}], text: reply without the command blocks, errors: [message] } */
  function parse(reply, names) {
    var known = {}, i;
    for (i = 0; i < names.length; i++) known[names[i]] = true;
    var text = stripThink(reply), calls = [], errors = [];
    function take(body, strict) {
      var vals = jsonValues(body), got = 0;
      for (var n = 0; n < vals.length; n++) {
        var cs = toCalls(vals[n].value, known);
        for (var c = 0; c < cs.length; c++) {
          if (known[cs[c].name]) { calls.push(cs[c]); got++; }
          else if (strict) { errors.push('Unknown command "' + cs[c].name + '". Available: ' + names.join(', ') + '.'); got++; }
        }
      }
      if (!got && strict) errors.push('A tool block did not contain valid JSON like {"name": "...", "args": {...}}.');
      return got;
    }
    // 1) fenced blocks. ```tool is always a command; other fences only when they hold a known command.
    text = text.replace(/```[ \t]*([\w-]*)[ \t]*\r?\n?([\s\S]*?)(```|$)/g, function (all, lang, body) {
      var l = lang.toLowerCase();
      var strict = l === 'tool' || l === 'tools' || l === 'tool_call' || l === 'tool_code' || l === 'command';
      if (strict || l === 'json' || l === '' || l === 'javascript' || l === 'js') {
        if (take(body, strict) || strict) return '';      // a broken command block is reported, never shown as an answer
      }
      return all;
    });
    // 2) <tool_call>{...}</tool_call> and similar tags some chat templates produce
    text = text.replace(/<(tool_call|tool|function_call|command)>([\s\S]*?)(<\/\1>|$)/g, function (all, tag, body) {
      take(body, true);
      return '';
    });
    // 3) bare JSON objects in the running text that are clearly a call to a known command
    var vals = jsonValues(text), cut = [];
    for (i = 0; i < vals.length; i++) {
      var cs = toCalls(vals[i].value, known), good = cs.length > 0;
      for (var c = 0; c < cs.length; c++) if (!known[cs[c].name]) good = false;
      if (good) { for (c = 0; c < cs.length; c++) calls.push(cs[c]); cut.push(vals[i]); }
    }
    for (i = cut.length - 1; i >= 0; i--) text = text.slice(0, cut[i].start) + text.slice(cut[i].end);
    // 4) name({...}) written like a function call
    if (!calls.length) {
      text = text.replace(/\b([a-z_]+)\s*\(\s*(\{[\s\S]*?\})\s*\)/g, function (all, name, body) {
        if (!known[name]) return all;
        var v = loose(body);
        if (v && typeof v === 'object') { calls.push({ name: name, args: v }); return ''; }
        return all;
      });
    }
    return { calls: calls, text: text.replace(/\n{3,}/g, '\n\n').replace(/^\s+|\s+$/g, ''), errors: errors };
  }

  // What to show while the reply is still streaming: hide a command block as soon as it starts.
  function visible(partial) {
    var t = stripThink(partial);
    var cut = t.search(/```[ \t]*(tool|tools|tool_call|tool_code|command|json)\b|<(tool_call|function_call)>/);
    var working = cut >= 0;
    if (working) t = t.slice(0, cut);
    return { text: t.replace(/^\s+|\s+$/g, ''), working: working };
  }

  /* results: [{ name, ok, text }]. The message that carries command results back to the model. */
  function resultsMessage(results, errors, more) {
    var lines = ['[Command results]'];
    for (var i = 0; i < results.length; i++) lines.push((i + 1) + '. ' + results[i].name + ' -> ' + results[i].text);
    for (var e = 0; e < (errors || []).length; e++) lines.push('Error: ' + errors[e]);
    lines.push('');
    lines.push(more || 'If the user\'s request is now fully done, reply with one short sentence, in the language the user wrote their request in, and no command. Otherwise run the next command.');
    return lines.join('\n');
  }

  /* The automatic context appended to the user's message. snap comes from tools.snapshot(). */
  function contextBlock(snap, selection, limits) {
    if (!snap && !selection) return '';
    var out = ['[Context - added automatically by the add-in, the user did not type this]'];
    if (snap && snap.summary) out.push(snap.summary);
    var sel = String(selection || '');
    if (sel.replace(/\s+/g, '')) {
      var cap = (limits && limits.selection) || 6000;
      out.push('Selected by the user' + (sel.length > cap ? ' (first ' + cap + ' of ' + sel.length + ' characters)' : '') + ':\n"""\n' + sel.slice(0, cap) + '\n"""');
    }
    if (snap && snap.text && (!sel.replace(/\s+/g, '') || sel.length < 400)) {
      out.push((snap.label || 'Beginning of the document') + (snap.truncated ? ' (truncated)' : '') + ':\n"""\n' + snap.text + '\n"""');
    }
    if (out.length < 2) return '';
    out.push('(Answer in the language of the user\'s message above, even if the ' + ((snap && snap.kind) || 'document') + ' is in another language.)');
    return out.join('\n');
  }

  // Keep the newest messages that fit the character budget; always keep the last one.
  function trimHistory(history, budget) {
    var total = 0, start = history.length;
    for (var i = history.length - 1; i >= 0; i--) {
      total += String(history[i].content || '').length;
      if (total > budget && i < history.length - 1) break;
      start = i;
    }
    while (start < history.length - 1 && history[start].role !== 'user') start++;   // never start on an orphan reply
    return history.slice(start);
  }

  M.protocol = {
    systemPrompt: systemPrompt, parse: parse, visible: visible, resultsMessage: resultsMessage,
    contextBlock: contextBlock, trimHistory: trimHistory, stripThink: stripThink, loose: loose
  };
})(typeof window !== 'undefined' ? window : globalThis);
