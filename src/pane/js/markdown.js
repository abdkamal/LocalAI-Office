/* Midad - a small, safe Markdown renderer for model answers.
   render() builds DOM nodes with textContent only (model output can never become live HTML in the pane).
   toHtml() produces escaped HTML for Word's insertHtml; toPlain() strips the markup for Excel / PowerPoint.
   Supported: headings, paragraphs, bold, italic, inline code, code blocks, bullet / numbered lists, tables, quotes.
   ES5 only (see compat.js). */
(function (root) {
  'use strict';
  var M = root.Midad = root.Midad || {};

  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function trim(s) { return String(s).replace(/^\s+|\s+$/g, ''); }
  function dirOf(s) { return M.dirOf ? M.dirOf(s) : ''; }

  // ---- inline: [{ t: 'text'|'b'|'i'|'code', v: string }]
  function inline(s) {
    var out = [], re = /(\*\*|__)(?=\S)([\s\S]*?\S)\1|(`+)([\s\S]*?)\3|(\*|_)(?=\S)([^\n]*?\S)\5(?![A-Za-z0-9])/g, last = 0, m;
    while ((m = re.exec(s))) {
      if (m[5] === '_' && m.index > 0 && /[A-Za-z0-9]/.test(s.charAt(m.index - 1))) continue;   // snake_case is not italic
      if (m.index > last) out.push({ t: 'text', v: s.slice(last, m.index) });
      if (m[1]) out.push({ t: 'b', v: m[2] });
      else if (m[3]) out.push({ t: 'code', v: m[4] });
      else out.push({ t: 'i', v: m[6] });
      last = re.lastIndex;
    }
    if (last < s.length) out.push({ t: 'text', v: s.slice(last) });
    return out;
  }

  // ---- blocks: [{ t: 'p'|'h'|'code'|'ul'|'ol'|'table'|'quote', ... }]
  function cells(line) {
    var s = trim(line).replace(/^\|/, '').replace(/\|$/, '');
    return s.split('|').map(trim);
  }
  function blocks(text) {
    var lines = String(text).replace(/\r\n?/g, '\n').split('\n'), out = [], i = 0, m;
    while (i < lines.length) {
      var line = lines[i];
      if (!trim(line)) { i++; continue; }
      if ((m = /^\s*```/.exec(line))) {
        var code = []; i++;
        while (i < lines.length && !/^\s*```/.test(lines[i])) code.push(lines[i++]);
        i++;
        out.push({ t: 'code', v: code.join('\n') });
        continue;
      }
      if ((m = /^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$/.exec(line))) { out.push({ t: 'h', n: m[1].length, v: m[2] }); i++; continue; }
      if (/^\s*\|.*\|\s*$/.test(line) && i + 1 < lines.length && /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$/.test(lines[i + 1])) {
        var rows = [cells(line)]; i += 2;
        while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) rows.push(cells(lines[i++]));
        out.push({ t: 'table', rows: rows });
        continue;
      }
      if (/^\s*([-*•+])\s+/.test(line) || /^\s*\d{1,3}[.)]\s+/.test(line)) {
        var ordered = /^\s*\d{1,3}[.)]\s+/.test(line), items = [];
        var item = ordered ? /^\s*\d{1,3}[.)]\s+(.*)$/ : /^\s*[-*•+]\s+(.*)$/;
        while (i < lines.length && (m = item.exec(lines[i]))) {
          var v = m[1]; i++;
          while (i < lines.length && /^\s{2,}\S/.test(lines[i]) && !item.test(lines[i])) v += ' ' + trim(lines[i++]);   // wrapped line
          items.push(v);
        }
        out.push({ t: ordered ? 'ol' : 'ul', items: items });
        continue;
      }
      if (/^\s*>\s?/.test(line)) {
        var q = [];
        while (i < lines.length && /^\s*>\s?/.test(lines[i])) q.push(lines[i++].replace(/^\s*>\s?/, ''));
        out.push({ t: 'quote', v: q.join('\n') });
        continue;
      }
      var para = [line]; i++;
      while (i < lines.length && trim(lines[i]) && !/^\s*(```|#{1,6}\s|[-*•+]\s|\d{1,3}[.)]\s|>|\|.*\|\s*$)/.test(lines[i])) para.push(lines[i++]);
      out.push({ t: 'p', v: para.join('\n') });
    }
    return out;
  }

  // ---- DOM
  function inlineInto(el, s) {
    var parts = inline(s), doc = el.ownerDocument;
    for (var i = 0; i < parts.length; i++) {
      var p = parts[i], node;
      if (p.t === 'text') node = doc.createTextNode(p.v);
      else { node = doc.createElement(p.t === 'b' ? 'strong' : p.t === 'i' ? 'em' : 'code'); node.textContent = p.v; }
      el.appendChild(node);
    }
  }
  function render(el, text) {
    var doc = el.ownerDocument, list = blocks(text);
    while (el.firstChild) el.removeChild(el.firstChild);
    function add(tag, s) {
      var n = doc.createElement(tag), d = dirOf(s);
      if (d) n.setAttribute('dir', d);
      if (s !== undefined) inlineInto(n, s);
      el.appendChild(n);
      return n;
    }
    for (var i = 0; i < list.length; i++) {
      var b = list[i], n, k;
      if (b.t === 'p') add('p', b.v);
      else if (b.t === 'h') add('h' + Math.min(6, b.n + 2), b.v);          // h1 in an answer is still small in a narrow pane
      else if (b.t === 'quote') add('blockquote', b.v);
      else if (b.t === 'code') { n = doc.createElement('pre'); n.setAttribute('dir', 'ltr'); n.textContent = b.v; el.appendChild(n); }
      else if (b.t === 'ul' || b.t === 'ol') {
        n = doc.createElement(b.t); k = dirOf(b.items.join(' ')); if (k) n.setAttribute('dir', k);
        for (k = 0; k < b.items.length; k++) { var li = doc.createElement('li'); inlineInto(li, b.items[k]); n.appendChild(li); }
        el.appendChild(n);
      } else if (b.t === 'table') {
        var wrap = doc.createElement('div'); wrap.className = 'tbl';
        n = doc.createElement('table'); k = dirOf(b.rows[0].join(' ')); if (k) n.setAttribute('dir', k);
        for (var r = 0; r < b.rows.length; r++) {
          var tr = doc.createElement('tr');
          for (var c = 0; c < b.rows[r].length; c++) { var cell = doc.createElement(r ? 'td' : 'th'); inlineInto(cell, b.rows[r][c]); tr.appendChild(cell); }
          n.appendChild(tr);
        }
        wrap.appendChild(n); el.appendChild(wrap);
      }
    }
  }

  // ---- HTML for Word (everything escaped; only our own tags)
  function inlineHtml(s) {
    return inline(s).map(function (p) {
      var v = esc(p.v).replace(/\n/g, '<br>');
      return p.t === 'b' ? '<b>' + v + '</b>' : p.t === 'i' ? '<i>' + v + '</i>' : p.t === 'code' ? '<span style="font-family:Consolas,monospace">' + v + '</span>' : v;
    }).join('');
  }
  function toHtml(text) {
    return blocks(text).map(function (b) {
      var d = b.v !== undefined ? dirOf(b.v) : dirOf((b.items || []).join(' ') || ((b.rows || [[]])[0] || []).join(' '));
      var attr = d ? ' dir="' + d + '"' : '';
      if (b.t === 'p') return '<p' + attr + '>' + inlineHtml(b.v) + '</p>';
      if (b.t === 'h') return '<h' + Math.min(3, b.n) + attr + '>' + inlineHtml(b.v) + '</h' + Math.min(3, b.n) + '>';
      if (b.t === 'quote') return '<blockquote' + attr + '>' + inlineHtml(b.v) + '</blockquote>';
      if (b.t === 'code') return '<pre>' + esc(b.v) + '</pre>';
      if (b.t === 'ul' || b.t === 'ol') return '<' + b.t + attr + '>' + b.items.map(function (x) { return '<li>' + inlineHtml(x) + '</li>'; }).join('') + '</' + b.t + '>';
      if (b.t === 'table') {
        return '<table' + attr + ' border="1" cellspacing="0" cellpadding="4">' + b.rows.map(function (row, r) {
          return '<tr>' + row.map(function (c) { return (r ? '<td>' : '<th>') + inlineHtml(c) + (r ? '</td>' : '</th>'); }).join('') + '</tr>';
        }).join('') + '</table>';
      }
      return '';
    }).join('');
  }

  // ---- plain text
  function inlinePlain(s) { return inline(s).map(function (p) { return p.v; }).join(''); }
  function toPlain(text) {
    return blocks(text).map(function (b) {
      if (b.t === 'ul') return b.items.map(function (x) { return '• ' + inlinePlain(x); }).join('\n');
      if (b.t === 'ol') return b.items.map(function (x, i) { return (i + 1) + '. ' + inlinePlain(x); }).join('\n');
      if (b.t === 'table') return b.rows.map(function (r) { return r.map(inlinePlain).join('\t'); }).join('\n');
      if (b.t === 'code') return b.v;
      return inlinePlain(b.v);
    }).join('\n');
  }
  function hasMarkup(text) {
    var list = blocks(text);
    for (var i = 0; i < list.length; i++) {
      if (list[i].t !== 'p') return true;
      var parts = inline(list[i].v);
      for (var k = 0; k < parts.length; k++) if (parts[k].t !== 'text') return true;
    }
    return false;
  }

  M.md = { render: render, toHtml: toHtml, toPlain: toPlain, hasMarkup: hasMarkup, blocks: blocks, inline: inline };
})(typeof window !== 'undefined' ? window : globalThis);
