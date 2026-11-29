/* Midad - commands that read and edit the open document, for Word, Excel and PowerPoint.
   Midad.tools = { host(), schemas(mode), names(mode), examples(), mutates(name), label(name, args),
                   run(name, args), snapshot(limit), diagnostics(), readTest(), insertAnswer(text) }
   The set of commands depends on the host and on what this Office build supports (checked at run time).
   Every command returns a short English text for the model; errors are returned as text so it can correct itself.
   ES5 only (see compat.js): promise chains, no async/await. */
(function () {
  'use strict';
  var M = window.Midad = window.Midad || {};
  var has = M.has || function (v) { return v !== undefined && v !== null && v !== ''; };
  function t(key, a, b) { return M.t ? M.t(key, a, b) : key; }
  var MAX = 4000;          // characters of document content returned to the model per read (small local context windows)

  // ---------------------------------------------------------------- helpers
  var COLORS = {
    red: '#FF0000', blue: '#0000FF', green: '#008000', black: '#000000', white: '#FFFFFF', yellow: '#FFFF00',
    orange: '#FFA500', purple: '#800080', pink: '#FF69B4', gray: '#808080', grey: '#808080', brown: '#8B4513',
    navy: '#000080', gold: '#FFD700', cyan: '#00FFFF', teal: '#008080', maroon: '#800000', lime: '#00FF00',
    darkred: '#8B0000', darkblue: '#00008B', darkgreen: '#006400', lightgray: '#D3D3D3', lightgrey: '#D3D3D3',
    lightblue: '#ADD8E6', lightgreen: '#90EE90', lightyellow: '#FFFFE0',
    'احمر': '#FF0000', 'حمراء': '#FF0000', 'ازرق': '#0000FF', 'زرقاء': '#0000FF', 'اخضر': '#008000', 'خضراء': '#008000',
    'اسود': '#000000', 'سوداء': '#000000', 'ابيض': '#FFFFFF', 'بيضاء': '#FFFFFF', 'اصفر': '#FFFF00', 'صفراء': '#FFFF00',
    'برتقالي': '#FFA500', 'بنفسجي': '#800080', 'ارجواني': '#800080', 'وردي': '#FF69B4', 'زهري': '#FF69B4',
    'رمادي': '#808080', 'بني': '#8B4513', 'كحلي': '#000080', 'ذهبي': '#FFD700', 'سماوي': '#00BFFF'
  };
  function norm(v) { return String(v).replace(/^\s+|\s+$/g, '').toLowerCase().replace(/[أإآ]/g, 'ا').replace(/[\s_-]+/g, ''); }
  function isNone(v) { return /^(none|no|null|transparent|بلا|بدون|لاشيء)$/.test(norm(v)); }
  function color(v) {
    var s = norm(v).replace(/^ال/, '');
    var m = /^#?([0-9a-f]{6})$/.exec(s);
    if (m) return '#' + m[1].toUpperCase();
    m = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(s);
    if (m) return ('#' + m[1] + m[1] + m[2] + m[2] + m[3] + m[3]).toUpperCase();
    if (COLORS[s]) return COLORS[s];
    throw new Error('Unknown color "' + v + '". Use #RRGGBB, e.g. #FF0000.');
  }
  function bool(v) {
    if (typeof v === 'boolean') return v;
    return /^(true|1|yes|on|نعم)$/.test(norm(v));
  }
  function num(v, name) {
    var n = Number(v);
    if (!isFinite(n)) throw new Error((name || 'value') + ' must be a number.');
    return n;
  }
  function cap(text, limit) {
    text = String(text === null || text === undefined ? '' : text);
    limit = limit || MAX;
    return text.length > limit ? text.slice(0, limit) + '\n…[truncated: ' + (text.length - limit) + ' more characters]' : text;
  }
  function supports(set, ver) {
    try { return Office.context.requirements.isSetSupported(set, ver); } catch (e) { return false; }
  }
  function need(set, ver, what) {
    if (!supports(set, ver)) throw new Error(what + ' is not supported by this Office version (needs ' + set + ' ' + ver + ').');
  }
  function isArray(v) { return Object.prototype.toString.call(v) === '[object Array]'; }
  // rows[][] -> rectangular array; accepts a JSON string, a flat list (becomes one column) or a real 2D array
  function grid(v, asText) {
    if (typeof v === 'string') { try { v = JSON.parse(v); } catch (e) { throw new Error('rows/values must be a 2D array like [["a","b"],["c","d"]].'); } }
    if (!isArray(v) || !v.length) throw new Error('rows/values must be a non-empty 2D array.');
    var rows = v.map(function (r) { return isArray(r) ? r : [r]; });
    var w = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    if (!w) throw new Error('rows/values has no columns.');
    return rows.map(function (r) {
      var o = [];
      for (var i = 0; i < w; i++) {
        var c = i < r.length ? r[i] : '';
        if (c === null || c === undefined) c = '';
        o.push(asText || typeof c === 'object' ? String(c) : c);
      }
      return o;
    });
  }
  function commonGetSelection() {
    return new Promise(function (resolve) {
      try {
        Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, function (r) {
          resolve(r.status === Office.AsyncResultStatus.Succeeded ? String(r.value || '') : '');
        });
      } catch (e) { resolve(''); }
    });
  }
  function commonInsert(text) {
    return new Promise(function (resolve, reject) {
      Office.context.document.setSelectedDataAsync(String(text), { coercionType: Office.CoercionType.Text }, function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(); else reject(new Error(r.error && r.error.message || 'insert failed'));
      });
    });
  }

  // shared parameter descriptions
  var P_COLOR = { type: 'string', description: 'Color as #RRGGBB or an English color name. Only when a color was asked for.' };
  function P_BOOL(d) { return { type: 'boolean', description: d }; }

  // ================================================================== WORD
  var W_ALIGN = { left: 'Left', center: 'Centered', centered: 'Centered', right: 'Right', justify: 'Justified', justified: 'Justified',
    'يسار': 'Left', 'وسط': 'Centered', 'توسيط': 'Centered', 'يمين': 'Right', 'ضبط': 'Justified' };
  var W_STYLE = { normal: 'Normal', heading1: 'Heading1', heading2: 'Heading2', heading3: 'Heading3', title: 'Title', subtitle: 'Subtitle', quote: 'Quote' };

  function applyFont(font, a, underlineOn) {
    var n = 0;
    if (has(a.color)) { font.color = color(a.color); n++; }
    if (has(a.bold)) { font.bold = bool(a.bold); n++; }
    if (has(a.italic)) { font.italic = bool(a.italic); n++; }
    if (has(a.underline)) { font.underline = bool(a.underline) ? underlineOn : 'None'; n++; }
    if (has(a.size)) { font.size = num(a.size, 'size'); n++; }
    if (has(a.font)) { font.name = String(a.font); n++; }
    return n;
  }

  var word = {
    read_document: {
      label: function (a) { return a.scope === 'selection' ? t('tool.readSel') : t('tool.readDoc'); },
      schema: {
        description: 'Read the text of the open Word document (or only the selected text). Use it when the [Context] does not show enough.',
        parameters: { type: 'object', properties: {
          scope: { type: 'string', 'enum': ['document', 'selection'], description: 'document = whole document (default); selection = the text the user selected.' },
          start: { type: 'integer', description: 'Character offset to start reading from, to continue a long document (default 0).' }
        } }
      },
      run: function (a) {
        return Word.run(function (ctx) {
          var sel = a.scope === 'selection', note = '';
          var target = sel ? ctx.document.getSelection() : ctx.document.body;
          target.load('text');
          return ctx.sync().then(function () {
            var text = target.text || '';
            if (sel && !text.replace(/\s+/g, '')) {       // nothing selected: give the whole document instead of a dead end
              sel = false; note = 'Nothing is selected, so this is the whole document. ';
              target = ctx.document.body; target.load('text');
              return ctx.sync().then(function () { return target.text || ''; });
            }
            return text;
          }).then(function (text) {
            if (!text.replace(/\s+/g, '')) return 'The document is empty.';
            var start = has(a.start) ? Math.max(0, Math.round(num(a.start, 'start'))) : 0;
            if (start >= text.length) return 'start is past the end: the text has ' + text.length + ' characters.';
            var part = text.slice(start), max = M.tools.readLimit || MAX;      // how much one read returns follows the "Document context" setting
            var more = part.length > max ? '\n[To read on, call read_document with start=' + (start + max) + ']' : '';
            return note + (sel ? 'Selected text' : 'Document text') + ' (' + text.length + ' characters' + (start ? ', from ' + start : '') + '):\n' + cap(part, max) + more;
          });
        });
      }
    },

    format_text: {
      mutates: true,
      label: function (a) {
        var s = a.scope || (has(a.match) ? 'match' : 'document');
        return s === 'selection' ? t('tool.fmtSel') : s === 'match' ? t('tool.fmtMatch', a.match) : t('tool.fmtDoc');
      },
      schema: {
        description: 'Change formatting in the Word document: font color, highlight, bold, italic, underline, size, font name, paragraph alignment or style. To format one word or phrase use scope "match". Highlight (background marker) is not the same as color (font color).',
        parameters: {
          type: 'object',
          properties: {
            scope: { type: 'string', 'enum': ['document', 'selection', 'match'], description: 'document = all text; selection = the selected text; match = every occurrence of the text given in "match". Default: match if "match" is given, else document.' },
            match: { type: 'string', description: 'The word or phrase to format when scope is "match" (max 255 characters).' },
            color: P_COLOR,
            highlight: { type: 'string', description: 'Highlight / marker color behind the text, as #RRGGBB or name; "none" removes it.' },
            bold: P_BOOL('true = bold, false = not bold.'),
            italic: P_BOOL('true = italic, false = not italic.'),
            underline: P_BOOL('true = underlined, false = not underlined.'),
            size: { type: 'number', description: 'Font size in points.' },
            font: { type: 'string', description: 'Font name.' },
            align: { type: 'string', 'enum': ['left', 'center', 'right', 'justify'], description: 'Paragraph alignment.' },
            style: { type: 'string', 'enum': ['normal', 'heading1', 'heading2', 'heading3', 'title', 'subtitle', 'quote'], description: 'Built-in paragraph style.' }
          }
        }
      },
      run: function (a) {
        return Word.run(function (ctx) {
          var scope = a.scope || (has(a.match) ? 'match' : 'document');
          var align, style, targets, where;
          if (has(a.align)) { align = W_ALIGN[norm(a.align)]; if (!align) throw new Error('align must be left, center, right or justify.'); }
          if (has(a.style)) { style = W_STYLE[norm(a.style)]; if (!style) throw new Error('Unknown style "' + a.style + '".'); need('WordApi', '1.3', 'Applying styles'); }

          var ready;
          if (scope === 'match') {
            if (!has(a.match)) throw new Error('"match" is required when scope is "match".');
            if (String(a.match).length > 255) throw new Error('"match" is longer than 255 characters.');
            var found = ctx.document.body.search(String(a.match), { matchCase: false });
            found.load('items');
            ready = ctx.sync().then(function () {
              if (!found.items.length) return 'No occurrence of "' + a.match + '" was found. Nothing changed.';
              targets = found.items; where = found.items.length + ' occurrence(s) of "' + a.match + '"';
            });
          } else if (scope === 'selection') {
            var sel = ctx.document.getSelection();
            sel.load('text');
            ready = ctx.sync().then(function () {
              if (!(sel.text || '').length) return 'Nothing is selected. Nothing changed. Use scope "document" or "match" instead, or ask the user to select text.';
              targets = [sel]; where = 'the selected text';
            });
          } else {
            targets = [ctx.document.body]; where = 'the whole document';
            ready = Promise.resolve();
          }

          return ready.then(function (stop) {
            if (stop) return stop;
            var changed = 0;
            targets.forEach(function (target) {
              changed = applyFont(target.font, a, 'Single');
              if (has(a.highlight)) { target.font.highlightColor = isNone(a.highlight) ? null : color(a.highlight); changed++; }
            });
            var next = Promise.resolve();
            if (align || style) {
              if (scope !== 'document') need('WordApi', '1.3', 'Paragraph formatting of a selection');
              var lists = targets.map(function (target) { var ps = target.paragraphs; ps.load('items'); return ps; });
              next = ctx.sync().then(function () {
                lists.forEach(function (ps) {
                  ps.items.forEach(function (p) {
                    if (style) p.styleBuiltIn = style;
                    if (align) p.alignment = align;
                  });
                });
              });
              changed++;
            }
            if (!changed) throw new Error('No formatting property was given (color, bold, size, align, …).');
            return next.then(function () { return ctx.sync(); }).then(function () {
              return 'Done: formatting applied to ' + where + '.';
            });
          });
        });
      }
    },

    replace_text: {
      mutates: true,
      label: function (a) { return t('tool.replace', a.find, has(a.replace) ? a.replace : ''); },
      schema: {
        description: 'Find a text in the Word document and replace every occurrence. An empty "replace" deletes the text.',
        parameters: {
          type: 'object',
          properties: {
            find: { type: 'string', description: 'Exact text to find (max 255 characters).' },
            replace: { type: 'string', description: 'Replacement text.' },
            match_case: P_BOOL('Case-sensitive search (default false).'),
            whole_word: P_BOOL('Match whole words only (default false).')
          },
          required: ['find', 'replace']
        }
      },
      run: function (a) {
        return Word.run(function (ctx) {
          if (!has(a.find)) throw new Error('"find" is required.');
          if (String(a.find).length > 255) throw new Error('"find" is longer than 255 characters. Search for a shorter part.');
          var rep = has(a.replace) ? String(a.replace) : '';
          var found = ctx.document.body.search(String(a.find), { matchCase: has(a.match_case) && bool(a.match_case), matchWholeWord: has(a.whole_word) && bool(a.whole_word) });
          found.load('items');
          return ctx.sync().then(function () {
            var n = found.items.length;
            if (!n) return 'No occurrence of "' + a.find + '" was found. Nothing changed.';
            for (var i = n - 1; i >= 0; i--) { if (rep) found.items[i].insertText(rep, 'Replace'); else found.items[i]['delete'](); }
            return ctx.sync().then(function () { return 'Done: replaced ' + n + ' occurrence(s).'; });
          });
        });
      }
    },

    insert_text: {
      mutates: true,
      label: function (a) {
        var m = { replace_selection: t('tool.insAtSel'), after_selection: t('tool.insAfterSel'), document_start: t('tool.insStart'), document_end: t('tool.insEnd') };
        return m[a.location] || m.document_end;
      },
      schema: {
        description: 'Write text into the Word document. Use line breaks (\\n) to separate paragraphs.',
        parameters: {
          type: 'object',
          properties: {
            text: { type: 'string', description: 'The text to insert.' },
            location: { type: 'string', 'enum': ['document_end', 'document_start', 'replace_selection', 'after_selection'], description: 'Where to insert (default document_end). replace_selection overwrites the selected text (or inserts at the cursor).' },
            style: { type: 'string', 'enum': ['normal', 'heading1', 'heading2', 'heading3', 'title', 'subtitle', 'quote'], description: 'Paragraph style for text inserted at document_start/document_end.' }
          },
          required: ['text']
        }
      },
      run: function (a) {
        return Word.run(function (ctx) {
          if (!has(a.text)) throw new Error('"text" is required.');
          var text = String(a.text).replace(/\r\n?/g, '\n'), loc = a.location || 'document_end', style;
          if (has(a.style)) { style = W_STYLE[norm(a.style)]; if (!style) throw new Error('Unknown style "' + a.style + '".'); need('WordApi', '1.3', 'Applying styles'); }
          var body = ctx.document.body, lines = text.split('\n');
          if (loc === 'replace_selection') ctx.document.getSelection().insertText(text, 'Replace');
          else if (loc === 'after_selection') ctx.document.getSelection().insertText(text, 'After');
          else if (loc === 'document_start') {
            for (var i = lines.length - 1; i >= 0; i--) { var p = body.insertParagraph(lines[i], 'Start'); if (style) p.styleBuiltIn = style; }
          } else if (loc === 'document_end') {
            lines.forEach(function (ln) { var q = body.insertParagraph(ln, 'End'); if (style) q.styleBuiltIn = style; });
          } else throw new Error('Unknown location "' + loc + '".');
          return ctx.sync().then(function () { return 'Done: inserted ' + text.length + ' characters (' + loc + ').'; });
        });
      }
    },

    insert_table: {
      mutates: true,
      label: function () { return t('tool.table'); },
      schema: {
        description: 'Insert a table into the Word document.',
        parameters: {
          type: 'object',
          properties: {
            rows: { type: 'array', items: { type: 'array', items: { type: 'string' } }, description: 'Table cells as a 2D array, one inner array per row, e.g. [["Name","Age"],["Ali","30"]].' },
            header: P_BOOL('true if the first row is a header row (default true).'),
            location: { type: 'string', 'enum': ['document_end', 'document_start', 'after_selection'], description: 'Where to insert (default document_end).' }
          },
          required: ['rows']
        }
      },
      run: function (a) {
        return Word.run(function (ctx) {
          need('WordApi', '1.3', 'Inserting tables');
          var values = grid(a.rows, true), loc = a.location || 'document_end', table;
          if (loc === 'after_selection') table = ctx.document.getSelection().paragraphs.getLast().insertTable(values.length, values[0].length, 'After', values);
          else table = ctx.document.body.insertTable(values.length, values[0].length, loc === 'document_start' ? 'Start' : 'End', values);
          table.styleBuiltIn = 'GridTable4_Accent1';
          table.headerRowCount = (!has(a.header) || bool(a.header)) ? 1 : 0;
          return ctx.sync().then(function () {
            return 'Done: inserted a table of ' + values.length + ' rows × ' + values[0].length + ' columns (' + loc + ').';
          });
        });
      }
    },

    rewrite_document: {
      mutates: true,
      label: function (a) { return t('tool.rewriteDoc', String(a.text || '').length); },
      schema: {
        description: 'Replace the ENTIRE text of the Word document with a new version. Use it when asked to rewrite, clean up, de-duplicate or restructure the whole document. First read all of it with read_document. Give the complete new text: one paragraph per line; start a line with "# " for a main heading and "## " for a sub-heading.',
        parameters: { type: 'object', properties: { text: { type: 'string', description: 'The complete new text of the document.' } }, required: ['text'] }
      },
      run: function (a) {
        return Word.run(function (ctx) {
          if (!has(a.text) || !String(a.text).replace(/\s+/g, '')) throw new Error('"text" is required and must hold the complete new document.');
          var lines = String(a.text).replace(/\r\n?/g, '\n').replace(/\n{3,}/g, '\n\n').split('\n');
          var body = ctx.document.body, styled = supports('WordApi', '1.3'), HEAD = ['Heading1', 'Heading2', 'Heading3'];
          body.load('text');
          return ctx.sync().then(function () {
            var before = (body.text || '').length;
            body.clear();
            lines.forEach(function (ln, i) {
              var m = /^(#{1,3})\s+(.*)$/.exec(ln), text = m ? m[2] : ln, p;
              // the cleared body still holds one empty paragraph: reuse it for the first line
              if (i === 0 && styled) { p = body.paragraphs.getFirst(); p.insertText(text, 'Replace'); }
              else p = body.insertParagraph(text, 'End');
              if (styled) p.styleBuiltIn = m ? HEAD[m[1].length - 1] : 'Normal';
            });
            return ctx.sync().then(function () {
              return 'Done: replaced the whole document (' + before + ' characters before, ' + String(a.text).length + ' now, ' + lines.length + ' paragraphs).';
            });
          });
        });
      }
    },

    read_comments: {
      requires: ['WordApi', '1.4'],
      label: function () { return t('tool.cmRead'); },
      schema: {
        description: 'List the review comments of the Word document: number, author, open or resolved, the text commented on, and what the comment says.',
        parameters: { type: 'object', properties: {} }
      },
      run: function () {
        return Word.run(function (ctx) {
          var list = ctx.document.body.getComments(), ranges;
          list.load('items/content,items/authorName,items/resolved');
          return ctx.sync().then(function () {
            if (!list.items.length) return 'The document has no comments.';
            ranges = list.items.map(function (c) { var r = c.getRange(); r.load('text'); return r; });
            return ctx.sync().then(function () {
              var lines = list.items.map(function (c, i) {
                return (i + 1) + '. [' + (c.resolved ? 'resolved' : 'open') + '] ' + c.authorName + ' on "' + String(ranges[i].text || '').slice(0, 160) + '": ' + String(c.content || '').slice(0, 400);
              });
              return list.items.length + ' comment(s):\n' + cap(lines.join('\n'));
            });
          });
        });
      }
    },

    reply_comment: {
      requires: ['WordApi', '1.4'],
      mutates: true,
      label: function (a) { return t('tool.cmReply', a.comment); },
      schema: {
        description: 'Reply inside a comment thread of the Word document, e.g. to say what was changed and why. Use the number from read_comments.',
        parameters: {
          type: 'object',
          properties: {
            comment: { type: 'integer', description: 'Comment number from read_comments (1 = first).' },
            text: { type: 'string', description: 'The reply.' },
            resolve: P_BOOL('true = also mark the comment thread as resolved.')
          },
          required: ['comment', 'text']
        }
      },
      run: function (a) {
        return Word.run(function (ctx) {
          if (!has(a.text)) throw new Error('"text" is required.');
          var n = Math.round(num(a.comment, 'comment')), list = ctx.document.body.getComments();
          list.load('items');
          return ctx.sync().then(function () {
            if (n < 1 || n > list.items.length) throw new Error('Comment ' + n + ' does not exist; the document has ' + list.items.length + ' comment(s).');
            list.items[n - 1].reply(String(a.text));
            if (has(a.resolve) && bool(a.resolve)) list.items[n - 1].resolved = true;
            return ctx.sync();
          }).then(function () { return 'Done: replied to comment ' + n + (has(a.resolve) && bool(a.resolve) ? ' and resolved it.' : '.'); });
        });
      }
    },

    add_comment: {
      requires: ['WordApi', '1.4'],
      mutates: true,
      label: function (a) { return has(a.match) ? t('tool.cmAddOn', a.match) : t('tool.cmAdd'); },
      schema: {
        description: 'Attach a review comment to a text in the Word document (to the first occurrence of "match", or to the selection).',
        parameters: {
          type: 'object',
          properties: {
            text: { type: 'string', description: 'The comment.' },
            match: { type: 'string', description: 'The text to comment on. Omit to comment on the selected text.' }
          },
          required: ['text']
        }
      },
      run: function (a) {
        return Word.run(function (ctx) {
          if (!has(a.text)) throw new Error('"text" is required.');
          if (!has(a.match)) {
            ctx.document.getSelection().insertComment(String(a.text));
            return ctx.sync().then(function () { return 'Done: commented on the selection.'; });
          }
          var found = ctx.document.body.search(String(a.match).slice(0, 255), { matchCase: false });
          found.load('items');
          return ctx.sync().then(function () {
            if (!found.items.length) return 'No occurrence of "' + a.match + '" was found. Nothing changed.';
            found.items[0].insertComment(String(a.text));
            return ctx.sync().then(function () { return 'Done: commented on "' + a.match + '".'; });
          });
        });
      }
    }
  };

  // Records an edit as a tracked change, so the user can accept or reject it on Word's Review tab.
  // Turns tracking on for the edit only and puts the user's own setting back afterwards.
  function wordTracked(runEdit) {
    var before = null;
    return Word.run(function (ctx) {
      var doc = ctx.document;
      doc.load('changeTrackingMode');
      return ctx.sync().then(function () {
        before = doc.changeTrackingMode;
        if (before === 'TrackAll') return;
        doc.changeTrackingMode = 'TrackAll';
        return ctx.sync();
      });
    }).then(function () { return true; }, function () { return false; }).then(function (tracking) {
      // Whatever the edit does, succeed or fail, the user's own tracking setting comes back.
      function restore() {
        if (!tracking || before === 'TrackAll') return Promise.resolve();
        return Word.run(function (ctx) {
          ctx.document.changeTrackingMode = before || 'Off';
          return ctx.sync();
        }).then(null, function () {});
      }
      return runEdit().then(function (text) {
        var note = tracking && /^Done/.test(text) ? ' Recorded as a tracked change: the user can accept or reject it on the Review tab.' : '';
        return restore().then(function () { return text + note; });
      }, function (e) {
        return restore().then(function () { throw e; });
      });
    });
  }

  function wordSnapshot(limit) {
    return Word.run(function (ctx) {
      var body = ctx.document.body;
      body.load('text');
      return ctx.sync().then(function () {
        var text = body.text || '';
        return {
          kind: 'document',
          summary: 'Open Word document: ' + text.length + ' characters.' + (text.replace(/\s+/g, '') ? '' : ' It is empty.'),
          label: 'Beginning of the document', text: text.slice(0, limit), truncated: text.length > limit
        };
      });
    });
  }

  // ================================================================= EXCEL
  var X_ALIGN = { left: 'Left', center: 'Center', centre: 'Center', right: 'Right', 'يسار': 'Left', 'وسط': 'Center', 'توسيط': 'Center', 'يمين': 'Right' };
  var X_CHART = { column: 'ColumnClustered', bar: 'BarClustered', line: 'Line', pie: 'Pie', area: 'Area', scatter: 'XYScatter', doughnut: 'Doughnut' };
  function P_ADDR(extra) { return { type: 'string', description: 'A1-style address such as "A1:C10" or "Sheet2!B2" (default sheet: the active one). "selection" = the selected cells; "used" = all used cells. ' + (extra || '') }; }

  function colName(i) { var s = ''; for (i = i + 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; }
  function xlRange(ctx, address, dflt) {
    var wb = ctx.workbook, a = String(has(address) ? address : dflt).replace(/^\s+|\s+$/g, '');
    if (/^(selection|selected|التحديد|المحدد)$/i.test(a)) return wb.getSelectedRange();
    var sheet, i = a.lastIndexOf('!');
    if (i > 0) { sheet = wb.worksheets.getItem(a.slice(0, i).replace(/^'|'$/g, '')); a = a.slice(i + 1).replace(/^\s+|\s+$/g, ''); }
    else sheet = wb.worksheets.getActiveWorksheet();
    if (/^(used|all|الكل)$/i.test(a)) return sheet.getUsedRange();
    return sheet.getRange(a.replace(/\$/g, ''));
  }
  function tsv(range, values) {
    var head = '\t' + values[0].map(function (_, c) { return colName(range.columnIndex + c); }).join('\t');
    var lines = values.map(function (row, i) { return (range.rowIndex + i + 1) + '\t' + row.join('\t'); });
    return head + '\n' + lines.join('\n');
  }

  // The cell references a formula uses, e.g. "=SUM(B2:B9)*Rates!C1" -> ["B2:B9", "Rates!C1"].
  // Parsed from the text, so it works on every Excel version. Names and table columns are not resolved.
  function formulaRefs(formula) {
    var s = String(formula).replace(/"[^"]*"/g, '""'), out = [], m;
    var re = /((?:'[^']+'|[A-Za-z_][\w.]*)!)?\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?/g;
    while ((m = re.exec(s))) {
      var before = m.index > 0 ? s.charAt(m.index - 1) : '', after = s.charAt(re.lastIndex);
      if (!m[1] && /[A-Za-z0-9_.]/.test(before)) continue;        // inside a longer name
      if (after === '(' || /[A-Za-z0-9_]/.test(after)) continue;   // a function such as LOG10(
      var ref = m[0].replace(/\$/g, '');
      if (out.indexOf(ref) < 0) out.push(ref);
    }
    return out;
  }

  var excel = {
    read_range: {
      label: function (a) { return t('tool.xlRead', has(a.address) ? a.address : t('tool.xlUsed')); },
      schema: {
        description: 'Read cell values from the Excel workbook. Without an address it reads the used range of the active sheet.',
        parameters: { type: 'object', properties: { address: P_ADDR('Omit to read all used cells of the active sheet.') } }
      },
      run: function (a) {
        return Excel.run(function (ctx) {
          var r = xlRange(ctx, a.address, 'used');
          r.load('address,rowCount,columnCount,rowIndex,columnIndex');
          return ctx.sync().then(function () {
            var rows = Math.min(r.rowCount, 60), cols = Math.min(r.columnCount, 20);
            var part = r.getCell(0, 0).getBoundingRect(r.getCell(rows - 1, cols - 1));
            part.load('values');
            return ctx.sync().then(function () {
              var note = (rows < r.rowCount || cols < r.columnCount) ? '\n[showing the first ' + rows + ' rows × ' + cols + ' columns only]' : '';
              return 'Range ' + r.address + ' (' + r.rowCount + ' rows × ' + r.columnCount + ' columns), tab-separated, first column is the row number:\n' + cap(tsv(r, part.values)) + note;
            });
          });
        });
      }
    },

    write_range: {
      mutates: true,
      label: function (a) { return t('tool.xlWrite', a.address || 'A1'); },
      schema: {
        description: 'Write values or formulas into the Excel workbook, starting at a top-left cell. Formulas start with "=" and use English function names, e.g. "=SUM(B2:B10)". To change an assumption, write the new number into its input cell: cells holding formulas are protected from being overwritten by plain values.',
        parameters: {
          type: 'object',
          properties: {
            address: P_ADDR('The top-left cell where writing starts, e.g. "A1".'),
            values: { type: 'array', items: { type: 'array', items: {} }, description: '2D array, one inner array per row, e.g. [["Item","Price"],["Pen",2.5],["Total","=SUM(B2:B2)"]].' },
            replace_formulas: P_BOOL('true = allow a plain value to replace an existing formula (default false).')
          },
          required: ['address', 'values']
        }
      },
      run: function (a) {
        return Excel.run(function (ctx) {
          var v = grid(a.values, false);
          var start = xlRange(ctx, a.address, 'selection').getCell(0, 0);
          var target = start.getBoundingRect(start.getCell(v.length - 1, v[0].length - 1));
          var formula = v.some(function (r) { return r.some(function (c) { return typeof c === 'string' && c.charAt(0) === '='; }); });
          var allow = has(a.replace_formulas) && bool(a.replace_formulas);
          target.load('address,formulas,rowIndex,columnIndex');
          return ctx.sync().then(function () {
            // Do not let a number silently replace a formula: that breaks the model's links.
            if (!allow) {
              for (var i = 0; i < v.length; i++) for (var j = 0; j < v[0].length; j++) {
                var old = target.formulas[i] ? target.formulas[i][j] : '', now = v[i][j];
                if (typeof old === 'string' && old.charAt(0) === '=' && !(typeof now === 'string' && now.charAt(0) === '=')) {
                  throw new Error('Cell ' + colName(target.columnIndex + j) + (target.rowIndex + i + 1) + ' holds the formula ' + old + '. Writing a plain value there would break the calculation. Change the input cells it uses instead (trace_cells shows them), or pass "replace_formulas": true if replacing it is really intended.');
                }
              }
            }
            if (formula) target.formulas = v; else target.values = v;
            return ctx.sync();
          }).then(function () {
            return 'Done: wrote ' + v.length + ' rows × ' + v[0].length + ' columns to ' + target.address + '.';
          });
        });
      }
    },

    format_range: {
      mutates: true,
      label: function (a) { return t('tool.xlFormat', has(a.address) ? a.address : t('tool.xlSelected')); },
      schema: {
        description: 'Format cells in the Excel workbook: fill color, font color, bold, italic, font size, number format, alignment, auto-fit column width.',
        parameters: {
          type: 'object',
          properties: {
            address: P_ADDR('Omit to format the selected cells.'),
            fill: { type: 'string', description: 'Cell background color as #RRGGBB or name; "none" clears it.' },
            color: P_COLOR,
            bold: P_BOOL('true = bold.'),
            italic: P_BOOL('true = italic.'),
            size: { type: 'number', description: 'Font size in points.' },
            font: { type: 'string', description: 'Font name.' },
            number_format: { type: 'string', description: 'Excel number format code, e.g. "0.00", "#,##0", "0%", "yyyy-mm-dd".' },
            align: { type: 'string', 'enum': ['left', 'center', 'right'], description: 'Horizontal alignment.' },
            autofit: P_BOOL('true = auto-fit the column widths to the content.')
          }
        }
      },
      run: function (a) {
        return Excel.run(function (ctx) {
          var r = xlRange(ctx, a.address, 'selection'), n, align;
          if (has(a.align)) { align = X_ALIGN[norm(a.align)]; if (!align) throw new Error('align must be left, center or right.'); }
          r.load('address,rowCount,columnCount');
          return ctx.sync().then(function () {
            n = applyFont(r.format.font, a, 'Single');
            if (has(a.fill)) { if (isNone(a.fill)) r.format.fill.clear(); else r.format.fill.color = color(a.fill); n++; }
            if (align) { r.format.horizontalAlignment = align; n++; }
            if (has(a.number_format)) {
              if (r.rowCount * r.columnCount > 200000) throw new Error('Range too large for number_format; give a smaller address.');
              var f = [];
              for (var i = 0; i < r.rowCount; i++) { var row = []; for (var j = 0; j < r.columnCount; j++) row.push(String(a.number_format)); f.push(row); }
              r.numberFormat = f; n++;
            }
            if (has(a.autofit) && bool(a.autofit)) { need('ExcelApi', '1.2', 'Auto-fit'); r.format.autofitColumns(); n++; }
            if (!n) throw new Error('No formatting property was given (fill, color, bold, number_format, …).');
            return ctx.sync();
          }).then(function () { return 'Done: formatting applied to ' + r.address + '.'; });
        });
      }
    },

    create_table: {
      mutates: true,
      label: function (a) { return t('tool.xlTable', has(a.address) ? a.address : t('tool.xlSelected')); },
      schema: {
        description: 'Turn a cell range of the Excel workbook into an Excel table (with filter buttons and banded rows).',
        parameters: {
          type: 'object',
          properties: {
            address: P_ADDR('Omit to use the selected cells.'),
            has_headers: P_BOOL('true if the first row contains column headers (default true).')
          }
        }
      },
      run: function (a) {
        return Excel.run(function (ctx) {
          var r = xlRange(ctx, a.address, 'selection');
          var table = r.worksheet.tables.add(r, !has(a.has_headers) || bool(a.has_headers));
          table.load('name');
          r.load('address');
          return ctx.sync().then(function () { return 'Done: created table "' + table.name + '" on ' + r.address + '.'; });
        });
      }
    },

    trace_cells: {
      label: function (a) { return t('tool.xlTrace', has(a.address) ? a.address : t('tool.xlSelected')); },
      schema: {
        description: 'Explain where numbers come from: for each cell, its value, its formula, and the cells that formula uses with their values (two levels deep). Use it to explain a formula or trace the source of a number, and name the cells in your answer (e.g. B2).',
        parameters: { type: 'object', properties: { address: P_ADDR('The cell or small range to trace. Omit for the selected cells.') } }
      },
      run: function (a) {
        return Excel.run(function (ctx) {
          var r = xlRange(ctx, a.address, 'selection');
          r.load('address,rowCount,columnCount,rowIndex,columnIndex');
          return ctx.sync().then(function () {
            var rows = Math.min(r.rowCount, 8), cols = Math.min(r.columnCount, 4);
            var part = r.getCell(0, 0).getBoundingRect(r.getCell(rows - 1, cols - 1));
            part.load('formulas,values');
            return ctx.sync().then(function () {
              var sheet = String(r.address).indexOf('!') > 0 ? String(r.address).split('!')[0] : '', out = [], wanted = [], seen = {};
              for (var i = 0; i < rows; i++) for (var j = 0; j < cols; j++) {
                var f = part.formulas[i] ? part.formulas[i][j] : '', v = part.values[i] ? part.values[i][j] : '';
                var name = colName(r.columnIndex + j) + (r.rowIndex + i + 1);
                if (!has(f) && !has(v)) continue;
                var isF = typeof f === 'string' && f.charAt(0) === '=';
                out.push({ name: name, value: v, formula: isF ? f : '', refs: isF ? formulaRefs(f) : [] });
              }
              out.forEach(function (c) { c.refs.forEach(function (ref) { if (!seen[ref] && wanted.length < 12) { seen[ref] = true; wanted.push(ref); } }); });
              var loaded = wanted.map(function (ref) {
                var target = xlRange(ctx, ref.indexOf('!') > 0 || !sheet ? ref : sheet + '!' + ref, 'selection').getCell(0, 0);
                target.load('formulas,values');
                return target;
              });
              return ctx.sync().then(function () {
                var info = {};
                wanted.forEach(function (ref, k) {
                  var f = loaded[k].formulas[0][0], v = loaded[k].values[0][0];
                  if (ref.indexOf(':') > 0) info[ref] = ref + '   (a range; its first cell holds ' + v + ')';
                  else info[ref] = ref + ' = ' + v + (typeof f === 'string' && f.charAt(0) === '=' ? '   (formula ' + f + ')' : '   (typed-in value)');
                });
                if (!out.length) return 'The cells ' + r.address + ' are empty.';
                var lines = [];
                out.forEach(function (c) {
                  lines.push(c.name + ' = ' + c.value + (c.formula ? '   formula: ' + c.formula : '   (typed-in value, no formula)'));
                  c.refs.forEach(function (ref) { lines.push('    uses ' + (info[ref] || ref)); });
                });
                return 'Trace of ' + r.address + ':\n' + cap(lines.join('\n'));
              });
            });
          });
        });
      }
    },

    find_errors: {
      label: function () { return t('tool.xlErrors'); },
      schema: {
        description: 'Find the cells of the active sheet that show an error (#DIV/0!, #REF!, #VALUE!, #NAME?, #N/A ...) and return each with its formula, so it can be corrected with write_range.',
        parameters: { type: 'object', properties: {} }
      },
      run: function () {
        return Excel.run(function (ctx) {
          var r = ctx.workbook.worksheets.getActiveWorksheet().getUsedRange();
          r.load('address,rowCount,columnCount,rowIndex,columnIndex');
          return ctx.sync().then(function () {
            var rows = Math.min(r.rowCount, 500), cols = Math.min(r.columnCount, 40);
            var part = r.getCell(0, 0).getBoundingRect(r.getCell(rows - 1, cols - 1));
            part.load('formulas,values');
            return ctx.sync().then(function () {
              var found = [];
              for (var i = 0; i < rows && found.length < 40; i++) for (var j = 0; j < cols; j++) {
                var v = part.values[i] ? part.values[i][j] : '';
                if (typeof v === 'string' && /^#(DIV\/0!|REF!|VALUE!|NAME\?|N\/A|NUM!|NULL!|SPILL!|CALC!)/.test(v)) {
                  found.push(colName(r.columnIndex + j) + (r.rowIndex + i + 1) + ' shows ' + v + '   formula: ' + (part.formulas[i] ? part.formulas[i][j] : ''));
                }
              }
              return found.length ? found.length + ' cell(s) with errors:\n' + found.join('\n') : 'No cells with errors were found in ' + r.address + '.';
            });
          });
        });
      }
    },

    create_pivot_table: {
      requires: ['ExcelApi', '1.8'],
      mutates: true,
      label: function (a) { return t('tool.xlPivot', has(a.source) ? a.source : t('tool.xlUsed')); },
      schema: {
        description: 'Create a PivotTable on a new sheet that summarises a data range (which must have a header row). Field names are the header texts.',
        parameters: {
          type: 'object',
          properties: {
            source: P_ADDR('The data range including its header row. Omit for all used cells.'),
            rows: { type: 'array', items: { type: 'string' }, description: 'Header names to group by as rows, e.g. ["Region"].' },
            values: { type: 'array', items: { type: 'string' }, description: 'Header names to sum, e.g. ["Sales"].' },
            columns: { type: 'array', items: { type: 'string' }, description: 'Optional header names to group by as columns.' }
          },
          required: ['rows', 'values']
        }
      },
      run: function (a) {
        return Excel.run(function (ctx) {
          function names(v, what) {
            if (typeof v === 'string') v = [v];
            if (!isArray(v)) v = [];
            v = v.filter(function (x) { return has(x); }).map(String);
            if (!v.length && what) throw new Error('"' + what + '" needs at least one header name.');
            return v;
          }
          var rowsF = names(a.rows, 'rows'), valuesF = names(a.values, 'values'), colsF = names(a.columns);
          var src = xlRange(ctx, a.source, 'used');
          var sheet = ctx.workbook.worksheets.add();
          var pivot = sheet.pivotTables.add('MidadPivot' + String(new Date().getTime()).slice(-6), src, sheet.getRange('A3'));
          rowsF.forEach(function (f) { pivot.rowHierarchies.add(pivot.hierarchies.getItem(f)); });
          colsF.forEach(function (f) { pivot.columnHierarchies.add(pivot.hierarchies.getItem(f)); });
          valuesF.forEach(function (f) { pivot.dataHierarchies.add(pivot.hierarchies.getItem(f)); });
          sheet.activate();
          sheet.load('name');
          return ctx.sync().then(function () {
            return 'Done: created a PivotTable on the new sheet "' + sheet.name + '" (rows: ' + rowsF.join(', ') + '; values: ' + valuesF.join(', ') + (colsF.length ? '; columns: ' + colsF.join(', ') : '') + ').';
          });
        });
      }
    },
    add_chart: {
      mutates: true,
      label: function (a) { return t('tool.xlChart', a.type || 'column'); },
      schema: {
        description: 'Add a chart to the Excel workbook from a data range (the range should include the header row and the label column).',
        parameters: {
          type: 'object',
          properties: {
            address: P_ADDR('The data range. Omit to use the selected cells.'),
            type: { type: 'string', 'enum': ['column', 'bar', 'line', 'pie', 'area', 'scatter', 'doughnut'], description: 'Chart type (default column).' },
            title: { type: 'string', description: 'Chart title.' }
          }
        }
      },
      run: function (a) {
        return Excel.run(function (ctx) {
          var type = X_CHART[norm(has(a.type) ? a.type : 'column')];
          if (!type) throw new Error('Unknown chart type "' + a.type + '".');
          var r = xlRange(ctx, a.address, 'selection');
          var chart = r.worksheet.charts.add(type, r, 'Auto');
          if (has(a.title)) chart.title.text = String(a.title);
          r.load('address');
          return ctx.sync().then(function () { return 'Done: added a ' + (a.type || 'column') + ' chart for ' + r.address + '.'; });
        });
      }
    }
  };

  function excelSnapshot(limit) {
    return Excel.run(function (ctx) {
      var sheet = ctx.workbook.worksheets.getActiveWorksheet(), used = sheet.getUsedRange(), sel = ctx.workbook.getSelectedRange();
      sheet.load('name');
      used.load('address,rowCount,columnCount,rowIndex,columnIndex');
      sel.load('address');
      return ctx.sync().then(function () {
        var rows = Math.min(used.rowCount, 25), cols = Math.min(used.columnCount, 12);
        var part = used.getCell(0, 0).getBoundingRect(used.getCell(rows - 1, cols - 1));
        part.load('values');
        return ctx.sync().then(function () {
          var text = tsv(used, part.values);
          var empty = used.rowCount === 1 && used.columnCount === 1 && !has(part.values[0][0]);
          // Small models miscount ranges: hand them the first row and the next free column ready-made.
          var top = used.rowIndex + 1, lastCol = used.columnIndex + used.columnCount - 1;
          var firstRow = colName(used.columnIndex) + top + ':' + colName(lastCol) + top;
          return {
            kind: 'workbook', rows: used.rowIndex + used.rowCount, cols: used.columnIndex + used.columnCount,
            summary: 'Open Excel workbook. Active sheet: "' + sheet.name + '". Used range: ' + (empty ? 'none (the sheet is empty)' : used.address + ' (' + used.rowCount + ' rows × ' + used.columnCount + ' columns). Its first row (usually the headers) is ' + firstRow + '. The first empty column is ' + colName(lastCol + 1)) + '. Selected cells: ' + sel.address + '.',
            label: 'Top of the used range (tab-separated; first row = column letters, first column = row numbers)',
            text: empty ? '' : text.slice(0, limit),
            truncated: text.length > limit || rows < used.rowCount || cols < used.columnCount
          };
        });
      });
    });
  }

  // ============================================================ POWERPOINT
  // Rich editing needs PowerPointApi 1.4 (text of shapes). Older builds only get selection read / insert.
  var P_SLIDE = { type: 'integer', description: 'Slide number (1 = first slide). Omit or 0 for all slides.' };

  function pptSlides(ctx, n) {
    var slides = ctx.presentation.slides;
    slides.load('items');
    return ctx.sync().then(function () {
      var all = slides.items;
      if (!has(n) || Number(n) === 0) return all.map(function (s, i) { return { slide: s, no: i + 1 }; });
      var k = Math.round(num(n, 'slide'));
      if (k < 1 || k > all.length) throw new Error('Slide ' + k + ' does not exist; the presentation has ' + all.length + ' slide(s).');
      return [{ slide: all[k - 1], no: k }];
    });
  }
  // Shapes that carry text. A shape without a text frame makes sync() fail, so each one is probed on its own.
  function pptTextShapes(ctx, slide) {
    var shapes = slide.shapes, out = [];
    shapes.load('items/name');
    return ctx.sync().then(function () {
      return M.series(shapes.items, function (shape) {
        var tr;
        try { tr = shape.textFrame.textRange; tr.load('text'); } catch (e) { return null; }
        return ctx.sync().then(function () {
          out.push({ shape: shape, range: tr, text: tr.text || '' });
        }, function () { /* picture, line, group… */ });
      });
    }).then(function () { return out; });
  }

  var PPT_SHAPES = { rectangle: 'Rectangle', roundedrectangle: 'RoundRectangle', ellipse: 'Ellipse', circle: 'Ellipse', triangle: 'Triangle',
    diamond: 'Diamond', rightarrow: 'RightArrow', leftarrow: 'LeftArrow', uparrow: 'UpArrow', downarrow: 'DownArrow', arrow: 'RightArrow', star: 'Star5' };

  // The layouts of the presentation's own template: [{ id, name, masterId }]. Empty on Office builds without them.
  function pptLayouts(ctx) {
    if (!supports('PowerPointApi', '1.3')) return Promise.resolve([]);
    var masters = ctx.presentation.slideMasters;
    masters.load('items/id');
    return ctx.sync().then(function () {
      if (!masters.items.length) return [];
      var master = masters.items[0], layouts = master.layouts;
      layouts.load('items/id,items/name');
      return ctx.sync().then(function () {
        return layouts.items.map(function (l) { return { id: l.id, name: String(l.name || ''), masterId: master.id }; });
      });
    }).then(function (list) { return list; }, function () { return []; });
  }
  // Adds one slide with a template layout and fills its placeholders, so the template's fonts and colours
  // apply. Text boxes are only a fallback for layouts without placeholders. Resolves to the slide number.
  function pptAddSlide(ctx, a) {
    var last;
    return (has(a.layout) ? pptLayouts(ctx) : Promise.resolve([])).then(function (layouts) {
      var want = has(a.layout) ? norm(a.layout) : '', pick = null;
      layouts.forEach(function (l) { if (!pick && want && norm(l.name) === want) pick = l; });
      layouts.forEach(function (l) { if (!pick && want && norm(l.name).indexOf(want) >= 0) pick = l; });
      if (pick) ctx.presentation.slides.add({ layoutId: pick.id, slideMasterId: pick.masterId });
      else ctx.presentation.slides.add();
      return ctx.sync();
    }).then(function () { return pptSlides(ctx, 0); }).then(function (list) {
      last = list[list.length - 1];
      return pptTextShapes(ctx, last.slide);
    }).then(function (sh) {
      if (sh.length && has(a.title)) sh[0].range.text = String(a.title);
      else if (has(a.title)) last.slide.shapes.addTextBox(String(a.title), { left: 50, top: 30, width: 620, height: 60 });
      if (has(a.body)) {
        if (sh.length > 1) sh[1].range.text = String(a.body);
        else last.slide.shapes.addTextBox(String(a.body), { left: 50, top: 110, width: 620, height: 300 });
      }
      return ctx.sync();
    }).then(function () { return last.no; });
  }
  // The slide a command should draw on: the numbered one, or the last. Resolves to { slide, no }.
  function pptTarget(ctx, n) {
    return pptSlides(ctx, 0).then(function (all) {
      if (!all.length) throw new Error('The presentation has no slides.');
      if (has(n) && Number(n)) return pptSlides(ctx, n).then(function (one) { return one[0]; });
      return all[all.length - 1];
    });
  }

  var pptBasic = {
    read_selection: {
      label: function () { return t('tool.readSel'); },
      schema: { description: 'Read the text currently selected in the PowerPoint presentation.', parameters: { type: 'object', properties: {} } },
      run: function () {
        return commonGetSelection().then(function (text) {
          return text.replace(/\s+/g, '') ? 'Selected text:\n' + cap(text) : 'Nothing is selected.';
        });
      }
    },
    insert_text: {
      mutates: true,
      label: function () { return t('tool.insAtSel'); },
      schema: {
        description: 'Write text into the PowerPoint presentation at the current selection (replaces the selected text, or types at the cursor inside the selected text box).',
        parameters: { type: 'object', properties: { text: { type: 'string', description: 'The text to insert.' } }, required: ['text'] }
      },
      run: function (a) {
        if (!has(a.text)) throw new Error('"text" is required.');
        return commonInsert(a.text).then(function () { return 'Done: inserted ' + String(a.text).length + ' characters at the selection.'; });
      }
    }
  };

  var pptRich = {
    read_presentation: {
      label: function (a) { return has(a.slide) && Number(a.slide) ? t('tool.pptReadSlide', a.slide) : t('tool.pptRead'); },
      schema: {
        description: 'Read the text of the slides of the PowerPoint presentation (slide numbers and the text of each shape).',
        parameters: { type: 'object', properties: { slide: P_SLIDE } }
      },
      run: function (a) {
        return PowerPoint.run(function (ctx) {
          return pptSlides(ctx, a.slide).then(function (list) {
            return pptOutline(ctx, list, MAX).then(function (text) {
              return 'Presentation text (' + list.length + ' slide(s)):\n' + cap(text);
            });
          });
        });
      }
    },
    format_text: {
      mutates: true,
      label: function (a) { return has(a.slide) && Number(a.slide) ? t('tool.pptFmtSlide', a.slide) : t('tool.pptFmtAll'); },
      schema: {
        description: 'Change the text formatting of slides in the PowerPoint presentation: color, bold, italic, underline, size, font name. Applies to all text of one slide or of all slides.',
        parameters: {
          type: 'object',
          properties: {
            slide: P_SLIDE, color: P_COLOR,
            bold: P_BOOL('true = bold.'), italic: P_BOOL('true = italic.'), underline: P_BOOL('true = underlined.'),
            size: { type: 'number', description: 'Font size in points.' },
            font: { type: 'string', description: 'Font name.' }
          }
        }
      },
      run: function (a) {
        return PowerPoint.run(function (ctx) {
          var count = 0, n = 0, slides = 0;
          return pptSlides(ctx, a.slide).then(function (list) {
            slides = list.length;
            return M.series(list, function (item) {
              return pptTextShapes(ctx, item.slide).then(function (sh) {
                sh.forEach(function (s) { n = applyFont(s.range.font, a, 'Single'); count++; });
              });
            });
          }).then(function () {
            if (count && !n) throw new Error('No formatting property was given (color, bold, size, …).');
            return ctx.sync();
          }).then(function () {
            return count ? 'Done: formatting applied to ' + count + ' text shape(s) on ' + slides + ' slide(s).' : 'No text shapes were found. Nothing changed.';
          });
        });
      }
    },
    replace_text: {
      mutates: true,
      label: function (a) { return t('tool.replace', a.find, has(a.replace) ? a.replace : ''); },
      schema: {
        description: 'Find a text in the slides of the PowerPoint presentation and replace every occurrence (case-sensitive). A shape whose text changes keeps one uniform formatting.',
        parameters: {
          type: 'object',
          properties: { find: { type: 'string', description: 'Exact text to find.' }, replace: { type: 'string', description: 'Replacement text.' }, slide: P_SLIDE },
          required: ['find', 'replace']
        }
      },
      run: function (a) {
        return PowerPoint.run(function (ctx) {
          if (!has(a.find)) throw new Error('"find" is required.');
          var find = String(a.find), rep = has(a.replace) ? String(a.replace) : '', hits = 0;
          return pptSlides(ctx, a.slide).then(function (list) {
            return M.series(list, function (item) {
              return pptTextShapes(ctx, item.slide).then(function (sh) {
                sh.forEach(function (s) {
                  var parts = s.text.split(find);
                  if (parts.length > 1) { s.range.text = parts.join(rep); hits += parts.length - 1; }
                });
              });
            });
          }).then(function () { return ctx.sync(); }).then(function () {
            return hits ? 'Done: replaced ' + hits + ' occurrence(s).' : 'No occurrence of "' + find + '" was found. Nothing changed.';
          });
        });
      }
    },
    add_slide: {
      mutates: true,
      label: function (a) { return has(a.title) ? t('tool.pptAddSlideT', a.title) : t('tool.pptAddSlide'); },
      schema: {
        description: 'Add one new slide at the end of the PowerPoint presentation, using a layout of the presentation\'s own template so fonts and colours match. For several slides use create_slides.',
        parameters: {
          type: 'object',
          properties: {
            title: { type: 'string', description: 'Slide title.' },
            body: { type: 'string', description: 'Slide body text; use line breaks (\\n) between bullet points.' },
            layout: { type: 'string', description: 'Name of a template layout, as listed in [Context] (e.g. "Title and Content"). Omit for the default.' }
          },
          required: ['title']
        }
      },
      run: function (a) {
        return PowerPoint.run(function (ctx) {
          return pptAddSlide(ctx, a).then(function (no) { return 'Done: added slide ' + no + '.'; });
        });
      }
    },
    create_slides: {
      mutates: true,
      label: function (a) { return t('tool.pptCreate', isArray(a.slides) ? a.slides.length : '?'); },
      schema: {
        description: 'Build several slides at once from an outline, at the end of the PowerPoint presentation, using the template\'s layouts. Prefer this to repeated add_slide.',
        parameters: {
          type: 'object',
          properties: {
            slides: { type: 'array', items: { type: 'object' }, description: 'One object per slide: {"title": "...", "body": "point 1\\npoint 2", "layout": "optional layout name"}.' }
          },
          required: ['slides']
        }
      },
      run: function (a) {
        return PowerPoint.run(function (ctx) {
          var list = a.slides;
          if (typeof list === 'string') { try { list = JSON.parse(list); } catch (e) { list = null; } }
          if (!isArray(list) || !list.length) throw new Error('"slides" must be a non-empty array of {"title", "body"} objects.');
          if (list.length > 30) throw new Error('At most 30 slides per command.');
          var numbers = [];
          return M.series(list, function (s) {
            if (typeof s === 'string') s = { title: s };
            return pptAddSlide(ctx, s || {}).then(function (no) { numbers.push(no); });
          }).then(function () { return 'Done: added ' + numbers.length + ' slide(s): ' + numbers[0] + ' to ' + numbers[numbers.length - 1] + '.'; });
        });
      }
    },
    add_shape: {
      mutates: true,
      label: function (a) { return t('tool.pptShape', a.shape || 'rectangle'); },
      schema: {
        description: 'Draw a native PowerPoint shape on a slide, optionally with text inside and a fill colour (for simple diagrams: boxes, circles, arrows).',
        parameters: {
          type: 'object',
          properties: {
            shape: { type: 'string', 'enum': ['rectangle', 'rounded_rectangle', 'ellipse', 'triangle', 'diamond', 'right_arrow', 'left_arrow', 'up_arrow', 'down_arrow', 'star'], description: 'Shape type (default rectangle).' },
            text: { type: 'string', description: 'Text inside the shape.' },
            fill: P_COLOR,
            slide: { type: 'integer', description: 'Slide number (1 = first). Default: the last slide.' },
            left: { type: 'number', description: 'Position from the left edge in points (slide is about 960 wide). Default 100.' },
            top: { type: 'number', description: 'Position from the top in points (slide is about 540 high). Default 150.' },
            width: { type: 'number', description: 'Width in points. Default 200.' },
            height: { type: 'number', description: 'Height in points. Default 100.' }
          }
        }
      },
      run: function (a) {
        return PowerPoint.run(function (ctx) {
          var kind = PPT_SHAPES[norm(has(a.shape) ? a.shape : 'rectangle')];
          if (!kind) throw new Error('Unknown shape "' + a.shape + '".');
          var fill = has(a.fill) ? color(a.fill) : null, target;
          function n(v, d) { return has(v) ? num(v, 'position') : d; }
          return pptTarget(ctx, a.slide).then(function (item) {
            target = item;
            var shape = target.slide.shapes.addGeometricShape(kind, { left: n(a.left, 100), top: n(a.top, 150), width: n(a.width, 200), height: n(a.height, 100) });
            if (fill) shape.fill.setSolidColor(fill);
            if (has(a.text)) shape.textFrame.textRange.text = String(a.text);
            return ctx.sync();
          }).then(function () { return 'Done: added a ' + (a.shape || 'rectangle') + ' to slide ' + target.no + '.'; });
        });
      }
    },
    add_table: {
      requires: ['PowerPointApi', '1.8'],
      mutates: true,
      label: function (a) { return has(a.slide) ? t('tool.pptTableSlide', a.slide) : t('tool.pptTable'); },
      schema: {
        description: 'Add a native PowerPoint table to a slide (the way to show numbers on a slide: this add-in platform cannot create PowerPoint charts).',
        parameters: {
          type: 'object',
          properties: {
            rows: { type: 'array', items: { type: 'array', items: { type: 'string' } }, description: 'Cells as a 2D array, first row = headers, e.g. [["Quarter","Sales"],["Q1","120"]].' },
            slide: { type: 'integer', description: 'Slide number (1 = first). Default: the last slide.' }
          },
          required: ['rows']
        }
      },
      run: function (a) {
        return PowerPoint.run(function (ctx) {
          var values = grid(a.rows, true), target;
          return pptTarget(ctx, a.slide).then(function (item) {
            target = item;
            // The offline copy of Office's library shipped with Midad is older than this command.
            if (typeof target.slide.shapes.addTable !== 'function') throw new Error('This installation cannot create PowerPoint tables (its offline Office library predates them). Use add_text_box or add_shape to show the numbers instead.');
            target.slide.shapes.addTable(values.length, values[0].length, { values: values, left: 60, top: 140, width: 840 });
            return ctx.sync();
          }).then(function () { return 'Done: added a table of ' + values.length + ' rows × ' + values[0].length + ' columns to slide ' + target.no + '.'; });
        });
      }
    },
    add_text_box: {
      mutates: true,
      label: function (a) { return has(a.slide) ? t('tool.pptBoxSlide', a.slide) : t('tool.pptBox'); },
      schema: {
        description: 'Add a text box with the given text to a slide of the PowerPoint presentation.',
        parameters: {
          type: 'object',
          properties: { text: { type: 'string', description: 'The text of the box.' }, slide: { type: 'integer', description: 'Slide number (1 = first slide). Default: the last slide.' } },
          required: ['text']
        }
      },
      run: function (a) {
        return PowerPoint.run(function (ctx) {
          if (!has(a.text)) throw new Error('"text" is required.');
          var target;
          return pptSlides(ctx, 0).then(function (all) {
            if (!all.length) throw new Error('The presentation has no slides.');
            if (has(a.slide) && Number(a.slide)) return pptSlides(ctx, a.slide).then(function (one) { return one[0]; });
            return all[all.length - 1];
          }).then(function (item) {
            target = item;
            target.slide.shapes.addTextBox(String(a.text), { left: 50, top: 120, width: 620, height: 120 });
            return ctx.sync();
          }).then(function () { return 'Done: added a text box to slide ' + target.no + '.'; });
        });
      }
    }
  };

  // "Slide 1:\n  - title\n  - body" for the given slides, stopping once `limit` characters are collected.
  function pptOutline(ctx, list, limit) {
    var out = [], size = 0;
    return M.series(list, function (item) {
      if (size >= limit) return null;
      return pptTextShapes(ctx, item.slide).then(function (sh) {
        out.push('Slide ' + item.no + ':');
        sh.forEach(function (s) {
          if (s.text.replace(/\s+/g, '')) { var line = '  - ' + s.text.replace(/[\r\n\v]+/g, ' / '); out.push(line); size += line.length; }
        });
      });
    }).then(function () { return out.join('\n'); });
  }

  function pptSnapshot(limit) {
    if (typeof PowerPoint === 'undefined' || !supports('PowerPointApi', '1.4')) {
      return Promise.resolve({ summary: 'Open PowerPoint presentation. This Office version only lets the add-in see the selected text.', text: '' });
    }
    return PowerPoint.run(function (ctx) {
      return pptSlides(ctx, 0).then(function (list) {
        return pptOutline(ctx, list, limit).then(function (text) {
          return pptLayouts(ctx).then(function (layouts) { return { text: text, layouts: layouts }; });
        }).then(function (r) {
          var text = r.text, names = r.layouts.map(function (l) { return l.name; }).filter(function (n) { return n; }).slice(0, 12);
          return {
            kind: 'presentation',
            summary: 'Open PowerPoint presentation: ' + list.length + ' slide(s).' + (names.length ? ' Layouts of its template: ' + names.join(', ') + '.' : ''),
            label: 'Slide texts', text: text.slice(0, limit), truncated: text.length > limit
          };
        });
      });
    });
  }

  // ============================================================== registry
  function hostName() {
    try {
      var h = Office.context.host, T = Office.HostType || {};
      if (h === T.Word || h === 'Word') return 'Word';
      if (h === T.Excel || h === 'Excel') return 'Excel';
      if (h === T.PowerPoint || h === 'PowerPoint') return 'PowerPoint';
    } catch (e) {}
    return '';
  }
  var cache = null;
  function registry() {
    if (cache) return cache;
    var h = hostName(), all = {}, set = {}, k;
    if (h === 'Word' && typeof Word !== 'undefined' && supports('WordApi', '1.1')) all = word;
    else if (h === 'Excel' && typeof Excel !== 'undefined' && supports('ExcelApi', '1.1')) all = excel;
    else if (h === 'PowerPoint') {
      for (k in pptBasic) if (pptBasic.hasOwnProperty(k)) all[k] = pptBasic[k];
      if (typeof PowerPoint !== 'undefined' && supports('PowerPointApi', '1.4')) for (k in pptRich) if (pptRich.hasOwnProperty(k)) all[k] = pptRich[k];
    }
    for (k in all) if (all.hasOwnProperty(k) && (!all[k].requires || supports(all[k].requires[0], all[k].requires[1]))) set[k] = all[k];
    cache = { host: h, tools: set };
    return cache;
  }
  // mode: 'edit' = every command; 'read' = only the commands that change nothing
  function namesFor(mode) {
    var tools = registry().tools, out = [];
    for (var name in tools) if (tools.hasOwnProperty(name) && (mode !== 'read' || !tools[name].mutates)) out.push(name);
    return out;
  }

  var EXAMPLES = {
    Word: [
      { name: 'format_text', args: { scope: 'match', match: 'sales', bold: true, highlight: 'yellow' } },
      { name: 'replace_text', args: { find: 'Mohammed', replace: 'Ahmed' } },
      { name: 'format_text', args: { scope: 'document', align: 'center' } }
    ],
    Excel: [
      { name: 'format_range', args: { address: 'A1:C1', fill: 'yellow', bold: true } },
      { name: 'write_range', args: { address: 'F1', values: [['Tax'], ['=E2*0.15'], ['=E3*0.15']] } }
    ],
    PowerPoint: [
      { name: 'create_slides', args: { slides: [{ title: 'Summary', body: 'First point\nSecond point' }, { title: 'Next steps', body: 'Agree on the plan' }] } },
      { name: 'replace_text', args: { find: '2024', replace: '2025' } }
    ]
  };

  // The highest version of each requirement set this Office build reports (for the self-check).
  var SETS = {
    WordApi: ['1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8', '1.9'],
    ExcelApi: ['1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8', '1.9', '1.10', '1.11', '1.12', '1.13', '1.14', '1.15', '1.16', '1.17', '1.18', '1.19'],
    PowerPointApi: ['1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8', '1.9'],
    SharedRuntime: ['1.1'], DialogApi: ['1.1', '1.2'], OpenBrowserWindowApi: ['1.1']
  };

  function webView() {
    var ua = navigator.userAgent || '';
    if (/Trident\/|MSIE /.test(ua)) return 'Internet Explorer 11 (Trident)';
    if (/Edge\/\d+/.test(ua)) return 'EdgeHTML (legacy Edge)';
    if (/Edg\/(\d+)/.test(ua)) return 'WebView2 (Chromium ' + /Edg\/(\d+)/.exec(ua)[1] + ')';
    if (/Chrome\/(\d+)/.test(ua)) return 'Chromium ' + /Chrome\/(\d+)/.exec(ua)[1];
    if (/AppleWebKit/.test(ua)) return 'WebKit';
    return 'unknown';
  }

  M.tools = {
    host: function () { return registry().host; },
    names: namesFor,
    schemas: function (mode) {
      var tools = registry().tools;
      return namesFor(mode).map(function (name) {
        return { type: 'function', 'function': { name: name, description: tools[name].schema.description, parameters: tools[name].schema.parameters } };
      });
    },
    examples: function (mode) {
      var allowed = namesFor(mode), list = EXAMPLES[registry().host] || [];
      return list.filter(function (e) { return allowed.indexOf(e.name) >= 0; });
    },
    mutates: function (name) { var tool = registry().tools[name]; return !!(tool && tool.mutates); },
    label: function (name, args) {
      var tool = registry().tools[name];
      try { return tool ? tool.label(args || {}) : name; } catch (e) { return name; }
    },
    // Always resolves: { ok, text }
    run: function (name, args) {
      var tool = registry().tools[name];
      if (!tool) return Promise.resolve({ ok: false, text: 'Error: unknown command "' + name + '". Available: ' + namesFor('edit').join(', ') });
      var p, a = args && typeof args === 'object' ? args : {};
      function call() { try { return Promise.resolve(tool.run(a)); } catch (e) { return Promise.reject(e); } }
      if (tool.mutates && M.tools.trackChanges && M.tools.canTrack()) p = wordTracked(call); else p = call();
      return p.then(function (text) {
        return { ok: !/Nothing changed/.test(text) || /^Done/.test(text), text: String(text) };
      }, function (e) {
        var m = (e && e.message) || String(e);
        if (e && e.debugInfo && e.debugInfo.errorLocation) m += ' (' + e.debugInfo.errorLocation + ')';
        return { ok: false, text: 'Error: ' + m };
      });
    },

    // Word edits are recorded as tracked changes when the user wants that and this Word can do it (Word 2021 / 365).
    trackChanges: true,
    canTrack: function () { return registry().host === 'Word' && typeof Word !== 'undefined' && supports('WordApi', '1.4'); },
    // Selects a cell or range in Excel (used by the clickable cell references in answers).
    goTo: function (address) {
      if (registry().host !== 'Excel' || typeof Excel === 'undefined') return Promise.reject(new Error('not in Excel'));
      return Excel.run(function (ctx) {
        var r = xlRange(ctx, address, 'selection');
        r.worksheet.activate();
        r.select();
        return ctx.sync();
      });
    },
    selection: function () {
      if (!registry().host) return Promise.resolve('');
      return commonGetSelection();
    },
    // A short look at the open document, attached to each request so the model can answer about it
    // without having to ask. Always resolves (null when nothing can be read).
    snapshot: function (limit) {
      var h = registry().host, p;
      try {
        if (h === 'Word' && typeof Word !== 'undefined' && supports('WordApi', '1.1')) p = wordSnapshot(limit);
        else if (h === 'Excel' && typeof Excel !== 'undefined' && supports('ExcelApi', '1.1')) p = excelSnapshot(limit);
        else if (h === 'PowerPoint') p = pptSnapshot(limit);
        else return Promise.resolve(null);
      } catch (e) { return Promise.resolve(null); }
      return Promise.resolve(p).then(function (s) { return s; }, function () { return null; });
    },

    // Writes an answer at the selection. In Word, Markdown formatting becomes real formatting.
    insertAnswer: function (text) {
      var h = registry().host;
      if (h === 'Word' && typeof Word !== 'undefined' && supports('WordApi', '1.1') && M.md && M.md.hasMarkup(text)) {
        return Word.run(function (ctx) {
          ctx.document.getSelection().insertHtml(M.md.toHtml(text), 'Replace');
          return ctx.sync();
        });
      }
      return commonInsert(M.md ? M.md.toPlain(text) : text);
    },

    diagnostics: function () {
      var d = { host: registry().host || 'none', webView: webView(), userAgent: navigator.userAgent, sets: {}, commands: namesFor('edit') };
      try {
        var di = Office.context.diagnostics || {};
        d.officeVersion = di.version || ''; d.platform = String(di.platform || Office.context.platform || '');
        d.language = Office.context.displayLanguage || ''; d.contentLanguage = Office.context.contentLanguage || '';
      } catch (e) {}
      for (var set in SETS) if (SETS.hasOwnProperty(set)) {
        var best = '';
        for (var i = 0; i < SETS[set].length; i++) if (supports(set, SETS[set][i])) best = SETS[set][i];
        if (best) d.sets[set] = best;
      }
      return d;
    },
    // A harmless read that proves the add-in can reach the document. Resolves to { ok, text }.
    readTest: function () {
      var h = registry().host;
      if (!h) return Promise.resolve({ ok: false, text: 'not inside Word, Excel or PowerPoint' });
      return M.tools.snapshot(200).then(function (s) {
        if (!s) return { ok: false, text: 'the document could not be read' };
        return { ok: true, text: s.summary };
      });
    }
  };
})();
