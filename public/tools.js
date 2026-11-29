/* Document-editing tools the local model can call (OpenAI "function" tools).
   window.LAI_TOOLS = { schemas(), run(name, args), label(name, args), systemPrompt() }
   Tools are chosen by host (Word / Excel / PowerPoint) and by what this Office build supports.
   Every tool returns a short text for the model; errors are returned as text so it can correct itself. */
(function () {
  'use strict';
  var MAX = 4000;          // characters of document content sent back to the model (small local context windows)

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
  function has(v) { return v !== undefined && v !== null && v !== ''; }
  function norm(v) { return String(v).trim().toLowerCase().replace(/[أإآ]/g, 'ا').replace(/[\s_-]+/g, ''); }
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
  function cap(t) {
    t = String(t === null || t === undefined ? '' : t);
    return t.length > MAX ? t.slice(0, MAX) + '\n…[truncated: ' + (t.length - MAX) + ' more characters]' : t;
  }
  function supports(set, ver) {
    try { return Office.context.requirements.isSetSupported(set, ver); } catch (e) { return false; }
  }
  function need(set, ver, what) {
    if (!supports(set, ver)) throw new Error(what + ' is not supported by this Office version (needs ' + set + ' ' + ver + ').');
  }
  // rows[][] -> rectangular array; accepts a JSON string, a flat list (becomes one column) or a real 2D array
  function grid(v, asText) {
    if (typeof v === 'string') { try { v = JSON.parse(v); } catch (e) { throw new Error('rows/values must be a 2D array like [["a","b"],["c","d"]].'); } }
    if (!Array.isArray(v) || !v.length) throw new Error('rows/values must be a non-empty 2D array.');
    var rows = v.map(function (r) { return Array.isArray(r) ? r : [r]; });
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
      Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, function (r) {
        resolve(r.status === Office.AsyncResultStatus.Succeeded ? String(r.value || '') : '');
      });
    });
  }
  function commonInsert(text) {
    return new Promise(function (resolve, reject) {
      Office.context.document.setSelectedDataAsync(String(text), { coercionType: Office.CoercionType.Text }, function (r) {
        r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error.message));
      });
    });
  }

  // shared parameter descriptions
  var P_COLOR = { type: 'string', description: 'Color as #RRGGBB or an English color name. Omit unless a color was asked for.' };
  var P_BOOL = function (d) { return { type: 'boolean', description: d }; };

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
      label: function (a) { return a.scope === 'selection' ? 'قراءة النص المحدد' : 'قراءة المستند'; },
      quiet: true,
      schema: {
        description: 'Read the text of the open Word document (or only the selected text). Use it when you need to know the content before editing.',
        parameters: { type: 'object', properties: { scope: { type: 'string', enum: ['document', 'selection'], description: 'document = whole document (default); selection = the text the user selected.' } } }
      },
      run: function (a) {
        return Word.run(async function (ctx) {
          var sel = a.scope === 'selection', note = '';
          var t = sel ? ctx.document.getSelection() : ctx.document.body;
          t.load('text');
          await ctx.sync();
          var text = t.text || '';
          if (sel && !text.trim()) {             // nothing selected: give the whole document instead of a dead end
            sel = false; note = 'Nothing is selected, so this is the whole document. ';
            t = ctx.document.body; t.load('text');
            await ctx.sync();
            text = t.text || '';
          }
          if (!text.trim()) return 'The document is empty.';
          return note + (sel ? 'Selected text' : 'Document text') + ' (' + text.length + ' characters):\n' + cap(text);
        });
      }
    },

    format_text: {
      label: function (a) {
        var s = a.scope || (has(a.match) ? 'match' : 'document');
        return 'تنسيق ' + (s === 'selection' ? 'النص المحدد' : s === 'match' ? '«' + a.match + '»' : 'المستند كله');
      },
      schema: {
        description: 'Change formatting in the open Word document directly: font color, highlight, bold, italic, underline, size, font name, paragraph alignment or style. Applies to the whole document, the selection, or every occurrence of a given text (to format a word or phrase use scope "match"). Set ONLY the properties the user asked to change and omit every other property.',
        parameters: {
          type: 'object',
          properties: {
            scope: { type: 'string', enum: ['document', 'selection', 'match'], description: 'document = all text (default); selection = selected text; match = every occurrence of the text given in "match".' },
            match: { type: 'string', description: 'Text to find when scope is "match" (max 255 characters).' },
            color: P_COLOR,
            highlight: { type: 'string', description: 'Highlight (background) color as #RRGGBB or name; "none" removes it.' },
            bold: P_BOOL('true = bold, false = not bold.'),
            italic: P_BOOL('true = italic, false = not italic.'),
            underline: P_BOOL('true = underlined, false = not underlined.'),
            size: { type: 'number', description: 'Font size in points. Omit unless a size was asked for.' },
            font: { type: 'string', description: 'Font name. Omit unless a font was asked for.' },
            align: { type: 'string', enum: ['left', 'center', 'right', 'justify'], description: 'Paragraph alignment. Omit unless alignment was asked for.' },
            style: { type: 'string', enum: ['normal', 'heading1', 'heading2', 'heading3', 'title', 'subtitle', 'quote'], description: 'Built-in paragraph style. Omit unless a style (heading, title…) was asked for.' }
          }
        }
      },
      run: function (a) {
        return Word.run(async function (ctx) {
          var scope = a.scope || (has(a.match) ? 'match' : 'document');
          var align, style, targets, where;
          if (has(a.align)) { align = W_ALIGN[norm(a.align)]; if (!align) throw new Error('align must be left, center, right or justify.'); }
          if (has(a.style)) { style = W_STYLE[norm(a.style)]; if (!style) throw new Error('Unknown style "' + a.style + '".'); need('WordApi', '1.3', 'Applying styles'); }

          if (scope === 'match') {
            if (!has(a.match)) throw new Error('"match" is required when scope is "match".');
            if (String(a.match).length > 255) throw new Error('"match" is longer than 255 characters.');
            var found = ctx.document.body.search(String(a.match), { matchCase: false });
            found.load('items');
            await ctx.sync();
            if (!found.items.length) return 'No occurrence of "' + a.match + '" was found. Nothing changed.';
            targets = found.items; where = found.items.length + ' occurrence(s) of "' + a.match + '"';
          } else if (scope === 'selection') {
            var sel = ctx.document.getSelection();
            sel.load('text');
            await ctx.sync();
            if (!(sel.text || '').length) return 'Nothing is selected. Nothing changed. Use scope "document" or "match" instead, or ask the user to select text.';
            targets = [sel]; where = 'the selected text';
          } else {
            targets = [ctx.document.body]; where = 'the whole document';
          }

          var changed = 0;
          targets.forEach(function (t) {
            changed = applyFont(t.font, a, 'Single');
            if (has(a.highlight)) { t.font.highlightColor = isNone(a.highlight) ? null : color(a.highlight); changed++; }
          });
          if (align || style) {
            if (scope !== 'document') need('WordApi', '1.3', 'Paragraph formatting of a selection');
            var lists = targets.map(function (t) { var ps = t.paragraphs; ps.load('items'); return ps; });
            await ctx.sync();
            lists.forEach(function (ps) {
              ps.items.forEach(function (p) {
                if (style) p.styleBuiltIn = style;
                if (align) p.alignment = align;
              });
            });
            changed++;
          }
          if (!changed) throw new Error('No formatting property was given (color, bold, size, align, …).');
          await ctx.sync();
          return 'Done: formatting applied to ' + where + '.';
        });
      }
    },

    replace_text: {
      label: function (a) { return 'استبدال «' + a.find + '» بـ «' + (has(a.replace) ? a.replace : '') + '»'; },
      schema: {
        description: 'Find a text in the open Word document and replace every occurrence directly. An empty "replace" deletes the text.',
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
        return Word.run(async function (ctx) {
          if (!has(a.find)) throw new Error('"find" is required.');
          if (String(a.find).length > 255) throw new Error('"find" is longer than 255 characters. Search for a shorter part.');
          var rep = has(a.replace) ? String(a.replace) : '';
          var found = ctx.document.body.search(String(a.find), { matchCase: has(a.match_case) && bool(a.match_case), matchWholeWord: has(a.whole_word) && bool(a.whole_word) });
          found.load('items');
          await ctx.sync();
          var n = found.items.length;
          if (!n) return 'No occurrence of "' + a.find + '" was found. Nothing changed.';
          for (var i = n - 1; i >= 0; i--) { if (rep) found.items[i].insertText(rep, 'Replace'); else found.items[i].delete(); }
          await ctx.sync();
          return 'Done: replaced ' + n + ' occurrence(s).';
        });
      }
    },

    insert_text: {
      label: function (a) {
        var m = { replace_selection: 'مكان التحديد', after_selection: 'بعد التحديد', document_start: 'في بداية المستند', document_end: 'في نهاية المستند' };
        return 'إدراج نص ' + (m[a.location] || m.document_end);
      },
      schema: {
        description: 'Write text into the open Word document directly. Use line breaks (\\n) to separate paragraphs.',
        parameters: {
          type: 'object',
          properties: {
            text: { type: 'string', description: 'The text to insert.' },
            location: { type: 'string', enum: ['document_end', 'document_start', 'replace_selection', 'after_selection'], description: 'Where to insert (default document_end). replace_selection overwrites the selected text (or inserts at the cursor).' },
            style: { type: 'string', enum: ['normal', 'heading1', 'heading2', 'heading3', 'title', 'subtitle', 'quote'], description: 'Optional paragraph style for text inserted at document_start/document_end.' }
          },
          required: ['text']
        }
      },
      run: function (a) {
        return Word.run(async function (ctx) {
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
          await ctx.sync();
          return 'Done: inserted ' + text.length + ' characters (' + loc + ').';
        });
      }
    },

    insert_table: {
      label: function () { return 'إدراج جدول'; },
      schema: {
        description: 'Insert a table into the open Word document directly.',
        parameters: {
          type: 'object',
          properties: {
            rows: { type: 'array', items: { type: 'array', items: { type: 'string' } }, description: 'Table cells as a 2D array, one inner array per row, e.g. [["Name","Age"],["Ali","30"]].' },
            header: P_BOOL('true if the first row is a header row (default true).'),
            location: { type: 'string', enum: ['document_end', 'document_start', 'after_selection'], description: 'Where to insert (default document_end).' }
          },
          required: ['rows']
        }
      },
      run: function (a) {
        return Word.run(async function (ctx) {
          need('WordApi', '1.3', 'Inserting tables');
          var values = grid(a.rows, true), loc = a.location || 'document_end', t;
          if (loc === 'after_selection') t = ctx.document.getSelection().paragraphs.getLast().insertTable(values.length, values[0].length, 'After', values);
          else t = ctx.document.body.insertTable(values.length, values[0].length, loc === 'document_start' ? 'Start' : 'End', values);
          t.styleBuiltIn = 'GridTable4_Accent1';
          t.headerRowCount = (!has(a.header) || bool(a.header)) ? 1 : 0;
          await ctx.sync();
          return 'Done: inserted a table of ' + values.length + ' rows × ' + values[0].length + ' columns (' + loc + ').';
        });
      }
    }
  };

  // ================================================================= EXCEL
  var X_ALIGN = { left: 'Left', center: 'Center', centre: 'Center', right: 'Right', 'يسار': 'Left', 'وسط': 'Center', 'توسيط': 'Center', 'يمين': 'Right' };
  var X_CHART = { column: 'ColumnClustered', bar: 'BarClustered', line: 'Line', pie: 'Pie', area: 'Area', scatter: 'XYScatter', doughnut: 'Doughnut' };
  var P_ADDR = function (extra) { return { type: 'string', description: 'A1-style address such as "A1:C10" or "Sheet2!B2" (sheet prefix optional; default is the active sheet). "selection" = the selected cells. ' + (extra || '') }; };

  function colName(i) { var s = ''; for (i = i + 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; }
  function xlRange(ctx, address, dflt) {
    var wb = ctx.workbook, a = String(has(address) ? address : dflt).trim();
    if (/^(selection|selected|التحديد|المحدد)$/i.test(a)) return wb.getSelectedRange();
    var sheet, i = a.lastIndexOf('!');
    if (i > 0) { sheet = wb.worksheets.getItem(a.slice(0, i).replace(/^'|'$/g, '')); a = a.slice(i + 1).trim(); }
    else sheet = wb.worksheets.getActiveWorksheet();
    if (/^(used|all|الكل)$/i.test(a)) return sheet.getUsedRange();
    return sheet.getRange(a.replace(/\$/g, ''));
  }

  var excel = {
    read_range: {
      label: function (a) { return 'قراءة الخلايا ' + (has(a.address) ? a.address : '(المستخدمة)'); },
      quiet: true,
      schema: {
        description: 'Read cell values from the open Excel workbook. Without an address it reads the used range of the active sheet. Use it to see the data before editing.',
        parameters: { type: 'object', properties: { address: P_ADDR('Omit to read all used cells of the active sheet.') } }
      },
      run: function (a) {
        return Excel.run(async function (ctx) {
          var r = xlRange(ctx, a.address, 'used');
          r.load('address,rowCount,columnCount,rowIndex,columnIndex');
          await ctx.sync();
          var rows = Math.min(r.rowCount, 60), cols = Math.min(r.columnCount, 20);
          var part = r.getCell(0, 0).getBoundingRect(r.getCell(rows - 1, cols - 1));
          part.load('values');
          await ctx.sync();
          var head = '\t' + part.values[0].map(function (_, c) { return colName(r.columnIndex + c); }).join('\t');
          var lines = part.values.map(function (row, i) { return (r.rowIndex + i + 1) + '\t' + row.join('\t'); });
          var note = (rows < r.rowCount || cols < r.columnCount) ? '\n[showing the first ' + rows + ' rows × ' + cols + ' columns only]' : '';
          return 'Range ' + r.address + ' (' + r.rowCount + ' rows × ' + r.columnCount + ' columns), tab-separated, first column is the row number:\n' + cap(head + '\n' + lines.join('\n')) + note;
        });
      }
    },

    write_range: {
      label: function (a) { return 'كتابة في الخلايا بدءًا من ' + (a.address || 'A1'); },
      schema: {
        description: 'Write values or formulas into the open Excel workbook directly, starting at a top-left cell. Formulas start with "=" (English function names, e.g. "=SUM(B2:B10)").',
        parameters: {
          type: 'object',
          properties: {
            address: P_ADDR('The top-left cell where writing starts, e.g. "A1".'),
            values: { type: 'array', items: { type: 'array', items: {} }, description: '2D array, one inner array per row, e.g. [["Item","Price"],["Pen",2.5],["Total","=SUM(B2:B2)"]].' }
          },
          required: ['address', 'values']
        }
      },
      run: function (a) {
        return Excel.run(async function (ctx) {
          var v = grid(a.values, false);
          var start = xlRange(ctx, a.address, 'selection').getCell(0, 0);
          var target = start.getBoundingRect(start.getCell(v.length - 1, v[0].length - 1));
          var formula = v.some(function (r) { return r.some(function (c) { return typeof c === 'string' && c.charAt(0) === '='; }); });
          if (formula) target.formulas = v; else target.values = v;
          target.load('address');
          await ctx.sync();
          return 'Done: wrote ' + v.length + ' rows × ' + v[0].length + ' columns to ' + target.address + '.';
        });
      }
    },

    format_range: {
      label: function (a) { return 'تنسيق الخلايا ' + (has(a.address) ? a.address : '(المحددة)'); },
      schema: {
        description: 'Format cells in the open Excel workbook directly: fill color, font color, bold, italic, font size, number format, alignment, auto-fit column width. Set ONLY the properties the user asked to change and omit every other property.',
        parameters: {
          type: 'object',
          properties: {
            address: P_ADDR('Omit to format the selected cells. "used" = all used cells of the active sheet.'),
            fill: { type: 'string', description: 'Cell background color as #RRGGBB or name; "none" clears it.' },
            color: P_COLOR,
            bold: P_BOOL('true = bold.'),
            italic: P_BOOL('true = italic.'),
            size: { type: 'number', description: 'Font size in points. Omit unless a size was asked for.' },
            font: { type: 'string', description: 'Font name. Omit unless a font was asked for.' },
            number_format: { type: 'string', description: 'Excel number format code, e.g. "0.00", "#,##0", "0%", "yyyy-mm-dd".' },
            align: { type: 'string', enum: ['left', 'center', 'right'], description: 'Horizontal alignment.' },
            autofit: P_BOOL('true = auto-fit the column widths to the content.')
          }
        }
      },
      run: function (a) {
        return Excel.run(async function (ctx) {
          var r = xlRange(ctx, a.address, 'selection'), n, align;
          if (has(a.align)) { align = X_ALIGN[norm(a.align)]; if (!align) throw new Error('align must be left, center or right.'); }
          r.load('address,rowCount,columnCount');
          await ctx.sync();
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
          await ctx.sync();
          return 'Done: formatting applied to ' + r.address + '.';
        });
      }
    },

    create_table: {
      label: function (a) { return 'تحويل ' + (has(a.address) ? a.address : 'الخلايا المحددة') + ' إلى جدول'; },
      schema: {
        description: 'Turn a cell range of the open Excel workbook into an Excel table (with filter buttons and banded rows).',
        parameters: {
          type: 'object',
          properties: {
            address: P_ADDR('Omit to use the selected cells. "used" = all used cells of the active sheet.'),
            has_headers: P_BOOL('true if the first row contains column headers (default true).')
          }
        }
      },
      run: function (a) {
        return Excel.run(async function (ctx) {
          var r = xlRange(ctx, a.address, 'selection');
          var t = r.worksheet.tables.add(r, !has(a.has_headers) || bool(a.has_headers));
          t.load('name');
          r.load('address');
          await ctx.sync();
          return 'Done: created table "' + t.name + '" on ' + r.address + '.';
        });
      }
    },

    add_chart: {
      label: function (a) { return 'إضافة مخطط (' + (a.type || 'column') + ')'; },
      schema: {
        description: 'Add a chart to the open Excel workbook from a data range (the range should include the header row and label column).',
        parameters: {
          type: 'object',
          properties: {
            address: P_ADDR('The data range. Omit to use the selected cells.'),
            type: { type: 'string', enum: ['column', 'bar', 'line', 'pie', 'area', 'scatter', 'doughnut'], description: 'Chart type (default column).' },
            title: { type: 'string', description: 'Chart title.' }
          }
        }
      },
      run: function (a) {
        return Excel.run(async function (ctx) {
          var type = X_CHART[norm(has(a.type) ? a.type : 'column')];
          if (!type) throw new Error('Unknown chart type "' + a.type + '".');
          var r = xlRange(ctx, a.address, 'selection');
          var ch = r.worksheet.charts.add(type, r, 'Auto');
          if (has(a.title)) ch.title.text = String(a.title);
          r.load('address');
          await ctx.sync();
          return 'Done: added a ' + (a.type || 'column') + ' chart for ' + r.address + '.';
        });
      }
    }
  };

  // ============================================================ POWERPOINT
  // Rich editing needs PowerPointApi 1.4 (text of shapes). Older builds only get selection read / insert.
  var P_SLIDE = { type: 'integer', description: 'Slide number (1 = first slide). Omit or 0 for all slides.' };

  async function pptSlides(ctx, n) {
    var slides = ctx.presentation.slides;
    slides.load('items');
    await ctx.sync();
    var all = slides.items;
    if (!has(n) || Number(n) === 0) return all.map(function (s, i) { return { slide: s, no: i + 1 }; });
    var k = Math.round(num(n, 'slide'));
    if (k < 1 || k > all.length) throw new Error('Slide ' + k + ' does not exist; the presentation has ' + all.length + ' slide(s).');
    return [{ slide: all[k - 1], no: k }];
  }
  // Shapes that carry text. A shape without a text frame makes sync() fail, so each one is probed on its own.
  async function pptTextShapes(ctx, slide) {
    var shapes = slide.shapes, out = [];
    shapes.load('items/name');
    await ctx.sync();
    for (var i = 0; i < shapes.items.length; i++) {
      try {
        var tr = shapes.items[i].textFrame.textRange;
        tr.load('text');
        await ctx.sync();
        out.push({ shape: shapes.items[i], range: tr, text: tr.text || '' });
      } catch (e) { /* picture, line, group… */ }
    }
    return out;
  }

  var pptBasic = {
    read_selection: {
      label: function () { return 'قراءة النص المحدد'; },
      quiet: true,
      schema: { description: 'Read the text currently selected in the open PowerPoint presentation.', parameters: { type: 'object', properties: {} } },
      run: async function () {
        var t = await commonGetSelection();
        return t.trim() ? 'Selected text:\n' + cap(t) : 'Nothing is selected.';
      }
    },
    insert_text: {
      label: function () { return 'إدراج نص مكان التحديد'; },
      schema: {
        description: 'Write text into the open PowerPoint presentation at the current selection (replaces the selected text, or types at the cursor inside the selected text box).',
        parameters: { type: 'object', properties: { text: { type: 'string', description: 'The text to insert.' } }, required: ['text'] }
      },
      run: async function (a) {
        if (!has(a.text)) throw new Error('"text" is required.');
        await commonInsert(a.text);
        return 'Done: inserted ' + String(a.text).length + ' characters at the selection.';
      }
    }
  };

  var pptRich = {
    read_presentation: {
      label: function (a) { return has(a.slide) && Number(a.slide) ? 'قراءة الشريحة ' + a.slide : 'قراءة العرض'; },
      quiet: true,
      schema: {
        description: 'Read the text of the slides of the open PowerPoint presentation (slide numbers and the text of each shape).',
        parameters: { type: 'object', properties: { slide: P_SLIDE } }
      },
      run: function (a) {
        return PowerPoint.run(async function (ctx) {
          var list = await pptSlides(ctx, a.slide), out = [], total = list.length;
          for (var i = 0; i < list.length && out.join('\n').length < MAX; i++) {
            var sh = await pptTextShapes(ctx, list[i].slide);
            out.push('Slide ' + list[i].no + ':');
            sh.forEach(function (s) { if (s.text.trim()) out.push('  - ' + s.text.replace(/[\r\n\v]+/g, ' / ')); });
          }
          return 'Presentation text (' + total + ' slide(s)):\n' + cap(out.join('\n'));
        });
      }
    },
    format_text: {
      label: function (a) { return 'تنسيق نص ' + (has(a.slide) && Number(a.slide) ? 'الشريحة ' + a.slide : 'كل الشرائح'); },
      schema: {
        description: 'Change the text formatting of slides in the open PowerPoint presentation directly: color, bold, italic, underline, size, font name. Applies to all text of one slide or of all slides. Set ONLY the properties the user asked to change and omit every other property.',
        parameters: {
          type: 'object',
          properties: {
            slide: P_SLIDE, color: P_COLOR,
            bold: P_BOOL('true = bold.'), italic: P_BOOL('true = italic.'), underline: P_BOOL('true = underlined.'),
            size: { type: 'number', description: 'Font size in points. Omit unless a size was asked for.' },
            font: { type: 'string', description: 'Font name. Omit unless a font was asked for.' }
          }
        }
      },
      run: function (a) {
        return PowerPoint.run(async function (ctx) {
          var list = await pptSlides(ctx, a.slide), count = 0, n = 0;
          for (var i = 0; i < list.length; i++) {
            var sh = await pptTextShapes(ctx, list[i].slide);
            sh.forEach(function (s) { n = applyFont(s.range.font, a, 'Single'); count++; });
          }
          if (count && !n) throw new Error('No formatting property was given (color, bold, size, …).');
          await ctx.sync();
          return count ? 'Done: formatting applied to ' + count + ' text shape(s) on ' + list.length + ' slide(s).' : 'No text shapes were found. Nothing changed.';
        });
      }
    },
    replace_text: {
      label: function (a) { return 'استبدال «' + a.find + '» بـ «' + (has(a.replace) ? a.replace : '') + '»'; },
      schema: {
        description: 'Find a text in the slides of the open PowerPoint presentation and replace every occurrence directly (case-sensitive). A shape whose text changes keeps one uniform formatting.',
        parameters: {
          type: 'object',
          properties: { find: { type: 'string', description: 'Exact text to find.' }, replace: { type: 'string', description: 'Replacement text.' }, slide: P_SLIDE },
          required: ['find', 'replace']
        }
      },
      run: function (a) {
        return PowerPoint.run(async function (ctx) {
          if (!has(a.find)) throw new Error('"find" is required.');
          var find = String(a.find), rep = has(a.replace) ? String(a.replace) : '', list = await pptSlides(ctx, a.slide), hits = 0;
          for (var i = 0; i < list.length; i++) {
            var sh = await pptTextShapes(ctx, list[i].slide);
            sh.forEach(function (s) {
              var parts = s.text.split(find);
              if (parts.length > 1) { s.range.text = parts.join(rep); hits += parts.length - 1; }
            });
          }
          await ctx.sync();
          return hits ? 'Done: replaced ' + hits + ' occurrence(s).' : 'No occurrence of "' + find + '" was found. Nothing changed.';
        });
      }
    },
    add_slide: {
      label: function (a) { return 'إضافة شريحة' + (has(a.title) ? ' «' + a.title + '»' : ''); },
      schema: {
        description: 'Add a new slide at the end of the open PowerPoint presentation and fill its title and body text.',
        parameters: {
          type: 'object',
          properties: { title: { type: 'string', description: 'Slide title.' }, body: { type: 'string', description: 'Slide body text; use line breaks (\\n) between bullet points.' } },
          required: ['title']
        }
      },
      run: function (a) {
        return PowerPoint.run(async function (ctx) {
          ctx.presentation.slides.add();
          await ctx.sync();
          var list = await pptSlides(ctx, 0), last = list[list.length - 1];
          var sh = await pptTextShapes(ctx, last.slide);
          if (sh.length && has(a.title)) sh[0].range.text = String(a.title);
          else if (has(a.title)) last.slide.shapes.addTextBox(String(a.title), { left: 50, top: 30, width: 620, height: 60 });
          if (has(a.body)) {
            if (sh.length > 1) sh[1].range.text = String(a.body);
            else last.slide.shapes.addTextBox(String(a.body), { left: 50, top: 110, width: 620, height: 300 });
          }
          await ctx.sync();
          return 'Done: added slide ' + last.no + '.';
        });
      }
    },
    add_text_box: {
      label: function (a) { return 'إضافة مربع نص' + (has(a.slide) ? ' في الشريحة ' + a.slide : ''); },
      schema: {
        description: 'Add a text box with the given text to a slide of the open PowerPoint presentation.',
        parameters: {
          type: 'object',
          properties: { text: { type: 'string', description: 'The text of the box.' }, slide: { type: 'integer', description: 'Slide number (1 = first slide). Default: the last slide.' } },
          required: ['text']
        }
      },
      run: function (a) {
        return PowerPoint.run(async function (ctx) {
          if (!has(a.text)) throw new Error('"text" is required.');
          var all = await pptSlides(ctx, 0);
          if (!all.length) throw new Error('The presentation has no slides.');
          var t = has(a.slide) && Number(a.slide) ? (await pptSlides(ctx, a.slide))[0] : all[all.length - 1];
          t.slide.shapes.addTextBox(String(a.text), { left: 50, top: 120, width: 620, height: 120 });
          await ctx.sync();
          return 'Done: added a text box to slide ' + t.no + '.';
        });
      }
    }
  };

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
    var h = hostName(), set = {}, k;
    if (h === 'Word' && typeof Word !== 'undefined' && supports('WordApi', '1.1')) set = word;
    else if (h === 'Excel' && typeof Excel !== 'undefined' && supports('ExcelApi', '1.1')) set = excel;
    else if (h === 'PowerPoint') {
      for (k in pptBasic) set[k] = pptBasic[k];
      if (typeof PowerPoint !== 'undefined' && supports('PowerPointApi', '1.4')) for (k in pptRich) set[k] = pptRich[k];
    }
    cache = { host: h, tools: set };
    return cache;
  }

  window.LAI_TOOLS = {
    host: function () { return registry().host; },
    schemas: function () {
      var t = registry().tools;
      return Object.keys(t).map(function (name) {
        return { type: 'function', 'function': { name: name, description: t[name].schema.description, parameters: t[name].schema.parameters } };
      });
    },
    quiet: function (name) { var t = registry().tools[name]; return !!(t && t.quiet); },
    label: function (name, args) {
      var t = registry().tools[name];
      try { return t ? t.label(args || {}) : name; } catch (e) { return name; }
    },
    systemPrompt: function () {
      var h = registry().host, doc = h === 'Excel' ? 'المصنف' : h === 'PowerPoint' ? 'العرض التقديمي' : 'المستند';
      var names = Object.keys(registry().tools);
      var reader = names.filter(function (n) { return /^read_(document|range|presentation)$/.test(n); })[0] || names.filter(function (n) { return /^read_/.test(n); })[0] || 'read';
      return 'أنت تعمل الآن داخل ' + h + ' ولديك أدوات تعدّل ' + doc + ' المفتوح مباشرة. ' +
        'عندما يطلب المستخدم تغييرًا في ' + doc + ' (تنسيق، استبدال، إدراج، جدول…) نفّذه بالأدوات فورًا، ولا تشرح خطوات يدوية ولا تطلب منه أن يفعلها بنفسه. ' +
        'أنت لا ترى محتوى ' + doc + ' إلا إذا استدعيت الأداة ' + reader + '. فإن تعلّق الطلب بالمحتوى (تلخيص، شرح، سؤال عنه، تعديل يعتمد عليه) ولم يُرفق المستخدم نصًّا، فاستدعِ ' + reader + ' أولاً، ولا تطلب منه أن يلصق المحتوى. ' +
        'إن أعادت أداة خطأ فصحّح المعطيات وأعد المحاولة. ' +
        'بعد انتهاء التنفيذ اكتب جملة قصيرة واحدة بما تم. إن كان الطلب سؤالًا عامًّا لا يخص ' + doc + ' أو صياغة نص مرفق فأجب نصًّا بلا أدوات.';
    },
    // Always resolves: { ok, text }
    run: function (name, args) {
      var t = registry().tools[name];
      if (!t) return Promise.resolve({ ok: false, text: 'Error: unknown tool "' + name + '". Available: ' + Object.keys(registry().tools).join(', ') });
      var p;
      try { p = Promise.resolve(t.run(args && typeof args === 'object' ? args : {})); } catch (e) { p = Promise.reject(e); }
      return p.then(function (text) {
        return { ok: !/Nothing changed/.test(text) || /^Done/.test(text), text: String(text) };
      }, function (e) {
        var m = (e && e.message) || String(e);
        if (e && e.debugInfo && e.debugInfo.errorLocation) m += ' (' + e.debugInfo.errorLocation + ')';
        return { ok: false, text: 'Error: ' + m };
      });
    }
  };
})();
