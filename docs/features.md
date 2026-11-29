# What Midad can do, and what it needs

Every capability below is built into the add-in. None of them needs a model with "tool calling"
support: the model asks in plain text, Midad does the work through Office's own programming interface.

How well a request is carried out depends on the model you run. A small model handles one clear
instruction at a time; a larger one handles requests with several parts. Midad shows each change
before applying it, so a wrong proposal costs one click on **Skip**.

**Status key** — *Tested*: covered by automated tests against a recording stand-in for Office (the
exact Office calls are checked). *Not yet run in real Office*: true for everything on this page; see
[HANDOFF.md](../HANDOFF.md). "Needs" is the oldest Office that offers the required interface; on older
versions the command is simply not offered. The version names are a guide: *Settings → Run a self-check*
lists exactly which interfaces and commands your own Office offers.

## Excel

| Capability | How | Needs |
|---|---|---|
| Explain a formula; trace where a number comes from | `trace_cells`: the cell's value and formula, and the cells that formula uses with their own values and formulas | Excel 2016 |
| **Clickable cell references** | Cell addresses in an answer (`C2`, `Sheet1!B2:B9`) become buttons; a click selects that cell in the sheet | Excel 2016 |
| Change assumptions **without breaking formulas** | `write_range` refuses to put a plain value over a formula and tells the model to change the input cell instead (override: `replace_formulas`) | Excel 2016 |
| Find and correct errors | `find_errors` lists cells showing `#DIV/0!`, `#REF!`, `#VALUE!`…, with their formulas; corrections are written with `write_range` | Excel 2016 |
| Build and fill models | `write_range` writes values and formulas (English function names) for whole blocks; `format_range`, `create_table` | Excel 2016 |
| PivotTables | `create_pivot_table`: rows, columns and summed values by header name, on a new sheet | Excel 2019 or later (ExcelApi 1.8) |
| Charts | `add_chart`: column, bar, line, pie, area, scatter, doughnut | Excel 2016 |
| Attach a file | The paper-clip button: text, CSV, Markdown, JSON, and Word `.docx`; its text goes with your next message | any |

Limits: references through names and table columns (`=Sales[Amount]`) are shown but not followed by
`trace_cells`. Excel `.xlsx` and PDF files cannot be attached (open the workbook instead; save a PDF's
text as `.txt`). Only the first rows of a large sheet are sent to the model; it can ask for more with
`read_range`.

## Word

| Capability | How | Needs |
|---|---|---|
| **Tracked changes** | Every edit Midad makes is recorded as a tracked change: accept or reject it on Word's *Review* tab. Midad switches tracking on for its edit only and puts your own setting back afterwards. Setting: *Record edits in Word as tracked changes* (on by default) | Microsoft 365 or Office 2024 (WordApi 1.4) |
| Reply in comment threads | `read_comments` lists the review comments; `reply_comment` answers in the thread (what was changed and why) and can resolve it; `add_comment` attaches a new comment | Microsoft 365 or Office 2024 (WordApi 1.4) |
| Rewrite the whole document | `rewrite_document` replaces the entire text with a new version (headings from `#` lines). With tracked changes on, the whole rewrite is one change you can reject | Word 2016 |
| Formatting, find and replace, inserting text and tables | `format_text`, `replace_text`, `insert_text`, `insert_table` | Word 2016 |

On Word 2016, 2019 and 2021 edits are applied directly (not as tracked changes) and the comment commands are
not available; **Ctrl+Z** still undoes each edit.

## PowerPoint

| Capability | How | Needs |
|---|---|---|
| **Slides that respect the template** | `create_slides` builds a whole outline, `add_slide` one slide. Both use a layout of the presentation's own template and fill its placeholders, so fonts, colours and positions come from the template. The layout names are given to the model | Microsoft 365 or Office 2024 (PowerPointApi 1.4) |
| Native shapes | `add_shape`: rectangles, ellipses, arrows, triangles, diamonds, stars, with text and fill, for simple diagrams | Microsoft 365 or Office 2024 (PowerPointApi 1.4) |
| Native tables | `add_table` | recent Microsoft 365 (PowerPointApi 1.8) **and** `"officeJs": "cdn"` in `config.json`: the offline copy of Office's library that Midad ships is older than this command, so with the default offline setting Midad falls back to a text box |
| Reading, formatting and replacing slide text | `read_presentation`, `format_text`, `replace_text` | Microsoft 365 or Office 2024 (PowerPointApi 1.4) |

**Not possible:** creating or editing PowerPoint **charts**. Microsoft's add-in interface for
PowerPoint has no chart commands at all, so no add-in can do it. Midad puts numbers on a slide as a
native table instead; for a chart, make it in Excel (Midad can: `add_chart`) and paste it.

## Between applications

Open Midad in Excel and in PowerPoint. In PowerPoint's pane a box appears: **Use what is open in
Excel**. Tick it, and your next request carries a look at the workbook: "build three slides from
these numbers". It works in every direction (Word ↔ Excel ↔ PowerPoint).

How: each pane leaves a short description of its open document with Midad's local service on your PC,
and the other panes read it from there. Nothing leaves the PC. Setting: *Let Midad in the other Office
applications see what is open here* (on by default); content is used only when you tick the box.

## Memory

The conversation is kept when you close Office and is there again when you reopen the pane (one
conversation per application). It is stored on your PC only, in `%LOCALAPPDATA%\Midad\data\store`.
**+** (New conversation) erases it. Setting: *Remember the conversation after Office is closed*.

## Always

- Works with any model on your PC: every model of every running model server is listed (Ollama,
  LM Studio, llama.cpp, Jan, or any OpenAI-compatible server).
- Asks before each change (one click turns that off); Ctrl+Z undoes.
- Arabic and English, right-to-left, light and dark.
- A self-check that tests each part on your PC, including whether the chosen model can edit.
