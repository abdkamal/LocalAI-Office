# How Midad is built

Three small parts, all on the user's PC. No part needs the internet.

```
 Word / Excel / PowerPoint
┌───────────────────────────┐   https://localhost:3443   ┌─────────────────────┐   http://127.0.0.1:11434   ┌──────────────┐
│ Task pane   src/pane/      │ ─────────────────────────▶ │ Service src/server.js│ ──────────────────────────▶ │ Model server  │
│ Starter     src/native/    │ ◀───────────────────────── │ started by Midad.exe │ ◀────────────────────────── │ (Ollama, …)   │
└───────────────────────────┘                            └─────────────────────┘                            └──────────────┘
```

## 1. The task pane — `src/pane/`

Plain HTML, CSS and JavaScript loaded by Office in its web view. No framework, no bundler.

| File | Job |
|---|---|
| `js/compat.js` | Small helpers and a Promise fallback. Everything is **ES5** so the pane also loads in the Internet Explorer 11 and EdgeHTML web views that older Office builds use. `tests/unit` rejects newer syntax. |
| `js/i18n.js` | Every text in English and Arabic. Adding a language = adding a column. |
| `js/net.js` | `XMLHttpRequest` streaming of chat completions (works where `fetch` does not exist). |
| `js/protocol.js` | The **text command protocol** (below). Pure functions, unit-tested in Node. |
| `js/markdown.js` | A safe Markdown renderer: builds DOM nodes with `textContent` only. |
| `js/tools.js` | The document commands for Word, Excel, PowerPoint; the document snapshot; the diagnostics. |
| `js/app.js` | The pane itself: conversation, confirmation cards, settings, self-check. |

### The text command protocol

Midad does not use a model's native "tool calling": many local models have none, and each server
streams it differently. Instead:

1. The system prompt lists the commands available in this Office application, as short signatures.
2. To act, the model writes a fenced block:

   ````
   ```tool
   {"name": "format_text", "args": {"scope": "match", "match": "sales", "bold": true}}
   ```
   ````

3. The pane finds the commands in whatever the model wrote. The parser is deliberately forgiving: wrong
   fence language, bare JSON, `<tool_call>` tags, single quotes, trailing commas, arguments written next
   to the name (see `tests/unit/protocol.test.js` for the full list). A command whose name is not one of
   Midad's is never run.
4. Commands that change the document are shown to the user first (unless they turned that off). The
   results go back to the model as an ordinary message, and the loop continues until the model answers
   in plain text (at most 8 rounds; a model repeating the same command is stopped).

### The document snapshot

Each request carries a short, automatically built `[Context]`: the beginning of the Word document, the
top of the Excel sheet with its addresses, or the slide texts, plus the user's selection. This is what
lets a model answer "summarize the document" in one step. Its size is a setting (small / medium / large).

## 2. The local service — `src/server.js`

About 300 lines of Node.js with no dependencies. It serves the pane over HTTPS, because Office accepts
nothing else, and forwards `/llm/<server>/v1/chat/completions` and `/v1/models` to the model servers
listed in `config.json`, because a web page cannot call them directly. Its protections are listed in
[SECURITY.md](../SECURITY.md) and tested in `tests/unit/server.test.js`.

`/api/status` reports which model servers are running and what models they have; the pane uses it to
pick one without asking the user anything.

## 3. Starting and stopping — `src/native/`

Nothing of Midad runs at Windows start-up.

- `Midad.Starter.dll` is a COM add-in registered for the current user. Office loads it when Word, Excel
  or PowerPoint opens; it runs the user's `Midad (<user>)` task in Task Scheduler (a task with no
  trigger), or starts `Midad.exe` directly if the task is missing. It touches nothing else.
- `Midad.exe` starts `node.exe server.js` without a window, restarts it if it crashes, and stops it two
  minutes after the last Office application closed, provided nobody used the service in the last five.
- The Start menu entry **Midad** starts the service on demand and opens the pane as a plain chat page
  in the browser, where the self-check also works.

## Installing — `src/windows/`, `build/setup.nsi`

`Midad-Setup.exe` (NSIS) unpacks the files to `%LOCALAPPDATA%\Midad\app` and runs `Install.ps1`, which
creates the per-installation certificate, writes the three manifests for the chosen port, registers
them and the starter with Office, and tests the result through Windows' own certificate checks.
`Get-Model.ps1` installs Ollama and a model. `Uninstall.ps1` removes everything.

## Tests

| Command | What it covers |
|---|---|
| `npm test` | Protocol parser, Markdown renderer, texts, every document command against a recording fake Office (compared with `tests/golden/`), and the service's security checks. |
| `npm run test:e2e` | The real pane in headless Chromium with the real service, a fake Office host and a scripted model: first run, confirmation, edits, errors, Arabic, self-check. |
| `node tests/eval/run.js --model X` | The same pane against a **real** model server: does model X actually drive Midad? |
| CI, Windows job | Runs `Midad-Setup.exe` on real Windows, checks the installation (`tests/windows/verify.ps1`), upgrades, uninstalls, checks nothing is left. |

None of these run inside real Office: that still needs a person and the self-check screen.
