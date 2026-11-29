# Changelog

## 1.0.0

First public release, under the name **Midad** (previously the private prototype "LocalAI-Office").

### New
- **Works with any model.** Document commands no longer depend on a model's native tool calling: the
  model writes a small text block and the pane parses and runs it.
- **Answers about the open document** without an extra step: a short snapshot of the document, sheet or
  slides is attached to each request.
- **Asks before each change** to the document, with one click to turn that off. Ctrl+Z undoes edits.
- **One-file Setup** (`Midad-Setup-x.y.z.exe`): three screens, no options, no administrator rights;
  appears in Windows Settings > Apps; upgrades in place; uninstalls cleanly.
- **Never starts with Windows.** The local service starts when Word, Excel or PowerPoint opens, or on
  demand from the Start menu, and stops after Office is closed.
- **Get an AI model:** installs Ollama and downloads a model that fits the PC, without a command line.
- **Arabic and English** interface, right-to-left support, follows Office's language and dark theme.
- **Self-check** screen that tests every part on the PC and produces a report without document text.
- First-run guidance when no model server or no model is found; automatic detection of Ollama,
  LM Studio, llama.cpp and Jan.
- Answers are shown with formatting and can be inserted into Word with that formatting.
- Excel quick actions (explain, insights, suggest a formula); `read_document` can page through long documents.
- **Word:** edits recorded as tracked changes; reading, replying to and adding review comments.
- **Excel:** `trace_cells` (where a number comes from), clickable cell references in answers, formulas
  protected from being overwritten by plain values, `find_errors`, PivotTables.
- **PowerPoint:** slides built with the template's layouts (`create_slides`), native shapes and tables.
- **Between applications:** a pane can use what is open in another Office application.
- **Memory:** the conversation is kept between sessions, on the PC only. Files can be attached.

### After the first runs on a real PC
- Setup failed at the certificate step ("UI is not allowed in this operation"); fixed, and CI now
  covers the per-user path with Windows' own question.
- An empty answer from the model is now explained (context window full, or thinking only) and retried once.
- Requests are smaller by default so they fit a 4,000-token context window; a quick action on a long
  text no longer stays in the conversation in full.
- `rewrite_document` for "rewrite the whole file"; quick actions wrap instead of scrolling.

### Security
- Certificate password is random per installation; the certificate is end-entity, localhost-only.
- The service checks `Host`, `Origin` and content type, limits request size, sends a
  Content-Security-Policy, and never logs request or response bodies.
- Model output is rendered as text only.
- Release builds pin and verify the checksums of `node.exe` and office.js.

### Compatibility
- The pane is written in ES5 with XHR streaming so it also loads in the Internet Explorer 11 and
  EdgeHTML web views of older Office builds (written for them; not yet tested on them).
- Ollama: thinking is switched off with `think: false`. With `reasoning_effort: "none"`, current Ollama
  versions put the model's thinking into the answer.

### Known limits
- Not verified inside every Office version: see the README's "Honest notes".
- LM Studio, llama.cpp and Jan are supported through their OpenAI-compatible API but were not run
  against this release.
- The installer is not code-signed.
