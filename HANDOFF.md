# Handoff — stopped here on 2026-11-29

Local, offline AI assistant add-in for Word / Excel / PowerPoint (Arabic RTL task pane) that talks to
Ollama or LM Studio through a small local HTTPS server. This file tells the next session where the work stands.

## State of the code (consistent, syntax-checked, served by the local server)

- `server.js` — zero-dependency Node HTTPS server on `https://localhost:3443`; serves `public/`, proxies
  `/llm/<backend>/v1/(models|chat/completions)`; logs to `server.log`.
- `public/taskpane.{html,css,js}` — the pane. Chat loop with tool calling (up to 8 model calls per request),
  «تفكير عميق» checkbox (off by default → sends `reasoning_effort: "none"`, falls back if a server rejects it),
  «اسمح للمساعد بتعديل المستند مباشرة» checkbox.
- `public/tools.js` — 17 direct-edit tools: Word 5, Excel 5, PowerPoint 7 (2 basic + 5 needing PowerPointApi 1.4),
  gated at runtime with `isSetSupported`.
- `install.ps1`, `install.bat`, `start-server.ps1`, `uninstall.ps1` — hardened installer (trusted localhost cert,
  manifests in `HKCU\Software\Microsoft\Office\16.0\WEF\Developer`, autostart). `.ps1` files contain Arabic and
  must stay UTF-8 **with BOM** (Windows PowerShell 5.1).
- `tests/harness.js` — `node tests/harness.js mock` runs every tool against a recording fake Office (no model);
  `node --use-system-ca tests/harness.js e2e tests/scenarios-word.json` runs the real pane loop against a real
  model through the running server (`LAI_BASE` overrides the URL).

## Verified

- `node --check` passes for `taskpane.js` and `tools.js`; mock run: 31 ok, 7 expected refusals, 0 harness errors.
- Real model (qwen3 on Ollama 0.34.1) through the real proxy and pane loop, fake Office: red font for the whole
  document, replace text, insert a 3×3 table, plain question without tools — all correct.
- A model without native tool support (ALLaM 7b) gets a clear warning line and an honest text answer.
- Install verified on one PC (Office 2019 Retail 16.0.20625 x86, WebView2): server up, cert trusted, files served.

## Known failures and gaps (not fixed)

1. «لخّص المستند في جملة واحدة» fails with qwen3 (thinking off): the model answers that it cannot see the content
   instead of calling `read_document`. A stronger prompt and a whole-document fallback for an empty selection
   did not fix it.
2. «اجعل كلمة المبيعات عريضة ومظللة بالأصفر، ثم وسّط كل الفقرات»: the model formatted the whole document and used
   font color instead of highlight — wrong scope and wrong property.
3. Excel and PowerPoint scenarios (`tests/scenarios-mixed.json`) were never run with a real model.
4. Nothing was checked inside real Word / Excel / PowerPoint after the tools were added (only against the mock).
   Unknown: whether this Office build reports WordApi 1.3 and PowerPointApi 1.4.
5. LM Studio was not running: its streamed tool calls and `reasoning_effort` handling are untested.
6. `README-AR.md` does not mention the tools or the thinking option yet.

## Owner's direction (his last instructions, in order)

1. Tools must live in the add-in and **not depend on the model's native tool-calling**; it must work with any
   model and not only on one PC. Planned design (not started): one text protocol for all models — the system
   prompt lists the commands, the model answers with a fenced ```` ```tool ```` block holding
   `{"name": ..., "args": {...}}`, the pane finds JSON objects whose `name` is a known tool, runs them, and sends
   the results back as a user message. Drop the `tools` request field and `role: "tool"` messages.
2. Inject a short snapshot of the open document into the request (first ~1,200 characters / used range /
   slide texts) so summaries work without a tool call. This should fix failure 1.
3. A self-check button in the pane (host, Office version, supported API sets, server and model status, a harmless
   read) so each PC can be verified without guessing.
4. Prepare the project for public release and promotion: Arabic/English UI, clean release package, README in
   both languages, landing page, licence.

## Before a public release

- `config.json` holds the pfx password and is git-ignored; `config.example.json` is the template. The installer
  still reads a fixed password: make it generate a random one per install.
- `node/` (Node v22 `node.exe`, 83 MB) and `lib/office/` (office.js bundle, 83 MB) are git-ignored. A fetch or
  build script is needed so a fresh clone can produce an installable package. Check the redistribution terms of
  the office.js bundle before shipping it.
- Microsoft AppSource does not accept an add-in served from `localhost`, so distribution is by download and
  sideloading. The installer adds a trusted root certificate: this needs a security review and clear wording
  for users. Code signing costs money and is the owner's decision.
- Messages in the pane name a specific model («مثل qwen3»): make them generic.
