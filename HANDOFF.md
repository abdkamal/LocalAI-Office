# Handoff — state on 2026-11-29

The prototype "LocalAI-Office" was rebuilt into a releasable product: **Midad** (مداد), by **Phenix**
(فينكس). This file says what exists, what was verified and how, and what is still open. Read
`README.md` for the product and `docs/architecture.md` for the design.

## What the owner asked for, and where it stands

| Request | Status |
|---|---|
| Tools live in the add-in; the model need not support tool calling | Done. Text command protocol (`src/pane/js/protocol.js`); no `tools` field is ever sent. Verified with a real model that has no tool support (gemma3:4b). |
| Snapshot of the open document in each request | Done (`tools.snapshot`). Fixes the old "summarise the document" failure; verified with real models. |
| Self-check in the pane | Done: Settings → Run a self-check, with a copyable report. |
| Public release: Arabic/English UI, package, READMEs, landing page, licence | Done: see "Deliverables". |
| Output must be a ready-to-use **setup file**, no details for the user | Done: `Midad-Setup-<version>.exe`, three screens, no options. Built by `npm run release`. |
| Must **not** start at Windows sign-in / start-up; only with Office or on demand | Done: `src/native` (Office starter add-in + `Midad.exe`); auto-stops after Office closes. |
| Publisher name: Phenix (فينكس) | Done: installer, file properties, Apps & features, manifests, About, licence. |
| Random certificate password per install | Done (`Install.ps1`). |
| Not tied to one model: any model on the PC | Done: every model of every running model server is listed; `gemma3:4b` appears only as a suggested download for someone who has none. |
| Feature list (tracked changes, comment replies, cell references, formula-safe edits, error fixing, PivotTables, charts, file upload, template-respecting slides, shapes, cross-application context, conversation memory) | Done in code and covered by automated tests; **none of it run in real Office yet**. Details, required Office versions and the one impossible item (PowerPoint charts) are in `docs/features.md`. |

## Deliverables

- `dist/Midad-Setup-1.0.0.exe` — built by `npm run release` (not in git; CI uploads it as the `midad-setup` artifact, and a `v*` tag publishes it as a GitHub release).
- `src/` — pane (`pane/`), service (`server.js`), starter and launcher (`native/`), installer scripts (`windows/`), manifest template.
- `build/` — `fetch-deps.js` (pinned checksums), `native.js`, `package.js`, `setup.js` + `setup.nsi`, `make-assets.js` (icons, screenshots).
- `tests/` — unit, browser (Playwright), real-model evaluation, Windows verification.
- `.github/workflows/` — `ci.yml` (Linux tests + build; Windows install/upgrade/uninstall), `release.yml` (tag → release).
- Docs: `README.md`, `README.ar.md`, `SECURITY.md`, `PRIVACY.md`, `CONTRIBUTING.md`, `CHANGELOG.md`,
  `THIRD-PARTY-NOTICES.md`, `docs/architecture.md`, `docs/models.md`, `docs/troubleshooting.md`,
  `docs/enterprise.md`, `docs/brand.md`, `docs/marketing/launch-kit.md`, `docs/index.html` (landing page
  for GitHub Pages), `docs/assets/` (logo, social preview, screenshots, Arabic font).

## Verified, and how

- `npm test`: 36 unit tests — protocol parser (14 sloppy-output shapes), Markdown safety, text
  completeness in both languages, every document command against a recording fake Office compared with
  `tests/golden/tools-mock.txt` (identical to the pre-rewrite behaviour plus the additions), service
  security checks, ES5 lint.
- `npm run test:e2e`: 28 browser tests of the real pane with the real service (headless Chromium, fake
  Office, scripted model).
- CI on GitHub Actions, Windows Server 2025 runner: `Midad-Setup.exe /S` installs in about 10 s; HTTPS
  answers with a certificate Windows trusts; the certificate is non-CA, serverAuth, localhost only;
  manifests registered; nothing in Startup / Run; the on-demand task has no trigger; `Midad.exe` stops the
  service when idle; the Office starter loads through COM in 64- and 32-bit processes and starts the
  service; upgrade keeps the certificate; uninstall leaves nothing. **See the CI run for the commit you are
  on before relying on this list** — the last items were still being stabilised when this was written.
- Real models through the real pane (Ollama 0.40.19, CPU only, fake Office), 20 scenarios, one run each:
  gemma3:4b 16/20 (a model with no tool-calling support), qwen2.5:3b 15/20, llama3.2:3b 13/20,
  gemma3:1b 5/20. Both failures listed in the previous handoff ("summarise the document", "bold and
  highlight a word, then centre") now pass on three of the four. Table in `docs/models.md`.

Two bugs were found only by running real software, both fixed and now covered by tests:
1. Ollama puts a model's thinking into the answer when sent `reasoning_effort: "none"`; Ollama now gets
   `think: false`.
2. The service cut a request off when a model took more than 15 s to load.

## First run on a real PC (2026-11-29)

The owner ran `Midad-Setup-1.0.0.exe` on Windows 11 (build 26300) with Office Click-to-Run 16.0.20625 x86
and WebView2 158. Steps 1-3 worked; step 4 failed with `Import-Certificate: UI is not allowed in this
operation`, because Setup ran PowerShell with `-NonInteractive`. CI had not caught it: it only covered
`/MACHINETRUST`, which shows no question. Fixed (certificate added through the Windows store API,
PowerShell no longer non-interactive, Setup closes after an error), and CI now also installs per user
with a test helper pressing "Yes" in Windows' own dialog.

With the fixed Setup the owner got further, **inside real Word** (photo of the screen): the Midad button
is on the Home tab, the pane loads in Arabic and follows Word's dark theme, Ollama and its model
(`gemma4-26b:q4_0-it`) are found, and the quick action *Rewrite* on a selection works with Insert/Copy.
A following request ("rewrite the whole file, remove what is repeated, format it again") ended with
"the model returned nothing". Most likely the 4,000-token context Ollama gives by default was full
(command list + document context + the previous turn's long selection). Changed in response: smaller
default budgets, quick-action texts shortened in the history, an empty answer is diagnosed and retried
once, and a `rewrite_document` command exists for that kind of request. **The owner then reported that
it worked** (no details given) and asked to publish.
Still unseen in real Office: any edit command, tracked changes, Excel, PowerPoint, start with Office
after a reboot, the self-check report.

## NOT verified — do this before announcing

0. **The newest commands call Office interfaces that were written from documentation and exercised only
   against the recording stand-in**: `document.changeTrackingMode`, `body.getComments()` / `comment.reply()` /
   `range.insertComment()` (WordApi 1.4); `pivotTables.add` + hierarchies (ExcelApi 1.8), `range.select()`;
   `presentation.slideMasters[0].layouts`, `slides.add({ layoutId, slideMasterId })`, `shapes.addGeometricShape`,
   `shapes.addTable` (PowerPointApi 1.3 / 1.4 / 1.8). A wrong property name would show up as an error line
   in the pane, not as a crash. Try each once in real Office: a tracked edit, a comment reply, a pivot table,
   `create_slides` with a layout name, a shape, a table, a click on a cell reference.

1. **Nothing was run inside real Word / Excel / PowerPoint in this round.** No Office was available.
   On a real PC: run Setup, open each application, click Midad, run the self-check, try one edit in each.
2. **The Office starter add-in has never been loaded by real Office.** It is registered the standard way
   (per-user COM add-in, `LoadBehavior` 3) and loads through COM in CI, but check: after a reboot, open
   Word *without* starting Midad first and click the button. If the pane shows a load error, look at
   File → Options → Add-ins → COM Add-ins. Fallback for users: Start menu → Midad.
3. **Timing at first start:** Office may ask for the ribbon icons before the service is up (a second or
   so after Office starts). Expect a default icon once at worst; verify.
4. **The Windows certificate prompt during Setup:** Setup hides its own window so the prompt is not
   covered. Confirm on Windows 10 and 11 that the prompt is visible and in front.
5. **Internet Explorer 11 / EdgeHTML web views** (volume-licensed Office 2016/2019): the pane is written
   and linted for them but has never run in one.
6. **LM Studio, llama.cpp, Jan:** only Ollama was run. Unknown: how each reacts to `reasoning_effort`.
7. **`Get-Model.ps1`:** never run end to end (a 2 GB download). Check Ollama's silent-install switch
   (`/SILENT`) and that the signature check passes.
8. **PowerPoint commands** against real slides; **Excel** `getUsedRange` on an empty sheet.
9. **Defender ASR / AppLocker** environments (see `docs/enterprise.md`).
10. Arabic texts in the installer and pane were written by the assistant: have a native speaker skim them.

## The bundled Office library is ageing

`build/deps.json` pins `@microsoft/office-js` 1.1.110 (April 2025), the last classic release on npm;
Microsoft no longer updates that package. Checked against its files: tracked changes, comments,
PivotTables, slide layouts and shapes are in it; PowerPoint tables (`shapes.addTable`) are not, so
`add_table` only works with `"officeJs": "cdn"`. Newer Office features will need either the CDN
setting (which needs internet when the pane opens) or a build step that mirrors Microsoft's CDN files.

## Decisions only the owner can make

- **Name.** "Midad" was chosen (ink; Arabic root, easy to say). It is a common word and other
  organisations use it in other fields. No trademark search was done: do one, and check the domain and
  social handles, before paid promotion. Renaming is cheap: `product.json`, `package.json`, `i18n.js`
  (`brand`), `setup.nsi` (`NAME`), the C# files and the docs.
- **Code signing.** The installer, `Midad.exe` and `Midad.Starter.dll` are unsigned, so SmartScreen
  warns, and some companies block unsigned Office add-ins. A certificate costs money.
- **Licence.** MIT, copyright "Phenix". Change `LICENSE` if you want something else.
- **office.js redistribution.** Its Microsoft licence allows shipping it unmodified inside an app that
  works with Office, with notices (done in `THIRD-PARTY-NOTICES.md` and in the installer text). Microsoft
  recommends loading it from their CDN instead; `"officeJs": "cdn"` does that. This is not legal advice.
- **Repository name** is still `LocalAI-Office`; links use it. GitHub redirects after a rename, but update
  `product.json` → `repo`.

## Publishing status

Done on 2026-11-29 at the owner's request:
- Pull request [abdkamal/LocalAI-Office#1](https://github.com/abdkamal/LocalAI-Office/pull/1) merged into `main`.
- Release `v1.0.0`: made by the Release workflow, started with its "Run workflow" button (it creates the
  tag itself). The assistant's session cannot push tags, only its own branch. For the next version: change
  `version` in `package.json`, merge, then Actions → Release → Run workflow.
- Repository pages: README (EN/AR) with badges, features, models, security, privacy, support, code of
  conduct, issue and pull-request templates, landing page in `docs/`.

Only the owner can do these (repository settings; no tool here can):
1. **Make the repository public** (Settings → General → Danger Zone → Change visibility). It is private:
   until then nobody else can see the code, the release or the website. History was checked first: no
   secrets, certificates, logs or personal details in any commit; all commits use no-reply addresses.
2. **Enable GitHub Pages** (Settings → Pages → Deploy from a branch → `main`, folder `/docs`). Free on a
   public repository. The site will be at `https://abdkamal.github.io/LocalAI-Office/`.
3. **About box** (gear icon on the repository page): description, website and topics are ready in
   `docs/marketing/launch-kit.md`, section 3. Upload `docs/assets/social-preview.png` under Settings →
   General → Social preview.
4. Then promote with `docs/marketing/launch-kit.md`. Before a wide announcement, try Excel and PowerPoint
   in the real applications (see "NOT verified").

## Development notes

- `.ps1` files: Windows PowerShell 5.1, CRLF, UTF-8 **with BOM**. `node build/winfiles.js` fixes,
  `pwsh build/check-ps1.ps1` checks.
- Never start a long-running program with `Start-Process` from `Install.ps1`: it inherits Setup's output
  pipe and Setup waits for it. Use `Start-MidadService`.
- Per-user COM registration is ignored by elevated processes; that is why CI mirrors it under HKLM for
  the starter checks.
- Changing a command's prompt text: run `node tests/eval/run.js --model <small model>` before and after.
  Every word costs tokens on every request.
