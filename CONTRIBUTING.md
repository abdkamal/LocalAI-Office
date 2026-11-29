# Contributing to Midad

Thank you for helping. Midad is small on purpose; these notes keep it that way.

## Ground rules

1. **Nothing leaves the PC.** No telemetry, no update check, no remote resource, no dependency that
   phones home. A change that makes the pane or the service contact anything other than the configured
   model server will not be merged.
2. **No runtime dependencies.** The service uses Node built-ins only. The pane is plain JavaScript with
   no framework and no build step.
3. **The pane is ES5.** No arrow functions, `let`/`const`, template strings, `async`/`await`, classes,
   `fetch`. Older Office builds show add-ins in Internet Explorer 11, where one line of newer syntax
   stops the whole pane. `npm test` enforces this.
4. **Every text in every language.** Add interface texts to `src/pane/js/i18n.js` in English and Arabic.
   `npm test` fails if one is missing.
5. **Say what was verified.** If you could not test inside real Office, say so in the pull request.

## Getting started

```bash
git clone https://github.com/abdkamal/LocalAI-Office && cd LocalAI-Office
npm test                                  # no install needed
npm run dev                               # http://localhost:3443/taskpane.html?host=Word  (fake Office)
npm i --no-save playwright && npx playwright install chromium
npm run test:e2e
```

`?host=Word|Excel|PowerPoint|none`, `&lang=ar-SA`, `&old=1` (an Office with only the 1.1 APIs) choose
what the fake Office pretends to be. Start Ollama, and the dev pane talks to real models.

## Where things are

See [docs/architecture.md](docs/architecture.md). In short: `src/pane` (the add-in), `src/server.js`
(the local service), `src/native` (starts and stops the service), `src/windows` + `build/setup.nsi`
(installation), `tests` (unit, browser, model evaluation, Windows verification).

## Adding a document command

1. Add it to the host's table in `src/pane/js/tools.js`: `schema` (what the model is told), `run`
   (promise chain on the Office API, returning a short English sentence), `label` (what the user sees on
   the confirmation card, from `i18n.js`), and `mutates: true` if it changes anything.
2. Check the API set it needs with `need('WordApi', '1.3', ...)` so older Office builds get a clear message.
3. Add cases to `tests/tools-mock.js`, run `node tests/tools-mock.js --update`, and read the diff of
   `tests/golden/tools-mock.txt`: it shows exactly which Office operations your command performs.
4. Keep descriptions short. Every command costs prompt tokens on every request, and small models get
   worse as the list grows.
5. Run `node tests/eval/run.js --model <a small model>` and add a scenario to `tests/eval/scenarios.json`.

## Adding a language

Add a column to every entry of `STR` in `src/pane/js/i18n.js`, add the code to `M.languages` (and to
`RTL` if it is right-to-left), add an `<option>` in `taskpane.html`. For the installer, add a
`LangString` set in `build/setup.nsi` and a table in the `.ps1` files.

## Windows scripts

`.ps1` files must run on Windows PowerShell 5.1 and keep CRLF line ends and a UTF-8 BOM.
`node build/winfiles.js` fixes both; `pwsh build/check-ps1.ps1` checks syntax on any system.

## Releases

Change `version` in `package.json`, update `CHANGELOG.md` and `docs/release-notes.md`, merge to `main`,
then run the **Release** workflow from the Actions tab (or push a tag `vX.Y.Z`). It builds the installer
and publishes it as a GitHub release.
