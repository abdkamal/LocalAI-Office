<p align="center">
  <img src="docs/assets/logo-512.png" width="96" alt="Midad logo">
</p>
<h1 align="center">Midad · مداد</h1>
<p align="center"><b>Private AI inside Word, Excel and PowerPoint. Runs entirely on your PC.</b><br>
No cloud, no account, no telemetry. Free and open source, by Phenix.</p>
<p align="center">
  <a href="https://github.com/abdkamal/LocalAI-Office/releases/latest"><img alt="Latest release" src="https://img.shields.io/github/v/release/abdkamal/LocalAI-Office?label=release&color=26318F"></a>
  <a href="https://github.com/abdkamal/LocalAI-Office/actions/workflows/ci.yml"><img alt="Tests" src="https://github.com/abdkamal/LocalAI-Office/actions/workflows/ci.yml/badge.svg"></a>
  <a href="LICENSE"><img alt="MIT licence" src="https://img.shields.io/badge/licence-MIT-26318F"></a>
  <img alt="Windows 10 and 11" src="https://img.shields.io/badge/Windows-10%20%7C%2011-26318F">
  <img alt="No telemetry" src="https://img.shields.io/badge/telemetry-none-1E7B4A">
</p>
<p align="center">
  <a href="https://github.com/abdkamal/LocalAI-Office/releases/latest"><b>Download for Windows</b></a> ·
  <a href="https://abdkamal.github.io/LocalAI-Office/">Website</a> ·
  <a href="README.ar.md">العربية</a> ·
  <a href="docs/features.md">Features</a> ·
  <a href="docs/models.md">Models</a> ·
  <a href="docs/troubleshooting.md">Help</a> ·
  <a href="SECURITY.md">Security</a>
</p>

<p align="center">
  <img src="docs/assets/screens/answer-en.png" width="260" alt="Midad summarising a document">
  <img src="docs/assets/screens/confirm-en.png" width="260" alt="Midad asking before it changes the document">
  <img src="docs/assets/screens/edit-ar.png" width="260" alt="Midad in Arabic, after formatting a document">
</p>
<p align="center"><sub>The real task pane, rendered by the automated tests.</sub></p>

## What it does

Midad adds a side pane to Word, Excel and PowerPoint. You talk to an AI model that runs on your own
computer, so the text of your documents never leaves it.

- **Ask about the open document.** "Summarize this in three points." Midad attaches a short look at the
  document, sheet or slides to your question.
- **Work on the selection.** One click to summarize, rewrite, proofread, shorten, expand or translate.
  In Excel: explain cells, find insights, suggest a formula.
- **Tell it what to change.** "Make every *sales* bold and highlighted", "add a Total column",
  "add a closing slide". Midad edits the document itself and asks you first.
- **Word:** edits arrive as **tracked changes** you accept or reject, and Midad can reply in comment
  threads with what it changed and why.
- **Excel:** explains formulas and traces where a number comes from, with **clickable cell
  references**; protects formulas when assumptions change; finds errors; PivotTables and charts.
- **PowerPoint:** builds slides from your description with **the template's own layouts**, fonts and
  colours; native shapes and tables.
- **Between applications:** build slides from the workbook open in Excel, in the same session.
- **Remembers the conversation** between sessions, on your PC only. Attach text, CSV or Word files.
- **Any local model.** Ollama, LM Studio, llama.cpp, Jan, or any server with an OpenAI-compatible API.
  The editing commands are built into Midad, so the model does **not** need "tool calling" support.
- **Arabic and English**, right-to-left, light and dark, following Office.

## Install

1. Download **`Midad-Setup-x.y.z.exe`** from the [latest release](https://github.com/abdkamal/LocalAI-Office/releases/latest) and run it.
   Windows may say *"Windows protected your PC"* because the installer is not code-signed yet: choose
   **More info → Run anyway**.
2. Click **Install**. When Windows asks about a certificate for "localhost", choose **Yes**
   ([why?](SECURITY.md#the-localhost-certificate)).
3. On the last page, leave **Get an AI model now** ticked. It installs [Ollama](https://ollama.com) and
   downloads a model that fits your PC. This is the only step that needs the internet.
4. Open Word, Excel or PowerPoint and click **Midad** on the **Home** tab.

No administrator rights are needed. Midad does **not** start with Windows: it starts when you open
Office and stops by itself a few minutes after you close it. To remove it: *Windows Settings → Apps →
Midad → Uninstall*.

**You need:** Windows 10 or 11, Microsoft Office 2016 or later (Microsoft 365, 2019, 2021, 2024), and
about 8 GB of RAM for a small model. A GPU or 16 GB+ makes answers faster.

## How it works

```
 Word / Excel / PowerPoint                         your PC only
┌──────────────────────────┐    https://localhost   ┌────────────────────┐   http://127.0.0.1   ┌──────────────────┐
│  Midad task pane          │ ─────────────────────▶ │  Midad service      │ ───────────────────▶ │  Model server      │
│  (Office.js, plain ES5)   │ ◀───────────────────── │  (Node.js, ~300     │ ◀─────────────────── │  Ollama, LM Studio │
│  runs the edit commands   │      text stream       │   lines, no deps)   │                      │  llama.cpp, Jan…   │
└──────────────────────────┘                        └────────────────────┘                      └──────────────────┘
```

- The **pane** builds the request, shows the answer, and carries out edit commands through Office's own
  JavaScript API. The model writes a command as a small block of text; the pane parses it leniently,
  shows you what it is about to do, and runs it. That is why any model works.
- The **service** listens on `127.0.0.1` only. It serves the pane over HTTPS (Office requires that) and
  forwards chat requests to the model server. It writes no request or answer to disk.
- A tiny **starter** add-in asks for the service when an Office application opens; `Midad.exe` stops it
  when Office is closed.

More in [docs/architecture.md](docs/architecture.md). The full list of capabilities, with what each needs
and what the Office platform does not allow (PowerPoint charts, for one), is in
[docs/features.md](docs/features.md).

## Which model?

Setup picks one for you. If you choose yourself, see [docs/models.md](docs/models.md): it lists what was
actually measured with Midad, and `node tests/eval/run.js --model <name>` measures any other model on
your machine. Small models make mistakes; that is why Midad asks before each change, and why **Ctrl+Z**
in the document undoes anything it did.

## Honest notes

- **Not in Microsoft AppSource.** The store does not accept add-ins served from your own PC, and serving
  from your own PC is what keeps Midad private. So it is installed by download.
- **The installer is not code-signed yet**, hence the SmartScreen warning. Every release lists SHA-256
  checksums, and you can build the installer yourself from this repository.
- **Testing.** Unit tests, browser tests of the pane, and a real install, upgrade and uninstall on
  Windows run on every change. **Inside real Office it has so far been used in Word on one PC**
  (Windows 11, Office Click-to-Run, 32-bit): Setup, the pane, quick actions and a whole-document request
  worked there. Excel and PowerPoint, and the newest Word features (tracked changes, comment replies),
  have not yet been tried in the real applications: they were written from Microsoft's documentation
  and checked against a stand-in. The
  pane is written to also load in the Internet Explorer engine that volume-licensed Office 2016/2019
  uses, but that combination is the least tested. *Settings → Run a self-check* tells you how your PC does.
- **Windows only** for now.

## Build it yourself

Needs Node.js 20+, and for the installer NSIS and a C# compiler (`apt-get install nsis mono-mcs`, or
`choco install nsis` on Windows where `csc.exe` is already present).

```bash
npm test                 # unit tests (no dependencies)
npm run test:e2e         # browser tests (needs Playwright: npm i --no-save playwright)
npm run release          # downloads node.exe + office.js (checksums pinned), builds dist/Midad-Setup-x.y.z.exe
npm run dev              # the pane at http://localhost:3443 with a fake Office, for development
```

The project has **no runtime dependencies**: the service uses Node built-ins only and the pane is plain
JavaScript. See [CONTRIBUTING.md](CONTRIBUTING.md).

## Licence

MIT © Phenix. See [LICENSE](LICENSE). The release package also contains Microsoft's Office JavaScript
library and the Node.js runtime under their own licences: see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

Midad is an independent project, not affiliated with or endorsed by Microsoft. Microsoft, Windows,
Office, Word, Excel and PowerPoint are trademarks of the Microsoft group of companies.
