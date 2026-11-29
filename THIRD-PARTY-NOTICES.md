# Third-party notices

Midad's own code is under the MIT licence (see `LICENSE`) and has no third-party code dependencies.
The **release package** additionally contains two unmodified third-party components, each under its own
licence. They are downloaded by `build/fetch-deps.js` at the versions pinned in `build/deps.json` and are
not stored in this repository.

## 1. Office JavaScript API library ("office.js") — Microsoft Corporation

- Location in the package: `app\lib\office\`
- Source: npm package `@microsoft/office-js`
- Licence: *Microsoft Software License Terms — Microsoft Office JavaScript (Office.js) API library*.
  The full text is shipped as `app\lib\office\LICENSE.md`.

The library is distributed unmodified, only as part of Midad and only to let Midad work with Microsoft
Office, as its "Distributable Code" terms allow. As those terms require:

- **Microsoft is not responsible for maintaining, updating or supporting Midad.**
- Your use of the library as part of Midad is governed by Midad's licence together with this notice;
  you may not modify the library, remove its notices, or use it apart from Midad.
- Midad is an independent project. It is not affiliated with, endorsed or sponsored by Microsoft.

Microsoft's own guidance is that add-ins load office.js from its content delivery network. Midad ships a
local copy only so that it works on PCs without an internet connection; set `"officeJs": "cdn"` in
`config.json` to load it from Microsoft's CDN instead.

## 2. Node.js runtime — OpenJS Foundation and Node.js contributors

- Location in the package: `app\runtime\node.exe`
- Source: https://nodejs.org/
- Licence: MIT, together with the licences of the components bundled into the executable (V8, OpenSSL,
  ICU, libuv and others). The full text is shipped as `app\runtime\LICENSE`.

## Trademarks

Microsoft, Windows, Office, Word, Excel and PowerPoint are trademarks of the Microsoft group of companies.
Ollama, LM Studio, llama.cpp and Jan are names of their respective projects and owners. They are used here
only to say what Midad works with.

## Website font (not part of the installed product)

The landing page in `docs/` uses **IBM Plex Sans Arabic**, © IBM Corp., under the SIL Open Font
License 1.1 (`docs/assets/fonts/IBM-Plex-Sans-Arabic-LICENSE.txt`). The installed add-in uses the fonts
already on the PC and ships none.
