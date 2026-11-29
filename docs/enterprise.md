# For IT departments

Midad is designed for places where documents may not go to a cloud service. This page covers
deployment and the questions a security review usually asks. See also [SECURITY.md](../SECURITY.md).

## What it needs

- Windows 10 / 11, Office 2016 or later (Click-to-Run or MSI, 32- or 64-bit).
- A model server reachable from the PC: on the PC itself, or a shared one on your network.
- No outbound internet access at run time.

## Silent installation

```bat
Midad-Setup-1.0.0.exe /S
```

Per user, no elevation. Windows still shows its own confirmation for the certificate, once per user.
To avoid that prompt, trust the certificate machine-wide from an elevated context:

```bat
Midad-Setup-1.0.0.exe /S /MACHINETRUST
```

Note that Midad installs into the profile of the user who runs Setup, so run it as the target user
(for example from a logon script) rather than as a different administrator account.

Exit codes: `0` success, `10` the user declined the certificate, `1` other failure
(details in `%TEMP%\midad-install.log`). Silent uninstall: `"%LOCALAPPDATA%\Midad\Uninstall.exe" /S`.

## Using one model server for many PCs

Install the model server (for example Ollama with `OLLAMA_HOST=0.0.0.0`) on a machine with a GPU, then
on each PC edit `%LOCALAPPDATA%\Midad\data\config.json`:

```json
{
  "defaultBackend": "office",
  "backends": {
    "office": { "label": "Office AI server", "url": "http://ai-server.example.lan:11434", "apiKey": "" }
  }
}
```

The pane shows "on another machine" next to such a server. Text then travels over your network to that
machine: secure that path (TLS reverse proxy with an `https://` URL, firewall rules) as your policy
requires. `apiKey`, if set, is sent as a Bearer token by the local service and never reaches the pane.

## Policies that can block Midad

| Policy / control | Effect | What to do |
|---|---|---|
| Office: block web add-ins, or allow only store / catalog add-ins | The Midad button does not appear | Allow developer (registry) sideloading for the users concerned, or publish the generated manifests (`%LOCALAPPDATA%\Midad\data\manifests`) from a trusted shared-folder catalog |
| Office: require application add-ins to be signed by a trusted publisher | The starter COM add-in is not loaded, so the service does not start with Office | Users start it from the Start menu entry **Midad**; or sign `Midad.Starter.dll` with your own certificate |
| PowerShell execution policy enforced by Group Policy | Setup's script does not run | Sign the scripts in `app\windows`, or run the equivalent steps with your deployment tool |
| Application allow-listing (AppLocker, WDAC) | `node.exe` / `Midad.exe` under `%LOCALAPPDATA%` are blocked | Allow the publisher after signing, or the path/hash |
| Attack surface reduction: "Block Office applications from creating child processes" | Should not apply: the starter asks Task Scheduler to run the user's own task, so Office creates no process. Not yet verified against this rule. | If the service does not start, use the Start menu entry **Midad** and report it |

## What to tell a security review

- Listens on `127.0.0.1` only; checks `Host`, `Origin` and content type; forwards only chat and model
  listing to the configured model servers.
- Adds one self-signed, non-CA, serverAuth-only certificate for `localhost` to the user's trusted roots.
  The private key is generated on the PC and stays in the user's profile.
- Runs only while Office is open. Nothing at start-up, no Windows service, no driver, no elevation.
- No telemetry, no update check, no outbound connection of its own.
- The code is small enough to read: the service is one file, the pane seven.
- Unsigned binaries today. Building from source is one command (`npm run release`), so you can build,
  sign with your own certificate, and deploy that.

## Configuration reference (`config.json`)

| Key | Default | Meaning |
|---|---|---|
| `port` | `3443` | HTTPS port on localhost. Changing it requires running `Install.ps1 -Port <n>` so the manifests match. |
| `backends` | Ollama, LM Studio, llama.cpp, Jan on their default local ports | `{ id: { label, url, apiKey?, enabled? } }`. `url` is the server root; Midad appends `/v1/...`. |
| `defaultBackend` | `ollama` | Used when the user has not chosen and several are running. |
| `officeJs` | `local` | `cdn` loads Microsoft's office.js from Microsoft's CDN instead of the bundled copy (needs internet). |
| `strictHeaders` | `true` | `false` removes the Content-Security-Policy header (only for diagnosing a web-view problem). |
| `pfxPassword` | random | Protects the certificate file. Do not copy between PCs. |
