# Help

Start with **Settings (top right of the pane) → Run a self-check**. It tests every part on your PC and
says which one is failing. *Copy report* gives you a text without any document content that you can
attach to an issue.

## The Midad button is not on the Home tab

1. Close **all** Word, Excel and PowerPoint windows, then open one again.
2. Look in **Insert → Add-ins → My Add-ins → Developer Add-ins** and choose Midad.
3. Still nothing: run `Midad-Setup.exe` again. It repairs the installation and keeps your settings.
4. In some companies, add-ins that are not from the store are blocked by policy. Ask your IT department;
   [enterprise.md](enterprise.md) has what they need.

## The pane says it cannot load, or shows an error from localhost

The local service is not running.

- Open **Midad** from the Start menu. That starts the service. Then press *Retry* in the pane, or
  close and reopen it.
- If this happens every time you open Office, the starter add-in is being blocked. In Word:
  *File → Options → Add-ins → Manage: COM Add-ins → Go* and make sure **Midad starter** is ticked. If it
  is listed under *Disabled items*, enable it there.
- Run Setup again to repair.

## "No model server is running"

Midad needs a program that runs AI models on your PC.

- Easiest: Start menu → **Midad - Get an AI model**.
- Or install [Ollama](https://ollama.com/download) yourself and run `ollama pull gemma3:4b` in a Command
  Prompt.
- Using LM Studio: open its *Developer* tab and press **Start Server**, and load a model.

## Answers are slow

- The first answer after opening Office is the slowest: the model is being loaded into memory.
- Without a graphics card a small model writes a few words per second. Pick a smaller model
  ([models.md](models.md)), keep *Deep thinking* off, and keep *Document context* on *Small*.
- Close programs that use a lot of memory.

## The model says it changed the document but nothing happened, or it changed the wrong thing

Small models make mistakes. Keep *Ask me before each change* on and read the card before pressing
**Apply**; press **Ctrl+Z** in the document to undo. The self-check line *Model can edit documents*
tells you whether the chosen model follows Midad's command format at all. A larger model helps most.

## "The model ran out of room" or "The model returned nothing"

The request did not fit the model's **context window**: the amount of text it can hold at once. Ollama
gives every model 4,000 tokens by default, whatever the model's size, and that is small for working on
whole documents.

- **Ollama:** open Ollama's settings and raise *Context length* to 8k or 16k (more needs more memory).
  Then, in Midad's Settings, set *Document context* to *Medium*.
- Press **+** to start a new conversation: earlier turns take room too.
- Select the part you want worked on instead of asking about the whole document.

Midad retries once by itself when a model answers with nothing; the message you see says which case it was.

## "The request is larger than this model's context window"

Select less text, press **+** to start a new conversation, or set *Document context* to *Small*. In
Ollama you can also raise the context length (Ollama settings, or the `OLLAMA_CONTEXT_LENGTH` variable).

## Windows asked about a certificate and I chose No

Run Setup again and choose **Yes**. Office cannot show Midad without it. What the certificate is and is
not: [SECURITY.md](../SECURITY.md#the-localhost-certificate).

## Port 3443 is used by something else

Setup notices and picks the next free port by itself. To choose one: `Midad-Setup.exe` cannot take a
port, but the script can: `powershell -ExecutionPolicy Bypass -File "%LOCALAPPDATA%\Midad\app\windows\Install.ps1" -Port 3500`.

## Where are the logs?

`%LOCALAPPDATA%\Midad\data\logs` — `server.log` (the service), `service.log` (starting and stopping),
`install.log` (the last Setup run). They contain no document text.

## Removing Midad completely

*Windows Settings → Apps → Midad → Uninstall*. Ollama and the downloaded models are separate programs:
remove Ollama from the same list if you no longer want it.
