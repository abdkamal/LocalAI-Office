# Privacy

**Midad collects nothing.** There is no account, no telemetry, no analytics, no crash reporting, no
update check and no advertising. Phenix, the maker of Midad, receives no data from your use of it.

## Where your text goes

| Step | From → to | Leaves your PC? |
|---|---|---|
| You ask something | Office → Midad pane | No |
| The pane sends the request | pane → Midad service on `127.0.0.1` | No |
| The service forwards it | Midad service → your model server (Ollama, LM Studio…) on `127.0.0.1` | No |
| The answer comes back the same way | | No |

The request contains your question, the conversation so far, your selection if *Include my selection*
is ticked, and a short look at the open document (its beginning, or the top of the sheet, or the slide
texts) so the model can answer about it. Nothing else is read.

**The one exception is one you would set up yourself:** if you edit `config.json` to use a model server
on another machine, the same request goes to that machine. The pane marks such a server as
"on another machine".

## What is stored on your PC

- **Settings** (chosen model, language, your standing instructions): in Office's own web-view storage
  for `https://localhost`, under your Windows user.
- **Conversations:** saved on your PC (`%LOCALAPPDATA%\Midad\data\store`) so that the conversation is still
  there when you reopen Office. *New conversation* (**+**) erases it; the setting *Remember the conversation*
  turns saving off. Uninstalling deletes it.
- **What is open, for the other Office applications:** each pane leaves a short look at its open document
  (up to about 6,000 characters) in the same folder, so that, for example, PowerPoint's pane can use the
  workbook open in Excel. It is put into a request only when you tick *Use what is open in …*. The setting
  *Let Midad in the other Office applications see what is open here* turns it off.
- **Logs** (`%LOCALAPPDATA%\Midad\data\logs`): when the service started and stopped, errors, and script
  errors from the pane. No document text, questions or answers.
- **The self-check report:** shows versions and yes/no results, never document text. It goes nowhere
  unless you copy it and send it to someone.

## When Midad uses the internet

Only when you ask it to:

- *Get an AI model* downloads Ollama and a model.
- Clicking a link in the pane opens your browser.

Day-to-day use works with the network cable unplugged. (Setting `"officeJs": "cdn"` in `config.json`
makes the pane load Microsoft's Office library from Microsoft's servers instead of the bundled copy;
the default is the bundled copy.)

## Other software

Microsoft Office, Windows, and the model server you install have their own privacy terms and settings.
Midad does not change them.
