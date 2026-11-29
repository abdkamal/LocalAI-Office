**Midad** puts a private AI assistant inside Word, Excel and PowerPoint. It runs entirely on your PC
with Ollama, LM Studio or any local model server: no cloud, no account, no telemetry.

### Install
1. Download **Midad-Setup** below and run it. Windows may warn that the publisher is unknown (the
   installer is not code-signed yet): *More info → Run anyway*.
2. Click **Install**; answer **Yes** when Windows asks about a certificate for "localhost".
3. Leave **Get an AI model now** ticked on the last page.
4. Open Word, Excel or PowerPoint and click **Midad** on the Home tab.

Needs Windows 10/11 and Office 2016 or later. Midad does not start with Windows. It works with any
model you have in Ollama, LM Studio, llama.cpp or Jan; how well it edits depends on the model's size.

### Please read
This is the first public release. Inside real Office it has so far been used in **Word on one PC**;
Excel, PowerPoint and the newest Word features (tracked changes, comment replies) are covered by
automated tests but have not yet been tried in the real applications. If something does not work,
*Settings → Run a self-check → Copy report* and [open an issue](https://github.com/abdkamal/LocalAI-Office/issues/new/choose):
that report is exactly what is needed to fix it.

### Check your download
SHA-256 checksums are in the `.sha256` files next to each download.
`certutil -hashfile Midad-Setup-1.0.0.exe SHA256` prints the value to compare.

### What's inside
See the [changelog](https://github.com/abdkamal/LocalAI-Office/blob/main/CHANGELOG.md),
[security notes](https://github.com/abdkamal/LocalAI-Office/blob/main/SECURITY.md) and
[help](https://github.com/abdkamal/LocalAI-Office/blob/main/docs/troubleshooting.md).

---

**مداد** مساعد ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint، يعمل كليًّا على جهازك: بلا سحابة وبلا حساب
وبلا تتبّع. نزّل **Midad-Setup** وشغّله، اضغط «تثبيت»، واختر «نعم» عندما يسألك Windows عن شهادة localhost،
ثم افتح Office واضغط زر «مداد». مداد لا يعمل مع بدء Windows.
