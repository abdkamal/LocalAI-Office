# Midad launch kit · عُدّة إطلاق «مداد»

Ready-to-use copy for announcing Midad. English comes first, then Arabic. Items marked "EN only" are written for English-language sites.

<div dir="rtl" lang="ar">

نصوص جاهزة للإعلان عن «مداد». يرد النص الإنجليزي أولًا ثم العربي. والبنود الموسومة بعبارة "EN only" مكتوبة لمواقع لغتها الإنجليزية.

</div>

**Links · الروابط**

- Repository · المستودع: https://github.com/abdkamal/LocalAI-Office
- Download · التنزيل: https://github.com/abdkamal/LocalAI-Office/releases/latest

**Before you post · قبل النشر**

- Text in square brackets, such as `[your name]`, is a placeholder. Replace it.
- Keep the limits in the copy. They are part of the message, and readers will find them anyway.
- Do not add testimonials, user numbers, benchmarks, awards, press quotes, comparisons with named competitors, or promises about future features. None of these exist for Midad.
- The voice is plain and calm: no hype words, no exclamation marks, no emoji. See [the brand guide](../brand.md).

<div dir="rtl" lang="ar">

- ما بين معقوفين، مثل `[اسمك]`، موضع يُملأ قبل النشر.
- تبقى الحدود في النص. هي جزء من الرسالة، والقارئ سيكتشفها على أي حال.
- لا تُضاف شهادات مستخدمين ولا أعداد مستخدمين ولا قياسات أداء ولا جوائز ولا اقتباسات صحفية ولا مقارنات بمنافسين مسمَّين ولا وعود بمزايا مقبلة. لا شيء من ذلك موجود لدى «مداد».
- الصوت بسيط هادئ: لا تهويل، ولا علامات تعجب، ولا رموز تعبيرية. راجع [دليل الهوية](../brand.md).

</div>

## Contents · المحتويات

1. Positioning and audiences · التموضع والجمهور
2. Taglines · الشعارات اللفظية
3. GitHub "About" and topics · وصف المستودع وموضوعاته
4. Product Hunt
5. Show HN (EN only)
6. Reddit (EN only)
7. LinkedIn
8. X / Twitter thread · سلسلة منشورات
9. Demo video script · نص الفيديو التوضيحي
10. Email to an editor or journalist · رسالة إلى محرّر أو صحفي
11. SEO keywords · كلمات البحث
12. Launch checklist for the owner · قائمة الإطلاق لمالك المشروع
13. FAQ for replying to comments · أسئلة متكررة للرد على التعليقات

---

## 1. Positioning and audiences · التموضع والجمهور

### English

**Positioning statement**

> For people who work on documents they cannot send to a cloud service, Midad is a free, open-source add-in that puts an AI assistant inside Word, Excel and PowerPoint on Windows. The model runs on the user's own PC, so documents and conversations stay there. Midad answers questions about the open document, rewrites and translates, and edits the document on request, asking first.

**Audiences and the one message for each**

| Audience | The one message that matters |
| --- | --- |
| People who handle confidential documents: legal, finance, government, healthcare, HR | Your documents and conversations never leave your PC. No account, no cloud, no telemetry. |
| Journalists and researchers | Drafts and source material stay on your machine, and the code is open for anyone to inspect. |
| Offices with no internet, or restricted internet | Internet is needed once, to download the model. After that, Midad works offline. |
| Arabic-first users | The interface is in Arabic with full right-to-left support, and it follows the language of Office. |
| Local-AI enthusiasts | It uses the model server you already run (Ollama, LM Studio, llama.cpp, Jan, or any OpenAI-compatible API), and editing does not depend on tool calling. |

Two cautions when writing for these audiences:

- Do not claim compliance with any law, standard or certification. Midad makes no such claim.
- "Never leaves your PC" describes the normal setup. If a user points Midad at a model server on another machine, text goes to that machine, and the pane says so.

<div dir="rtl" lang="ar">

### العربية

**عبارة التموضع**

> لمن يعمل على مستندات لا يصحّ إرسالها إلى خدمة سحابية: «مداد» إضافة مجانية مفتوحة المصدر تضع مساعدًا ذكيًّا داخل Word وExcel وPowerPoint على Windows. النموذج يعمل على جهاز المستخدم نفسه، فتبقى المستندات والمحادثات عليه. يجيب «مداد» عن الأسئلة حول المستند المفتوح، ويعيد الصياغة ويترجم، ويعدّل المستند عند الطلب بعد أن يستأذن.

**الجمهور والرسالة الأهم لكل فئة**

| الفئة | الرسالة الأهم |
| --- | --- |
| من يتعاملون مع مستندات سرّية: القانون، المالية، الجهات الحكومية، الرعاية الصحية، الموارد البشرية | مستنداتك ومحادثاتك لا تغادر جهازك. لا حساب ولا سحابة ولا جمع لبيانات الاستخدام. |
| الصحفيون والباحثون | المسوّدات ومواد المصادر تبقى على جهازك، والشيفرة منشورة لمن أراد أن يفحصها. |
| المكاتب التي لا إنترنت فيها أو التي تقيّد الاتصال | تحتاج إلى الإنترنت مرة واحدة لتنزيل النموذج، وبعدها يعمل «مداد» دون اتصال. |
| من يعملون بالعربية أولًا | الواجهة عربية مع دعم كامل للكتابة من اليمين إلى اليسار، وتتبع لغة Office. |
| هواة الذكاء الاصطناعي المحلي | يعمل مع خادم النماذج الذي تشغّله أصلًا (Ollama أو LM Studio أو llama.cpp أو Jan أو أي واجهة متوافقة مع OpenAI)، والتعديل لا يشترط دعم النموذج لاستدعاء الأدوات. |

تنبيهان عند الكتابة لهذه الفئات:

- لا ندّعي التوافق مع أي قانون أو معيار أو شهادة اعتماد. «مداد» لا يدّعي شيئًا من ذلك.
- عبارة «لا تغادر جهازك» تصف الإعداد المعتاد. فإذا وجّه المستخدم «مداد» إلى خادم نماذج على جهاز آخر، ذهب النص إلى ذلك الجهاز، واللوحة تنبّه إلى ذلك.

</div>

---

## 2. Taglines · الشعارات اللفظية

### English

1. **Private AI inside Word, Excel and PowerPoint. Runs entirely on your PC.** (top pick; this is the official one-line)
2. Your documents stay on your own page.
3. AI for the documents you cannot send to the cloud.
4. Ask your document. Keep it to yourself.
5. It edits for you, and asks first.
6. Local AI for Word, Excel and PowerPoint. No account, no cloud.
7. The model runs where the document lives.
8. An assistant that still works with the network unplugged.
9. Open-source AI for your documents, on your own machine.
10. Ink that stays on your page.

Why number 1: it says what the product is, where it works and where it runs, and it needs no explanation. Numbers 2 and 10 lean on the meaning of the name and work best next to the logo, after the reader already knows what Midad is.

<div dir="rtl" lang="ar">

### العربية

1. **ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint، يعمل كليًّا على جهازك.** (الاختيار الأول، وهو السطر الرسمي)
2. مدادُك لا يغادر صفحتك.
3. ذكاء اصطناعي للمستندات التي لا تُرسَل إلى السحابة.
4. اسأل مستندك، واحتفظ به لنفسك.
5. يعدّل عنك، ويستأذنك أولًا.
6. ذكاء اصطناعي محلي لـ Word وExcel وPowerPoint، بلا حساب ولا سحابة.
7. النموذج يعمل حيث يقيم المستند.
8. مساعد يواصل العمل والشبكة مفصولة.
9. مفتوح المصدر، ويعمل على جهازك أنت.
10. حبرٌ يبقى على ورقتك.

لماذا الأول: يقول ما المنتج وأين يعمل وعلى أي جهاز، ولا يحتاج إلى شرح. أما الثاني والعاشر فيستندان إلى معنى الاسم، ويصلحان بجانب الشعار بعد أن يعرف القارئ ما «مداد».

</div>

---

## 3. GitHub "About" and topics · وصف المستودع وموضوعاته

### English

**About text** (120 characters or fewer)

```text
Private AI inside Word, Excel and PowerPoint. Runs entirely on your PC with Ollama or LM Studio. Free, open source.
```

**Website field:** the GitHub Pages address, once Pages is enabled (see the checklist).

**Topics** (20)

```text
office-add-in word-add-in excel-add-in powerpoint-add-in microsoft-office office-js ollama lm-studio llama-cpp local-llm local-ai offline-ai private-ai privacy ai-assistant openai-compatible arabic rtl windows open-source
```

<div dir="rtl" lang="ar">

### العربية

**نص الوصف** (120 حرفًا أو أقل). حقل الوصف في GitHub واحد، فيُستعمل النص الإنجليزي فيه، ويُستعمل هذا النص حيث يلزم وصف عربي قصير:

> ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint، يعمل كليًّا على جهازك مع Ollama. مجاني ومفتوح المصدر.

**الموضوعات.** لا تقبل GitHub في الموضوعات إلا الحروف اللاتينية الصغيرة والأرقام والشرطة، فتُستعمل القائمة الإنجليزية كما هي. وفيها `arabic` و `rtl` ليجد المشروعَ من يبحث عن أدوات تدعم العربية.

</div>

---

## 4. Product Hunt

### English

**Name**

```text
Midad
```

**Tagline** (60 characters or fewer)

```text
Private AI inside Word, Excel and PowerPoint, on your PC
```

**Description** (260 characters or fewer)

```text
Midad is a free, open-source add-in for Word, Excel and PowerPoint on Windows. It answers questions about your document, rewrites, translates and edits it on request, asking first. The model runs on your own PC, so nothing leaves it. No account, no cloud.
```

**First comment from the maker** (EN only)

```text
Hello Product Hunt. I'm [your name] from Phenix, and I made Midad.

Midad is for documents you would not paste into a cloud chatbot: contracts, financial sheets, HR files, unpublished drafts. It adds a pane to Word, Excel and PowerPoint where you can ask about the open document, rewrite or translate a selection, or ask for a change in plain words, for example: make the word "sales" bold and highlight it in yellow.

The model runs on your own PC through Ollama, LM Studio, llama.cpp, Jan or any OpenAI-compatible server. There is no account, no subscription and no telemetry. Once a model is downloaded, it works offline.

Things you should know before you install:

- Windows only for now. No Mac, no Office on the web.
- It is not in Microsoft AppSource, because the store does not accept add-ins served from the user's own PC. You download the installer from GitHub.
- The installer is not code-signed yet, so Windows SmartScreen shows a warning on first run (More info > Run anyway).
- Small local models make mistakes. That is why Midad shows each edit and waits for Apply or Skip, and why Ctrl+Z undoes it.
- It has automated tests, but testing inside real Office has so far been limited to a few PCs.

If something does not work on your PC, the self-check screen tests every part and produces a report with no document text in it. Please attach that report to a GitHub issue.

Midad is free and MIT-licensed. I would like to hear which Office version you tried it on and which model you used.

Midad is not affiliated with Microsoft.
```

<div dir="rtl" lang="ar">

### العربية

Product Hunt موقع لغته الإنجليزية، فيُنشر فيه النص الإنجليزي. والنصان التاليان للأدلّة العربية ولإعادة النشر بالعربية.

**الاسم:** مداد (Midad)

**السطر التعريفي** (60 حرفًا أو أقل)

> ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint على جهازك

**الوصف** (260 حرفًا أو أقل)

> «مداد» إضافة مجانية مفتوحة المصدر لـ Word وExcel وPowerPoint على Windows. يجيب عن أسئلتك حول مستندك، ويعيد الصياغة ويترجم، ويعدّل المستند بطلب منك بعد أن يستأذنك. النموذج يعمل على جهازك أنت، فلا يغادره شيء. لا حساب ولا سحابة.

</div>

---

## 5. Show HN (EN only)

**Title** (80 characters or fewer)

```text
Show HN: Midad – Local LLM add-in for Word, Excel and PowerPoint (Ollama, MIT)
```

**URL field:** https://github.com/abdkamal/LocalAI-Office

**Post body** (post it as the first comment if you submit the URL)

```text
I made Midad, a task-pane add-in for Word, Excel and PowerPoint on Windows that uses a model running on your own machine. It is free and MIT-licensed.

The limits first:

- Windows only. No Mac, no Office on the web.
- Not in AppSource. The store does not accept add-ins served from the user's own PC, so it is a download.
- The installer is not code-signed yet, so SmartScreen warns on first run.
- Small local models make mistakes. Edits are confirmed one by one by default for that reason, and quality depends on the model you choose.
- There are unit tests, browser tests and a real install/upgrade/uninstall on Windows in CI, but testing inside real Office has so far been limited to a few PCs.

How it works:

- Office only loads add-ins over HTTPS. The installer sets up a small HTTPS service on localhost and creates a certificate on that PC. The certificate is valid for the name localhost only and cannot vouch for any website. Windows asks once to confirm it; uninstalling removes it.
- The service does not start with Windows. It starts when Word, Excel or PowerPoint opens and stops by itself a few minutes after Office is closed.
- The UI is an Office.js task pane served by that service. It talks to a model server on your PC: Ollama, LM Studio, llama.cpp, Jan, or anything with an OpenAI-compatible API.
- Edits do not use the model's built-in tool calling. Commands use a plain-text protocol: the model writes a command as text in its reply, and the pane carries it out through Office.js. This is what lets models without tool calling edit documents.
- A short snapshot of the open document, sheet or slides is attached automatically, so questions about the document work straight away.
- By default each change is shown first ("Midad wants to: ... Apply / Skip"). Ctrl+Z undoes edits.

What it can do today:

- Word: format text (colour, highlight, bold, italic, underline, size, font, alignment, heading styles) for the whole document, the selection or every occurrence of a word; find and replace; insert text; insert tables.
- Excel: read and write cells and formulas, format cells, create tables, add charts.
- PowerPoint: read slides, add slides and text boxes, format and replace text.
- Quick actions on the selection: summarize, rewrite, proofread, shorten, expand, translate, key points. In Excel: explain, insights, suggest a formula.
- Arabic and English interface with full right-to-left support.

Privacy: no account, no telemetry, no cloud. If you point it at a model server on another machine, text goes to that machine, and the pane says so.

Install: one file of about 25 MB, no administrator rights, installs for the current user. Requirements are Windows 10 or 11 and Office 2016 or later. 8 GB of RAM is a comfortable minimum for a model of about 2.5 GB.

There is a self-check screen that tests each part on the PC (service, Office version, web engine, document access, model servers, and whether the chosen model can edit) and produces a report with no document text in it. If Midad fails on your Office build, that report in a GitHub issue would help me most.

Not affiliated with Microsoft.
```

---

## 6. Reddit (EN only)

Read each subreddit's rules on self-promotion before posting, and ask the moderators if the rules are unclear. Say that you made the product, in the title or the first line. Stay in the thread and answer questions.

### r/LocalLLaMA (technical angle)

**Title**

```text
I made an open-source add-in that brings your local model into Word, Excel and PowerPoint (Ollama, LM Studio, llama.cpp, any OpenAI-compatible server)
```

**Body**

```text
Disclosure: I am the author. It is free and MIT-licensed, and there is nothing to buy.

Midad is a task pane for Word, Excel and PowerPoint on Windows. It talks to the model server you already run: Ollama, LM Studio, llama.cpp, Jan, or anything with an OpenAI-compatible API.

Things this sub may care about:

- No tool calling required. Document commands use a plain-text protocol: the model writes the command as text in its reply and the pane carries it out through Office.js. So a model does not need built-in tool calling to edit a document.
- A short snapshot of the open document, sheet or slides is attached automatically, so questions about the document work without extra steps.
- "Deep thinking" for thinking models is off by default for speed. One switch turns it on.
- By default each edit is shown first (Apply / Skip), because small models make mistakes. One click turns confirmation off. Ctrl+Z undoes edits.
- A self-check screen tests the whole chain on that PC, including whether the chosen model can edit, and gives a report with no document text in it.
- No account, no telemetry, no cloud. If you point it at a server on another machine, text goes to that machine, and the pane says so.

Edits available: in Word, formatting (colour, highlight, bold, italic, underline, size, font, alignment, heading styles), find and replace, insert text and tables. In Excel, read and write cells and formulas, format cells, create tables, add charts. In PowerPoint, read slides, add slides and text boxes, format and replace text.

If you have no model server yet, the installer offers "Get an AI model", which installs Ollama and downloads a model that fits the PC's memory. 8 GB of RAM is a comfortable minimum (a model of about 2.5 GB). 16 GB or more, or a GPU, makes it faster.

Limits: Windows only. Not in AppSource. The installer is not code-signed yet, so SmartScreen warns on first run. Testing inside real Office has so far been limited to a few PCs.

Repo: https://github.com/abdkamal/LocalAI-Office

I would like to know which models follow the command format well on your hardware, and which do not. The self-check reports it.
```

### r/MicrosoftWord (user angle)

**Title**

```text
I made a free, open-source add-in that runs an AI assistant inside Word on your own PC (no account, works offline)
```

**Body**

```text
Disclosure: I made this. It is free and open source, with no paid tier.

Midad adds a pane to Word (and to Excel and PowerPoint). You can:

- ask questions about the open document;
- select text and click Summarize, Rewrite, Proofread, Shorten, Expand, Translate or Key points;
- ask for a change in plain words, such as: make the word "sales" bold and highlight it in yellow. Midad shows what it is about to do and waits for Apply or Skip. Ctrl+Z undoes it;
- insert an answer into the document with one click.

The AI model runs on your own PC, so documents and conversations do not leave it. There is no account and no subscription. Internet is needed once, to download the model.

What you should know before trying it:

- Windows 10 or 11, and Office 2016 or later (Microsoft 365, 2019, 2021, 2024). No Mac, no Word on the web.
- It is not in the Office add-in store. You download an installer from GitHub. It is not code-signed yet, so Windows SmartScreen shows a warning the first time (More info > Run anyway).
- During setup, Windows asks once to confirm a certificate for "localhost". Office only loads add-ins over HTTPS; the certificate is created on your PC and is valid for the name localhost only.
- The model needs memory. 8 GB of RAM is a comfortable minimum.
- Small local models make mistakes, so check what it writes.
- It has been tested inside real Office on a few PCs so far. If it does not work on yours, the self-check screen gives a report you can paste into a GitHub issue. The report has no document text in it.

Download: https://github.com/abdkamal/LocalAI-Office/releases/latest

Not affiliated with Microsoft.
```

**For r/excel:** use the same structure with this title and this list in place of the first one. Check that subreddit's posting rules first.

```text
Title: I made a free, open-source add-in that runs an AI assistant inside Excel on your own PC (no account, works offline)

- ask questions about the open sheet;
- select cells and click Explain, Insights or Suggest a formula;
- ask it in plain words to write cells and formulas, format cells, create a table or add a chart. It shows what it is about to do and waits for Apply or Skip. Ctrl+Z undoes it.
```

---

## 7. LinkedIn

### English

> Some documents should not be pasted into a cloud chatbot: contracts, payroll sheets, tender files, unpublished drafts.
>
> Today I am releasing Midad, a free and open-source add-in that puts an AI assistant inside Word, Excel and PowerPoint on Windows. The model runs on your own PC, so your documents and conversations stay there. There is no account, no subscription and no telemetry.
>
> What it does:
>
> - Answers questions about the open document.
> - Summarises, rewrites, proofreads and translates the text you select.
> - Edits the document when you ask in plain words, and asks before each change.
> - Works offline once a model is downloaded.
> - Has an Arabic and English interface, with full right-to-left support.
>
> What you should know:
>
> - Windows only for now, with Office 2016 or later.
> - It is distributed by download from GitHub, not through Microsoft AppSource.
> - The installer is not code-signed yet, so Windows shows a warning on first run.
> - Small local models make mistakes. Review what they write.
>
> Midad means "ink" in Arabic: ink that stays on your own page.
>
> Download and source code: https://github.com/abdkamal/LocalAI-Office
>
> Midad by Phenix. Not affiliated with Microsoft.

<div dir="rtl" lang="ar">

### العربية

> بعض المستندات لا يصحّ لصقها في روبوت محادثة سحابي: العقود، وكشوف الرواتب، وملفات المناقصات، والمسوّدات التي لم تُنشر.
>
> أُطلق اليوم «مداد»: إضافة مجانية مفتوحة المصدر تضع مساعدًا ذكيًّا داخل Word وExcel وPowerPoint على Windows. النموذج يعمل على جهازك أنت، فتبقى مستنداتك ومحادثاتك عليه. لا حساب ولا اشتراك ولا جمع لبيانات الاستخدام.
>
> ماذا يفعل:
>
> - يجيب عن أسئلتك حول المستند المفتوح.
> - يلخّص النص الذي تحدّده ويعيد صياغته ويدقّقه ويترجمه.
> - يعدّل المستند حين تطلب ذلك بكلام عادي، ويستأذنك قبل كل تعديل.
> - يعمل دون إنترنت بعد تنزيل النموذج.
> - واجهته عربية وإنجليزية، مع دعم كامل للكتابة من اليمين إلى اليسار.
>
> وما ينبغي أن تعرفه:
>
> - يعمل على Windows فقط حاليًّا، مع Office 2016 أو أحدث.
> - يُنزَّل من GitHub، وليس متوفرًا في متجر Microsoft AppSource.
> - برنامج التثبيت غير موقَّع رقميًّا بعد، ولذلك يعرض Windows تحذيرًا عند أول تشغيل.
> - النماذج المحلية الصغيرة تخطئ، فراجع ما تكتبه.
>
> والمداد هو الحبر: حبرٌ يبقى على صفحتك أنت.
>
> التنزيل والشيفرة المصدرية: https://github.com/abdkamal/LocalAI-Office
>
> «مداد من فينكس». منتج مستقل لا يتبع شركة Microsoft.

</div>

---

## 8. X / Twitter thread · سلسلة منشورات

Each post is 280 characters or fewer, including the link.

### English

> 1/5 Midad is out: a free, open-source add-in that puts private AI inside Word, Excel and PowerPoint on Windows. The model runs on your own PC. No account, no cloud, no telemetry. https://github.com/abdkamal/LocalAI-Office

> 2/5 What it does: answers questions about the open document; summarises, rewrites, proofreads and translates the text you select; and edits the document when you ask in plain words.

> 3/5 Before each change, Midad shows what it is about to do and waits: Apply or Skip. Ctrl+Z undoes it. Small local models make mistakes, so asking first is the default.

> 4/5 It works with the model server you already run: Ollama, LM Studio, llama.cpp, Jan, or any OpenAI-compatible API. Edits use a plain-text command protocol, so the model does not need tool calling.

> 5/5 The limits: Windows only. Not in AppSource. The installer is not code-signed yet, so SmartScreen warns on first run. Arabic and English interface. MIT licence. Not affiliated with Microsoft. https://github.com/abdkamal/LocalAI-Office/releases/latest

<div dir="rtl" lang="ar">

### العربية

> 1/5 صدر «مداد»: إضافة مجانية مفتوحة المصدر تضع ذكاءً اصطناعيًّا خاصًّا داخل Word وExcel وPowerPoint على Windows. النموذج يعمل على جهازك أنت. لا حساب ولا سحابة ولا جمع لبيانات الاستخدام. https://github.com/abdkamal/LocalAI-Office

> 2/5 ماذا يفعل: يجيب عن أسئلتك حول المستند المفتوح، ويلخّص النص الذي تحدّده ويعيد صياغته ويدقّقه ويترجمه، ويعدّل المستند حين تطلب ذلك بكلام عادي.

> 3/5 قبل كل تعديل يعرض «مداد» ما ينوي فعله وينتظر: «تنفيذ» أو «تخطٍّ». و Ctrl+Z يتراجع عن التعديل. النماذج المحلية الصغيرة تخطئ، ولذلك كان الاستئذان هو الوضع الافتراضي.

> 4/5 يعمل مع خادم النماذج الذي تشغّله أصلًا: Ollama أو LM Studio أو llama.cpp أو Jan أو أي واجهة متوافقة مع OpenAI. والتعديل يجري بأوامر نصية بسيطة، فلا يُشترط أن يدعم النموذج استدعاء الأدوات.

> 5/5 الحدود: Windows فقط. غير متوفر في AppSource. برنامج التثبيت غير موقَّع رقميًّا بعد، فيعرض SmartScreen تحذيرًا عند أول تشغيل. الواجهة عربية وإنجليزية. رخصة MIT. منتج مستقل لا يتبع Microsoft. https://github.com/abdkamal/LocalAI-Office/releases/latest

</div>

---

## 9. Demo video script · نص الفيديو التوضيحي

Length: about 90 seconds. One take per language is best: when Office is set to Arabic, the pane follows it, so the Arabic recording shows the Arabic interface.

**Recording rules**

- Use a sample document with no real names or figures.
- Show the model's real speed. If you shorten the wait in editing, say so on screen ("waiting time shortened").
- Do not cut the confirmation step. It is one of the main points.
- Do not add music that competes with the voice. Add subtitles in the language of the voice-over.

<div dir="rtl" lang="ar">

المدة: نحو 90 ثانية. الأفضل تسجيل مستقل لكل لغة: حين تكون لغة Office هي العربية تتبعها اللوحة، فيعرض التسجيل العربي الواجهة العربية.

**قواعد التسجيل**

- يُستعمل مستند تجريبي ليس فيه أسماء ولا أرقام حقيقية.
- تُعرض سرعة النموذج الحقيقية. وإذا اختُصر زمن الانتظار في المونتاج، يُكتب ذلك على الشاشة («اختُصر زمن الانتظار»).
- لا تُحذف خطوة الاستئذان، فهي من أهم ما في العرض.
- لا تُضاف موسيقى تزاحم الصوت. وتُضاف ترجمة مكتوبة بلغة التعليق الصوتي.

</div>

### English: shot list and voice-over

| # | Time | On screen | Voice-over |
| --- | --- | --- | --- |
| 1 | 0:00–0:08 | Word is open with a sample report. Nothing else on screen. | "This is a Word document. It is the kind I would not paste into a cloud chatbot." |
| 2 | 0:08–0:16 | Click the Midad button on the Home tab. The pane opens beside the document. | "This is Midad. It opens in a pane beside the document, and the model runs on this PC." |
| 3 | 0:16–0:32 | Type "Summarize this document in three points". The answer appears. Click Insert. | "I ask for a summary. A short snapshot of the document is attached automatically. One click inserts the answer into the document." |
| 4 | 0:32–0:44 | Type: Make the word "sales" bold and highlight it in yellow. The card "Midad wants to: Format every 'sales'" appears with Apply and Skip. | "Now a change. I ask in plain words. Midad shows what it is about to do, and waits." |
| 5 | 0:44–0:54 | Click Apply. The word changes throughout the document. Press Ctrl+Z, then redo. | "I click Apply, and the document changes. If I do not like it, Ctrl+Z undoes it." |
| 6 | 0:54–1:08 | Unplug the network cable (or switch on airplane mode) with the network icon in view. Ask another question. The answer appears. | "Now I disconnect the network. It still answers, because the model is on this PC." |
| 7 | 1:08–1:20 | Open Settings, click "Run a self-check". The checks complete one by one, each with a mark beside it. | "The self-check tests every part on this PC, and gives a report with no document text in it." |
| 8 | 1:20–1:30 | End card: logo, the one-line, the repository address, and the line "Not affiliated with Microsoft". | "Midad. Private AI inside Word, Excel and PowerPoint. Free and open source, for Windows." |

<div dir="rtl" lang="ar">

### العربية: قائمة اللقطات والتعليق الصوتي

| # | الزمن | على الشاشة | التعليق الصوتي |
| --- | --- | --- | --- |
| 1 | 0:00–0:08 | Word مفتوح وفيه تقرير تجريبي، ولا شيء غيره على الشاشة. | «هذا مستند Word، من النوع الذي لا ألصقه في روبوت محادثة سحابي.» |
| 2 | 0:08–0:16 | نقرة على زر «مداد» في تبويب «الشريط الرئيسي»، فتُفتح اللوحة بجانب المستند. | «هذا مداد. يُفتح في لوحة بجانب المستند، والنموذج يعمل على هذا الجهاز.» |
| 3 | 0:16–0:32 | كتابة «لخّص هذا المستند في ثلاث نقاط». تظهر الإجابة، ثم نقرة على زر الإدراج. | «أطلب تلخيصًا. يرفق مداد لمحة قصيرة من المستند تلقائيًّا، وبنقرة واحدة أدرج الإجابة في المستند.» |
| 4 | 0:32–0:44 | كتابة «اجعل كلمة المبيعات عريضة ومظللة بالأصفر». تظهر بطاقة «مداد يريد أن ينفّذ» وفيها زرّا «تنفيذ» و«تخطٍّ». | «والآن تعديل. أكتب طلبي بكلام عادي، فيعرض مداد ما ينوي فعله، وينتظر.» |
| 5 | 0:44–0:54 | نقرة على «تنفيذ». تتغيّر الكلمة في المستند كله. ثم Ctrl+Z، ثم إعادة التعديل. | «أضغط تنفيذ، فيتغيّر المستند. وإن لم يعجبني التعديل تراجعتُ عنه بـ Ctrl+Z.» |
| 6 | 0:54–1:08 | فصل كابل الشبكة (أو تفعيل وضع الطيران) وأيقونة الشبكة ظاهرة. ثم سؤال آخر، وتظهر الإجابة. | «أفصل الآن الشبكة. ما زال يجيب، لأن النموذج على هذا الجهاز.» |
| 7 | 1:08–1:20 | فتح «الإعدادات» ثم «تشغيل الفحص الذاتي». تكتمل الفحوص واحدًا بعد آخر، وبجانب كل منها علامة. | «الفحص الذاتي يختبر كل جزء على هذا الجهاز، ويعطي تقريرًا ليس فيه شيء من نص المستند.» |
| 8 | 1:20–1:30 | بطاقة الختام: الشعار، والسطر الرسمي، وعنوان المستودع، وعبارة «منتج مستقل لا يتبع شركة Microsoft». | «مداد. ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint. مجاني ومفتوح المصدر، لنظام Windows.» |

</div>

---

## 10. Email to an editor or journalist · رسالة إلى محرّر أو صحفي

### English

**Subject:** Midad: open-source AI add-in for Word, Excel and PowerPoint that runs on the user's own PC

> Hello [editor's name],
>
> I am [your name] from Phenix. I have released Midad, a free, open-source add-in that puts an AI assistant inside Word, Excel and PowerPoint on Windows. I am writing because [one sentence on why it fits this publication's readers].
>
> The point of Midad is privacy. The AI model runs on the user's own PC through Ollama, LM Studio or a similar local server, so documents and conversations do not leave the machine. There is no account, no subscription and no telemetry. It can also edit the document on request, and it asks before each change.
>
> The limits, stated plainly: it is Windows only, it is not in Microsoft AppSource, the installer is not code-signed yet, and small local models make mistakes. The interface is in Arabic and English with full right-to-left support.
>
> Source code and download: https://github.com/abdkamal/LocalAI-Office
> Screenshots: the `docs/assets/screens` folder in the repository.
>
> I am glad to answer questions or walk you through an installation.
>
> [your name]
> [your email]
>
> Midad is not affiliated with Microsoft.

<div dir="rtl" lang="ar">

### العربية

**الموضوع:** «مداد»: إضافة ذكاء اصطناعي مفتوحة المصدر لـ Word وExcel وPowerPoint تعمل على جهاز المستخدم نفسه

> الأستاذ/ة [اسم المحرّر]،
>
> تحية طيبة، وبعد،
>
> أنا [اسمك] من «فينكس». أصدرتُ «مداد»، وهو إضافة مجانية مفتوحة المصدر تضع مساعدًا ذكيًّا داخل Word وExcel وPowerPoint على Windows. أكتب إليكم لأن [جملة واحدة عن سبب اهتمام قرّاء هذه المطبوعة].
>
> غاية «مداد» هي الخصوصية. نموذج الذكاء الاصطناعي يعمل على جهاز المستخدم نفسه عبر Ollama أو LM Studio أو خادم محلي مماثل، فلا تغادر المستندات والمحادثات الجهاز. لا حساب ولا اشتراك ولا جمع لبيانات الاستخدام. ويستطيع تعديل المستند عند الطلب، ويستأذن قبل كل تعديل. واجهته عربية وإنجليزية، مع دعم كامل للكتابة من اليمين إلى اليسار.
>
> وأذكر حدوده بوضوح: يعمل على Windows فقط، وليس متوفرًا في متجر Microsoft AppSource، وبرنامج التثبيت غير موقَّع رقميًّا بعد، والنماذج المحلية الصغيرة تخطئ.
>
> الشيفرة المصدرية والتنزيل: https://github.com/abdkamal/LocalAI-Office
> لقطات الشاشة: مجلد `docs/assets/screens` في المستودع.
>
> يسعدني أن أجيب عن أي سؤال، أو أن أرافقكم في تجربة التثبيت.
>
> مع التقدير،
> [اسمك]
> [بريدك الإلكتروني]
>
> «مداد» منتج مستقل لا يتبع شركة Microsoft.

</div>

---

## 11. SEO keywords · كلمات البحث

These lists are suggestions based on what the product does. No search-volume data was checked. Names of competing products are left out on purpose.

### English

| Level | Keywords |
| --- | --- |
| Primary | offline AI for Word · private AI for Word · local AI add-in for Word · Ollama Word add-in |
| Secondary | Ollama Excel add-in · LM Studio Word add-in · llama.cpp Word add-in · local LLM for Microsoft Office · AI for Excel without internet · offline AI for PowerPoint · open-source AI add-in for Office · AI for confidential documents · AI that keeps documents on your PC · Arabic AI assistant for Word · right-to-left AI assistant · summarise a Word document offline |

Where to use them: the page title, the first heading, the first paragraph of the README, the GitHub "About" text and the image alt text. Write for readers first; one clear sentence that contains the phrase is enough.

Suggested page title and description:

```text
Title: Midad: private, local AI add-in for Word, Excel and PowerPoint (free, open source)
Description: Midad puts an AI assistant inside Word, Excel and PowerPoint on Windows. The model runs on your own PC with Ollama or LM Studio. No account, no cloud. Free and open source.
```

<div dir="rtl" lang="ar">

### العربية

هذه القوائم مقترحات مبنية على ما يفعله المنتج، ولم تُراجَع بيانات حجم البحث. وقد تُركت أسماء المنتجات المنافسة عن قصد.

| المستوى | الكلمات |
| --- | --- |
| أساسية | ذكاء اصطناعي بدون إنترنت لـ Word · ذكاء اصطناعي خاص لـ Word · إضافة ذكاء اصطناعي لـ Word · إضافة Ollama لـ Word |
| ثانوية | ذكاء اصطناعي لـ Excel بدون إنترنت · ذكاء اصطناعي لـ PowerPoint بدون إنترنت · ذكاء اصطناعي محلي لـ Office · مساعد ذكاء اصطناعي عربي لـ Word · مساعد ذكي يدعم الكتابة من اليمين إلى اليسار · تلخيص مستند Word بالذكاء الاصطناعي · تدقيق لغوي بالذكاء الاصطناعي دون إنترنت · ذكاء اصطناعي للمستندات السرّية · ذكاء اصطناعي يحافظ على الخصوصية · إضافة مفتوحة المصدر لـ Office |
| صيغ يكتبها الباحثون | ذكاء اصطناعي للوورد بدون نت · ذكاء اصطناعي للإكسل · ذكاء اصطناعي للبوربوينت · إضافة ذكاء اصطناعي للأوفيس |

ملاحظة عن الصف الأخير: كثير من الباحثين يكتبون أسماء البرامج بالحروف العربية. في نصوصنا تبقى الأسماء بالحروف اللاتينية، وتُستعمل هذه الصيغ في حقول الكلمات المفتاحية وأوصاف الصفحات فقط.

أين تُستعمل: عنوان الصفحة، والعنوان الأول، والفقرة الأولى من ملف README العربي، والنص البديل للصور. نكتب للقارئ أولًا، وتكفي جملة واضحة واحدة تتضمن العبارة.

عنوان ووصف مقترحان للصفحة العربية:

> العنوان: مداد: ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint يعمل على جهازك (مجاني ومفتوح المصدر)
>
> الوصف: «مداد» يضع مساعدًا ذكيًّا داخل Word وExcel وPowerPoint على Windows. النموذج يعمل على جهازك أنت مع Ollama أو LM Studio. لا حساب ولا سحابة. مجاني ومفتوح المصدر.

</div>

---

## 12. Launch checklist for the owner · قائمة الإطلاق لمالك المشروع

These are steps only the owner can take.

### English

**Name and identity**

- [ ] Have a trademark search run for "Midad" and «مداد» (and for "Phenix") in the countries where you plan to promote the product. No search has been done. Do this before any paid marketing.
- [ ] Check which domain names and social media handles are available, and register the ones you will use.

**Trust**

- [ ] Buy a code-signing certificate and sign the installer. Signing is the way to remove the SmartScreen warning; depending on the type of certificate, Windows may keep showing the warning for a while after you start signing. Until the installer is signed, keep the "More info > Run anyway" instruction in the README and in every post.
- [ ] Make sure `SECURITY.md` is in the repository, read it again, and be ready to answer security questions from it: the localhost certificate, what runs on the PC and when, and what is and is not sent anywhere.

**Repository**

- [ ] Enable GitHub Pages for the `/docs` folder (repository Settings > Pages > deploy from a branch > `/docs`).
- [ ] Upload `docs/assets/social-preview.png` as the repository's social preview (repository Settings > General > Social preview).
- [ ] Set the "About" text, the website address and the topics from section 3.
- [ ] Create the first release by pushing a `v1.0.0` tag, then check that the installer (`Midad-Setup-<version>.exe`) appears under Releases and that the `releases/latest` link opens that release.

**Testing**

- [ ] Test on 3 to 5 real PCs with different Office versions before announcing (for example Microsoft 365, 2021, 2019 and 2016, and both 32-bit and 64-bit). On each one, run the installer, the self-check, one summary and one confirmed edit, then uninstall. Keep the self-check reports.
- [ ] Download the installer from the release page on a clean PC, so that you see exactly what a new user sees, including the SmartScreen warning.

**Material**

- [ ] Record the demo video from section 9, in English and in Arabic.
- [ ] Replace every placeholder in square brackets in this kit.

**Launch day**

- [ ] Post in one place at a time, and stay to answer comments. Use the FAQ in section 13.
- [ ] Do not ask friends to upvote, and do not post the same text to many communities at once. Both go against the rules or the etiquette of these sites.
- [ ] Note which Office versions and models people report, and open issues for the failures.

<div dir="rtl" lang="ar">

### العربية

هذه خطوات لا يقدر عليها إلا مالك المشروع.

**الاسم والهوية**

- [ ] إجراء بحث عن العلامات التجارية للاسمين «مداد» و Midad (ولاسم «فينكس» أيضًا) في البلدان التي تنوي الترويج فيها. لم يُجرَ أي بحث حتى الآن. يُنجَز ذلك قبل أي تسويق مدفوع.
- [ ] التحقق من أسماء النطاقات وحسابات التواصل الاجتماعي المتاحة، وحجز ما ستستعمله منها.

**الثقة**

- [ ] شراء شهادة توقيع برمجيات وتوقيع برنامج التثبيت بها. التوقيع هو السبيل إلى إزالة تحذير SmartScreen، وقد يستمر ظهور التحذير مدةً بعد بدء التوقيع بحسب نوع الشهادة. وإلى أن يُوقَّع البرنامج، تبقى عبارة "More info > Run anyway" في ملف README وفي كل منشور.
- [ ] التأكد من وجود ملف `SECURITY.md` في المستودع، وقراءته مجددًا، والاستعداد للإجابة عن أسئلة الأمان منه: شهادة localhost، وما الذي يعمل على الجهاز ومتى، وما الذي يُرسَل وما الذي لا يُرسَل.

**المستودع**

- [ ] تفعيل GitHub Pages لمجلد `/docs` (من إعدادات المستودع: Settings > Pages، ثم النشر من فرع واختيار `/docs`).
- [ ] رفع الملف `docs/assets/social-preview.png` صورةَ معاينة اجتماعية للمستودع (Settings > General > Social preview).
- [ ] ضبط نص الوصف وعنوان الموقع والموضوعات كما في القسم الثالث.
- [ ] إنشاء الإصدار الأول بدفع الوسم `v1.0.0`، ثم التحقق من ظهور برنامج التثبيت (`Midad-Setup-<version>.exe`) في صفحة الإصدارات ومن أن رابط `releases/latest` يفتح ذلك الإصدار.

**الاختبار**

- [ ] الاختبار على 3 إلى 5 أجهزة حقيقية بإصدارات Office مختلفة قبل الإعلان (مثل Microsoft 365 و2021 و2019 و2016، وبنسختي 32 بت و64 بت). على كل جهاز: التثبيت، ثم الفحص الذاتي، ثم تلخيص واحد وتعديل واحد مع الاستئذان، ثم إزالة التثبيت. وتُحفَظ تقارير الفحص الذاتي.
- [ ] تنزيل برنامج التثبيت من صفحة الإصدار على جهاز نظيف، لترى ما يراه المستخدم الجديد تمامًا، ومنه تحذير SmartScreen.

**المواد**

- [ ] تسجيل الفيديو التوضيحي الوارد في القسم التاسع، بالعربية والإنجليزية.
- [ ] ملء كل موضع بين معقوفين في هذه العُدّة.

**يوم الإطلاق**

- [ ] النشر في موقع واحد في كل مرة، والبقاء للرد على التعليقات بالاستعانة بالأسئلة المتكررة في القسم الثالث عشر.
- [ ] لا يُطلب من الأصدقاء التصويت، ولا يُنشر النص نفسه في مجتمعات كثيرة دفعة واحدة. كلا الأمرين يخالف قواعد هذه المواقع أو أعرافها.
- [ ] تدوين إصدارات Office والنماذج التي يذكرها المستخدمون، وفتح بلاغ (issue) لكل عطل.

</div>

---

## 13. FAQ for replying to comments · أسئلة متكررة للرد على التعليقات

### English

**Is it safe to trust the certificate?**
Office only loads add-ins over HTTPS, so Midad needs a certificate for "localhost". The certificate is created on your PC during setup. It is valid for the name localhost only and cannot vouch for any website. Windows asks you once to confirm it. Uninstalling Midad from Windows Settings > Apps removes everything, including the certificate. Midad is open source, so the code that creates the certificate can be read by anyone.

**Why is it not in AppSource?**
The store does not accept add-ins that are served from the user's own PC, and that is how Midad works: nothing is hosted on a server of ours. So Midad is distributed as a download from GitHub.

**Why does Windows SmartScreen show a warning?**
The installer is not code-signed yet. On first run, choose "More info", then "Run anyway". The installer needs no administrator rights and installs for the current user only. The source code is public.

**Which model should I use?**
Any model that your local model server can run: Ollama (the easiest), LM Studio, llama.cpp, Jan, or anything with an OpenAI-compatible API. If you have none, "Get an AI model" (offered at the end of Setup and in the Start menu) installs Ollama and downloads a model that fits your PC's memory, with no command line. 8 GB of RAM is a comfortable minimum, for a model of about 2.5 GB; 16 GB or more, or a GPU, makes it faster. The model does not need tool calling. The self-check tells you whether the model you chose can edit documents. Quality depends on the model, and small models make mistakes.

**Does it phone home?**
No. There is no account, no telemetry and no cloud. Documents and conversations stay on the PC. Internet is needed once, to download the model. One case to be aware of: if you point Midad at a model server on another machine, your text goes to that machine, and the pane says so. The self-check report contains no document text.

**Does it run on Mac or in Office on the web?**
No. It is Windows only for now: Windows 10 or 11 with Office 2016 or later.

**Does it work with my version of Office?**
The requirement is Office 2016 or later (Microsoft 365, 2019, 2021, 2024), 32-bit or 64-bit. Testing inside real Office has so far been limited to a few PCs. If it fails on yours, run the self-check and attach the report to a GitHub issue.

**Does it keep running in the background?**
It does not start with Windows. It starts when Word, Excel or PowerPoint opens, or on demand from the Start menu, and stops by itself a few minutes after Office is closed.

<div dir="rtl" lang="ar">

### العربية

**هل الثقة بالشهادة آمنة؟**
لا يحمّل Office الإضافات إلا عبر HTTPS، ولذلك يحتاج «مداد» إلى شهادة للاسم localhost. تُنشأ الشهادة على جهازك أثناء التثبيت، وهي صالحة للاسم localhost وحده، ولا تستطيع أن تشهد لأي موقع على الإنترنت. يسألك Windows مرة واحدة لتأكيدها. وإزالة «مداد» من إعدادات Windows (Settings > Apps) تحذف كل شيء، ومنه الشهادة. و«مداد» مفتوح المصدر، فالشيفرة التي تنشئ الشهادة متاحة لمن أراد قراءتها.

**لماذا لا يوجد في AppSource؟**
المتجر لا يقبل الإضافات التي تُقدَّم من جهاز المستخدم نفسه، وهكذا يعمل «مداد»: لا شيء منه مستضاف على خادم لنا. ولذلك يُوزَّع بالتنزيل من GitHub.

**لماذا يعرض Windows SmartScreen تحذيرًا؟**
لأن برنامج التثبيت غير موقَّع رقميًّا بعد. عند أول تشغيل اختر "More info" ثم "Run anyway". البرنامج لا يحتاج إلى صلاحيات المسؤول، ويُثبَّت للمستخدم الحالي فقط. والشيفرة المصدرية منشورة.

**أي نموذج أستعمل؟**
أي نموذج يشغّله خادم النماذج المحلي لديك: Ollama (وهو الأسهل) أو LM Studio أو llama.cpp أو Jan أو أي واجهة متوافقة مع OpenAI. وإن لم يكن لديك خادم، فخيار "Get an AI model"، المعروض في نهاية التثبيت وفي قائمة «ابدأ»، يثبّت Ollama وينزّل نموذجًا يناسب ذاكرة جهازك، دون سطر أوامر. الحد الأدنى المريح 8 غيغابايت من الذاكرة لنموذج حجمه نحو 2.5 غيغابايت، و16 غيغابايت فأكثر أو بطاقة رسوميات تجعله أسرع. لا يُشترط أن يدعم النموذج استدعاء الأدوات. والفحص الذاتي يخبرك هل يستطيع النموذج الذي اخترته تعديل المستندات. الجودة تتوقف على النموذج، والنماذج الصغيرة تخطئ.

**هل يتصل بخوادم خارجية؟**
لا. لا حساب ولا جمع لبيانات الاستخدام ولا سحابة. المستندات والمحادثات تبقى على الجهاز. والإنترنت لازم مرة واحدة، لتنزيل النموذج. وهناك حالة ينبغي الانتباه لها: إذا وجّهت «مداد» إلى خادم نماذج على جهاز آخر، ذهب نصّك إلى ذلك الجهاز، واللوحة تنبّهك إلى ذلك. وتقرير الفحص الذاتي لا يحتوي أي نص من المستند.

**هل يعمل على Mac أو في Office على الويب؟**
لا. يعمل على Windows فقط حاليًّا: Windows 10 أو 11 مع Office 2016 أو أحدث.

**هل يعمل مع إصدار Office الذي عندي؟**
المطلوب Office 2016 أو أحدث (Microsoft 365 أو 2019 أو 2021 أو 2024)، بنسخة 32 بت أو 64 بت. والاختبار داخل Office الحقيقي اقتصر حتى الآن على أجهزة قليلة. فإن لم يعمل عندك، شغّل الفحص الذاتي وأرفق التقرير ببلاغ (issue) في GitHub.

**هل يبقى يعمل في الخلفية؟**
لا يبدأ مع Windows. يبدأ عند فتح Word أو Excel أو PowerPoint، أو عند الطلب من قائمة «ابدأ»، ويتوقف من تلقاء نفسه بعد دقائق قليلة من إغلاق Office.

</div>

---

Midad is free, open-source software released under the MIT licence by Phenix. Midad is an independent project and is not affiliated with or endorsed by Microsoft. Word, Excel, PowerPoint, Office and Windows are trademarks of Microsoft.

<div dir="rtl" lang="ar">

«مداد» برنامج مجاني مفتوح المصدر تصدره «فينكس» برخصة MIT. وهو مشروع مستقل لا يتبع شركة Microsoft ولا يحظى بتزكيتها. الأسماء Word وExcel وPowerPoint وOffice وWindows علامات تجارية لشركة Microsoft.

</div>
