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
- The copy says what is true as this kit is written: Midad has been installed and used inside real Word on one PC. Excel, PowerPoint, tracked changes and comment replies have not been tried in the real applications. After more testing (section 12), update that sentence with what you verified, and nothing more.
- Do not add testimonials, user numbers, benchmarks, awards, press quotes, comparisons with named competitors, or promises about future features. None of these exist for Midad.
- The voice is plain and calm: no hype words, no exclamation marks, no emoji. See [the brand guide](../brand.md).

<div dir="rtl" lang="ar">

- ما بين معقوفين، مثل `[اسمك]`، موضع يُملأ قبل النشر.
- تبقى الحدود في النص. هي جزء من الرسالة، والقارئ سيكتشفها على أي حال.
- تقول النصوص ما هو صحيح حتى كتابة هذه العُدّة: ثُبِّت «مداد» واستُعمل داخل Word الحقيقي على جهاز واحد. أما Excel وPowerPoint والتغييرات المتعقَّبة والرد على التعليقات فلم تُجرَّب في التطبيقات الحقيقية. بعد اختبارات أخرى (القسم 12) تُحدَّث تلك الجملة بما تحقّقتَ منه فعلًا، دون زيادة.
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

> For people who work on documents they cannot send to a cloud service, Midad is a free, open-source add-in that works inside Word, Excel and PowerPoint on Windows with any AI model on the user's own PC, so documents and conversations stay there. In Word its edits arrive as tracked changes to accept or reject; in Excel it explains formulas and traces numbers back to their cells; in PowerPoint it builds slides in the presentation's own template.

**Audiences and the one message for each**

| Audience | The one message that matters |
| --- | --- |
| People who handle confidential documents: legal, finance, government, healthcare, HR | Your documents and conversations never leave your PC. No account, no cloud, no telemetry. In Word, every edit is a tracked change you accept or reject. |
| Journalists and researchers | Drafts and source material stay on your machine, and the code is open for anyone to inspect. |
| Offices with no internet, or restricted internet | Internet is needed once, to download the model. After that, Midad works offline. |
| Arabic-first users | The interface is in Arabic with full right-to-left support, and it follows the language of Office. |
| Local-AI enthusiasts | It works with any model on your PC, through the model server you already run (Ollama, LM Studio, llama.cpp, Jan, or any OpenAI-compatible server), and editing does not depend on tool calling. |

Two cautions when writing for these audiences:

- Do not claim compliance with any law, standard or certification. Midad makes no such claim.
- "Never leaves your PC" describes the normal setup. If a user points Midad at a model server on another machine, text goes to that machine, and the pane says so.
- Tracked changes, comments and template layouts need Microsoft 365 or Office 2024. Say so wherever you mention them. Do not name a recommended model: Midad works with any model, and quality varies with its size.

<div dir="rtl" lang="ar">

### العربية

**عبارة التموضع**

> لمن يعمل على مستندات لا يصحّ إرسالها إلى خدمة سحابية: «مداد» إضافة مجانية مفتوحة المصدر تعمل داخل Word وExcel وPowerPoint على Windows مع أي نموذج ذكاء اصطناعي على جهاز المستخدم نفسه، فتبقى المستندات والمحادثات عليه. في Word تصل تعديلاته تغييراتٍ متعقَّبة تُقبَل أو تُرفَض، وفي Excel يشرح المعادلات ويتتبّع كل رقم إلى خلاياه، وفي PowerPoint يبني الشرائح بقالب العرض نفسه.

**الجمهور والرسالة الأهم لكل فئة**

| الفئة | الرسالة الأهم |
| --- | --- |
| من يتعاملون مع مستندات سرّية: القانون، المالية، الجهات الحكومية، الرعاية الصحية، الموارد البشرية | مستنداتك ومحادثاتك لا تغادر جهازك. لا حساب ولا سحابة ولا جمع لبيانات الاستخدام. وفي Word يصل كل تعديل تغييرًا متعقَّبًا تقبله أو ترفضه. |
| الصحفيون والباحثون | المسوّدات ومواد المصادر تبقى على جهازك، والشيفرة منشورة لمن أراد أن يفحصها. |
| المكاتب التي لا إنترنت فيها أو التي تقيّد الاتصال | تحتاج إلى الإنترنت مرة واحدة لتنزيل النموذج، وبعدها يعمل «مداد» دون اتصال. |
| من يعملون بالعربية أولًا | الواجهة عربية مع دعم كامل للكتابة من اليمين إلى اليسار، وتتبع لغة Office. |
| هواة الذكاء الاصطناعي المحلي | يعمل مع أي نموذج على جهازك، عبر خادم النماذج الذي تشغّله أصلًا (Ollama أو LM Studio أو llama.cpp أو Jan أو أي خادم متوافق مع OpenAI)، والتعديل لا يشترط دعم النموذج لاستدعاء الأدوات. |

تنبيهان عند الكتابة لهذه الفئات:

- لا ندّعي التوافق مع أي قانون أو معيار أو شهادة اعتماد. «مداد» لا يدّعي شيئًا من ذلك.
- عبارة «لا تغادر جهازك» تصف الإعداد المعتاد. فإذا وجّه المستخدم «مداد» إلى خادم نماذج على جهاز آخر، ذهب النص إلى ذلك الجهاز، واللوحة تنبّه إلى ذلك.
- التغييرات المتعقَّبة والتعليقات وتخطيطات القالب تتطلب Microsoft 365 أو Office 2024، ويُذكر ذلك حيثما ذُكرت. ولا نرشّح نموذجًا بعينه: «مداد» يعمل مع أي نموذج، والجودة تتفاوت بحسب حجمه.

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
9. Tracked changes in Word, traced numbers in Excel, your own template in PowerPoint.
10. Ink that stays on your page.

Why number 1: it says what the product is, where it works and where it runs, and it needs no explanation.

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
9. تغييرات متعقَّبة في Word، وأرقام معروفة المصدر في Excel، وقالبك أنت في PowerPoint.
10. حبرٌ يبقى على ورقتك.

لماذا الأول: يقول ما المنتج وأين يعمل وعلى أي جهاز، ولا يحتاج إلى شرح.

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
Free, open-source add-in for Word, Excel and PowerPoint on Windows. It makes Word edits as tracked changes, explains Excel formulas with clickable cells and builds slides in your template. Any model, on your PC. Some features need Microsoft 365 or Office 2024.
```

**First comment from the maker** (EN only)

```text
Hello Product Hunt. I'm [your name] from Phenix, and I made Midad.

Midad is for documents you would not paste into a cloud chatbot: contracts, financial models, HR files, unpublished drafts. It works inside Word, Excel and PowerPoint, with any model that runs on your own PC through Ollama, LM Studio, llama.cpp, Jan or any OpenAI-compatible server. There is no account, no subscription and no telemetry.

What it does in each application:

- Word: its edits arrive as tracked changes that you accept or reject, and it replies in comment threads with what it changed and why.
- Excel: it explains formulas and traces where a number comes from, with cell references you can click. It changes assumptions without breaking formulas, finds errors, and builds PivotTables and charts.
- PowerPoint: it builds slides from a description with the template's own layouts, fonts and colours, and adds native shapes and tables.
- Between them: with Midad open in Excel and in PowerPoint, it builds slides from the open workbook. It remembers the conversation after Office is closed, on your PC only, and you can attach text, CSV and Word files.

Things you should know before you install:

- Windows only for now. No Mac, no Office on the web.
- Tracked changes, comments and template layouts need Microsoft 365 or Office 2024. On Word 2016, 2019 and 2021, edits are applied directly and Ctrl+Z undoes them.
- PowerPoint charts are not possible. Microsoft's add-in interface for PowerPoint has no chart commands, so no add-in can create them. Midad puts the numbers on the slide as a native table instead.
- Quality varies with the size of the model. Midad shows each change and waits for Apply or Skip.
- It has been installed and used inside real Word on one PC so far. Excel, PowerPoint, tracked changes and comment replies have not been tried in the real applications yet; automated tests cover them.
- It is not in Microsoft AppSource, and the installer is not code-signed yet, so Windows SmartScreen warns on first run (More info > Run anyway).

If something fails on your PC, please attach the self-check report to a GitHub issue. It has no document text in it.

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

> «مداد» إضافة مجانية مفتوحة المصدر لـ Word وExcel وPowerPoint على Windows. تعديلاته في Word تغييرات متعقَّبة، ويشرح معادلات Excel بمراجع خلايا تُنقر، ويبني الشرائح بتخطيطات قالبك. يعمل مع أي نموذج على جهازك. بعض المزايا يتطلب Microsoft 365 أو Office 2024.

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
- It has been installed and used inside real Word on one PC so far (Windows 11, 32-bit Office). Excel, PowerPoint, tracked changes and comment replies have not been tried in the real applications yet; automated tests check their exact Office calls against a recording stand-in.
- Tracked changes, comments and template-based slides need Microsoft 365 or Office 2024; native PowerPoint tables need a recent Microsoft 365; PivotTables need Excel 2019 or later. On older versions those commands are not offered.
- No PowerPoint charts. Microsoft's add-in interface for PowerPoint has no chart commands, so no add-in can create them. Midad uses a native table there, and can make the chart in Excel.
- Not in AppSource (the store does not accept add-ins served from the user's own PC), and the installer is not code-signed yet, so SmartScreen warns on first run.
- Quality varies with the size of the model. A small model handles one clear instruction at a time.

How it works:

- Office only loads add-ins over HTTPS. The installer sets up a small HTTPS service that listens on 127.0.0.1 only, with a certificate created on that PC and valid for the name localhost only. The service does not start with Windows: it starts when Office opens and stops a few minutes after Office is closed.
- The UI is an Office.js task pane served by that service. The service forwards requests to a model server on your PC: Ollama, LM Studio, llama.cpp, Jan, or anything with an OpenAI-compatible API.
- No tool calling is needed. Commands use a plain-text protocol: the model asks in plain text, and the pane does the work through Office.js.
- Each change is shown first (Apply / Skip) by default.

What it does:

- Word: every edit is recorded as a tracked change that you accept or reject on the Review tab. It reads review comments and replies in the thread with what changed and why. Also formatting, find and replace, inserting text and tables.
- Excel: it explains a formula and traces where a number comes from; cell addresses in the answer are buttons that select the cell. It will not put a plain value over a formula, and changes the input cell instead. It finds error cells and creates tables, PivotTables and charts.
- PowerPoint: it builds slides from an outline with the layouts of the presentation's own template, so fonts, colours and positions come from the template. Native shapes and tables.
- Between applications: each pane leaves a short description of its open document with the local service, so PowerPoint's pane can build slides from the workbook open in Excel. It is used only when you tick a box.
- The conversation is saved on your PC and is there when you reopen Office; a setting turns that off. You can attach text, CSV, Markdown, JSON and .docx files.
- Arabic and English interface, right-to-left.

Privacy: no account, no telemetry, no update check, no cloud. If you configure a model server on another machine, text goes to that machine, and the pane marks it.

Install: one file of about 25 MB, no administrator rights. Windows 10 or 11, Office 2016 or later.

The self-check screen lists exactly which interfaces and commands your Office offers and whether the chosen model can edit, in a report with no document text in it. If something fails on your Office build, that report in a GitHub issue would help me most.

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

Midad is a task pane for Word, Excel and PowerPoint on Windows. It works with any model on your PC: every model of every running model server is listed (Ollama, LM Studio, llama.cpp, Jan, or any OpenAI-compatible server).

Things this sub may care about:

- No tool calling required. The model asks in plain text, and Midad does the work through Office's own programming interface.
- Quality varies with the size of the model. A small model handles one clear instruction at a time; a larger one handles requests with several parts. Each change is shown first (Apply / Skip), so a wrong proposal costs one click.
- "Deep thinking" for thinking models is off by default for speed. One switch turns it on.
- No account, no telemetry, no update check. The conversation is saved on your PC only, and a setting turns that off. If you configure a server on another machine, text goes to that machine, and the pane marks it.

What the model can drive:

- Word: edits recorded as tracked changes that you accept or reject; replies in comment threads with what changed and why; formatting, find and replace, inserting text and tables.
- Excel: explain a formula and trace where a number comes from, with clickable cell references; change an assumption without breaking formulas; find error cells; write blocks of values and formulas; PivotTables and charts.
- PowerPoint: slides built from a description with the template's own layouts, fonts and colours; native shapes and tables.
- Between applications: slides in PowerPoint built from the workbook open in Excel. You can also attach text, CSV and Word files.

Limits: Windows only. Tracked changes, comments and template layouts need Microsoft 365 or Office 2024. PowerPoint charts are not possible for any add-in. It has been used inside real Word on one PC so far; Excel, PowerPoint, tracked changes and comment replies are covered by automated tests but have not been tried in the real applications yet. Not in AppSource, and the installer is not code-signed yet, so SmartScreen warns on first run.

Repo: https://github.com/abdkamal/LocalAI-Office

I would like to know which models follow the command format well on your hardware, and which do not. The self-check tests it and gives a report with no document text in it.
```

### r/MicrosoftWord (user angle)

**Title**

```text
I made a free, open-source add-in that runs an AI assistant inside Word on your own PC (no account, works offline)
```

**Body**

```text
Disclosure: I made this. It is free and open source, with no paid tier.

Midad adds a pane to Word (and to Excel and PowerPoint). The AI model runs on your own PC, so documents do not leave it. There is no account and no subscription.

What it does in Word:

- Its edits arrive as tracked changes. You accept or reject each one on the Review tab.
- It reads review comments and replies in the thread with what it changed and why.
- You can ask questions about the open document, or select text and click Summarize, Rewrite, Proofread, Shorten, Expand, Translate or Key points.
- You can ask in plain words for formatting, find and replace, or a table. Midad shows what it is about to do and waits for Apply or Skip.
- It remembers the conversation when you close Word. The conversation is saved on your PC only, and you can switch that off.

What you should know before trying it:

- Tracked changes and comment replies need Microsoft 365 or Office 2024. On Word 2016, 2019 and 2021, edits are applied directly and Ctrl+Z undoes each one.
- Windows 10 or 11 only. No Mac, no Word on the web.
- It is not in the Office add-in store. You download an installer from GitHub. It is not code-signed yet, so Windows SmartScreen shows a warning the first time (More info > Run anyway).
- During setup, Windows asks once to confirm a certificate for "localhost". It is created on your PC and is valid for that name only.
- It works with any model on your PC, and quality varies with the model's size. 8 GB of RAM is a comfortable minimum.
- It has been installed and used inside real Word on one PC so far. Tracked changes and comment replies have not been tried in real Word yet; automated tests cover them. If something fails, the self-check screen gives a report you can paste into a GitHub issue. The report has no document text in it.

Download: https://github.com/abdkamal/LocalAI-Office/releases/latest

Not affiliated with Microsoft.
```

**For r/excel:** use the same structure with this title and this list in place of the Word list. Check that subreddit's posting rules first.

```text
Title: I made a free, open-source add-in that runs an AI assistant inside Excel on your own PC (no account, works offline)

What it does in Excel:

- It explains a formula and traces where a number comes from. Cell references in the answer are clickable: a click selects the cell.
- It changes an assumption without breaking formulas. It will not put a plain value over a formula; it changes the input cell instead.
- It lists the cells that show errors, such as a division by zero or a broken reference, with their formulas, and corrects them when you confirm.
- It writes blocks of values and formulas, creates tables and charts, and builds PivotTables (Excel 2019 or later).

Three limits to add: the Excel commands are covered by automated tests but have not been tried in real Excel yet. When tracing, references through names and table columns are shown but not followed. Only the first rows of a large sheet are sent to the model, and it can ask for more.
```

---

## 7. LinkedIn

### English

> Some documents should not be pasted into a cloud chatbot: contracts, financial models, tender files, unpublished drafts.
>
> Today I am releasing Midad, a free and open-source add-in that works inside Word, Excel and PowerPoint on Windows, with any AI model on your own PC. Your documents and conversations stay on that PC. There is no account, no subscription and no telemetry.
>
> What it does:
>
> - In Word, its edits arrive as tracked changes that you accept or reject, and it replies in comment threads with what it changed and why.
> - In Excel, it explains formulas and traces where a number comes from, with cell references you can click. It changes assumptions without breaking formulas, finds errors, and builds PivotTables and charts.
> - In PowerPoint, it builds slides from a description with your template's own layouts, fonts and colours, and it can build them from the workbook open in Excel.
> - It remembers the conversation, accepts text, CSV and Word attachments, and has an Arabic and English interface with full right-to-left support.
>
> What you should know:
>
> - Windows only for now. Tracked changes, comments and template layouts need Microsoft 365 or Office 2024.
> - PowerPoint charts are not possible for any add-in. Midad uses a native table instead.
> - Quality varies with the size of the model you run. Midad shows each change before applying it.
> - It has been used inside real Word on one PC so far. Excel and PowerPoint have not been tried in the real applications yet.
> - It is not in Microsoft AppSource, and the installer is not code-signed yet, so Windows warns on first run.
>
> Midad means "ink" in Arabic: ink that stays on your own page.
>
> Download and source code: https://github.com/abdkamal/LocalAI-Office
>
> Midad by Phenix. Not affiliated with Microsoft.

<div dir="rtl" lang="ar">

### العربية

> بعض المستندات لا يصحّ لصقها في روبوت محادثة سحابي: العقود، والنماذج المالية، وملفات المناقصات، والمسوّدات التي لم تُنشر.
>
> أُطلق اليوم «مداد»: إضافة مجانية مفتوحة المصدر تعمل داخل Word وExcel وPowerPoint على Windows، مع أي نموذج ذكاء اصطناعي على جهازك أنت. مستنداتك ومحادثاتك تبقى على ذلك الجهاز. لا حساب ولا اشتراك ولا جمع لبيانات الاستخدام.
>
> ماذا يفعل:
>
> - في Word تصل تعديلاته تغييراتٍ متعقَّبة تقبلها أو ترفضها، ويردّ في سلاسل التعليقات بما غيّره وسبب تغييره.
> - في Excel يشرح المعادلات ويتتبّع مصدر كل رقم، بمراجع خلايا تنقرها فتنتقل إليها. ويغيّر الافتراضات دون أن يكسر المعادلات، ويكشف الأخطاء، وينشئ جداول PivotTable والمخططات.
> - في PowerPoint يبني الشرائح من وصف تكتبه، بتخطيطات قالبك وخطوطه وألوانه، ويستطيع أن يبنيها من المصنّف المفتوح في Excel.
> - يتذكّر المحادثة، ويقبل إرفاق ملفات نصية وملفات CSV وWord، وواجهته عربية وإنجليزية مع دعم كامل للكتابة من اليمين إلى اليسار.
>
> وما ينبغي أن تعرفه:
>
> - يعمل على Windows فقط حاليًّا. والتغييرات المتعقَّبة والتعليقات وتخطيطات القالب تتطلب Microsoft 365 أو Office 2024.
> - مخططات PowerPoint غير ممكنة لأي إضافة، ويضع «مداد» مكانها جدولًا أصليًّا.
> - الجودة تتفاوت بحسب حجم النموذج الذي تشغّله، و«مداد» يعرض كل تعديل قبل تنفيذه.
> - جُرِّب داخل Word الحقيقي على جهاز واحد حتى الآن. أما Excel وPowerPoint فتغطيهما الاختبارات الآلية وحدها.
> - ليس متوفرًا في Microsoft AppSource، وبرنامج التثبيت غير موقَّع رقميًّا بعد، فيعرض Windows تحذيرًا عند أول تشغيل.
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

> 1/5 Midad is out: a free, open-source add-in that puts private AI inside Word, Excel and PowerPoint on Windows. It works with any model on your own PC. No account, no cloud, no telemetry. https://github.com/abdkamal/LocalAI-Office

> 2/5 In Word, every edit arrives as a tracked change: accept it or reject it. Midad also replies in comment threads with what it changed and why. (Needs Microsoft 365 or Office 2024.)

> 3/5 In Excel, it explains formulas and traces where a number comes from. Cell references in the answer are clickable. It changes assumptions without breaking formulas, finds errors, and builds PivotTables and charts.

> 4/5 In PowerPoint, it builds slides with your template's own layouts, fonts and colours (Microsoft 365 or Office 2024), and can build them from the workbook open in Excel. No PowerPoint charts: no add-in can create them.

> 5/5 Limits: Windows only. Not in AppSource. Installer not code-signed, so SmartScreen warns. Quality varies with model size. Tried in real Word on one PC; Excel and PowerPoint not yet. MIT. Not affiliated with Microsoft. https://github.com/abdkamal/LocalAI-Office/releases/latest

<div dir="rtl" lang="ar">

### العربية

> 1/5 صدر «مداد»: إضافة مجانية مفتوحة المصدر تضع ذكاءً اصطناعيًّا خاصًّا داخل Word وExcel وPowerPoint على Windows. يعمل مع أي نموذج على جهازك أنت. لا حساب ولا سحابة ولا جمع لبيانات الاستخدام. https://github.com/abdkamal/LocalAI-Office

> 2/5 في Word يصل كل تعديل تغييرًا متعقَّبًا: تقبله أو ترفضه. ويردّ «مداد» في سلاسل التعليقات بما غيّره وسبب تغييره. (يتطلب Microsoft 365 أو Office 2024.)

> 3/5 في Excel يشرح المعادلات ويتتبّع مصدر كل رقم، ومراجع الخلايا في الإجابة تُنقر فتنتقل إليها. يغيّر الافتراضات دون أن يكسر المعادلات، ويكشف الأخطاء، وينشئ جداول PivotTable والمخططات.

> 4/5 في PowerPoint يبني الشرائح بتخطيطات قالبك وخطوطه وألوانه (Microsoft 365 أو Office 2024)، ويستطيع أن يبنيها من المصنّف المفتوح في Excel. أما مخططات PowerPoint فلا تستطيع أي إضافة إنشاءها.

> 5/5 الحدود: Windows فقط. غير متوفر في AppSource. برنامج التثبيت غير موقَّع بعد، فيحذّر SmartScreen. الجودة تتفاوت بحسب حجم النموذج. جُرِّب في Word الحقيقي على جهاز واحد، دون Excel وPowerPoint. رخصة MIT. لا يتبع Microsoft. https://github.com/abdkamal/LocalAI-Office/releases/latest

</div>

---

## 9. Demo video script · نص الفيديو التوضيحي

Length: about 90 seconds. One take per language is best: when Office is set to Arabic, the pane follows it, so the Arabic recording shows the Arabic interface.

**Recording rules**

- Record on Microsoft 365 or Office 2024. The tracked-change shot needs it.
- Use a sample document and a sample workbook with no real names or figures.
- Show the model's real speed. If you shorten the wait in editing, say so on screen ("waiting time shortened").
- Do not cut the confirmation step or the Accept step. They are the main points.
- Add subtitles in the language of the voice-over.

<div dir="rtl" lang="ar">

المدة: نحو 90 ثانية. الأفضل تسجيل مستقل لكل لغة: حين تكون لغة Office هي العربية تتبعها اللوحة، فيعرض التسجيل العربي الواجهة العربية.

**قواعد التسجيل**

- يُسجَّل على Microsoft 365 أو Office 2024، فلقطة التغييرات المتعقَّبة تتطلب ذلك.
- يُستعمل مستند ومصنّف تجريبيان ليس فيهما أسماء ولا أرقام حقيقية.
- تُعرض سرعة النموذج الحقيقية. وإذا اختُصر زمن الانتظار في المونتاج، يُكتب ذلك على الشاشة («اختُصر زمن الانتظار»).
- لا تُحذف خطوة الاستئذان ولا خطوة القبول، فهما أهم ما في العرض.
- تُضاف ترجمة مكتوبة بلغة التعليق الصوتي.

</div>

### English: shot list and voice-over

| # | Time | On screen | Voice-over |
| --- | --- | --- | --- |
| 1 | 0:00–0:06 | Word is open with a sample report. Nothing else on screen. | "This is a Word document. It is the kind I would not paste into a cloud chatbot." |
| 2 | 0:06–0:12 | Click the Midad button on the Home tab. The pane opens beside the document. | "This is Midad. It opens beside the document, and the model runs on this PC." |
| 3 | 0:12–0:24 | Type "Summarize this document in three points". The answer appears. Click Insert. | "I ask for a summary. One click inserts the answer into the document." |
| 4 | 0:24–0:36 | Type: Replace "first quarter" with "Q1" everywhere. The card "Midad wants to: ..." appears with Apply and Skip. Click Apply. | "Now a change, in plain words. Midad shows what it is about to do, and waits. I click Apply." |
| 5 | 0:36–0:48 | The edits appear in the document as tracked changes. Open the Review tab. Accept one change, reject another. | "The edit arrives as a tracked change. I accept it or reject it, as I would with a colleague's edit." |
| 6 | 0:48–1:02 | Switch to Excel with a sample workbook. Select a total and ask "Where does this number come from?". The answer lists cell references. Click one; that cell is selected in the sheet. | "In Excel, I ask where a number comes from. The cell references in the answer are clickable." |
| 7 | 1:02–1:12 | Unplug the network cable (or switch on airplane mode) with the network icon in view. Ask another question. The answer appears. | "Now I disconnect the network. It still answers, because the model is on this PC." |
| 8 | 1:12–1:22 | Open Settings, click "Run a self-check". The checks complete one by one, each with a mark beside it. | "The self-check tests every part on this PC, and gives a report with no document text in it." |
| 9 | 1:22–1:30 | End card: logo, the one-line, the repository address, and the lines "Tracked changes need Microsoft 365 or Office 2024" and "Not affiliated with Microsoft". | "Midad. Private AI inside Word, Excel and PowerPoint. Free and open source, for Windows." |

<div dir="rtl" lang="ar">

### العربية: قائمة اللقطات والتعليق الصوتي

| # | الزمن | على الشاشة | التعليق الصوتي |
| --- | --- | --- | --- |
| 1 | 0:00–0:06 | Word مفتوح وفيه تقرير تجريبي، ولا شيء غيره على الشاشة. | «هذا مستند Word، من النوع الذي لا ألصقه في روبوت محادثة سحابي.» |
| 2 | 0:06–0:12 | نقرة على زر «مداد» في تبويب «الشريط الرئيسي»، فتُفتح اللوحة بجانب المستند. | «هذا مداد. يُفتح بجانب المستند، والنموذج يعمل على هذا الجهاز.» |
| 3 | 0:12–0:24 | كتابة «لخّص هذا المستند في ثلاث نقاط». تظهر الإجابة، ثم نقرة على «إدراج». | «أطلب تلخيصًا، وبنقرة واحدة أدرج الإجابة في المستند.» |
| 4 | 0:24–0:36 | كتابة: استبدل «الربع الأول» بـ «الفصل الأول» في المستند كله. تظهر بطاقة «مداد يريد أن ينفّذ» وفيها «تنفيذ» و«تخطٍّ». نقرة على «تنفيذ». | «والآن تعديل، أطلبه بكلام عادي. يعرض مداد ما ينوي فعله وينتظر، فأضغط تنفيذ.» |
| 5 | 0:36–0:48 | تظهر التعديلات في المستند تغييراتٍ متعقَّبة. فتح تبويب «مراجعة»، ثم قبول تغيير ورفض آخر. | «يصل التعديل تغييرًا متعقَّبًا، أقبله أو أرفضه كما أفعل مع تعديل زميل.» |
| 6 | 0:48–1:02 | الانتقال إلى Excel وفيه مصنّف تجريبي. تحديد خلية مجموع وكتابة «من أين جاء هذا الرقم؟». تسرد الإجابة مراجع خلايا، وبنقرة على أحدها تُحدَّد تلك الخلية في الورقة. | «وفي Excel أسأل: من أين جاء هذا الرقم؟ مراجع الخلايا في الإجابة تُنقر، فتأخذني إلى الخلية.» |
| 7 | 1:02–1:12 | فصل كابل الشبكة (أو تفعيل وضع الطيران) وأيقونة الشبكة ظاهرة. ثم سؤال آخر، وتظهر الإجابة. | «أفصل الآن الشبكة. ما زال يجيب، لأن النموذج على هذا الجهاز.» |
| 8 | 1:12–1:22 | فتح «الإعدادات» ثم «تشغيل الفحص الذاتي». تكتمل الفحوص واحدًا بعد آخر، وبجانب كل منها علامة. | «الفحص الذاتي يختبر كل جزء على هذا الجهاز، ويعطي تقريرًا ليس فيه شيء من نص المستند.» |
| 9 | 1:22–1:30 | بطاقة الختام: الشعار، والسطر الرسمي، وعنوان المستودع، وعبارتا «التغييرات المتعقَّبة تتطلب Microsoft 365 أو Office 2024» و«منتج مستقل لا يتبع شركة Microsoft». | «مداد. ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint. مجاني ومفتوح المصدر، لنظام Windows.» |

</div>

---

## 10. Email to an editor or journalist · رسالة إلى محرّر أو صحفي

### English

**Subject:** Midad: open-source AI add-in for Word, Excel and PowerPoint that runs on the user's own PC

> Hello [editor's name],
>
> I am [your name] from Phenix. I have released Midad, a free, open-source add-in that puts an AI assistant inside Word, Excel and PowerPoint on Windows. I am writing because [one sentence on why it fits this publication's readers].
>
> The point of Midad is privacy. It works with any AI model on the user's own PC, through Ollama, LM Studio or a similar local server, so documents and conversations stay on the machine. There is no account, no subscription and no telemetry. In Word its edits arrive as tracked changes to accept or reject; in Excel it explains formulas and traces numbers to their cells; in PowerPoint it builds slides in the user's own template.
>
> The limits, stated plainly: it is Windows only; tracked changes, comments and template layouts need Microsoft 365 or Office 2024; PowerPoint charts are not possible for any add-in; it is not in Microsoft AppSource and the installer is not code-signed yet; and it has been used inside real Word on one PC so far, while Excel and PowerPoint are covered by automated tests alone. The interface is in Arabic and English with full right-to-left support.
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
> غاية «مداد» هي الخصوصية. يعمل مع أي نموذج ذكاء اصطناعي على جهاز المستخدم نفسه، عبر Ollama أو LM Studio أو خادم محلي مماثل، فتبقى المستندات والمحادثات على الجهاز. لا حساب ولا اشتراك ولا جمع لبيانات الاستخدام. في Word تصل تعديلاته تغييراتٍ متعقَّبة تُقبَل أو تُرفَض، وفي Excel يشرح المعادلات ويتتبّع كل رقم إلى خلاياه، وفي PowerPoint يبني الشرائح بقالب المستخدم نفسه. وواجهته عربية وإنجليزية، مع دعم كامل للكتابة من اليمين إلى اليسار.
>
> وأذكر حدوده بوضوح: يعمل على Windows فقط؛ والتغييرات المتعقَّبة والتعليقات وتخطيطات القالب تتطلب Microsoft 365 أو Office 2024؛ ومخططات PowerPoint غير ممكنة لأي إضافة؛ وليس متوفرًا في متجر Microsoft AppSource، وبرنامج التثبيت غير موقَّع رقميًّا بعد؛ وجُرِّب داخل Word الحقيقي على جهاز واحد حتى الآن، أما Excel وPowerPoint فتغطيهما الاختبارات الآلية وحدها.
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
| Secondary | Ollama Excel add-in · LM Studio Word add-in · llama.cpp Word add-in · local LLM for Microsoft Office · AI for Excel without internet · offline AI for PowerPoint · open-source AI add-in for Office · AI for confidential documents · AI that keeps documents on your PC · Arabic AI assistant for Word · right-to-left AI assistant · summarise a Word document offline · AI tracked changes in Word · explain Excel formulas with AI · AI slides from an Excel workbook |

Where to use them: the page title, the first heading, the first paragraph of the README, the GitHub "About" text and the image alt text.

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
| ثانوية | ذكاء اصطناعي لـ Excel بدون إنترنت · ذكاء اصطناعي لـ PowerPoint بدون إنترنت · ذكاء اصطناعي محلي لـ Office · مساعد ذكاء اصطناعي عربي لـ Word · مساعد ذكي يدعم الكتابة من اليمين إلى اليسار · تلخيص مستند Word بالذكاء الاصطناعي · تدقيق لغوي بالذكاء الاصطناعي دون إنترنت · ذكاء اصطناعي للمستندات السرّية · ذكاء اصطناعي يحافظ على الخصوصية · إضافة مفتوحة المصدر لـ Office · تعقّب التغييرات بالذكاء الاصطناعي في Word · شرح معادلات Excel بالذكاء الاصطناعي · إنشاء شرائح PowerPoint من ملف Excel |
| صيغ يكتبها الباحثون | ذكاء اصطناعي للوورد بدون نت · ذكاء اصطناعي للإكسل · ذكاء اصطناعي للبوربوينت · إضافة ذكاء اصطناعي للأوفيس |

ملاحظة عن الصف الأخير: كثير من الباحثين يكتبون أسماء البرامج بالحروف العربية. في نصوصنا تبقى الأسماء بالحروف اللاتينية، وتُستعمل هذه الصيغ في حقول الكلمات المفتاحية وأوصاف الصفحات فقط.

أين تُستعمل: عنوان الصفحة، والعنوان الأول، والفقرة الأولى من ملف README العربي، والنص البديل للصور.

عنوان ووصف مقترحان للصفحة العربية:

> العنوان: مداد: ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint يعمل على جهازك (مجاني ومفتوح المصدر)
>
> الوصف: «مداد» يضع مساعدًا ذكيًّا داخل Word وExcel وPowerPoint على Windows. النموذج يعمل على جهازك أنت مع Ollama أو LM Studio. لا حساب ولا سحابة. مجاني ومفتوح المصدر.

</div>

---

## 12. Launch checklist for the owner · قائمة الإطلاق لمالك المشروع

These are steps only the owner can take.

### English

- [ ] The repository is private. Nothing can be promoted until it is made public (Settings → General → Danger Zone → Change visibility). GitHub Pages on a private repository needs a paid plan; on a public one it is free.

**Name and identity**

- [ ] Have a trademark search run for "Midad" and «مداد» (and for "Phenix") in the countries where you plan to promote the product. No search has been done. Do this before any paid marketing.
- [ ] Check which domain names and social media handles are available, and register the ones you will use.

**Trust**

- [ ] Buy a code-signing certificate and sign the installer. Signing is the way to remove the SmartScreen warning; depending on the type of certificate, Windows may keep showing the warning for a while after you start signing. Until the installer is signed, keep the "More info > Run anyway" instruction in the README and in every post.
- [ ] Read `SECURITY.md` and `PRIVACY.md` again, and be ready to answer security and privacy questions from them: the localhost certificate, what runs on the PC and when, what is stored on the PC, and what is and is not sent anywhere.

**Repository**

- [ ] Enable GitHub Pages for the `/docs` folder (repository Settings > Pages > deploy from a branch > `/docs`).
- [ ] Upload `docs/assets/social-preview.png` as the repository's social preview (repository Settings > General > Social preview).
- [ ] Set the "About" text, the website address and the topics from section 3.
- [ ] Create the first release by pushing a `v1.0.0` tag, then check that the installer (`Midad-Setup-<version>.exe`) appears under Releases and that the `releases/latest` link opens that release.

**Testing**

- [ ] Test on 3 to 5 real PCs before announcing. One is done: Midad was installed and used inside real Word there (Windows 11, 32-bit Office). Excel, PowerPoint, tracked changes and comment replies have not been tried in the real applications, so they come first. Include at least one PC with Microsoft 365 or Office 2024 and one with Office 2016, 2019 or 2021. On each, run the installer, the self-check, a tracked edit in Word, a traced formula in Excel and a slide in PowerPoint, then uninstall. Then update the testing sentence in every post with what you verified.
- [ ] Download the installer from the release page on a clean PC, so that you see exactly what a new user sees, including the SmartScreen warning.

**Material**

- [ ] Record the demo video from section 9, in English and in Arabic.
- [ ] Replace every placeholder in square brackets in this kit.

**Launch day**

- [ ] Post in one place at a time, and stay to answer comments. Use the FAQ in section 13.
- [ ] Do not ask friends to upvote, and do not post the same text to many communities at once. Both go against the rules or the etiquette of these sites.

<div dir="rtl" lang="ar">

### العربية

هذه خطوات لا يقدر عليها إلا مالك المشروع.

- [ ] المستودع خاص حاليًّا. لا يمكن الترويج لشيء قبل جعله عامًّا (Settings → General → Danger Zone → Change visibility). وخدمة GitHub Pages على مستودع خاص تتطلب خطة مدفوعة، وهي مجانية على المستودع العام.

**الاسم والهوية**

- [ ] إجراء بحث عن العلامات التجارية للاسمين «مداد» و Midad (ولاسم «فينكس» أيضًا) في البلدان التي تنوي الترويج فيها. لم يُجرَ أي بحث حتى الآن. يُنجَز ذلك قبل أي تسويق مدفوع.
- [ ] التحقق من أسماء النطاقات وحسابات التواصل الاجتماعي المتاحة، وحجز ما ستستعمله منها.

**الثقة**

- [ ] شراء شهادة توقيع برمجيات وتوقيع برنامج التثبيت بها. التوقيع هو السبيل إلى إزالة تحذير SmartScreen، وقد يستمر ظهور التحذير مدةً بعد بدء التوقيع بحسب نوع الشهادة. وإلى أن يُوقَّع البرنامج، تبقى عبارة "More info > Run anyway" في ملف README وفي كل منشور.
- [ ] قراءة الملفين `SECURITY.md` و `PRIVACY.md` مجددًا، والاستعداد للإجابة عن أسئلة الأمان والخصوصية منهما: شهادة localhost، وما الذي يعمل على الجهاز ومتى، وما الذي يُحفَظ على الجهاز، وما الذي يُرسَل وما الذي لا يُرسَل.

**المستودع**

- [ ] تفعيل GitHub Pages لمجلد `/docs` (من إعدادات المستودع: Settings > Pages، ثم النشر من فرع واختيار `/docs`).
- [ ] رفع الملف `docs/assets/social-preview.png` صورةَ معاينة اجتماعية للمستودع (Settings > General > Social preview).
- [ ] ضبط نص الوصف وعنوان الموقع والموضوعات كما في القسم الثالث.
- [ ] إنشاء الإصدار الأول بدفع الوسم `v1.0.0`، ثم التحقق من ظهور برنامج التثبيت (`Midad-Setup-<version>.exe`) في صفحة الإصدارات ومن أن رابط `releases/latest` يفتح ذلك الإصدار.

**الاختبار**

- [ ] الاختبار على 3 إلى 5 أجهزة حقيقية قبل الإعلان. أُنجز جهاز واحد: ثُبِّت «مداد» واستُعمل عليه داخل Word الحقيقي (Windows 11 مع Office بنسخة 32 بت). أما Excel وPowerPoint والتغييرات المتعقَّبة والرد على التعليقات فلم تُجرَّب في التطبيقات الحقيقية، فلها الأولوية. يكون بين الأجهزة جهاز عليه Microsoft 365 أو Office 2024 وجهاز عليه Office 2016 أو 2019 أو 2021. على كل جهاز: التثبيت، فالفحص الذاتي، فتعديل متعقَّب في Word، وتتبّع معادلة في Excel، وشريحة في PowerPoint، ثم إزالة التثبيت. ثم تُحدَّث جملة الاختبار في كل منشور بما تحقّقتَ منه.
- [ ] تنزيل برنامج التثبيت من صفحة الإصدار على جهاز نظيف، لترى ما يراه المستخدم الجديد تمامًا، ومنه تحذير SmartScreen.

**المواد**

- [ ] تسجيل الفيديو التوضيحي الوارد في القسم التاسع، بالعربية والإنجليزية.
- [ ] ملء كل موضع بين معقوفين في هذه العُدّة.

**يوم الإطلاق**

- [ ] النشر في موقع واحد في كل مرة، والبقاء للرد على التعليقات بالاستعانة بالأسئلة المتكررة في القسم الثالث عشر.
- [ ] لا يُطلب من الأصدقاء التصويت، ولا يُنشر النص نفسه في مجتمعات كثيرة دفعة واحدة. كلا الأمرين يخالف قواعد هذه المواقع أو أعرافها.

</div>

---

## 13. FAQ for replying to comments · أسئلة متكررة للرد على التعليقات

For longer answers, point to `SECURITY.md` and `PRIVACY.md` in the repository.

### English

**Is it safe to trust the certificate?**
Office only loads add-ins over HTTPS, so Midad needs a certificate for "localhost". It is created on your PC during setup, and the private key never leaves that PC. It is not a certificate authority: it is valid for the single name localhost and cannot be used to impersonate a website or sign software. Windows asks you once to confirm it, and uninstalling Midad removes it.

**Why is it not in AppSource?**
The store does not accept add-ins that are served from the user's own PC, and that is how Midad works: nothing is hosted on a server of ours. So Midad is distributed as a download from GitHub.

**Why does Windows SmartScreen show a warning?**
The installer is not code-signed yet. On first run, choose "More info", then "Run anyway". You can check the SHA-256 listed with each release, or build the installer from source. It needs no administrator rights and installs for the current user only.

**Which model should I use?**
Any model on your PC. Midad lists every model of every running model server: Ollama, LM Studio, llama.cpp, Jan, or any OpenAI-compatible server. The model does not need tool calling. Quality varies with the model's size: a small model handles one clear instruction at a time, a larger one handles requests with several parts. If you have no model, "Get an AI model" installs Ollama and downloads one that fits your PC's memory; 8 GB of RAM is a comfortable minimum. The self-check tells you whether the model you chose can edit documents.

**Does it phone home? Are my conversations stored?**
It collects nothing. There is no account, no telemetry, no crash reporting and no update check, and Phenix receives no data. The conversation is saved on your own PC, under your Windows user, so that it is still there when you reopen Office. It is never uploaded. The **+** button (New conversation) erases it, a setting turns saving off, and uninstalling deletes it. Midad uses the internet only when you ask it to, for example when "Get an AI model" downloads Ollama and a model. One case to be aware of: if you configure a model server on another machine, your text goes to that machine, and the pane marks it.

**Which version of Office do I need?**
Windows 10 or 11 with Office 2016 or later. Questions, quick actions, Word formatting and the Excel commands work from Office 2016; PivotTables need Excel 2019 or later. Tracked changes, comment threads and the PowerPoint slide commands need Microsoft 365 or Office 2024, and native PowerPoint tables need a recent Microsoft 365. On older versions those commands are not offered, and Word edits are applied directly. The self-check lists exactly which commands your Office offers. So far Midad has been used inside real Word on one PC; Excel, PowerPoint, tracked changes and comment replies are covered by automated tests but have not been tried in the real applications.

**Can it make charts in PowerPoint?**
No. Microsoft's add-in interface for PowerPoint has no chart commands, so no add-in can. Midad puts the numbers on the slide as a native table. For a chart, have Midad make it in Excel, then paste it.

**Does it run on Mac or in Office on the web?**
No. It is Windows only for now.

<div dir="rtl" lang="ar">

### العربية

للإجابات المفصّلة يُحال السائل إلى الملفين `SECURITY.md` و `PRIVACY.md` في المستودع.

**هل الثقة بالشهادة آمنة؟**
لا يحمّل Office الإضافات إلا عبر HTTPS، ولذلك يحتاج «مداد» إلى شهادة للاسم localhost. تُنشأ الشهادة على جهازك أثناء التثبيت، ومفتاحها الخاص لا يغادر الجهاز. وهي ليست سلطة إصدار شهادات: تصلح للاسم localhost وحده، ولا يمكن استعمالها لانتحال موقع ولا لتوقيع برنامج. يسألك Windows مرة واحدة لتأكيدها، وإزالة «مداد» تحذفها.

**لماذا لا يوجد في AppSource؟**
المتجر لا يقبل الإضافات التي تُقدَّم من جهاز المستخدم نفسه، وهكذا يعمل «مداد»: لا شيء منه مستضاف على خادم لنا. ولذلك يُوزَّع بالتنزيل من GitHub.

**لماذا يعرض Windows SmartScreen تحذيرًا؟**
لأن برنامج التثبيت غير موقَّع رقميًّا بعد. عند أول تشغيل اختر "More info" ثم "Run anyway". ويمكنك مطابقة قيمة SHA-256 المنشورة مع كل إصدار، أو بناء برنامج التثبيت من المصدر. وهو لا يحتاج إلى صلاحيات المسؤول، ويُثبَّت للمستخدم الحالي فقط.

**أي نموذج أستعمل؟**
أي نموذج على جهازك. يعرض «مداد» كل النماذج في كل خادم نماذج يعمل: Ollama أو LM Studio أو llama.cpp أو Jan أو أي خادم متوافق مع OpenAI. ولا يُشترط أن يدعم النموذج استدعاء الأدوات. الجودة تتفاوت بحسب حجم النموذج: النموذج الصغير ينفّذ تعليمة واضحة واحدة في كل مرة، والأكبر ينفّذ الطلبات المتعددة الأجزاء. وإن لم يكن لديك نموذج، فخيار "Get an AI model" يثبّت Ollama وينزّل نموذجًا يناسب ذاكرة جهازك، والحد الأدنى المريح 8 غيغابايت من الذاكرة. والفحص الذاتي يخبرك هل يستطيع النموذج الذي اخترته تعديل المستندات.

**هل يتصل بخوادم خارجية؟ وهل تُحفَظ محادثاتي؟**
لا يجمع شيئًا. لا حساب ولا جمع لبيانات الاستخدام ولا تقارير أعطال ولا فحص للتحديثات، ولا تتلقى «فينكس» أي بيانات. تُحفَظ المحادثة على جهازك أنت، ضمن حساب مستخدم Windows، لتجدها حين تعيد فتح Office، ولا تُرفَع إلى أي مكان. زر **+** (محادثة جديدة) يمحوها، وفي الإعدادات خيار يوقف الحفظ، وإزالة التثبيت تحذفها. ولا يستعمل «مداد» الإنترنت إلا بطلب منك، كأن ينزّل خيار "Get an AI model" برنامج Ollama ونموذجًا. وهناك حالة ينبغي الانتباه لها: إذا أعددتَ خادم نماذج على جهاز آخر، ذهب نصّك إلى ذلك الجهاز، واللوحة تشير إلى ذلك.

**أي إصدار من Office أحتاج؟**
Windows 10 أو 11 مع Office 2016 أو أحدث. الأسئلة والإجراءات السريعة وتنسيق Word وأوامر Excel تعمل ابتداءً من Office 2016، وجداول PivotTable تتطلب Excel 2019 أو أحدث. أما التغييرات المتعقَّبة وسلاسل التعليقات وأوامر الشرائح في PowerPoint فتتطلب Microsoft 365 أو Office 2024، والجداول الأصلية في PowerPoint تتطلب إصدارًا حديثًا من Microsoft 365. وفي الإصدارات الأقدم لا تُعرَض تلك الأوامر، وتُنفَّذ تعديلات Word مباشرة. والفحص الذاتي يسرد بدقة الأوامر التي يتيحها Office عندك. وقد استُعمل «مداد» حتى الآن داخل Word الحقيقي على جهاز واحد. أما Excel وPowerPoint والتغييرات المتعقَّبة والرد على التعليقات فتغطيها الاختبارات الآلية، ولم تُجرَّب في التطبيقات الحقيقية.

**هل ينشئ مخططات في PowerPoint؟**
لا. واجهة الإضافات التي توفّرها Microsoft لـ PowerPoint ليس فيها أوامر للمخططات، فلا تستطيع ذلك أي إضافة. يضع «مداد» الأرقام على الشريحة في جدول أصلي. وإن أردت مخططًا فاطلب من «مداد» إنشاءه في Excel ثم الصقه.

**هل يعمل على Mac أو في Office على الويب؟**
لا. يعمل على Windows فقط حاليًّا.

</div>

---

Midad is free, open-source software released under the MIT licence by Phenix. Midad is an independent project and is not affiliated with or endorsed by Microsoft. Word, Excel, PowerPoint, Office and Windows are trademarks of Microsoft.

<div dir="rtl" lang="ar">

«مداد» برنامج مجاني مفتوح المصدر تصدره «فينكس» برخصة MIT. وهو مشروع مستقل لا يتبع شركة Microsoft ولا يحظى بتزكيتها. الأسماء Word وExcel وPowerPoint وOffice وWindows علامات تجارية لشركة Microsoft.

</div>
