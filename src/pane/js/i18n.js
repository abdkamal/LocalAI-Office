/* Midad - interface texts. English and Arabic; add a language by adding one more column to every entry
   (tests/unit check that no entry is missing a language) and an <option> in taskpane.html.
   Midad.t(key, a, b) -> text with {0} {1} replaced.   ES5 only (see compat.js). */
(function (root) {
  'use strict';
  var M = root.Midad = root.Midad || {};

  var RTL = { ar: true, he: true, fa: true, ur: true };
  var STR = {
    'brand': { en: 'Midad', ar: 'مداد' },
    'common.back': { en: 'Back', ar: 'رجوع' },
    'common.copy': { en: 'Copy', ar: 'نسخ' },
    'common.copied': { en: 'Copied.', ar: 'تم النسخ.' },

    'top.new': { en: 'New conversation', ar: 'محادثة جديدة' },
    'top.settings': { en: 'Settings', ar: 'الإعدادات' },
    'bar.title': { en: 'Choose the model', ar: 'اختيار النموذج' },
    'bar.searching': { en: 'Looking for a model server…', ar: 'جارٍ البحث عن خادم النماذج…' },
    'bar.noServer': { en: 'No model server is running', ar: 'لا يوجد خادم نماذج يعمل' },
    'bar.noModel': { en: '{0}: no model downloaded yet', ar: '{0}: لم يُنزَّل أي نموذج بعد' },
    'bar.noAddinServer': { en: 'Midad is not running', ar: 'مداد لا يعمل' },

    'ask.placeholder': { en: 'Ask, or tell Midad what to change…', ar: 'اسأل، أو اطلب من مداد تعديلًا…' },
    'ask.send': { en: 'Send (Enter)', ar: 'إرسال (Enter)' },
    'ask.stop': { en: 'Stop', ar: 'إيقاف' },
    'ask.wants': { en: 'Midad wants to:', ar: 'مداد يريد أن ينفّذ:' },
    'ask.apply': { en: 'Apply', ar: 'تنفيذ' },
    'ask.skip': { en: 'Skip', ar: 'تخطٍّ' },
    'ask.always': { en: 'Apply without asking from now on', ar: 'نفّذ دون سؤال من الآن فصاعدًا' },
    'opt.useSel': { en: 'Include my selection', ar: 'أرفق ما حدّدتُه' },
    'opt.edit': { en: 'Let Midad edit', ar: 'اسمح لمداد بالتعديل' },

    'chat.working': { en: 'Working on the document…', ar: 'يعمل على المستند…' },
    'chat.thinking': { en: 'Thinking…', ar: 'يفكّر…' },
    'chat.done': { en: 'Done.', ar: 'تم.' },
    'chat.cancelled': { en: 'cancelled', ar: 'أُلغي' },
    'chat.skipped': { en: 'skipped', ar: 'تم تخطّيه' },
    'chat.undoHint': { en: 'Tip: Ctrl+Z in the document undoes Midad\'s changes.', ar: 'تلميح: Ctrl+Z داخل المستند يتراجع عن تعديلات مداد.' },
    'chat.badFormat': { en: 'This model did not produce a usable command. Rephrase the request, or pick a stronger model (the self-check in Settings shows whether a model can edit).', ar: 'لم يُنتج هذا النموذج أمرًا صالحًا. أعد صياغة الطلب أو اختر نموذجًا أقوى (الفحص الذاتي في الإعدادات يبيّن إن كان النموذج قادرًا على التعديل).' },
    'chat.maxSteps': { en: 'Stopped after {0} steps without a final answer. Check the document and ask again more precisely.', ar: 'توقّف بعد {0} خطوات دون إجابة نهائية. راجع المستند وأعد الطلب بصيغة أدق.' },

    'act.insert': { en: 'Insert', ar: 'إدراج' },
    'act.copy': { en: 'Copy', ar: 'نسخ' },
    'act.inserted': { en: 'Inserted at the selection.', ar: 'تم الإدراج عند التحديد.' },
    'act.insertFailed': { en: 'Could not insert:', ar: 'تعذّر الإدراج:' },
    'act.copyFailed': { en: 'Could not copy.', ar: 'تعذّر النسخ.' },

    'err.addinServer': { en: 'Midad is not running. Open "Midad" from the Start menu, then try again.', ar: 'مداد لا يعمل الآن. افتح «Midad» من قائمة ابدأ ثم أعد المحاولة.' },
    'err.backendDown': { en: '{0} is not answering. Start it, then try again.', ar: '{0} لا يستجيب. شغّله ثم أعد المحاولة.' },
    'err.modelMissing': { en: 'The model "{0}" is not available on the model server. Pick another one in Settings.', ar: 'النموذج «{0}» غير متاح على خادم النماذج. اختر نموذجًا آخر من الإعدادات.' },
    'err.context': { en: 'The request is larger than this model\'s context window. Select less text, start a new conversation, or lower "Document context" in Settings.', ar: 'الطلب أكبر من نافذة السياق لهذا النموذج. حدّد نصًّا أقل، أو ابدأ محادثة جديدة، أو صغّر «سياق المستند» في الإعدادات.' },
    'err.memory': { en: 'This PC does not have enough free memory for "{0}". Close other programs or pick a smaller model.', ar: 'لا توجد ذاكرة كافية على هذا الجهاز للنموذج «{0}». أغلق برامج أخرى أو اختر نموذجًا أصغر.' },
    'err.generic': { en: 'Something went wrong.', ar: 'حدث خطأ.' },
    'err.cutOff': { en: 'The model ran out of room before it could answer: its context window is too small for this request. In Ollama, open Settings and raise "Context length" to 8k or more; or select less text, or press + to start a new conversation.', ar: 'امتلأت نافذة سياق النموذج قبل أن يجيب: هي أصغر من هذا الطلب. في Ollama افتح الإعدادات وارفع «Context length» إلى 8k أو أكثر؛ أو حدّد نصًّا أقل، أو اضغط + لبدء محادثة جديدة.' },
    'err.onlyThinking': { en: 'The model spent its whole turn thinking and wrote no answer. Try again; if it repeats, raise the context length in the model server, or pick another model.', ar: 'استهلك النموذج دوره كله في التفكير ولم يكتب إجابة. أعد المحاولة؛ وإن تكرر ذلك فارفع طول السياق في خادم النماذج أو اختر نموذجًا آخر.' },
    'chat.retrying': { en: 'No answer yet; trying once more…', ar: 'لم تصل إجابة بعد؛ محاولة ثانية…' },
    'tool.rewriteDoc': { en: 'Replace the whole document with a rewritten version ({0} characters)', ar: 'استبدال نص المستند كله بنسخة مُعادة الصياغة ({0} حرفًا)' },
    'err.empty': { en: 'The model returned nothing. Try again, or try another model.', ar: 'لم يُرجع النموذج شيئًا. أعد المحاولة أو جرّب نموذجًا آخر.' },
    'err.pickModel': { en: 'Choose a model first (top of the pane).', ar: 'اختر نموذجًا أولًا (أعلى اللوحة).' },
    'err.selectText': { en: 'Select some text in the document first.', ar: 'حدّد نصًّا في المستند أولًا.' },
    'err.selectCells': { en: 'Select the cells first.', ar: 'حدّد الخلايا أولًا.' },

    'welcome.readyTitle': { en: 'What would you like to do?', ar: 'بماذا أساعدك؟' },
    'welcome.readyText': { en: 'Ask about the open document, or tell Midad what to change. Everything stays on this PC.', ar: 'اسأل عن المستند المفتوح، أو اطلب من مداد تعديله. كل شيء يبقى على هذا الجهاز.' },
    'welcome.readyNoHost': { en: 'Ask anything. Everything stays on this PC.', ar: 'اسأل ما تشاء. كل شيء يبقى على هذا الجهاز.' },
    'welcome.noServerTitle': { en: 'One step left: a model', ar: 'بقيت خطوة واحدة: النموذج' },
    'welcome.noServerText': { en: 'Midad runs AI models on your own PC through a free model server. None is running right now.', ar: 'مداد يشغّل نماذج الذكاء الاصطناعي على جهازك عبر خادم نماذج مجاني، ولا يوجد خادم يعمل الآن.' },
    'welcome.easy': { en: 'Easiest: open the Start menu and run "Midad - Get an AI model". It installs everything for you.', ar: 'الأسهل: افتح قائمة ابدأ وشغّل «Midad - Get an AI model»، وسيُجهَّز كل شيء تلقائيًّا.' },
    'welcome.manual': { en: 'Or do it yourself:', ar: 'أو نفّذ ذلك بنفسك:' },
    'welcome.step1': { en: 'Install Ollama (free):', ar: 'ثبّت Ollama (مجاني):' },
    'welcome.step2': { en: 'Download a model. In a Command Prompt window:', ar: 'نزّل نموذجًا. في نافذة موجّه الأوامر (Command Prompt):' },
    'welcome.step3': { en: 'Come back here and press "Check again".', ar: 'ارجع إلى هنا واضغط «تحقّق مجددًا».' },
    'welcome.others': { en: 'LM Studio, llama.cpp and Jan work too: start their local server and press the button.', ar: 'يعمل كذلك مع LM Studio وllama.cpp وJan: شغّل خادمها المحلي ثم اضغط الزر.' },
    'welcome.noModelTitle': { en: '{0} is running, but has no model yet', ar: '{0} يعمل، لكن بلا نموذج بعد' },
    'welcome.noModelText': { en: 'Download one model and you are ready.', ar: 'نزّل نموذجًا واحدًا وتصبح جاهزًا.' },
    'welcome.retry': { en: 'Check again', ar: 'تحقّق مجددًا' },

    'ex.wd1': { en: 'Summarize this document in three points', ar: 'لخّص هذا المستند في ثلاث نقاط' },
    'ex.wd2': { en: 'Center all paragraphs and set the font size to 12', ar: 'وسّط كل الفقرات واجعل حجم الخط 12' },
    'ex.wd3': { en: 'Insert a table comparing two options with their pros and cons', ar: 'أدرج جدولًا يقارن بين خيارين مع المزايا والعيوب' },
    'ex.xl1': { en: 'Explain what this sheet contains', ar: 'اشرح ما تحتويه هذه الورقة' },
    'ex.xl2': { en: 'Make the header row bold with a yellow fill', ar: 'اجعل صف العناوين عريضًا بخلفية صفراء' },
    'ex.xl3': { en: 'Add a column chart for the data', ar: 'أضف مخططًا عموديًّا للبيانات' },
    'ex.pp1': { en: 'Summarize this presentation', ar: 'لخّص هذا العرض التقديمي' },
    'ex.pp2': { en: 'Add a closing slide with three key takeaways', ar: 'أضف شريحة ختامية بثلاث خلاصات رئيسية' },
    'ex.pp3': { en: 'Make all the text dark blue', ar: 'اجعل كل النصوص باللون الأزرق الداكن' },

    'chip.summarize': { en: 'Summarize', ar: 'تلخيص' },
    'chip.rewrite': { en: 'Rewrite', ar: 'إعادة صياغة' },
    'chip.proofread': { en: 'Proofread', ar: 'تدقيق لغوي' },
    'chip.shorten': { en: 'Shorten', ar: 'اختصار' },
    'chip.expand': { en: 'Expand', ar: 'توسيع' },
    'chip.toEnglish': { en: '→ English', ar: '← الإنجليزية' },
    'chip.translate': { en: 'Translate', ar: 'ترجمة' },
    'chip.points': { en: 'Key points', ar: 'نقاط رئيسية' },
    'chip.explain': { en: 'Explain', ar: 'شرح' },
    'chip.insights': { en: 'Insights', ar: 'استنتاجات' },
    'chip.formula': { en: 'Suggest a formula', ar: 'اقتراح معادلة' },

    'set.title': { en: 'Settings', ar: 'الإعدادات' },
    'set.backend': { en: 'Model server', ar: 'خادم النماذج' },
    'set.refresh': { en: 'Check again', ar: 'تحقّق مجددًا' },
    'set.model': { en: 'Model', ar: 'النموذج' },
    'set.off': { en: 'not running', ar: 'لا يعمل' },
    'set.connected': { en: 'Connected — {0} model(s).', ar: 'متصل — عدد النماذج: {0}.' },
    'set.notRunning': { en: '{0} is not running on this PC.', ar: '{0} لا يعمل على هذا الجهاز.' },
    'set.remote': { en: 'This model server is on another machine: your text will be sent to it over the network.', ar: 'خادم النماذج هذا على جهاز آخر: سيُرسَل نصّك إليه عبر الشبكة.' },
    'set.askEdit': { en: 'Ask me before each change to the document', ar: 'اسألني قبل كل تعديل على المستند' },
    'set.think': { en: 'Deep thinking (sometimes more accurate, several times slower)', ar: 'تفكير عميق (أدق أحيانًا، وأبطأ بعدة مرات)' },
    'set.ctx': { en: 'Document context sent with each request', ar: 'سياق المستند المرسل مع كل طلب' },
    'set.ctxSmall': { en: 'Small — fast, fits every model', ar: 'صغير — سريع ويناسب كل النماذج' },
    'set.ctxMedium': { en: 'Medium — models with an 8k+ context', ar: 'متوسط — لنماذج بسياق 8k فأكثر' },
    'set.ctxLarge': { en: 'Large — models with a 32k+ context', ar: 'كبير — لنماذج بسياق 32k فأكثر' },
    'set.temp': { en: 'Creativity:', ar: 'الإبداعية:' },
    'set.lang2': { en: 'Translate into (the second translate button)', ar: 'لغة الترجمة (زر الترجمة الثاني)' },
    'set.custom': { en: 'Your standing instructions (optional)', ar: 'تعليماتك الدائمة (اختياري)' },
    'set.customPh': { en: 'e.g. Write formally. Use British spelling.', ar: 'مثال: اكتب بأسلوب رسمي وبالعربية الفصحى.' },
    'set.lang': { en: 'Interface language', ar: 'لغة الواجهة' },
    'set.langAuto': { en: 'Same as Office', ar: 'مثل لغة Office' },
    'set.diag': { en: 'Run a self-check…', ar: 'تشغيل الفحص الذاتي…' },
    'set.track': { en: 'Record edits in Word as tracked changes (accept or reject them on the Review tab)', ar: 'سجّل تعديلات Word كتغييرات متعقَّبة (تقبلها أو ترفضها من تبويب «مراجعة»)' },
    'set.remember': { en: 'Remember the conversation after Office is closed (kept on this PC only)', ar: 'تذكّر المحادثة بعد إغلاق Office (تُحفظ على هذا الجهاز فقط)' },
    'set.share': { en: 'Let Midad in the other Office applications see what is open here', ar: 'اسمح لمداد في تطبيقات Office الأخرى برؤية ما هو مفتوح هنا' },
    'other.use': { en: 'Use what is open in {0}', ar: 'استخدم ما هو مفتوح في {0}' },
    'attach.title': { en: 'Attach a file (text, CSV, Word)', ar: 'إرفاق ملف (نص، CSV، Word)' },
    'attach.remove': { en: 'Remove the attached file', ar: 'إزالة الملف المرفق' },
    'attach.unsupported': { en: 'This file type cannot be read here. Text, CSV, Markdown, JSON and Word (.docx) files work.', ar: 'لا يمكن قراءة هذا النوع من الملفات هنا. تعمل ملفات النص وCSV وMarkdown وJSON وWord (.docx).' },
    'attach.tooBig': { en: 'The file is larger than 5 MB.', ar: 'حجم الملف أكبر من 5 ميغابايت.' },
    'ask.tracked': { en: '(as a tracked change)', ar: '(كتغيير متعقَّب)' },
    'chat.restored': { en: 'Earlier conversation, restored', ar: 'محادثة سابقة مُستعادة' },
    'cell.goto': { en: 'Go to {0}', ar: 'الانتقال إلى {0}' },
    'cell.failed': { en: 'Could not go to {0}.', ar: 'تعذّر الانتقال إلى {0}.' },
    'about.by': { en: 'by Phenix', ar: 'من إنتاج فينكس (Phenix)' },
    'about.privacy': { en: 'Your documents and conversations never leave this PC. No account, no telemetry.', ar: 'مستنداتك ومحادثاتك لا تغادر هذا الجهاز. بلا حساب وبلا أي تتبّع.' },

    'diag.title': { en: 'Self-check', ar: 'الفحص الذاتي' },
    'diag.intro': { en: 'Checks every part Midad depends on, on this PC. The report contains no document text.', ar: 'يفحص كل ما يعتمد عليه مداد على هذا الجهاز. التقرير لا يحتوي أي نص من مستنداتك.' },
    'diag.run': { en: 'Run again', ar: 'أعد الفحص' },
    'diag.copy': { en: 'Copy report', ar: 'نسخ التقرير' },
    'diag.server': { en: 'Midad local service', ar: 'خدمة مداد المحلية' },
    'diag.office': { en: 'Office application', ar: 'تطبيق Office' },
    'diag.noHost': { en: 'Opened outside Word, Excel or PowerPoint: chat works, document commands do not.', ar: 'مفتوح خارج Word وExcel وPowerPoint: المحادثة تعمل، وأوامر المستند لا تعمل.' },
    'diag.webview': { en: 'Web view', ar: 'محرّك العرض' },
    'diag.oldWebview': { en: 'an old engine: Midad runs, but update Office if you can', ar: 'محرّك قديم: مداد يعمل، لكن يُفضَّل تحديث Office' },
    'diag.apis': { en: 'Office features available to Midad', ar: 'ميزات Office المتاحة لمداد' },
    'diag.commands': { en: '{0} document command(s)', ar: 'عدد أوامر المستند: {0}' },
    'diag.read': { en: 'Reading the open document', ar: 'قراءة المستند المفتوح' },
    'diag.backend': { en: 'Model server: {0}', ar: 'خادم النماذج: {0}' },
    'diag.models': { en: 'running, {0} model(s)', ar: 'يعمل، عدد النماذج: {0}' },
    'diag.remote': { en: 'on another machine', ar: 'على جهاز آخر' },
    'diag.notRunning': { en: 'not running', ar: 'لا يعمل' },
    'diag.model': { en: 'Model', ar: 'النموذج' },
    'diag.modelTest': { en: 'Model answers: {0}', ar: 'استجابة النموذج: {0}' },
    'diag.answered': { en: 'answered in {0} s', ar: 'أجاب خلال {0} ث' },
    'diag.protocol': { en: 'Model can edit documents', ar: 'قدرة النموذج على تعديل المستندات' },
    'diag.protocolOk': { en: 'yes — it follows Midad\'s command format', ar: 'نعم — يتّبع صيغة أوامر مداد' },
    'diag.protocolBad': { en: 'unreliable — it answered without a valid command. Chat and rewriting still work; for direct edits pick a stronger model.', ar: 'غير موثوق — أجاب دون أمر صالح. المحادثة وإعادة الصياغة تعملان؛ وللتعديل المباشر اختر نموذجًا أقوى.' },

    'tool.readDoc': { en: 'Read the document', ar: 'قراءة المستند' },
    'tool.readSel': { en: 'Read the selected text', ar: 'قراءة النص المحدد' },
    'tool.fmtDoc': { en: 'Format the whole document', ar: 'تنسيق المستند كله' },
    'tool.fmtSel': { en: 'Format the selected text', ar: 'تنسيق النص المحدد' },
    'tool.fmtMatch': { en: 'Format every “{0}”', ar: 'تنسيق «{0}»' },
    'tool.replace': { en: 'Replace “{0}” with “{1}”', ar: 'استبدال «{0}» بـ «{1}»' },
    'tool.insAtSel': { en: 'Insert text at the selection', ar: 'إدراج نص مكان التحديد' },
    'tool.insAfterSel': { en: 'Insert text after the selection', ar: 'إدراج نص بعد التحديد' },
    'tool.insStart': { en: 'Insert text at the start of the document', ar: 'إدراج نص في بداية المستند' },
    'tool.insEnd': { en: 'Insert text at the end of the document', ar: 'إدراج نص في نهاية المستند' },
    'tool.table': { en: 'Insert a table', ar: 'إدراج جدول' },
    'tool.xlRead': { en: 'Read cells {0}', ar: 'قراءة الخلايا {0}' },
    'tool.xlUsed': { en: '(used range)', ar: '(المستخدمة)' },
    'tool.xlSelected': { en: '(selected)', ar: '(المحددة)' },
    'tool.xlWrite': { en: 'Write into cells from {0}', ar: 'كتابة في الخلايا بدءًا من {0}' },
    'tool.xlFormat': { en: 'Format cells {0}', ar: 'تنسيق الخلايا {0}' },
    'tool.xlTable': { en: 'Turn {0} into a table', ar: 'تحويل {0} إلى جدول' },
    'tool.xlChart': { en: 'Add a chart ({0})', ar: 'إضافة مخطط ({0})' },
    'tool.pptRead': { en: 'Read the presentation', ar: 'قراءة العرض' },
    'tool.pptReadSlide': { en: 'Read slide {0}', ar: 'قراءة الشريحة {0}' },
    'tool.pptFmtAll': { en: 'Format the text of all slides', ar: 'تنسيق نص كل الشرائح' },
    'tool.pptFmtSlide': { en: 'Format the text of slide {0}', ar: 'تنسيق نص الشريحة {0}' },
    'tool.pptAddSlide': { en: 'Add a slide', ar: 'إضافة شريحة' },
    'tool.pptAddSlideT': { en: 'Add a slide “{0}”', ar: 'إضافة شريحة «{0}»' },
    'tool.pptBox': { en: 'Add a text box', ar: 'إضافة مربع نص' },
    'tool.pptBoxSlide': { en: 'Add a text box to slide {0}', ar: 'إضافة مربع نص في الشريحة {0}' },

    'tool.cmRead': { en: 'Read the comments', ar: 'قراءة التعليقات' },
    'tool.cmReply': { en: 'Reply to comment {0}', ar: 'الرد على التعليق {0}' },
    'tool.cmAdd': { en: 'Comment on the selection', ar: 'إضافة تعليق على التحديد' },
    'tool.cmAddOn': { en: 'Comment on “{0}”', ar: 'إضافة تعليق على «{0}»' },
    'tool.xlTrace': { en: 'Trace cells {0}', ar: 'تتبّع مصدر الخلايا {0}' },
    'tool.xlErrors': { en: 'Look for cells with errors', ar: 'البحث عن خلايا فيها أخطاء' },
    'tool.xlPivot': { en: 'Create a PivotTable from {0}', ar: 'إنشاء جدول محوري من {0}' },
    'tool.pptCreate': { en: 'Build {0} slide(s) with the template', ar: 'إنشاء {0} شريحة بتخطيطات القالب' },
    'tool.pptShape': { en: 'Add a shape ({0})', ar: 'إضافة شكل ({0})' },
    'tool.pptTable': { en: 'Add a table to the last slide', ar: 'إضافة جدول في آخر شريحة' },
    'tool.pptTableSlide': { en: 'Add a table to slide {0}', ar: 'إضافة جدول في الشريحة {0}' },

    'lang.Arabic': { en: 'Arabic', ar: 'العربية' },
    'lang.English': { en: 'English', ar: 'الإنجليزية' },
    'lang.French': { en: 'French', ar: 'الفرنسية' },
    'lang.Spanish': { en: 'Spanish', ar: 'الإسبانية' },
    'lang.German': { en: 'German', ar: 'الألمانية' },
    'lang.Turkish': { en: 'Turkish', ar: 'التركية' },
    'lang.Urdu': { en: 'Urdu', ar: 'الأردية' },
    'lang.Persian': { en: 'Persian', ar: 'الفارسية' }
  };

  var lang = 'en';
  M.strings = STR;
  M.languages = ['en', 'ar'];
  M.lang = function () { return lang; };
  M.dir = function () { return RTL[lang] ? 'rtl' : 'ltr'; };
  // pref: 'auto' | 'en' | 'ar'; hint: the Office / browser locale, e.g. "ar-SA"
  M.initLang = function (pref, hint) {
    var want = pref && pref !== 'auto' ? pref : String(hint || 'en').slice(0, 2).toLowerCase();
    lang = M.languages.indexOf(want) >= 0 ? want : 'en';
    return lang;
  };
  M.t = function (key, a, b) {
    var e = STR[key], s = e ? (e[lang] !== undefined ? e[lang] : e.en) : key;
    if (a !== undefined) s = s.replace('{0}', String(a));
    if (b !== undefined) s = s.replace('{1}', String(b));
    return s;
  };
  // Like t(), but returns `fallback` for a key that does not exist (free-text values such as a language name).
  M.tOr = function (key, fallback) { return STR[key] ? M.t(key) : fallback; };
  // Fills every element marked data-i18n / data-i18n-title / data-i18n-ph and sets the page direction.
  M.applyLang = function (doc) {
    var html = doc.documentElement, i, list;
    html.setAttribute('lang', lang); html.setAttribute('dir', M.dir());
    list = doc.querySelectorAll('[data-i18n]');
    for (i = 0; i < list.length; i++) list[i].textContent = M.t(list[i].getAttribute('data-i18n'));
    list = doc.querySelectorAll('[data-i18n-title]');
    for (i = 0; i < list.length; i++) {
      var v = M.t(list[i].getAttribute('data-i18n-title'));
      list[i].setAttribute('title', v); list[i].setAttribute('aria-label', v);
    }
    list = doc.querySelectorAll('[data-i18n-ph]');
    for (i = 0; i < list.length; i++) list[i].setAttribute('placeholder', M.t(list[i].getAttribute('data-i18n-ph')));
  };
})(typeof window !== 'undefined' ? window : globalThis);
