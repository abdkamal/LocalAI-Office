MIDAD {{VERSION}}
Private AI inside Word, Excel and PowerPoint. Runs entirely on your PC.

INSTALL
  1. Extract this whole folder (right-click the zip > Extract All).
  2. Double-click Install.cmd.
     If Windows shows "Windows protected your PC", choose More info > Run anyway.
  3. When Windows asks about a certificate for "localhost", choose Yes.
     (Office only loads add-ins over HTTPS. The certificate is created on your PC and is
      valid for the name "localhost" only.)
  4. Restart Word, Excel or PowerPoint. On the Home tab, click "Midad".

YOU ALSO NEED A MODEL
  Midad runs AI models on your own PC through a free model server.
  The easiest one:   https://ollama.com/download
  Then, in a Command Prompt:   ollama pull gemma3:4b
  LM Studio, llama.cpp and Jan work too.

REMOVE
  Windows Settings > Apps > Midad > Uninstall   (or run Uninstall.cmd)

HELP, SOURCE CODE, PRIVACY
  {{REPO}}
  Your documents and conversations never leave your PC. No account. No telemetry.

Made by Phenix. Licences: LICENSE.txt and THIRD-PARTY-NOTICES.txt.
Microsoft is not responsible for maintaining, updating or supporting Midad.

------------------------------------------------------------------------

مداد {{VERSION}}
ذكاء اصطناعي خاص داخل Word وExcel وPowerPoint، يعمل كليًّا على جهازك.

التثبيت
  1. فكّ ضغط هذا المجلد كاملًا (زر يمين على الملف المضغوط > استخراج الكل).
  2. انقر مرتين على Install.cmd.
     إن ظهرت رسالة «قام Windows بحماية الكمبيوتر» فاختر: مزيد من المعلومات > تشغيل على أي حال.
  3. عندما يسألك Windows عن شهادة للاسم "localhost" اختر «نعم».
     (Office لا يحمّل الإضافات إلا عبر HTTPS. الشهادة تُنشأ على جهازك وتصلح
      للاسم "localhost" فقط.)
  4. أعد تشغيل Word أو Excel أو PowerPoint، ثم اضغط زر «مداد» في تبويب الصفحة الرئيسية.

تحتاج أيضًا إلى نموذج
  مداد يشغّل نماذج الذكاء الاصطناعي على جهازك عبر خادم نماذج مجاني.
  الأسهل:   https://ollama.com/download
  ثم في موجّه الأوامر:   ollama pull gemma3:4b
  يعمل كذلك مع LM Studio وllama.cpp وJan.

الإزالة
  إعدادات Windows > التطبيقات > Midad > إزالة التثبيت   (أو شغّل Uninstall.cmd)

المساعدة والشيفرة المصدرية والخصوصية
  {{REPO}}
  مستنداتك ومحادثاتك لا تغادر جهازك. بلا حساب وبلا أي تتبّع.
  من إنتاج فينكس (Phenix).
