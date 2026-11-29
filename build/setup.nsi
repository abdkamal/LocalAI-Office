; Midad Setup (NSIS 3). One file, three pages: Welcome -> Installing -> Done. No choices to make.
; Per-user, no administrator rights. Built by build/setup.js, which passes:
;   -DVERSION=1.0.0  -DSRC=<package folder>  -DOUTFILE=<Midad-Setup-x.y.z.exe>  -DICON=<midad.ico>
;
; Command line:  Midad-Setup.exe /S                silent
;                Midad-Setup.exe /S /MACHINETRUST  silent, certificate trusted machine-wide (elevated prompt only)
; This file is UTF-8 (it contains Arabic text); makensis is run with -INPUTCHARSET UTF8.

Unicode true
!include "MUI2.nsh"
!include "LogicLib.nsh"
!include "FileFunc.nsh"
!include "x64.nsh"

!define NAME "Midad"
Name "${NAME}"
OutFile "${OUTFILE}"
InstallDir "$LOCALAPPDATA\${NAME}"
RequestExecutionLevel user
SetCompressor /SOLID lzma
ShowInstDetails nevershow
ShowUninstDetails nevershow
BrandingText "${NAME} ${VERSION} - Phenix"
VIProductVersion "${VERSION}.0"
VIAddVersionKey "ProductName" "${NAME}"
VIAddVersionKey "CompanyName" "Phenix"
VIAddVersionKey "FileDescription" "${NAME} Setup"
VIAddVersionKey "FileVersion" "${VERSION}"
VIAddVersionKey "ProductVersion" "${VERSION}"
VIAddVersionKey "LegalCopyright" "(c) Phenix. MIT licence."

!define MUI_ICON "${ICON}"
!define MUI_UNICON "${ICON}"

; ---------------------------------------------------------------- pages
!define MUI_WELCOMEPAGE_TITLE "$(T_WELCOME_TITLE)"
!define MUI_WELCOMEPAGE_TEXT "$(T_WELCOME_TEXT)"
!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_TITLE "$(T_FINISH_TITLE)"
!define MUI_FINISHPAGE_TEXT "$(T_FINISH_TEXT)"
!define MUI_FINISHPAGE_RUN
!define MUI_FINISHPAGE_RUN_TEXT "$(T_FINISH_MODEL)"
!define MUI_FINISHPAGE_RUN_FUNCTION RunGetModel
!define MUI_PAGE_CUSTOMFUNCTION_SHOW FinishShow
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "English"
!insertmacro MUI_LANGUAGE "Arabic"

; ---------------------------------------------------------------- texts
LangString T_WELCOME_TITLE ${LANG_ENGLISH} "Install ${NAME} ${VERSION}"
LangString T_WELCOME_TITLE ${LANG_ARABIC} "تثبيت مداد ${VERSION}"
LangString T_WELCOME_TEXT ${LANG_ENGLISH} "Midad adds a private AI assistant to Word, Excel and PowerPoint. It runs entirely on this PC: your documents never leave it.$\r$\n$\r$\nDuring setup Windows will ask you to confirm a security certificate for $\"localhost$\". Choose Yes - Office needs it to show Midad.$\r$\n$\r$\nMidad does not start with Windows. It starts when you open Office and stops when you close it.$\r$\n$\r$\nMade by Phenix. Free and open source (MIT licence).$\r$\n$\r$\nClose Word, Excel and PowerPoint, then click Install."
LangString T_WELCOME_TEXT ${LANG_ARABIC} "يضيف مداد مساعد ذكاء اصطناعي خاصًّا إلى Word وExcel وPowerPoint، ويعمل كليًّا على هذا الجهاز: مستنداتك لا تغادره.$\r$\n$\r$\nأثناء التثبيت سيطلب Windows تأكيدك على شهادة أمان للاسم $\"localhost$\". اختر «نعم» - يحتاجها Office لعرض مداد.$\r$\n$\r$\nمداد لا يعمل مع بدء Windows؛ يبدأ عند فتح Office ويتوقف عند إغلاقه.$\r$\n$\r$\nمن إنتاج فينكس (Phenix). مجاني ومفتوح المصدر (رخصة MIT).$\r$\n$\r$\nأغلق Word وExcel وPowerPoint ثم اضغط «تثبيت»."
LangString T_ST_FILES ${LANG_ENGLISH} "Copying files..."
LangString T_ST_FILES ${LANG_ARABIC} "جارٍ نسخ الملفات..."
LangString T_ST_SETUP ${LANG_ENGLISH} "Adding Midad to Office... If Windows asks about a certificate, choose Yes."
LangString T_ST_SETUP ${LANG_ARABIC} "جارٍ إضافة مداد إلى Office... إن سألك Windows عن شهادة فاختر «نعم»."
LangString T_ERR_CERT ${LANG_ENGLISH} "The security certificate was not confirmed, so Office cannot show Midad.$\r$\n$\r$\nRun Setup again and choose Yes when Windows asks."
LangString T_ERR_CERT ${LANG_ARABIC} "لم يتم تأكيد شهادة الأمان، لذلك لا يستطيع Office عرض مداد.$\r$\n$\r$\nشغّل التثبيت مجددًا واختر «نعم» عندما يسألك Windows."
LangString T_ERR_FAIL ${LANG_ENGLISH} "Setup could not finish.$\r$\n$\r$\nDetails were saved in:$\r$\n$TEMP\midad-install.log"
LangString T_ERR_FAIL ${LANG_ARABIC} "تعذّر إكمال التثبيت.$\r$\n$\r$\nحُفظت التفاصيل في:$\r$\n$TEMP\midad-install.log"
LangString T_FINISH_TITLE ${LANG_ENGLISH} "${NAME} is ready"
LangString T_FINISH_TITLE ${LANG_ARABIC} "مداد جاهز"
LangString T_FINISH_TEXT ${LANG_ENGLISH} "Open Word, Excel or PowerPoint and click the Midad button on the Home tab.$\r$\n$\r$\nIf an Office application was open during setup, close it and open it again."
LangString T_FINISH_TEXT ${LANG_ARABIC} "افتح Word أو Excel أو PowerPoint واضغط زر «مداد» في تبويب الصفحة الرئيسية.$\r$\n$\r$\nإن كان أحد تطبيقات Office مفتوحًا أثناء التثبيت فأغلقه ثم افتحه من جديد."
LangString T_FINISH_MODEL ${LANG_ENGLISH} "Get an AI model now (one download of a few GB; needs the internet once)"
LangString T_FINISH_MODEL ${LANG_ARABIC} "جهّز نموذج الذكاء الاصطناعي الآن (تنزيل واحد بحجم بضعة غيغابايت؛ يحتاج الإنترنت مرة واحدة)"

; ---------------------------------------------------------------- helpers
Var PS

!macro FindPowerShell
  ; This installer is a 32-bit program; on 64-bit Windows run the 64-bit PowerShell.
  StrCpy $PS "$SYSDIR\WindowsPowerShell\v1.0\powershell.exe"
  ${If} ${RunningX64}
    StrCpy $PS "$WINDIR\Sysnative\WindowsPowerShell\v1.0\powershell.exe"
  ${EndIf}
!macroend

Function FinishShow
  ; Offer the model download only when no model was found on this PC.
  IfFileExists "$INSTDIR\data\needs-model" keep
    SendMessage $mui.FinishPage.Run ${BM_SETCHECK} ${BST_UNCHECKED} 0
    ShowWindow $mui.FinishPage.Run ${SW_HIDE}
  keep:
FunctionEnd

Function RunGetModel
  !insertmacro FindPowerShell
  StrCpy $0 "en"
  ${If} $LANGUAGE == ${LANG_ARABIC}
    StrCpy $0 "ar"
  ${EndIf}
  Exec '"$PS" -NoProfile -ExecutionPolicy Bypass -File "$INSTDIR\app\windows\Get-Model.ps1" -Language $0'
FunctionEnd

; ---------------------------------------------------------------- install
Section "Install"
  !insertmacro FindPowerShell
  SetDetailsPrint textonly
  DetailPrint "$(T_ST_FILES)"

  ; Stop a copy that is running, so its files can be replaced. Settings in data\ are kept.
  ${If} ${FileExists} "$INSTDIR\app\Midad.exe"
    nsExec::Exec '"$INSTDIR\app\Midad.exe" stop'
    Pop $R0
  ${EndIf}
  RMDir /r "$INSTDIR\app"

  SetOutPath "$INSTDIR"
  File "${SRC}\LICENSE.txt"
  File "${SRC}\THIRD-PARTY-NOTICES.txt"
  File "${SRC}\README.txt"
  SetOutPath "$INSTDIR\app"
  File /r "${SRC}\app\*.*"
  WriteUninstaller "$INSTDIR\Uninstall.exe"

  DetailPrint "$(T_ST_SETUP)"
  StrCpy $0 "en"
  ${If} $LANGUAGE == ${LANG_ARABIC}
    StrCpy $0 "ar"
  ${EndIf}
  StrCpy $3 ""
  ${GetParameters} $1
  ClearErrors
  ${GetOptions} $1 "/MACHINETRUST" $2
  ${IfNot} ${Errors}
    StrCpy $3 "-MachineTrust"
  ${EndIf}

  ; Until the certificate is trusted, Windows shows its certificate question. Step aside so that it is not
  ; hidden behind this window. (Install.ps1 leaves the "trusted" marker once the answer was Yes.)
  StrCpy $4 "0"
  ${IfNot} ${FileExists} "$INSTDIR\data\cert\trusted"
  ${AndIfNot} ${Silent}
    StrCpy $4 "1"
    HideWindow
  ${EndIf}
  nsExec::ExecToStack '"$PS" -NoProfile -InputFormat None -ExecutionPolicy Bypass -File "$INSTDIR\app\windows\Install.ps1" -Silent -InstallDir "$INSTDIR" -Language $0 $3'
  Pop $R0
  Pop $R1
  ${If} $4 == "1"
    ShowWindow $HWNDPARENT ${SW_SHOW}
    BringToFront
  ${EndIf}
  ${If} $R0 == "10"
    MessageBox MB_OK|MB_ICONEXCLAMATION "$(T_ERR_CERT)" /SD IDOK
    SetErrorLevel 10
    Quit            ; close Setup instead of leaving a dead "Installing" page behind the message
  ${ElseIf} $R0 != "0"
    MessageBox MB_OK|MB_ICONSTOP "$(T_ERR_FAIL)" /SD IDOK
    SetErrorLevel 1
    Quit
  ${EndIf}

  ; Windows Settings > Apps: remove Midad with this uninstaller.
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\${NAME}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegStr HKCU "Software\Microsoft\Windows\CurrentVersion\Uninstall\${NAME}" "QuietUninstallString" '"$INSTDIR\Uninstall.exe" /S'
SectionEnd

; ---------------------------------------------------------------- uninstall
Section "Uninstall"
  !insertmacro FindPowerShell
  SetDetailsPrint textonly
  nsExec::ExecToStack '"$PS" -NoProfile -InputFormat None -ExecutionPolicy Bypass -File "$INSTDIR\app\windows\Uninstall.ps1" -Silent -NoDelete'
  Pop $R0
  Pop $R1
  RMDir /r "$INSTDIR\app"
  RMDir /r "$INSTDIR\data"
  Delete "$INSTDIR\LICENSE.txt"
  Delete "$INSTDIR\THIRD-PARTY-NOTICES.txt"
  Delete "$INSTDIR\README.txt"
  Delete "$INSTDIR\Uninstall.exe"
  RMDir "$INSTDIR"
SectionEnd
