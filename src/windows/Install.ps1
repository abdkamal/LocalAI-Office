# Midad installer. No administrator rights needed: everything goes under the current user.
#   Double-click Install.cmd, or:  powershell -ExecutionPolicy Bypass -File Install.ps1 [options]
#
#   -Silent          no questions, no "press Enter" at the end (Windows still shows its own certificate prompt)
#   -MachineTrust    trust the certificate for all users of this PC instead (needs an elevated prompt; no Windows prompt)
#   -Port <n>        HTTPS port on localhost (default 3443, or the next free one)
#   -InstallDir <p>  where to install (default %LOCALAPPDATA%\Midad)
#   -NoOfficeStart   do not start Midad's service when Office opens (start it from the Start menu instead)
#   -Language en|ar  language of this installer's messages
#
# Safe to run again: it upgrades in place, keeps your settings, and repairs whatever is missing.
# Everything shown here is also written to install.log in the data folder.
# Must run on Windows PowerShell 5.1. Keep this file UTF-8 WITH BOM (it contains Arabic text).
param(
    [switch]$Silent,
    [switch]$MachineTrust,
    [int]$Port = 0,
    [string]$InstallDir = '',
    [switch]$NoOfficeStart,
    [string]$Language = ''
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
. (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'Midad.Common.ps1')

$lang = Get-MidadLanguage $Language
$T = @{
    en = @{
        title      = '{0} {1} - setup'
        s1         = '1/7 Checking this PC...'
        s2         = '2/7 Copying files to {0}'
        s3         = '3/7 Settings'
        s4         = '4/7 Security certificate for https://localhost'
        s5         = '5/7 Adding Midad to Word, Excel and PowerPoint'
        s6         = '6/7 Setting Midad to start with Office (never with Windows)'
        s7         = '7/7 Testing'
        needWin10  = 'Midad needs Windows 10 or later.'
        noRuntime  = 'The package is incomplete: {0} is missing. Download the full release package and extract ALL of it.'
        office     = '   Office: {0} {1} {2}'
        noOffice   = '   [!] Microsoft Office 2016 or later was not found. Midad will be ready once Office is installed.'
        oldOffice  = '   [!] This Office uses the old Internet Explorer web engine. Midad is written to work with it, but it is the least tested combination; if the pane stays blank, update Office.'
        webview    = '   WebView2 runtime: {0}'
        noWebview  = '   [!] Microsoft Edge WebView2 Runtime was not found. Recent Office needs it to show add-ins: install it from https://go.microsoft.com/fwlink/p/?LinkId=2124703'
        legacy     = '   Replacing an earlier version found on port {0}.'
        portBusy   = '   Port {0} is used by another program; using {1} instead.'
        noPort     = 'No free port was found near {0}. Close the program using it or pass -Port.'
        certWhy    = '   Office only loads add-ins over HTTPS, so Midad needs a certificate for "localhost".'
        certWhat   = '   It is created on this PC, is valid for the name "localhost" only, and cannot be used to vouch for any website.'
        certPrompt = '   >>> Windows will now ask you to confirm. Choose "Yes".'
        certNo     = 'The certificate was not trusted (was the answer "No"?). Run the installer again and choose "Yes".'
        certAdmin  = '-MachineTrust needs an elevated ("Run as administrator") PowerShell.'
        okServer   = '   [OK] Service is running and its certificate is trusted: {0}'
        okFiles    = '   [OK] Task pane and Office library are served'
        okModel    = '   [OK] {0}: running, {1} model(s)'
        noModel    = '   [--] {0}: not running'
        noBackend  = '   [!] No AI model yet. Run "Midad - Get an AI model" from the Start menu (or install Ollama yourself and run: ollama pull gemma3:4b).'
        taskSkip   = '   (Task Scheduler is not available here; the service will be started directly.)'
        noAnswer   = 'The service does not answer on {0} ({1}). See {2}'
        doneTitle  = 'Midad is installed.'
        done1      = '  1. Close Word, Excel and PowerPoint completely, then open one of them.'
        done2      = '  2. On the Home tab, click the "Midad" button.'
        done3      = '     If it is not there: Insert > Add-ins > My Add-ins > Developer Add-ins.'
        officeOpen = '  Note: {0} is open now and must be restarted to show the button.'
        failed     = 'Setup failed: {0}'
        logAt      = 'Details: {0}'
        pressEnter = 'Press Enter to close'
        notice     = 'Midad is free software (MIT licence). It includes the Office JavaScript library and the Node.js runtime under their own licences: see THIRD-PARTY-NOTICES.txt. Microsoft is not responsible for maintaining, updating or supporting Midad.'
    }
    ar = @{
        title      = '{0} {1} - التثبيت'
        s1         = '1/7 فحص هذا الجهاز...'
        s2         = '2/7 نسخ الملفات إلى {0}'
        s3         = '3/7 الإعدادات'
        s4         = '4/7 شهادة الأمان للعنوان https://localhost'
        s5         = '5/7 إضافة مداد إلى Word وExcel وPowerPoint'
        s6         = '6/7 ضبط مداد ليعمل مع Office فقط (لا مع بدء Windows)'
        s7         = '7/7 الاختبار'
        needWin10  = 'يتطلب مداد Windows 10 أو أحدث.'
        noRuntime  = 'الحزمة ناقصة: الملف {0} غير موجود. نزّل حزمة الإصدار الكاملة وفكّ ضغطها كلها.'
        office     = '   Office: {0} {1} {2}'
        noOffice   = '   [!] لم يُعثر على Microsoft Office 2016 أو أحدث. سيكون مداد جاهزًا فور تثبيت Office.'
        oldOffice  = '   [!] هذا الإصدار من Office يستخدم محرّك Internet Explorer القديم. مداد مكتوب ليعمل معه، لكنه أقل البيئات اختبارًا؛ إن بقيت اللوحة فارغة فحدّث Office.'
        webview    = '   WebView2: {0}'
        noWebview  = '   [!] لم يُعثر على Microsoft Edge WebView2 Runtime. إصدارات Office الحديثة تحتاجه لعرض الإضافات: ثبّته من https://go.microsoft.com/fwlink/p/?LinkId=2124703'
        legacy     = '   استبدال إصدار سابق وُجد على المنفذ {0}.'
        portBusy   = '   المنفذ {0} يستخدمه برنامج آخر؛ سيُستخدم {1} بدلًا منه.'
        noPort     = 'لا يوجد منفذ متاح قرب {0}. أغلق البرنامج الذي يستخدمه أو استعمل -Port.'
        certWhy    = '   Office لا يحمّل الإضافات إلا عبر HTTPS، لذلك يحتاج مداد شهادة للاسم "localhost".'
        certWhat   = '   تُنشأ على هذا الجهاز، وتصلح للاسم "localhost" فقط، ولا يمكن استخدامها لتوثيق أي موقع.'
        certPrompt = '   >>> سيطلب Windows الآن تأكيدك. اختر «نعم» (Yes).'
        certNo     = 'لم تُوثَّق الشهادة (هل كان الجواب «لا»؟). أعد تشغيل التثبيت واختر «نعم».'
        certAdmin  = 'الخيار -MachineTrust يتطلب PowerShell بصلاحيات المسؤول.'
        okServer   = '   [OK] الخدمة تعمل وشهادتها موثوقة: {0}'
        okFiles    = '   [OK] اللوحة ومكتبة Office متاحتان'
        okModel    = '   [OK] {0}: يعمل، عدد النماذج {1}'
        noModel    = '   [--] {0}: لا يعمل'
        noBackend  = '   [!] لا يوجد نموذج بعد. شغّل «Midad - Get an AI model» من قائمة ابدأ (أو ثبّت Ollama بنفسك ثم نفّذ: ollama pull gemma3:4b).'
        taskSkip   = '   (مجدول المهام غير متاح هنا؛ ستُشغَّل الخدمة مباشرة.)'
        noAnswer   = 'الخدمة لا تستجيب على {0} ({1}). راجع {2}'
        doneTitle  = 'تم تثبيت مداد.'
        done1      = '  1. أغلق Word وExcel وPowerPoint تمامًا، ثم افتح أحدها.'
        done2      = '  2. في تبويب الصفحة الرئيسية (Home) اضغط زر «مداد».'
        done3      = '     إن لم يظهر: إدراج > الوظائف الإضافية > وظائفي الإضافية > إضافات المطوّر.'
        officeOpen = '  ملاحظة: {0} مفتوح الآن ويجب إعادة تشغيله ليظهر الزر.'
        failed     = 'فشل التثبيت: {0}'
        logAt      = 'التفاصيل: {0}'
        pressEnter = 'اضغط Enter للإغلاق'
        notice     = 'مداد برنامج حر (رخصة MIT). يتضمن مكتبة Office JavaScript وبيئة Node.js برخصتيهما: راجع THIRD-PARTY-NOTICES.txt. شركة Microsoft غير مسؤولة عن صيانة مداد أو تحديثه أو دعمه.'
    }
}
function Say([string]$Key, [object[]]$A, [string]$Color) {
    $s = $T[$lang][$Key]
    if ($A) { $s = $s -f $A }
    if ($Color) { Write-Host $s -ForegroundColor $Color } else { Write-Host $s }
}
function Msg([string]$Key, [object[]]$A) { $s = $T[$lang][$Key]; if ($A) { $s = $s -f $A }; return $s }

function Get-OfficeInfo {
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration') {
        $c = Get-ItemProperty -Path $k -ErrorAction SilentlyContinue
        if ($c -and $c.VersionToReport) { return @{ Kind = 'Click-to-Run'; Version = [string]$c.VersionToReport; Platform = [string]$c.Platform; Old = $false } }
    }
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Office\16.0\Common\InstallRoot', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Common\InstallRoot') {
        $c = Get-ItemProperty -Path $k -ErrorAction SilentlyContinue
        # Windows Installer (volume licence) editions of Office 2016/2019 show add-ins with the IE 11 engine.
        if ($c -and $c.Path) { return @{ Kind = 'MSI'; Version = '16.0'; Platform = ''; Old = $true } }
    }
    return $null
}
function Get-WebView2Version {
    $id = '{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}'
    foreach ($k in "HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\$id", "HKLM:\SOFTWARE\Microsoft\EdgeUpdate\Clients\$id", "HKCU:\Software\Microsoft\EdgeUpdate\Clients\$id") {
        $c = Get-ItemProperty -Path $k -ErrorAction SilentlyContinue
        if ($c -and $c.pv -and $c.pv -ne '0.0.0.0') { return [string]$c.pv }
    }
    return ''
}
function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
# A free port at or after $Wanted. An earlier version of this add-in (it ran <folder>\node\node.exe next to its
# install.ps1) is stopped and its port reused; any other program is left alone.
function Select-Port([int]$Wanted) {
    for ($p = $Wanted; $p -lt $Wanted + 20; $p++) {
        $owner = Get-PortOwner $p
        if (-not $owner) { return $p }
        if ($owner -isnot [string] -and $owner.ProcessName -eq 'node' -and $owner.Path) {
            $oldRoot = Split-Path -Parent (Split-Path -Parent $owner.Path)
            if ((Test-Path -LiteralPath (Join-Path $oldRoot 'install.ps1')) -and (Test-Path -LiteralPath (Join-Path $oldRoot 'manifests'))) {
                Say legacy @($p)
                Stop-Process -Id $owner.Id -Force -ErrorAction SilentlyContinue
                Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('Startup')) 'LocalAI-Office.lnk') -Force -ErrorAction SilentlyContinue
                Start-Sleep -Milliseconds 700
                return $p
            }
        }
    }
    throw (Msg noPort @($Wanted))
}
function New-Shortcut([string]$Path, [string]$Target, [string]$Arguments, [string]$Icon, [int]$Style = 1) {
    $sh = New-Object -ComObject WScript.Shell
    $lnk = $sh.CreateShortcut($Path)
    $lnk.TargetPath = $Target
    if ($Arguments) { $lnk.Arguments = $Arguments }
    $lnk.WorkingDirectory = Split-Path -Parent $Target
    if ($Icon -and (Test-Path -LiteralPath $Icon)) { $lnk.IconLocation = $Icon }
    $lnk.WindowStyle = $Style
    $lnk.Save()
}

$paths = Get-MidadPaths $InstallDir
$ok = $false
$exitCode = 1                # 1 = failed, 10 = the user answered "No" to the Windows certificate question
$log = Join-Path $env:TEMP 'midad-install.log'
try { Start-Transcript -Path $log -Force | Out-Null } catch {}

try {
    Write-Host ''
    Say title @($script:Name, $script:Product.version) 'Cyan'
    Write-Host ''

    # ---------------------------------------------------------------- 1. this PC
    Say s1
    if ([Environment]::OSVersion.Version.Major -lt 10) { throw (Msg needWin10) }
    foreach ($f in 'Midad.exe', 'Midad.Starter.dll', 'runtime\node.exe', 'lib\office\office.js', 'server.js', 'pane\taskpane.html', 'manifest.template.xml') {
        if (-not (Test-Path -LiteralPath (Join-Path $script:AppDir $f))) { throw (Msg noRuntime @($f)) }
    }
    if ($MachineTrust -and -not (Test-Admin)) { throw (Msg certAdmin) }
    $office = Get-OfficeInfo
    if ($office) {
        Say office @($office.Kind, $office.Version, $office.Platform)
        if ($office.Old) { Say oldOffice $null 'Yellow' }
    } else { Say noOffice $null 'Yellow' }
    $wv = Get-WebView2Version
    if ($wv) { Say webview @($wv) } elseif (-not $office -or -not $office.Old) { Say noWebview $null 'Yellow' }

    # ---------------------------------------------------------------- 2. files
    Say s2 @($paths.Root)
    New-Item -ItemType Directory -Force -Path $paths.Root, $paths.Data, $paths.CertDir, $paths.Manifests, $paths.Logs | Out-Null
    Stop-MidadServer $paths
    if ($script:AppDir -ine $paths.App) {
        # robocopy mirrors the folder and retries files that are briefly locked; codes below 8 mean success.
        & robocopy.exe $script:AppDir $paths.App /MIR /R:3 /W:1 /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "robocopy failed with code $LASTEXITCODE" }
        $global:LASTEXITCODE = 0
        foreach ($doc in 'LICENSE.txt', 'THIRD-PARTY-NOTICES.txt', 'README.txt') {
            $src = Join-Path (Split-Path -Parent $script:AppDir) $doc
            if (Test-Path -LiteralPath $src) { Copy-Item -LiteralPath $src -Destination $paths.Root -Force }
        }
    }
    # Files extracted from a downloaded zip carry a "blocked" mark that stops scripts from running.
    Get-ChildItem -LiteralPath $paths.App -Recurse -File | Unblock-File -ErrorAction SilentlyContinue

    # ---------------------------------------------------------------- 3. settings
    Say s3
    $cfg = Read-JsonFile $paths.Config
    $wanted = if ($Port -gt 0) { $Port } elseif ($cfg -and $cfg.port) { [int]$cfg.port } else { [int]$script:Product.defaultPort }
    $usePort = Select-Port $wanted
    if ($usePort -ne $wanted) { Say portBusy @($wanted, $usePort) 'Yellow' }
    if (-not $cfg) {
        $cfg = [pscustomobject][ordered]@{
            port           = $usePort
            pfxPassword    = New-RandomSecret
            defaultBackend = 'ollama'
            officeJs       = 'local'
            backends       = [ordered]@{
                ollama   = [ordered]@{ label = 'Ollama';    url = 'http://127.0.0.1:11434' }
                lmstudio = [ordered]@{ label = 'LM Studio'; url = 'http://127.0.0.1:1234' }
                llamacpp = [ordered]@{ label = 'llama.cpp'; url = 'http://127.0.0.1:8080' }
                jan      = [ordered]@{ label = 'Jan';       url = 'http://127.0.0.1:1337' }
            }
        }
    } else {
        $cfg | Add-Member -NotePropertyName port -NotePropertyValue $usePort -Force
        if (-not $cfg.PSObject.Properties['pfxPassword'] -or -not $cfg.pfxPassword -or $cfg.pfxPassword -like 'CHANGE-ME*') {
            $cfg | Add-Member -NotePropertyName pfxPassword -NotePropertyValue (New-RandomSecret) -Force
            Remove-Item -LiteralPath $paths.Pfx, $paths.Cer -Force -ErrorAction SilentlyContinue      # made with the old password
        }
    }
    Write-TextFile $paths.Config ($cfg | ConvertTo-Json -Depth 6)
    $base = "https://localhost:$usePort"

    # ---------------------------------------------------------------- 4. certificate
    Say s4
    $keep = $false
    if ((Test-Path -LiteralPath $paths.Pfx) -and (Test-Path -LiteralPath $paths.Cer)) {
        try {
            $existing = New-Object Security.Cryptography.X509Certificates.X509Certificate2($paths.Pfx, [string]$cfg.pfxPassword)
            $keep = $existing.HasPrivateKey -and ($existing.NotAfter -gt (Get-Date).AddDays(60))
            $existing.Dispose()
        } catch { $keep = $false }
    }
    if (-not $keep) {
        Remove-Item -LiteralPath $paths.Pfx, $paths.Cer -Force -ErrorAction SilentlyContinue
        # End-entity certificate (not a certificate authority), server authentication only, name "localhost" only.
        $c = New-SelfSignedCertificate -Subject 'CN=localhost, O=Midad (this PC only)' -DnsName 'localhost' `
            -CertStoreLocation Cert:\CurrentUser\My -NotAfter (Get-Date).AddYears(5) `
            -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 -KeyExportPolicy Exportable `
            -FriendlyName 'Midad localhost' -KeyUsage DigitalSignature, KeyEncipherment `
            -TextExtension @('2.5.29.19={critical}{text}ca=false', '2.5.29.37={text}1.3.6.1.5.5.7.3.1')
        try {
            $sec = ConvertTo-SecureString ([string]$cfg.pfxPassword) -AsPlainText -Force
            Export-PfxCertificate -Cert $c -FilePath $paths.Pfx -Password $sec | Out-Null
            Export-Certificate -Cert $c -FilePath $paths.Cer | Out-Null
        } finally {
            # The private key lives only in the password-protected file of this installation.
            Remove-Item -LiteralPath ("Cert:\CurrentUser\My\" + $c.Thumbprint) -Force -ErrorAction SilentlyContinue
        }
    }
    # The data folder is under %LOCALAPPDATA%, which Windows already restricts to this user, SYSTEM and administrators.
    $thumb = (New-Object Security.Cryptography.X509Certificates.X509Certificate2($paths.Cer)).Thumbprint
    $location = if ($MachineTrust) { 'LocalMachine' } else { 'CurrentUser' }
    $trusted = (Test-Path -LiteralPath "Cert:\CurrentUser\Root\$thumb") -or (Test-Path -LiteralPath "Cert:\LocalMachine\Root\$thumb")
    if (-not $trusted) {
        Say certWhy
        Say certWhat
        if (-not $MachineTrust) { Say certPrompt $null 'Yellow' }
        # Added through Windows' certificate store directly, not with the Import-Certificate command: that
        # command refuses to let Windows show its confirmation question when PowerShell runs without a
        # console, which is how Setup runs it ("UI is not allowed in this operation").
        $addError = ''
        try {
            $rootStore = New-Object Security.Cryptography.X509Certificates.X509Store('Root', $location)
            $rootStore.Open([Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)
            try { $rootStore.Add((New-Object Security.Cryptography.X509Certificates.X509Certificate2($paths.Cer))) }
            finally { $rootStore.Close() }
        } catch { $addError = $_.Exception.Message }
        $trusted = (Test-Path -LiteralPath "Cert:\CurrentUser\Root\$thumb") -or (Test-Path -LiteralPath "Cert:\LocalMachine\Root\$thumb")
        if (-not $trusted) {
            # Last resort: Windows' own certificate tool, which shows the same question.
            try {
                if ($MachineTrust) { & certutil.exe -addstore Root $paths.Cer 2>&1 | Out-Null }
                else { & certutil.exe -user -addstore Root $paths.Cer 2>&1 | Out-Null }
            } catch {}
            $global:LASTEXITCODE = 0
            $trusted = (Test-Path -LiteralPath "Cert:\CurrentUser\Root\$thumb") -or (Test-Path -LiteralPath "Cert:\LocalMachine\Root\$thumb")
        }
        if (-not $trusted) {
            if ($addError) { Write-Host ('   ' + $addError) }
            $exitCode = 10
            throw (Msg certNo)
        }
    }
    Set-Content -LiteralPath (Join-Path $paths.CertDir 'trusted') -Value $thumb -Encoding ASCII

    # ---------------------------------------------------------------- 5. Office
    Say s5
    $template = Get-Content -LiteralPath (Join-Path $paths.App 'manifest.template.xml') -Raw -Encoding UTF8
    $ver4 = (([string]$script:Product.version) -replace '[^0-9.].*$', '').TrimEnd('.')
    while (($ver4 -split '\.').Count -lt 4) { $ver4 += '.0' }
    New-Item -Path $script:OfficeKey -Force | Out-Null
    foreach ($h in $script:Hosts) {
        $id = [string]$script:Product.addinIds.($h.Key)
        $xml = $template.Replace('{{ID}}', $id).Replace('{{HOST}}', $h.Host).Replace('{{VERSION}}', $ver4).Replace('{{BASE}}', $base).Replace('{{REPO}}', [string]$script:Product.repo)
        $file = Join-Path $paths.Manifests ("midad-{0}.xml" -f $h.Key)
        Write-TextFile $file $xml
        [void][xml]$xml                                    # fail here, not inside Office, if the manifest is not well-formed
        New-ItemProperty -Path $script:OfficeKey -Name $id -Value $file -PropertyType String -Force | Out-Null
    }
    # Only the legacy EdgeHTML web view needs this, and only an administrator can grant it: harmless when it fails.
    try { & CheckNetIsolation.exe LoopbackExempt -a -n="microsoft.win32webviewhost_cw5n1h2txyewy" 2>&1 | Out-Null } catch {}
    $global:LASTEXITCODE = 0

    # ---------------------------------------------------------------- 6. service
    # Nothing is added to Windows start-up. The service starts when Word, Excel or PowerPoint opens
    # (through the small Office add-in registered below) or on demand from the Start menu, and Midad.exe
    # stops it again a few minutes after the last Office window was closed.
    Say s6
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $icon = Join-Path $paths.App 'pane\assets\midad.ico'
    # Leftovers of versions that did start at sign-in:
    Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('Startup')) ($script:Name + '.lnk')) -Force -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name $script:Name -ErrorAction SilentlyContinue

    # A task without any trigger: it only runs when the Office add-in or the Start menu entry asks for it.
    try {
        $action = New-ScheduledTaskAction -Execute $paths.Exe -Argument 'start'
        $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew
        Register-ScheduledTask -TaskName $paths.TaskName -Action $action -Settings $settings -Description 'Starts Midad''s local service on demand. It has no trigger: it never runs at start-up or sign-in.' -Force | Out-Null
    } catch { Say taskSkip $null 'DarkGray' }

    if ($NoOfficeStart) {
        foreach ($k in (Get-StarterClassKeys) + $script:OfficeAddinKeys + 'HKCU:\Software\Classes\Midad.Starter') { Remove-Item -Path $k -Recurse -Force -ErrorAction SilentlyContinue }
    } else {
        $clsid = [string]$script:Product.starterClsid
        New-Item -Path 'HKCU:\Software\Classes\Midad.Starter\CLSID' -Force | Out-Null
        Set-ItemProperty -Path 'HKCU:\Software\Classes\Midad.Starter' -Name '(default)' -Value 'Midad starter'
        Set-ItemProperty -Path 'HKCU:\Software\Classes\Midad.Starter\CLSID' -Name '(default)' -Value $clsid
        # Written the way .NET's own registration tool writes it: not percent-encoded, so a user folder
        # with spaces or non-Latin letters stays readable to the runtime.
        $codeBase = 'file:///' + ($paths.StarterDll -replace '\\', '/')
        foreach ($k in Get-StarterClassKeys) {
            New-Item -Path "$k\InprocServer32" -Force | Out-Null
            New-Item -Path "$k\ProgId" -Force | Out-Null
            New-Item -Path "$k\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}" -Force | Out-Null
            Set-ItemProperty -Path $k -Name '(default)' -Value 'Midad.Starter'
            Set-ItemProperty -Path "$k\ProgId" -Name '(default)' -Value 'Midad.Starter'
            Set-ItemProperty -Path "$k\InprocServer32" -Name '(default)' -Value 'mscoree.dll'
            $values = @{ ThreadingModel = 'Both'; Class = 'Midad.Starter'; RuntimeVersion = 'v4.0.30319'; CodeBase = $codeBase
                         Assembly = 'Midad.Starter, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null' }
            foreach ($n in $values.Keys) { New-ItemProperty -Path "$k\InprocServer32" -Name $n -Value $values[$n] -PropertyType String -Force | Out-Null }
        }
        foreach ($k in $script:OfficeAddinKeys) {
            New-Item -Path $k -Force | Out-Null
            New-ItemProperty -Path $k -Name FriendlyName -Value 'Midad starter' -PropertyType String -Force | Out-Null
            New-ItemProperty -Path $k -Name Description -Value 'Starts Midad''s local service when this application opens.' -PropertyType String -Force | Out-Null
            New-ItemProperty -Path $k -Name LoadBehavior -Value 3 -PropertyType DWord -Force | Out-Null
        }
    }

    try {
        New-Item -ItemType Directory -Force -Path $paths.MenuDir | Out-Null
        Get-ChildItem -LiteralPath $paths.MenuDir -File -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
        $run = '-NoProfile -ExecutionPolicy Bypass -File "{0}"'
        New-Shortcut (Join-Path $paths.MenuDir 'Midad.lnk') $paths.Exe 'open' $icon
        New-Shortcut (Join-Path $paths.MenuDir 'Midad - Get an AI model.lnk') $ps ($run -f (Join-Path $paths.App 'windows\Get-Model.ps1')) $icon
        $unExe = Join-Path $paths.Root 'Uninstall.exe'
        if (Test-Path -LiteralPath $unExe) { New-Shortcut (Join-Path $paths.MenuDir 'Uninstall Midad.lnk') $unExe '' $icon }
        else { New-Shortcut (Join-Path $paths.MenuDir 'Uninstall Midad.lnk') $ps ($run -f (Join-Path $paths.App 'windows\Uninstall.ps1')) $icon }
    } catch {}
    # Start it now so the first click on the Midad button works (it stops by itself when not used).
    [void](Start-MidadService $paths)

    # "Apps & features" entry, so Midad can be removed like any other program.
    New-Item -Path $script:UninstallKey -Force | Out-Null
    $size = [int]((Get-ChildItem -LiteralPath $paths.App -Recurse -File | Measure-Object -Property Length -Sum).Sum / 1KB)
    $entry = @{
        DisplayName = $script:Name; DisplayVersion = [string]$script:Product.version; Publisher = [string]$script:Product.publisher
        InstallLocation = $paths.Root; DisplayIcon = $icon; URLInfoAbout = [string]$script:Product.repo
        UninstallString = ('"{0}" -NoProfile -ExecutionPolicy Bypass -File "{1}"' -f $ps, (Join-Path $paths.App 'windows\Uninstall.ps1'))
        QuietUninstallString = ('"{0}" -NoProfile -ExecutionPolicy Bypass -File "{1}" -Silent' -f $ps, (Join-Path $paths.App 'windows\Uninstall.ps1'))
    }
    foreach ($k in $entry.Keys) { New-ItemProperty -Path $script:UninstallKey -Name $k -Value $entry[$k] -PropertyType String -Force | Out-Null }
    foreach ($k in 'NoModify', 'NoRepair') { New-ItemProperty -Path $script:UninstallKey -Name $k -Value 1 -PropertyType DWord -Force | Out-Null }
    New-ItemProperty -Path $script:UninstallKey -Name EstimatedSize -Value $size -PropertyType DWord -Force | Out-Null

    # ---------------------------------------------------------------- 7. test
    # These requests go through Windows' own certificate checks, so success proves the certificate is trusted.
    Say s7
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $up = $false; $lastErr = ''
    for ($i = 0; $i -lt 40 -and -not $up; $i++) {
        try { $up = ((Invoke-WebRequest "$base/api/health" -UseBasicParsing -TimeoutSec 3).StatusCode -eq 200) }
        catch { $lastErr = $_.Exception.Message; Start-Sleep -Milliseconds 500 }
    }
    if (-not $up) { throw (Msg noAnswer @($base, $lastErr, (Join-Path $paths.Logs 'server.log'))) }
    Say okServer @($base) 'Green'
    foreach ($p in '/taskpane.html', '/lib/office/office.js', '/assets/icon-32.png') {
        if ((Invoke-WebRequest "$base$p" -UseBasicParsing -TimeoutSec 10).StatusCode -ne 200) { throw "GET $p failed" }
    }
    Say okFiles $null 'Green'
    $anyModel = $false
    try {
        $st = (Invoke-WebRequest "$base/api/status" -UseBasicParsing -TimeoutSec 20).Content | ConvertFrom-Json
        foreach ($b in $st.status) {
            if ($b.ok) { Say okModel @($b.label, @($b.models).Count) 'Green'; if (@($b.models).Count) { $anyModel = $true } }
            else { Say noModel @($b.label) }
        }
    } catch {}
    # Setup reads this marker to offer "Get an AI model now" on its last page.
    $marker = Join-Path $paths.Data 'needs-model'
    if ($anyModel) { Remove-Item -LiteralPath $marker -Force -ErrorAction SilentlyContinue }
    else { Say noBackend $null 'Yellow'; Set-Content -LiteralPath $marker -Value '1' -Encoding ASCII }

    $ok = $true
    Write-Host ''
    Say doneTitle $null 'Green'
    Say done1; Say done2; Say done3
    $open = @($script:Hosts | Where-Object { Get-Process -Name $_.Exe -ErrorAction SilentlyContinue } | ForEach-Object { $_.Exe })
    if ($open.Count) { Say officeOpen @($open -join ', ') 'Yellow' }
    Write-Host ''
    Say notice $null 'DarkGray'
} catch {
    Write-Host ''
    Say failed @($_.Exception.Message) 'Red'
    Write-Host ('  line ' + $_.InvocationInfo.ScriptLineNumber + ': ' + $_.InvocationInfo.Line.Trim())
} finally {
    try { Stop-Transcript | Out-Null } catch {}
    try { Copy-Item -LiteralPath $log -Destination (Join-Path $paths.Logs 'install.log') -Force -ErrorAction SilentlyContinue } catch {}
    if (-not $ok) { Say logAt @($log) }
    if (-not $Silent) { Write-Host ''; Read-Host (Msg pressEnter) | Out-Null }
}
if (-not $ok) { exit $exitCode }
exit 0
