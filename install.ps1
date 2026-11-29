# تثبيت إضافة المساعد المحلي (بدون صلاحيات مدير)
# التشغيل: انقر مرتين على install.bat   (أو: powershell -ExecutionPolicy Bypass -File install.ps1)
# آمن عند التكرار: يكمل ما نقص فقط. كل ما يظهر هنا يُحفظ في install.log
param([switch]$NoPause)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$log = Join-Path $root 'install.log'
$ok = $false
try { Start-Transcript -Path $log -Force | Out-Null } catch {}

try {
    $certDir = Join-Path $root 'cert'
    $pfx = Join-Path $certDir 'localhost.pfx'
    $cer = Join-Path $certDir 'localhost.cer'
    $cfg = Get-Content (Join-Path $root 'config.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $port = [int]$cfg.port
    if (-not (Test-Path (Join-Path $root 'node\node.exe'))) { throw 'الملف node\node.exe غير موجود: انسخ المجلد كاملاً.' }
    if (-not (Test-Path (Join-Path $root 'lib\office\office.js'))) { throw 'الملف lib\office\office.js غير موجود: انسخ المجلد كاملاً.' }

    # 1) الملفات المنسوخة من ملف zip منزّل تحمل علامة حجب تمنع تشغيلها
    Write-Host '1/5 فك حجب الملفات…'
    Get-ChildItem $root -Recurse -File | Unblock-File -ErrorAction SilentlyContinue

    # 2) شهادة HTTPS محلية موثوقة (تتطلبها Office). مقيّدة: خادم localhost فقط، وليست سلطة إصدار.
    Write-Host '2/5 شهادة localhost…'
    New-Item -ItemType Directory -Force $certDir | Out-Null
    if (-not ((Test-Path $pfx) -and (Test-Path $cer))) {
        Remove-Item $pfx, $cer -ErrorAction SilentlyContinue
        $c = New-SelfSignedCertificate -DnsName 'localhost' -CertStoreLocation Cert:\CurrentUser\My `
             -NotAfter (Get-Date).AddYears(10) -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 `
             -KeyExportPolicy Exportable -FriendlyName 'LocalAI Office Add-in' `
             -KeyUsage DigitalSignature, KeyEncipherment `
             -TextExtension @('2.5.29.19={critical}{text}ca=false', '2.5.29.37={text}1.3.6.1.5.5.7.3.1')
        try {
            $sec = ConvertTo-SecureString $cfg.pfxPassword -AsPlainText -Force
            Export-PfxCertificate -Cert $c -FilePath $pfx -Password $sec | Out-Null
            Export-Certificate -Cert $c -FilePath $cer | Out-Null
        } finally {
            Remove-Item "Cert:\CurrentUser\My\$($c.Thumbprint)" -ErrorAction SilentlyContinue
        }
    }
    $thumb = (New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 $cer).Thumbprint
    if (-not (Test-Path "Cert:\CurrentUser\Root\$thumb")) {
        Write-Host '   ستظهر نافذة تحذير أمني من Windows: اختر «نعم» لتوثيق الشهادة.' -ForegroundColor Yellow
        Import-Certificate -FilePath $cer -CertStoreLocation Cert:\CurrentUser\Root | Out-Null
    }
    if (-not (Test-Path "Cert:\CurrentUser\Root\$thumb")) { throw 'لم تُوثَّق الشهادة (هل اخترت «لا»؟). أعد تشغيل التثبيت واختر «نعم».' }

    # 3) تسجيل ملفات manifest لدى Office (Word / Excel / PowerPoint)
    Write-Host '3/5 تسجيل الإضافة في Office…'
    $key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
    New-Item -Path $key -Force | Out-Null
    foreach ($f in 'word', 'excel', 'powerpoint') {
        $m = Join-Path $root "manifests\$f.xml"
        $id = ([xml](Get-Content $m -Raw -Encoding UTF8)).OfficeApp.Id
        New-ItemProperty -Path $key -Name $id -Value $m -PropertyType String -Force | Out-Null
    }
    # للواجهات القديمة فقط (يتطلب صلاحيات مدير؛ لا يضر إن فشل)
    try { CheckNetIsolation LoopbackExempt -a -n="microsoft.win32webviewhost_cw5n1h2txyewy" 2>&1 | Out-Null } catch {}

    # 4) تشغيل الخادم مخفيًّا الآن وعند كل تسجيل دخول
    Write-Host '4/5 التشغيل التلقائي وتشغيل الخادم…'
    $starter = Join-Path $root 'start-server.ps1'
    $lnk = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path ([Environment]::GetFolderPath('Startup')) 'LocalAI-Office.lnk'))
    $lnk.TargetPath = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $lnk.Arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $starter + '"'
    $lnk.WorkingDirectory = $root
    $lnk.WindowStyle = 7
    $lnk.Save()
    & $starter -Restart

    # 5) فحص ذاتي: الطلب يمرّ عبر فحص شهادات Windows، فنجاحه يعني أن الشهادة موثوقة فعلاً
    Write-Host '5/5 فحص ذاتي…'
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $base = "https://localhost:$port"
    $up = $false; $lastErr = ''
    for ($i = 0; $i -lt 20 -and -not $up; $i++) {
        try { $up = ((Invoke-WebRequest "$base/config" -UseBasicParsing -TimeoutSec 3).StatusCode -eq 200) }
        catch { $lastErr = $_.Exception.Message; Start-Sleep -Milliseconds 500 }
    }
    if (-not $up) { throw "الخادم لا يستجيب على $base ($lastErr). راجع server.log" }
    Write-Host "   [OK] الخادم يعمل والشهادة موثوقة: $base" -ForegroundColor Green
    foreach ($p in '/taskpane.html', '/lib/office/office.js') {
        if ((Invoke-WebRequest "$base$p" -UseBasicParsing -TimeoutSec 5).StatusCode -ne 200) { throw "تعذر تحميل $p" }
    }
    Write-Host '   [OK] ملفات اللوحة و office.js' -ForegroundColor Green
    foreach ($b in $cfg.backends.PSObject.Properties) {
        try {
            $n = @(((Invoke-WebRequest "$base/llm/$($b.Name)/v1/models" -UseBasicParsing -TimeoutSec 5).Content | ConvertFrom-Json).data).Count
            Write-Host "   [OK] $($b.Value.label): متصل، عدد النماذج $n" -ForegroundColor Green
        } catch {
            Write-Host "   [--] $($b.Value.label): غير مشغّل الآن (شغّله قبل استخدام الإضافة)" -ForegroundColor Yellow
        }
    }

    $ok = $true
    Write-Host ''
    Write-Host 'تم. أغلق Word/Excel/PowerPoint بالكامل ثم افتحه، وستجد في:' -ForegroundColor Green
    Write-Host '  الشريط الرئيسي (Home) ← زر "المساعد المحلي"'
    Write-Host '  وإن لم يظهر: إدراج (Insert) ← الوظائف الإضافية ← إضافات المطوّر (Developer Add-ins)'
} catch {
    Write-Host ''
    Write-Host ('فشل التثبيت: ' + $_.Exception.Message) -ForegroundColor Red
    Write-Host ('السطر: ' + $_.InvocationInfo.ScriptLineNumber + '   السجل: ' + $log)
} finally {
    try { Stop-Transcript | Out-Null } catch {}
    if (-not $NoPause) { Read-Host 'اضغط Enter للإغلاق' | Out-Null }
}
if (-not $ok) { exit 1 }
