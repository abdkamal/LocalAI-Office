# Midad - gets an AI model ready, so the user never has to open a command prompt:
#   1. installs Ollama (the free program that runs AI models on this PC) if it is not there yet,
#   2. downloads one model that fits this PC's memory.
# Needs an internet connection for the downloads only; afterwards Midad works offline.
#   -Model <name>   download this model instead of the one chosen automatically
#   -Silent         no "press Enter" at the end
# Must run on Windows PowerShell 5.1. Keep this file UTF-8 WITH BOM (it contains Arabic text).
param([string]$Model = '', [switch]$Silent, [string]$Language = '')
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'Continue'
. (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'Midad.Common.ps1')
$paths = Get-MidadPaths (Split-Path -Parent $script:AppDir)
$lang = Get-MidadLanguage $Language
$T = @{
    en = @{
        title     = 'Midad - getting an AI model'
        intro     = 'This downloads the free Ollama engine (if needed) and one AI model. It can take a while; you can keep working.'
        haveOl    = '[OK] Ollama is installed.'
        getOl     = 'Downloading Ollama (about 2 GB)...'
        badSig    = 'The downloaded Ollama installer is not signed by Ollama. It was deleted and nothing was installed.'
        instOl    = 'Installing Ollama...'
        noOl      = 'Ollama could not be installed automatically. Install it from https://ollama.com/download and run this again.'
        waitOl    = 'Starting Ollama...'
        haveModel = '[OK] A model is already downloaded: {0}'
        pick      = 'This PC has {0} GB of memory: downloading the model "{1}" ({2}).'
        pulling   = 'Downloading the model. Ollama shows the progress below.'
        pullFail  = 'The model could not be downloaded. Check the internet connection and run "Midad - Get an AI model" again.'
        done      = 'Ready. Open Word, Excel or PowerPoint and click "Midad" on the Home tab.'
        failed    = 'Not finished: {0}'
        pressEnter = 'Press Enter to close'
    }
    ar = @{
        title     = 'مداد - تجهيز نموذج الذكاء الاصطناعي'
        intro     = 'سيُنزَّل محرّك Ollama المجاني (إن لزم) ونموذج واحد. قد يستغرق ذلك بعض الوقت، ويمكنك متابعة عملك.'
        haveOl    = '[OK] ‏Ollama مثبّت.'
        getOl     = 'جارٍ تنزيل Ollama (نحو 2 غيغابايت)...'
        badSig    = 'ملف تثبيت Ollama الذي نُزِّل غير موقَّع من Ollama. حُذف الملف ولم يُثبَّت شيء.'
        instOl    = 'جارٍ تثبيت Ollama...'
        noOl      = 'تعذّر تثبيت Ollama تلقائيًّا. ثبّته من https://ollama.com/download ثم أعد تشغيل هذه الخطوة.'
        waitOl    = 'جارٍ تشغيل Ollama...'
        haveModel = '[OK] يوجد نموذج منزَّل مسبقًا: {0}'
        pick      = 'ذاكرة هذا الجهاز {0} غيغابايت: سيُنزَّل النموذج «{1}» ({2}).'
        pulling   = 'جارٍ تنزيل النموذج. يعرض Ollama التقدّم أدناه.'
        pullFail  = 'تعذّر تنزيل النموذج. تحقّق من الاتصال بالإنترنت ثم شغّل «Midad - Get an AI model» مجددًا.'
        done      = 'جاهز. افتح Word أو Excel أو PowerPoint واضغط زر «مداد» في تبويب الصفحة الرئيسية.'
        failed    = 'لم يكتمل: {0}'
        pressEnter = 'اضغط Enter للإغلاق'
    }
}
function Msg([string]$Key, [object[]]$A) { $s = $T[$lang][$Key]; if ($A) { $s = $s -f $A }; return $s }

function Find-Ollama {
    $cmd = Get-Command ollama.exe -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    foreach ($p in (Join-Path $env:LOCALAPPDATA 'Programs\Ollama\ollama.exe'), (Join-Path $env:ProgramFiles 'Ollama\ollama.exe')) {
        if (Test-Path -LiteralPath $p) { return $p }
    }
    return $null
}
# The models Ollama has on this PC, or $null when Ollama is not answering.
function Get-OllamaModels {
    try {
        $r = Invoke-WebRequest 'http://127.0.0.1:11434/api/tags' -UseBasicParsing -TimeoutSec 5
        return @(($r.Content | ConvertFrom-Json).models | ForEach-Object { $_.name })
    } catch { return $null }
}
# A model that fits in memory with room left for Office. Sizes are the downloads.
# gemma3 answers at once (it has no "thinking" phase), which matters on PCs without a graphics card;
# docs/models.md has the measurements behind this choice.
function Select-Model([double]$RamGb) {
    if ($RamGb -ge 24) { return @{ Name = 'gemma3:12b'; Size = '8.1 GB' } }
    if ($RamGb -ge 7)  { return @{ Name = 'gemma3:4b';  Size = '3.3 GB' } }
    return @{ Name = 'llama3.2:3b'; Size = '2.0 GB' }      # the smallest model that still edited reliably
}

$ok = $false
try {
    $Host.UI.RawUI.WindowTitle = (Msg title)
    Write-Host ''
    Write-Host (Msg title) -ForegroundColor Cyan
    Write-Host (Msg intro)
    Write-Host ''
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

    # ---- 1. Ollama
    $ollama = Find-Ollama
    if ($ollama) { Write-Host (Msg haveOl) -ForegroundColor Green }
    else {
        Write-Host (Msg getOl)
        $setup = Join-Path $env:TEMP 'OllamaSetup.exe'
        $url = 'https://ollama.com/download/OllamaSetup.exe'
        try { Start-BitsTransfer -Source $url -Destination $setup -DisplayName 'Ollama' -ErrorAction Stop }
        catch { Invoke-WebRequest $url -OutFile $setup -UseBasicParsing }
        # Run only an installer that Windows confirms was signed by Ollama and not altered since.
        $sig = Get-AuthenticodeSignature -LiteralPath $setup
        if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Ollama') {
            Remove-Item -LiteralPath $setup -Force -ErrorAction SilentlyContinue
            throw (Msg badSig)
        }
        Write-Host (Msg instOl)
        # Not "-Wait": that also waits for the Ollama app the installer starts at its end, which never exits.
        $p = Start-Process -FilePath $setup -ArgumentList '/SILENT', '/NORESTART' -PassThru
        $p.WaitForExit()
        Remove-Item -LiteralPath $setup -Force -ErrorAction SilentlyContinue
        $ollama = Find-Ollama
        if (-not $ollama) { throw (Msg noOl) }
    }

    # ---- 2. the Ollama service
    $models = Get-OllamaModels
    if ($null -eq $models) {
        Write-Host (Msg waitOl)
        Start-Process -FilePath $ollama -ArgumentList 'serve' -WindowStyle Hidden
        for ($i = 0; $i -lt 60 -and $null -eq $models; $i++) { Start-Sleep -Seconds 1; $models = Get-OllamaModels }
    }
    if ($null -eq $models) { throw (Msg noOl) }

    # ---- 3. a model
    $chat = @($models | Where-Object { $_ -notmatch 'embed|bge-|minilm|rerank' })
    if ($chat.Count -and -not $Model) {
        Write-Host (Msg haveModel @($chat[0])) -ForegroundColor Green
    } else {
        $ram = [Math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB)
        $choice = if ($Model) { @{ Name = $Model; Size = '?' } } else { Select-Model $ram }
        Write-Host (Msg pick @($ram, $choice.Name, $choice.Size))
        Write-Host (Msg pulling)
        & $ollama pull $choice.Name
        if ($LASTEXITCODE -ne 0) { throw (Msg pullFail) }
    }
    Remove-Item -LiteralPath (Join-Path $paths.Data 'needs-model') -Force -ErrorAction SilentlyContinue
    $ok = $true
    Write-Host ''
    Write-Host (Msg done) -ForegroundColor Green
} catch {
    Write-Host ''
    Write-Host (Msg failed @($_.Exception.Message)) -ForegroundColor Red
} finally {
    if (-not $Silent) { Write-Host ''; Read-Host (Msg pressEnter) | Out-Null }
}
if (-not $ok) { exit 1 }
exit 0
