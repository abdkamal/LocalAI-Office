# Checks a Midad installation on a real Windows machine, without Office:
#   verify.ps1 -Phase installed     after Setup: files, certificate trust, service, Office registration, starter, auto-stop
#   verify.ps1 -Phase removed       after Uninstall: nothing is left
# Used by the Windows job of .github/workflows/ci.yml; it can also be run by hand.
param([Parameter(Mandatory = $true)][ValidateSet('installed', 'removed')][string]$Phase)
$ErrorActionPreference = 'Stop'
$root = Join-Path $env:LOCALAPPDATA 'Midad'
$script:failed = 0
function Check([string]$What, [scriptblock]$Test) {
    try { $r = & $Test; if ($r -eq $false) { throw 'returned false' }; Write-Host "[OK]   $What" }
    catch { Write-Host "[FAIL] $What -- $($_.Exception.Message)"; $script:failed++ }
}
function Wait-Until([scriptblock]$Cond, [int]$Seconds) {
    for ($i = 0; $i -lt $Seconds * 2; $i++) { if (& $Cond) { return $true }; Start-Sleep -Milliseconds 500 }
    return $false
}
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$clsid = '{7C0B2E4D-5A1F-4E8B-9C36-2F1D8A6B4E90}'
$officeKey = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
$ids = 'd24de1a6-cce6-4175-abde-b9215579b21f', 'f31122b1-dd81-418a-8e8a-41cdd71a28ad', 'a328664c-2a5f-4db1-bf4c-9f7c781a13e1'
$taskName = 'Midad ({0})' -f $env:USERNAME
function Test-Service { try { return ((Invoke-WebRequest "$script:base/api/health" -UseBasicParsing -TimeoutSec 3).StatusCode -eq 200) } catch { return $false } }
# Start a program detached, the way Task Scheduler or Office would: not as a child that holds this script's output pipe.
function Start-Detached([string]$CommandLine) {
    $r = Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = $CommandLine }
    if ($r.ReturnValue -ne 0) { throw "could not start: $CommandLine" }
}
function Get-ServiceProcs { @(Get-Process -Name node, Midad -ErrorAction SilentlyContinue | Where-Object { $_.Path -and $_.Path.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) }) }

if ($Phase -eq 'installed') {
    $cfg = Get-Content (Join-Path $root 'data\config.json') -Raw | ConvertFrom-Json
    $script:base = "https://localhost:$($cfg.port)"
    Check 'files are in %LOCALAPPDATA%\Midad' { (Test-Path "$root\app\Midad.exe") -and (Test-Path "$root\app\runtime\node.exe") -and (Test-Path "$root\app\lib\office\office.js") -and (Test-Path "$root\Uninstall.exe") }
    Check 'config has a random certificate password' { $cfg.pfxPassword.Length -ge 40 -and $cfg.pfxPassword -notlike 'CHANGE*' }
    Check 'service answers over HTTPS with a certificate Windows trusts' { Wait-Until { Test-Service } 30 }
    Check 'task pane, office.js and icons are served' {
        foreach ($p in '/taskpane.html', '/lib/office/office.js', '/assets/icon-32.png', '/js/app.js') { if ((Invoke-WebRequest "$script:base$p" -UseBasicParsing -TimeoutSec 15).StatusCode -ne 200) { throw $p } }
        (Invoke-WebRequest "$script:base/taskpane.html" -UseBasicParsing).Headers['Content-Security-Policy'] -match "connect-src 'self'"
    }
    Check 'status lists the model servers' { @(((Invoke-WebRequest "$script:base/api/status" -UseBasicParsing -TimeoutSec 30).Content | ConvertFrom-Json).status).Count -ge 2 }
    Check 'the certificate is for localhost only and is not a certificate authority' {
        $c = New-Object Security.Cryptography.X509Certificates.X509Certificate2((Join-Path $root 'data\cert\localhost.cer'))
        $bc = $c.Extensions | Where-Object { $_ -is [Security.Cryptography.X509Certificates.X509BasicConstraintsExtension] }
        $eku = $c.Extensions | Where-Object { $_ -is [Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension] }
        if ($bc.CertificateAuthority) { throw 'is a CA' }
        if (@($eku.EnhancedKeyUsages | ForEach-Object { $_.Value }) -join ',' -ne '1.3.6.1.5.5.7.3.1') { throw 'EKU is not serverAuth only' }
        if ($c.GetNameInfo('DnsName', $false) -ne 'localhost') { throw 'name is not localhost' }
        -not (Test-Path ("Cert:\CurrentUser\My\" + $c.Thumbprint))
    }
    Check 'three manifests are registered with Office and are valid XML' {
        foreach ($id in $ids) {
            $f = (Get-ItemProperty $officeKey -Name $id).$id
            $x = [xml](Get-Content -LiteralPath $f -Raw -Encoding UTF8)
            if ($x.OfficeApp.Id -ne $id) { throw "id mismatch in $f" }
            if ($x.OfficeApp.DefaultSettings.SourceLocation.DefaultValue -ne "$script:base/taskpane.html") { throw "wrong URL in $f" }
            if ($x.OfficeApp.Version -notmatch '^\d+\.\d+\.\d+\.\d+$') { throw "bad version in $f" }
        }
    }
    Check 'nothing starts with Windows (no Startup shortcut, no Run entry, task has no trigger)' {
        if (Test-Path (Join-Path ([Environment]::GetFolderPath('Startup')) 'Midad.lnk')) { throw 'Startup shortcut' }
        if ((Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue).Midad) { throw 'Run entry' }
        $t = Get-ScheduledTask -TaskName $taskName
        @($t.Triggers | Where-Object { $_ }).Count -eq 0
    }
    Check 'Office starter add-in is registered for Word, Excel and PowerPoint' {
        foreach ($a in 'Word', 'Excel', 'PowerPoint') { if ((Get-ItemProperty "HKCU:\Software\Microsoft\Office\$a\Addins\Midad.Starter").LoadBehavior -ne 3) { throw $a } }
        (Get-ItemProperty "HKCU:\Software\Classes\CLSID\$clsid\InprocServer32").'(default)' -eq 'mscoree.dll'
    }
    Check 'Apps & features entry and Start menu shortcuts' {
        $u = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\Midad'
        $menu = Join-Path ([Environment]::GetFolderPath('Programs')) 'Midad'
        ($u.UninstallString -like '*Uninstall.exe*') -and ($u.DisplayVersion -match '^\d') -and (Test-Path "$menu\Midad.lnk") -and (Test-Path "$menu\Midad - Get an AI model.lnk")
    }
    Check 'Midad.exe stop ends the service' {
        Start-Process "$root\app\Midad.exe" -ArgumentList 'stop' -Wait
        (Wait-Until { -not (Test-Service) -and (Get-ServiceProcs).Count -eq 0 } 15)
    }
    $poke = Join-Path $PSScriptRoot 'poke-starter.ps1'
    # Windows ignores per-user COM registrations in ELEVATED programs, and CI runs elevated (real users'
    # Office does not). So that the registration can still be exercised here, mirror it machine-wide for
    # the two checks below, with exactly the values Setup wrote, and remove the mirror afterwards.
    $elevated = (New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    $mirror = @("Software\Classes\Midad.Starter", "Software\Classes\CLSID\$clsid", "Software\Classes\Wow6432Node\CLSID\$clsid")
    if ($elevated) { foreach ($k in $mirror) { & reg.exe copy "HKCU\$k" "HKLM\$k" /s /f | Out-Null } }
    function Invoke-Poke([string]$PowerShellExe) {
        $out = & $PowerShellExe -NoProfile -ExecutionPolicy Bypass -File $poke 2>&1 | Out-String
        if ($LASTEXITCODE -ne 0) { throw ("exit code $LASTEXITCODE`n" + $out) }
        Write-Host ('       ' + $out.Trim())
    }
    Check 'the starter add-in, loaded the way Office loads it (COM, 64-bit), starts the service' {
        Invoke-Poke (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe')
        (Wait-Until { Test-Service } 30)
    }
    Check 'the starter add-in also loads in 32-bit programs (32-bit Office)' {
        Start-Process "$root\app\Midad.exe" -ArgumentList 'stop' -Wait
        [void](Wait-Until { -not (Test-Service) } 15)
        Invoke-Poke (Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe')
        (Wait-Until { Test-Service } 30)
    }
    if ($elevated) { foreach ($k in $mirror) { & reg.exe delete "HKLM\$k" /f | Out-Null } }
    Check 'the service stops by itself when Office is closed and nobody uses it' {
        Start-Process "$root\app\Midad.exe" -ArgumentList 'stop' -Wait
        [void](Wait-Until { -not (Test-Service) } 15)
        Start-Detached ('"{0}\app\Midad.exe" start --idle 8' -f $root)
        if (-not (Wait-Until { Test-Service } 30)) { throw 'did not start' }
        (Wait-Until { (Get-ServiceProcs).Count -eq 0 } 60)
    }
    Check 'service log holds no errors' {
        $log = Get-Content (Join-Path $root 'data\logs\server.log') -Raw
        if ($log -match 'ERROR|FATAL') { throw $log }
        $true
    }
    Check 'the on-demand task starts the service (and it is left running for the next step)' {
        Start-ScheduledTask -TaskName $taskName
        (Wait-Until { Test-Service } 30)
    }
} else {
    Start-Sleep -Seconds 4
    Check 'files are gone' { -not (Test-Path $root) }
    Check 'no process is left' { @(Get-Process -Name Midad -ErrorAction SilentlyContinue).Count -eq 0 }
    Check 'Office registration is gone' {
        foreach ($id in $ids) { if ((Get-ItemProperty $officeKey -ErrorAction SilentlyContinue).$id) { throw $id } }
        foreach ($a in 'Word', 'Excel', 'PowerPoint') { if (Test-Path "HKCU:\Software\Microsoft\Office\$a\Addins\Midad.Starter") { throw $a } }
        -not (Test-Path "HKCU:\Software\Classes\CLSID\$clsid")
    }
    Check 'task, Apps & features entry and Start menu folder are gone' {
        (-not (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue)) -and (-not (Test-Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\Midad')) -and (-not (Test-Path (Join-Path ([Environment]::GetFolderPath('Programs')) 'Midad')))
    }
    Check 'the certificate is no longer trusted' {
        $left = @(Get-ChildItem Cert:\LocalMachine\Root, Cert:\CurrentUser\Root | Where-Object { $_.Subject -like '*O=Midad*' })
        if ($left.Count) { throw ('still trusted: ' + (($left | ForEach-Object { $_.PSParentPath -replace '.*::', '' }) -join ', ')) }
        $true
    }
}
if ($script:failed) { Write-Host "$script:failed check(s) failed"; exit 1 }
Write-Host 'all checks passed'
