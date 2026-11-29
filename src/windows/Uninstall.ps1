# Midad uninstaller. Removes the add-in from Office, the autostart entry, the certificate and the files.
#   -Silent     no questions and no "press Enter" (Windows still asks before removing the certificate)
#   -KeepData   keep the data folder (settings, certificate, logs)
#   -NoDelete   leave the files in place (Setup's own uninstaller removes them afterwards)
# Must run on Windows PowerShell 5.1. Keep this file UTF-8 WITH BOM (it contains Arabic text).
param([switch]$Silent, [switch]$KeepData, [switch]$NoDelete, [string]$Language = '')
$ErrorActionPreference = 'Continue'
. (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'Midad.Common.ps1')
$paths = Get-MidadPaths (Split-Path -Parent $script:AppDir)
$lang = Get-MidadLanguage $Language
$T = @{
    en = @{
        ask        = 'Remove Midad from this PC? (Y/N)'
        cancelled  = 'Nothing was removed.'
        certPrompt = 'Windows will ask before removing the certificate. Choose "Yes".'
        done       = 'Midad was removed. Restart Word, Excel and PowerPoint to clear its button.'
        kept       = 'Your settings were kept in {0}'
        pressEnter = 'Press Enter to close'
    }
    ar = @{
        ask        = 'هل تريد إزالة مداد من هذا الجهاز؟ (Y/N)'
        cancelled  = 'لم يُحذف شيء.'
        certPrompt = 'سيطلب Windows تأكيدك قبل حذف الشهادة. اختر «نعم» (Yes).'
        done       = 'تمت إزالة مداد. أعد تشغيل Word وExcel وPowerPoint ليختفي زرّه.'
        kept       = 'أُبقيت إعداداتك في {0}'
        pressEnter = 'اضغط Enter للإغلاق'
    }
}
function Msg([string]$Key, [object[]]$A) { $s = $T[$lang][$Key]; if ($A) { $s = $s -f $A }; return $s }

if (-not $Silent) {
    $answer = Read-Host (Msg ask)
    if ($answer -notmatch '^(y|yes|ن|نعم)$') { Write-Host (Msg cancelled); return }
}

Stop-MidadServer $paths

# Office: remove only the entries that point at this installation.
foreach ($h in $script:Hosts) {
    $id = [string]$script:Product.addinIds.($h.Key)
    $current = (Get-ItemProperty -Path $script:OfficeKey -Name $id -ErrorAction SilentlyContinue).$id
    if ($current -and ([string]$current).StartsWith($paths.Root, [StringComparison]::OrdinalIgnoreCase)) {
        Remove-ItemProperty -Path $script:OfficeKey -Name $id -ErrorAction SilentlyContinue
    }
}
# The Office starter add-in, the on-demand task, and leftovers of versions that started at sign-in.
foreach ($k in (Get-StarterClassKeys) + $script:OfficeAddinKeys + 'HKCU:\Software\Classes\Midad.Starter') { Remove-Item -Path $k -Recurse -Force -ErrorAction SilentlyContinue }
try { Unregister-ScheduledTask -TaskName $paths.TaskName -Confirm:$false -ErrorAction SilentlyContinue } catch {}
Remove-Item -LiteralPath (Join-Path ([Environment]::GetFolderPath('Startup')) ($script:Name + '.lnk')) -Force -ErrorAction SilentlyContinue
Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name $script:Name -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $paths.MenuDir -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -Path $script:UninstallKey -Recurse -Force -ErrorAction SilentlyContinue

# The trusted certificate is found by the thumbprint of this installation's own certificate file.
# The machine-wide store (used with /MACHINETRUST) and the user's store are handled separately: the user's
# view also shows machine certificates, and failing to delete one of those there must not stop the other.
if (-not $KeepData -and (Test-Path -LiteralPath $paths.Cer)) {
    $thumb = ''
    try { $thumb = (New-Object Security.Cryptography.X509Certificates.X509Certificate2($paths.Cer)).Thumbprint } catch {}
    if ($thumb) {
        $inUserStore = Test-Path -LiteralPath "HKCU:\Software\Microsoft\SystemCertificates\Root\Certificates\$thumb"
        if ($inUserStore) { Write-Host (Msg certPrompt) -ForegroundColor Yellow }
        foreach ($location in 'LocalMachine', 'CurrentUser') {
            if ($location -eq 'CurrentUser' -and -not $inUserStore) { continue }
            try {
                $store = New-Object Security.Cryptography.X509Certificates.X509Store('Root', $location)
                $store.Open([Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)
                foreach ($c in @($store.Certificates.Find('FindByThumbprint', $thumb, $false))) { $store.Remove($c) }
                $store.Close()
            } catch {}      # the machine store needs an elevated prompt; a user who answers "No" keeps the certificate
        }
    }
}

# This script lives inside the folder it has to delete, so a detached command finishes the job after it exits.
# Guard: only ever delete a folder that really is a Midad installation.
$target = if ($KeepData) { $paths.App } else { $paths.Root }
if (-not $NoDelete -and $target -and (Test-Path -LiteralPath (Join-Path $paths.App 'product.json')) -and (Test-Path -LiteralPath (Join-Path $paths.App 'windows\Uninstall.ps1'))) {
    foreach ($doc in 'LICENSE.txt', 'THIRD-PARTY-NOTICES.txt', 'README.txt') { Remove-Item -LiteralPath (Join-Path $paths.Root $doc) -Force -ErrorAction SilentlyContinue }
    Start-Process -FilePath $env:ComSpec -ArgumentList ('/c ping -n 3 127.0.0.1 >nul & rmdir /s /q "{0}"' -f $target) -WindowStyle Hidden -WorkingDirectory $env:TEMP
}

Write-Host (Msg done) -ForegroundColor Green
if ($KeepData) { Write-Host (Msg kept @($paths.Data)) }
if (-not $Silent) { Read-Host (Msg pressEnter) | Out-Null }
