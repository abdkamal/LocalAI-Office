$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
foreach ($f in 'word','excel','powerpoint') {
    $id = ([xml](Get-Content (Join-Path $root "manifests\$f.xml") -Raw -Encoding UTF8)).OfficeApp.Id
    Remove-ItemProperty -Path $key -Name $id -ErrorAction SilentlyContinue
}
Remove-Item (Join-Path ([Environment]::GetFolderPath('Startup')) 'LocalAI-Office.lnk') -ErrorAction SilentlyContinue
Get-Process node -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$root*" } | Stop-Process -Force
# The trusted certificate is found by its thumbprint (the friendly name is not kept in the Root store).
# Windows asks for confirmation before removing it: choose Yes.
$cer = Join-Path $root 'cert\localhost.cer'
if (Test-Path $cer) {
    $thumb = (New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 $cer).Thumbprint
    Remove-Item "Cert:\CurrentUser\Root\$thumb" -ErrorAction SilentlyContinue
    if (-not (Test-Path "Cert:\CurrentUser\Root\$thumb")) { Remove-Item (Join-Path $root 'cert\localhost.*') -ErrorAction SilentlyContinue }
}
Write-Host 'تمت الإزالة.'
