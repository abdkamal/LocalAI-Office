# Midad - shared by Install.ps1, Uninstall.ps1 and Get-Model.ps1 (dot-sourced).
# Must run on Windows PowerShell 5.1, which ships with every Windows 10 and 11. Keep this file UTF-8 WITH BOM.

$script:AppDir = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)   # ...\app
$script:Product = Get-Content -LiteralPath (Join-Path $script:AppDir 'product.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$script:Name = $script:Product.name
$script:OfficeKey = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
$script:UninstallKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\' + $script:Name
$script:Hosts = @(
    @{ Key = 'word';       Host = 'Document';     Exe = 'WINWORD' },
    @{ Key = 'excel';      Host = 'Workbook';     Exe = 'EXCEL' },
    @{ Key = 'powerpoint'; Host = 'Presentation'; Exe = 'POWERPNT' }
)

function Get-MidadPaths([string]$InstallDir) {
    if (-not $InstallDir) { $InstallDir = Join-Path $env:LOCALAPPDATA $script:Name }
    $data = Join-Path $InstallDir 'data'
    return @{
        Root      = $InstallDir
        App       = Join-Path $InstallDir 'app'
        Data      = $data
        Config    = Join-Path $data 'config.json'
        CertDir   = Join-Path $data 'cert'
        Pfx       = Join-Path $data 'cert\localhost.pfx'
        Cer       = Join-Path $data 'cert\localhost.cer'
        Manifests = Join-Path $data 'manifests'
        Logs      = Join-Path $data 'logs'
        Node      = Join-Path $InstallDir 'app\runtime\node.exe'
        Server    = Join-Path $InstallDir 'app\server.js'
        Exe       = Join-Path $InstallDir 'app\Midad.exe'
        StarterDll = Join-Path $InstallDir 'app\Midad.Starter.dll'
        TaskName  = '{0} ({1})' -f $script:Name, $env:USERNAME
        MenuDir   = Join-Path ([Environment]::GetFolderPath('Programs')) $script:Name
    }
}

# Text for the user. English unless Windows is in Arabic AND the console can draw Arabic
# (the classic console shows it unjoined and reversed; Windows Terminal draws it correctly).
function Get-MidadLanguage([string]$Language) {
    if ($Language -eq 'ar' -or $Language -eq 'en') { return $Language }
    if ((Get-UICulture).Name -like 'ar*' -and $env:WT_SESSION) { return 'ar' }
    return 'en'
}

function Read-JsonFile([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    try { return (Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { return $null }
}

# UTF-8 without BOM, so any JSON reader accepts it.
function Write-TextFile([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text, (New-Object Text.UTF8Encoding($false)))
}

# The processes of this installation's server: node.exe running from this install folder.
function Get-MidadServerProcess($Paths) {
    $node = $Paths.Node
    return @(Get-Process -Name node -ErrorAction SilentlyContinue | Where-Object { $_.Path -and ($_.Path -ieq $node) })
}

# Stops the service: asks Midad.exe (which watches it) to stop, then makes sure nothing is left.
function Stop-MidadServer($Paths) {
    if (Test-Path -LiteralPath $Paths.Exe) {
        try { Start-Process -FilePath $Paths.Exe -ArgumentList 'stop' -Wait -WindowStyle Hidden } catch {}
    }
    Get-Process -Name Midad -ErrorAction SilentlyContinue | Where-Object { $_.Path -and ($_.Path -ieq $Paths.Exe) } | Stop-Process -Force -ErrorAction SilentlyContinue
    $procs = Get-MidadServerProcess $Paths
    if ($procs.Count) {
        $procs | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep -Milliseconds 600
    }
}

# Starts the service detached from this script. Not with Start-Process: a program started that way inherits
# this script's output pipe, and Setup - which reads that pipe - would wait until the service ends.
function Start-MidadService($Paths) {
    try { Start-ScheduledTask -TaskName $Paths.TaskName -ErrorAction Stop; return 'task' } catch {}
    try {
        $r = Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = ('"{0}" start' -f $Paths.Exe) } -ErrorAction Stop
        if ($r.ReturnValue -eq 0) { return 'wmi' }
    } catch {}
    Start-Process -FilePath $Paths.Exe -ArgumentList 'start'
    return 'direct'
}

# The Office add-in that starts the service when Word, Excel or PowerPoint opens (see src/native/Starter.cs).
# Everything is under HKEY_CURRENT_USER. 32-bit Office on 64-bit Windows reads the Wow6432Node copy.
$script:OfficeAddinKeys = @('Word', 'Excel', 'PowerPoint') | ForEach-Object { 'HKCU:\Software\Microsoft\Office\{0}\Addins\Midad.Starter' -f $_ }
function Get-StarterClassKeys {
    $clsid = [string]$script:Product.starterClsid
    return @("HKCU:\Software\Classes\CLSID\$clsid", "HKCU:\Software\Classes\Wow6432Node\CLSID\$clsid")
}

# Who is listening on a local TCP port? Returns the process, or $null when the port is free.
function Get-PortOwner([int]$Port) {
    if (Get-Command Get-NetTCPConnection -ErrorAction SilentlyContinue) {
        $c = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($c) {
            $p = Get-Process -Id $c.OwningProcess -ErrorAction SilentlyContinue
            if ($p) { return $p } else { return 'unknown' }
        }
        return $null
    }
    # Stripped-down systems without that command: just try to bind.
    try {
        $l = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, $Port)
        $l.Start(); $l.Stop()
        return $null
    } catch { return 'unknown' }
}

function New-RandomSecret([int]$Bytes = 32) {
    $buf = New-Object byte[] $Bytes
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    try { $rng.GetBytes($buf) } finally { $rng.Dispose() }
    return [Convert]::ToBase64String($buf)
}
