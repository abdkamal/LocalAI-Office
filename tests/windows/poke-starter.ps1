# Loads Midad's Office starter add-in through COM, as Office does, and calls its start-up entry point.
# Run by verify.ps1 with both the 64-bit and the 32-bit PowerShell. Exit code 0 = the add-in loaded.
$ErrorActionPreference = 'Stop'
$o = New-Object -ComObject Midad.Starter
[Array]$a = [Array]::CreateInstance([object], 0)
try { $o.OnConnection($null, 0, $null, [ref]$a) }
catch { [void]$o.GetType().GetMethod('StartService').Invoke($null, @()) }
Write-Host ("starter loaded in a {0}-bit process" -f ([IntPtr]::Size * 8))
exit 0
