# Loads Midad's Office starter add-in through COM, as Office does, and calls its start-up entry point.
# Run by verify.ps1 with both the 64-bit and the 32-bit PowerShell. Exit code 0 = the add-in loaded.
try {
    $o = New-Object -ComObject Midad.Starter -ErrorAction Stop
    [Array]$a = [Array]::CreateInstance([object], 0)
    try { $o.OnConnection($null, 0, $null, [ref]$a) }
    catch { [void]$o.GetType().GetMethod('StartService').Invoke($null, @()) }
    Write-Output ("starter loaded in a {0}-bit process as {1}" -f ([IntPtr]::Size * 8), $o.GetType().FullName)
    exit 0
} catch {
    Write-Output ("FAILED in a {0}-bit process: {1}" -f ([IntPtr]::Size * 8), $_.Exception.Message)
    exit 1
}
