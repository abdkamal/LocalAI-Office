# Parses every PowerShell script of the add-in and fails on syntax errors, on syntax that Windows
# PowerShell 5.1 does not have, and on a missing UTF-8 BOM (5.1 misreads non-ASCII text without one).
# Runs anywhere PowerShell runs, including PowerShell 7 on Linux and macOS:  pwsh build/check-ps1.ps1
param([string]$Dir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'src/windows'))
$bad = 0
foreach ($f in Get-ChildItem -LiteralPath $Dir -Filter *.ps1) {
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
    foreach ($e in $errors) { Write-Host ("{0}:{1}: {2}" -f $f.Name, $e.Extent.StartLineNumber, $e.Message); $bad++ }
    # Operators that only PowerShell 7 understands: ?:  ??  ??=  &&  ||  ?.  ?[]
    $new = $tokens | Where-Object { $_.Kind -in 'QuestionMark', 'QuestionQuestion', 'QuestionQuestionEquals', 'AndAnd', 'OrOr', 'QuestionDot', 'QuestionLBracket' }
    foreach ($t in $new) { Write-Host ("{0}:{1}: '{2}' needs PowerShell 7" -f $f.Name, $t.Extent.StartLineNumber, $t.Text); $bad++ }
    $bytes = [IO.File]::ReadAllBytes($f.FullName)
    $hasBom = $bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF
    $nonAscii = $null -ne ($bytes | Where-Object { $_ -gt 127 } | Select-Object -First 1)
    if ($nonAscii -and -not $hasBom) { Write-Host ("{0}: non-ASCII text but no UTF-8 BOM" -f $f.Name); $bad++ }
    Write-Host ("ok  {0}  ({1} lines{2})" -f $f.Name, $ast.Extent.EndLineNumber, $(if ($hasBom) { ', BOM' } else { '' }))
}
if ($bad) { Write-Host "$bad problem(s)"; exit 1 }
