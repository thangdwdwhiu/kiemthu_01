# Wrapper cho PowerShell: moi logic nam trong setup.py (chay duoc moi shell).
#   powershell -ExecutionPolicy Bypass -File .\setup.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

$py = $null
foreach ($candidate in @("py", "python", "python3")) {
    if (-not (Get-Command $candidate -ErrorAction SilentlyContinue)) { continue }
    & $candidate -c "import sys; assert sys.version_info >= (3, 10)" 2>$null | Out-Null
    if ($LASTEXITCODE -eq 0) { $py = $candidate; break }
}

if (-not $py) {
    Write-Host "LOI: chua co Python 3.10+." -ForegroundColor Red
    Write-Host "Tai https://www.python.org/downloads/ va tick 'Add python.exe to PATH'." -ForegroundColor Red
    exit 1
}

& $py "setup.py"
exit $LASTEXITCODE
