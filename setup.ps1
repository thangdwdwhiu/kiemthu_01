# Cai dat du an tren may moi (Windows).
# Chay:  powershell -ExecutionPolicy Bypass -File .\setup.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

# Console Windows mac dinh khong phai UTF-8 -> tieng Viet bi loi khi in
$env:PYTHONIOENCODING = "utf-8"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

$venv = "cineexcel-movie-app\.venv\Scripts\python.exe"

Write-Host "== 1/3. Tao moi truong ao ==" -ForegroundColor Cyan
if (-not (Test-Path $venv)) {
    $py = "python"
    if (Get-Command py -ErrorAction SilentlyContinue) { $py = "py" }
    & $py -m venv "cineexcel-movie-app\.venv"
}
& $venv -m pip install --upgrade pip --quiet
& $venv -m pip install -r "cineexcel-movie-app\requirements.txt"

Write-Host "== 2/3. Nap 55 test case vao store cua CPH ==" -ForegroundColor Cyan
& $venv "testing\make_cph_problem.py"

Write-Host "== 3/3. Chay thu bo test (khong can server) ==" -ForegroundColor Cyan
Push-Location "testing"
& "..\$venv" "whitebox_lab.py" --all
Pop-Location

Write-Host ""
Write-Host "Xong. Buoc tiep theo:" -ForegroundColor Green
Write-Host "  - Chay app:  cineexcel-movie-app\run.bat"
Write-Host "  - Tool demo: testing\run_demo.bat"
Write-Host "  - CPH:       mo testing\whitebox_lab.py roi bam Run All"
Write-Host "               neu panel hien 'TC 1' rong: Ctrl+Shift+P -> Developer: Reload Window"
Write-Host "               hoac bam nut Import (icon cloud) trong panel CPH va chon testing\cph_testcases.json"
