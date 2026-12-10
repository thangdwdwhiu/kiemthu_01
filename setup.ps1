# Cai dat du an tren may moi (Windows).
# Chay:  powershell -ExecutionPolicy Bypass -File .\setup.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

# Console Windows mac dinh khong phai UTF-8 -> tieng Viet bi loi khi in
$env:PYTHONIOENCODING = "utf-8"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

function Step($text) { Write-Host "== $text ==" -ForegroundColor Cyan }
function Fail($text) { Write-Host "LOI: $text" -ForegroundColor Red; exit 1 }

$venv = "cineexcel-movie-app\.venv\Scripts\python.exe"

# ----------------------------------------------------------------------
# Kiem tra dieu kien truoc khi lam gi
# ----------------------------------------------------------------------
Step "0/3. Kiem tra moi truong"

if (-not (Test-Path "cineexcel-movie-app\requirements.txt")) {
    Fail "Khong thay cineexcel-movie-app\requirements.txt. Ban dang chay setup.ps1 sai thu muc?"
}

$py = $null
foreach ($candidate in @("py", "python", "python3")) {
    if (-not (Get-Command $candidate -ErrorAction SilentlyContinue)) { continue }
    & $candidate -c "import sys; assert sys.version_info >= (3, 10)" 2>$null | Out-Null
    if ($LASTEXITCODE -eq 0) { $py = $candidate; break }
}
if (-not $py) {
    Fail "Khong tim thay Python 3.10+. Tai https://www.python.org/downloads/ va tick 'Add python.exe to PATH'."
}

$pyVersion = (& $py -c "import sys; print('%d.%d.%d' % sys.version_info[:3])").Trim()
Write-Host "Python: $pyVersion ($py)"

$cph = Get-ChildItem "$env:USERPROFILE\.vscode\extensions" -Directory -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -like "*competitive-programming-helper*" } |
    Select-Object -First 1
if ($cph) {
    Write-Host "CPH extension: $($cph.Name)"
} else {
    Write-Host "CPH extension: CHUA CAI (khong bat buoc de chay app, chi can cho buoc test bang CPH)" -ForegroundColor Yellow
    Write-Host "  -> VS Code > Extensions > tim 'CPH' (Competitive Programming Helper) > Install"
}

# ----------------------------------------------------------------------
# 1. Moi truong ao
# ----------------------------------------------------------------------
Step "1/3. Cai dat Python packages"
if (-not (Test-Path $venv)) {
    & $py -m venv "cineexcel-movie-app\.venv"
    if ($LASTEXITCODE -ne 0) { Fail "Tao venv that bai." }
}
& $venv -m pip install --upgrade pip --quiet
& $venv -m pip install -r "cineexcel-movie-app\requirements.txt" --quiet
if ($LASTEXITCODE -ne 0) { Fail "Cai requirements.txt that bai. Kiem tra ket noi mang." }
Write-Host "Da cai xong Flask + openpyxl."

# ----------------------------------------------------------------------
# 2. Nap test case vao CPH
# ----------------------------------------------------------------------
Step "2/3. Nap 55 test case vao store cua CPH"
& $venv "testing\make_cph_problem.py"
if ($LASTEXITCODE -ne 0) { Fail "Nap test case vao CPH that bai." }

# ----------------------------------------------------------------------
# 3. Chay thu
# ----------------------------------------------------------------------
Step "3/3. Chay thu bo test (khong can server)"
Push-Location "testing"
& "..\$venv" "whitebox_lab.py" --all
$testExit = $LASTEXITCODE
Pop-Location
if ($testExit -ne 0) { Fail "Bo test co case FAIL - xem log phia tren." }

# Kiem tra app khoi dong duoc (khong mo cua so)
Step "Kiem tra app khoi dong"
$check = & $venv -c @"
import sys
sys.path.insert(0, 'cineexcel-movie-app')
from cineexcel import create_app
app = create_app()
client = app.test_client()
codes = [client.get(p).status_code for p in ('/', '/movies', '/login', '/register', '/health')]
print('trang:', codes)
sys.exit(0 if all(c == 200 for c in codes) else 1)
"@
$check
if ($LASTEXITCODE -ne 0) { Fail "App khong khoi dong dung." }

Write-Host ""
Write-Host "XONG. Moi thu da san sang." -ForegroundColor Green
Write-Host "  - Chay app:  cineexcel-movie-app\run.bat   ->  http://127.0.0.1:5000"
Write-Host "  - Tool demo: testing\run_demo.bat"
Write-Host "  - CPH:       mo testing\whitebox_lab.py roi bam Run All"
Write-Host "               neu panel hien 'TC 1' rong: Ctrl+Shift+P -> Developer: Reload Window"
Write-Host "               hoac bam nut Import (icon cloud) trong panel CPH va chon testing\cph_testcases.json"
