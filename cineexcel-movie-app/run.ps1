# Chạy app CineExcel trên Windows: chuột phải > Run with PowerShell, hoặc:
#   powershell -ExecutionPolicy Bypass -File .\run.ps1
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path ".venv\Scripts\python.exe")) {
    Write-Host "Chua co .venv, dang tao moi truong ao..." -ForegroundColor Yellow
    python -m venv .venv
    .\.venv\Scripts\python.exe -m pip install --upgrade pip
    .\.venv\Scripts\python.exe -m pip install -r requirements.txt
}

$env:PYTHONIOENCODING = "utf-8"
Write-Host "Dang chay CineExcel tai http://127.0.0.1:5000  (Ctrl+C de dung)" -ForegroundColor Green
.\.venv\Scripts\python.exe app.py
