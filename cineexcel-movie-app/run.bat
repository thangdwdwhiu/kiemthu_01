@echo off
rem Chay app CineExcel tren Windows: nhay dup vao file nay.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0run.ps1"
pause
