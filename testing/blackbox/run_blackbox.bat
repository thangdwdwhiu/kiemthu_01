@echo off
rem Mo tool kiem thu hop den (black-box) voi trinh duyet nhung.
cd /d "%~dp0"
set "PY=..\..\cineexcel-movie-app\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" blackbox_tool.py %*
if errorlevel 1 pause
