@echo off
rem Mo tool demo test case. Nhay dup vao file nay.
cd /d "%~dp0"
set "PY=..\cineexcel-movie-app\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" test_case_demo.py
if errorlevel 1 pause
