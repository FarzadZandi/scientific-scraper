@echo off
rem Double-click to run the offline tests of both tools (no internet needed, about a minute).
setlocal
cd /d "%~dp0"
call "%~dp0_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
"%VENV_PY%" tests\run_all.py
:end
pause
