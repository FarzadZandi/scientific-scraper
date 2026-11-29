@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
call "%~dp0..\_tools\ensure_env.bat"
if errorlevel 1 goto end
"%VENV_PY%" -m professor_finder topics --prompt
:end
pause
