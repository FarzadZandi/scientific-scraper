@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
call "%~dp0_tools\ensure_env.bat"
if errorlevel 1 goto failed
"%VENV_PY%" "%~dp0_tools\setup_project.py" %*
if errorlevel 1 goto failed
if /i not "%~1"=="--non-interactive" pause
exit /b 0
:failed
echo Setup did not finish. Read the message above and run Setup.bat again.
if /i not "%~1"=="--non-interactive" pause
exit /b 1
