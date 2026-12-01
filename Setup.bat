@echo off
setlocal
set "PATH=%SystemRoot%\System32;%SystemRoot%;%PATH%"
cd /d "%~dp0"
set "ROOT=%CD%"
set "PYTHONUTF8=1"
call "%ROOT%\_tools\ensure_env.bat"
if errorlevel 1 goto failed
if "%~1"=="" goto open_app
"%VENV_PY%" "%ROOT%\_tools\setup_project.py" %*
if errorlevel 1 goto failed
if /i not "%~1"=="--non-interactive" pause
exit /b 0
:open_app
"%VENV_PY%" -c "import tkinter" >nul 2>nul
if errorlevel 1 (
    echo This Python install does not include Tk support. Install Python with Tcl/Tk and run Setup.bat again.
    goto failed
)
start "" "%VENV_DIR%\Scripts\pythonw.exe" -m scraper_app
if errorlevel 1 goto failed
exit /b 0
:failed
echo Setup did not finish. Read the message above and run Setup.bat again.
if /i not "%~1"=="--non-interactive" pause
exit /b 1
