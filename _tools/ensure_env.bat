@echo off
rem Creates (once) a private Python environment outside OneDrive and installs the requirements.
rem It lives in %USERPROFILE%\.scientific_scraper (not AppData: the Microsoft Store Python
rem silently redirects AppData writes, which breaks the venv check).
rem Sets VENV_PY for the calling script.
set "VENV_DIR=%USERPROFILE%\.scientific_scraper\venv"
set "VENV_PY=%VENV_DIR%\Scripts\python.exe"
set "REQ=%~dp0..\requirements.txt"

if exist "%VENV_PY%" goto deps
echo Creating the Python environment (one time, about a minute)...
where py >nul 2>nul
if %errorlevel%==0 (
    py -3 -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>nul
    if not errorlevel 1 py -3 -m venv "%VENV_DIR%"
) else (
    python -c "import sys; sys.exit(sys.version_info < (3, 10))" >nul 2>nul
    if not errorlevel 1 python -m venv "%VENV_DIR%"
)
if not exist "%VENV_PY%" (
    echo Could not create the environment. Install Python 3.10 or newer from the Microsoft Store
    echo or https://www.python.org/downloads/windows/ and run Setup.bat again.
    exit /b 1
)

:deps
fc /b "%REQ%" "%VENV_DIR%\.requirements_ok" >nul 2>nul
if not errorlevel 1 goto done
echo Installing project packages...
"%VENV_PY%" -m pip install --disable-pip-version-check -q -r "%REQ%"
if errorlevel 1 (
    echo Package installation failed. Check the internet connection and run again.
    exit /b 1
)
copy /y "%REQ%" "%VENV_DIR%\.requirements_ok" >nul

:done
exit /b 0
