@echo off
rem Tests every site link in sources.yaml from this computer and rebuilds
rem European_PhD_Position_Sites.xlsx with a "Link check" column. Takes a few minutes.
setlocal
cd /d "%~dp0"
call "%~dp0..\_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
"%VENV_PY%" -m position_scraper check %*
:end
pause
