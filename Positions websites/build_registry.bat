@echo off
rem Rebuilds European_PhD_Position_Sites.xlsx after you edit sources.yaml (no internet needed).
setlocal
cd /d "%~dp0"
call "%~dp0..\_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
"%VENV_PY%" -m position_scraper registry %*
:end
pause
