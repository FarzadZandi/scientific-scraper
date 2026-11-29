@echo off
rem Double-click to collect PhD positions that fit the profile in settings.yaml.
rem Optional: run_positions.bat --profile profiles\someone.yaml   or   --only euraxess,jobbnorge
setlocal
cd /d "%~dp0"
call "%~dp0..\_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
"%VENV_PY%" -m position_scraper run %*
if errorlevel 1 (
    echo.
    echo The run stopped with an error. The lines above, and output\run_log.txt, say why.
    goto end
)
echo.
echo The Excel file is in the "output" folder next to this file.
:end
pause
