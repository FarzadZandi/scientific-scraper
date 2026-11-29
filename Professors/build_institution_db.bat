@echo off
rem Builds the database of Europe's research institutions (ROR) and ranks them by field works (OpenAlex).
rem Downloads the ROR data again only when a newer release exists. Settings: institution_search in
rem professors_config.yaml. The Excel file goes to the "output" folder.
setlocal
cd /d "%~dp0"
call "%~dp0..\_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
"%VENV_PY%" -m professor_finder.institution_db %*
if errorlevel 1 (
    echo.
    echo The build stopped with an error. The lines above, and output\institution_db_log.txt, say why.
    goto end
)
echo.
echo Done. The Excel file Institutions_Europe_^<date^>.xlsx is in the "output" folder next to this file.
:end
pause
