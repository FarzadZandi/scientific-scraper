@echo off
rem Builds the database of Europe's research institutions and ranks them by field works (OpenAlex).
rem Sources: the ROR registry (downloaded again only when a newer release exists), every institution
rem OpenAlex lists per country, and ETER for universities when its data can be read.
rem Kept: universities, research institutes (also those run as companies), university hospitals and
rem research clinics. Settings: institution_search in professors_config.yaml.
rem The Excel file, a summary and an audit go to the "output" folder.
rem Optional: drag an Excel or CSV list of institution names onto this file to check it against the
rem database (the first column with a name header is read; country taken from database_countries).
setlocal
set "PATH=%SystemRoot%\System32;%SystemRoot%;%SystemRoot%\System32\Wbem;%PATH%"
cd /d "%~dp0"
set "HERE=%CD%"
call "%HERE%\..\_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
set "LISTS="
if not "%~1"=="" set "LISTS=--check-list "%~1""
"%VENV_PY%" -m professor_finder.institution_db %LISTS%
if errorlevel 1 (
    echo.
    echo The build stopped with an error. The lines above, and output\institution_db_log.txt, say why.
    goto end
)
echo.
echo Done. Institutions_Europe_^<date^>.xlsx, its _summary.txt and _audit.txt are in the "output" folder.
:end
pause
