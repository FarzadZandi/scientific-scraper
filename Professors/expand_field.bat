@echo off
rem Turns a few keywords into a field definition: OpenAlex topics with weights, related keywords,
rem translations and the core-journal setting. Writes output\Field_DATE_KEYWORDS.xlsx and opens it,
rem then asks whether to save the result in professors_config.yaml (a copy of the old file is kept).
setlocal
set "PATH=%SystemRoot%\System32;%SystemRoot%;%SystemRoot%\System32\Wbem;%PATH%"
cd /d "%~dp0.."
set "ROOT=%CD%"
cd /d "%ROOT%\Professors"
call "%ROOT%\_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
set "PYTHONUTF8=1"
echo.
echo Type a few keywords for your field, separated by commas, then press Enter.
echo Example: entrepreneurship, family business, innovation management, strategy
set "FIELD_KEYWORDS="
set /p "FIELD_KEYWORDS=Keywords: "
if not defined FIELD_KEYWORDS (
    echo No keywords given. Nothing was changed.
    goto end
)
"%VENV_PY%" -m professor_finder.field_expand --open
if errorlevel 3 goto nothing
if errorlevel 1 goto failed
echo.
echo The Excel file shows the topics, keywords and translations. To use them in the professor search:
echo   Y      save them in professors_config.yaml, replacing your current topics
echo   K      save them and keep your current topics as well
echo   Enter  change nothing
set "ANSWER="
set /p "ANSWER=Your choice: "
if /i "%ANSWER%"=="Y" "%VENV_PY%" -m professor_finder.field_expand --write --no-excel
if /i "%ANSWER%"=="K" "%VENV_PY%" -m professor_finder.field_expand --write --keep-current --no-excel
goto end
:nothing
echo.
echo Nothing to save from this run. The lines above say why; the Excel file has the details.
goto end
:failed
echo.
echo The run stopped with an error. The lines above, and output\field_expand_log.txt, say why.
:end
pause
