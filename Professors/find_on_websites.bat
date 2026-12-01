@echo off
rem Web complement: finds professors and PIs on the websites of institutions where the finder's list is
rem short (below 2 professors per university or 1 PI per institute or hospital).
rem Double-click: choose 1 (search the websites) or 2 (read the pages you pasted into the worklist).
rem Or drop a Web_complement_*.xlsx file onto this file to read its worklist.
rem Respects robots.txt, waits 2 seconds between requests to the same site, never opens a search engine.
setlocal
set "PATH=%SystemRoot%\System32;%SystemRoot%;%PATH%"
cd /d "%~dp0"
set "ROOT=%CD%"
call "%ROOT%\..\_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
set "PYTHONUTF8=1"
if not "%~1"=="" (
    "%VENV_PY%" -m professor_finder.web_find --from-worklist "%~1"
    goto done
)
echo.
echo   1  Search the institutions' websites (start here; takes a while)
echo   2  Read the page addresses you pasted into the worklist of the newest Web_complement file
echo.
choice /c 12 /n /m "Choose 1 or 2: "
if errorlevel 2 (
    "%VENV_PY%" -m professor_finder.web_find --from-worklist
) else (
    "%VENV_PY%" -m professor_finder.web_find
)
:done
if errorlevel 1 (
    echo.
    echo The run stopped with an error. The lines above, and output\web_find_log.txt, say why.
    goto end
)
echo.
echo The Excel file Web_complement_^<date^>.xlsx is in the "output" folder next to this file.
:end
pause
