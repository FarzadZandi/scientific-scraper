@echo off
rem Web complement: finds professors and PIs on the websites of institutions active in your field where the
rem finder's list is short (below 2 professors per university or 1 PI per institute or hospital).
rem Double-click: 1 searches the websites of the institutions below target; 2 reads the pages you pasted (and
rem the pages you saved) in your worklist; 3 reads web pages you saved in your browser (Ctrl+S) for one
rem institution; 4 shows the next 20 institutions per country in your worklist.
rem Or drop a file onto this file: a worklist (.xlsx) is read; a saved web page (.html or .mhtml) or a folder of
rem them is read for the institution you name.
rem Every choice ends by updating the professor workbook (coverage sheets) and the worklist.
rem Respects robots.txt, waits 2 seconds between requests to the same site, never opens a search engine,
rem never bypasses a bot check. A saved page is read from the file: no request is made for it.
setlocal
set "PATH=%SystemRoot%\System32;%SystemRoot%;%PATH%"
cd /d "%~dp0"
set "ROOT=%CD%"
call "%ROOT%\..\_tools\ensure_env.bat"
if errorlevel 1 goto end
set PYTHONIOENCODING=utf-8
set "PYTHONUTF8=1"
if not "%~1"=="" (
    if /i "%~x1"==".xlsx" goto dropped
    set "SAVED=%~1"
    goto saved
)
echo.
echo   1  Search the websites of the institutions below target (start here; takes a while)
echo   2  Read the pages you pasted or saved in your worklist (Worklist_^<date^>.xlsx)
echo   3  Read web pages you saved in your browser (Ctrl+S) for one institution
echo   4  Show the next 20 institutions per country in your worklist
echo.
choice /c 1234 /n /m "Choose 1, 2, 3 or 4: "
if errorlevel 4 goto next
if errorlevel 3 goto ask_saved
if errorlevel 2 (
    "%VENV_PY%" -m professor_finder worklist --read
    goto done
)
"%VENV_PY%" -m professor_finder websites
goto done
:dropped
"%VENV_PY%" -m professor_finder.web_find --from-worklist "%~1"
if errorlevel 1 goto done
"%VENV_PY%" -m professor_finder coverage
goto done
:next
"%VENV_PY%" -m professor_finder worklist --next
goto done
:ask_saved
echo.
echo Drag the saved page or its folder into this window and press Enter.
set /p "SAVED=Saved page or folder: "
:saved
set "SAVED=%SAVED:"=%"
echo.
echo Which institution are these pages from? Type its name (for example University of Klagenfurt)
echo or press Enter to let the tool take it from the pages' web address.
set "INST="
set /p "INST=Institution: "
"%VENV_PY%" -m professor_finder.web_find --from-saved "%SAVED%" --institution "%INST%"
if errorlevel 1 goto done
"%VENV_PY%" -m professor_finder coverage
:done
if errorlevel 1 (
    echo.
    echo The run stopped with an error. The lines above, output\web_find_log.txt and output\run_log.txt say why.
    goto end
)
echo.
echo The professor workbook Professors_^<date^>.xlsx and your worklist Worklist_^<date^>.xlsx are updated
echo in the "output" folder next to this file. The worklist shows 20 institutions per country at a time.
:end
pause
