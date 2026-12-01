@echo off
rem Web complement: finds professors and PIs on the websites of institutions where the finder's list is
rem short (below 2 professors per university or 1 PI per institute or hospital).
rem Double-click: 1 searches the websites; 2 reads the pages you pasted (and the pages you saved) in the
rem worklist; 3 reads web pages you saved in your browser (Ctrl+S) for one institution.
rem Or drop a file onto this file: a Web_complement_*.xlsx reads its worklist; a saved web page (.html or
rem .mhtml) or a folder of them is read for the institution you name.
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
    if /i "%~x1"==".xlsx" (
        "%VENV_PY%" -m professor_finder.web_find --from-worklist "%~1"
        goto done
    )
    set "SAVED=%~1"
    goto saved
)
echo.
echo   1  Search the institutions' websites (start here; takes a while)
echo   2  Read the pages you pasted or saved in the worklist of the newest Web_complement file
echo   3  Read web pages you saved in your browser (Ctrl+S) for one institution
echo.
choice /c 123 /n /m "Choose 1, 2 or 3: "
if errorlevel 3 goto ask_saved
if errorlevel 2 (
    "%VENV_PY%" -m professor_finder.web_find --from-worklist
    goto done
)
"%VENV_PY%" -m professor_finder.web_find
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
