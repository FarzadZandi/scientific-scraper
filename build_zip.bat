@echo off
setlocal
cd /d "%~dp0"
set "ZIP=Scientific_Scraper_for_GPT.zip"
git archive --format=zip --prefix=Scientific_Scraper/ -o "%ZIP%.tmp" HEAD
if errorlevel 1 goto failed
move /y "%ZIP%.tmp" "%ZIP%" >nul
if errorlevel 1 goto failed
echo Updated %ZIP% from the current Git commit.
if /i not "%~1"=="--no-pause" pause
exit /b 0
:failed
echo Could not build the ZIP. Check that Git is installed and the project is committed.
if /i not "%~1"=="--no-pause" pause
exit /b 1
