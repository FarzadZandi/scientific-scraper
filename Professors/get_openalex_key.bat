@echo off
rem Requests a free OpenAlex API key. OpenAlex e-mails you an activation link.
setlocal
cd /d "%~dp0"
call "%~dp0..\_tools\ensure_env.bat"
if errorlevel 1 goto end
set /p EMAIL=Your e-mail address:
"%VENV_PY%" -m professor_finder get-key --email "%EMAIL%"
echo.
echo After clicking the link in the e-mail, copy the key from https://openalex.org/settings/api
echo and paste it into professors_config.yaml after openalex_api_key:
:end
pause
