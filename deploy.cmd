@echo off
REM Tentwell Crew App: save a snapshot, upload the code, and update the live web app (same link).
setlocal EnableDelayedExpansion
cd /d "%~dp0"
set "PATH=%PATH%;C:\Program Files\nodejs;C:\Program Files\Git\cmd;%APPDATA%\npm"
if exist "C:\Program Files\Git\usr\bin\false.exe" set "GIT_ASK_YESNO=C:\Program Files\Git\usr\bin\false.exe"
set /p DEPID=<deployment-id.txt
if "%DEPID%"=="PASTE_YOUR_DEPLOYMENT_ID_HERE" (echo Put the web app Deployment ID in deployment-id.txt first. & pause & exit /b 1)
set "MSG="
if exist change-note.txt (set /p MSG=<change-note.txt & del change-note.txt)
if not defined MSG set /p MSG=What changed? (one line, e.g. Change 5 archive): 
if not defined MSG set "MSG=Update"
REM The note is read with !MSG! (not %MSG%) so symbols in it can never create stray files.
echo(Change: !MSG!
echo Building the web app...
call node tools\build-web.js || goto :fail
git -c core.autocrlf=false add -A
git -c gc.auto=0 -c maintenance.auto=false -c core.autocrlf=false commit -q -m "!MSG!"
echo.
echo Uploading code...
call clasp push || goto :fail
echo Updating the live web app...
call clasp redeploy %DEPID% -d "!MSG!" || goto :fail
echo Publishing the web copy...
call publish-web.cmd nopause
echo.
echo Done. The crew link is the same; phones get the new version on their next refresh.
pause
exit /b 0
:fail
echo.
echo Something went wrong (see the message above). The live app was NOT changed.
pause
exit /b 1
