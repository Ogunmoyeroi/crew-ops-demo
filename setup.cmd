@echo off
REM Tentwell Crew App: one-time setup for clasp + Git. Safe to run again; it skips what is already done.
setlocal
cd /d "%~dp0"
title Tentwell Crew App setup
set "PATH=%PATH%;C:\Program Files\nodejs;C:\Program Files\Git\cmd;%APPDATA%\npm"

echo.
echo === 1 of 5: Node.js and Git ===
where node >nul 2>nul && (echo Node.js is installed.) || (echo Installing Node.js... & winget install -e --id OpenJS.NodeJS.LTS --accept-package-agreements --accept-source-agreements)
where git >nul 2>nul && (echo Git is installed.) || (echo Installing Git... & winget install -e --id Git.Git --accept-package-agreements --accept-source-agreements)
where node >nul 2>nul || (echo Node.js did not install. Install the LTS version from nodejs.org, then run this again. & pause & exit /b 1)
where git >nul 2>nul || (echo Git did not install. Install it from git-scm.com, then run this again. & pause & exit /b 1)

echo.
echo === 2 of 5: clasp (the Google upload tool) ===
where clasp >nul 2>nul && (echo clasp is installed.) || call npm install -g @google/clasp
where clasp >nul 2>nul || (echo clasp did not install. See the message above. & pause & exit /b 1)

echo.
echo === 3 of 5: Turn on the Apps Script API ===
echo A page will open. Switch "Google Apps Script API" to ON, then come back here.
start "" "https://script.google.com/home/usersettings"
pause

echo.
echo === 4 of 5: Log in to Google ===
echo A browser window will open. Pick the account that owns the Schedule 2026 sheet and click Allow.
call clasp login || (echo Login did not finish. Run this again. & pause & exit /b 1)

echo.
echo === 5 of 5: Download the live code ===
findstr /c:"PASTE_YOUR_SCRIPT_ID_HERE" .clasp.json >nul 2>nul && (
  echo In the Apps Script editor open Project Settings ^(gear icon^) and copy the Script ID.
  set /p SID=Paste the Script ID here and press Enter: 
)
if defined SID call :writecfg
if not exist src mkdir src
call clasp pull || (echo Could not download the code. Check the Script ID in .clasp.json and that the API is ON. & pause & exit /b 1)
call clasp deployments > deployments.txt 2>&1
git config --global user.name >nul 2>nul || git config --global user.name "Your Name"
git config --global user.email >nul 2>nul || git config --global user.email "you@example.com"
if not exist .git git init -q
git add -A
git commit -q -m "Live version before clasp"
echo.
echo Setup finished. The live code is in the src folder and saved as the first snapshot.
echo SETUP-DONE> setup-done.txt
pause
exit /b 0

:writecfg
> .clasp.json echo {"scriptId": "%SID%", "rootDir": "src", "scriptExtensions": [".gs", ".js"], "htmlExtensions": [".html"]}
exit /b 0
