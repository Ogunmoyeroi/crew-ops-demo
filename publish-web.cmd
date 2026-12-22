@echo off
REM Tentwell Crew: puts the latest web build on the home-screen site (github.com/your-username/tentwell-crew, GitHub Pages).
REM github-site is a copy of that repository. The test copy goes in its next folder: your-username.github.io/tentwell-crew/next/
REM The first time, Git asks you to sign in to GitHub once; after that it remembers. deploy.cmd runs this after each deploy.
setlocal
cd /d "%~dp0"
set "PATH=%PATH%;C:\Program Files\nodejs;C:\Program Files\Git\cmd"
set "RC=0"
if not exist github-site\.git (echo The github-site folder is missing. & set "RC=1" & goto :end)
if not exist web\next\index.html (call node tools\build-web.js || (set "RC=1" & goto :end))
pushd github-site
git pull -q --ff-only origin main
if not exist next mkdir next
copy /y ..\web\next\*.* next\ >nul
git add -A
git diff --cached --quiet && (echo The web copy is already up to date. & popd & goto :end)
git commit -q -m "Test copy (next): latest build"
echo Publishing the web copy to GitHub...
git push -q origin main
if errorlevel 1 (echo Publishing to GitHub did not work. The Google app is updated; run publish-web again later. & set "RC=1") else (echo Web copy published. Phones get it the next time they open the test app.)
popd
:end
if /i not "%~1"=="nopause" pause
exit /b %RC%
