@echo off
title Build RJ SOFT
cd /d "%~dp0"
echo ===== Building RJ SOFT desktop app =====
where node >nul 2>nul
if errorlevel 1 goto nonode
findstr /c:"REPLACE_WITH_GITHUB_USERNAME" package.json >nul 2>nul
if not errorlevel 1 goto noowner
call npm install
if errorlevel 1 goto fail
call npm run dist
if errorlevel 1 goto fail
echo.
echo DONE. The installer is inside the dist folder.
explorer dist
pause
exit /b 0
:nonode
echo.
echo Node.js is NOT installed.
echo 1) Download Node.js LTS from https://nodejs.org and install it.
echo 2) Restart the PC (or sign out and in), then run build.bat again.
pause
exit /b 1
:noowner
echo.
echo package.json still contains REPLACE_WITH_GITHUB_USERNAME.
echo Open package.json and replace it with your GitHub username, then run build.bat again.
pause
exit /b 1
:fail
echo.
echo FAILED. Take a photo of this window and send it.
pause
exit /b 1
