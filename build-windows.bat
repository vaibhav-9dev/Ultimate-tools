@echo off
setlocal
echo ============================================
echo   Ultimate Office - Windows x64 .EXE Builder
echo ============================================
echo.

where node >nul 2>nul
if %errorlevel% neq 0 (
  echo [ERROR] Node.js 20+ is required. Install from https://nodejs.org/
  pause
  exit /b 1
)

echo [1/4] Installing application dependencies...
call npm install
if %errorlevel% neq 0 exit /b 1

echo [2/4] Installing Electron and Windows NSIS packager...
call npm install -D electron electron-builder
if %errorlevel% neq 0 exit /b 1

echo [3/4] Building offline web bundle...
call npm run build
if %errorlevel% neq 0 exit /b 1

echo [4/4] Packaging Windows x64 .exe installer and portable .exe...
call npx electron-builder --config electron-builder.json --win
if %errorlevel% neq 0 exit /b 1

echo.
echo [DONE] Installers generated inside the .\release\ folder!
explorer release
pause
