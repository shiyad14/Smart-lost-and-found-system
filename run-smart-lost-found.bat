@echo off
setlocal

echo Starting Smart Lost ^& Found frontend...
set "APP_DIR=%~dp0smart-lost-found-react"

if not exist "%APP_DIR%\package.json" (
  echo [ERROR] Could not find React project at:
  echo %APP_DIR%
  pause
  exit /b 1
)

cd /d "%APP_DIR%"

if not exist "node_modules" (
  echo Installing dependencies first time...
  call npm install
  if errorlevel 1 (
    echo [ERROR] npm install failed.
    pause
    exit /b 1
  )
)

start "Smart Lost and Found Dev Server" cmd /k "cd /d ""%APP_DIR%"" && npm run dev -- --host localhost --port 5173"

timeout /t 5 >nul
start "" "http://localhost:5173"

echo Done. Keep the dev server terminal open while using the website.
echo To stop: close the 'Smart Lost and Found Dev Server' terminal window.
exit /b 0
