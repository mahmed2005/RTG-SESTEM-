@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"

if not exist "server.cjs" (
  echo RTG System server file is missing.
  pause
  exit /b 1
)

if not exist "dist\index.html" (
  echo RTG System production files are missing.
  echo This launcher is included with the ready-to-run release package.
  pause
  exit /b 1
)

where node >nul 2>nul
if errorlevel 1 (
  echo Node.js 20 or newer is required to start RTG System.
  start "" "https://nodejs.org/en/download"
  pause
  exit /b 1
)

powershell -NoProfile -Command "try {$r=Invoke-WebRequest -Uri 'http://127.0.0.1:3000/' -UseBasicParsing -TimeoutSec 2; if($r.Content -match 'RTG-SYSTEM'){exit 0}} catch {}; exit 1"
if not errorlevel 1 (
  set "PORT=3000"
  goto open_site
)

set "PORT="
for %%P in (3000 3001 3002 3003 3004 3005 3006 3007 3008 3009 3010) do (
  if not defined PORT (
    powershell -NoProfile -Command "$c=New-Object Net.Sockets.TcpClient; try {$c.Connect('127.0.0.1',%%P); $c.Close(); exit 1} catch {exit 0}"
    if not errorlevel 1 set "PORT=%%P"
  )
)

if not defined PORT (
  echo No free local port was found between 3000 and 3010.
  pause
  exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath 'node' -ArgumentList 'server.cjs' -WorkingDirectory '%CD%' -WindowStyle Hidden"
if errorlevel 1 (
  echo Could not start the local RTG System server.
  pause
  exit /b 1
)

set /a TRIES=0
:wait_for_server
powershell -NoProfile -Command "try {$r=Invoke-WebRequest -Uri 'http://127.0.0.1:%PORT%/' -UseBasicParsing -TimeoutSec 2; if($r.Content -match 'RTG-SYSTEM'){exit 0}} catch {}; exit 1"
if not errorlevel 1 goto open_site
if %TRIES% GEQ 20 goto server_failed
timeout /t 1 /nobreak >nul
set /a TRIES+=1
goto wait_for_server

:open_site
echo RTG System is ready at http://127.0.0.1:%PORT%/
start "" "http://127.0.0.1:%PORT%/"
exit /b 0

:server_failed
echo The local server did not start. Please run this file again.
pause
exit /b 1
