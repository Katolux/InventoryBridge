@echo off
setlocal
cd /d "%~dp0"

if exist "InventoryBridge.exe" (
  start "" "InventoryBridge.exe"
  exit /b 0
)

if exist "dist\InventoryBridge.exe" (
  start "" "dist\InventoryBridge.exe"
  exit /b 0
)

if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" launcher.py
  exit /b %errorlevel%
)

echo InventoryBridge.exe or a configured .venv was not found.
pause
exit /b 1
