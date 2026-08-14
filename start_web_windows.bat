@echo off
setlocal EnableExtensions
chcp 65001 >nul
pushd "%~dp0"
title Retail Pricing Web
set "PYTHONUTF8=1"
set "LOG=%CD%\startup.log"
echo [%date% %time%] Starting retail pricing web>"%LOG%"

if not exist "requirements-portable.txt" (
  echo Missing requirements-portable.txt.
  echo Missing requirements-portable.txt.>>"%LOG%"
  goto :failed
)
if not exist "retail_calc_web\app.py" (
  echo Missing retail_calc_web\app.py.
  echo Missing retail_calc_web\app.py.>>"%LOG%"
  goto :failed
)

set "PY="
where py >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if not defined PY (
  where python >nul 2>nul
  if not errorlevel 1 set "PY=python"
)
if not defined PY (
  echo Python 3 was not found. Please install Python 3.12 64-bit and enable Add Python to PATH.
  echo Python 3 was not found.>>"%LOG%"
  goto :failed
)

if not exist ".venv\Scripts\python.exe" (
  echo Creating the local runtime for the first launch...
  %PY% -m venv .venv >>"%LOG%" 2>&1
  if errorlevel 1 goto :failed
)

set "VPY=%CD%\.venv\Scripts\python.exe"
"%VPY%" -c "from importlib.metadata import version; from pathlib import Path; specs=[line.split(';')[0].strip() for line in Path('requirements-portable.txt').read_text(encoding='utf-8').splitlines() if '==' in line and not line.lstrip().startswith('#')]; assert all(version(spec.split('==',1)[0]) == spec.split('==',1)[1] for spec in specs)" >nul 2>nul
if errorlevel 1 (
  echo Installing or updating required components. Please keep the network connected...
  "%VPY%" -m pip install --upgrade pip >>"%LOG%" 2>&1
  if errorlevel 1 goto :failed
  "%VPY%" -m pip install -r requirements-portable.txt >>"%LOG%" 2>&1
  if errorlevel 1 goto :failed
)

if exist "FILE_SHA256SUMS.txt" if exist "validate_project.py" (
  "%VPY%" validate_project.py >>"%LOG%" 2>&1
  if errorlevel 1 goto :failed
)

echo Web service: http://127.0.0.1:8765/
start "" /b cmd /c "ping 127.0.0.1 -n 3 >nul & start http://127.0.0.1:8765/"
"%VPY%" -m retail_calc_web.app >>"%LOG%" 2>&1
if errorlevel 1 goto :failed
echo Web service stopped. Press any key to close.
pause >nul
popd
exit /b 0

:failed
echo.
echo Startup failed. Please send startup.log for troubleshooting.
echo Startup failed.>>"%LOG%"
pause
popd
exit /b 1
