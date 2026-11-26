@echo off
title MCH Tracer Summary - keep this window open while using the tool
rem Always run from the folder that contains this file, wherever it was started from.
cd /d "%~dp0"

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (where python >nul 2>nul && set "PY=python")
if not defined PY (
  echo.
  echo  Python was not found on this computer.
  echo  Please install Python 3 from https://www.python.org/downloads/
  echo  IMPORTANT: tick "Add python.exe to PATH" during installation.
  echo.
  pause
  exit /b 1
)

if not exist "%~dp0templates\tracer_summary_template.xlsx" (
  echo.
  echo  The internal template templates\tracer_summary_template.xlsx is missing.
  echo  Please extract the complete ZIP again.
  pause
  exit /b 1
)

%PY% -c "import flask, openpyxl, PIL" >nul 2>nul
if errorlevel 1 (
  echo  Installing required packages - first run only, needs internet...
  %PY% -m pip install --disable-pip-version-check -r "%~dp0requirements.txt"
  if errorlevel 1 (
    echo.
    echo  Package installation failed. Check the internet connection and try again.
    pause
    exit /b 1
  )
)

echo.
echo  Starting MCH Tracer Summary... your browser will open automatically.
%PY% "%~dp0app.py"
if errorlevel 1 pause
