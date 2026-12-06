@echo off
cd /d "%~dp0"
if not exist "challan_typer.py" (
  echo.
  echo challan_typer.py not found in this folder.
  echo Please unzip first: right-click "Challan Typer.zip", choose Extract All,
  echo then open the extracted folder and double-click this file again.
  echo.
  pause
  exit /b
)
set PY=python
python --version >NUL 2>&1 || set PY=py
echo Checking Challan Typer setup...
%PY% -c "import anthropic, pyautogui, keyboard, openpyxl, PIL" >NUL 2>&1 || %PY% -m pip install anthropic pyautogui keyboard openpyxl pillow
%PY% challan_typer.py
if errorlevel 1 pause
