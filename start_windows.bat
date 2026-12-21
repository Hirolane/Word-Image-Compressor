@echo off
setlocal
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" goto dependencies
where py >nul 2>nul
if errorlevel 1 goto use_python
py -3 -m venv .venv
if errorlevel 1 goto error
goto dependencies
:use_python
python -m venv .venv
if errorlevel 1 goto error
:dependencies
".venv\Scripts\python.exe" -c "from PIL import Image; import customtkinter; import psutil; import localization" >nul 2>nul
if not errorlevel 1 goto run
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto error
:run
".venv\Scripts\python.exe" word_image_compressor.py
if errorlevel 1 goto error
exit /b 0
:error
echo.
echo Could not start. Install Python 3.10+ with Tcl/Tk, then try again.
echo On first start, an internet connection is required to install dependencies.
pause
exit /b 1
