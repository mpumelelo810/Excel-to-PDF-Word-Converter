@echo off
setlocal
cd /d "%~dp0"
echo Installing build dependencies...
py -m pip install --upgrade pip
if errorlevel 1 goto failed
py -m pip install -r requirements.txt
if errorlevel 1 goto failed
echo Building standalone Windows application...
py -m PyInstaller --noconfirm --clean --onefile --windowed --name ExcelConverter app.py
if errorlevel 1 goto failed
echo.
echo Build complete: dist\ExcelConverter.exe
pause
exit /b 0
:failed
echo.
echo Build failed. Check the error messages above.
pause
exit /b 1
