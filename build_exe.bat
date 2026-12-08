@echo off
setlocal

echo ============================================================
echo   Word to SQL Extractor - One-Click Single-File EXE Build
echo ============================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found. Please install Python 3.10+ and add to PATH.
    goto :end
)

python -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo [INFO] Installing PyInstaller...
    python -m pip install pyinstaller
    if errorlevel 1 (
        echo [ERROR] Failed to install PyInstaller.
        goto :end
    )
)

echo [INFO] Building single-file WordToSQL.exe ...
python -m PyInstaller --noconfirm --onefile --windowed --name "WordToSQL" --clean main.py
if errorlevel 1 (
    echo [ERROR] Build failed.
    goto :end
)

echo.
echo [SUCCESS] Output file:
echo           %~dp0dist\WordToSQL.exe
echo.

:end
if /i "%~1"=="--nopause" exit /b %errorlevel%
pause
