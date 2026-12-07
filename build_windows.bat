@echo off
:: ============================================================
:: build_windows.bat
:: Packages the Haystack Workbook Validator into a single-file
:: Windows executable using PyInstaller.
:: ============================================================

echo [BUILD] Haystack Workbook Validator — Windows build script
echo.

:: ── Ensure PyInstaller is available ──────────────────────────
python -m pip install --quiet pyinstaller>=6.0.0
if errorlevel 1 (
    echo [ERROR] Failed to install PyInstaller.
    exit /b 1
)

:: ── Clean previous build artefacts ───────────────────────────
if exist build   rmdir /s /q build
if exist dist    rmdir /s /q dist
if exist __pycache__ rmdir /s /q __pycache__

:: ── Run PyInstaller ───────────────────────────────────────────
python -m PyInstaller ^
    --name "HaystackValidator" ^
    --onefile ^
    --windowed ^
    --clean ^
    --noconfirm ^
    --add-data "config.py;." ^
    --hidden-import PySide6.QtCore ^
    --hidden-import PySide6.QtWidgets ^
    --hidden-import PySide6.QtGui ^
    --hidden-import openpyxl ^
    --hidden-import pandas ^
    --hidden-import numpy ^
    main.py

if errorlevel 1 (
    echo [ERROR] PyInstaller build failed.
    exit /b 1
)

echo.
echo [BUILD] Complete — executable: dist\HaystackValidator.exe
pause
