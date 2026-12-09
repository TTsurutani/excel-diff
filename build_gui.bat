@echo off
rem Keep this file ASCII only: Japanese text makes cmd.exe misread lines (Issue #34)
echo ====================================
echo excel-diff-gui EXE build
echo ====================================

if not exist ".venv" (
    echo Error: virtual environment not found. Run setup.bat first.
    exit /b 1
)

echo Checking for a running excel-diff-gui.exe...
taskkill /f /im excel-diff-gui.exe > nul 2>&1
if errorlevel 1 (
    echo  - Not running. Continuing.
) else (
    echo  - Stopped it.
)
echo.

echo Building...
uv run pyinstaller --noconfirm excel-diff-gui.spec

echo.
if exist "dist\excel-diff-gui.exe" (
    echo ====================================
    echo Build succeeded: dist\excel-diff-gui.exe
    echo ====================================
    echo.
    echo Distribution:
    echo   dist\excel-diff-gui.exe can be distributed on its own.
    echo   No Python installation is needed.
    echo.
    echo Files created next to the EXE:
    echo   gui_settings.json  ... window settings and input values of each tab
    echo   patterns.json      ... pattern definitions made in the pattern tab
) else (
    echo Build failed
    exit /b 1
)
