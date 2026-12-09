@echo off
rem Keep this file ASCII only: Japanese text makes cmd.exe misread lines (Issue #34)
echo ====================================
echo excel-diff EXE build
echo ====================================

rem If the virtual environment is missing, point to setup.bat
if not exist ".venv" (
    echo Error: virtual environment not found. Run setup.bat first.
    exit /b 1
)

rem Build
echo Building...
uv run pyinstaller ^
    --onefile ^
    --name excel-diff ^
    --clean ^
    main.py

echo.
if exist "dist\excel-diff.exe" (
    echo Build succeeded: dist\excel-diff.exe
    echo.
    echo Try it:
    echo   dist\excel-diff.exe tests\fixtures\basic_old.xlsx tests\fixtures\basic_new.xlsx --open
) else (
    echo Build failed
    exit /b 1
)
