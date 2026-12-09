@echo off
rem Keep this file ASCII only: Japanese text makes cmd.exe misread lines (Issue #34)
echo ====================================
echo excel-diff setup
echo ====================================

rem uv creates .venv from pyproject.toml and uv.lock (uv also picks the Python version)
echo [1/2] Creating virtual environment and installing dependencies...
uv sync
if errorlevel 1 exit /b 1

rem Generate test data
echo [2/2] Generating test data...
uv run python tests/make_fixtures.py

echo.
echo Setup complete.
echo Example: uv run python -m excel_diff tests/fixtures/basic_old.xlsx tests/fixtures/basic_new.xlsx --open
echo Tests:   uv run python tests/test_diff.py
