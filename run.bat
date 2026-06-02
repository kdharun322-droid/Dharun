@echo off
echo ================================================================
echo   GenAI JSC - Pluralsight Skills Mapping Generator
echo   Model: Claude Sonnet 4.5 (AWS Bedrock)
echo ================================================================
echo.

:: Activate virtual environment
if exist venv\Scripts\activate.bat call venv\Scripts\activate.bat
if exist .venv\Scripts\activate.bat call .venv\Scripts\activate.bat

:: Install dependencies
pip install -r requirements.txt --quiet 2>nul

:: Create directories
if not exist output mkdir output
if not exist input mkdir input
if not exist cache mkdir cache

:: Run
python genai_jsc_pluralsight_mapper.py

echo.
echo Done! Check 'output' directory for results.
pause
