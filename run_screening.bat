@echo off
cd /d "%~dp0"

echo ==================================
echo AI RESUME SCREENING AUTOMATION
echo ==================================

echo.
echo STEP 1: Screening all resumes...

".venv\Scripts\python.exe" "python\batch_screening.py"

if errorlevel 1 (
    echo Resume screening failed!
    
    exit /b 1
)

echo.
echo STEP 2: Updating candidate database...

".venv\Scripts\python.exe" "python\database_manager.py"

if errorlevel 1 (
    echo Database update failed!
    
    exit /b 1
)

echo.
echo.
echo STEP 3: Generating candidate summary...

".venv\Scripts\python.exe" "python\generate_summary.py"

if errorlevel 1 (
    echo Summary generation failed!
    exit /b 1
)

echo.
echo AUTOMATION COMPLETED SUCCESSFULLY

exit /b 0