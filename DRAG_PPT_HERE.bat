@echo off
echo ========================================
echo       PPT TO JSON EXTRACTOR
echo ========================================
echo.

if "%~1"=="" (
    echo ERROR: No file provided!
    echo.
    echo HOW TO USE:
    echo   Drag and drop a .pptx file onto this batch file
    echo   OR
    echo   Run: DRAG_PPT_HERE.bat "your_file.pptx"
    echo.
    pause
    exit /b
)

echo Processing: %~nx1
echo.

python "%~dp0extract_ppt.py" "%~1" "%~dp0"

echo.
echo ========================================
echo DONE! Check the output files in this folder.
echo ========================================
pause
