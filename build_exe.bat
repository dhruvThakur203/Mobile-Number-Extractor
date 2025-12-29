@echo off
echo ========================================
echo Building Number Extractor Executable
echo ========================================
echo.

echo Cleaning old builds...
rmdir /s /q build dist 2>nul

echo.
echo Building with PyInstaller...
pyinstaller --clean ^
    --onedir ^
    --noconsole ^
    --noupx ^
    --name "NumberExtractor" ^
    --add-data "README.txt;." ^
    main.py

echo.
echo ========================================
echo Build Complete!
echo.
echo Executable location:
echo dist\NumberExtractor\NumberExtractor.exe
echo ========================================
pause