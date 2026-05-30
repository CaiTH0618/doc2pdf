@echo off
REM Build doc2pdf.exe using PyInstaller
REM Usage: run this script from the project root directory.

echo Building doc2pdf.exe ...

pyinstaller --onefile --name doc2pdf doc2pdf.py

if %ERRORLEVEL% NEQ 0 (
    echo Build failed.
    exit /b 1
)

echo.
echo Build complete: dist\doc2pdf.exe

for %%A in (dist\doc2pdf.exe) do echo Size: %%~zA bytes
