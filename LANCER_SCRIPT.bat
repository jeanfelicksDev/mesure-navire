@echo off
chcp 65001 > nul
echo =====================================================
echo    MISE A JOUR EXCEL DEPUIS OUTLOOK
echo =====================================================
echo.
powershell -ExecutionPolicy Bypass -WindowStyle Normal -File "%~dp0outlook_to_excel.ps1"
