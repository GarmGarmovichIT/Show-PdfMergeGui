@echo off
chcp 65001 > nul
cd /d "%~dp0"

:: Запуск PowerShell с обходом политики безопасности
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "for PDF.ps1"

:: Пауза нужна, чтобы окно не закрывалось, если в скрипте произошла ошибка
pause