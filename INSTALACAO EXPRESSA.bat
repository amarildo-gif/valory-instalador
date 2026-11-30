@echo off
rem Instalacao expressa: tudo, menos Sped Contabil, Tesseract OCR, Python, TreeSize e o token A3.
fltmc >nul 2>&1 || (powershell -NoProfile -Command "Start-Process -Verb RunAs -FilePath '%~f0'" & exit /b)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0instalar.ps1" -Expressa
echo.
pause
