@echo off
rem Abre a tela do instalador Valory (pede administrador).
rem conhost --headless: o PowerShell roda sem janela preta (o Terminal do Windows 11 ignora o -WindowStyle Hidden).
fltmc >nul 2>&1 || (powershell -NoProfile -Command "Start-Process -Verb RunAs -FilePath '%~f0'" & exit /b)
start "" conhost.exe --headless powershell -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0instalador.ps1"
