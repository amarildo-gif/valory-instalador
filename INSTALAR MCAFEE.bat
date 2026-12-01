@echo off
rem Instala a McAfee da assinatura paga (conta do Gregorio). Se houver outra McAfee (de fabrica, vencida),
rem tira ela antes: nesse caso reinicie e abra este arquivo de novo. Pede administrador.
fltmc >nul 2>&1 || (powershell -NoProfile -Command "Start-Process -Verb RunAs -FilePath '%~f0'" & exit /b)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0instalar-mcafee.ps1"
echo.
pause
