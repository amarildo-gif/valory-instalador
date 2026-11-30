@echo off
rem Limpeza do computador (Valory), feita a partir do "Limpeza Amarildo.bat".
rem Roda sozinha a cada 3 dias (tarefa "Valory - Limpeza do computador", com /auto) e pelo
rem atalho "Limpeza do computador" na Area de Trabalho. Apaga so arquivos temporarios.
rem Diferencas do original: nao fecha o Explorer (rodando sozinha, fecharia a barra de tarefas
rem de quem esta trabalhando) e so pausa no fim quando aberta pelo atalho.
fltmc >nul 2>&1 || (powershell -NoProfile -Command "Start-Process -Verb RunAs -FilePath '%~f0'" & exit /b)
title Limpeza do Windows
color 0A

echo ==========================================
echo        LIMPEZA AUTOMATICA DO WINDOWS
echo ==========================================

echo.
echo Limpando pasta de arquivos recentes (exceto fixados)...
for %%i in ("%AppData%\Microsoft\Windows\Recent\*") do (
    if /I not "%%~nxi"=="AutomaticDestinations" if /I not "%%~nxi"=="CustomDestinations" (
        del /q /f "%%i" >nul 2>&1
    )
)
for /d %%i in ("%AppData%\Microsoft\Windows\Recent\*") do (
    if /I not "%%~nxi"=="AutomaticDestinations" if /I not "%%~nxi"=="CustomDestinations" (
        rd /s /q "%%i" >nul 2>&1
    )
)

echo.
echo Limpando %%TEMP%%...
del /q /f /s "%temp%\*" >nul 2>&1
for /d %%x in ("%temp%\*") do rd /s /q "%%x" >nul 2>&1

echo.
echo Limpando C:\Windows\Temp...
del /q /f /s "C:\Windows\Temp\*" >nul 2>&1
for /d %%x in ("C:\Windows\Temp\*") do rd /s /q "%%x" >nul 2>&1

echo.
echo Limpando C:\Windows\Prefetch...
del /q /f /s "C:\Windows\Prefetch\*" >nul 2>&1
for /d %%x in ("C:\Windows\Prefetch\*") do rd /s /q "%%x" >nul 2>&1

echo.
echo ==========================================
echo        LIMPEZA CONCLUIDA COM SUCESSO!
echo ==========================================
echo.
if /i not "%~1"=="/auto" pause
exit