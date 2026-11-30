@echo off
rem Preparar Windows (Valory) pelo pen drive. Usar SO na configuracao inicial de um Windows novo:
rem na tela de rede, Shift+F10 (ou Fn+Shift+F10) abre a janela preta; digite D:\instalador-pcs\preparar (troque D: pela letra do pen drive).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0preparar.ps1"
