@echo off
title Laudo Tecnico ^| Servicos de TI
color 0F
mode con: cols=80 lines=34 >nul 2>&1
cls
echo.
echo   ================================================================
echo     LAUDO TECNICO  ^|  Servicos de TI
echo     Verificacao de Conformidade do Equipamento
echo   ================================================================
echo.
echo     [INFO ] Preparando ambiente de verificacao...
echo     [INFO ] Uma solicitacao de autorizacao do Windows sera exibida.
echo.
powershell -ExecutionPolicy Bypass -NoProfile -File "%~dp0Criar_Laudo_Tecnico.ps1"
echo.
echo     Esta janela pode ser fechada.
timeout /t 5 >nul
