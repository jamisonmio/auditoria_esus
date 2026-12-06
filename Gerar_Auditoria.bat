@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==============================================
echo   AUDITORIA DE VISITAS DOMICILIARES - e-SUS
echo ==============================================
echo.
echo  Enter         = mes anterior
echo  2026-11       = um mes especifico
echo  TUDO          = todo o historico
echo.
set "MES="
set /p MES=Digite sua opcao: 

if "%MES%"=="" goto padrao
if /i "%MES%"=="TUDO" goto tudo
python agente_auditoria.py --mes %MES%
goto fim

:padrao
python agente_auditoria.py
goto fim

:tudo
python agente_auditoria.py --tudo

:fim
echo.
start "" "relatorios"
pause
