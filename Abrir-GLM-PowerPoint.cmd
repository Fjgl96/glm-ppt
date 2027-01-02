@echo off
rem Abre PowerPoint con el panel de Yupana (arranca el servidor si no esta corriendo).
rem La key puede venir del .env de glm-excel: no hace falta un .env propio.
rem Si esta carpeta esta junto a glm-excel, arranca Yupana completo: Excel, Word y PowerPoint en un solo
rem proceso y una sola ventana. Si no, o si Yupana ya corre sin PowerPoint, arranca solo el servidor de PowerPoint.
cd /d "%~dp0"
netstat -ano | findstr /R /C:":3011 .*LISTENING" >nul
if not errorlevel 1 goto abrir
if not exist "..\glm-excel\yupana.mjs" goto solo
netstat -ano | findstr /R /C:":3000 .*LISTENING" >nul
if not errorlevel 1 goto solo
start "Yupana" /d "%~dp0..\glm-excel" cmd /k node yupana.mjs
goto esperar
:solo
start "Yupana PowerPoint" cmd /k npm start
:esperar
timeout /t 3 /nobreak >nul
:abrir
rem Cache propia: la cache normal de npm da "Lock compromised" en esta maquina.
set "npm_config_cache=%LOCALAPPDATA%\npm-cache-glm"
call npx --yes office-addin-dev-settings sideload manifest.xml desktop
