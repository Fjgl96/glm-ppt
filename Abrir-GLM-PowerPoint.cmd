@echo off
rem Abre PowerPoint con el panel de Yupana (arranca el servidor si no esta corriendo).
rem La key puede venir de la configuracion de Yupana para Excel: no hace falta un .env propio.
rem Si esta carpeta esta junto a glm-excel, arranca Yupana completo: Excel, Word y PowerPoint en un solo
rem proceso y una sola ventana. Si no, o si Yupana ya corre sin PowerPoint, arranca solo el servidor de PowerPoint.
rem Solo carga el complemento cuando el servidor de PowerPoint responde de verdad (/api/salud), no con solo ver
rem el puerto ocupado.
cd /d "%~dp0"
call :salud
if not errorlevel 1 goto abrir
netstat -ano | findstr /R /C:":3011 .*LISTENING" >nul
if not errorlevel 1 goto ocupado
if not exist "..\glm-excel\yupana.mjs" goto solo
netstat -ano | findstr /R /C:":3000 .*LISTENING" >nul
if not errorlevel 1 goto solo
start "Yupana" /d "%~dp0..\glm-excel" cmd /k node yupana.mjs
goto esperar
:solo
start "Yupana PowerPoint" cmd /k npm start
:esperar
for /l %%i in (1,1,30) do (
  call :salud
  if not errorlevel 1 goto abrir
  timeout /t 1 /nobreak >nul
)
echo.
echo El servidor de PowerPoint no respondio en 30 segundos. Revisa la ventana "Yupana" o "Yupana PowerPoint":
echo ahi esta el motivo (por ejemplo, falta la key o el certificado).
pause
exit /b 1
:ocupado
echo.
echo El puerto 3011 esta ocupado por otro programa que no es Yupana para PowerPoint.
echo Cierralo y vuelve a abrir este acceso directo.
pause
exit /b 1
:abrir
rem Cache propia: la cache normal de npm da "Lock compromised" en esta maquina.
set "npm_config_cache=%LOCALAPPDATA%\npm-cache-glm"
call npx --yes office-addin-dev-settings sideload manifest.xml desktop
exit /b 0
:salud
curl.exe -s --ssl-no-revoke --max-time 2 https://localhost:3011/api/salud 2>nul | findstr /C:"\"app\":\"glm-ppt\"" >nul
exit /b %errorlevel%
