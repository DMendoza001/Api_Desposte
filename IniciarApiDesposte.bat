@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul
title API DESPOSTE - Servidor .NET
color 0A
echo ========================================
echo   INICIANDO API DESPOSTE
echo ========================================
echo.

rem Ruta relativa a este .bat: funciona en cualquier PC / usuario
cd /d "%~dp0ApiDesposte"
if errorlevel 1 (
    echo [ERROR] No se encontro la carpeta ApiDesposte junto a este archivo.
    pause
    exit /b 1
)

rem Secretos: se leen de variables de entorno (nunca se escriben aqui)
if "%ConnectionStrings__SqlDesposte%"=="" (
    echo [AVISO] Falta la variable de entorno ConnectionStrings__SqlDesposte.
    echo         Los dashboards con fuente SQL Server no cargaran datos.
    echo.
)
if "%AdminConfig__Pin%"=="" (
    echo [AVISO] Falta la variable de entorno AdminConfig__Pin.
    echo.
)

rem Program.cs escucha en los puertos 8080 y 5000 (los que esten libres)
echo Servidor iniciado en: http://%COMPUTERNAME%:8080
echo Alternativo:          http://%COMPUTERNAME%:5000
echo.
echo Comparte la URL del puerto 8080 con los usuarios
echo (revisa abajo los puertos que realmente quedaron en escucha)
echo.
echo ========================================
echo Presiona CTRL+C para DETENER el servidor
echo ========================================
echo.

set ASPNETCORE_ENVIRONMENT=Production
dotnet run --no-launch-profile

pause
