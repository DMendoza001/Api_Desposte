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

rem En Production, Program.cs escucha solo en el puerto 8080
echo Servidor iniciado en: http://%COMPUTERNAME%:8080
echo.
echo Comparte esta URL con los usuarios
echo.
echo ========================================
echo Presiona CTRL+C para DETENER el servidor
echo ========================================
echo.

set ASPNETCORE_ENVIRONMENT=Production
dotnet run --no-launch-profile

pause
