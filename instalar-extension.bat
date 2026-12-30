@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Instalador - Control cierre de Proyectos (EPC Peru)

set "SRC=%~dp0extension"
set "DEST=%LOCALAPPDATA%\Aut-Super\extension"
set "IS_UPDATE=0"

echo.
echo ============================================================
echo   Control cierre de Proyectos - EPC Peru (Instalador local)
echo ============================================================
echo.

if not exist "%SRC%\manifest.json" (
  echo [ERROR] No se encontro la carpeta "extension\manifest.json".
  echo.
  echo Si abriste este archivo directo desde el ZIP, primero haz
  echo clic derecho en el ZIP -^> "Extraer todo..." y vuelve a ejecutarlo.
  echo.
  pause
  exit /b 1
)

if exist "%DEST%\manifest.json" set "IS_UPDATE=1"

if not exist "%DEST%" mkdir "%DEST%" >nul 2>&1

where robocopy >nul 2>&1
if %ERRORLEVEL% EQU 0 (
  robocopy "%SRC%" "%DEST%" /MIR /NFL /NDL /NJH /NJS /NC /NS >nul
  if errorlevel 8 (
    echo [ERROR] No se pudieron copiar los archivos a:
    echo   %DEST%
    echo.
    pause
    exit /b 1
  )
) else (
  xcopy "%SRC%\*" "%DEST%\" /E /I /Y /Q >nul
  if errorlevel 1 (
    echo [ERROR] No se pudieron copiar los archivos a:
    echo   %DEST%
    echo.
    pause
    exit /b 1
  )
)

rem Copia la ruta exacta al portapapeles sin salto de linea
<nul set /p="%DEST%" | clip

set "CHROME="
if exist "%ProgramFiles%\Google\Chrome\Application\chrome.exe" set "CHROME=%ProgramFiles%\Google\Chrome\Application\chrome.exe"
if not defined CHROME if exist "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe" set "CHROME=%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"
if not defined CHROME if exist "%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe" set "CHROME=%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"

if defined CHROME (
  start "" "%CHROME%" "chrome://extensions"
) else (
  start "" chrome "chrome://extensions" >nul 2>&1
)

echo [OK] Extension copiada a ruta fija segura:
echo      %DEST%
echo [OK] Ruta copiada al portapapeles (lista para Ctrl+V).
echo.

if "%IS_UPDATE%"=="1" (
  echo --- ACTUALIZACION LISTA ---
  echo 1. En la ventana de Chrome ^(chrome://extensions^) pulsa el icono
  echo    de recargar ^(circulo con flecha^) en "Control cierre de Proyectos".
  echo 2. Recarga tus pestanas abiertas de iinvision y OneDrive ^(F5^).
) else (
  echo --- PRIMERA INSTALACION ^(3 pasos rapidos^) ---
  echo 1. En Chrome ^(chrome://extensions^) activa "Modo de desarrollador" ^(arriba a la derecha^).
  echo 2. Haz clic en "Cargar descomprimida".
  echo 3. En la barra de ruta presiona Ctrl+V, Enter y "Seleccionar carpeta".
  echo.
  echo Nota: Ya puedes borrar la carpeta de Descargas si quieres;
  echo la extension vive en %%LOCALAPPDATA%%\Aut-Super\extension.
  echo Para futuras versiones solo vuelve a ejecutar este archivo.
)

echo.
pause
endlocal
