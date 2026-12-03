@echo off
setlocal enabledelayedexpansion
cd /d "%USERPROFILE%\Documents\SistemaMedico"

:MENU
cls
echo.
echo ============================================================
echo   GESTOR DE RESPALDOS - SISTEMA MEDICO
echo ============================================================
echo.
echo   [1] Respaldo SEMANAL (Guardar copia local en esta PC)
echo   [2] Respaldo MENSUAL (Crear archivo y subir a GitHub)
echo   [3] Salir
echo.
echo ============================================================
choice /c 123 /n /m "Seleccione una opcion (1, 2 o 3) y presione Enter: "

if errorlevel 3 goto FIN
if errorlevel 2 goto RESPALDO_GIT
if errorlevel 1 goto RESPALDO_LOCAL


:RESPALDO_LOCAL
echo.
echo Iniciando respaldo semanal...
set "CARPETA_RESPALDOS=%USERPROFILE%\Documents\SistemaMedico\Respaldos"
set "ARCHIVO_ORIGEN=SistemaMedico.xlsm"
set "MAX_RESPALDOS=12"

for /f "tokens=2 delims==" %%a in ('wmic OS Get localdatetime /value') do set "dt=%%a"
set "FECHA=!dt:~0,4!-!dt:~4,2!-!dt:~6,2!"
set "ARCHIVO_DESTINO=%CARPETA_RESPALDOS%\SistemaMedico_%FECHA%_semanal.xlsm"

if not exist "%ARCHIVO_ORIGEN%" (
    echo [ERROR] No se encontro SistemaMedico.xlsm en esta carpeta.
    pause
    goto MENU
)

if not exist "%CARPETA_RESPALDOS%" mkdir "%CARPETA_RESPALDOS%"

if exist "~$SistemaMedico.xlsm" (
    echo [ADVERTENCIA] El archivo esta abierto en Excel.
    echo               Cierrelo antes de hacer el respaldo.
    pause
    goto MENU
)

echo Copiando archivo...
copy /Y "%ARCHIVO_ORIGEN%" "%ARCHIVO_DESTINO%" >nul
if errorlevel 1 (
    echo [ERROR] Fallo la copia. Verifique permisos.
    pause
    goto MENU
)

echo [OK] Copia realizada correctamente.
echo Verificando rotacion de respaldos...
set /a CONTADOR=0
for /f "delims=" %%f in ('dir /b /o-d "%CARPETA_RESPALDOS%\SistemaMedico_*_semanal.xlsm" 2^>nul') do (
    set /a CONTADOR+=1
    if !CONTADOR! GTR %MAX_RESPALDOS% (
        echo   Borrando respaldo viejo: %%f
        del /Q "%CARPETA_RESPALDOS%\%%f" >nul 2>&1
    )
)

echo.
echo ============================================================
echo   RESPALDO LOCAL COMPLETADO
echo ============================================================
echo   Archivo generado: SistemaMedico_%FECHA%_semanal.xlsm
echo.
pause
goto MENU


:RESPALDO_GIT
echo.
echo Iniciando respaldo mensual en GitHub...
for /f "tokens=2 delims==" %%a in ('wmic OS Get localdatetime /value') do set "dt=%%a"
set "ANIO=!dt:~0,4!"
set "MES=!dt:~4,2!"

REM Creamos un nombre con el mes, ej: SistemaMedico_2026-12_Mensual.xlsm
set "ARCHIVO_MENSUAL=SistemaMedico_!ANIO!-!MES!_Mensual.xlsm"

if not exist "SistemaMedico.xlsm" (
    echo [ERROR] No se encontro SistemaMedico.xlsm.
    pause
    goto MENU
)

if exist "~$SistemaMedico.xlsm" (
    echo [ADVERTENCIA] El archivo esta abierto en Excel.
    echo               Cierrelo antes de subirlo a GitHub.
    pause
    goto MENU
)

echo [1/3] Creando copia del mes: %ARCHIVO_MENSUAL%...
copy /Y "SistemaMedico.xlsm" "%ARCHIVO_MENSUAL%" >nul

echo [2/3] Guardando cambios en Git...
git add .
git commit -m "Respaldo Mensual - %ARCHIVO_MENSUAL%"
echo.
echo [3/3] Subiendo a GitHub...
git push origin main

echo.
echo ============================================================
echo   RESPALDO EN GITHUB COMPLETADO
echo ============================================================
echo   Archivo subido: %ARCHIVO_MENSUAL%
echo.
pause
goto MENU

:FIN
exit /b 0