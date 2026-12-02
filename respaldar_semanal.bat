@echo off
setlocal enabledelayedexpansion

REM ============================================================
REM  RESPALDO SEMANAL - Sistema Medico
REM  Copia el .xlsm a la carpeta de Respaldos con la fecha
REM  Mantiene los ultimos 12 respaldos y borra los mas viejos
REM ============================================================

REM --- CONFIGURACION ---
set "CARPETA_SISTEMA=C:\SistemaMedico"
set "CARPETA_RESPALDOS=C:\SistemaMedico\Respaldos"
set "ARCHIVO_ORIGEN=%CARPETA_SISTEMA%\SistemaMedico.xlsm"
set "MAX_RESPALDOS=12"

REM --- FECHA DE HOY ---
for /f "tokens=2 delims==" %%a in ('wmic OS Get localdatetime /value') do set "dt=%%a"
set "FECHA=!dt:~0,4!-!dt:~4,2!-!dt:~6,2!"

REM --- NOMBRE DEL RESPALDO ---
set "ARCHIVO_DESTINO=%CARPETA_RESPALDOS%\SistemaMedico_%FECHA%_semanal.xlsm"

echo.
echo ============================================================
echo   RESPALDO SEMANAL - SISTEMA MEDICO
echo ============================================================
echo.

REM --- VERIFICAR QUE EXISTE EL ARCHIVO ORIGEN ---
if not exist "%ARCHIVO_ORIGEN%" (
    echo [ERROR] No se encontro el archivo:
    echo         %ARCHIVO_ORIGEN%
    echo.
    echo Verifique que el archivo SistemaMedico.xlsm este en:
    echo         %CARPETA_SISTEMA%
    echo.
    pause
    exit /b 1
)

REM --- CREAR CARPETA DE RESPALDOS SI NO EXISTE ---
if not exist "%CARPETA_RESPALDOS%" (
    mkdir "%CARPETA_RESPALDOS%"
    echo [INFO] Carpeta de respaldos creada:
    echo        %CARPETA_RESPALDOS%
    echo.
)

REM --- VERIFICAR QUE EXCEL NO TENGA EL ARCHIVO ABIERTO ---
if exist "%CARPETA_SISTEMA%\~$SistemaMedico.xlsm" (
    echo [ADVERTENCIA] El archivo parece estar abierto en Excel.
    echo.
    echo Cierre Excel antes de ejecutar el respaldo para evitar
    echo copiar un archivo a medio guardar.
    echo.
    pause
    exit /b 1
)

REM --- COPIAR ---
echo Copiando archivo...
echo   Origen:  %ARCHIVO_ORIGEN%
echo   Destino: %ARCHIVO_DESTINO%
echo.

copy /Y "%ARCHIVO_ORIGEN%" "%ARCHIVO_DESTINO%" >nul
if errorlevel 1 (
    echo [ERROR] Fallo la copia del archivo.
    echo         Verifique permisos y espacio en disco.
    echo.
    pause
    exit /b 1
)

echo [OK] Copia realizada correctamente.
echo.

REM --- ROTACION: MANTENER SOLO LOS ULTIMOS 12 RESPALDOS ---
echo Verificando rotacion de respaldos...

set /a CONTADOR=0
for /f "delims=" %%f in ('dir /b /o-d "%CARPETA_RESPALDOS%\SistemaMedico_*_semanal.xlsm" 2^>nul') do (
    set /a CONTADOR+=1
    if !CONTADOR! GTR %MAX_RESPALDOS% (
        echo   Borrando respaldo viejo: %%f
        del /Q "%CARPETA_RESPALDOS%\%%f" >nul 2>&1
    )
)

REM --- RESUMEN FINAL ---
echo.
echo ============================================================
echo   RESPALDO COMPLETADO
echo ============================================================
echo.
echo   Fecha del respaldo:  %FECHA%
echo   Archivo generado:    SistemaMedico_%FECHA%_semanal.xlsm
echo   Ubicacion:           %CARPETA_RESPALDOS%
echo.

set /a TOTAL=0
for /f "delims=" %%f in ('dir /b "%CARPETA_RESPALDOS%\SistemaMedico_*_semanal.xlsm" 2^>nul') do set /a TOTAL+=1
echo   Respaldos disponibles: %TOTAL% de %MAX_RESPALDOS% maximo
echo.
echo ============================================================
echo.

REM --- PREGUNTAR SI ABRIR LA CARPETA ---
set /p ABRIR="Desea abrir la carpeta de respaldos? (S/N): "
if /i "!ABRIR!"=="S" start "" "%CARPETA_RESPALDOS%"

endlocal
exit /b 0