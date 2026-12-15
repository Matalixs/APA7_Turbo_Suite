@echo off
setlocal EnableExtensions
chcp 65001 >nul

echo ============================================================================
echo   APA7 TURBO SUITE - Formateador Multi-Nucleo Normas APA 7.a Edicion
echo ============================================================================

set "BASE_DIR=%~dp0"
set "PY_CMD="

where python >nul 2>nul
if %errorlevel%==0 (
    set "PY_CMD=python"
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        set "PY_CMD=py -3"
    )
)

if "%PY_CMD%"=="" (
    echo [ERROR] No se encontro Python en el sistema. Instala Python 3.10+ e intentalo de nuevo.
    pause
    exit /b 1
)

:: Autochequeo rapido de dependencias (lxml, psutil, python-docx)
%PY_CMD% -c "import lxml, psutil, docx" >nul 2>nul
if not %errorlevel%==0 (
    echo [AUTOCHECK] Faltan paquetes ^(lxml/psutil/python-docx^). Intentando instalacion automatica...
    if exist "%BASE_DIR%requirements.txt" (
        %PY_CMD% -m pip install -r "%BASE_DIR%requirements.txt"
    ) else (
        %PY_CMD% -m pip install lxml psutil python-docx
    )
    %PY_CMD% -c "import lxml, psutil" >nul 2>nul
    if not %errorlevel%==0 (
        echo [AVISO] Sin conexion o sin permisos para instalar paquetes.
        echo [AVISO] Activando modo de respaldo estandar de Python ^(sin detener ejecucion^)...
    ) else (
        echo [AUTOCHECK] Dependencias instaladas correctamente.
    )
)

if "%~1"=="" (
    echo [MODO CARPETAS] Buscando documentos en trabajos_entrada\ ^(portada opcional en caratula_entrada\^)...
    dir /b "%BASE_DIR%trabajos_entrada\*.docx" >nul 2>nul
    if errorlevel 1 (
        echo.
        echo [AVISO] La carpeta trabajos_entrada\ esta vacia.
        echo Coloca tus archivos .docx en trabajos_entrada\ antes de ejecutar Formatear_APA7.bat
        echo ^(o arrastra tus archivos .docx directamente encima de este lanzador^).
        echo Nota: Este lanzador solo aplica formato APA 7 a .docx existentes; no redacta textos desde insumos\.
        echo.
        pause
        exit /b 0
    )
    %PY_CMD% "%BASE_DIR%apa7_turbo_engine.py"
) else (
    %PY_CMD% "%BASE_DIR%apa7_turbo_engine.py" %*
)

echo.
pause
exit /b %errorlevel%
