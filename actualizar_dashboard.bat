@echo off
title Actualizando Dashboard de Proyectos...
echo.
echo  =========================================
echo    Actualizando Dashboard de Proyectos
echo  =========================================
echo.
python "%~dp0actualizar_dashboard.py"
if %errorlevel% neq 0 (
    echo.
    echo  ERROR: Asegurate de tener Python instalado.
    echo  Descarga Python desde: https://www.python.org
    pause
)
