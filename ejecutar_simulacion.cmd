@echo off
REM Simulacion: muestra las filas nuevas sin modificar el libro destino.
cd /d "%~dp0"
python -m service_report --dry-run %*
pause
