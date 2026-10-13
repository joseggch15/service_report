@echo off
REM Carga real con Excel (COM): crea respaldo y agrega las filas nuevas al destino.
cd /d "%~dp0"
python -m service_report --engine com %*
pause
