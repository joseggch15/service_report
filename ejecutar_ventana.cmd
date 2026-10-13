@echo off
REM Abre la ventana (interfaz grafica) del cargador de formularios.
cd /d "%~dp0"
start "" pythonw -m service_report --gui
