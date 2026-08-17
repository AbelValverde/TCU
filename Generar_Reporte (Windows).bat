@echo off
REM Doble clic para abrir la aplicacion (requiere Python instalado)
cd /d "%~dp0"
pythonw reporte_app.py
if errorlevel 1 python reporte_app.py
