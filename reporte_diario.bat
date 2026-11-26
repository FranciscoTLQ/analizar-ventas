@echo off
REM Corre los dos reportes. Se puede hacer doble clic o programarlo en Windows.
cd /d "%~dp0"
python scripts\reporte_automatico.py %*
