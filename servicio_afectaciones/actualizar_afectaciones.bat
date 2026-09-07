@echo off
REM ---------------------------------------------------------------------------
REM Una pasada de actualizacion del tablero de afectaciones.
REM
REM Solo use este .bat si TIC ya tiene el Programador de tareas y prefiere
REM invocarlo cada 10 minutos. La forma recomendada es el proceso permanente:
REM   servicio_afectaciones.bat
REM
REM Si "python" no esta en el PATH, ponga la ruta completa abajo.
REM ---------------------------------------------------------------------------

setlocal
set "AQUI=%~dp0"
set "PYTHON=python"

"%PYTHON%" "%AQUI%..\actualizar_afectaciones.py"
endlocal & exit /b %ERRORLEVEL%
