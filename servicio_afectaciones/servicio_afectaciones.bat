@echo off
REM ---------------------------------------------------------------------------
REM Servicio de actualizacion del tablero de afectaciones.
REM
REM Deja Python corriendo: consulta Kobo cada 10 minutos, elimina datos
REM personales y reescribe ..\datos\afectaciones.json.
REM
REM Asi lo arranca TIC (Windows):
REM   1. Instalar Python 3 y marcar "Add python.exe to PATH".
REM   2. Dejar este .bat como servicio (NSSM, el Administrador de servicios
REM      o una tarea que se ejecute al arrancar y no termine).
REM
REM Si "python" no esta en el PATH, ponga la ruta completa abajo.
REM No requiere PostgreSQL, ni pip, ni archivos de configuracion.
REM ---------------------------------------------------------------------------

setlocal
set "AQUI=%~dp0"
set "PYTHON=python"

"%PYTHON%" "%AQUI%..\actualizar_afectaciones.py" --cada 600
endlocal & exit /b %ERRORLEVEL%
