#!/bin/sh
# ---------------------------------------------------------------------------
# Servicio de actualizacion del tablero de afectaciones.
#
# Deja Python corriendo: consulta Kobo cada 10 minutos, elimina datos
# personales y reescribe app/static/datos/afectaciones.json.
#
# Asi lo arranca TIC (Linux):
#   1. Instalar Python 3 (python3).
#   2. Dejar este script como servicio systemd, supervisor o nohup.
#
# Ejemplo con systemd: ExecStart=/ruta/al/sitio/scripts/servicio_afectaciones.sh
# Ejemplo rapido:     nohup /ruta/al/sitio/scripts/servicio_afectaciones.sh &
#
# Si python3 no esta en el PATH, exportar PYTHON=/ruta/a/python3.
# No requiere PostgreSQL, ni pip, ni archivos de configuracion.
# ---------------------------------------------------------------------------

set -u

AQUI=$(cd "$(dirname "$0")" && pwd)
PYTHON="${PYTHON:-python3}"

exec "$PYTHON" "$AQUI/../actualizar_afectaciones.py" --cada 600
