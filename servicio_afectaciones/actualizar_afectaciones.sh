#!/bin/sh
# ---------------------------------------------------------------------------
# Una pasada de actualizacion del tablero de afectaciones.
#
# Solo use este script si TIC ya tiene cron. La forma recomendada es el
# proceso permanente: servicio_afectaciones.sh
#
# Cron, cada 10 minutos:
#   */10 * * * * /ruta/al/sitio/scripts/actualizar_afectaciones.sh
# ---------------------------------------------------------------------------

set -u

AQUI=$(cd "$(dirname "$0")" && pwd)
PYTHON="${PYTHON:-python3}"

exec "$PYTHON" "$AQUI/../actualizar_afectaciones.py"
