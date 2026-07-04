"""Lanzador del Centro de Procesos USPL (modo desarrollo).

Uso:
    python run_app.py              # abre la aplicación
    python run_app.py --run <id>   # ejecuta un proceso individual (interno)
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from app.main import main

if __name__ == "__main__":
    raise SystemExit(main())
