"""
Recrea las vistas (materializadas y regulares) usadas en el cruce Fedegan-Liquidacion USP.

Ejecutar cuando se necesite aplicar cambios a las vistas, por ejemplo,
al agregar/quitar filtros de tipo_prov_final.

Uso:
    python aplicar_fedegan_materialized_views.py
"""
from __future__ import annotations

import os
from pathlib import Path

import psycopg2
from dotenv import load_dotenv

ENV_PATH = Path(__file__).with_name(".env")
load_dotenv(ENV_PATH)

SQL_DIR = Path(__file__).parent / "sql"

SCRIPTS = [
    SQL_DIR / "recrear_mv_fedegan_liquidacion_mes_match.sql",
    SQL_DIR / "recrear_mv_fedegan_liquidacion_catalogo_match.sql",
    SQL_DIR / "actualizar_v_comparacion_fedegan_liquidacion.sql",
]


def get_connection():
    requeridas = ["DB_HOST", "DB_PORT", "DB_NAME", "DB_USER", "DB_PASSWORD"]
    faltantes = [v for v in requeridas if not os.getenv(v)]
    if faltantes:
        raise RuntimeError(f"Variables de entorno faltantes: {', '.join(faltantes)}")
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT")),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
    )


def main():
    conn = get_connection()
    conn.autocommit = True
    try:
        with conn.cursor() as cur:
            for script in SCRIPTS:
                print(f"\n--- Ejecutando: {script.name} ---")
                sql = script.read_text(encoding="utf-8")
                cur.execute(sql)
                print(f"    OK: {script.name}")
        print("\n✅ Vistas materializadas recreadas correctamente.")
    except Exception as exc:
        print(f"\n❌ Error: {exc}")
        raise
    finally:
        conn.close()


if __name__ == "__main__":
    main()
