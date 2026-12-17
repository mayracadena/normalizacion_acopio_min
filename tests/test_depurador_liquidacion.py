"""Pruebas de la regla de periodos traslapados del depurador de liquidacion."""

from __future__ import annotations

import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import depurador_liquidacion as dl  # noqa: E402


class _LogsMudos:
    def info(self, mensaje: str) -> None:
        pass

    def warning(self, mensaje: str) -> None:
        pass


def _revisar(cargas: dict) -> tuple[pd.DataFrame, dl.DepuradorLiquidacion]:
    """`cargas` = {nombre_archivo: 'AAAA-MM-DD HH:MM' o None}."""
    depurador = dl.DepuradorLiquidacion(_LogsMudos(), ruta_historico=Path("."))
    df = pd.DataFrame({dl.COLUMNA_SOURCE: list(cargas)})
    historico = pd.DataFrame(
        {
            dl.COLUMNA_HISTORICO_ARCHIVO: list(cargas),
            dl.COLUMNA_END_FECHA: "",
            dl.COLUMNA_END_HORA: "",
            "_clave_archivo": [n.casefold() for n in cargas],
            "_fecha_hora_carga": [
                pd.Timestamp(f) if f else pd.NaT for f in cargas.values()
            ],
        }
    )
    revision, _ = depurador._construir_revision_archivos(df, historico)
    return revision.set_index("archivo_source"), depurador


def _decision(revision: pd.DataFrame, nombre: str) -> str:
    return revision.at[nombre, "decision"]


ELIMINA = "ELIMINAR - PERIODO CUBIERTO POR CARGA POSTERIOR"


class TestTraslapePeriodos(unittest.TestCase):
    def test_fecha_corrida_un_dia_gana_la_ultima(self):
        viejo = "900273704-50330-000150-LIQUID-2026-10-01-2026-10-31-16_23_26.xlsx"
        nuevo = "900273704-50330-000150-LIQUID-2026-09-30-2026-10-30_CORRECCION-8_47_12.xlsx"
        revision, _ = _revisar({viejo: "2026-11-03 16:28", nuevo: "2026-11-11 08:48"})
        assert _decision(revision, viejo) == ELIMINA
        assert _decision(revision, nuevo) == "CONSERVAR - VERSION UNICA"


    def test_mes_reemplazado_por_quincenas_posteriores(self):
        mes = "901624342-15632-000673-LIQUID-2026-10-01-2026-10-31-12_29_5.xlsx"
        q1 = "901624342-15632-000673-LIQUID-2026-10-01-2026-10-15_CORRECCION-21_23_9.xlsx"
        q2 = "901624342-15632-000673-LIQUID-2026-10-16-2026-10-31_CORRECCION-21_28_10.xlsx"
        revision, _ = _revisar(
            {mes: "2026-11-04 12:31", q1: "2026-11-17 21:25", q2: "2026-11-17 21:30"}
        )
        assert _decision(revision, mes) == ELIMINA
        assert not _decision(revision, q1).startswith("ELIMINAR")
        assert not _decision(revision, q2).startswith("ELIMINAR")


    def test_quincenas_reemplazadas_por_mes_posterior(self):
        q1 = "811034453-05237-00085-LIQUID-2026-10-03-2026-10-16-12_28_28.xlsx"
        q2 = "811034453-05237-00085-LIQUID-2026-10-17-2026-10-30-15_40_24.xlsx"
        mes = "811034453-05237-00085-LIQUID-2026-10-01-2026-10-31_CORRECCION-11_58_46.xlsx"
        revision, _ = _revisar(
            {q1: "2026-10-29 12:29", q2: "2026-11-11 15:42", mes: "2026-11-21 11:59"}
        )
        assert _decision(revision, q1) == ELIMINA
        assert _decision(revision, q2) == ELIMINA
        assert not _decision(revision, mes).startswith("ELIMINAR")


    def test_correccion_corta_cubierta_por_mes_posterior(self):
        corto = "900702724-25843-000434-LIQUID-2026-10-01-2026-10-02_CORRECCION-18_28_24.xlsx"
        mes = "900702724-25843-000434-LIQUID-2026-10-01-2026-10-30_CORRECCION-16_6_59.xlsx"
        revision, _ = _revisar({corto: "2026-11-18 18:29", mes: "2026-11-27 16:08"})
        assert _decision(revision, corto) == ELIMINA


    def test_periodos_contiguos_se_conservan(self):
        a = "900111222-05001-000001-LIQUID-2026-10-01-2026-10-15-10_0_0.xlsx"
        b = "900111222-05001-000001-LIQUID-2026-10-15-2026-10-31-10_0_0.xlsx"
        c = "900111222-05001-000001-LIQUID-2026-09-01-2026-09-30-10_0_0.xlsx"
        revision, depurador = _revisar(
            {c: "2026-10-02 09:00", a: "2026-10-16 09:00", b: "2026-11-01 09:00"}
        )
        assert not any(revision["decision"].str.startswith("ELIMINAR"))
        assert any("contiguos" in aviso for aviso in depurador.advertencias)


    def test_otra_planta_no_se_mezcla(self):
        a = "900111222-05001-000001-LIQUID-2026-10-01-2026-10-31-10_0_0.xlsx"
        b = "900111222-05001-000002-LIQUID-2026-10-01-2026-10-31-11_0_0.xlsx"
        revision, _ = _revisar({a: "2026-11-01 09:00", b: "2026-11-05 09:00"})
        assert not any(revision["decision"].str.startswith("ELIMINAR"))


    def test_sin_fecha_en_historico_no_se_elimina(self):
        a = "900111222-05001-000001-LIQUID-2026-10-01-2026-10-31-10_0_0.xlsx"
        b = "900111222-05001-000001-LIQUID-2026-10-02-2026-10-31-11_0_0.xlsx"
        revision, depurador = _revisar({a: None, b: "2026-11-05 09:00"})
        assert not any(revision["decision"].str.startswith("ELIMINAR"))
        assert any("sin fecha confiable" in aviso for aviso in depurador.advertencias)


    def test_traslape_parcial_grande_advierte_dias_sin_carga(self):
        mes = "901384205-17001-000901-LIQUID-2026-10-01-2026-10-31_CORRECCION-23_4_3.xlsx"
        parte = "901384205-17001-000901-LIQUID-2026-10-15-2026-10-31_CORRECCION-18_19_59.xlsx"
        revision, depurador = _revisar({mes: "2026-11-09 23:07", parte: "2026-12-05 18:22"})
        assert _decision(revision, mes) == ELIMINA
        assert revision.at[mes, "dias_sin_otra_carga"] == "2026-10-01 a 2026-10-14"
        assert any("Revisar traslape parcial" in aviso for aviso in depurador.advertencias)


if __name__ == "__main__":
    unittest.main()
