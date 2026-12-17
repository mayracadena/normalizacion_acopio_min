"""Pruebas del cruce de predios bovinos con las zonas de sequía (datos sintéticos)."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

import geopandas as gpd
import openpyxl
import pandas as pd
from shapely.geometry import Point, box

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

import analisis_afectaciones_sequia as aseq  # noqa: E402


def _zonas(ruta: Path) -> Path:
    # Clase 4 en [0,2]x[0,2]; clase 2 en [2,4]x[0,2]; clase 6 superpuesta en [1.5,2.5]x[0,1]
    zonas = gpd.GeoDataFrame(
        {
            "clase": [4, 2, 6],
            "categoria": [aseq.CLASES_SEQUIA[c][0] for c in (4, 2, 6)],
            "color": [aseq.CLASES_SEQUIA[c][1] for c in (4, 2, 6)],
            "banda": ["SWI100"] * 3,
        },
        geometry=[box(0, 0, 2, 2), box(2, 0, 4, 2), box(1.5, 0, 2.5, 1)],
        crs="EPSG:4326",
    )
    shp = ruta / "zonas_sequia_suavizadas.shp"
    zonas.to_file(shp)
    (ruta / "LEEME.txt").write_text("Ejecución: 20261216_prueba\nTerritorio: Todo\n", encoding="utf-8")
    return shp


def _predios(ruta: Path) -> Path:
    filas = [
        # CODIGO_SIT, depto, mpio, x, y, bovinos
        ("10", "TOLIMA", "IBAGUÉ", 0.5, 0.5, 10),        # clase 4
        ("2", "TOLIMA", "IBAGUÉ", 1.8, 0.5, 5),          # solape 4 y 6 → 6
        ("3", "TOLIMA", "ESPINAL", 3.0, 1.5, 0),         # clase 2, sin bovinos
        ("4", "TOLIMA", "ESPINAL", 9.0, 9.0, 7),         # fuera
        ("5", "CÓRDOBA", "MONTERÍA", 2.0, 1.5, 3),       # borde entre 4 y 2 → 4
        ("6", "CÓRDOBA", "LA UNIÓN", 3.5, 0.5, 2),       # clase 2
        ("7", "NARIÑO", "LA UNIÓN", 0.2, 1.9, 4),        # mismo municipio, otro depto: clase 4
    ]
    df = pd.DataFrame(filas, columns=["CODIGO_SIT", "DEPARTAMENTO", "MUNICIPIO", "x", "y", "TOTAL_BOVINOS"])
    df["TOTAL_BUFALINOS"] = 1
    df["TOTAL_ANIMALES_VACUNADOS_AFTOSA"] = df["TOTAL_BOVINOS"]
    df["CICLO_GEOREFERENCIA"] = "C1-2026"
    df["CORREO"] = ["a@b.co", None, None, None, None, None, None]
    gdf = gpd.GeoDataFrame(
        df.drop(columns=["x", "y"]), geometry=[Point(x, y) for x, y in zip(df.x, df.y)], crs="EPSG:4326"
    )
    gpkg = ruta / "georreferenciacion_censo_C1-2026_prueba.gpkg"
    gdf.to_file(gpkg, layer="predios", driver="GPKG")
    return gpkg


class CruceSequia(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        base = Path(cls.tmp.name)
        cls.shp = _zonas(base)
        cls.gpkg = _predios(base)
        cls.salida = base / "salida"

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def _correr(self, **kw):
        return aseq.cruzar_sequia_predios(self.shp, self.gpkg, self.salida, log=lambda m: None, **kw)

    def test_colombia_clase_mas_severa_y_borde(self):
        res = self._correr()
        self.assertEqual(res["predios_ambito"], 7)
        self.assertEqual(res["predios_afectados"], 6)
        det = pd.read_excel(res["excel"], sheet_name=aseq.HOJA_PREDIOS, dtype={"CODIGO_SIT": str})
        clase = dict(zip(det.CODIGO_SIT, det.CLASE_SEQUIA))
        self.assertEqual(clase, {"10": 4, "2": 6, "3": 2, "5": 4, "6": 2, "7": 4})
        self.assertNotIn("4", clase)
        # Orden: departamento, municipio y CODIGO_SIT numérico
        self.assertEqual(det.CODIGO_SIT.tolist(), ["6", "5", "7", "3", "2", "10"])
        libro = openpyxl.load_workbook(res["excel"])
        self.assertIn(aseq.HOJA_DEPTO, libro.sheetnames)
        mpio = pd.read_excel(res["excel"], sheet_name=aseq.HOJA_MPIO)
        # LA UNIÓN aparece dos veces, una por departamento
        self.assertEqual(list(mpio.columns[:2]), ["Departamento", "Municipio"])
        self.assertEqual((mpio["Municipio"] == "LA UNIÓN").sum(), 2)
        self.assertTrue(Path(res["gpkg"]).exists())

    def test_departamento_sin_tildes(self):
        res = self._correr(departamento="cordoba", exportar_gpkg=False)
        self.assertEqual(res["ambito"], "Córdoba")
        self.assertEqual(res["predios_ambito"], 2)
        self.assertEqual(res["predios_afectados"], 2)
        self.assertIsNone(res["gpkg"])
        self.assertIn("Cordoba", Path(res["excel"]).name)
        libro = openpyxl.load_workbook(res["excel"])
        self.assertNotIn(aseq.HOJA_DEPTO, libro.sheetnames)
        self.assertEqual(libro[aseq.HOJA_MPIO]["A1"].value, "Municipio")

    def test_municipios_y_resumen_con_formulas(self):
        res = self._correr(departamento="Tolima", municipios=["ibague", "Espinal"], exportar_gpkg=False)
        self.assertEqual(res["predios_ambito"], 4)
        self.assertEqual(res["predios_afectados"], 3)
        self.assertEqual(res["por_clase"][6], 1)
        libro = openpyxl.load_workbook(res["excel"])
        ws = libro[aseq.HOJA_CATEGORIA]
        self.assertEqual(ws["D3"].value, 4)  # predios del ámbito
        self.assertTrue(str(ws["C5"].value).startswith("=COUNTIFS("))
        valores = openpyxl.load_workbook(res["excel"], data_only=True)[aseq.HOJA_CATEGORIA]
        por_nombre = {valores.cell(r, 2).value: valores.cell(r, 3).value for r in range(5, 11)}
        self.assertEqual(por_nombre[aseq.CLASES_SEQUIA[6][0]], 1)
        self.assertEqual(por_nombre[aseq.CLASES_SEQUIA[2][0]], 1)
        self.assertEqual(valores.cell(11, 3).value, 3)
        # Predios con bovinos > 0: el de Espinal tiene 0
        self.assertEqual(valores.cell(11, 4).value, 2)
        self.assertIn("20261216_prueba", valores["A2"].value)

    def test_errores_de_ambito(self):
        with self.assertRaises(ValueError):
            self._correr(departamento="ANTIOQUIA")
        with self.assertRaises(ValueError):
            self._correr(departamento="TOLIMA", municipios=["MONTERIA"])
        with self.assertRaises(ValueError):
            self._correr(municipios=["IBAGUE"])

    def test_carpeta_como_entrada(self):
        self.assertEqual(aseq.resolver_capa_sequia(self.shp.parent), self.shp)


if __name__ == "__main__":
    unittest.main()
