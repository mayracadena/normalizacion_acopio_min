# -*- coding: utf-8 -*-
"""Cruce de puntos con un geopaquete catastral pequeño. No abre la base nacional."""

from __future__ import annotations

import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import polars as pl

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

import cruce_catastro as cruce  # noqa: E402


def _catastro(ruta: Path) -> None:
    import geopandas as gpd
    from shapely.geometry import box

    grande = box(-74.2, 4.5, -74.0, 4.7)
    chico = box(-74.15, 4.55, -74.05, 4.65)
    lejos = box(-75.0, 6.0, -74.8, 6.2)
    dominio = box(-76.0, 3.0, -75.8, 3.2)
    filas = [
        {
            "codigo": "AAA",
            "numero_predial": "NP-AAA",
            "departamento": "CUNDINAMARCA",
            "municipio": "FUNZA",
            "area_terreno": 100.0,
            "area_digital_gestor": 90.0,
            "tipo_derecho": "Dominio",
            "nombre_gestor": "G-AAA",
            "geometry": grande,
        },
        {
            "codigo": "BBB",
            "numero_predial": "NP-BBB",
            "departamento": "BOGOTA",
            "municipio": "BOGOTA",
            "area_terreno": 10.0,
            "area_digital_gestor": 8.0,
            "tipo_derecho": "Dominio",
            "nombre_gestor": "G-BBB",
            "geometry": chico,
        },
        {
            "codigo": "CCC",
            "numero_predial": "NP-CCC",
            "departamento": "ANTIOQUIA",
            "municipio": "MEDELLIN",
            "area_terreno": 50.0,
            "area_digital_gestor": 50.0,
            "tipo_derecho": "Dominio",
            "nombre_gestor": "G-CCC",
            "geometry": lejos,
        },
        {
            "codigo": "DDD",
            "numero_predial": "NP-DDD",
            "departamento": "HUILA",
            "municipio": "NEIVA",
            "area_terreno": 40.0,
            "area_digital_gestor": 40.0,
            "tipo_derecho": "Poseedor",
            "nombre_gestor": "POSEEDOR SA",
            "geometry": dominio,
        },
        {
            "codigo": "DDD",
            "numero_predial": "NP-DDD",
            "departamento": "HUILA",
            "municipio": "NEIVA",
            "area_terreno": 40.0,
            "area_digital_gestor": 40.0,
            "tipo_derecho": "Dominio pleno",
            "nombre_gestor": "DOMINIO SA",
            "geometry": dominio,
        },
    ]
    gpd.GeoDataFrame(filas, crs="EPSG:4326").to_file(ruta, driver="GPKG")


def _puntos(ruta: Path) -> None:
    pl.DataFrame(
        {
            "CODIGO_SIT": ["001", "002", "003", "004", "005", "006", "007", "008", "009"],
            "LATITUD": [4.60, 4.52, 4.60, 1.0, None, 0.0, 3.1, 4.60, 6.1],
            "LONGITUD": [-74.10, -74.18, -74.10, -70.0, None, 0.0, -75.9, -74.19, -75.0],
            "departamento": ["ANTIOQUIA"] * 9,
            "VEREDA": ["EL ROSAL"] * 9,
        }
    ).write_parquet(ruta)


class CruceCatastroTest(unittest.TestCase):
    def setUp(self) -> None:
        self.temporal = tempfile.TemporaryDirectory()
        self.carpeta = Path(self.temporal.name)
        self.catastro = self.carpeta / "catastro.gpkg"
        self.puntos = self.carpeta / "puntos.parquet"
        _catastro(self.catastro)
        _puntos(self.puntos)

    def tearDown(self) -> None:
        self.temporal.cleanup()

    def _cruzar(self, formato: str = "parquet") -> pl.DataFrame:
        destino = self.carpeta / "salida"
        cruce.cruzar(
            self.puntos,
            self.catastro,
            columnas_puntos=["LATITUD", "LONGITUD", "departamento", "VEREDA"],
            columnas_catastro=["departamento", "nombre_gestor", "area_terreno", "tipo_derecho"],
            salida=destino,
            formato=formato,
            momento=datetime(2026, 11, 18, 8, 30, 0),
        )
        archivo = destino / f"cruce_catastro_20261118_083000.{formato}"
        if formato == "parquet":
            return pl.read_parquet(archivo)
        return pl.read_csv(archivo, separator=";", decimal_comma=True)

    def test_un_punto_un_poligono_y_varios_puntos_en_el_mismo(self) -> None:
        marco = self._cruzar()
        self.assertEqual(marco.height, 9)
        self.assertEqual(marco["CODIGO_SIT"].to_list()[0], "001")
        por_sit = {fila["CODIGO_SIT"]: fila for fila in marco.iter_rows(named=True)}

        self.assertEqual(por_sit["001"]["codigo_catastral"], "BBB")
        self.assertEqual(por_sit["003"]["codigo_catastral"], "BBB")
        self.assertEqual(
            por_sit["001"]["NOTA_CRUCE"],
            "se eligio el de menor area entre 2 poligonos",
        )
        self.assertEqual(por_sit["001"]["departamento__catastro"], "BOGOTA")
        self.assertEqual(por_sit["001"]["area_terreno"], 10.0)
        self.assertEqual(por_sit["001"]["departamento"], "ANTIOQUIA")

        self.assertEqual(por_sit["002"]["codigo_catastral"], "AAA")
        self.assertEqual(por_sit["008"]["codigo_catastral"], "AAA")
        self.assertEqual(por_sit["002"]["NOTA_CRUCE"], "un poligono")
        self.assertEqual(por_sit["008"]["NOTA_CRUCE"], "un poligono")
        self.assertEqual(por_sit["002"]["nombre_gestor"], "G-AAA")

        self.assertEqual(por_sit["009"]["codigo_catastral"], "CCC")
        self.assertEqual(por_sit["009"]["NOTA_CRUCE"], "un poligono")

        self.assertIsNone(por_sit["004"]["codigo_catastral"])
        self.assertEqual(por_sit["004"]["NOTA_CRUCE"], "sin poligono")
        self.assertEqual(por_sit["005"]["NOTA_CRUCE"], "sin coordenada")
        self.assertEqual(por_sit["006"]["NOTA_CRUCE"], "sin coordenada")
        self.assertIsNone(por_sit["005"]["codigo_catastral"])

        self.assertEqual(por_sit["007"]["codigo_catastral"], "DDD")
        self.assertEqual(por_sit["007"]["nombre_gestor"], "DOMINIO SA")
        self.assertEqual(por_sit["007"]["tipo_derecho"], "Dominio pleno")
        self.assertEqual(por_sit["007"]["NOTA_CRUCE"], "un poligono")

        self.assertIn("departamento__catastro", marco.columns)
        self.assertEqual(marco.columns[0], "CODIGO_SIT")
        self.assertEqual(marco.columns[1], "codigo_catastral")

    def test_codigo_sit_sigue_siendo_texto_en_excel_y_csv(self) -> None:
        destino = self.carpeta / "salida"
        cruce.cruzar(
            self.puntos,
            self.catastro,
            columnas_puntos=["departamento"],
            columnas_catastro=["nombre_gestor"],
            salida=destino,
            formato="xlsx",
            momento=datetime(2026, 11, 18, 9, 0, 0),
        )
        libro = destino / "cruce_catastro_20261118_090000.xlsx"
        from openpyxl import load_workbook

        hoja = load_workbook(libro).active
        encabezados = [celda.value for celda in hoja[1]]
        columna_sit = encabezados.index("CODIGO_SIT") + 1
        columna_codigo = encabezados.index("codigo_catastral") + 1
        self.assertEqual(hoja.cell(2, columna_sit).value, "001")
        self.assertEqual(hoja.cell(2, columna_sit).number_format, "@")
        self.assertEqual(hoja.cell(2, columna_codigo).number_format, "@")

        archivo = self.carpeta / "salida" / "cruce_catastro_20261118_083000.csv"
        cruce.cruzar(
            self.puntos,
            self.catastro,
            columnas_puntos=["LATITUD", "LONGITUD", "departamento", "VEREDA"],
            columnas_catastro=["departamento", "nombre_gestor", "area_terreno", "tipo_derecho"],
            salida=self.carpeta / "salida",
            formato="csv",
            momento=datetime(2026, 11, 18, 8, 30, 0),
        )
        primera = archivo.read_text(encoding="utf-8-sig").splitlines()[1]
        self.assertTrue(primera.startswith("001;"), primera)
        marco = pl.read_csv(
            archivo,
            separator=";",
            decimal_comma=True,
            schema_overrides={"CODIGO_SIT": pl.Utf8, "codigo_catastral": pl.Utf8},
        )
        self.assertEqual(marco["CODIGO_SIT"][0], "001")
        self.assertEqual(marco.filter(pl.col("CODIGO_SIT") == "001")["codigo_catastral"][0], "BBB")

    def test_sin_campo_codigo_usa_el_numero_predial(self) -> None:
        import geopandas as gpd
        from shapely.geometry import box

        ruta = self.carpeta / "solo_predial.gpkg"
        gpd.GeoDataFrame(
            {
                "numero_predial": ["123456789012345678901234567890"],
                "departamento": ["HUILA"],
            },
            geometry=[box(-73.0, 2.0, -72.8, 2.2)],
            crs="EPSG:4326",
        ).to_file(ruta, driver="GPKG")
        puntos = self.carpeta / "un_punto.parquet"
        pl.DataFrame(
            {"CODIGO_SIT": ["010"], "LATITUD": [2.1], "LONGITUD": [-72.9]}
        ).write_parquet(puntos)
        cruce.cruzar(
            puntos,
            ruta,
            columnas_puntos=["LATITUD"],
            columnas_catastro=["departamento"],
            salida=self.carpeta / "predial",
            formato="parquet",
            momento=datetime(2026, 11, 18, 10, 0, 0),
        )
        marco = pl.read_parquet(self.carpeta / "predial" / "cruce_catastro_20261118_100000.parquet")
        self.assertEqual(marco["CODIGO_SIT"][0], "010")
        self.assertEqual(marco["codigo_catastral"][0], "123456789012345678901234567890")
        self.assertEqual(marco["NOTA_CRUCE"][0], "un poligono")

    def test_esquema_marca_defectos_y_exige_codigo_sit(self) -> None:
        esquema = cruce.esquema_fuentes(self.puntos, self.catastro)
        self.assertEqual(esquema["filas_puntos"], 9)
        self.assertEqual(esquema["codigo_sit"], "CODIGO_SIT")
        puntos = {item["nombre"]: item["defecto"] for item in esquema["columnas_puntos"]}
        catastro = {item["nombre"]: item["defecto"] for item in esquema["columnas_catastro"]}
        self.assertTrue(puntos["CODIGO_SIT"])
        self.assertTrue(puntos["LATITUD"])
        self.assertTrue(puntos["VEREDA"])
        self.assertFalse(puntos["departamento"])
        self.assertTrue(catastro["codigo"])
        self.assertTrue(catastro["nombre_gestor"])
        self.assertFalse(catastro["tipo_derecho"])

        sin_sit = self.carpeta / "sin_sit.parquet"
        pl.DataFrame({"LATITUD": [1.0], "LONGITUD": [-74.0]}).write_parquet(sin_sit)
        with self.assertRaises(cruce.ErrorCruce):
            cruce.esquema_fuentes(sin_sit, self.catastro)


if __name__ == "__main__":
    unittest.main()
