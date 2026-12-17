# -*- coding: utf-8 -*-
"""Reglas del padrón georreferenciado. Usa un parquet pequeño, no el censo completo."""

from __future__ import annotations

import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import polars as pl

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

import georreferenciacion_censo as geo  # noqa: E402


def _fila(**datos):
    base = {
        "CODIGO_SIT": None,
        "CODIGO_RUV": None,
        "ciclo": None,
        "CICLO": None,
        "AÑO": None,
        "FECHA_VACUNACION": None,
        "FILA_ORIGEN": 1,
        "LATITUD": None,
        "LONGITUD": None,
        "DEPARTAMENTO": None,
        "MUNICIPIO": None,
        "VEREDA": None,
        "GANADERO": None,
        "IDENTIFICACION_GANADERO": None,
        "CELULAR_GANADERO": None,
        "CORREO": None,
        "TOTAL_BOVINOS": 0,
        "TOTAL_BUFALINOS": 0,
        "TOTAL_OVINOS": 0,
        "TOTAL_CAPRINOS": 0,
        "TOTAL_EQUINOS": 0,
        "TOTAL_PORCINOS": 0,
        "TOTAL_OTROS": 0,
        "TOTAL_ANIMALES_VACUNADOS_AFTOSA": 0,
        "evento_ciclo_anterior": None,
        "evento_repetitividad": None,
        "clase_trayectoria": None,
    }
    base.update(datos)
    return base


def _fecha(texto: str) -> datetime:
    return datetime.fromisoformat(texto)


def _construir() -> Path:
    filas = [
        _fila(
            CODIGO_SIT="SIT-A", CODIGO_RUV="A1", ciclo="C1-2024", CICLO=50, AÑO=2024,
            FECHA_VACUNACION=_fecha("2024-06-01"), FILA_ORIGEN=1,
            LATITUD=1.0, LONGITUD=-74.0, DEPARTAMENTO="ANTIOQUIA", MUNICIPIO="MEDELLIN",
            VEREDA="V1", GANADERO="ANA", IDENTIFICACION_GANADERO="111",
            CELULAR_GANADERO="300", CORREO="a@x.co", TOTAL_BOVINOS=10,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=10, evento_ciclo_anterior="PERMANENTE",
            evento_repetitividad="CONTINUO", clase_trayectoria="CONTINUO",
        ),
        _fila(
            CODIGO_SIT="SIT-A", CODIGO_RUV="A2", ciclo="C2-2024", CICLO=99, AÑO=2024,
            FECHA_VACUNACION=_fecha("2024-11-01"), FILA_ORIGEN=1,
            LATITUD=2.0, LONGITUD=-75.0, DEPARTAMENTO="ANTIOQUIA", MUNICIPIO="MEDELLIN",
            VEREDA="V1", GANADERO="ANA", IDENTIFICACION_GANADERO="111",
            CELULAR_GANADERO="300", CORREO="a@x.co", TOTAL_BOVINOS=12,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=12, evento_ciclo_anterior="PERMANENTE",
            evento_repetitividad="CONTINUO", clase_trayectoria="CONTINUO",
        ),
        _fila(
            CODIGO_SIT="SIT-A", CODIGO_RUV="A3", ciclo="C1-2025", CICLO=1, AÑO=2025,
            FECHA_VACUNACION=_fecha("2025-05-01"), FILA_ORIGEN=1,
            LATITUD=None, LONGITUD=None, DEPARTAMENTO="ANTIOQUIA", MUNICIPIO=None,
            VEREDA="V2", GANADERO="ANA NUEVA", IDENTIFICACION_GANADERO="111",
            CELULAR_GANADERO=None, CORREO="b@x.co", TOTAL_BOVINOS=15,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=15, evento_ciclo_anterior="PERMANENTE",
            evento_repetitividad="CONTINUO", clase_trayectoria="CONTINUO",
        ),
        _fila(
            CODIGO_SIT="SIT-B", CODIGO_RUV="B1", ciclo="C2-2024", CICLO=3, AÑO=2024,
            FECHA_VACUNACION=_fecha("2024-11-02"), FILA_ORIGEN=1,
            LATITUD=9.0, LONGITUD=-70.0, DEPARTAMENTO="CÓRDOBA", MUNICIPIO="MONTERÍA",
            VEREDA="EL MELLITO", GANADERO="VIEJO", IDENTIFICACION_GANADERO="1",
            CELULAR_GANADERO="111", CORREO="v@x.co", TOTAL_BOVINOS=5,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=5, evento_ciclo_anterior="PREDIO NUEVO",
            evento_repetitividad="NUEVO", clase_trayectoria="NUEVO",
        ),
        _fila(
            CODIGO_SIT="SIT-B", CODIGO_RUV="B2", ciclo="C1-2025", CICLO=1, AÑO=2025,
            FECHA_VACUNACION=_fecha("2025-05-10"), FILA_ORIGEN=1,
            LATITUD=4.0, LONGITUD=-73.0, DEPARTAMENTO="CÓRDOBA", MUNICIPIO="MONTERÍA",
            VEREDA="EL MELLITO", GANADERO="CARLOS", IDENTIFICACION_GANADERO="2",
            CELULAR_GANADERO="222", CORREO="c@x.co", TOTAL_BOVINOS=12,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=12, evento_ciclo_anterior="PERMANENTE",
            evento_repetitividad="CONTINUO", clase_trayectoria="CONTINUO",
        ),
        _fila(
            CODIGO_SIT="SIT-B", CODIGO_RUV="B3", ciclo="C1-2025", CICLO=1, AÑO=2025,
            FECHA_VACUNACION=_fecha("2025-05-10"), FILA_ORIGEN=2,
            LATITUD=4.1, LONGITUD=-73.1, DEPARTAMENTO="CÓRDOBA", MUNICIPIO="MONTERÍA",
            VEREDA="EL MELLITO", GANADERO="AGUEDA", IDENTIFICACION_GANADERO="3",
            CELULAR_GANADERO="333", CORREO="g@x.co", TOTAL_BOVINOS=2,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=2, evento_ciclo_anterior="PERMANENTE",
            evento_repetitividad="CONTINUO", clase_trayectoria="CONTINUO",
        ),
        _fila(
            CODIGO_SIT="SIT-C", CODIGO_RUV="C1", ciclo="C2-2024", CICLO=3, AÑO=2024,
            FECHA_VACUNACION=_fecha("2024-11-03"), FILA_ORIGEN=1,
            LATITUD=6.0, LONGITUD=-72.0, DEPARTAMENTO="NARIÑO", MUNICIPIO="PASTO",
            VEREDA="CENTRO", GANADERO="SOLO", IDENTIFICACION_GANADERO="9",
            CELULAR_GANADERO="555", CORREO="s@x.co", TOTAL_BOVINOS=7,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=7, evento_ciclo_anterior="PREDIO NUEVO",
            evento_repetitividad="NUEVO", clase_trayectoria="NUEVO",
        ),
        _fila(
            CODIGO_SIT="SIT-D", CODIGO_RUV="D1", ciclo="C1-2024", CICLO=2, AÑO=2024,
            FECHA_VACUNACION=_fecha("2024-06-02"), FILA_ORIGEN=1,
            LATITUD=3.5, LONGITUD=-76.5, DEPARTAMENTO="VALLE", MUNICIPIO="CALI",
            VEREDA="PANCE", GANADERO="DORA", IDENTIFICACION_GANADERO="4",
            CELULAR_GANADERO="444", CORREO="d@x.co", TOTAL_BOVINOS=4,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=4, evento_ciclo_anterior="BASE",
            evento_repetitividad="BASE", clase_trayectoria="CONTINUO",
        ),
        _fila(
            CODIGO_SIT="SIT-D", CODIGO_RUV="D2", ciclo="C1-2025", CICLO=1, AÑO=2025,
            FECHA_VACUNACION=_fecha("2025-05-02"), FILA_ORIGEN=1,
            LATITUD=0.0, LONGITUD=0.0, DEPARTAMENTO="VALLE", MUNICIPIO="CALI",
            VEREDA="PANCE", GANADERO="   ", IDENTIFICACION_GANADERO="4",
            CELULAR_GANADERO="999", CORREO="d@x.co", TOTAL_BOVINOS=1,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=1, evento_ciclo_anterior="PERMANENTE",
            evento_repetitividad="CONTINUO", clase_trayectoria="CONTINUO",
        ),
        _fila(
            CODIGO_SIT="SIT-E", CODIGO_RUV="E1", ciclo="C2-2024", CICLO=99, AÑO=2024,
            FECHA_VACUNACION=_fecha("2024-11-04"), FILA_ORIGEN=1,
            LATITUD=1.0, LONGITUD=-74.0, DEPARTAMENTO="ANTIOQUIA", MUNICIPIO="BELLO",
            VEREDA="NORTE", GANADERO="E1", IDENTIFICACION_GANADERO="7",
            CELULAR_GANADERO="777", CORREO="e1@x.co", TOTAL_BOVINOS=3,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=3, evento_ciclo_anterior="PERMANENTE",
            evento_repetitividad="CONTINUO", clase_trayectoria="CONTINUO",
        ),
        _fila(
            CODIGO_SIT="SIT-E", CODIGO_RUV="E2", ciclo="C1-2025", CICLO=1, AÑO=2025,
            FECHA_VACUNACION=_fecha("2025-06-01"), FILA_ORIGEN=1,
            LATITUD=5.0, LONGITUD=-72.0, DEPARTAMENTO="ANTIOQUIA", MUNICIPIO="BELLO",
            VEREDA="NORTE", GANADERO="E2", IDENTIFICACION_GANADERO="8",
            CELULAR_GANADERO="888", CORREO="e2@x.co", TOTAL_BOVINOS=8,
            TOTAL_ANIMALES_VACUNADOS_AFTOSA=8, evento_ciclo_anterior="PERMANENTE",
            evento_repetitividad="CONTINUO", clase_trayectoria="CONTINUO",
        ),
    ]
    carpeta = Path(tempfile.mkdtemp())
    ruta = carpeta / "censo.parquet"
    pl.DataFrame(filas).write_parquet(ruta)
    return ruta


def _predio(marco: pl.DataFrame, codigo: str) -> dict:
    return marco.filter(pl.col("CODIGO_SIT") == codigo).row(0, named=True)


class Reglas(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.parquet = _construir()
        cls.salida = Path(tempfile.mkdtemp())

    def test_orden_de_ciclo_no_usa_el_entero(self):
        self.assertEqual(
            geo.ordenar_ciclos(["C1-2025", "C2-2022", "C1-2022", "C2-2024"]),
            ["C1-2022", "C2-2022", "C2-2024", "C1-2025"],
        )

    def test_excel_demasiado_grande_pasa_a_csv_y_parquet(self):
        formatos, aviso = geo.formatos_efectivos("xlsx", 1_048_576, 10)
        self.assertEqual(formatos, ["csv", "parquet"])
        self.assertIn("Excel no cabe", aviso)
        self.assertEqual(geo.formatos_efectivos("xlsx", 10, 16_385)[0], ["csv", "parquet"])
        self.assertEqual(geo.formatos_efectivos("xlsx", 10, 8)[0], ["xlsx"])

    def test_ultima_coordenada_ganadero_y_suma(self):
        resultado = geo.exportar(
            self.parquet,
            ["C2-2024", "C1-2025"],
            columnas=geo.COLUMNAS_DEFECTO,
            salida=self.salida / "varios.parquet",
            formato="parquet",
            momento=datetime(2026, 11, 17, 8, 0, 0),
        )
        marco = pl.read_parquet(resultado["archivos"][0])
        self.assertEqual(marco.height, 5)
        self.assertNotIn("TOTAL_BOVINOS", marco.columns)
        self.assertIn("TOTAL_BOVINOS__C1-2025", marco.columns)
        self.assertEqual(marco.columns.count("LATITUD"), 1)

        predio_a = _predio(marco, "SIT-A")
        self.assertAlmostEqual(predio_a["LATITUD"], 2.0)
        self.assertAlmostEqual(predio_a["LONGITUD"], -75.0)
        self.assertEqual(predio_a["CICLO_GEOREFERENCIA"], "C2-2024")
        self.assertEqual(predio_a["GANADERO"], "ANA NUEVA")
        self.assertEqual(predio_a["CELULAR_GANADERO"], "300")
        self.assertEqual(predio_a["MUNICIPIO"], "MEDELLIN")
        self.assertEqual(predio_a["VEREDA"], "V2")
        self.assertEqual(predio_a["CORREO"], "b@x.co")
        self.assertEqual(predio_a["TOTAL_BOVINOS__C1-2025"], 15)
        self.assertEqual(predio_a["TOTAL_BOVINOS__C2-2024"], 12)

        predio_b = _predio(marco, "SIT-B")
        self.assertEqual(predio_b["GANADERO"], "AGUEDA")
        self.assertEqual(predio_b["IDENTIFICACION_GANADERO"], "3")
        self.assertAlmostEqual(predio_b["LATITUD"], 4.1)
        self.assertEqual(predio_b["TOTAL_BOVINOS__C1-2025"], 14)
        self.assertEqual(predio_b["N_RUV__C1-2025"], 2)
        self.assertEqual(predio_b["TOTAL_BOVINOS__C2-2024"], 5)

        predio_c = _predio(marco, "SIT-C")
        self.assertEqual(predio_c["TOTAL_BOVINOS__C1-2025"], 0)
        self.assertEqual(predio_c["TOTAL_OVINOS__C1-2025"], 0)
        self.assertEqual(predio_c["N_RUV__C1-2025"], 0)
        self.assertIsNone(predio_c["clase_trayectoria__C1-2025"])
        self.assertIsNone(predio_c["evento_ciclo_anterior__C1-2025"])
        self.assertIsNone(predio_c["evento_repetitividad__C1-2025"])
        self.assertEqual(predio_c["clase_trayectoria__C2-2024"], "NUEVO")
        self.assertEqual(predio_c["TOTAL_BOVINOS__C2-2024"], 7)

        predio_d = _predio(marco, "SIT-D")
        self.assertAlmostEqual(predio_d["LATITUD"], 3.5)
        self.assertEqual(predio_d["CICLO_GEOREFERENCIA"], "C1-2024")
        self.assertEqual(predio_d["GANADERO"], "DORA")
        self.assertEqual(predio_d["CELULAR_GANADERO"], "444")
        self.assertEqual(predio_d["TOTAL_BOVINOS__C1-2025"], 1)
        self.assertEqual(predio_d["clase_trayectoria__C1-2025"], "CONTINUO")

        predio_e = _predio(marco, "SIT-E")
        self.assertAlmostEqual(predio_e["LATITUD"], 5.0)
        self.assertEqual(predio_e["CICLO_GEOREFERENCIA"], "C1-2025")
        self.assertEqual(predio_e["GANADERO"], "E2")

    def test_un_ciclo_excluye_predios_ausentes(self):
        resultado = geo.exportar(
            self.parquet,
            ["C1-2025"],
            columnas=[
                "CODIGO_SIT", "LATITUD", "CICLO_GEOREFERENCIA", "GANADERO",
                "clase_trayectoria", "TOTAL_BOVINOS", "N_RUV",
            ],
            salida=self.salida / "uno.parquet",
            formato="parquet",
        )
        marco = pl.read_parquet(resultado["archivos"][0])
        self.assertEqual(marco.columns[:4], ["CODIGO_SIT", "LATITUD", "CICLO_GEOREFERENCIA", "GANADERO"])
        self.assertIn("ciclo", marco.columns)
        self.assertIn("AÑO", marco.columns)
        self.assertNotIn("TOTAL_BOVINOS__C1-2025", marco.columns)
        self.assertNotIn("SIT-C", marco.get_column("CODIGO_SIT").to_list())
        self.assertEqual(marco.height, 4)
        self.assertEqual(_predio(marco, "SIT-B")["TOTAL_BOVINOS"], 14)

    def test_cero_bovinos_con_bufalinos_si_pertenece_al_ciclo(self):
        filas = [
            _fila(CODIGO_SIT="FUERA", ciclo="C1-2024", TOTAL_BOVINOS=6),
            _fila(CODIGO_SIT="ANTERIOR", ciclo="C2-2025", TOTAL_BOVINOS=8),
            _fila(CODIGO_SIT="ACTUAL", ciclo="C1-2026", TOTAL_BOVINOS=3),
            _fila(CODIGO_SIT="BUFALINOS", ciclo="C1-2026", TOTAL_BUFALINOS=4),
        ]
        ruta = self.salida / "muestra_2026.parquet"
        pl.DataFrame(filas).write_parquet(ruta)
        resultado = geo.exportar(
            ruta,
            ["C1-2026"],
            columnas=["CODIGO_SIT", "TOTAL_BOVINOS", "TOTAL_BUFALINOS", "N_RUV"],
            salida=self.salida / "muestra_2026_exportada.parquet",
            formato="parquet",
        )
        marco = pl.read_parquet(resultado["archivos"][0])
        self.assertEqual(set(marco.get_column("CODIGO_SIT")), {"ACTUAL", "BUFALINOS"})
        self.assertEqual(_predio(marco, "BUFALINOS")["TOTAL_BOVINOS"], 0)
        self.assertEqual(_predio(marco, "BUFALINOS")["TOTAL_BUFALINOS"], 4)
        self.assertEqual(_predio(marco, "BUFALINOS")["N_RUV"], 1)

        varios = geo.exportar(
            ruta,
            ["C2-2025", "C1-2026"],
            columnas=["CODIGO_SIT", "TOTAL_BOVINOS", "N_RUV"],
            salida=self.salida / "muestra_varios_exportada.parquet",
            formato="parquet",
        )
        comparacion = pl.read_parquet(varios["archivos"][0])
        self.assertEqual(
            set(comparacion.get_column("CODIGO_SIT")),
            {"ANTERIOR", "ACTUAL", "BUFALINOS"},
        )
        self.assertEqual(_predio(comparacion, "ANTERIOR")["N_RUV__C1-2026"], 0)

    def test_filtro_de_departamento_ignora_tildes(self):
        resultado = geo.exportar(
            self.parquet,
            ["C1-2025"],
            columnas=["CODIGO_SIT", "DEPARTAMENTO", "MUNICIPIO", "TOTAL_BOVINOS"],
            salida=self.salida / "filtro.parquet",
            formato="parquet",
            departamento="cordoba",
            municipio="monteria",
        )
        marco = pl.read_parquet(resultado["archivos"][0])
        self.assertEqual(marco.get_column("CODIGO_SIT").to_list(), ["SIT-B"])

    def test_linea_de_comandos_y_esquema(self):
        codigo = geo.main([
            "--parquet", str(self.parquet),
            "--esquema",
        ])
        self.assertEqual(codigo, 0)
        esquema = geo.esquema_parquet(self.parquet)
        self.assertEqual(esquema["ciclos"], ["C1-2024", "C2-2024", "C1-2025"])
        nombres = [columna["nombre"] for columna in esquema["columnas"]]
        self.assertIn("N_RUV", nombres)
        self.assertIn("CICLO_GEOREFERENCIA", nombres)
        self.assertTrue(next(columna for columna in esquema["columnas"] if columna["nombre"] == "TOTAL_BOVINOS")["defecto"])

        destino = self.salida / "cli.csv"
        codigo = geo.main([
            "--parquet", str(self.parquet),
            "--ciclos", "C1-2025",
            "--columnas", "CODIGO_SIT,TOTAL_BOVINOS,clase_trayectoria",
            "--salida", str(destino),
            "--formato", "csv",
        ])
        self.assertEqual(codigo, 0)
        texto = destino.read_text(encoding="utf-8-sig")
        self.assertTrue(texto.startswith("CODIGO_SIT;"))
        self.assertIn("15", texto)

    def test_nombres_de_shapefile_no_se_pisan(self):
        mapa = geo.acortar_campos_shapefile(
            ["TOTAL_BOVINOS", "TOTAL_BOVINOS_NV", "CICLO_GEOREFERENCIA", "AÑO"]
        )
        self.assertEqual(len(set(mapa.values())), 4)
        self.assertTrue(all(len(corto) <= 10 for corto in mapa.values()))
        self.assertEqual(mapa["AÑO"], "ANO")

    def test_capas_espaciales_y_predios_sin_coordenada(self):
        import geopandas as gpd

        columnas = [
            "CODIGO_SIT", "LATITUD", "LONGITUD", "CICLO_GEOREFERENCIA",
            "DEPARTAMENTO", "GANADERO", "TOTAL_BOVINOS",
        ]
        for formato in ("gpkg", "geojson", "kml", "shp"):
            resultado = geo.exportar(
                self.parquet,
                ["C1-2025"],
                columnas=columnas,
                salida=self.salida / f"capa.{formato}",
                formato=formato,
            )
            capa = gpd.read_file(resultado["archivos"][0])
            self.assertEqual(len(capa), 4, formato)
            self.assertEqual(capa.crs.to_epsg(), 4326)
            predio_a = capa.loc[capa["CODIGO_SIT"] == "SIT-A"].iloc[0]
            self.assertAlmostEqual(predio_a.geometry.x, -75.0)
            self.assertAlmostEqual(predio_a.geometry.y, 2.0)
            self.assertEqual(predio_a["GANADERO"], "ANA NUEVA")
            cordoba = capa.loc[capa["CODIGO_SIT"] == "SIT-B"].iloc[0]
            campo_depto = (
                "DEPARTAMENTO"
                if "DEPARTAMENTO" in capa.columns
                else geo.acortar_campos_shapefile(["DEPARTAMENTO"])["DEPARTAMENTO"]
            )
            self.assertEqual(cordoba[campo_depto], "CÓRDOBA")

        self.assertTrue((self.salida / "capa_campos.csv").exists())
        equivalencia = (self.salida / "capa_campos.csv").read_text(encoding="utf-8-sig")
        self.assertIn("CICLO_GEOREFERENCIA", equivalencia)

        sueltos = pl.DataFrame(
            {
                "CODIGO_SIT": ["CON", "SIN", "CERO"],
                "LATITUD": [6.2, None, 0.0],
                "LONGITUD": [-75.5, -75.5, 0.0],
                "TOTAL_BOVINOS": [4, 9, 1],
            }
        )
        _archivos, aviso, puntos = geo.escribir_padron(
            sueltos, self.salida / "omision.gpkg", "gpkg"
        )
        self.assertEqual(puntos, 1)
        self.assertIn("omitieron 2", aviso)
        self.assertEqual(len(gpd.read_file(self.salida / "omision.gpkg")), 1)

    def test_coordenada_fuera_de_colombia_se_reemplaza(self):
        import geopandas as gpd
        from shapely.geometry import Point, box

        departamento = box(-76.5, 6.0, -75.0, 7.5)
        municipio = box(-76.2, 6.2, -75.4, 7.0)
        departamentos = gpd.GeoDataFrame(
            {"dpto_cnmbr": ["ANTIOQUIA"]},
            geometry=[departamento],
            crs="EPSG:4326",
        )
        municipios = gpd.GeoDataFrame(
            {"dpto_cnmbr": ["ANTIOQUIA"], "mpio_cnmbr": ["MEDELLIN"]},
            geometry=[municipio],
            crs="EPSG:4326",
        )

        def _visita(codigo, ciclo, orden, latitud, longitud):
            return {
                "CODIGO_SIT": codigo,
                "LATITUD": latitud,
                "LONGITUD": longitud,
                "ciclo": ciclo,
                "DEPARTAMENTO": "ANTIOQUIA",
                "MUNICIPIO": "MEDELLIN",
                "_orden": orden,
                "_fecha": orden,
                "_fila": 1,
            }

        validas = pl.DataFrame(
            [
                _visita("OK", "C1-2025", 1, 6.5, -75.8),
                _visita("ANT", "C1-2024", 1, 6.5, -75.8),
                _visita("ANT", "C1-2025", 2, 9.0, -70.0),
                _visita("SIG", "C1-2025", 1, 6.5, 75.8),
                _visita("SIG2", "C1-2024", 1, 6.5, 75.8),
                _visita("SIG2", "C1-2025", 2, 20.0, -40.0),
                _visita("BOR", "C1-2025", 1, 6.5, -74.99),
                _visita("LEJ", "C1-2025", 1, 20.0, -40.0),
                _visita("MAL", "C1-2025", 1, 20.0, 75.0),
            ]
        )
        marco, aviso = geo.resolver_coordenadas(validas, departamento, departamentos, municipios)

        def _predio_resuelto(codigo: str) -> dict:
            return marco.filter(pl.col("CODIGO_SIT") == codigo).row(0, named=True)

        dentro = _predio_resuelto("OK")
        self.assertAlmostEqual(dentro["LONGITUD"], -75.8)
        self.assertIsNone(dentro["NOTA_GEOREFERENCIA"])

        anterior = _predio_resuelto("ANT")
        self.assertAlmostEqual(anterior["LATITUD"], 6.5)
        self.assertAlmostEqual(anterior["LONGITUD"], -75.8)
        self.assertEqual(anterior["CICLO_GEOREFERENCIA"], "C1-2024")
        self.assertEqual(anterior["NOTA_GEOREFERENCIA"], "coordenada anterior")

        signo = _predio_resuelto("SIG")
        self.assertAlmostEqual(signo["LONGITUD"], -75.8)
        self.assertEqual(signo["NOTA_GEOREFERENCIA"], "signo de la longitud")

        signo_anterior = _predio_resuelto("SIG2")
        self.assertAlmostEqual(signo_anterior["LONGITUD"], -75.8)
        self.assertEqual(signo_anterior["CICLO_GEOREFERENCIA"], "C1-2024")
        self.assertEqual(signo_anterior["NOTA_GEOREFERENCIA"], "signo de la longitud")

        borde = _predio_resuelto("BOR")
        self.assertTrue(departamento.covers(Point(borde["LONGITUD"], borde["LATITUD"])))
        self.assertTrue(borde["NOTA_GEOREFERENCIA"].startswith("acercada al departamento"))

        lejos = _predio_resuelto("LEJ")
        self.assertIsNone(lejos["LATITUD"])
        self.assertIsNone(lejos["LONGITUD"])
        self.assertEqual(lejos["NOTA_GEOREFERENCIA"], "sin coordenada en Colombia")
        self.assertIsNone(_predio_resuelto("MAL")["LATITUD"])
        self.assertIn("coordenada anterior", aviso)
        self.assertIn("signo de la longitud", aviso)

    def test_bogota_cae_en_la_capa_del_dane(self):
        from shapely.geometry import Point

        pais = geo.geometria_colombia()
        self.assertTrue(pais.covers(Point(-74.08, 4.65)))
        self.assertFalse(pais.covers(Point(-60.0, 10.0)))

    def test_columna_inexistente(self):
        with self.assertRaises(geo.ErrorGeorreferenciacion):
            geo.exportar(
                self.parquet,
                ["C1-2025"],
                columnas=["CODIGO_SIT", "NO_EXISTE"],
                salida=self.salida / "falla.parquet",
                formato="parquet",
            )


if __name__ == "__main__":
    unittest.main()
