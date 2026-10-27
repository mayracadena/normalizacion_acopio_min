"""Pruebas del cálculo de la sequía mensual. No abren Copernicus."""

from __future__ import annotations

import math
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

import numpy as np

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

import sequia_mensual as sm  # noqa: E402


def _cerca(segmento, punto):
    return any(math.hypot(extremo[0] - punto[0], extremo[1] - punto[1]) < 1e-6 for extremo in segmento)


class Calculo(unittest.TestCase):
    def test_porcentaje_descarta_calidad_cero_y_saturados(self):
        crudo = np.array([0, 100, 200, 201, 255, 40], dtype=np.float32)
        calidad = np.array([1, 10, 200, 10, 10, 0], dtype=np.float32)
        salida = sm.porcentaje_swi(crudo, calidad)
        self.assertAlmostEqual(float(salida[0]), 0.0)
        self.assertAlmostEqual(float(salida[1]), 50.0)
        self.assertAlmostEqual(float(salida[2]), 100.0)
        self.assertTrue(np.isnan(salida[3]))
        self.assertTrue(np.isnan(salida[4]))
        self.assertTrue(np.isnan(salida[5]))

    def test_media_exige_quince_dias(self):
        pila = np.full((15, 2, 2), 40.0)
        pila[:, 0, 0] = np.nan
        pila[:10, 0, 0] = 40.0
        media, conteo = sm.media_mensual(pila, 15)
        self.assertTrue(np.isnan(media[0, 0]))
        self.assertEqual(int(conteo[0, 0]), 10)
        self.assertAlmostEqual(float(media[0, 1]), 40.0)
        self.assertEqual(int(conteo[0, 1]), 15)
        media_corta, _conteo = sm.media_mensual(np.full((14, 1, 1), 30.0), 15)
        self.assertTrue(np.isnan(media_corta[0, 0]))

    def test_percentil_gaussiano_y_minimo_de_anios(self):
        historia = np.arange(10, 101, 10, dtype=np.float64).reshape(10, 1, 1)
        desviacion = math.sqrt(8250 / 9)
        actual = np.array([[55.0 - desviacion]])
        percentil, conteo = sm.percentil_gaussiano(actual, historia, 10)
        esperado = 50.0 * (1.0 + math.erf(-1.0 / math.sqrt(2.0)))
        self.assertAlmostEqual(float(percentil[0, 0]), esperado, places=4)
        self.assertEqual(int(conteo[0, 0]), 10)
        centro, _ = sm.percentil_gaussiano(np.array([[55.0]]), historia, 10)
        self.assertAlmostEqual(float(centro[0, 0]), 50.0, places=4)
        pocos, _ = sm.percentil_gaussiano(actual, historia[:9], 10)
        self.assertTrue(np.isnan(pocos[0, 0]))
        plano = np.full((10, 1, 1), 50.0)
        forzado, _ = sm.percentil_gaussiano(np.array([[10.0]]), plano, 10)
        self.assertAlmostEqual(float(forzado[0, 0]), 50.0, places=4)

    def test_clases_en_los_cortes_del_visor(self):
        valores = np.array([30.01, 30, 20, 10, 5, 2, 1, 0.5, np.nan])
        clases = sm.clases_desde_percentil(valores)
        self.assertEqual(clases.tolist(), [0, 1, 2, 3, 4, 5, 6, 6, 255])

    def test_area_de_pixel_baja_hacia_el_norte(self):
        # Un grado en el ecuador: alrededor de 1,23 millones de hectáreas.
        ecuador = sm.areas_pixel_ha((1, 0, 0, 0, -1, 0.5), 1, 1)
        self.assertGreater(float(ecuador[0, 0]), 1.22e6)
        self.assertLess(float(ecuador[0, 0]), 1.24e6)
        areas = sm.areas_pixel_ha((1, 0, 0, 0, -1, 10), 2, 1)
        self.assertLess(float(areas[0, 0]), float(areas[1, 0]))

    def test_hectareas_de_sequia_no_incluyen_humedad_reducida(self):
        etiquetas = np.array([[1, 1], [1, 2]])
        clases = np.array([[0, 2], [1, 6]])
        areas = np.array([[10.0, 10.0], [10.0, 5.0]])
        swi = np.array([[40.0, 20.0], [30.0, 10.0]])
        percentil = np.array([[50.0, 15.0], [25.0, 0.5]])
        conteo = np.full((2, 2), 20.0)
        uno, dos = sm.resumir_etiquetas(etiquetas, areas, swi, percentil, clases, conteo, n=2)
        self.assertAlmostEqual(uno["ha_estudiadas"], 30.0)
        self.assertAlmostEqual(uno["clases"][0], 10.0)
        self.assertAlmostEqual(uno["clases"][1], 10.0)
        self.assertAlmostEqual(uno["clases"][2], 10.0)
        self.assertAlmostEqual(sum(uno["clases"][c] for c in sm.CLASES_SEQUIA), 10.0)
        self.assertAlmostEqual(uno["swi"], 30.0)
        self.assertAlmostEqual(dos["ha_estudiadas"], 5.0)
        self.assertAlmostEqual(sum(dos["clases"][c] for c in sm.CLASES_SEVERAS), 5.0)

    def test_departamento_pondera_por_area(self):
        filas = [
            {"codigo_departamento": "05", "departamento": "Antioquia", "swi": 40.0,
             "percentil": 10.0, "dias": 20.0, "ha_swi": 10.0, "ha_percentil": 10.0,
             "ha_estudiadas": 10.0, "clases": [0, 0, 10, 0, 0, 0, 0], "estado": "Cerrado", "anios": 18},
            {"codigo_departamento": "05", "departamento": "Antioquia", "swi": 20.0,
             "percentil": 40.0, "dias": 10.0, "ha_swi": 30.0, "ha_percentil": 30.0,
             "ha_estudiadas": 30.0, "clases": [30, 0, 0, 0, 0, 0, 0], "estado": "Cerrado", "anios": 18},
            {"codigo_departamento": "08", "departamento": "Atlántico", "swi": 15.0,
             "percentil": 5.0, "dias": 18.0, "ha_swi": 8.0, "ha_percentil": 8.0,
             "ha_estudiadas": 8.0, "clases": [0, 0, 0, 0, 8, 0, 0], "estado": "Cerrado", "anios": 18},
        ]
        antioquia, atlantico = sm.agregar_departamentos(filas)
        self.assertEqual(antioquia["codigo_departamento"], "05")
        self.assertAlmostEqual(antioquia["swi"], 25.0)
        self.assertAlmostEqual(antioquia["percentil"], 32.5)
        self.assertAlmostEqual(antioquia["dias"], 12.5)
        self.assertAlmostEqual(antioquia["clases"][2], 10.0)
        self.assertAlmostEqual(antioquia["clases"][0], 30.0)
        self.assertAlmostEqual(atlantico["ha_estudiadas"], 8.0)
        self.assertEqual(atlantico["codigo_departamento"], "08")

    def test_isolinia_de_una_esquina_y_el_empate(self):
        sencillo = np.array([[0.0, 0.0], [0.0, 10.0]])
        segmentos = sm.segmentos_nivel(sencillo, 5)
        self.assertEqual(len(segmentos), 1)
        self.assertTrue(_cerca(segmentos[0], (1.0, 0.5)))
        self.assertTrue(_cerca(segmentos[0], (0.5, 1.0)))

        unidos = np.array([[10.0, 0.0], [0.0, 10.0]])
        self.assertEqual(len(sm.segmentos_nivel(unidos, 5)), 2)
        separados = np.array([[6.0, 0.0], [0.0, 6.0]])
        self.assertEqual(len(sm.segmentos_nivel(separados, 5)), 2)
        self.assertEqual(sm.segmentos_nivel(np.array([[np.nan, 0.0], [0.0, 10.0]]), 5), [])

    def test_segmentos_contiguos_forman_una_curva(self):
        cadenas = sm.encadenar([((0.0, 0.0), (1.0, 0.0)), ((1.0, 0.0), (1.0, 1.0))])
        self.assertEqual(len(cadenas), 1)
        self.assertEqual(len(cadenas[0]), 3)

    def test_el_centro_del_pixel_cae_en_el_mapa(self):
        x, y = sm.centro_mapa((0.1, 0, -80, 0, -0.1, 10), 0, 0)
        self.assertAlmostEqual(x, -79.95)
        self.assertAlmostEqual(y, 9.95)

    def test_chaikin_redondea_el_anillo(self):
        anillo = [(0, 0), (1, 0), (1, 1), (0, 1), (0, 0)]
        curva = sm._chaikin(anillo, rondas=1)
        self.assertGreater(len(curva), len(anillo))
        self.assertAlmostEqual(curva[0][0], curva[-1][0])
        self.assertAlmostEqual(curva[0][1], curva[-1][1])

    def test_el_contorno_suavizado_deja_la_escalera(self):
        from shapely.geometry import Polygon

        escalera = Polygon([
            (0, 0), (2, 0), (2, 1), (3, 1), (3, 2), (1, 2), (1, 1), (0, 1), (0, 0),
        ])
        curva = sm._suavizar_contorno(escalera, 0.25)
        self.assertFalse(curva.is_empty)
        self.assertGreater(len(curva.exterior.coords), 6)
        self.assertLess(curva.area, escalera.area * 1.15)

    def test_categorias_suavizadas_conservan_un_campo_uniforme(self):
        if __import__("importlib").util.find_spec("scipy") is None:
            self.skipTest("sin scipy")
        from affine import Affine

        valores = np.full((8, 8), 15.0, dtype=np.float32)
        categorias, _fino, paso = sm._categorias_suavizadas(valores, Affine(0.1, 0, 0, 0, -0.1, 0))
        self.assertEqual(categorias.shape, (64, 64))
        self.assertTrue(np.all(categorias == 2))
        self.assertAlmostEqual(paso, 0.0125)

    def test_solo_entran_meses_cerrados(self):
        self.assertEqual(sm.ultimo_mes_incluible(date(2026, 10, 23)), (2026, 9))
        self.assertEqual(sm.ultimo_mes_incluible(date(2026, 10, 1)), (2026, 9))
        self.assertEqual(sm.estado_mes((2026, 9), date(2026, 10, 23)), "Cerrado")
        self.assertEqual(sm.ultimo_mes_incluible(date(2026, 1, 10)), (2025, 12))
        self.assertEqual(len(sm.dias_del_mes(2026, 10, date(2026, 10, 23))), 23)
        self.assertEqual(len(sm.dias_del_mes(2026, 2, None)), 28)
        self.assertEqual(len(sm.dias_del_mes(2024, 2, None)), 29)


class Archivos(unittest.TestCase):
    def test_quince_dias_dejan_la_media_en_el_geotiff(self):
        if __import__("importlib").util.find_spec("rasterio") is None:
            self.skipTest("sin rasterio")
        from rasterio.transform import from_origin

        with tempfile.TemporaryDirectory() as carpeta:
            transform = from_origin(-70, 10, 0.1, 0.1)
            perfil = sm._perfil_salida((2, 2), transform, "EPSG:4326", "float32", sm.NODATA)
            rutas = []
            for dia in range(1, 16):
                datos = np.full((2, 2), 40, dtype=np.float32)
                if dia > 10:
                    datos[0, 0] = sm.NODATA
                ruta = Path(carpeta) / f"SWI040_202601{dia:02d}.tif"
                sm._escribir_tif(ruta, datos, perfil, "prueba")
                rutas.append(ruta)
            # Un día con el origen corrido en el undécimo decimal es la misma malla.
            corrido = from_origin(-70, 10 + 1e-11, 0.1, 0.1)
            perfil_corrido = sm._perfil_salida((2, 2), corrido, "EPSG:4326", "float32", sm.NODATA)
            sm._escribir_tif(rutas[1], np.full((2, 2), 40, dtype=np.float32), perfil_corrido, "prueba")
            media, conteo, _transform, _perfil = sm.apilar_dias(rutas)
            self.assertTrue(np.isnan(media[0, 0]))
            self.assertEqual(int(conteo[0, 0]), 10)
            self.assertAlmostEqual(float(media[1, 1]), 40.0)
            self.assertEqual(int(conteo[1, 1]), 15)

    def test_un_mes_local_se_guarda_recortado_sin_descargar(self):
        if __import__("importlib").util.find_spec("rasterio") is None:
            self.skipTest("sin rasterio")
        if not sm.RUTA_COLOMBIA.is_file():
            self.skipTest("sin el contorno de Colombia")
        from rasterio.transform import from_origin

        with tempfile.TemporaryDirectory() as carpeta:
            base = Path(carpeta)
            transform = from_origin(-70.0, 10.0, 0.1, 0.1)
            perfil = sm._perfil_salida((2, 2), transform, "EPSG:4326", "float32", sm.NODATA)
            for dia in range(1, 16):
                ruta = sm.ruta_dia(base, date(2007, 1, dia))
                sm._escribir_tif(ruta, np.full((2, 2), 40, dtype=np.float32), perfil, "prueba")
            codigo = sm.actualizar(
                base,
                descargar=False,
                excel=False,
                curvas=False,
                desde=(2007, 1),
                hasta=(2007, 1),
                hoy=date(2007, 2, 1),
            )
            self.assertEqual(codigo, 0)
            self.assertTrue(sm.ruta_media(base, (2007, 1)).is_file())
            self.assertTrue(sm.ruta_dias(base, (2007, 1)).is_file())
            self.assertFalse(sm.ruta_percentil(base, (2007, 1)).is_file())

    def test_estado_cuenta_dias_sin_abrir_la_red(self):
        with tempfile.TemporaryDirectory() as carpeta:
            base = Path(carpeta)
            diarios = base / "tif sequia" / "diarios" / "2026"
            diarios.mkdir(parents=True)
            (diarios / "SWI040_20261001.tif").write_bytes(b"")
            (diarios / "SWI040_20261003.tif").write_bytes(b"")
            for producto, nombre in (("swi040", "SWI040_2026_08.tif"), ("percentil", "SWI040_percentil_2026_08.tif")):
                ruta = base / "tif sequia" / "rasters_colombia" / producto / nombre
                ruta.parent.mkdir(parents=True)
                ruta.write_bytes(b"")
            sm.guardar_estado_excel(base, "municipio", (2026, 8), sm.ruta_excel(base, "municipio"))
            info = sm.estado(base, con_red=False, hoy=date(2026, 10, 23))
        self.assertEqual(info["dias_en_disco"], 2)
        self.assertEqual(info["ultimo_local"], "2026-10-03")
        self.assertEqual(info["huecos"], 1)
        self.assertEqual(info["ultimo_mes"], "2026-08")
        self.assertEqual(info["mes_objetivo"], "2026-09")
        self.assertEqual(info["mes_objetivo_estado"], "Cerrado")
        self.assertFalse(info["mes_objetivo_en_disco"])
        self.assertIsNone(info["faltan_dias"])
        self.assertEqual(info["excel_hasta"], {"municipio": "2026-08"})
        self.assertNotIn("password", json_plano(info))

    def test_rutas_como_precipitacion_y_temperatura(self):
        base = Path("X:/clima")
        self.assertEqual(
            sm.ruta_excel(base, "municipio"),
            base / "RESULTADOS CLIMA" / "Municipal" / "sequia_municipal.xlsx",
        )
        self.assertEqual(
            sm.ruta_excel(base, "departamento"),
            base / "RESULTADOS CLIMA" / "Departamental" / "sequia_departamental.xlsx",
        )
        self.assertEqual(sm.carpeta_zonas(base), base / "RESULTADOS CLIMA" / "Shapefile sequia")
        raster = base / "tif sequia" / "rasters_colombia"
        self.assertEqual(sm.ruta_media(base, (2026, 9)), raster / "swi040" / "SWI040_2026_09.tif")
        self.assertEqual(sm.ruta_percentil(base, (2026, 9)).parent, raster / "percentil")
        self.assertEqual(sm.ruta_clases(base, (2026, 9)).parent, raster / "clases")
        self.assertEqual(sm.ruta_dias(base, (2026, 9)).parent, raster / "dias")

    def test_excel_conserva_el_codigo_y_la_formula_de_sequia(self):
        openpyxl = __import__("importlib").util.find_spec("openpyxl")
        if openpyxl is None:
            self.skipTest("sin openpyxl")
        import openpyxl

        fila = {
            "codigo_departamento": "05",
            "departamento": "Antioquia",
            "codigo_municipio": "05001",
            "municipio": "Medellín",
            "swi": 22.5,
            "percentil": 8.0,
            "dias": 20.0,
            "estado": "Preliminar",
            "anios": 18,
            "ha_estudiadas": 100.0,
            "ha_swi": 100.0,
            "ha_percentil": 100.0,
            "clases": [40.0, 10.0, 20.0, 15.0, 8.0, 5.0, 2.0],
        }
        with tempfile.TemporaryDirectory() as carpeta:
            ruta = Path(carpeta) / "sequia_municipal.xlsx"
            serie = np.array([[22.5]])
            sm.escribir_libro(ruta, "municipio", [fila], serie, serie, [(2026, 10)], {"estado": "Preliminar"})
            libro = openpyxl.load_workbook(ruta)
            hoja = libro["Último mes"]
            self.assertEqual(hoja["A2"].value, "05")
            self.assertEqual(hoja["C2"].value, "05001")
            self.assertEqual(hoja["R2"].value, "=M2+N2+O2+P2+Q2")
            self.assertEqual(hoja["S2"].value, "=O2+P2+Q2")
            self.assertNotIn("L2", hoja["R2"].value)
            departamental = Path(carpeta) / "sequia_departamental.xlsx"
            sm.escribir_libro(
                departamental, "departamento", [fila], serie, serie, [(2026, 10)], {"estado": "Preliminar"}
            )
            hoja_d = openpyxl.load_workbook(departamental)["Último mes"]
            self.assertEqual(hoja_d["A2"].value, "05")
            self.assertEqual(hoja_d["P2"].value, "=K2+L2+M2+N2+O2")
            self.assertEqual(hoja_d["Q2"].value, "=M2+N2+O2")


def json_plano(info: dict) -> str:
    import json
    return json.dumps(info)


if __name__ == "__main__":
    unittest.main()
