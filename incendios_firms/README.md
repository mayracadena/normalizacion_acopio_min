# Monitoreo de incendios y afectación a la cadena láctea

**Unidad de Seguimiento de Precios de la Leche (USPL)**
Dirección de Cadenas Pecuarias, Pesqueras y Acuícolas — Ministerio de Agricultura y Desarrollo Rural

Descarga automática de puntos de calor de NASA FIRMS para Colombia, construcción de polígonos de área incendiada y cruce con el censo bovino y los terrenos catastrales. Réplica del flujo usado para el monitoreo de inundaciones, cambiando la fuente de detección.

---

## 1. Ubicación

Descomprimir dentro de:

```
E:\MINISTERIO 2026\FEBRERO\NORMALIZACION USPL\CODIGO\normalizacion_acopio_min\incendios_firms\
```

Estructura resultante:

```
incendios_firms\
├── deteccion_incendios.py        <- ejecutar este archivo
├── gee_cicatrices_incendio_colombia.js <- cicatrices Sentinel-2/dNBR en Earth Engine
├── GUIA_GEE_CICATRICES.md        <- uso, campos y control de calidad del flujo GEE
├── modulos\
│   ├── __init__.py
│   ├── utils.py                  logging, CRS, nombres de campo
│   ├── descarga_firms.py         API de NASA FIRMS
│   ├── construccion_areas.py     los tres métodos de área
│   ├── analisis_espacial.py      cruce con censo bovino y catastro
│   └── exportacion.py            shapefiles, Excel y metadatos
├── config\
│   └── parametros.json           se actualiza solo al ejecutar
├── logs\                         se crea automáticamente
├── resultados\                   se crea automáticamente
├── requirements.txt
└── README.md
```

---

## 2. Instalación

En Windows conviene instalar las dependencias geoespaciales con conda, porque GDAL por pip suele fallar:

```bash
conda install -c conda-forge geopandas rasterio openpyxl requests
```

Si el entorno ya tiene geopandas funcionando (el mismo del flujo de inundaciones sirve):

```bash
pip install -r requirements.txt
```

`rasterio` solo hace falta para el método C (vectorizar rásteres de área quemada). El resto del sistema funciona sin él.

---

## 3. MAP_KEY de NASA FIRMS

Es gratuito y de un solo registro con el correo institucional:

**https://firms.modaps.eosdis.nasa.gov/api/map_key/**

La llave llega por correo. Se pega una sola vez en la pestaña 1 y queda guardada en `config/parametros.json`.

Límite: 5.000 transacciones cada 10 minutos. Una consulta de 7 días cuenta como varias transacciones, pero para uso diario nacional queda muy por debajo del tope.

### Cómo se consulta la API

NASA **retiró el endpoint por país** (`/api/country/...`): hoy responde `HTTP 400 - Invalid API call` para cualquier combinación de parámetros. El sistema usa el endpoint por área, que sí está vigente:

```
https://firms.modaps.eosdis.nasa.gov/api/area/csv/{MAP_KEY}/{SENSOR}/{oeste,sur,este,norte}/{DIAS}/{FECHA_INICIO}
```

Dos consecuencias de ese cambio:

- **Máximo 5 días por consulta** (el endpoint por país admitía 10). El módulo parte el periodo en bloques automáticamente, así que un periodo de 30 días se resuelve en 6 consultas por sensor.
- **La API entrega un rectángulo, no el país.** El rectángulo que envuelve a Colombia también cubre franjas de Venezuela, Brasil, Perú, Ecuador, Panamá y Nicaragua. Por eso el resultado se recorta contra `config/limite_colombia.geojson` antes de cualquier análisis. En una semana típica ese recorte descarta cerca del 40 % de las detecciones del rectángulo: sin él, las quemas de la Orinoquia venezolana y de la Amazonia brasileña se reportarían como colombianas.

El archivo `config/limite_colombia.geojson` se derivó de geoBoundaries (gbOpen, COL ADM0) más los territorios insulares de San Andrés, Providencia y Malpelo. Si se borra, el proceso continúa pero **sin recortar**, y lo advierte en el log.

---

## 4. Ejecución

```bash
cd "E:\MINISTERIO 2026\FEBRERO\NORMALIZACION USPL\CODIGO\normalizacion_acopio_min\incendios_firms"
python deteccion_incendios.py
```

La ventana tiene cuatro pestañas:

| Pestaña | Qué se define |
|---|---|
| 1. Descarga FIRMS | MAP_KEY, sensores, periodo, filtros de confianza y de tipo de anomalía |
| 2. Áreas incendiadas | Cuál de los tres métodos construye el polígono |
| 3. Cruce con predios | Censo bovino, terrenos catastrales, MGN opcional y umbrales de afectación |
| 4. Salida | Carpeta, productos a generar y sistema de referencia |

Abajo quedan siempre visibles la barra de progreso y el log en vivo. El proceso corre en un hilo aparte, así que la ventana no se congela.

---

## 5. Los tres métodos de construcción de área

### A. Huella del píxel observado — *recomendado para reportar*

Cada detección se convierte en el rectángulo que realmente vio el sensor, usando los campos `scan` y `track` del propio producto FIRMS (dimensiones del píxel a lo largo del barrido y de la traza, en km). Después se disuelven los traslapes.

Es el método más conservador y trazable: no inventa superficie, solo representa el área observada. **Es el que conviene usar cuando la cifra de hectáreas va a un informe institucional.**

### B. Agrupación de detecciones cercanas

Agrupa los puntos separados por menos de la distancia configurada y genera la envolvente convexa de cada grupo. Sirve para hablar de *incendios* como eventos contables ("18 eventos activos en Casanare") en vez de píxeles sueltos.

**Sobreestima las hectáreas**, porque la envolvente rellena los vacíos internos del grupo. Úsese para delimitar y contar eventos, no para reportar superficie.

### C. Producto de área quemada

Único método que mide superficie realmente quemada y no anomalía térmica instantánea. Requiere descargar antes el producto, porque no hay API abierta:

- **MCD64A1** (MODIS, 500 m, mensual) — exportar desde Google Earth Engine: colección `MODIS/061/MCD64A1`, banda `BurnDate`, `Export.image.toDrive` recortado a Colombia.
- **FireCCI51** (300 m) — colección `ESA/CCI/FireCCI/5_1` en GEE.
- Alternativa de mayor resolución: calcular dNBR con Sentinel-2 antes/después del evento y vectorizar.

Para esta alternativa ya se incluye `gee_cicatrices_incendio_colombia.js`. La guía
`GUIA_GEE_CICATRICES.md` explica cómo escoger las fechas y el municipio/departamento,
revisar el resultado y exportar directamente el Shapefile desde Google Earth Engine.
El archivo exportado puede seleccionarse aquí como producto del método C.

El script acepta GeoTIFF (lo vectoriza) o shapefile/GeoPackage (lo usa directo).

---

## 6. Criterio de afectación

Mismo esquema que el flujo de inundaciones.

**Puntos del censo bovino:**

| Nivel | Criterio |
|---|---|
| ALTO | Dentro del área incendiada, considerando el buffer por error de GPS (50 m por defecto) |
| MEDIO | A menos de 500 m del perímetro |
| BAJO | A menos de 1.000 m del perímetro |

El buffer por error de GPS existe porque el censo se levantó con receptores de teléfono celular: la coordenada no es exacta y un cruce estricto de punto-en-polígono dejaría por fuera predios realmente afectados.

**Terrenos catastrales:**

| Nivel | Criterio |
|---|---|
| ALTO | Intersección directa, ≥ 25 % del área del predio afectada |
| MEDIO | Intersección directa, entre 5 % y 25 % |
| BAJO | Intersección directa < 5 %, o predio a menos de 500 m del incendio |

Para cada terreno se calcula el área quemada dentro del predio en hectáreas y el porcentaje respecto al área total.

---

## 7. Archivos que genera

| Archivo | Contenido |
|---|---|
| `puntos_calor_[ts].shp` | Detecciones individuales con todos los atributos FIRMS |
| `areas_incendiadas_[ts].shp` | Polígonos con `ID_AREA`, `AREA_HA`, `N_PUNTOS`, fechas, FRP |
| `censo_bovino_afectado_[ts].shp` | Puntos afectados con `NIVEL`, `DIST_M`, `CABEZAS` |
| `terrenos_afectados_[ts].shp` | Predios con `NUM_PRED`, `AREA_AFEC`, `PCT_AFEC`, `NIVEL` |
| `reporte_incendios_[ts].xlsx` | Resumen, listados completos, agregación municipal y parámetros usados |
| `metadata_[ts].txt` | Parámetros de la corrida y advertencias metodológicas |

Los shapefiles solo admiten nombres de campo de 10 caracteres; la equivalencia completa queda en el Excel y en el archivo de metadatos.

Salida por defecto en **EPSG:9377** (Origen Nacional MAGNA-SIRGAS), para que las áreas y distancias queden en metros. Se puede cambiar a EPSG:4326 si el destino es Power BI o un visor web.

---

## 8. Advertencias metodológicas

Vale la pena que queden explícitas en el informe:

1. **Un punto de calor no es un incendio confirmado.** Es una anomalía térmica. Incluye quemas agrícolas controladas, antorchas de gas, hornos ladrilleros y volcanes activos. En la Orinoquía y el Caribe, buena parte de las detecciones de temporada seca son quemas de preparación de potreros. El filtro de tipo 0 ayuda, pero no elimina las quemas agrícolas.

2. **Los datos NRT se reemplazan por el producto estándar** de calidad científica entre 2 y 3 meses después (hasta 5). Para series históricas oficiales conviene redescargar el periodo.

3. **El área reportada por los métodos A y B no es área quemada medida**, sino área observada por el sensor o envolvente de detecciones. Solo el método C mide superficie quemada.

4. **La resolución condiciona lo que se ve.** VIIRS (375 m) detecta fuegos mucho más pequeños que MODIS (1 km); mezclar sensores mejora la cobertura temporal pero hace que la serie no sea homogénea en el tiempo.

5. **Fuente a citar:** NASA FIRMS / LANCE / EOSDIS. Para respaldo institucional nacional conviene citar además el monitoreo del IDEAM (`puntosdecalor.ideam.gov.co`), que consume los mismos geoservicios de la NASA filtrados para el país.

---

## 9. Problemas frecuentes

**"El MAP_KEY no es válido"** — revisar que no se hayan copiado espacios al pegarlo. Si sigue fallando, volver a solicitarlo en el enlace de la pestaña 1.

**No se descarga nada** — bajar la confianza mínima a `l`, ampliar el periodo, o desactivar el filtro de tipo 0. En temporada de lluvias es normal que haya pocas detecciones.

**`HTTP 400` en todos los sensores** — es un error de parámetros, no de la llave ni de la red, y por eso el script ya no lo reintenta: escribe en el log el mensaje textual de NASA, que dice exactamente qué falló (`Invalid day range. Expects [1..5]`, `Invalid area. Expects: [west,south,east,north]`, `Invalid API call.`). Si aparece `Invalid API call.` en todo, es que NASA volvió a cambiar el endpoint; comparar contra la documentación vigente en `https://firms.modaps.eosdis.nasa.gov/api/`.

**El total de "bovinos en riesgo" sale absurdamente alto** — el campo de número de bovinos está apuntando a un identificador (`CODIGO_SIT`, número predial) en vez de a un conteo. El script lo advierte en el log cuando los valores son casi todos distintos y muy altos. Si la capa de predios no trae conteo de animales, dejar el campo **vacío**: el reporte contará predios afectados, que es lo defendible.

**El número predial pierde ceros a la izquierda** — el script avisa en el log si menos de la mitad de los identificadores tiene 30 dígitos. Suele pasar cuando el catastro pasó por Excel. Hay que corregirlo en la fuente.

**El cruce con catastro nacional demora mucho** — usar el filtro por departamento en la pestaña 3, o recortar el shapefile de terrenos previamente. El script ya hace un prefiltro por *bounding box* para el análisis de cercanía, pero la intersección sobre millones de predios es pesada de todos modos.

**Error de GDAL o de proyección al escribir el shapefile** — verificar que `pyproj` tenga la definición de EPSG:9377. Si no, exportar en EPSG:4326 y reproyectar en QGIS.

---

## 10. Para automatizarlo

Una vez configurado, `config/parametros.json` guarda todo. Se puede programar una corrida diaria con el Programador de tareas de Windows apuntando a `python deteccion_incendios.py`, aunque la GUI requiere sesión activa. Si se quiere corrida desatendida, el módulo `descarga_firms.py` se puede llamar directo desde un script sin interfaz:

```python
from modulos.utils import crear_logger, LoggerGUI
from modulos.descarga_firms import DescargadorFIRMS
from modulos import construccion_areas as ca

log = LoggerGUI(crear_logger("logs"))
d = DescargadorFIRMS("MI_MAP_KEY", log)
puntos = d.descargar(["VIIRS_NOAA20_NRT"], date(2026, 8, 10), date(2026, 8, 17))
areas = ca.areas_por_huella_pixel(puntos, log)
areas.to_file("areas.shp")
```
