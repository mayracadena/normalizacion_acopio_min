# Guía de Google Earth Engine: cicatrices de incendio

El archivo `gee_cicatrices_incendio_colombia.js` delimita áreas quemadas con imágenes Sentinel-2, calcula severidad mediante dNBR, contrasta el resultado con focos activos FIRMS y con el producto de área quemada MCD64A1, y genera polígonos descargables como Shapefile.

## Qué metodología implementa

1. Construye mosaicos medianos preincendio y posincendio con reflectancia de superficie Sentinel-2 L2A.
2. Elimina nubes y sombras mediante `Cloud Score+` y la capa de clasificación `SCL`.
3. Calcula `NBR = (NIR - SWIR2) / (NIR + SWIR2)` y `dNBR = NBR_pre - NBR_pos`.
4. Clasifica la severidad con los intervalos de referencia de Key y Benson/USGS: baja (0,10–0,269), moderada-baja (0,27–0,439), moderada-alta (0,44–0,659) y alta (≥0,66).
5. Reduce falsos positivos exigiendo observaciones claras, cobertura vegetal previa, caída del NDVI y ausencia de agua permanente.
6. Usa puntos de calor MODIS/VIIRS y MCD64A1 como evidencia auxiliar. No convierte un punto de calor en un supuesto perímetro.
7. Elimina grupos menores a 0,5 ha, vectoriza las cicatrices y calcula área y atributos de control.

El análisis adopta automáticamente la proyección UTM de la primera imagen Sentinel-2 preincendio y utiliza una malla de 20 m. Esto evita códigos de proyección nacionales que algunas versiones de Earth Engine no reconocen. El Shapefile final se transforma a WGS84 (`EPSG:4326`) para facilitar su intercambio; las hectáreas se calculan antes de esa transformación a partir del área de los píxeles.

Los umbrales internacionales no son universales. Deben revisarse para la cobertura colombiana evaluada —bosque, sabana, páramo, cultivo o pastizal— con interpretación visual y datos de campo. La metodología nacional del Instituto SINCHI también combina imágenes Sentinel/Landsat, índices espectrales, puntos de calor, clasificación y verificación visual; por ello, este script debe entenderse como una delimitación reproducible inicial, no como certificación automática de un incendio.

## Cómo ejecutarlo

1. Abra [Google Earth Engine Code Editor](https://code.earthengine.google.com/).
2. Cree un script nuevo y copie todo el contenido de `gee_cicatrices_incendio_colombia.js`.
3. Modifique únicamente el bloque `CFG` al principio:
   - periodo preincendio;
   - periodo de ocurrencia del fuego;
   - periodo posincendio;
   - departamento y, si aplica, municipio;
   - área mínima y filtros.
   Use siempre fechas reales en formato `AAAA-MM-DD`: por ejemplo, abril termina en `04-30`, no en `04-31`. El script detiene ahora la ejecución con un mensaje claro si encuentra una fecha imposible.
4. Pulse **Run**. Revise en **Console** que existan imágenes pre y pos y que la unidad administrativa haya sido encontrada.
5. Compare visualmente las capas pre y pos en falso color, el dNBR, los focos y los polígonos.
6. Abra **Tasks**, pulse **Run** en la tarea terminada en `_SHP` y confirme. El resultado llegará comprimido a la carpeta `GEE_Incendios_Colombia` de Google Drive.
7. Descargue juntos los archivos `.shp`, `.shx`, `.dbf` y `.prj`. Todos forman el Shapefile.

La tarea `_RASTER` es un GeoTIFF de auditoría. Permite revisar dNBR, severidad, número de observaciones y coincidencia con fuentes auxiliares. Puede desactivarse con `EXPORTAR_RASTER_AUDITORIA: false`.

### Incendios que todavía están ocurriendo

No existe aún una imagen posincendio definitiva. Use `MODO_MONITOREO_ACTIVO: true`, `OBS_CLARAS_MIN: 1` y una ventana POS que comience al inicio del periodo monitoreado y termine en la fecha actual. En este modo el compuesto POS toma la observación clara más reciente disponible para cada píxel, en vez de la mediana del periodo. La salida es provisional: un incendio posterior a la última observación clara no aparecerá hasta un nuevo paso útil de Sentinel-2.

Ejemplo de seguimiento al 17 de agosto de 2026:

```javascript
PRE_INICIO: '2026-06-01',
PRE_FIN:    '2026-07-31',
FGO_INICIO: '2026-08-01',
FGO_FIN:    '2026-08-17',
POS_INICIO: '2026-08-01',
POS_FIN:    '2026-08-17',
MODO_MONITOREO_ACTIVO: true,
OBS_CLARAS_MIN: 1,
```

## Selección del área

Para una primera prueba se dejó `Cundinamarca`. Los nombres deben coincidir con los atributos `ADM1_NAME` y `ADM2_NAME` de FAO GAUL. Si la consola informa cero unidades, quite temporalmente el nombre de municipio o imprima la colección GAUL para revisar la grafía.

Para usar un polígono propio:

1. dibújelo en el mapa o impórtelo con el nombre `geometry`;
2. cambie `USAR_GEOMETRIA_DIBUJADA` a `true`.

Procesar Colombia completa a 20 m puede exceder la memoria o el tiempo de una tarea. La opción operacional es ejecutar un departamento o una región por vez y unir después los Shapefiles en QGIS o en el flujo local.

Para departamentos extensos el código utiliza `TILE_SCALE: 8`, que divide las reducciones en bloques más pequeños. Si Earth Engine todavía informa que una tesela supera el límite de memoria, pruebe `TILE_SCALE: 16`. No aumente manualmente la ventana de `connectedPixelCount`: el script ya la calcula a partir del área mínima.

Las opciones `MOSTRAR_POLIGONOS` y `RESUMEN_VECTOR_CONSOLA` están desactivadas por defecto. Dibujar todos los polígonos o solicitar su conteo desde la consola utiliza el modo interactivo de Earth Engine, cuyo tiempo límite es corto. La tarea `_SHP` de la pestaña **Tasks** usa procesamiento por lote y sí debe ejecutarse. Para revisar vectores en el mapa, active esas opciones únicamente sobre un municipio o un polígono pequeño.

Si una exportación informa `Unable to write shapefile from empty collection`, revise el bloque `DIAGNOSTICO` de la consola. `ha_obs_ok = 0` indica falta de observaciones claras; `ha_dnbr = 0`, ausencia de píxeles sobre el umbral dNBR; `ha_veg = 0` o `ha_dndvi = 0`, que esos filtros eliminaron los candidatos; y `ha_final = 0`, que ninguna agrupación alcanzó el área mínima. En monitoreo reciente puede probar `OBS_CLARAS_MIN: 1`, pero el resultado tendrá menor confiabilidad y debe actualizarse cuando haya nuevas imágenes.

## Campos del Shapefile

| Campo | Significado |
|---|---|
| `id_inc` | Identificador del polígono |
| `area_ha` | Área quemada estimada, en hectáreas |
| `sev_dom` | Clase de severidad que ocupa mayor área |
| `ha_baja` | Hectáreas de severidad baja |
| `ha_modb` | Hectáreas de severidad moderada-baja |
| `ha_moda` | Hectáreas de severidad moderada-alta |
| `ha_alta` | Hectáreas de severidad alta |
| `dnbr_med` | dNBR medio del polígono |
| `dnbr_max` | dNBR máximo del polígono |
| `rdnbr_med` | RdNBR medio, diagnóstico relativo |
| `nbr_pre` | NBR medio preincendio |
| `nbr_post` | NBR medio posincendio |
| `dndvi_med` | Pérdida media de NDVI |
| `obs_pre` | Observaciones claras medias preincendio |
| `obs_post` | Observaciones claras medias posincendio |
| `con_foco` | 1 si coincide con un foco FIRMS cercano |
| `con_mcd` | 1 si coincide con MCD64A1 cercano |
| `conf` | Confianza relativa: media, media-alta o alta |

`conf` expresa coincidencia entre fuentes, no probabilidad estadística ni validación de campo.

## Control de calidad obligatorio

- Compruebe que la cicatriz aparece después del evento y no estaba ya en el mosaico preincendio.
- Revise nubes, sombras topográficas, inundaciones, cosechas, suelo arado, deforestación y minería: todos pueden imitar una reducción del NBR.
- No descarte automáticamente una cicatriz solo por no tener un foco FIRMS; el IDEAM advierte que la nubosidad, la topografía y el horario del satélite pueden impedir la detección.
- Para resultados institucionales, ajuste los umbrales con puntos de campo o muestras interpretadas y documente los parámetros usados.
- Si el periodo cubre varios meses, use ventanas pre y pos comparables en estacionalidad o procese eventos/meses por separado.

## Referencias principales

- USGS, [Landsat Normalized Burn Ratio](https://www.usgs.gov/landsat-missions/landsat-normalized-burn-ratio).
- Google Earth Engine, [Sentinel-2 SR Harmonized](https://developers.google.com/earth-engine/datasets/catalog/COPERNICUS_S2_SR_HARMONIZED).
- Google Earth Engine, [Cloud Score+](https://developers.google.com/earth-engine/datasets/catalog/GOOGLE_CLOUD_SCORE_PLUS_V1_S2_HARMONIZED).
- NASA/Google Earth Engine, [FIRMS MODIS](https://developers.google.com/earth-engine/datasets/catalog/FIRMS) y [VIIRS 375 m](https://developers.google.com/earth-engine/datasets/catalog/NASA_LANCE_SNPP_VIIRS_C2).
- NASA/Google Earth Engine, [MCD64A1 Burned Area](https://developers.google.com/earth-engine/datasets/catalog/MODIS_061_MCD64A1).
- IDEAM, [Incendios de la cobertura vegetal](https://www.ideam.gov.co/nuestra-entidad/ecosistemas-e-informacion-ambiental/incendios).
- Datos Abiertos Colombia/Instituto SINCHI, [Cicatrices de quema por región](https://www.datos.gov.co/dataset/Cicatrices-de-quema-por-regi-n-Hist-rico-Escala-1-/xjqh-2bxc).

## Uso con el módulo local

El Shapefile exportado puede cargarse en la pestaña **Áreas incendiadas**, método **C. Producto de área quemada**, del programa `deteccion_incendios.py`. Así se cruza una superficie estimada con Sentinel-2 —no una envolvente de puntos— contra el censo bovino y los terrenos catastrales.
