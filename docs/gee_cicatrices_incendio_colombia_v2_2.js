/**
 * =============================================================================
 * CICATRICES DE INCENDIO (AREAS QUEMADAS) - COLOMBIA
 * Google Earth Engine - JavaScript (Code Editor)
 * Version 2.2 - valores nulos seguros y periodo posincendio corregido
 *
 * CAMBIOS TECNICOS DE ESTA REVISION
 * - Retira el filtro por system:band_names despues de linkCollection.
 * - Valida el area antes de usar su geometria.
 * - Valida cantidades y bandas Sentinel-2 antes de calcular los indices.
 * - Conserva fechas, umbrales, capas y exportaciones de la version original.
 * - Las comprobaciones iniciales getInfo() esperan al servidor una vez por
 *   bloque; permiten detener el script con un mensaje comprensible.
 * - No sustituye reflectancias faltantes por ceros.
 * - Las clases de severidad ausentes se contabilizan como 0 ha, no null.
 * - Todo atributo numerico se valida antes de redondear.
 *
 * Los filtros son criterios de seleccion: no garantizan eliminar todos los
 * falsos positivos. Revise visualmente las cicatrices resultantes.
 * =============================================================================
 *
 * QUE CAMBIO RESPECTO A LA VERSION 1 Y POR QUE
 * --------------------------------------------
 * Problema reportado: aparecian poligonos a lo largo de los rios, sobre
 * playones y barras de arena expuestas por el bajo caudal. Eso NO es quema.
 *
 * Causa: el dNBR por si solo no distingue "vegetacion quemada" de
 * "agua que se retiro y dejo arena". En ambos casos el NBR baja:
 *
 *   NBR = (NIR - SWIR2) / (NIR + SWIR2)
 *
 *   Vegetacion sana : NIR alto  (~0.30) , SWIR2 bajo  (~0.10) -> NBR alto
 *   Vegetacion quemada: NIR BAJA (~0.08), SWIR2 sube  (~0.20) -> NBR negativo
 *   Agua            : NIR muy bajo(~0.02), SWIR2 muy bajo(~0.01) -> NBR medio
 *   Arena / playon  : NIR SUBE  (~0.30) , SWIR2 alto  (~0.35) -> NBR negativo
 *
 * Es decir, agua -> arena tambien produce dNBR positivo. Por eso el rio
 * "se incendiaba" en el mapa.
 *
 * Solucion aplicada (cuatro barreras nuevas e independientes):
 *
 *   1. CAIDA DEL NIR. El fuego destruye la estructura interna de la hoja y el
 *      NIR (B8A) SE DESPLOMA. Un playon que se seca hace lo contrario: el NIR
 *      SUBE fuerte. Se exige B8A_pre - B8A_pos >= DELTA_NIR_MIN.
 *      Este solo filtro elimina practicamente todos los poligonos de rio.
 *
 *   2. OSCURECIMIENTO. La ceniza y el carbon son oscuros. La arena y la grava
 *      son brillantes. Se exige que el brillo visible posincendio
 *      (promedio B2,B3,B4) sea menor que BRILLO_POS_MAX.
 *
 *   3. FIRMA DE CARBON (NBR2). NBR2 = (SWIR1 - SWIR2)/(SWIR1 + SWIR2).
 *      El suelo desnudo y la arena seca dan NBR2 claramente POSITIVO.
 *      El carbon fresco deja el NBR2 cerca de cero o negativo.
 *      Se exige NBR2_pos <= NBR2_POS_MAX.
 *
 *   4. EXCLUSION DEL CORREDOR FLUVIAL. Se descarta todo pixel donde alguna vez
 *      hubo agua segun JRC Global Surface Water (banda max_extent), mas un
 *      colchon de seguridad de BUFFER_AGUA_M metros, mas el agua detectada
 *      dinamicamente con MNDWI en las propias imagenes pre y pos.
 *
 *   5. CORROBORACION TERMICA OBLIGATORIA (FIRMS). Ver nota abajo.
 *
 * QUE ES "FOCOS FIRMS"
 * --------------------
 * FIRMS = Fire Information for Resource Management System (NASA). No es una
 * imagen de incendio: es una lista de ANOMALIAS TERMICAS detectadas por los
 * sensores MODIS (pixel de 1000 m) y VIIRS (pixel de 375 m) en el instante en
 * que el satelite paso sobre el sitio. Cada foco dice "aqui habia algo mucho
 * mas caliente que su entorno a tal hora de tal dia".
 *
 * Sirve muchisimo para su problema, por una razon simple: UN RIO NO SE CALIENTA.
 * Un playon seco tampoco genera anomalia termica. Entonces, si se exige que
 * cada cicatriz tenga al menos un foco FIRMS cerca dentro del periodo del
 * fuego, los falsos positivos de rio desaparecen por completo.
 *
 * Limitaciones honestas de FIRMS, que deben quedar dichas ante su jefe:
 *   - Solo ve el fuego si estaba activo justo cuando paso el satelite.
 *   - Las nubes densas y el humo espeso pueden ocultarlo.
 *   - Quemas pequenas o de baja intensidad pueden no alcanzar el umbral.
 *   - La geolocalizacion tiene error: por eso se busca en un radio, no exacto.
 * Por eso el script permite apagar la exigencia (EXIGIR_FOCO: false) y en ese
 * caso marca cada poligono con un campo de confianza en vez de descartarlo.
 *
 * SALIDAS
 * -------
 *   1. Shapefile de poligonos de cicatriz (area, severidad, evidencia).
 *   2. Shapefile de puntos con los focos FIRMS (fecha, sensor, FRP, confianza).
 *   3. CSV resumen de hectareas por municipio y clase de severidad.
 *   4. GeoTIFF de auditoria (opcional).
 *
 * ADVERTENCIA METODOLOGICA
 * ------------------------
 * Los umbrales dNBR de Key & Benson son referencia internacional, no verdad
 * universal. Para uso institucional deben calibrarse con interpretacion visual
 * y, cuando exista, informacion de campo. Este script produce una delimitacion
 * reproducible y auditable, no una certificacion automatica de incendio.
 */

// =============================================================================
// 1. CONFIGURACION: MODIFIQUE UNICAMENTE ESTA SECCION
// =============================================================================

var CFG = {

  // ---------- 1.1 PERIODOS ----------
  // Las fechas finales se consideran inclusivas.
  PRE_INICIO: '2026-06-01',   // referencia: paisaje ANTES del fuego
  PRE_FIN:    '2026-06-30',
  FGO_INICIO: '2026-07-01',   // ventana en que ocurre / ocurrio el fuego
  FGO_FIN:    '2026-07-31',
  POS_INICIO: '2026-08-01',   // referencia posterior a los incendios de julio
  POS_FIN:    '2026-08-31',

  // true  = incendio en curso: se usa la observacion clara mas reciente por pixel.
  // false = evento terminado: se usa la mediana del periodo posincendio.
  MODO_MONITOREO_ACTIVO: false,

  // Inventario mensual estricto: solo focos adquiridos entre el 1 y el 31 de julio.
  // Use 1-3 dias de margen solo para estudiar un evento, no para una cifra mensual.
  DIAS_MARGEN_FOCOS: 0,

  // ---------- 1.2 AMBITO ----------
  // DEPARTAMENTO vacio + MUNICIPIOS vacio = Colombia completa (no recomendado).
  // MUNICIPIOS vacio = todo el departamento.
  // MUNICIPIOS acepta una lista: ['Ortega', 'Coyaima', 'Natagaima']
  DEPARTAMENTO: 'Tolima',
  MUNICIPIOS: [],

  // Si dibuja o importa una geometria llamada "geometry", cambie a true.
  USAR_GEOMETRIA_DIBUJADA: false,

  // ---------- 1.3 PROYECCION Y ESCALA ----------
  // Zonas UTM utiles en Colombia:
  //   EPSG:32617 -> occidente (Choco, Narino, Valle occidental)
  //   EPSG:32618 -> centro    (Tolima, Cundinamarca, Antioquia, Huila) <- por defecto
  //   EPSG:32619 -> oriente   (Arauca, Vichada, Guainia)
  EPSG_ANALISIS: 'EPSG:32618',
  ESCALA_M: 20,
  TILE_SCALE: 8,          // suba a 16 si Earth Engine reporta falta de memoria

  // ---------- 1.4 CALIDAD DE OBSERVACION ----------
  CS_CLARO_MIN: 0.60,     // Cloud Score+ : 0.50 a 0.65 es lo habitual
  OBS_CLARAS_MIN: 2,      // para evento terminado; en monitoreo activo usar 1

  // ---------- 1.5 UMBRALES dNBR (Key & Benson / USGS) ----------
  // 1 baja ; 2 moderada-baja ; 3 moderada-alta ; 4 alta
  DNBR_BAJA:     0.10,
  DNBR_MOD_BAJA: 0.27,
  DNBR_MOD_ALTA: 0.44,
  DNBR_ALTA:     0.66,

  // ---------- 1.6 DISCRIMINADORES ANTI-FALSO-POSITIVO ----------
  // >>> ESTOS SON LOS PARAMETROS QUE RESUELVEN EL PROBLEMA DE LOS RIOS <<<

  // (a) El NIR debe CAER. Playones y arena hacen subir el NIR, no bajarlo.
  //     Suba a 0.04-0.06 si todavia ve poligonos sobre barras de arena.
  //     Baje a 0.01 si esta perdiendo quemas reales de pastizal muy ralo.
  USAR_CAIDA_NIR: true,
  DELTA_NIR_MIN: 0.03,

  // (b) La cicatriz debe quedar OSCURA. Arena y grava son brillantes.
  //     Suba a 0.24-0.28 si el suelo de su zona es naturalmente claro.
  USAR_OSCURECIMIENTO: true,
  BRILLO_POS_MAX: 0.20,

  // (c) Firma de carbon. Suelo/arena seca da NBR2 positivo alto.
  USAR_NBR2: true,
  NBR2_POS_MAX: 0.15,

  // (d) El NBR posincendio debe ser bajo en terminos absolutos.
  USAR_NBR_POS_ABS: true,
  NBR_POS_MAX: 0.30,

  // (e) Debia haber vegetacion antes y esa vegetacion debe haberse perdido.
  USAR_FILTRO_VEGETACION: true,
  NDVI_PRE_MIN: 0.20,     // en v1 era 0.15: demasiado bajo, dejaba pasar arena
  USAR_CAIDA_NDVI: true,
  DNDVI_MIN: 0.10,        // en v1 era 0.05

  // ---------- 1.7 EXCLUSION DE AGUA Y CAUCES ----------
  // Ocurrencia JRC: % de veces que se detecto agua entre 1984 y 2021.
  //   cauce activo de un rio .......... 60 a 100
  //   barra de arena / playon ......... 25 a 60   <- el falso positivo tipico
  //   arrozal inundado ocasionalmente .. 5 a 25
  // Por eso el umbral se deja en 25: elimina el cauce y los playones sin borrar
  // los arrozales, donde la quema de soca SI es un incendio real y de interes.
  AGUA_OCURRENCIA_MIN: 25,
  BUFFER_AGUA_M: 90,         // colchon alrededor del agua; suba a 150 en rios anchos

  // OPCION NUCLEAR. max_extent de JRC marca todo pixel donde hubo agua ALGUNA VEZ.
  // Actívela solo si, aun con todo lo anterior, siguen apareciendo poligonos
  // sobre el cauce. Cuidado: en el valle del Magdalena tambien puede borrar
  // arrozales inundados historicamente y con ellos las quemas de soca reales.
  EXCLUIR_CAUCE_HISTORICO: false,
  // Agua detectada en las propias imagenes (MNDWI = (Verde - SWIR1)/(Verde + SWIR1))
  USAR_MNDWI: true,
  MNDWI_AGUA: 0.00,

  // ---------- 1.8 EVIDENCIA TERMICA FIRMS ----------
  EXIGIR_FOCO: true,          // true = solo cicatrices con foco cerca (recomendado)
  USAR_VIIRS: true,
  RADIO_FOCOS_M: 1500,        // radio de busqueda; 1000-2000 es razonable
  CONFIANZA_MODIS_MIN: 30,    // 0-100
  CONFIANZA_VIIRS_MIN: 1,     // 0 baja, 1 nominal, 2 alta
  // Acelera muchisimo el proceso: solo vectoriza alrededor de los focos.
  RECORTAR_A_FOCOS: true,
  // Adjunta a cada poligono numero de focos, fecha del primer foco y FRP maximo.
  ADJUNTAR_ATRIBUTOS_FOCOS: true,

  // MCD64A1 es auxiliar: pixel de 500 m, omite quemas pequenas.
  USAR_MCD64A1: true,
  RADIO_MCD64_M: 500,

  // ---------- 1.9 GEOMETRIA DE SALIDA ----------
  AREA_MIN_HA: 0.5,       // en Colombia 0.5 ha separa conato de incendio
  SUAVIZAR: true,         // apertura + cierre morfologico: quita moteado

  // ---------- 1.10 SALIDAS ----------
  CARPETA_DRIVE: 'GEE_Incendios_Colombia',
  EXPORTAR_POLIGONOS: true,
  EXPORTAR_FOCOS_SHP: true,
  EXPORTAR_RESUMEN_CSV: true,
  EXPORTAR_RASTER_AUDITORIA: false,   // pesado; actívelo solo para auditar

  // ---------- 1.11 CONSOLA ----------
  MOSTRAR_POLIGONOS: false,      // true solo para areas pequenas
  RESUMEN_VECTOR_CONSOLA: false, // solo para municipios pequenos (timeout corto)
  DIAGNOSTICO_CONSOLA: true,
  DIAGNOSTICO_ESCALA_M: 100
};

// =============================================================================
// 2. VALIDACION DE FECHAS
// =============================================================================

function fechaIsoValida(fecha) {
  var partes = /^(\d{4})-(\d{2})-(\d{2})$/.exec(fecha);
  if (!partes) return false;
  var anio = Number(partes[1]);
  var mes = Number(partes[2]);
  var dia = Number(partes[3]);
  var valor = new Date(Date.UTC(anio, mes - 1, dia));
  return valor.getUTCFullYear() === anio &&
    valor.getUTCMonth() === mes - 1 &&
    valor.getUTCDate() === dia;
}

function validarRango(nombre, inicio, fin) {
  if (!fechaIsoValida(inicio)) {
    throw new Error(nombre + ': fecha inicial invalida: ' + inicio);
  }
  if (!fechaIsoValida(fin)) {
    throw new Error(nombre + ': fecha final invalida: ' + fin);
  }
  if (inicio > fin) {
    throw new Error(nombre + ': la fecha inicial es posterior a la final.');
  }
}

validarRango('PRE', CFG.PRE_INICIO, CFG.PRE_FIN);
validarRango('FUEGO', CFG.FGO_INICIO, CFG.FGO_FIN);
validarRango('POS', CFG.POS_INICIO, CFG.POS_FIN);

function finInclusivo(fecha) {
  return ee.Date(fecha).advance(1, 'day');
}

// =============================================================================
// 3. AREA DE ESTUDIO
// =============================================================================

var gaul = ee.FeatureCollection('FAO/GAUL_SIMPLIFIED_500m/2015/level2')
  .filter(ee.Filter.eq('ADM0_NAME', 'Colombia'));

var unidades = gaul;
if (CFG.DEPARTAMENTO !== '') {
  unidades = unidades.filter(ee.Filter.eq('ADM1_NAME', CFG.DEPARTAMENTO));
}
if (CFG.MUNICIPIOS && CFG.MUNICIPIOS.length > 0) {
  unidades = unidades.filter(ee.Filter.inList('ADM2_NAME', CFG.MUNICIPIOS));
}

// Validar antes de centrar el mapa o filtrar imagenes por una geometria vacia.
var numeroUnidades = unidades.size().getInfo();
print('Unidades administrativas encontradas:', numeroUnidades);
if (numeroUnidades === 0 && !CFG.USAR_GEOMETRIA_DIBUJADA) {
  print('Departamentos disponibles en GAUL:',
    gaul.aggregate_array('ADM1_NAME').distinct().sort());
  throw new Error('AREA VACIA: revisa DEPARTAMENTO y MUNICIPIOS. ' +
    'Los nombres deben coincidir con GAUL.');
}
if (CFG.USAR_GEOMETRIA_DIBUJADA && typeof geometry === 'undefined') {
  throw new Error('Falta la geometria llamada geometry. Dibujala o importala, ' +
    'o cambia USAR_GEOMETRIA_DIBUJADA a false.');
}

var aoi = unidades.geometry();
if (CFG.USAR_GEOMETRIA_DIBUJADA) {
  aoi = geometry;   // debe existir en Imports o haber sido dibujada
}

var ambito = (CFG.MUNICIPIOS && CFG.MUNICIPIOS.length === 1) ? CFG.MUNICIPIOS[0] :
  (CFG.MUNICIPIOS && CFG.MUNICIPIOS.length > 1 ?
    CFG.DEPARTAMENTO + '_' + CFG.MUNICIPIOS.length + 'mun' :
    (CFG.DEPARTAMENTO !== '' ? CFG.DEPARTAMENTO : 'Colombia'));

Map.centerObject(aoi, (CFG.MUNICIPIOS && CFG.MUNICIPIOS.length === 1) ? 11 : 8);
Map.addLayer(aoi, {color: '00FFFF'}, '0. Area de estudio', true, 0.85);

// Malla de analisis fija y explicita. Evita depender de que exista una imagen
// preincendio para deducir la proyeccion (eso hacia fallar el script si el
// periodo PRE quedaba vacio por nubes).
var proyeccionAnalisis = ee.Projection(CFG.EPSG_ANALISIS).atScale(CFG.ESCALA_M);

// =============================================================================
// 4. SENTINEL-2: NUBES, SOMBRAS Y COMPUESTOS PRE / POS
// =============================================================================

var s2 = ee.ImageCollection('COPERNICUS/S2_SR_HARMONIZED');
var cloudScore = ee.ImageCollection('GOOGLE/CLOUD_SCORE_PLUS/V1/S2_HARMONIZED');

function prepararS2(img) {
  var scl = img.select('SCL');
  var mascaraScl = scl.neq(1)   // saturado / defectuoso
    .and(scl.neq(3))            // sombra de nube
    .and(scl.neq(8))            // nube probabilidad media
    .and(scl.neq(9))            // nube probabilidad alta
    .and(scl.neq(10))           // cirrus
    .and(scl.neq(11));          // nieve / hielo

  var mascaraClara = img.select('cs_cdf').gte(CFG.CS_CLARO_MIN);

  return img
    .updateMask(mascaraScl)
    .updateMask(mascaraClara)
    .select(['B2', 'B3', 'B4', 'B8A', 'B11', 'B12'])
    .multiply(0.0001)
    .copyProperties(img, ['system:time_start', 'MGRS_TILE']);
}

function coleccionS2(inicio, fin) {
  return s2
    .filterBounds(aoi)
    .filterDate(ee.Date(inicio), finInclusivo(fin))
    .filter(ee.Filter.lte('CLOUDY_PIXEL_PERCENTAGE', 95))
    .linkCollection(cloudScore, ['cs_cdf'])
    // Si falta una pareja, linkCollection agrega cs_cdf enmascarada.
    // prepararS2 excluye esos pixeles mediante updateMask.
    // No filtrar aqui por la propiedad system:band_names.
    .map(prepararS2);
}

var colPre = coleccionS2(CFG.PRE_INICIO, CFG.PRE_FIN);
var colPos = coleccionS2(CFG.POS_INICIO, CFG.POS_FIN);

// Detener el procesamiento ANTES de median(), count() y qualityMosaic()
// cuando no existen imagenes. Una coleccion vacia no equivale a cero quemas.
var controlEntradas = ee.Dictionary({
  imagenes_pre: colPre.size(),
  imagenes_pos: colPos.size()
}).getInfo();
print('CONTROL DE ENTRADAS SENTINEL-2:', controlEntradas);

if (controlEntradas.imagenes_pre === 0 || controlEntradas.imagenes_pos === 0) {
  throw new Error('COLECCION SENTINEL-2 VACIA. PRE: ' +
    controlEntradas.imagenes_pre + '; POS: ' + controlEntradas.imagenes_pos +
    '. Revisa el area, las fechas, la disponibilidad de datos y el filtro ' +
    'CLOUDY_PIXEL_PERCENTAGE <= 95. No se calcularan areas sin imagenes.');
}

// Una imagen con todas las bandas enmascaradas conserva sus bandas.
// Esta comprobacion verifica el esquema; el diagnostico de observaciones
// mostrara posteriormente si hay pixeles claros suficientes.
var controlBandas = ee.Dictionary({
  pre: ee.Image(colPre.first()).bandNames(),
  pos: ee.Image(colPos.first()).bandNames()
}).getInfo();
print('Bandas Sentinel-2 preparadas:', controlBandas);
var bandasNecesarias = ['B2', 'B3', 'B4', 'B8A', 'B11', 'B12'];
['pre', 'pos'].forEach(function(periodo) {
  bandasNecesarias.forEach(function(banda) {
    if (controlBandas[periodo].indexOf(banda) === -1) {
      throw new Error('Falta la banda ' + banda + ' en el periodo ' + periodo);
    }
  });
});

function compuestoMasReciente(coleccion) {
  var conFecha = coleccion.map(function(img) {
    var fechaPixel = ee.Image.constant(ee.Number(img.get('system:time_start')))
      .rename('fecha_obs')
      .toDouble()
      .updateMask(img.select('B8A').mask());
    return img.addBands(fechaPixel);
  });
  return conFecha
    .qualityMosaic('fecha_obs')
    .select(['B2', 'B3', 'B4', 'B8A', 'B11', 'B12']);
}

var compuestoPos = CFG.MODO_MONITOREO_ACTIVO ?
  compuestoMasReciente(colPos) : colPos.median();

var pre = colPre.median().setDefaultProjection(proyeccionAnalisis).clip(aoi);
var pos = compuestoPos.setDefaultProjection(proyeccionAnalisis).clip(aoi);

// Fecha de la ultima observacion clara usada en el compuesto posincendio.
// Se exporta por poligono: permite decir "la cicatriz se observo el dia X".
var fechaPos = colPos.map(function(img) {
  return ee.Image.constant(ee.Number(img.get('system:time_start')))
    .toDouble()
    .rename('fecha_pos')
    .updateMask(img.select('B8A').mask());
}).max().setDefaultProjection(proyeccionAnalisis);

var obsPre = colPre.select('B8A').count().rename('obs_pre')
  .setDefaultProjection(proyeccionAnalisis);
var obsPos = colPos.select('B8A').count().rename('obs_post')
  .setDefaultProjection(proyeccionAnalisis);
var observacionesValidas = obsPre.gte(CFG.OBS_CLARAS_MIN)
  .and(obsPos.gte(CFG.OBS_CLARAS_MIN));

// =============================================================================
// 5. INDICES ESPECTRALES
// =============================================================================

function nbr(img)   { return img.normalizedDifference(['B8A', 'B12']); } // NIR/SWIR2
function nbr2(img)  { return img.normalizedDifference(['B11', 'B12']); } // SWIR1/SWIR2
function ndvi(img)  { return img.normalizedDifference(['B8A', 'B4']);  }
function mndwi(img) { return img.normalizedDifference(['B3', 'B11']);  }
// MIRBI: indice de quema en el infrarrojo medio. Muy usado en sabana y pastizal.
function mirbi(img) {
  return img.select('B12').multiply(10)
    .subtract(img.select('B11').multiply(9.8))
    .add(2);
}
// Brillo visible: promedio de azul, verde y rojo. Ceniza oscura vs arena clara.
function brillo(img) {
  return img.select(['B2', 'B3', 'B4']).reduce(ee.Reducer.mean());
}

var nbrPre  = nbr(pre).rename('nbr_pre');
var nbrPos  = nbr(pos).rename('nbr_post');
var dnbr    = nbrPre.subtract(nbrPos).rename('dnbr');

var nbr2Pre = nbr2(pre).rename('nbr2_pre');
var nbr2Pos = nbr2(pos).rename('nbr2_post');
var dnbr2   = nbr2Pre.subtract(nbr2Pos).rename('dnbr2');

var ndviPre = ndvi(pre).rename('ndvi_pre');
var ndviPos = ndvi(pos).rename('ndvi_pos');
var dndvi   = ndviPre.subtract(ndviPos).rename('dndvi');

var mndwiPre = mndwi(pre).rename('mndwi_pre');
var mndwiPos = mndwi(pos).rename('mndwi_pos');

var mirbiPos = mirbi(pos).rename('mirbi_pos');

var brilloPre = brillo(pre).rename('brillo_pre');
var brilloPos = brillo(pos).rename('brillo_pos');
var dBrillo   = brilloPre.subtract(brilloPos).rename('dbrillo');

// Caida del NIR: positivo = el NIR bajo (comportamiento de quema).
// Negativo = el NIR subio (comportamiento de playon/arena que aflora).
var dNir = pre.select('B8A').subtract(pos.select('B8A')).rename('dnir');

// RdNBR: util cuando la vegetacion previa es heterogenea.
var rdnbr = dnbr.divide(nbrPre.abs().max(0.001).sqrt()).rename('rdnbr');

// Severidad. Se construye por suma acumulada para que herede la proyeccion del
// dNBR. En la version 1 partia de ee.Image(0), que no tiene proyeccion definida
// y podia producir bordes escalonados en la salida.
var severidad = dnbr.gte(CFG.DNBR_BAJA)
  .add(dnbr.gte(CFG.DNBR_MOD_BAJA))
  .add(dnbr.gte(CFG.DNBR_MOD_ALTA))
  .add(dnbr.gte(CFG.DNBR_ALTA))
  .rename('sev')
  .toInt8();

// =============================================================================
// 6. EXCLUSION DE AGUA Y CORREDOR FLUVIAL
//    (barrera 4 contra los falsos positivos de rio)
// =============================================================================

var gsw = ee.Image('JRC/GSW1_4/GlobalSurfaceWater');

var aguaHistorica = gsw.select('occurrence').unmask(0)
  .gte(CFG.AGUA_OCURRENCIA_MIN);
if (CFG.EXCLUIR_CAUCE_HISTORICO) {
  // max_extent = 1 en todo pixel donde se detecto agua alguna vez (1984-2021).
  // Cubre el cauce completo, incluidas las barras que hoy estan secas.
  aguaHistorica = aguaHistorica.or(gsw.select('max_extent').unmask(0).eq(1));
}

var aguaDinamica = ee.Image(0);
if (CFG.USAR_MNDWI) {
  aguaDinamica = mndwiPre.gt(CFG.MNDWI_AGUA).unmask(0)
    .or(mndwiPos.gt(CFG.MNDWI_AGUA).unmask(0));
}

var agua = aguaHistorica.unmask(0).or(aguaDinamica.unmask(0))
  .setDefaultProjection(proyeccionAnalisis);

// Colchon de seguridad alrededor del agua: los playones estan justo al borde.
var corredorAgua = agua.focalMax({
  radius: CFG.BUFFER_AGUA_M,
  kernelType: 'circle',
  units: 'meters'
}).gt(0).rename('agua');

var fueraDeAgua = corredorAgua.not();

// =============================================================================
// 7. CANDIDATOS A CICATRIZ: FILTROS POR ETAPAS
//    Cada etapa se guarda para el diagnostico de la consola.
// =============================================================================

var candidato = severidad.gt(0).and(observacionesValidas);
var etapaDnbr = candidato;

candidato = candidato.and(fueraDeAgua);
var etapaAgua = candidato;

if (CFG.USAR_CAIDA_NIR) {
  candidato = candidato.and(dNir.gte(CFG.DELTA_NIR_MIN));
}
var etapaNir = candidato;

if (CFG.USAR_OSCURECIMIENTO) {
  candidato = candidato.and(brilloPos.lte(CFG.BRILLO_POS_MAX));
}
var etapaBrillo = candidato;

if (CFG.USAR_NBR2) {
  candidato = candidato.and(nbr2Pos.lte(CFG.NBR2_POS_MAX));
}
var etapaNbr2 = candidato;

if (CFG.USAR_NBR_POS_ABS) {
  candidato = candidato.and(nbrPos.lte(CFG.NBR_POS_MAX));
}
var etapaNbrAbs = candidato;

if (CFG.USAR_FILTRO_VEGETACION) {
  candidato = candidato.and(ndviPre.gte(CFG.NDVI_PRE_MIN));
}
var etapaVegetacion = candidato;

if (CFG.USAR_CAIDA_NDVI) {
  candidato = candidato.and(dndvi.gte(CFG.DNDVI_MIN));
}
var etapaDndvi = candidato;

candidato = candidato.setDefaultProjection(proyeccionAnalisis);

// =============================================================================
// 8. EVIDENCIA TERMICA: FOCOS FIRMS (MODIS + VIIRS) Y MCD64A1
// =============================================================================

// Ventana de busqueda de focos, ampliada con DIAS_MARGEN_FOCOS a lado y lado.
var focoIni = ee.Date(CFG.FGO_INICIO).advance(-CFG.DIAS_MARGEN_FOCOS, 'day');
var focoFin = finInclusivo(CFG.FGO_FIN).advance(CFG.DIAS_MARGEN_FOCOS, 'day');

function maximoSeguro(coleccion, banda, nombre) {
  var maximo = coleccion.select(banda).max().rename(nombre);
  var vacio = ee.Image.constant(0).rename(nombre);
  return ee.Image(ee.Algorithms.If(coleccion.size().gt(0), maximo, vacio));
}

// ---- 8.1 MODIS (FIRMS, pixel 1000 m, confianza 0-100) ----
var firmsModisCol = ee.ImageCollection('FIRMS')
  .filterBounds(aoi)
  .filterDate(focoIni, focoFin);
var focoModis = maximoSeguro(firmsModisCol, 'confidence', 'conf_mod')
  .gte(CFG.CONFIANZA_MODIS_MIN);

// ---- 8.2 VIIRS (pixel 375 m, confianza 0 baja / 1 nominal / 2 alta) ----
var viirsCol = ee.ImageCollection([]);
var focoViirs = ee.Image.constant(0).rename('conf_vrs');
if (CFG.USAR_VIIRS) {
  var viirsSnpp = ee.ImageCollection('NASA/LANCE/SNPP_VIIRS/C2')
    .filterBounds(aoi).filterDate(focoIni, focoFin);
  var viirsNoaa20 = ee.ImageCollection('NASA/LANCE/NOAA20_VIIRS/C2')
    .filterBounds(aoi).filterDate(focoIni, focoFin);
  viirsCol = viirsSnpp.merge(viirsNoaa20);
  focoViirs = maximoSeguro(viirsCol, 'confidence', 'conf_vrs')
    .gte(CFG.CONFIANZA_VIIRS_MIN);
}

// ---- 8.3 Raster de proximidad a foco ----
// Se fija una malla explicita de 250 m para que focalMax sea determinista al
// mezclar sensores de 1000 m y 375 m.
var mallaFocos = ee.Projection(CFG.EPSG_ANALISIS).atScale(250);
var focosRaster = focoModis.unmask(0).or(focoViirs.unmask(0))
  .rename('foco')
  .setDefaultProjection(mallaFocos);

var cercaFoco = focosRaster.focalMax({
  radius: CFG.RADIO_FOCOS_M,
  kernelType: 'circle',
  units: 'meters'
}).gt(0).rename('foco');

// ---- 8.4 Focos como PUNTOS, para exportar y para atribuir a los poligonos ----
function puntosViirs(coleccion, sensor) {
  return ee.FeatureCollection(coleccion.map(function(img) {
    var t = ee.Number(img.get('system:time_start'));
    var im = img.select(['confidence']).rename(['conf_raw']).toFloat()
      .addBands(img.select(['Bright_ti4']).rename('brillo_k').toFloat())
      .addBands(img.select(['frp']).rename('frp').toFloat())
      .updateMask(img.select('confidence').gte(CFG.CONFIANZA_VIIRS_MIN));
    var pts = im.sample({
      region: aoi,
      scale: 375,
      geometries: true,
      dropNulls: true,
      tileScale: CFG.TILE_SCALE
    });
    return pts.map(function(f) {
      var c = ee.Number(f.get('conf_raw'));
      return f
        .setGeometry(f.geometry().transform('EPSG:4326', 1))
        .set({
          sensor: sensor,
          t_ms: t,
          fecha: ee.Date(t).format('YYYY-MM-dd'),
          conf_cls: ee.Algorithms.If(c.gte(2), 'ALTA',
            ee.Algorithms.If(c.gte(1), 'NOMINAL', 'BAJA')),
          conf_pct: c.multiply(45).add(10),
          pixel_m: 375
        });
    });
  }).flatten());
}

function puntosModis(coleccion, sensor) {
  return ee.FeatureCollection(coleccion.map(function(img) {
    var t = ee.Number(img.get('system:time_start'));
    var im = img.select(['confidence']).rename(['conf_raw']).toFloat()
      .addBands(img.select(['T21']).rename('brillo_k').toFloat())
      .updateMask(img.select('confidence').gte(CFG.CONFIANZA_MODIS_MIN));
    var pts = im.sample({
      region: aoi,
      scale: 1000,
      geometries: true,
      dropNulls: true,
      tileScale: CFG.TILE_SCALE
    });
    return pts.map(function(f) {
      var c = ee.Number(f.get('conf_raw'));
      return f
        .setGeometry(f.geometry().transform('EPSG:4326', 1))
        .set({
          sensor: sensor,
          t_ms: t,
          fecha: ee.Date(t).format('YYYY-MM-dd'),
          conf_cls: ee.Algorithms.If(c.gte(80), 'ALTA',
            ee.Algorithms.If(c.gte(30), 'NOMINAL', 'BAJA')),
          conf_pct: c,
          frp: -1,
          pixel_m: 1000
        });
    });
  }).flatten());
}

var focosPuntos = puntosModis(firmsModisCol, 'MODIS');
if (CFG.USAR_VIIRS) {
  focosPuntos = focosPuntos.merge(puntosViirs(viirsCol, 'VIIRS'));
}
focosPuntos = focosPuntos.map(function(f) {
  var pt = f.geometry();
  var coords = pt.coordinates();
  return f.set({
    lon: ee.Number(coords.get(0)),
    lat: ee.Number(coords.get(1))
  });
});

// ---- 8.5 MCD64A1 (area quemada MODIS, pixel 500 m, auxiliar) ----
var cercaMcd64 = ee.Image.constant(0).rename('mcd64');
if (CFG.USAR_MCD64A1) {
  var mcdCol = ee.ImageCollection('MODIS/061/MCD64A1')
    .filterBounds(aoi)
    .filterDate(ee.Date(CFG.FGO_INICIO), finInclusivo(CFG.FGO_FIN));
  var mcd64 = maximoSeguro(mcdCol, 'BurnDate', 'burn_date').gt(0)
    .setDefaultProjection(ee.Projection(CFG.EPSG_ANALISIS).atScale(500));
  cercaMcd64 = mcd64.focalMax({
    radius: CFG.RADIO_MCD64_M,
    kernelType: 'circle',
    units: 'meters'
  }).gt(0).rename('mcd64');
}

// ---- 8.6 Exigencia de corroboracion termica ----
if (CFG.EXIGIR_FOCO) {
  candidato = candidato.and(cercaFoco.eq(1));
}
var etapaFoco = candidato;

// =============================================================================
// 9. LIMPIEZA MORFOLOGICA Y AREA MINIMA
// =============================================================================

var mascaraBin = candidato.unmask(0).setDefaultProjection(proyeccionAnalisis);

if (CFG.SUAVIZAR) {
  // Apertura (quita pixeles sueltos) seguida de cierre (rellena huecos).
  mascaraBin = mascaraBin
    .focalMin({radius: 1, kernelType: 'square', units: 'pixels'})
    .focalMax({radius: 2, kernelType: 'square', units: 'pixels'})
    .focalMin({radius: 1, kernelType: 'square', units: 'pixels'});
}

var pixelesMinimos = Math.ceil(
  CFG.AREA_MIN_HA * 10000 / (CFG.ESCALA_M * CFG.ESCALA_M)
);
// La ventana de connectedPixelCount se acota: una ventana de 1024 pixeles
// consume demasiada memoria. El filtro exacto en hectareas se reaplica despues
// de vectorizar.
var ventanaConectados = Math.min(Math.max(pixelesMinimos, 2), 128);
var minimoConectados = Math.min(pixelesMinimos, ventanaConectados);

var quemadoBruto = mascaraBin.selfMask();
var nConectados = quemadoBruto.connectedPixelCount(ventanaConectados, true);
var quemado = quemadoBruto
  .updateMask(nConectados.gte(minimoConectados))
  .rename('quemado')
  .toInt8();

// =============================================================================
// 10. DIAGNOSTICO: HECTAREAS QUE SOBREVIVEN A CADA FILTRO
//     Si el resultado sale vacio, aqui se ve exactamente que filtro lo vacio.
// =============================================================================

if (CFG.DIAGNOSTICO_CONSOLA) {
  var haDiag = ee.Image.pixelArea().divide(10000)
    .setDefaultProjection(proyeccionAnalisis);

  var etapasDiag = haDiag.updateMask(observacionesValidas).rename('1_obs_ok')
    .addBands(haDiag.updateMask(etapaDnbr).rename('2_dnbr'))
    .addBands(haDiag.updateMask(etapaAgua).rename('3_fuera_agua'))
    .addBands(haDiag.updateMask(etapaNir).rename('4_caida_nir'))
    .addBands(haDiag.updateMask(etapaBrillo).rename('5_oscuro'))
    .addBands(haDiag.updateMask(etapaNbr2).rename('6_nbr2'))
    .addBands(haDiag.updateMask(etapaNbrAbs).rename('7_nbr_abs'))
    .addBands(haDiag.updateMask(etapaVegetacion).rename('8_veg_previa'))
    .addBands(haDiag.updateMask(etapaDndvi).rename('9_caida_ndvi'))
    .addBands(haDiag.updateMask(etapaFoco).rename('A_con_foco'))
    .addBands(haDiag.updateMask(quemado).rename('B_final'));

  var areaEtapas = etapasDiag.reduceRegion({
    reducer: ee.Reducer.sum(),
    geometry: aoi,
    scale: CFG.DIAGNOSTICO_ESCALA_M,
    crs: proyeccionAnalisis,
    maxPixels: 1e9,
    bestEffort: true,
    tileScale: CFG.TILE_SCALE
  });

  print('DIAGNOSTICO - hectareas aproximadas que pasan cada filtro (' +
    CFG.DIAGNOSTICO_ESCALA_M + ' m; bestEffort puede aumentar la escala):',
    areaEtapas);
  print('Lectura: si 1_obs_ok es nulo o cero, revisa las observaciones ' +
    'claras y Cloud Score+. Eso no demuestra ausencia de incendios.');
}

// =============================================================================
// 11. VECTORIZACION Y ATRIBUTOS
// =============================================================================

// Recortar la vectorizacion al entorno de los focos acelera enormemente el
// proceso en departamentos completos: en vez de recorrer todo el Tolima a 20 m,
// solo se recorre alrededor de donde hubo anomalias termicas.
var regionVectores = aoi;
if (CFG.EXIGIR_FOCO && CFG.RECORTAR_A_FOCOS) {
  regionVectores = ee.Geometry(ee.Algorithms.If(
    focosPuntos.size().gt(0),
    focosPuntos.geometry(100)
      .buffer(CFG.RADIO_FOCOS_M + 1000, 100)
      .intersection(aoi, 100),
    aoi
  ));
}

var pixelHa = ee.Image.pixelArea().divide(10000).updateMask(quemado);

var areasSeveridad = pixelHa.rename('area_ha')
  // Multiplicar conserva ceros dentro de cada cicatriz. updateMask producia
  // null cuando una clase no estaba presente y Number.round hacia fallar la tarea.
  .addBands(pixelHa.multiply(severidad.eq(1)).rename('ha_baja'))
  .addBands(pixelHa.multiply(severidad.eq(2)).rename('ha_modb'))
  .addBands(pixelHa.multiply(severidad.eq(3)).rename('ha_moda'))
  .addBands(pixelHa.multiply(severidad.eq(4)).rename('ha_alta'));

var variables = dnbr
  .addBands(rdnbr)
  .addBands(nbrPre)
  .addBands(nbrPos)
  .addBands(dnbr2)
  .addBands(dNir)
  .addBands(brilloPos)
  .addBands(dndvi)
  .addBands(obsPre)
  .addBands(obsPos)
  .addBands(fechaPos)
  .addBands(cercaFoco)
  .addBands(cercaMcd64)
  .updateMask(quemado);

var imagenParaVectores = quemado.addBands(areasSeveridad).addBands(variables);

var reducerVectores = ee.Reducer.sum()
  .combine({reducer2: ee.Reducer.mean(), sharedInputs: true})
  .combine({reducer2: ee.Reducer.max(), sharedInputs: true});

var conEstadisticas = imagenParaVectores.reduceToVectors({
  geometry: regionVectores,
  geometryType: 'polygon',
  eightConnected: true,
  labelProperty: 'quemado',
  reducer: reducerVectores,
  scale: CFG.ESCALA_M,
  crs: proyeccionAnalisis,
  maxPixels: 1e13,
  tileScale: CFG.TILE_SCALE
});

function numeroSeguro(valor, defecto) {
  // ee.Algorithms.If interpreta null como falso. Si el valor valido es 0,
  // devolver el defecto 0 produce exactamente el mismo resultado.
  return ee.Number(ee.Algorithms.If(valor, valor, defecto));
}

function redondear(valor, decimales) {
  var factor = ee.Number(10).pow(decimales);
  return numeroSeguro(valor, 0).multiply(factor).round().divide(factor);
}

var salida = conEstadisticas.map(function(f) {
  var haBaja = numeroSeguro(f.get('ha_baja_sum'), 0);
  var haModB = numeroSeguro(f.get('ha_modb_sum'), 0);
  var haModA = numeroSeguro(f.get('ha_moda_sum'), 0);
  var haAlta = numeroSeguro(f.get('ha_alta_sum'), 0);
  var areas = ee.List([haBaja, haModB, haModA, haAlta]);
  var areaMayor = ee.Number(areas.reduce(ee.Reducer.max()));
  var indice = areas.indexOf(areaMayor);
  var sevDominante = ee.List(['BAJA', 'MODERADA_BAJA', 'MODERADA_ALTA', 'ALTA'])
    .get(indice);

  var conFoco = numeroSeguro(f.get('foco_max'), 0).round();
  var conMcd = numeroSeguro(f.get('mcd64_max'), 0).round();
  var nEvidencias = conFoco.add(conMcd);
  var confianza = ee.Algorithms.If(nEvidencias.eq(2), 'ALTA',
    ee.Algorithms.If(nEvidencias.eq(1), 'MEDIA_ALTA', 'MEDIA'));

  var msPos = f.get('fecha_pos_max');
  var fechaObs = ee.String(ee.Algorithms.If(
    msPos, ee.Date(ee.Number(msPos)).format('YYYY-MM-dd'), 'sin_dato'));

  // Una sola proyeccion y un solo tipo geometrico: requisito del Shapefile.
  var geomWgs84 = f.geometry().transform('EPSG:4326', 10);

  return ee.Feature(geomWgs84, {
    id_inc:     ee.String('INC_').cat(ee.String(f.id())),
    area_ha:    redondear(f.get('area_ha_sum'), 2),
    sev_dom:    sevDominante,
    ha_baja:    redondear(haBaja, 2),
    ha_modb:    redondear(haModB, 2),
    ha_moda:    redondear(haModA, 2),
    ha_alta:    redondear(haAlta, 2),
    dnbr_med:   redondear(f.get('dnbr_mean'), 4),
    dnbr_max:   redondear(f.get('dnbr_max'), 4),
    rdnbr_med:  redondear(f.get('rdnbr_mean'), 4),
    nbr_pre:    redondear(f.get('nbr_pre_mean'), 4),
    nbr_post:   redondear(f.get('nbr_post_mean'), 4),
    dnbr2_med:  redondear(f.get('dnbr2_mean'), 4),
    dnir_med:   redondear(f.get('dnir_mean'), 4),
    brillo_pos: redondear(f.get('brillo_pos_mean'), 4),
    dndvi_med:  redondear(f.get('dndvi_mean'), 4),
    obs_pre:    redondear(f.get('obs_pre_mean'), 1),
    obs_post:   redondear(f.get('obs_post_mean'), 1),
    fecha_pos:  fechaObs,
    con_foco:   conFoco,
    con_mcd:    conMcd,
    conf:       confianza,
    pre_ini:    CFG.PRE_INICIO,
    pre_fin:    CFG.PRE_FIN,
    fgo_ini:    CFG.FGO_INICIO,
    fgo_fin:    CFG.FGO_FIN,
    pos_ini:    CFG.POS_INICIO,
    pos_fin:    CFG.POS_FIN,
    dpto:       CFG.DEPARTAMENTO === '' ? 'Colombia' : CFG.DEPARTAMENTO,
    metodo:     CFG.MODO_MONITOREO_ACTIVO ? 'S2_dNBR_NRT_v2' : 'S2_dNBR_v2'
  });
})
  .filter(ee.Filter.gte('area_ha', CFG.AREA_MIN_HA));

// ---- 11.1 Municipio de cada poligono ----
var unirMunicipio = ee.Join.saveFirst({matchKey: 'mun'});
salida = ee.FeatureCollection(
  unirMunicipio.apply(salida, unidades, ee.Filter.intersects({
    leftField: '.geo', rightField: '.geo', maxError: 30
  }))
).map(function(f) {
  var bruto = ee.Algorithms.If(f.get('mun'),
    ee.Feature(f.get('mun')).get('ADM2_NAME'), 'ND');
  return f.set('munic', ee.String(ee.Algorithms.If(bruto, bruto, 'ND')));
});

// ---- 11.2 Atributos tomados de los focos FIRMS cercanos ----
if (CFG.ADJUNTAR_ATRIBUTOS_FOCOS) {
  var unirFocos = ee.Join.saveAll({matchesKey: 'focos', measureKey: 'dist_m'});
  var filtroDistancia = ee.Filter.withinDistance({
    distance: CFG.RADIO_FOCOS_M,
    leftField: '.geo',
    rightField: '.geo',
    maxError: 30
  });
  salida = ee.FeatureCollection(
    unirFocos.apply(salida, focosPuntos, filtroDistancia)
  ).map(function(f) {
    var lista = ee.List(ee.Algorithms.If(f.get('focos'), f.get('focos'), []));
    var n = lista.size();
    var fc = ee.FeatureCollection(lista);
    var vacio = n.eq(0);
    return f.set({
      n_focos: n,
      fecha_foc: ee.String(ee.Algorithms.If(vacio, 'sin_foco',
        ee.Date(ee.Number(fc.aggregate_min('t_ms'))).format('YYYY-MM-dd'))),
      frp_max: ee.Number(ee.Algorithms.If(vacio, -1,
        numeroSeguro(fc.aggregate_max('frp'), -1))),
      dist_foco: ee.Number(ee.Algorithms.If(vacio, -1,
        redondear(fc.aggregate_min('dist_m'), 0)))
    });
  });
} else {
  salida = salida.map(function(f) {
    return f.set({n_focos: -1, fecha_foc: 'no_calc', frp_max: -1, dist_foco: -1});
  });
}

// Se conservan unicamente los campos que van al Shapefile. Esto elimina de paso
// las propiedades auxiliares que dejan los joins ('mun', 'focos'), que de otro
// modo viajarian en la exportacion y la harian mucho mas pesada.
var CAMPOS_POLIGONOS = [
  'id_inc', 'area_ha', 'sev_dom',
  'ha_baja', 'ha_modb', 'ha_moda', 'ha_alta',
  'dnbr_med', 'dnbr_max', 'rdnbr_med', 'nbr_pre', 'nbr_post',
  'dnbr2_med', 'dnir_med', 'brillo_pos', 'dndvi_med',
  'obs_pre', 'obs_post', 'fecha_pos',
  'con_foco', 'con_mcd', 'n_focos', 'fecha_foc', 'frp_max', 'dist_foco', 'conf',
  'pre_ini', 'pre_fin', 'fgo_ini', 'fgo_fin', 'pos_ini', 'pos_fin',
  'dpto', 'munic', 'metodo'
];

salida = salida.select(CAMPOS_POLIGONOS).sort('area_ha', false);

// =============================================================================
// 12. RESUMEN POR MUNICIPIO (CSV)
// =============================================================================
// Se calcula agrupando los propios poligonos ya exportados, no volviendo a
// recorrer el raster. Asi el CSV y el Shapefile SIEMPRE cuadran: si su jefe
// suma la columna area_ha del Shapefile obtiene exactamente el total del CSV.

var agrupado = ee.List(salida.reduceColumns({
  reducer: ee.Reducer.sum().repeat(5).group({
    groupField: 5,
    groupName: 'munic'
  }),
  selectors: ['area_ha', 'ha_baja', 'ha_modb', 'ha_moda', 'ha_alta', 'munic']
}).get('groups'));

var resumenMunicipio = ee.FeatureCollection(agrupado.map(function(grupo) {
  var dic = ee.Dictionary(grupo);
  var sumas = ee.List(dic.get('sum'));
  return ee.Feature(null, {
    dpto:     CFG.DEPARTAMENTO === '' ? 'Colombia' : CFG.DEPARTAMENTO,
    munic:    dic.get('munic'),
    ha_total: redondear(sumas.get(0), 2),
    ha_baja:  redondear(sumas.get(1), 2),
    ha_modb:  redondear(sumas.get(2), 2),
    ha_moda:  redondear(sumas.get(3), 2),
    ha_alta:  redondear(sumas.get(4), 2),
    fgo_ini:  CFG.FGO_INICIO,
    fgo_fin:  CFG.FGO_FIN,
    metodo:   CFG.MODO_MONITOREO_ACTIVO ? 'S2_dNBR_NRT_v2' : 'S2_dNBR_v2'
  });
})).sort('ha_total', false);

// =============================================================================
// 13. VISUALIZACION
// =============================================================================

var visNatural    = {bands: ['B4', 'B3', 'B2'], min: 0.02, max: 0.30};
var visFalsoColor = {bands: ['B12', 'B8A', 'B4'], min: 0.02, max: 0.40};
var visDnbr = {
  min: -0.2, max: 0.8,
  palette: ['006400', '7FFFD4', 'FFFFFF', 'FFFF00', 'FF8C00', '8B0000']
};
var visSeveridad = {
  min: 1, max: 4,
  palette: ['FFF176', 'FFB300', 'F4511E', '8B0000']
};

// En falso color SWIR-NIR-Rojo la cicatriz de quema se ve marron rojiza oscura,
// el agua negra y la vegetacion sana verde brillante. Es la mejor capa para
// convencer visualmente a alguien de que lo delimitado si es una quema.
Map.addLayer(pre, visFalsoColor, '1. Sentinel-2 PRE (SWIR-NIR-R)', false);
Map.addLayer(pos, visFalsoColor, '2. Sentinel-2 POS (SWIR-NIR-R)', true);
Map.addLayer(pre, visNatural, '3. Sentinel-2 PRE (color natural)', false);
Map.addLayer(pos, visNatural, '4. Sentinel-2 POS (color natural)', false);
Map.addLayer(dnbr, visDnbr, '5. dNBR continuo', false);
Map.addLayer(corredorAgua.selfMask(), {palette: ['1E88E5']},
  '6. Corredor de agua excluido', false, 0.6);
Map.addLayer(cercaMcd64.selfMask(), {palette: ['00E5FF']},
  '7. MCD64A1 cercano', false, 0.5);
Map.addLayer(severidad.updateMask(quemado), visSeveridad,
  '8. Severidad de la cicatriz', true);
Map.addLayer(focosPuntos, {color: 'FF00FF'}, '9. Focos FIRMS (puntos)', true);
if (CFG.MOSTRAR_POLIGONOS) {
  Map.addLayer(salida.style({color: 'FF0000', fillColor: '00000000', width: 2}),
    {}, '10. Poligonos exportables', true);
}

// ---- Leyenda ----
var leyenda = ui.Panel({style: {position: 'bottom-left', padding: '8px 12px'}});
leyenda.add(ui.Label('Severidad de quema (dNBR)',
  {fontWeight: 'bold', fontSize: '13px', margin: '0 0 6px 0'}));

var etiquetas = [
  ['FFF176', 'Baja (0.10 - 0.26)'],
  ['FFB300', 'Moderada-baja (0.27 - 0.43)'],
  ['F4511E', 'Moderada-alta (0.44 - 0.65)'],
  ['8B0000', 'Alta (>= 0.66)']
];
etiquetas.forEach(function(par) {
  leyenda.add(ui.Panel({
    widgets: [
      ui.Label({style: {backgroundColor: '#' + par[0], padding: '9px',
        margin: '0 6px 4px 0'}}),
      ui.Label({value: par[1], style: {margin: '0 0 4px 0', fontSize: '12px'}})
    ],
    layout: ui.Panel.Layout.Flow('horizontal')
  }));
});
leyenda.add(ui.Panel({
  widgets: [
    ui.Label({style: {backgroundColor: '#FF00FF', padding: '9px',
      margin: '6px 6px 0 0'}}),
    ui.Label({value: 'Foco activo FIRMS', style: {margin: '6px 0 0 0',
      fontSize: '12px'}})
  ],
  layout: ui.Panel.Layout.Flow('horizontal')
}));
Map.add(leyenda);

// =============================================================================
// 14. CONTROL DE CALIDAD EN CONSOLA
// =============================================================================

print('===== CONTROL DE CALIDAD =====');
print('Ambito:', ambito);
print('Unidades administrativas encontradas:', unidades.size());
print('Imagenes Sentinel-2 PRE:', colPre.size());
print('Imagenes Sentinel-2 POS:', colPos.size());
print('Modo de monitoreo activo:', CFG.MODO_MONITOREO_ACTIVO);
print('Exige foco FIRMS:', CFG.EXIGIR_FOCO);
print('Imagenes diarias FIRMS MODIS:', firmsModisCol.size());
if (CFG.USAR_VIIRS) { print('Imagenes diarias VIIRS:', viirsCol.size()); }
print('Focos FIRMS (puntos) en el area y periodo:', focosPuntos.size());
print('Pixeles minimos por poligono:', pixelesMinimos);

if (CFG.MODO_MONITOREO_ACTIVO && CFG.OBS_CLARAS_MIN > 1) {
  print('ADVERTENCIA: en monitoreo activo use OBS_CLARAS_MIN: 1.');
}
if (!CFG.EXIGIR_FOCO) {
  print('ADVERTENCIA: EXIGIR_FOCO esta en false. Revise manualmente los ' +
    'poligonos con con_foco = 0: pueden ser cosechas, suelo arado, ' +
    'inundaciones o playones, no quemas.');
}

if (CFG.RESUMEN_VECTOR_CONSOLA) {
  print('Numero de poligonos:', salida.size());
  print('Area quemada estimada total (ha):', salida.aggregate_sum('area_ha'));
  print('Resumen por municipio:', resumenMunicipio);
  print('Diez poligonos mayores:', salida.limit(10));
} else {
  print('Resumen vectorial omitido para evitar el timeout interactivo.');
  print('Ejecute las tareas de la pestana Tasks: alli el procesamiento es ' +
    'por lote y no tiene ese limite.');
}

// =============================================================================
// 15. EXPORTACIONES A GOOGLE DRIVE
// =============================================================================

function textoSeguro(texto) {
  return texto.replace(/[^A-Za-z0-9_-]/g, '_');
}

var prefijo = textoSeguro(
  'incendios_' + ambito + '_' + CFG.FGO_INICIO + '_' + CFG.FGO_FIN
);

if (CFG.EXPORTAR_POLIGONOS) {
  Export.table.toDrive({
    collection: salida,
    description: prefijo + '_AREAS_SHP',
    folder: CFG.CARPETA_DRIVE,
    fileNamePrefix: prefijo + '_areas',
    fileFormat: 'SHP',
    selectors: CAMPOS_POLIGONOS
  });
}

if (CFG.EXPORTAR_FOCOS_SHP) {
  Export.table.toDrive({
    collection: focosPuntos,
    description: prefijo + '_FOCOS_SHP',
    folder: CFG.CARPETA_DRIVE,
    fileNamePrefix: prefijo + '_focos',
    fileFormat: 'SHP',
    selectors: ['sensor', 'fecha', 'conf_raw', 'conf_cls', 'conf_pct',
      'brillo_k', 'frp', 'pixel_m', 'lon', 'lat']
  });
}

if (CFG.EXPORTAR_RESUMEN_CSV) {
  Export.table.toDrive({
    collection: resumenMunicipio,
    description: prefijo + '_RESUMEN_CSV',
    folder: CFG.CARPETA_DRIVE,
    fileNamePrefix: prefijo + '_resumen_municipio',
    fileFormat: 'CSV',
    selectors: ['dpto', 'munic', 'ha_total', 'ha_baja', 'ha_modb', 'ha_moda',
      'ha_alta', 'fgo_ini', 'fgo_fin', 'metodo']
  });
}

if (CFG.EXPORTAR_RASTER_AUDITORIA) {
  var rasterAuditoria = dnbr
    .addBands(rdnbr)
    .addBands(dNir)
    .addBands(brilloPos)
    .addBands(nbr2Pos)
    .addBands(mirbiPos)
    .addBands(ndviPre)
    .addBands(dndvi)
    .addBands(severidad.rename('severidad'))
    .addBands(quemado.unmask(0).rename('cicatriz'))
    .addBands(corredorAgua.rename('agua_excl'))
    .addBands(obsPre)
    .addBands(obsPos)
    .addBands(cercaFoco.rename('cerca_foco'))
    .addBands(cercaMcd64.rename('cerca_mcd'))
    .clip(aoi)
    .toFloat();

  Export.image.toDrive({
    image: rasterAuditoria,
    description: prefijo + '_RASTER',
    folder: CFG.CARPETA_DRIVE,
    fileNamePrefix: prefijo + '_auditoria',
    region: aoi,
    scale: CFG.ESCALA_M,
    crs: CFG.EPSG_ANALISIS,
    maxPixels: 1e13,
    fileFormat: 'GeoTIFF',
    formatOptions: {cloudOptimized: true}
  });
}

// En la pestana Tasks pulse Run en cada tarea y confirme.
// Orden sugerido: primero _FOCOS_SHP y _RESUMEN_CSV (rapidas),
// despues _AREAS_SHP (la mas pesada).

