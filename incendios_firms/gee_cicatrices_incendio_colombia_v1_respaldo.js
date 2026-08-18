/**
 * DELIMITACION DE CICATRICES DE INCENDIO EN COLOMBIA
 * Google Earth Engine - JavaScript (Code Editor)
 *
 * Metodo principal:
 *   Sentinel-2 L2A armonizado + Cloud Score+ + NBR/dNBR pre y posincendio.
 * Evidencia auxiliar:
 *   focos activos NASA FIRMS (MODIS y VIIRS) y area quemada MCD64A1.
 * Salidas:
 *   1) Poligonos de cicatriz en Shapefile (Google Drive).
 *   2) Raster de auditoria en GeoTIFF (opcional).
 *
 * IMPORTANTE:
 * - Los umbrales dNBR son valores iniciales de referencia. Deben calibrarse con
 *   interpretacion visual, conocimiento local y, cuando exista, informacion de campo.
 * - Un foco FIRMS es una anomalia termica, no un perimetro de incendio.
 * - Para un procesamiento nacional se recomienda ejecutar un departamento por vez.
 */

// =============================================================================
// 1. CONFIGURACION: MODIFIQUE ESTA SECCION
// =============================================================================

var CFG = {
  // Monitoreo activo de incendios en Ortega, Tolima, al 17 de agosto de 2026.
  // Las fechas finales se consideran inclusivas.
  PRE_INICIO: '2026-06-01',
  PRE_FIN:    '2026-07-31',
  FGO_INICIO: '2026-08-01',
  FGO_FIN:    '2026-08-17',
  POS_INICIO: '2026-08-01',
  POS_FIN:    '2026-08-17',

  // true para incendios en curso: observacion clara mas reciente por pixel.
  // false para un evento terminado: mediana del periodo posincendio.
  MODO_MONITOREO_ACTIVO: true,

  // Ambito. Deje MUNICIPIO vacio para procesar todo el departamento.
  // Deje ambos vacios para Colombia completa (no recomendado en la primera prueba).
  DEPARTAMENTO: 'Tolima',
  MUNICIPIO: 'Ortega',

  // Si dibuja o importa una geometria llamada "geometry", cambie a true.
  USAR_GEOMETRIA_DIBUJADA: false,

  // Calidad y numero minimo de observaciones claras por pixel.
  // Cloud Score+ recomienda normalmente valores entre 0.50 y 0.65.
  CS_CLARO_MIN: 0.60,
  OBS_CLARAS_MIN: 1,

  // Filtros espectrales para reducir cambios que no correspondan a quema.
  USAR_FILTRO_VEGETACION: true,
  NDVI_PRE_MIN: 0.15,
  USAR_CAIDA_NDVI: true,
  DNDVI_MIN: 0.05,
  AGUA_OCURRENCIA_MAX: 80,

  // Umbrales dNBR unitarios (equivalen a 100, 270, 440 y 660 si dNBR x 1000).
  // 1 baja; 2 moderada-baja; 3 moderada-alta; 4 alta.
  DNBR_BAJA: 0.10,
  DNBR_MOD_BAJA: 0.27,
  DNBR_MOD_ALTA: 0.44,
  DNBR_ALTA: 0.66,

  // En Colombia, 0.5 ha separa normalmente conato e incendio de cobertura vegetal.
  AREA_MIN_HA: 0.5,
  ESCALA_M: 20,
  // Valores mayores dividen las reducciones en bloques mas pequenos.
  TILE_SCALE: 8,
  // Las consultas vectoriales interactivas tienen un tiempo limite corto.
  // Mantengalas apagadas para departamentos completos; la exportacion por lote
  // se crea de todas formas en la pestana Tasks.
  MOSTRAR_POLIGONOS: false,
  RESUMEN_VECTOR_CONSOLA: false,
  // Diagnostico liviano a 100 m para saber que filtro deja el resultado vacio.
  DIAGNOSTICO_CONSOLA: true,
  DIAGNOSTICO_ESCALA_M: 100,

  // Los focos se usan como corroboracion. Si EXIGIR_FOCO es true, se descartan
  // cicatrices sin un foco MODIS/VIIRS cercano; esto es mas conservador, pero puede
  // omitir incendios ocultos por nubes, topografia o el paso del satelite.
  USAR_VIIRS: true,
  EXIGIR_FOCO: false,
  RADIO_FOCOS_M: 1500,
  CONFIANZA_MODIS_MIN: 30,
  CONFIANZA_VIIRS_MIN: 1, // 0=baja, 1=nominal, 2=alta.

  // MCD64A1 es auxiliar: su pixel es de 500 m y puede omitir quemas pequenas.
  USAR_MCD64A1: true,
  RADIO_MCD64_M: 500,

  CARPETA_DRIVE: 'GEE_Incendios_Colombia',
  EXPORTAR_RASTER_AUDITORIA: true
};

// Valida las fechas antes de enviar operaciones a Earth Engine. JavaScript suele
// convertir silenciosamente 2026-04-31 en mayo; aqui se informa el error al usuario.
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

// =============================================================================
// 2. AREA DE ESTUDIO
// =============================================================================

var gaul = ee.FeatureCollection('FAO/GAUL_SIMPLIFIED_500m/2015/level2')
  .filter(ee.Filter.eq('ADM0_NAME', 'Colombia'));

var unidades = gaul;
if (CFG.DEPARTAMENTO !== '') {
  unidades = unidades.filter(ee.Filter.eq('ADM1_NAME', CFG.DEPARTAMENTO));
}
if (CFG.MUNICIPIO !== '') {
  unidades = unidades.filter(ee.Filter.eq('ADM2_NAME', CFG.MUNICIPIO));
}

var aoi = unidades.geometry();
if (CFG.USAR_GEOMETRIA_DIBUJADA) {
  // "geometry" debe existir en Imports o haber sido dibujada en el mapa.
  aoi = geometry;
}

Map.centerObject(aoi, CFG.MUNICIPIO !== '' ? 11 : 8);
Map.addLayer(aoi, {color: '00FFFF'}, 'Area de estudio', true, 0.8);

// =============================================================================
// 3. SENTINEL-2: NUBES, SOMBRAS Y COMPUESTOS PRE/POS
// =============================================================================

var s2 = ee.ImageCollection('COPERNICUS/S2_SR_HARMONIZED');
var cloudScore = ee.ImageCollection(
  'GOOGLE/CLOUD_SCORE_PLUS/V1/S2_HARMONIZED'
);

function finInclusivo(fecha) {
  return ee.Date(fecha).advance(1, 'day');
}

function prepararS2(img) {
  var scl = img.select('SCL');
  var mascaraScl = scl.neq(1)  // saturado/defectuoso
    .and(scl.neq(3))           // sombra de nube
    .and(scl.neq(8))           // nube probabilidad media
    .and(scl.neq(9))           // nube probabilidad alta
    .and(scl.neq(10))          // cirrus
    .and(scl.neq(11));         // nieve/hielo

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
    .filter(ee.Filter.lte('CLOUDY_PIXEL_PERCENTAGE', 90))
    .linkCollection(cloudScore, ['cs_cdf'])
    .map(prepararS2);
}

var colPre = coleccionS2(CFG.PRE_INICIO, CFG.PRE_FIN);
var colPos = coleccionS2(CFG.POS_INICIO, CFG.POS_FIN);

// Usa automaticamente la proyeccion UTM de Sentinel-2 en el area analizada.
// Esto evita depender de codigos EPSG nacionales que Earth Engine puede no reconocer.
// Para areas que cruzan zonas UTM, se usa la malla de la primera imagen preincendio.
var proyeccionAnalisis = ee.Image(colPre.first())
  .select('B8A')
  .projection()
  .atScale(CFG.ESCALA_M);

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

var pre = colPre.median()
  .setDefaultProjection(proyeccionAnalisis)
  .clip(aoi);
var pos = compuestoPos
  .setDefaultProjection(proyeccionAnalisis)
  .clip(aoi);

var obsPre = colPre.select('B8A').count()
  .rename('obs_pre')
  .setDefaultProjection(proyeccionAnalisis);
var obsPos = colPos.select('B8A').count()
  .rename('obs_post')
  .setDefaultProjection(proyeccionAnalisis);
var observacionesValidas = obsPre.gte(CFG.OBS_CLARAS_MIN)
  .and(obsPos.gte(CFG.OBS_CLARAS_MIN));

function nbr(img) {
  // B8A (NIR, 20 m) y B12 (SWIR2, 20 m).
  return img.normalizedDifference(['B8A', 'B12']).rename('nbr');
}

function ndvi(img) {
  return img.normalizedDifference(['B8A', 'B4']).rename('ndvi');
}

var nbrPre = nbr(pre).rename('nbr_pre');
var nbrPos = nbr(pos).rename('nbr_post');
var dnbr = nbrPre.subtract(nbrPos).rename('dnbr');

var ndviPre = ndvi(pre).rename('ndvi_pre');
var ndviPos = ndvi(pos).rename('ndvi_pos');
var dndvi = ndviPre.subtract(ndviPos).rename('dndvi');

// Relative dNBR, util como diagnostico cuando la vegetacion previa es heterogenea.
var rdnbr = dnbr.divide(nbrPre.abs().max(0.001).sqrt()).rename('rdnbr');

// =============================================================================
// 4. SEVERIDAD Y FILTROS DE CAMBIO
// =============================================================================

var severidad = ee.Image(0)
  .where(dnbr.gte(CFG.DNBR_BAJA)
    .and(dnbr.lt(CFG.DNBR_MOD_BAJA)), 1)
  .where(dnbr.gte(CFG.DNBR_MOD_BAJA)
    .and(dnbr.lt(CFG.DNBR_MOD_ALTA)), 2)
  .where(dnbr.gte(CFG.DNBR_MOD_ALTA)
    .and(dnbr.lt(CFG.DNBR_ALTA)), 3)
  .where(dnbr.gte(CFG.DNBR_ALTA), 4)
  .rename('sev')
  .toInt8();

var aguaPermanente = ee.Image('JRC/GSW1_4/GlobalSurfaceWater')
  .select('occurrence')
  .gte(CFG.AGUA_OCURRENCIA_MAX);

var candidato = severidad.gt(0)
  .and(observacionesValidas)
  .and(aguaPermanente.not());
var etapaDnbr = candidato;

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
// 5. EVIDENCIA AUXILIAR: FIRMS Y MCD64A1
// =============================================================================

function maximoSeguro(coleccion, banda, nombre) {
  var maximo = coleccion.select(banda).max().rename(nombre);
  var vacio = ee.Image.constant(0).rename(nombre);
  return ee.Image(ee.Algorithms.If(coleccion.size().gt(0), maximo, vacio));
}

var firmsModisCol = ee.ImageCollection('FIRMS')
  .filterBounds(aoi)
  .filterDate(ee.Date(CFG.FGO_INICIO), finInclusivo(CFG.FGO_FIN));
var focoModis = maximoSeguro(firmsModisCol, 'confidence', 'conf_mod')
  .gte(CFG.CONFIANZA_MODIS_MIN);

var focoViirs = ee.Image.constant(0).rename('foco_vrs');
if (CFG.USAR_VIIRS) {
  var viirsSnpp = ee.ImageCollection('NASA/LANCE/SNPP_VIIRS/C2')
    .filterBounds(aoi)
    .filterDate(ee.Date(CFG.FGO_INICIO), finInclusivo(CFG.FGO_FIN));
  var viirsNoaa20 = ee.ImageCollection('NASA/LANCE/NOAA20_VIIRS/C2')
    .filterBounds(aoi)
    .filterDate(ee.Date(CFG.FGO_INICIO), finInclusivo(CFG.FGO_FIN));
  var viirs = viirsSnpp.merge(viirsNoaa20);
  focoViirs = maximoSeguro(viirs, 'confidence', 'conf_vrs')
    .gte(CFG.CONFIANZA_VIIRS_MIN)
    .rename('foco_vrs');
}

var focos = focoModis.unmask(0)
  .or(focoViirs.unmask(0))
  .selfMask()
  .rename('foco');
var cercaFoco = focos
  .focalMax({radius: CFG.RADIO_FOCOS_M, kernelType: 'circle', units: 'meters'})
  .unmask(0)
  .clip(aoi)
  .rename('foco');

if (CFG.EXIGIR_FOCO) {
  candidato = candidato.and(cercaFoco.eq(1));
}
var etapaFoco = candidato;

var cercaMcd64 = ee.Image.constant(0).rename('mcd64');
if (CFG.USAR_MCD64A1) {
  var mcdCol = ee.ImageCollection('MODIS/061/MCD64A1')
    .filterBounds(aoi)
    .filterDate(ee.Date(CFG.FGO_INICIO), finInclusivo(CFG.FGO_FIN));
  var mcd64 = maximoSeguro(mcdCol, 'BurnDate', 'burn_date').gt(0).selfMask();
  cercaMcd64 = mcd64
    .focalMax({radius: CFG.RADIO_MCD64_M, kernelType: 'circle', units: 'meters'})
    .unmask(0)
    .clip(aoi)
    .rename('mcd64');
}

// Elimina grupos menores al area minima. A 20 m, cada pixel equivale aprox. a 0.04 ha.
var pixelesMinimos = Math.ceil(
  CFG.AREA_MIN_HA * 10000 / (CFG.ESCALA_M * CFG.ESCALA_M)
);
var quemado = candidato.selfMask();
// Solo necesitamos saber si el grupo alcanza el minimo. Una ventana fija de
// 1024 pixeles consume demasiada memoria. El filtro exacto en hectareas se
// vuelve a aplicar despues de vectorizar.
var ventanaConectados = Math.min(Math.max(pixelesMinimos, 2), 128);
var minimoConectados = Math.min(pixelesMinimos, ventanaConectados);
var nConectados = quemado.connectedPixelCount(ventanaConectados, true);
quemado = quemado
  .updateMask(nConectados.gte(minimoConectados))
  .rename('quemado')
  .toInt8();

if (CFG.DIAGNOSTICO_CONSOLA) {
  function fechasDisponibles(coleccion) {
    return ee.List(coleccion.aggregate_array('system:time_start'))
      .map(function(t) { return ee.Date(t).format('YYYY-MM-dd'); })
      .distinct()
      .sort();
  }

  var haDiag = ee.Image.pixelArea().divide(10000)
    .setDefaultProjection(proyeccionAnalisis);
  var etapasDiag = haDiag.updateMask(observacionesValidas).rename('ha_obs_ok')
    .addBands(haDiag.updateMask(etapaDnbr).rename('ha_dnbr'))
    .addBands(haDiag.updateMask(etapaVegetacion).rename('ha_veg'))
    .addBands(haDiag.updateMask(etapaDndvi).rename('ha_dndvi'))
    .addBands(haDiag.updateMask(etapaFoco).rename('ha_foco'))
    .addBands(haDiag.updateMask(quemado).rename('ha_final'));

  var maxObservaciones = obsPre.addBands(obsPos).reduceRegion({
    reducer: ee.Reducer.max(),
    geometry: aoi,
    scale: CFG.DIAGNOSTICO_ESCALA_M,
    crs: proyeccionAnalisis,
    maxPixels: 1e9,
    tileScale: CFG.TILE_SCALE
  });
  var areaEtapas = etapasDiag.reduceRegion({
    reducer: ee.Reducer.sum(),
    geometry: aoi,
    scale: CFG.DIAGNOSTICO_ESCALA_M,
    crs: proyeccionAnalisis,
    maxPixels: 1e9,
    tileScale: CFG.TILE_SCALE
  });

  print('DIAGNOSTICO - Fechas Sentinel-2 pre:', fechasDisponibles(colPre));
  print('DIAGNOSTICO - Fechas Sentinel-2 pos:', fechasDisponibles(colPos));
  print('DIAGNOSTICO - Maximo de observaciones claras:', maxObservaciones);
  print('DIAGNOSTICO - Area aproximada por etapa (ha):', areaEtapas);
}

// =============================================================================
// 6. VECTORIZACION, AREA Y ATRIBUTOS
// =============================================================================

var pixelHa = ee.Image.pixelArea().divide(10000).updateMask(quemado);
var areasSeveridad = pixelHa.rename('area_ha')
  .addBands(pixelHa.updateMask(severidad.eq(1)).rename('ha_baja'))
  .addBands(pixelHa.updateMask(severidad.eq(2)).rename('ha_modb'))
  .addBands(pixelHa.updateMask(severidad.eq(3)).rename('ha_moda'))
  .addBands(pixelHa.updateMask(severidad.eq(4)).rename('ha_alta'));

var variables = dnbr
  .addBands(rdnbr)
  .addBands(nbrPre)
  .addBands(nbrPos)
  .addBands(dndvi)
  .addBands(obsPre)
  .addBands(obsPos)
  .addBands(cercaFoco)
  .addBands(cercaMcd64)
  .updateMask(quemado);

// Vectoriza y calcula todos los atributos en una sola pasada. La version anterior
// vectorizaba y luego ejecutaba dos reduceRegions, triplicando el trabajo.
var imagenParaVectores = quemado
  .addBands(areasSeveridad)
  .addBands(variables);

var reducerVectores = ee.Reducer.sum().combine({
  reducer2: ee.Reducer.mean(),
  sharedInputs: true
}).combine({
  reducer2: ee.Reducer.max(),
  sharedInputs: true
});

var conEstadisticas = imagenParaVectores.reduceToVectors({
  geometry: aoi,
  geometryType: 'polygon',
  eightConnected: true,
  labelProperty: 'quemado',
  reducer: reducerVectores,
  scale: CFG.ESCALA_M,
  crs: proyeccionAnalisis,
  maxPixels: 1e13,
  tileScale: CFG.TILE_SCALE
});

function redondear(valor, decimales) {
  var factor = ee.Number(10).pow(decimales);
  return ee.Number(valor).multiply(factor).round().divide(factor);
}

var ambito = CFG.MUNICIPIO !== '' ? CFG.MUNICIPIO :
  (CFG.DEPARTAMENTO !== '' ? CFG.DEPARTAMENTO : 'Colombia');

var salida = conEstadisticas.map(function(f) {
  var haBaja = ee.Number(f.get('ha_baja_sum'));
  var haModB = ee.Number(f.get('ha_modb_sum'));
  var haModA = ee.Number(f.get('ha_moda_sum'));
  var haAlta = ee.Number(f.get('ha_alta_sum'));
  var areas = ee.List([haBaja, haModB, haModA, haAlta]);
  var areaMayor = ee.Number(areas.reduce(ee.Reducer.max()));
  var indice = areas.indexOf(areaMayor);
  var sevDominante = ee.List([
    'BAJA', 'MODERADA_BAJA', 'MODERADA_ALTA', 'ALTA'
  ]).get(indice);

  var conFoco = ee.Number(f.get('foco_max')).round();
  var conMcd = ee.Number(f.get('mcd64_max')).round();
  var nEvidencias = conFoco.add(conMcd);
  var confianza = ee.Algorithms.If(
    nEvidencias.eq(2), 'ALTA',
    ee.Algorithms.If(nEvidencias.eq(1), 'MEDIA_ALTA', 'MEDIA')
  );

  // Se fuerza una sola proyeccion y un solo tipo geometrico para el Shapefile.
  var geomWgs84 = f.geometry().transform('EPSG:4326', 10);
  return ee.Feature(geomWgs84, {
    id_inc: ee.String('INC_').cat(f.id()),
    area_ha: redondear(f.get('area_ha_sum'), 2),
    sev_dom: sevDominante,
    ha_baja: redondear(haBaja, 2),
    ha_modb: redondear(haModB, 2),
    ha_moda: redondear(haModA, 2),
    ha_alta: redondear(haAlta, 2),
    dnbr_med: redondear(f.get('dnbr_mean'), 4),
    dnbr_max: redondear(f.get('dnbr_max'), 4),
    rdnbr_med: redondear(f.get('rdnbr_mean'), 4),
    nbr_pre: redondear(f.get('nbr_pre_mean'), 4),
    nbr_post: redondear(f.get('nbr_post_mean'), 4),
    dndvi_med: redondear(f.get('dndvi_mean'), 4),
    obs_pre: redondear(f.get('obs_pre_mean'), 1),
    obs_post: redondear(f.get('obs_post_mean'), 1),
    con_foco: conFoco,
    con_mcd: conMcd,
    conf: confianza,
    pre_ini: CFG.PRE_INICIO,
    pre_fin: CFG.PRE_FIN,
    fgo_ini: CFG.FGO_INICIO,
    fgo_fin: CFG.FGO_FIN,
    pos_ini: CFG.POS_INICIO,
    pos_fin: CFG.POS_FIN,
    dpto: CFG.DEPARTAMENTO === '' ? 'Colombia' : CFG.DEPARTAMENTO,
    munic: CFG.MUNICIPIO,
    metodo: CFG.MODO_MONITOREO_ACTIVO ? 'S2_dNBR_NRT' : 'S2_dNBR'
  });
})
  .filter(ee.Filter.gte('area_ha', CFG.AREA_MIN_HA))
  .sort('area_ha', false);

// =============================================================================
// 7. VISUALIZACION Y CONTROL DE CALIDAD
// =============================================================================

var visNatural = {bands: ['B4', 'B3', 'B2'], min: 0.02, max: 0.30};
var visFalsoColor = {bands: ['B12', 'B8A', 'B4'], min: 0.02, max: 0.40};
var visDnbr = {
  min: -0.2,
  max: 0.8,
  palette: ['006400', '7FFFD4', 'FFFFFF', 'FFFF00', 'FF8C00', '8B0000']
};
var visSeveridad = {
  min: 1,
  max: 4,
  palette: ['FFFF00', 'FFB300', 'FF5A1F', '8B0000']
};

Map.addLayer(pre, visNatural, 'Sentinel-2 pre (color natural)', false);
Map.addLayer(pos, visNatural, 'Sentinel-2 pos (color natural)', false);
Map.addLayer(pre, visFalsoColor, 'Sentinel-2 pre (SWIR-NIR-R)', false);
Map.addLayer(pos, visFalsoColor, 'Sentinel-2 pos (SWIR-NIR-R)', true);
Map.addLayer(dnbr, visDnbr, 'dNBR continuo', false);
Map.addLayer(severidad.updateMask(quemado), visSeveridad,
  'Severidad dNBR depurada', true);
Map.addLayer(focos, {palette: ['FF00FF']}, 'Focos FIRMS', false);
Map.addLayer(cercaMcd64.selfMask(), {palette: ['00FFFF']},
  'MCD64A1 cercano', false);
if (CFG.MOSTRAR_POLIGONOS) {
  Map.addLayer(
    salida.style({color: 'FF0000', fillColor: '00000000', width: 2}),
    {}, 'Poligonos exportables', false
  );
}

print('=== CONTROL DE CALIDAD ===');
print('Ambito solicitado:', ambito);
print('Unidades administrativas encontradas:', unidades.size());
print('Imagenes Sentinel-2 pre:', colPre.size());
print('Imagenes Sentinel-2 pos:', colPos.size());
print('Modo de monitoreo activo:', CFG.MODO_MONITOREO_ACTIVO);
if (CFG.MODO_MONITOREO_ACTIVO && CFG.OBS_CLARAS_MIN > 1) {
  print('ADVERTENCIA: para monitoreo activo reciente use OBS_CLARAS_MIN: 1.');
}
print('Proyeccion UTM usada:', proyeccionAnalisis);
print('Imagenes FIRMS MODIS:', firmsModisCol.size());
print('Pixeles minimos por poligono:', pixelesMinimos);
print('Ventana usada para conectividad:', ventanaConectados);
if (CFG.RESUMEN_VECTOR_CONSOLA) {
  print('Numero de poligonos:', salida.size());
  print('Area quemada estimada total (ha):', salida.aggregate_sum('area_ha'));
  print('Primeros 10 poligonos:', salida.limit(10));
} else {
  print('Resumen vectorial omitido para evitar timeout interactivo.');
  print('Ejecute la tarea _SHP desde Tasks; el procesamiento usara el modo por lote.');
}

// =============================================================================
// 8. EXPORTACIONES A GOOGLE DRIVE
// =============================================================================

function textoSeguro(texto) {
  return texto.replace(/[^A-Za-z0-9_-]/g, '_');
}

var prefijo = textoSeguro(
  'cicatrices_dNBR_' + ambito + '_' + CFG.FGO_INICIO + '_' + CFG.FGO_FIN
);

Export.table.toDrive({
  collection: salida,
  description: prefijo + '_SHP',
  folder: CFG.CARPETA_DRIVE,
  fileNamePrefix: prefijo,
  fileFormat: 'SHP',
  selectors: [
    'id_inc', 'area_ha', 'sev_dom',
    'ha_baja', 'ha_modb', 'ha_moda', 'ha_alta',
    'dnbr_med', 'dnbr_max', 'rdnbr_med', 'nbr_pre', 'nbr_post',
    'dndvi_med', 'obs_pre', 'obs_post', 'con_foco', 'con_mcd', 'conf',
    'pre_ini', 'pre_fin', 'fgo_ini', 'fgo_fin', 'pos_ini', 'pos_fin',
    'dpto', 'munic', 'metodo'
  ]
});

if (CFG.EXPORTAR_RASTER_AUDITORIA) {
  var rasterAuditoria = dnbr
    .addBands(rdnbr)
    .addBands(ndviPre)
    .addBands(ndviPos)
    .addBands(dndvi)
    .addBands(severidad.rename('severidad'))
    .addBands(quemado.unmask(0).rename('cicatriz'))
    .addBands(obsPre)
    .addBands(obsPos)
    .addBands(cercaFoco.rename('cerca_foco'))
    .addBands(cercaMcd64.rename('cerca_mcd64'))
    .clip(aoi)
    .toFloat();

  Export.image.toDrive({
    image: rasterAuditoria,
    description: prefijo + '_RASTER',
    folder: CFG.CARPETA_DRIVE,
    fileNamePrefix: prefijo + '_auditoria',
    region: aoi,
    scale: CFG.ESCALA_M,
    maxPixels: 1e13,
    fileFormat: 'GeoTIFF',
    formatOptions: {cloudOptimized: true}
  });
}

// En la pestana Tasks, pulse Run en cada tarea y confirme la exportacion.
