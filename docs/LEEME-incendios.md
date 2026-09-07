# Incendios · cómo se publica el tablero

Sección del Observatorio que muestra la afectación por incendios forestales.
Publicados hoy: **Tolima** (1–31 de agosto de 2026, tres ventanas) y **Nariño**
(1–17 de agosto de 2026, una ventana).

**La unidad de publicación es el municipio.** El cruce predial —qué código SIT
quedó dentro de una cicatriz, con qué inventario y sobre qué terreno catastral—
se hace en el escritorio y produce el libro de Excel del contrato. De ahí, este
proceso sube solo el agregado municipal. El detalle predial no sale de la
aplicación: son ubicaciones de fincas concretas y la pregunta que responde el
tablero no las necesita.

---

## De dónde sale cada cifra

| Cifra | Origen |
|---|---|
| hectáreas de cicatriz, polígonos | `observatorio.incendios` (PostGIS) |
| predios SIT, inventario por cadena | detalle predial del Excel |
| terrenos catastrales y sus hectáreas | detalle catastral del Excel |
| municipio de cada cicatriz | punto interior del polígono contra `observatorio.municipios` |

### Dos formatos de Excel

El proceso reconoce cuál le dieron y lo dice en el log:

| Formato | Hojas | Ventanas | Ejemplo |
|---|---|---|---|
| `libro` | «Predios pecuarios», «Terrenos catastrales» | varias, con bloque por ventana | Tolima, agosto 2026 |
| `geoproceso` | «Puntos_bovinos_afectados», «Predios_afectados», «Incendios» | una | Nariño, agosto 2026 |

Los dos terminan en la misma tabla y con las mismas reglas de conteo: cambia de
dónde se leen las columnas, no qué significan. El formato `geoproceso` trae
además el código DIVIPOLA, así que no cruza nombres —y eso resuelve casos como
el predio de Florencia, **Cauca**, que alcanzó el operativo de Nariño: hay dos
Florencia en Colombia y por nombre sería ambiguo.

Las hectáreas **no** se leen del Excel: se calculan en PostGIS con los mismos
polígonos que después dibuja el mapa, para que el indicador y el mapa no puedan
separarse.

---

## Publicar un corte nuevo

```powershell
# 1. Estructura, una sola vez
psql -h localhost -U postgres -d uspl -f sql\002_incendios_municipal.sql

# 2. Cargar el libro del corte
python etl\cargar_incendios.py "ruta\al\Afectacion_incendios_....xlsx" ^
       --evento incendios-tolima-2026-08 --departamento 73
```

Cada corrida reemplaza el evento completo: se puede volver a publicar una
corrección sin borrar nada antes. Para que el sitio abra en un evento distinto
por defecto, cambiar `EVENTO_INCENDIOS` en el `.env` y reiniciar.

Los polígonos de cicatriz se cargan aparte, a `observatorio.incendios`, con el
producto del script de Google Earth Engine. Este proceso los lee, no los
escribe.

Comprobar:

```sql
select * from observatorio.v_incendios_eventos;
select * from observatorio.v_incendios_departamento order by orden_ventana;
```

---

## Agregar otro departamento

Un evento es **un departamento y un periodo**. El tablero trae un selector de
departamento que se arma solo con lo que responde
`/api/observatorio/incendios/eventos`: publicar uno nuevo no obliga a tocar el
HTML ni el JavaScript.

```powershell
python etl\cargar_incendios.py "ruta\al\libro_del_cauca.xlsx" ^
       --evento incendios-cauca-2026-09 --departamento 19
```

`--departamento` es el código DANE de dos dígitos: es con lo que el proceso cruza
los nombres de municipio del libro contra DIVIPOLA. Los polígonos de cicatriz de
ese departamento tienen que estar ya en `observatorio.incendios`.

Las cicatrices se reparten entre eventos **por fechas y departamento**, no por un
campo de evento: `observatorio.incendios` es el depósito de todo lo que ha
producido el proceso satelital y no sabe de eventos. Tolima y Nariño arrancan los
dos el 1 de agosto de 2026 y no se mezclan porque el departamento los separa.

Dos operativos del **mismo** departamento y de las mismas fechas sí se
mezclarían. Si eso llega a pasar, hay que agregarle un campo de evento a
`observatorio.incendios`.

Si dos eventos son del mismo departamento, el selector agrega el mes a la
etiqueta para poder distinguirlos.

---

## Reglas de conteo

Son las del libro nacional de apoyo y no se pueden cambiar sin romper la
trazabilidad con el Excel.

- **Hectáreas.** Se usa `area_ha_unica` en toda la serie: cada ventana viene
  recortada geométricamente contra todo lo reportado antes, así que las
  hectáreas de las tres ventanas se pueden sumar. Esto deja el acumulado 9,5 ha
  (0,06 %) por debajo de la cifra de portada del Excel, que para la ventana
  1–17 usa `area_ha`. Es una diferencia conocida y documentada: se prefiere la
  serie coherente sobre el empate exacto con la portada.
- **Predios.** Predio afectado = código SIT distinto del censo 2C 2025. Un SIT
  presente en varias ventanas se cuenta una sola vez.
- **Inventario.** Se acumula el **máximo** por predio, nunca la suma de
  ventanas: el censo del predio es el mismo en las tres, y sumarlo
  multiplicaría los animales por las veces que ese predio volvió a quemarse.
- **La ventana `acumulado` no es la suma de las otras tres.** Las hectáreas sí
  se suman; los predios y los animales no. Por eso el acumulado lo calcula el
  ETL desde el detalle predial y se guarda como una ventana más, en vez de
  dejar que la vista lo sume mal.
- **Rango de afectación.** Es el porcentaje del **terreno catastral** quemado.
  No aplica a la cicatriz satelital, que no pertenece a un terreno: por eso ese
  filtro recorta predios y animales pero deja las hectáreas intactas.
- **Predio pecuario (SIT) y terreno catastral son dos universos distintos** y
  no se suman entre sí.
- **Focos térmicos.** `observatorio.incendios.n_focos` cuenta las detecciones
  FIRMS cercanas a *cada* cicatriz, y una misma detección está cerca de varias.
  Por eso no hay columna de focos en la tabla de paso: sumarlos por municipio
  contaría el mismo foco muchas veces. El dato sigue en el globo de cada
  cicatriz, que es donde significa lo que dice.
- **Cicatrices desbordadas.** Una cicatriz puede caer en el departamento
  vecino. Se publica con su municipio real —lo pone PostGIS, no el campo de
  texto de la tabla, que trae nombres rotos como «Salda¥a»— en vez de
  descartarla: las hectáreas quemadas existieron.

---

## Qué cambió respecto de la primera versión

| Antes | Ahora |
|---|---|
| GeoPackage de 3,6 MB + SQLite en WebAssembly de 0,7 MB en el navegador | tres respuestas JSON: 9 KB de cifras y 152 KB de geometría, comprimidos |
| cifras escritas a mano en `datos.js` | `observatorio.incendios_municipio` |
| el navegador hacía el cruce y el conteo | los hace la base y el ETL |
| capas de puntos del censo bovino y de terrenos catastrales en el mapa | coropletas municipal + cicatrices |
| `preparar_datos_incendios.py` armaba el `.gpkg` y el `datos.js` | `cargar_incendios.py` publica la tabla de paso |
| un solo departamento, escrito en `datos.js` | selector de departamento armado con el inventario de la API |

`preparar_datos_incendios.py` se retiró junto con los dos artefactos que
producía. Sigue en el historial de Git si hiciera falta consultarlo.
