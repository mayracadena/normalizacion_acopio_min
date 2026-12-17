# Centro de Procesos USPL — Manual de usuario

**Unidad de Seguimiento de Precios de la Leche · Ministerio de Agricultura y Desarrollo Rural**

Este manual está dirigido a usuarios **no técnicos**. No necesita instalar Python ni ningún otro programa: solo abrir la aplicación.

---

## 1. Abrir la aplicación

1. Abra la carpeta **Centro de Procesos USPL** que le compartieron (o el acceso directo del escritorio).
2. Haga doble clic en **Centro de Procesos USPL.exe**.
3. Se abrirá la ventana principal. **No pide usuario ni contraseña.**

> La primera vez, Windows puede mostrar el aviso "Windows protegió su PC".
> Haga clic en **Más información → Ejecutar de todas formas**.

## 2. Cómo está organizada

A la izquierda encontrará las pestañas:

| Pestaña | Qué hay allí |
|---------|--------------|
| **Inicio** | Bienvenida, el flujo de trabajo sugerido (1. Normalice → 2. Consolide → 3. Cruce → 4. Cargue) y la actividad reciente |
| **Normalización** | Estandarizar archivos de liquidación y laboratorio |
| **Consolidación** | Unir los archivos normalizados y depurarlos |
| **Cruces y validaciones** | Cruce liquidación–acopio y analizador de laboratorio |
| **Reportes** | Reporte de diferencias y reportes de errores |
| **Base de datos** | Todas las cargas a la base de datos |
| **Clima mensual** | Descargar los meses nuevos de precipitación, temperatura y radiación solar y actualizar sus Excel |
| **Observatorio** | Herramientas de clima a la medida y cargue de eventos (incendios, inundaciones) |
| **Configuraciones** | Los archivos Excel que controlan las normalizaciones |
| **Ejecuciones y logs** | Estado de cada proceso, su registro en vivo y el historial |
| **Utilidades** | Afectaciones (inundación, incendio, sismo, sequía), respaldo de base de datos, verificador de nombres Kobo, carpetas |

## 3. Ejecutar un proceso

1. Entre a la pestaña correspondiente.
2. Lea la tarjeta del proceso: dice **qué hace**, **qué necesita** y **qué produce**.
3. Pulse **Ejecutar**.
   - Si la tarjeta dice *"Abre su propia ventana"*, se abrirá una ventana del
     proceso donde selecciona la carpeta o los archivos, igual que antes.
   - La aplicación principal **sigue abierta y disponible**: puede ejecutar
     otros procesos al mismo tiempo.
4. Siga el avance en **Ejecuciones y logs**: estado, hora de inicio, duración
   y el registro en tiempo real.

**Si un proceso falla:** el estado quedará en rojo ("Falló"). Seleccione la fila
para ver el detalle, o use **Abrir carpeta de logs** para compartir el archivo
de log con el área técnica.

**Para detener un proceso:** selecciónelo en Ejecuciones y logs y pulse
**Detener proceso**.

## 4. Cargas a base de datos

Todo lo que escribe en la base de datos está en la pestaña **Base de datos** y
tiene una etiqueta roja *"Escribe en base de datos"*.

- **Siempre** se le pedirá confirmación antes de una carga real.
- **Cargar Fedegán** permite marcar **Simulación (dry-run)**: valida el archivo
  completo **sin guardar nada** en la base. Úsela primero; si el resumen es
  correcto, repita la carga sin la casilla de simulación.
- Al terminar, la app muestra un resumen: registros leídos, insertados,
  actualizados, omitidos y errores.

## 5. Configuraciones (archivos Excel)

En la pestaña **Configuraciones** están los Excel que usan los procesos
(regiones, cabeceros, normalizaciones de proveedores, etc.).

- **Abrir en Excel**: abre el archivo normalmente.
- **Editar en la aplicación**: para los archivos sencillos. Antes de guardar,
  la app **crea sola una copia de seguridad** en la carpeta `backups\config`.
- Si un archivo está abierto en Excel, la app le avisará que debe cerrarlo.
- **Refrescar** actualiza la lista si agregó o cambió archivos.

> El archivo *REGISTRO HISTORICO DE REPORTES.xlsm* es muy grande y tiene
> macros: solo se edita en Excel.

## 6. Clima mensual (precipitación, temperatura y radiación solar)

Una vez al mes, cuando las fuentes publican el mes anterior (alrededor del día 10):

1. Abra la pestaña **Clima mensual**. La tabla **Qué hay y qué falta** muestra,
   para cada variable, los meses que ya están en disco, el último que publicó
   la fuente y cuántos faltan.
2. Marque las variables y los Excel que necesita (municipal, departamental,
   censo bovino) y pulse **Actualizar ahora**. Con la casilla de descarga
   activa, primero baja solo los meses que faltan.
3. Al terminar, **Abrir resultados** lleva a la carpeta de los Excel.

Todo vive en una sola carpeta base (por defecto
`D:\min noviembre\codigo chips raster`):

| Carpeta | Contenido |
|---------|-----------|
| `tif precipitacion
asters_colombia` | GeoTIFF CHIRPS (precipitación) |
| `tif temperatura
asters_colombia	max` y `	min` | GeoTIFF CHIRTS-ERA5 (temperatura máxima y mínima) |
| `tif radiacion solar
asters_colombia\ssrd_era5land` | GeoTIFF ERA5-Land (radiación solar acumulada) |
| `RESULTADOS CLIMA\Municipal`, `\Departamental`, `\Censo bovino` | Los Excel, siempre con el mismo nombre |

Cada Excel trae las hojas **Último mes** (valor, normal y anomalía),
**Serie mensual** (todos los meses en orden, columnas `AAAA_mes`), **Normal
1991-2020**, **Anomalía 12 meses** y **Léame**. La versión anterior queda en la
subcarpeta `anteriores` (se guardan las últimas 6). Si un Excel está abierto
mientras se actualiza, el nuevo queda con la fecha en el nombre: ciérrelo y
vuelva a actualizar.

El censo bovino genera, por variable, un Excel con los últimos 12 meses por
CODIGO SIT y un Parquet con la serie completa desde 2008. Tarda unos 3 minutos
por variable.

**Radiación solar:** viene de ERA5-Land (Copernicus), gratuita pero con cuenta.
Una sola vez: cree la cuenta en cds.climate.copernicus.eu, pegue su token en la
sección **Clave de Copernicus** de la pestaña y acepte la licencia de
ERA5-Land en el formulario de descarga. La primera descarga trae la serie
completa desde 1991 y puede tardar (las solicitudes quedan en cola en
Copernicus).

## 7. Respaldo de base de datos

En **Utilidades → Respaldo de base de datos** puede generar un respaldo
completo. Requiere que el equipo tenga instalada la herramienta `pg_dump`
(consulte con el área técnica si aparece un error al respecto).

## 8. Predios bovinos en zonas de sequía

En **Utilidades → Predios bovinos en zonas de sequía** se abre una ventana para
cruzar las zonas de sequía suavizadas del visor con la base de predios bovinos:

1. **Zonas de sequía**: el `zonas_sequia_suavizadas.shp` que entrega el visor.
   También sirve el `.zip` tal como llega, o la carpeta que lo contiene.
2. **Base de predios**: el `georreferenciacion_censo_*.gpkg` (pestaña
   Georreferenciación), con un punto por CODIGO_SIT.
3. **Ámbito**: toda Colombia, un departamento o uno o varios municipios de un
   departamento (Ctrl o Mayús para marcar varios). Al lado se ve cuántos
   predios entran en el cruce.
4. **Ejecutar cruce**. El resultado queda en la carpeta elegida como
   `Predios_bovinos_afectacion_sequia_<ámbito>_<ciclo>_<fecha>.xlsx`.

El Excel trae la hoja *Predios afectados* (todas las columnas del censo más la
clase y la categoría de sequía, coloreada como en el visor) y los resúmenes
por categoría, por departamento (si hay varios) y por municipio. Las cifras de
los resúmenes son fórmulas sobre la hoja de detalle. La casilla del GeoPackage
deja además los puntos afectados listos para abrir en QGIS.

Un predio cuenta una sola vez: toma la clase del polígono en que cae su punto.
Para todo el país el proceso tarda cerca de minuto y medio y el Excel pesa unos
50 MB.

## 9. Preguntas frecuentes

**¿Puedo cerrar la aplicación mientras corre un proceso?**
La app le avisará y le pedirá confirmación: si cierra, los procesos en curso se detienen.

**¿La app recuerda mis carpetas?**
Sí: los formularios de la aplicación recuerdan la última carpeta utilizada.

**¿Dónde quedan los logs?**
En la carpeta `logs` junto a la aplicación. También puede abrirla desde
**Ejecuciones y logs → Abrir carpeta de logs**.

**Aparece un error de conexión en las cargas.**
Verifique con el área técnica el archivo `.env` de la carpeta `scripts`
(credenciales de la base de datos) y su conexión de red/VPN.
