# Checklist de verificación por proceso

Marque cada punto al probar una versión nueva antes de distribuirla.
Los puntos "automático" ya se validan al compilar (`build_exe.ps1`).

## Aplicación general

- [x] La app arranca sin errores (automático en la compilación).
- [x] El despachador `--run` ejecuta procesos (automático en la compilación).
- [ ] La ventana abre maximizable, con encabezado institucional y franja tricolor.
- [ ] Las 9 pestañas aparecen y cambian sin demora.
- [ ] La app permanece abierta después de terminar cualquier proceso.
- [ ] Con un proceso corriendo, la interfaz responde (no se congela).
- [ ] Al cerrar con procesos activos, pide confirmación.

## Ejecuciones y logs

- [ ] Cada ejecución aparece con estado, hora de inicio y duración en vivo.
- [ ] El visor muestra el log en tiempo real del proceso seleccionado.
- [ ] "Detener proceso" interrumpe la ejecución seleccionada.
- [ ] "Ver historial completo" lista ejecuciones de sesiones anteriores.
- [ ] "Abrir carpeta de logs" abre la carpeta correcta y hay un .log por ejecución.
- [ ] Un proceso que falla queda en rojo y su log contiene el traceback.

## Normalización

- [ ] Normalizar cabeceros de liquidación: abre su ventana, procesa una carpeta de prueba y genera el reporte.
- [ ] Normalizar cabeceros de laboratorio: ídem.
- [ ] Generar normalización de tipo de planta: pide la base de plantas y actualiza el Excel de config.

## Consolidación

- [ ] Consolidado de liquidación: detecta la carpeta config/ y produce DATOS + REPORTE.
- [ ] Consolidado de laboratorio: produce consolidado + reporte multi-hoja.
- [ ] Depurador de liquidación: lee el histórico y genera archivo depurado.

## Cruces y reportes

- [ ] Cruce liquidación–acopio: produce RESULTADO_CRUCE con sus hojas.
- [ ] Analizador de calidad de leche: corre el análisis completo.
- [ ] Reporte de diferencias: acepta los 3 archivos y genera el reporte.
- [ ] Generador de reportes de errores: genera el Excel formateado.

## Base de datos (probar primero contra base de prueba si es posible)

- [ ] Toda carga muestra confirmación previa con las tablas afectadas.
- [ ] Cargar Fedegán en modo simulación: muestra resumen y NO escribe en BD.
- [ ] Cargar Fedegán real: inserta y muestra resumen (leídos/insertados/omitidos).
- [ ] Cargar Kobo histórico: formulario precarga el archivo de config y carga.
- [ ] Cargar acopio / liquidación / liquidación USPL: abren su ventana, cargan y el resultado queda en logs.
- [ ] Con el `.env` ausente o incorrecto, el error es comprensible y la app no se cierra.

## Configuraciones

- [ ] La lista muestra los 14 archivos con fecha de modificación.
- [ ] "Abrir en Excel" abre el archivo.
- [ ] "Editar en la aplicación" solo se permite en .xlsx pequeños; el .xlsm grande dice "Solo en Excel".
- [ ] Guardar una edición crea copia previa en backups\config\ y conserva las demás hojas.
- [ ] Con el archivo abierto en Excel, la app avisa "Archivo en uso".
- [ ] "Refrescar" detecta archivos agregados/quitados.

## Utilidades

- [ ] Respaldo de BD: pide confirmación y genera el .backup (requiere pg_dump).
- [ ] Analizador de nombres Kobo: reconoce tipos VOL/LIQUID/INVENTARIOS/VENTAS/RESLAB.
- [ ] Los botones de carpetas abren config, logs, backups y scripts.

## Preferencias

- [ ] Los formularios recuerdan la última carpeta usada tras cerrar y abrir la app.
- [ ] La pestaña activa se recuerda entre sesiones.
