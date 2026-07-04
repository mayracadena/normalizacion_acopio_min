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
| **Configuraciones** | Los archivos Excel que controlan las normalizaciones |
| **Ejecuciones y logs** | Estado de cada proceso, su registro en vivo y el historial |
| **Utilidades** | Respaldo de base de datos, verificador de nombres Kobo, carpetas |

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

## 6. Respaldo de base de datos

En **Utilidades → Respaldo de base de datos** puede generar un respaldo
completo. Requiere que el equipo tenga instalada la herramienta `pg_dump`
(consulte con el área técnica si aparece un error al respecto).

## 7. Preguntas frecuentes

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
