# Centro de Procesos USPL — README técnico

Aplicación de escritorio (PySide6) que centraliza los procesos de
normalización, consolidación, cruces, reportes y cargas a base de datos de la
Unidad de Seguimiento de Precios de la Leche (USPL).

- **Manual de usuario:** [docs/MANUAL_USUARIO.md](docs/MANUAL_USUARIO.md)
- **Inventario y arquitectura:** [docs/INVENTARIO_Y_ARQUITECTURA.md](docs/INVENTARIO_Y_ARQUITECTURA.md)
- **Checklist de pruebas:** [docs/CHECKLIST_PRUEBAS.md](docs/CHECKLIST_PRUEBAS.md)

## Desarrollo

```powershell
python -m pip install -r requirements.txt
python run_app.py                       # abre la aplicación
python run_app.py --run <id> [args]     # ejecuta un proceso individual
```

Requiere Python 3.11+ en Windows. Las credenciales de base de datos van en un
archivo `.env` en la raíz (ver `.env.ejemplo`).

## Estructura

```
app/                    Aplicación nueva
  main.py               Entrada: GUI o despachador --run
  core/entorno.py       Rutas dev/congelado (scripts, config, logs, backups)
  core/procesos.py      REGISTRO: metadatos de cada proceso y su pestaña
  core/ejecucion.py     GestorEjecuciones (QProcess concurrente + logs)
  core/ajustes.py       Preferencias del usuario (ajustes_usuario.json)
  core/historial.py     Historial de ejecuciones (logs/historial.jsonl)
  core/excel_util.py    Hojas, bloqueos, respaldos y edición de config Excel
  ui/                   Ventana principal, tema institucional, paneles
<script>.py             Scripts legados: NO se movieron (rutas relativas a
                        config/ y .env intactas). Se ejecutan vía --run.
config/                 Excel de configuración de los procesos
docs/                   Documentación
```

### Cómo se ejecutan los procesos

La app se relanza a sí misma: `GestorEjecuciones` crea un `QProcess` con
`<python|exe> --run <id_proceso> [args]`. El despachador (`app/main.py`)
ejecuta el script legado con `runpy` desde la carpeta de scripts, con
stdout/stderr en UTF-8 capturados hacia `logs/<fecha>_<id>.log` y hacia el
visor en vivo. Esto funciona idéntico en desarrollo y en el exe congelado
(el usuario final no tiene Python).

- Scripts con ventana Tkinter propia → se abren tal cual (adaptador temporal).
- Scripts con CLI (`cargar_fedegan`, `cargar_kobo_historico`) → formulario
  nativo PySide6 con confirmación obligatoria y dry-run cuando existe.
- `normalizador_periodo_liquidado.py` es módulo interno: no aparece en la UI.
- `kobo_archivos.py` se reutiliza como servicio (analizador en Utilidades).

### Agregar un proceso nuevo

1. Deje el script en la raíz del proyecto.
2. Agregue una entrada `Proceso(...)` en `app/core/procesos.py` con su
   categoría; la pestaña correspondiente lo muestra automáticamente.
3. Si escribe en BD: `escribe_bd=True` (confirmación obligatoria) y declare
   `tablas_bd`. Si tiene CLI con `--dry-run`: `tipo="cli"`,
   `soporta_dry_run=True`.

## Empaquetado (ejecutable para usuarios finales)

```powershell
powershell -ExecutionPolicy Bypass -File build_exe.ps1
```

Genera `dist\Centro de Procesos USPL\` con el `.exe`, las dependencias,
`scripts\` (procesos legados + `config\` + `.env`) y `docs\`. Se distribuye la
carpeta completa (ZIP o carpeta compartida); el usuario final no instala nada.

Notas:
- El spec (`centro_procesos_uspl.spec`) declara como *hiddenimports* todas las
  dependencias de los scripts legados, porque estos viajan como `.py` de datos
  y PyInstaller no los analiza. Si un script nuevo usa una librería nueva,
  agréguela al spec y a `requirements.txt`.
- `build_exe.ps1` copia el `.env` real si existe. Decida conscientemente si el
  paquete que distribuye debe llevar credenciales.
- El respaldo de BD requiere `pg_dump` en el PATH del equipo del usuario.

## Seguridad

- Credenciales solo en `.env` (nunca en código). `backup_db.ps1` también lee
  el `.env`.
- Toda carga a BD pide confirmación; Fedegán ofrece dry-run.
- Ediciones de configuración crean copia previa en `backups\config\`.
- Los errores de procesos quedan con traceback completo en `logs\`.
