# USPL — Centro de Procesos: Inventario y Arquitectura

Fecha: 2026-07-04
Proyecto: `normalizacion_acopio_min` — Unidad de Seguimiento de Precios de la Leche (USPL), Ministerio de Agricultura y Desarrollo Rural.

---

## 1. Inventario de scripts

| # | Script | Qué hace | Interfaz actual | Entradas | Salidas | Config usada | BD |
|---|--------|----------|-----------------|----------|---------|--------------|----|
| 1 | `normalizar_liquidacion_cabeceros.py` | Normaliza cabeceros de archivos Excel de liquidación (fuzzy matching, fechas, subcarpetas) | Tkinter (selección de carpeta) | Carpeta con Excel de liquidación | Archivos normalizados + reporte | `cabeceros_mapeo.xlsx`, `NORMALIZACION FECHA DE LIQUIDACION.xlsx` y demás de `config/` | No |
| 2 | `normalizar_laboratorio_cabeceros.py` | Normaliza cabeceros de archivos de laboratorio (V3.3) | Tkinter | Carpeta con Excel de laboratorio | Archivos normalizados + reporte | `config/` (cabeceros, fechas, validaciones) | No |
| 3 | `consolidado_liquidacion.py` | Consolida liquidación láctea con Polars; normaliza dpto/mpio, proveedor, planta; genera DATOS y REPORTE | Tkinter | Carpeta con archivos normalizados | Excel consolidado + reporte | Toda la carpeta `config/` (autodetección) | No |
| 4 | `consolidado_laboratorio.py` | Consolida archivos de laboratorio (V3.0), valida numéricos y fechas | Tkinter | Carpeta con archivos de laboratorio | Excel consolidado + reporte multi-hoja | `config/` | No |
| 5 | `cruce_liquidacion_acopio.py` | Cruza Liquidación vs Acopio con validaciones de negocio | Tkinter | 2 archivos Excel (liquidación y acopio) | RESULTADO_CRUCE (Coincidencias / No_Match) | `regiones2026.xlsx`, `normalizacion_tipo_camion_acopio.xlsx` | No |
| 6 | `reporte_diferencias_liquidacion_acopio.py` | Compara litros y comprobantes por planta+período entre consolidados y cruce | Tkinter/CustomTkinter | 3 archivos Excel | Reporte de diferencias formateado | `REGISTRO HISTORICO DE REPORTES.xlsm` | No |
| 7 | `depurador_liquidacion.py` | Depura consolidado: elimina duplicados y conserva última versión según histórico | Tkinter | Excel consolidado | Excel depurado + advertencias | `REGISTRO HISTORICO DE REPORTES.xlsm` | No |
| 8 | `generador_reportes_errores.py` | Genera Excel de errores con formato institucional | Tkinter/CustomTkinter | Excel de errores | Reporte formateado | — | No |
| 9 | `leche_lab_analyzer_v1_6_corregido (1).py` | Análisis estadístico integral de calidad de leche (scipy, outliers) | Tkinter | Excel de laboratorio | Reporte analítico multi-hoja | — | No |
| 10 | `generar_normalizacion_tipo_planta.py` | Regenera el Excel de configuración NormalizarTipoPlanta desde la base de plantas USP | CLI + diálogo Tkinter | `BASE DE PLANTAS USP V6.xlsx` (hoja BD_PLANTAS) | Excel de normalización | Escribe un archivo de `config/` | No |
| 11 | `cargar_acopio.py` | Carga acopio a BD (evita duplicados por archivo) | Tkinter | Excel de acopio (hoja IDENTIFICADOR LIQUIDACION) | Filas en BD + resumen | usa `kobo_archivos` | `reportes_usp.acopio`, `reportes_usp.acopio_archivo`, `reportes_usp.etl_carga_log` |
| 12 | `cargar_liquidacion.py` | Carga liquidación a BD (tiene parámetro interno `dry_run`) | Tkinter | Excel consolidado de liquidación | Filas en BD + resumen | — | `reportes_usp.liquidacion`, `reportes_usp.liquidacion_comprobante`, `etl_carga_log` |
| 13 | `cargar_fedegan.py` | Carga acopio mensual Fedegán. **Ya tiene CLI**: `--excel --sheet --dry-run` | Tkinter **o** CLI | Excel Fedegán | Filas en BD + resumen JSON | — | `observatorio.fedegan_acopio_mensual`, `etl_carga_log` |
| 14 | `cargar_kobo_historico.py` | Upsert del histórico Kobo. **CLI puro** (`--excel --sheet`), sin GUI | CLI | `REGISTRO HISTORICO DE REPORTES.xlsm` | Upsert en BD | ruta por defecto quemada al archivo de `config/` | `reportes_usp.kobo_historico` |
| 15 | `cargar_liquidacion_uspl.py` | Carga consolidado a `liquidacion_consolidada`; no inserta claves existentes, rellena columnas `a_` vacías | Diálogo Tkinter + consola | Excel consolidado | Resumen por consola (insertados/actualizados/sin cambios/errores) | — | `reportes_usp.liquidacion_consolidada` |
| 16 | `kobo_archivos.py` | **Módulo utilitario** (sin GUI): parseo de nombres de archivos Kobo (raíz, tipo de reporte) | — (importado por 11 y 14) | — | — | — | No |
| 17 | `normalizador_periodo_liquidado.py` | **Módulo interno**: normaliza "PERIODO LIQUIDADO" a `dd/mm/aaaa a dd/mm/aaaa`. Importado por `normalizar_liquidacion_cabeceros.py`. **No visible en la app** (requisito). | — | — | — | — | No |
| 18 | `backup_db.ps1` | Backup con `pg_dump` (semanal/mensual/anual + retención) | PowerShell | — | `.backup` en carpeta de respaldos | — | Lee toda la BD |

Dependencias externas: `pandas`, `polars`, `numpy`, `scipy`, `psutil`, `openpyxl`, `xlsxwriter`, `fuzzywuzzy`, `psycopg2`, `python-dotenv`, `customtkinter` (opcional en 2 scripts), `tkinter`.
Credenciales BD: `.env` (`DB_HOST`, `DB_PORT`, `DB_NAME`, `DB_USER`, `DB_PASSWORD`) — correcto en los `cargar_*`.

## 2. Riesgos técnicos detectados

1. **Credenciales quemadas en `backup_db.ps1`** (host, usuario y contraseña en texto plano). Se corrige: el script ahora lee el `.env`.
2. **Scripts monolíticos Tkinter de 2.000–4.000 líneas** (consolidados, cruce, normalizadores): refactorizarlos de golpe a PySide6 es alto riesgo. Estrategia: adaptadores por subproceso (cada proceso corre aislado; si falla, la app principal no se cae) con refactorización progresiva.
3. **Ruta absoluta quemada** en `cargar_kobo_historico.py` (default de `--excel`). La app la pasa explícita, apuntando a la carpeta `config/` real.
4. **`REGISTRO HISTORICO DE REPORTES.xlsm` pesa 51 MB y tiene macros**: no debe editarse dentro de la app (solo abrir en Excel). La edición in-app se limita a `.xlsx` pequeños y siempre con copia de seguridad.
5. **`psutil` no estaba instalado** en el entorno: `leche_lab_analyzer` no podía ejecutarse. Se agrega a requirements.
6. **Empaquetado pesado**: PyInstaller debe incluir PySide6 + Tkinter + polars + scipy + pandas. Se usa modo `onedir` (una carpeta) por estabilidad y velocidad de arranque; el instalador/zip se genera desde ahí.
7. **Mover los scripts a `legacy/` rompería sus rutas relativas** (`Path(__file__).parent / "config"`). Decisión: los scripts se quedan en la raíz del proyecto (cero cambios destructivos) y la nueva app vive en `app/`. En el paquete distribuible sí se agrupan en `scripts/` con su `config/` al lado.
8. **Salidas por `print()` en modo ventana**: el despachador de procesos redirige stdout/stderr de forma segura para que nada falle cuando no hay consola.

## 3. Arquitectura implementada

```
normalizacion_acopio_min/
├── app/                          # Aplicación nueva (PySide6)
│   ├── main.py                   # Punto de entrada: GUI o despachador --run
│   ├── core/
│   │   ├── entorno.py            # Rutas (dev/congelado), carpetas logs/backups
│   │   ├── procesos.py           # REGISTRO de procesos (metadatos, categorías)
│   │   ├── ejecucion.py          # Gestor de tareas concurrentes (QProcess)
│   │   ├── ajustes.py            # Recordar últimas rutas/opciones (JSON)
│   │   └── historial.py          # Historial de ejecuciones (JSONL)
│   ├── ui/
│   │   ├── ventana_principal.py  # Ventana única con pestañas
│   │   ├── tema.py               # Estilo institucional (QSS)
│   │   ├── widgets.py            # Tarjetas de proceso, fila de ejecución…
│   │   └── paneles/              # Inicio, categorías, BD, config, logs, utilidades
│   └── assets/                   # Logo/ícono institucional
├── <scripts legados>.py          # SIN mover ni romper (compatibilidad total)
├── config/                       # Excel de configuración (igual que hoy)
├── logs/                         # Logs por ejecución + historial
├── backups/                      # Copias de seguridad de configuraciones
├── docs/                         # Manual de usuario, README técnico, checklist
├── run_app.py                    # Lanzador en desarrollo
├── requirements.txt
├── build_exe.ps1                 # Compila el ejecutable (PyInstaller onedir)
└── backup_db.ps1                 # Saneado: lee credenciales del .env
```

**Modelo de ejecución.** Cada proceso corre en un **proceso hijo independiente** lanzado por la propia app (`app.exe --run <id>` cuando está congelada; `python run_app.py --run <id>` en desarrollo). Ventajas: la interfaz nunca se congela, se pueden correr varios procesos a la vez, un fallo no tumba la app, y stdout/stderr quedan capturados en un log por ejecución. Los scripts con ventana Tkinter propia se abren tal cual (adaptador temporal, requisito 9 de ejecución); los que tienen CLI (`cargar_fedegan`, `cargar_kobo_historico`) tienen formulario nativo PySide6 con confirmación y dry-run.

## 4. Mapa de pestañas

| Pestaña | Contenido |
|---------|-----------|
| **Inicio** | Bienvenida institucional, accesos directos a los procesos más usados, últimas ejecuciones |
| **Normalización** | Normalizar cabeceros liquidación · Normalizar cabeceros laboratorio · Generar NormalizarTipoPlanta |
| **Consolidación** | Consolidado liquidación · Consolidado laboratorio · Depurador de liquidación |
| **Cruces y validaciones** | Cruce liquidación–acopio · Analizador de laboratorio (calidad de leche) |
| **Reportes** | Reporte de diferencias liquidación–acopio · Generador de reportes de errores |
| **Base de datos** | Cargar acopio · Cargar liquidación · Cargar liquidación USPL · Cargar Fedegán (dry-run) · Cargar Kobo histórico — todas con confirmación obligatoria |
| **Configuraciones** | Lista de Excel de `config/`: abrir en Excel, editar en la app (.xlsx pequeños, con respaldo automático), refrescar |
| **Ejecuciones y logs** | Panel de estado (proceso, estado, inicio, duración, resultado), visor de log en vivo, historial, abrir carpeta de logs |
| **Utilidades** | Respaldo de base de datos (pg_dump) · Analizador de nombres Kobo · Abrir carpetas de trabajo |

`normalizador_periodo_liquidado.py` **no aparece** en ninguna pestaña: queda como módulo interno reutilizable.

## 5. Plan por fases

- **Fase 1** ✔ Inventario, arquitectura base, ventana principal con tema institucional.
- **Fase 2** ✔ Registro de procesos + adaptadores por subproceso (despachador `--run`).
- **Fase 3** ✔ Panel de ejecuciones concurrentes, visor de logs en vivo, historial persistente.
- **Fase 4** ✔ Pestaña Configuraciones (abrir/editar Excel con respaldo automático).
- **Fase 5** ✔ Pestaña Base de datos con confirmación obligatoria y dry-run donde existe.
- **Fase 6** ✔ Módulos reutilizables (`kobo_archivos` como herramienta, fechas como servicio) + saneo de `backup_db.ps1`.
- **Fase 7** ✔ Empaquetado PyInstaller (`build_exe.ps1`) → carpeta distribuible + acceso directo.
- **Fase 8** ✔ Manual de usuario, README técnico y checklist de pruebas por proceso.

## 6. Refactorización progresiva (hoja de ruta futura)

1. Extraer la lógica de negocio de los `cargar_*` GUI a funciones puras con `dry_run` (ya existe en `cargar_liquidacion.py`) y darles formulario nativo.
2. Sustituir gradualmente las ventanas Tkinter de los normalizadores/consolidadores por formularios nativos que llamen la lógica sin UI.
3. Unificar los 4 `NormalizadorFechasAvanzado` duplicados (liquidación, laboratorio, consolidados) en un solo módulo común junto a `normalizador_periodo_liquidado.py`.
4. Agregar `--dry-run` a `cargar_liquidacion_uspl.py` y `cargar_kobo_historico.py`.
