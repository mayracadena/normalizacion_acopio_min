# Sistema de Depuración de Datos de Liquidación Láctea

## Descripción

Este script (`depurador_liquidacion.py`) depura automáticamente el archivo consolidado generado por `consolidado_liquidacion.py`, eliminando registros duplicados y archivos con versiones corregidas.

## Funcionalidades

### 1. **Filtrado Automático (Paso 1)**
Filtra registros según la columna `duplicado`:

**MANTIENE:**
- Registros con columna vacía (sin valor)
- "Existe archivo inicial"
- "Existe versión inicial"

**ELIMINA:**
- "Existe versión CORREGIDO"
- "Existe archivo final"

### 2. **Eliminación de Duplicados (Paso 2)**
- Recalcula duplicados según la columna `clave_duplicacion`
- Mantiene solo **1 registro** por cada `clave_duplicacion` (el primero)
- Elimina todos los duplicados posteriores

### 3. **Archivos Generados**

#### a) Datos Depurados
- **Nombre:** `datos_depurados_LIQUIDACION_dd_mm_yyyy.xlsx`
- **Contenido:** Datos limpios sin duplicados
- **Formato:** Todas las columnas originales se mantienen

#### b) Estadísticas de Depuración
- **Nombre:** `estadisticas_depuracion_dd_mm_yyyy.xlsx`
- **Hojas:**
  - **Resumen:** Estadísticas generales del proceso
  - **Registros Eliminados:** Detalle de cada registro eliminado con:
    - Razón de eliminación
    - Clave de duplicación
    - Litros comprados
    - Valor de columna duplicado
    - Archivo de origen

#### c) Log de Proceso
- **Nombre:** `depuracion_log_YYYYMMDD_HHMMSS.txt`
- **Contenido:** Registro detallado de todo el proceso

## Requisitos

### Librerías Python
```bash
pip install polars pandas openpyxl xlsxwriter
```

### Archivo de Entrada
El archivo Excel debe contener las siguientes columnas:
- `duplicado` - Columna con información de relación archivo original/corregido
- `clave_duplicacion` - Clave única para identificar duplicados
- `NÚMERO TOTAL DE LITROS COMPRADOS` - Para control de litros

## Cómo Usar

### Paso 1: Ejecutar el script
```bash
python depurador_liquidacion.py
```

### Paso 2: Seleccionar archivo de entrada
Se abrirá una ventana para seleccionar el archivo Excel consolidado a depurar.

### Paso 3: Seleccionar directorio de salida
Se abrirá una ventana para seleccionar dónde guardar los archivos depurados.

### Paso 4: Confirmación de sobrescritura
Si el archivo de salida ya existe, se preguntará si desea sobrescribirlo.

### Paso 5: Revisar resultados
Al finalizar, aparecerá un resumen con:
- Registros iniciales y finales
- Cantidad de registros eliminados
- Litros iniciales, finales y eliminados
- Ubicación de archivos generados

## Ejemplo de Uso

### Entrada
Archivo: `CONSOLIDADO_LIQUIDACION_2024_10.xlsx`
- Registros: 10,000
- Columna `duplicado` con valores mixtos
- Duplicados según `clave_duplicacion`

### Proceso
1. **Paso 1:** Elimina registros con "Existe versión CORREGIDO" → Quedan 8,500
2. **Paso 2:** Elimina duplicados según `clave_duplicacion` → Quedan 7,800

### Salida
1. `datos_depurados_LIQUIDACION_03_12_2024.xlsx` - 7,800 registros limpios
2. `estadisticas_depuracion_03_12_2024.xlsx` - Detalle de 2,200 registros eliminados
3. `depuracion_log_20241203_143022.txt` - Log completo del proceso

## Estadísticas Incluidas

El archivo de estadísticas incluye:

### Resumen General
- Registros iniciales
- Registros eliminados en Paso 1
- Registros después de Paso 1
- Duplicados encontrados en Paso 2
- Duplicados eliminados en Paso 2
- Registros finales
- Litros iniciales
- Litros finales
- Litros eliminados

### Detalle de Registros Eliminados
Para cada registro eliminado:
- **razon_eliminacion:** Por qué fue eliminado
- **clave_duplicacion:** Identificador único
- **litros_comprados:** Cantidad de litros
- **valor_columna_duplicado:** Valor de la columna 'duplicado'
- **extract_archivo_origen:** Archivo de donde proviene

## Ventajas

✅ **Automatización completa:** Sin intervención manual
✅ **Control de litros:** Trazabilidad de litros eliminados
✅ **Trazabilidad:** Log detallado de cada operación
✅ **Seguridad:** Confirmación antes de sobrescribir archivos
✅ **Rendimiento:** Procesamiento rápido con Polars
✅ **Interfaz amigable:** Ventanas gráficas para selección

## Notas Importantes

⚠️ **Backup:** Siempre mantén una copia del archivo original antes de depurar
⚠️ **Columnas requeridas:** El archivo debe tener las 3 columnas mencionadas
⚠️ **Primer registro:** En duplicados, siempre se mantiene el primer registro

## Solución de Problemas

### Error: "Faltan columnas requeridas"
**Causa:** El archivo no tiene las columnas necesarias
**Solución:** Verifica que el archivo tenga las columnas: `duplicado`, `clave_duplicacion`, `NÚMERO TOTAL DE LITROS COMPRADOS`

### Error: "No se seleccionó ningún archivo"
**Causa:** Se canceló la selección de archivo
**Solución:** Ejecuta nuevamente y selecciona un archivo

### El archivo se genera vacío
**Causa:** Todos los registros fueron eliminados en el filtrado
**Solución:** Revisa el log para ver por qué se eliminaron todos los registros

## Contacto

Para reportar errores o solicitar mejoras, consulta con el administrador del sistema.
