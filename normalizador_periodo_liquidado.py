import re
import pandas as pd
from datetime import datetime
from typing import Dict, Optional, Tuple

class NormalizadorPeriodoLiquidado:
    """
    Normaliza la columna PERIODO LIQUIDADO al formato estándar: dd/mm/aaaa a dd/mm/aaaa
    Detecta y reporta errores como años inconsistentes, fechas invertidas, etc.
    """

    def __init__(self):
        self.stats = {
            'total': 0,
            'normalizados': 0,
            'errores': 0,
            'errores_año': 0,
            'errores_fecha_invertida': 0,
            'errores_formato': 0
        }

        # Mapeo de meses en texto a número
        self.meses_texto = {
            'ENERO': '01', 'ENE': '01',
            'FEBRERO': '02', 'FEB': '02',
            'MARZO': '03', 'MAR': '03',
            'ABRIL': '04', 'ABR': '04',
            'MAYO': '05', 'MAY': '05',
            'JUNIO': '06', 'JUN': '06',
            'JULIO': '07', 'JUL': '07',
            'AGOSTO': '08', 'AGO': '08',
            'SEPTIEMBRE': '09', 'SEP': '09', 'SEPT': '09',
            'OCTUBRE': '10', 'OCT': '10',
            'NOVIEMBRE': '11', 'NOV': '11',
            'DICIEMBRE': '12', 'DIC': '12'
        }

    def _validar_fecha(self, dia: int, mes: int, anio: int) -> bool:
        """Valida si una fecha es válida"""
        try:
            datetime(anio, mes, dia)
            return True
        except:
            return False

    def _normalizar_fecha_individual(self, fecha_str: str) -> Optional[str]:
        """
        Convierte una fecha individual a formato dd/mm/aaaa
        Maneja formatos: dd/mm/yyyy, dd-mm-yyyy, d/m/yy, etc.
        """
        if not fecha_str:
            return None

        fecha_str = str(fecha_str).strip()

        # Patrón para detectar fechas con diferentes separadores
        # Soporta: / - . y espacios, con días/meses de 1 o 2 dígitos, años de 2 o 4 dígitos
        patron = r'(\d{1,2})[\s/\-\.](\d{1,2})[\s/\-\.](\d{2,4})'
        match = re.search(patron, fecha_str)

        if match:
            dia = match.group(1).zfill(2)
            mes = match.group(2).zfill(2)
            anio = match.group(3)

            # Expandir año de 2 dígitos a 4
            if len(anio) == 2:
                anio_int = int(anio)
                # Años 00-30 -> 2000-2030, 31-99 -> 1931-1999
                anio = '20' + anio if anio_int <= 30 else '19' + anio

            # Validar que sea una fecha válida
            try:
                dia_int = int(dia)
                mes_int = int(mes)
                anio_int = int(anio)

                if self._validar_fecha(dia_int, mes_int, anio_int):
                    return f"{dia}/{mes}/{anio}"
            except:
                pass

        return None

    def _extraer_fechas_del_periodo(self, valor: str) -> Tuple[Optional[str], Optional[str]]:
        """
        Extrae las dos fechas de un período (fecha inicio y fecha fin)
        Retorna: (fecha_inicio, fecha_fin) en formato dd/mm/aaaa
        """
        if not valor or pd.isna(valor):
            return None, None

        valor_original = str(valor).strip()
        valor_limpio = valor_original

        # Limpiar saltos de línea y espacios múltiples
        valor_limpio = re.sub(r'\s*\n\s*', ' ', valor_limpio)
        valor_limpio = re.sub(r'\s+', ' ', valor_limpio)

        # Quitar paréntesis y comillas
        valor_limpio = valor_limpio.strip('()"\'')

        # Caso especial PRIMERO: "1 AL 31 DE JULIO DE 2025" (antes de limpiar los meses)
        patron_rango_texto = r'(\d{1,2})\s+AL?\s+(\d{1,2})\s+DE\s+([A-Z]+)\s+DE\s+(\d{4})'
        match_texto = re.search(patron_rango_texto, valor_limpio.upper())

        if match_texto:
            dia_inicio = match_texto.group(1).zfill(2)
            dia_fin = match_texto.group(2).zfill(2)
            mes_texto = match_texto.group(3)
            anio = match_texto.group(4)

            mes = self.meses_texto.get(mes_texto)
            if mes:
                return f"{dia_inicio}/{mes}/{anio}", f"{dia_fin}/{mes}/{anio}"

        # Reemplazar meses en texto por números
        valor_upper = valor_limpio.upper()
        for mes_texto, mes_num in self.meses_texto.items():
            if mes_texto in valor_upper:
                # Patrón: dd-MES-yy -> dd-MM-yy
                valor_limpio = re.sub(
                    rf'\b(\d{{1,2}})-{mes_texto}-(\d{{2,4}})\b',
                    rf'\1-{mes_num}-\2',
                    valor_upper
                )

        # Caso especial: "01/07/2025A31/07/2025" o similar sin espacio entre fechas
        # Primero intentar detectar dos fechas pegadas con letras en medio
        patron_fechas_pegadas = r'(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})[A-Za-z]*(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})'
        match_pegadas = re.search(patron_fechas_pegadas, valor_limpio)

        if match_pegadas:
            fecha_inicio = self._normalizar_fecha_individual(match_pegadas.group(1))
            fecha_fin = self._normalizar_fecha_individual(match_pegadas.group(2))

            if fecha_inicio and fecha_fin:
                return fecha_inicio, fecha_fin

        # Patrón para encontrar dos fechas en el texto
        # Soporta formatos: dd/mm/yyyy, dd-mm-yyyy, d/m/yy
        patron_fecha = r'\b(\d{1,2})[\s/\-\.](\d{1,2})[\s/\-\.](\d{2,4})\b'
        fechas_encontradas = re.findall(patron_fecha, valor_limpio)

        if len(fechas_encontradas) >= 2:
            # Tomar primera y última fecha
            primera = fechas_encontradas[0]
            ultima = fechas_encontradas[-1]

            fecha_inicio = self._normalizar_fecha_individual(f"{primera[0]}/{primera[1]}/{primera[2]}")
            fecha_fin = self._normalizar_fecha_individual(f"{ultima[0]}/{ultima[1]}/{ultima[2]}")

            return fecha_inicio, fecha_fin

        elif len(fechas_encontradas) == 1:
            # Caso especial: "1-31/07/2025"
            patron_rango_especial = r'(\d{1,2})\s*-\s*(\d{1,2})/(\d{1,2})/(\d{2,4})'
            match_especial = re.search(patron_rango_especial, valor_limpio)

            if match_especial:
                dia_inicio = match_especial.group(1).zfill(2)
                dia_fin = match_especial.group(2).zfill(2)
                mes = match_especial.group(3).zfill(2)
                anio = match_especial.group(4)

                # Expandir año si es necesario
                if len(anio) == 2:
                    anio_int = int(anio)
                    anio = '20' + anio if anio_int <= 30 else '19' + anio

                return f"{dia_inicio}/{mes}/{anio}", f"{dia_fin}/{mes}/{anio}"

        return None, None

    def _detectar_errores(self, fecha_inicio: str, fecha_fin: str, valor_original: str) -> Dict:
        """
        Detecta errores en el período:
        - Años inconsistentes
        - Fechas invertidas (inicio > fin)
        - Fechas con formato yyyy
        - Otros errores
        """
        errores = []
        tiene_error = False

        if not fecha_inicio or not fecha_fin:
            return {
                'tiene_error': True,
                'tipo_error': 'formato_invalido',
                'descripcion': 'No se pudieron extraer dos fechas válidas del período',
                'errores': ['Formato no reconocido']
            }

        # Detectar si tiene "yyyy" literal
        if 'yyyy' in valor_original.lower():
            errores.append('Contiene año en formato "yyyy" (placeholder)')
            tiene_error = True

        try:
            # Parsear fechas
            inicio_partes = fecha_inicio.split('/')
            fin_partes = fecha_fin.split('/')

            dia_ini, mes_ini, anio_ini = int(inicio_partes[0]), int(inicio_partes[1]), int(inicio_partes[2])
            dia_fin, mes_fin, anio_fin = int(fin_partes[0]), int(fin_partes[1]), int(fin_partes[2])

            # Validar que las fechas sean válidas
            if not self._validar_fecha(dia_ini, mes_ini, anio_ini):
                errores.append(f'Fecha de inicio inválida: {fecha_inicio}')
                tiene_error = True

            if not self._validar_fecha(dia_fin, mes_fin, anio_fin):
                errores.append(f'Fecha de fin inválida: {fecha_fin}')
                tiene_error = True

            # Verificar consistencia de años
            diferencia_años = abs(anio_fin - anio_ini)

            # Si la diferencia de años es mayor a 1, es un error probable
            if diferencia_años > 1:
                errores.append(f'Años inconsistentes: inicio={anio_ini}, fin={anio_fin} (diferencia: {diferencia_años} años)')
                tiene_error = True
                self.stats['errores_año'] += 1

            # Si tienen el mismo mes pero diferente año (muy probable error de tipeo)
            elif mes_ini == mes_fin and anio_ini != anio_fin and diferencia_años == 1:
                errores.append(f'Mismo mes pero diferente año: {fecha_inicio} a {fecha_fin}')
                tiene_error = True
                self.stats['errores_año'] += 1

            # Verificar fechas invertidas (inicio después de fin)
            if self._validar_fecha(dia_ini, mes_ini, anio_ini) and self._validar_fecha(dia_fin, mes_fin, anio_fin):
                fecha_obj_ini = datetime(anio_ini, mes_ini, dia_ini)
                fecha_obj_fin = datetime(anio_fin, mes_fin, dia_fin)

                if fecha_obj_ini > fecha_obj_fin:
                    errores.append(f'Fecha invertida: inicio ({fecha_inicio}) es posterior a fin ({fecha_fin})')
                    tiene_error = True
                    self.stats['errores_fecha_invertida'] += 1

        except Exception as e:
            errores.append(f'Error al validar fechas: {str(e)}')
            tiene_error = True

        tipo_error = None
        if tiene_error:
            if any('inconsistente' in e.lower() or 'año' in e.lower() for e in errores):
                tipo_error = 'error_año'
            elif any('invertida' in e.lower() for e in errores):
                tipo_error = 'fecha_invertida'
            elif any('yyyy' in e.lower() for e in errores):
                tipo_error = 'formato_yyyy'
            else:
                tipo_error = 'error_validacion'

        return {
            'tiene_error': tiene_error,
            'tipo_error': tipo_error,
            'descripcion': '; '.join(errores) if errores else 'Sin errores',
            'errores': errores
        }

    def normalizar(self, valor: any) -> Dict:
        """
        Normaliza un valor de PERIODO LIQUIDADO

        Retorna un diccionario con:
        - valor_original: el valor original
        - valor_normalizado: formato dd/mm/aaaa a dd/mm/aaaa
        - fecha_inicio: fecha de inicio normalizada
        - fecha_fin: fecha de fin normalizada
        - tiene_error: bool
        - tipo_error: tipo de error detectado
        - descripcion_error: descripción del error
        - metodo: método de normalización usado
        """
        self.stats['total'] += 1

        if pd.isna(valor) or valor == '' or valor is None:
            return {
                'valor_original': '',
                'valor_normalizado': '',
                'fecha_inicio': '',
                'fecha_fin': '',
                'tiene_error': False,
                'tipo_error': None,
                'descripcion_error': 'Valor vacío',
                'metodo': 'valor_vacio'
            }

        valor_str = str(valor).strip()

        # Extraer las dos fechas del período
        fecha_inicio, fecha_fin = self._extraer_fechas_del_periodo(valor_str)

        if not fecha_inicio or not fecha_fin:
            self.stats['errores'] += 1
            self.stats['errores_formato'] += 1
            return {
                'valor_original': valor_str,
                'valor_normalizado': valor_str,  # Dejar como estaba si no se pudo normalizar
                'fecha_inicio': '',
                'fecha_fin': '',
                'tiene_error': True,
                'tipo_error': 'formato_no_reconocido',
                'descripcion_error': 'No se pudieron extraer dos fechas válidas',
                'metodo': 'sin_cambios'
            }

        # Detectar errores en las fechas extraídas
        resultado_validacion = self._detectar_errores(fecha_inicio, fecha_fin, valor_str)

        # Construir el valor normalizado en formato estándar
        valor_normalizado = f"{fecha_inicio} a {fecha_fin}"

        if resultado_validacion['tiene_error']:
            self.stats['errores'] += 1
        else:
            self.stats['normalizados'] += 1

        return {
            'valor_original': valor_str,
            'valor_normalizado': valor_normalizado,
            'fecha_inicio': fecha_inicio,
            'fecha_fin': fecha_fin,
            'tiene_error': resultado_validacion['tiene_error'],
            'tipo_error': resultado_validacion['tipo_error'],
            'descripcion_error': resultado_validacion['descripcion'],
            'metodo': 'normalizado_exitoso' if not resultado_validacion['tiene_error'] else 'normalizado_con_errores'
        }

    def normalizar_columna(self, df: pd.DataFrame, columna: str = 'PERIODO LIQUIDADO') -> pd.DataFrame:
        """
        Normaliza una columna completa de un DataFrame

        Agrega las siguientes columnas:
        - {columna}_NORMALIZADO: valor normalizado
        - {columna}_ERROR: marca de error (SI/NO)
        - {columna}_TIPO_ERROR: tipo de error
        - {columna}_DESCRIPCION_ERROR: descripción del error
        """
        if columna not in df.columns:
            raise ValueError(f"La columna '{columna}' no existe en el DataFrame")

        resultados = []

        for idx, valor in df[columna].items():
            resultado = self.normalizar(valor)
            resultados.append(resultado)

        # Agregar columnas al DataFrame
        df[f'{columna}_NORMALIZADO'] = [r['valor_normalizado'] for r in resultados]
        df[f'{columna}_ERROR'] = [('SI' if r['tiene_error'] else 'NO') for r in resultados]
        df[f'{columna}_TIPO_ERROR'] = [r['tipo_error'] if r['tipo_error'] else '' for r in resultados]
        df[f'{columna}_DESCRIPCION_ERROR'] = [r['descripcion_error'] for r in resultados]

        # Reemplazar la columna original por la normalizada
        df[columna] = df[f'{columna}_NORMALIZADO']

        return df

    def obtener_estadisticas(self) -> Dict:
        """Retorna estadísticas del proceso de normalización"""
        return self.stats.copy()

    def generar_reporte_errores(self, df: pd.DataFrame, columna: str = 'PERIODO LIQUIDADO') -> pd.DataFrame:
        """
        Genera un DataFrame con solo los registros que tienen errores
        """
        columna_error = f'{columna}_ERROR'

        if columna_error not in df.columns:
            raise ValueError(f"Debe ejecutar normalizar_columna() primero")

        df_errores = df[df[columna_error] == 'SI'].copy()

        return df_errores


# ============================================================================
# FUNCIÓN DE PRUEBA
# ============================================================================
def probar_normalizador():
    """Función para probar el normalizador con los casos de ejemplo"""

    casos_prueba = [
        "(01/07/2025 AL 15/07/2025)",
        "01/07/2025-15/07/2069",  # Error de año
        "01/07/yyyy A 31/07/yyyy",  # Error formato yyyy
        "01/07/2025 A 30/06/2025",  # Fecha invertida
        "1 AL 31 DE JULIO DE 2025",
        "01-JUL-25-31-JUL-25",
        "1-31/07/2025",
        "20/07/2025 y 25/07/2025",
        "01/07/25 A 15/07/25",
        "01-07-2025 A 15-07-2025",
        "(30-06-2025 A 30-07-2025)",
        "01/07/2025   A  15/07/2025 ",
        "01/07/2025A31/07/2025",
    ]

    normalizador = NormalizadorPeriodoLiquidado()

    print("=" * 100)
    print("PRUEBA DEL NORMALIZADOR DE PERIODO LIQUIDADO")
    print("=" * 100)
    print()

    for caso in casos_prueba:
        resultado = normalizador.normalizar(caso)

        print(f"Original:     {caso}")
        print(f"Normalizado:  {resultado['valor_normalizado']}")
        print(f"Error:        {resultado['tiene_error']}")
        if resultado['tiene_error']:
            print(f"Tipo Error:   {resultado['tipo_error']}")
            print(f"Descripción:  {resultado['descripcion_error']}")
        print("-" * 100)

    print("\nESTADÍSTICAS:")
    print(normalizador.obtener_estadisticas())


if __name__ == "__main__":
    probar_normalizador()
