"""Exporta acopio por mes desde el consolidado (tabla dinámica).

Lee el consolidado Excel con la hoja IDENTIFICADOR LIQUIDACION y su tabla
dinámica, filtra por PERIODO REPORTE (año/mes) y genera un archivo
acopio_<mes>_<año>.xlsx por cada periodo con datos.

Al exportar se restauran los nombres de columna anteriores (ver
RENOMBRAR_ENCABEZADOS) porque los procesos siguientes los siguen usando.

Uso (desde la app o línea de comandos):
  python exportar_acopio_mensual.py --source "consolidado.xlsx" --out-dir "C:\\salida" --years 2026 --months junio
  python exportar_acopio_mensual.py --source "..." --out-dir "..." --years 2026 --months mayo,junio -y

Requiere Microsoft Excel instalado (automatización COM vía pywin32).
"""
from __future__ import annotations

import argparse
import re
import sys
import time
import traceback
import unicodedata
from pathlib import Path

MONTHS = [
    "enero",
    "febrero",
    "marzo",
    "abril",
    "mayo",
    "junio",
    "julio",
    "agosto",
    "septiembre",
    "octubre",
    "noviembre",
    "diciembre",
]
MONTH_ALIASES = {
    "1": "enero",
    "01": "enero",
    "ene": "enero",
    "enero": "enero",
    "2": "febrero",
    "02": "febrero",
    "feb": "febrero",
    "febrero": "febrero",
    "3": "marzo",
    "03": "marzo",
    "mar": "marzo",
    "marzo": "marzo",
    "4": "abril",
    "04": "abril",
    "abr": "abril",
    "abril": "abril",
    "5": "mayo",
    "05": "mayo",
    "may": "mayo",
    "mayo": "mayo",
    "6": "junio",
    "06": "junio",
    "jun": "junio",
    "junio": "junio",
    "7": "julio",
    "07": "julio",
    "jul": "julio",
    "julio": "julio",
    "8": "agosto",
    "08": "agosto",
    "ago": "agosto",
    "agosto": "agosto",
    "9": "septiembre",
    "09": "septiembre",
    "sep": "septiembre",
    "sept": "septiembre",
    "septiembre": "septiembre",
    "10": "octubre",
    "oct": "octubre",
    "octubre": "octubre",
    "11": "noviembre",
    "nov": "noviembre",
    "noviembre": "noviembre",
    "12": "diciembre",
    "dic": "diciembre",
    "diciembre": "diciembre",
}

SHEET = "IDENTIFICADOR LIQUIDACION"
YEAR_F = "[REGISTRO HISTORICO DE REPORTES].[PERIODO REPORTE (Año)].[PERIODO REPORTE (Año)]"
MES_F = "[REGISTRO HISTORICO DE REPORTES].[PERIODO REPORTE (mes)].[PERIODO REPORTE (mes)]"
YEAR_ITEM = "[REGISTRO HISTORICO DE REPORTES].[PERIODO REPORTE (Año)].&[{}]"
MES_ITEM = "[REGISTRO HISTORICO DE REPORTES].[PERIODO REPORTE (mes)].&[{}]"


# La tabla dinámica del consolidado cambió el nombre de algunas columnas, pero
# los procesos que consumen acopio_<mes>_<año>.xlsx (cargar_acopio.py,
# cruce_liquidacion_acopio.py) siguen esperando los nombres anteriores. Se
# renombra el encabezado del archivo exportado, sin tocar el consolidado.
RENOMBRAR_ENCABEZADOS = {
    "CODIGO_FINAL_PREDIO": "CÓDIGO DE PREDIO NormalizarIdentificador",
    "DEPARTAMENTO_FINAL_PREDIO": "DEPARTAMENTO_predio_norm NormalizarIdentificador",
    "MUNICIPIO_FINAL_PREDIO": "MUNICIPIO_predio_norm NormalizarIdentificador",
}


def _clave_encabezado(nombre) -> str:
    """Clave de comparación: sin tildes, sin distinguir mayúsculas, ' ' == '_'."""
    txt = unicodedata.normalize("NFKD", str(nombre))
    txt = "".join(ch for ch in txt if not unicodedata.combining(ch))
    return re.sub(r"[\s_]+", " ", txt).strip().upper()


# Se aceptan variantes del nombre nuevo (tildes, guiones bajos, mayúsculas).
_RENOMBRAR_POR_CLAVE = {
    _clave_encabezado(k): v for k, v in RENOMBRAR_ENCABEZADOS.items()
}
_NOMBRES_ESPERADOS = {
    _clave_encabezado(v): v for v in RENOMBRAR_ENCABEZADOS.values()
}


def renombrar_encabezados(ws, n_cols: int, log=None) -> list[tuple[str, str]]:
    """Devuelve los nombres viejos en la fila 1 de la hoja exportada."""
    cambios: list[tuple[str, str]] = []
    presentes: set[str] = set()

    for c in range(1, n_cols + 1):
        actual = ws.Cells(1, c).Value
        if actual is None:
            continue
        clave = _clave_encabezado(actual)
        nuevo = _RENOMBRAR_POR_CLAVE.get(clave)
        if nuevo is not None:
            if str(actual) != nuevo:
                ws.Cells(1, c).Value = nuevo
                cambios.append((str(actual), nuevo))
            presentes.add(_clave_encabezado(nuevo))
        elif clave in _NOMBRES_ESPERADOS:
            presentes.add(clave)  # ya venía con el nombre anterior

    if log is not None:
        for viejo, nuevo in cambios:
            log(f"    renombrado: '{viejo}' -> '{nuevo}'")
        faltantes = [v for k, v in _NOMBRES_ESPERADOS.items() if k not in presentes]
        if faltantes:
            log(
                "    AVISO: no se encontraron estas columnas (ni con el nombre "
                "nuevo ni con el anterior): " + ", ".join(faltantes)
            )
    return cambios


def _split_tokens(raw: str) -> list[str]:
    return [t for t in re.split(r"[\s,;|]+", raw.strip()) if t]


def parse_years(raw: str) -> list[int]:
    years: list[int] = []
    for token in _split_tokens(raw):
        if re.fullmatch(r"\d{4}-\d{4}", token):
            a, b = map(int, token.split("-"))
            if a > b:
                a, b = b, a
            years.extend(range(a, b + 1))
        elif re.fullmatch(r"\d{4}", token):
            years.append(int(token))
        else:
            raise ValueError(f"Año no válido: {token!r}")
    return sorted(set(years))


def parse_months(raw: str) -> list[str]:
    if raw.strip().lower() in {"all", "todos", "*"}:
        return list(MONTHS)
    chosen: list[str] = []
    for token in _split_tokens(raw):
        key = token.lower().strip()
        if key not in MONTH_ALIASES:
            raise ValueError(f"Mes no válido: {token!r}")
        chosen.append(MONTH_ALIASES[key])
    return [m for m in MONTHS if m in set(chosen)]


def set_period(pt, year: int, month: str) -> None:
    year_f = pt.PivotFields(YEAR_F)
    mes_f = pt.PivotFields(MES_F)
    year_f.VisibleItemsList = (YEAR_ITEM.format(year),)
    mes_f.VisibleItemsList = (MES_ITEM.format(month),)


def row_count(pt) -> int:
    return int(pt.TableRange1.Rows.Count)


def export_current(excel, pt, out_path: Path, log=None) -> int:
    """Copia valores de la pivot a un xlsx nuevo. Devuelve filas de datos (sin encabezado)."""
    rng = pt.TableRange1
    n_rows = int(rng.Rows.Count)
    n_cols = int(rng.Columns.Count)

    new_wb = excel.Workbooks.Add()
    ws = new_wb.Worksheets(1)
    ws.Name = "ACOPIO"

    rng.Copy()
    ws.Range("A1").PasteSpecial(Paste=-4163)  # xlPasteValues
    try:
        excel.CutCopyMode = False
    except Exception:
        pass

    renombrar_encabezados(ws, n_cols, log=log)

    header = ws.Range(ws.Cells(1, 1), ws.Cells(1, n_cols))
    header.Font.Bold = True
    header.Font.Name = "Arial"
    header.Font.Size = 10
    try:
        ws.Rows(1).AutoFilter()
    except Exception:
        pass

    for c in range(1, n_cols + 1):
        ws.Columns(c).ColumnWidth = 18
    ws.Columns(1).ColumnWidth = 40
    if n_cols >= 15:
        ws.Columns(15).ColumnWidth = 45

    while new_wb.Worksheets.Count > 1:
        try:
            sh = new_wb.Worksheets(new_wb.Worksheets.Count)
            if sh.Name != "ACOPIO":
                sh.Delete()
            else:
                break
        except Exception:
            break

    out_path.parent.mkdir(parents=True, exist_ok=True)
    if out_path.exists():
        out_path.unlink()
    new_wb.SaveAs(str(out_path), FileFormat=51)  # xlOpenXMLWorkbook
    new_wb.Close(False)
    return n_rows - 1


def run_export(
    source: str | Path,
    out_dir: str | Path,
    years: list[int],
    months: list[str],
    log=print,
) -> int:
    """Exporta periodos seleccionados. 0=ok, 1=error, 2=parcial."""
    source_path = Path(source)
    out_dir_path = Path(out_dir)

    if not source_path.is_file():
        log(f"ERROR: no existe el archivo origen:\n  {source_path}")
        return 1
    if not years:
        log("ERROR: indique al menos un año.")
        return 1
    if not months:
        log("ERROR: indique al menos un mes.")
        return 1

    try:
        import win32com.client
    except ImportError:
        log(
            "ERROR: falta pywin32 (win32com). Instale con:\n"
            "  pip install pywin32"
        )
        return 1

    out_dir_path.mkdir(parents=True, exist_ok=True)
    log_path = out_dir_path / "_export_log.txt"
    results: list[tuple[str, int, str]] = []

    def _log(msg: str) -> None:
        log(msg)
        try:
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(msg + "\n")
        except OSError:
            pass

    try:
        log_path.write_text(
            f"Export started {time.strftime('%Y-%m-%d %H:%M:%S')}\n", encoding="utf-8"
        )
    except OSError:
        pass

    _log(f"Selection years={years} months={months}")
    _log(f"Source: {source_path}")
    _log(f"Out dir: {out_dir_path}")

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    excel.EnableEvents = False
    excel.ScreenUpdating = False

    wb = None
    try:
        _log(f"Opening source: {source_path}")
        wb = excel.Workbooks.Open(str(source_path), ReadOnly=False, UpdateLinks=0)
        try:
            ws = wb.Worksheets(SHEET)
        except Exception:
            _log(f"ERROR: no se encontró la hoja '{SHEET}' en el consolidado.")
            return 1
        try:
            pt = ws.PivotTables(1)
        except Exception:
            _log(
                f"ERROR: la hoja '{SHEET}' no tiene tabla dinámica. "
                "Verifique que el archivo sea el consolidado de acopio esperado."
            )
            return 1

        _log(f"Pivot: {pt.Name}, initial rows={row_count(pt)}")

        periods: list[tuple[int, str, int]] = []
        _log("Buscando periodos con datos...")
        for year in years:
            for month in months:
                try:
                    set_period(pt, year, month)
                    n = row_count(pt)
                    data_rows = n - 1
                    if data_rows > 0:
                        periods.append((year, month, data_rows))
                        _log(f"  FOUND {year}-{month}: {data_rows:,} rows")
                    else:
                        _log(f"  empty {year}-{month}")
                except Exception as e:
                    _log(f"  skip {year}-{month}: {e}")

        if not periods:
            _log("ERROR: no hay datos para los años/meses seleccionados.")
            return 1

        _log(f"\nExportando {len(periods)} archivo(s) a {out_dir_path} ...")
        for year, month, expected in periods:
            fname = f"acopio_{month}_{year}.xlsx"
            out_path = out_dir_path / fname
            try:
                t0 = time.time()
                set_period(pt, year, month)
                n = export_current(excel, pt, out_path, log=_log)
                elapsed = time.time() - t0
                size_mb = out_path.stat().st_size / (1024 * 1024)
                msg = (
                    f"OK {fname}: {n:,} rows, {size_mb:.1f} MB, {elapsed:.1f}s "
                    f"(expected ~{expected:,})"
                )
                _log(msg)
                results.append((fname, n, "OK"))
            except Exception as e:
                _log(f"FAIL {fname}: {e}")
                traceback.print_exc()
                results.append((fname, 0, f"FAIL: {e}"))

        _log("\n=== RESUMEN ===")
        ok = sum(1 for _, _, s in results if s == "OK")
        _log(f"Exportados OK: {ok}/{len(results)}")
        for fname, n, status in results:
            _log(f"  {status:4} {fname} ({n:,} rows)")
        return 0 if ok == len(results) else 2
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            excel.ScreenUpdating = True
            excel.Quit()
        except Exception:
            pass
        wb = None
        excel = None
        import gc

        gc.collect()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Exporta acopio por mes desde la tabla dinámica del consolidado."
    )
    p.add_argument("--source", required=True, help="Ruta del consolidado .xlsx")
    p.add_argument("--out-dir", required=True, help="Carpeta de salida de acopio_*.xlsx")
    p.add_argument("--years", required=True, help="Ej: 2026 o 2025,2026")
    p.add_argument(
        "--months",
        nargs="+",
        required=True,
        help="Ej: junio  o  mayo,junio  o  5 6  o  all",
    )
    p.add_argument(
        "-y",
        "--yes",
        action="store_true",
        help="Sin confirmación (la app siempre lo usa así).",
    )
    return p.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        years = parse_years(args.years)
        months = parse_months(" ".join(args.months))
    except ValueError as e:
        print(f"ERROR: {e}")
        return 1

    print("=== Exportar acopio por mes ===")
    print(f"Origen : {args.source}")
    print(f"Salida : {args.out_dir}")
    print(f"Años   : {years}")
    print(f"Meses  : {months}")
    print("Nota: si el archivo de salida ya existe, se reescribe.")
    print("-" * 60)

    if not args.yes:
        ans = input("¿Continuar? [s/N]: ").strip().lower()
        if ans not in {"s", "si", "sí", "y", "yes"}:
            print("Cancelado.")
            return 0

    return run_export(args.source, args.out_dir, years, months, log=print)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception:
        traceback.print_exc()
        raise SystemExit(1)
