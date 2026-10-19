"""Escritura de las filas nuevas en el libro destino.

Motores disponibles:
- "com": usa Microsoft Excel via COM (pywin32). Es el motor recomendado porque
  conserva graficos, tablas dinamicas, validaciones de datos y todo el formato
  del libro original.
- "openpyxl": motor de respaldo en Python puro. ADVERTENCIA: al guardar con
  openpyxl se pueden perder graficos, tablas dinamicas y validaciones de datos
  del libro destino.
"""

from __future__ import annotations

import datetime
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from .parsing import date_to_serial, time_to_fraction
from .planner import Plan


@dataclass
class WriteResult:
    engine: str
    rows_written: int
    first_row: int
    last_row: int
    backup_path: Optional[str] = None
    new_table_ref: Optional[str] = None
    warnings: list = field(default_factory=list)


def make_backup(destination_path, backup_dir=None) -> Path:
    destination_path = Path(destination_path)
    backup_dir = Path(backup_dir) if backup_dir else destination_path.parent
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    backup_path = backup_dir / f"{destination_path.stem}.backup-{stamp}{destination_path.suffix}"
    shutil.copy2(destination_path, backup_path)
    return backup_path


def _com_available() -> bool:
    try:
        import win32com.client  # noqa: F401
        import pythoncom  # noqa: F401
    except ImportError:
        return False
    return True


def write_plan(
    plan: Plan,
    engine: str = "auto",
    backup: bool = True,
    backup_dir=None,
) -> WriteResult:
    if not plan.new_rows:
        return WriteResult(
            engine="ninguno",
            rows_written=0,
            first_row=plan.start_row,
            last_row=plan.start_row - 1,
            new_table_ref=None,
        )

    engine = engine.lower()
    if engine == "auto":
        engine = "com" if _com_available() else "openpyxl"
    if engine == "com" and not _com_available():
        raise RuntimeError(
            "El motor 'com' requiere pywin32 y Microsoft Excel instalado. "
            "Instale pywin32 (pip install pywin32) o use --engine openpyxl."
        )

    backup_path = None
    if backup:
        backup_path = make_backup(plan.destination_path, backup_dir)

    if engine == "com":
        result = _write_with_com(plan)
    elif engine == "openpyxl":
        result = _write_with_openpyxl(plan)
    else:
        raise ValueError(f"Motor desconocido: {engine}")
    result.backup_path = str(backup_path) if backup_path else None
    return result


# ---------------------------------------------------------------------------
# Motor COM (Excel)
# ---------------------------------------------------------------------------

def _write_with_com(plan: Plan) -> WriteResult:
    import pythoncom
    import win32com.client

    warnings: list[str] = []
    pythoncom.CoInitialize()
    excel = None
    workbook = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = excel.Workbooks.Open(str(Path(plan.destination_path).resolve()))
        sheet = workbook.Worksheets(plan.destination_sheet)

        first = plan.start_row
        last = plan.start_row + len(plan.new_rows) - 1
        rows = plan.new_rows

        # Q y T se fuerzan a texto ANTES de escribir para que Excel no convierta
        # series o numeros de parte a numero (perderia ceros a la izquierda).
        sheet.Range(f"Q{first}:Q{last}").NumberFormat = "@"
        sheet.Range(f"T{first}:T{last}").NumberFormat = "@"

        # Columna B (fecha real como numero de serie de Excel; evita desfases por
        # la conversion de zonas horarias de pywin32), U y V (horas reales).
        b_values = []
        u_values = []
        v_values = []
        for row in rows:
            b = row.cells.get("B")
            if isinstance(b, (datetime.date, datetime.datetime)):
                b_values.append([date_to_serial(b)])
            else:
                b_values.append([None])
            u = row.cells.get("U")
            v = row.cells.get("V")
            u_values.append([time_to_fraction(u) if isinstance(u, datetime.time) else None])
            v_values.append([time_to_fraction(v) if isinstance(v, datetime.time) else None])

        sheet.Range(f"B{first}:B{last}").Value = tuple(b_values)
        sheet.Range(f"U{first}:U{last}").Value = tuple(u_values)
        sheet.Range(f"V{first}:V{last}").Value = tuple(v_values)

        # Resto de columnas simples (C..T excepto A, U, V)
        for col in ["C", "D", "E", "H", "I", "J", "K", "L", "M", "O", "P", "Q", "R", "S", "T", "Y"]:
            values = [(_cell_value(row.cells.get(col)),) for row in rows]
            sheet.Range(f"{col}{first}:{col}{last}").Value = tuple(values)

        # Formulas A y W fila por fila
        formula_a = plan.rules.get("formulas", "A", default='=TEXT(B{r},"[$-en-US]mmm-yy;@")')
        formula_w = plan.rules.get("formulas", "W", default="=V{r}-U{r}")
        for index, row_number in enumerate(range(first, last + 1)):
            sheet.Range(f"A{row_number}").Formula = formula_a.format(r=row_number)
            if "W" in rows[index].cells:
                sheet.Range(f"W{row_number}").Value = rows[index].cells["W"]
            else:
                sheet.Range(f"W{row_number}").Formula = formula_w.format(r=row_number)

        # Formatos de numero
        formats = plan.rules.get("formatos", default={}) or {}
        for col, fmt in formats.items():
            if col.startswith("_"):
                continue
            sheet.Range(f"{col}{first}:{col}{last}").NumberFormat = fmt

        # Ampliar la tabla para que las filas nuevas queden dentro
        new_table_ref = None
        last_col = plan.rules.get("destino", "columna_ultima", default="AC")
        if plan.table_name:
            try:
                table = sheet.ListObjects(plan.table_name)
                new_table_ref = f"A1:{last_col}{last}"
                table.Resize(sheet.Range(new_table_ref))
            except Exception as exc:  # pragma: no cover - depende de Excel
                warnings.append(f"No se pudo ampliar la tabla {plan.table_name}: {exc}")

        # Excel puede rellenar automaticamente columnas calculadas al ampliar
        # una tabla. Calibration no tiene hora final: conservar W vacia.
        for index, row in enumerate(rows, first):
            if "W" in row.cells:
                sheet.Range(f"W{index}").Value = row.cells["W"]

        workbook.Save()
        return WriteResult(
            engine="com",
            rows_written=len(rows),
            first_row=first,
            last_row=last,
            new_table_ref=new_table_ref,
            warnings=warnings,
        )
    finally:
        try:
            if workbook is not None:
                workbook.Close(SaveChanges=False)
        finally:
            if excel is not None:
                excel.Quit()
            pythoncom.CoUninitialize()


def _cell_value(value):
    if isinstance(value, datetime.datetime):
        return date_to_serial(value)
    if isinstance(value, datetime.date):
        return date_to_serial(value)
    if isinstance(value, datetime.time):
        return time_to_fraction(value)
    return value


# ---------------------------------------------------------------------------
# Motor openpyxl (respaldo)
# ---------------------------------------------------------------------------

def _write_with_openpyxl(plan: Plan) -> WriteResult:
    import openpyxl

    warnings = [
        "Motor openpyxl: se guardo el libro sin Excel. Es posible que se hayan "
        "perdido graficos, tablas dinamicas o validaciones de datos del destino.",
    ]
    workbook = openpyxl.load_workbook(plan.destination_path, data_only=False)
    try:
        sheet = workbook[plan.destination_sheet]
        first = plan.start_row
        last = plan.start_row + len(plan.new_rows) - 1
        rows = plan.new_rows

        formulas = plan.rules.get("formulas", default={}) or {}
        formula_a = formulas.get("A", '=TEXT(B{r},"[$-en-US]mmm-yy;@")')
        formula_w = formulas.get("W", "=V{r}-U{r}")

        for index, row in enumerate(rows):
            excel_row = first + index
            for col, value in row.cells.items():
                if value is not None:
                    sheet[f"{col}{excel_row}"] = value
            sheet[f"A{excel_row}"] = formula_a.format(r=excel_row)
            sheet[f"W{excel_row}"] = row.cells.get("W") if "W" in row.cells else formula_w.format(r=excel_row)

        formats = plan.rules.get("formatos", default={}) or {}
        for col, fmt in formats.items():
            if col.startswith("_"):
                continue
            for excel_row in range(first, last + 1):
                sheet[f"{col}{excel_row}"].number_format = fmt

        new_table_ref = None
        last_col = plan.rules.get("destino", "columna_ultima", default="AC")
        if plan.table_name and plan.table_name in sheet.tables:
            table = sheet.tables[plan.table_name]
            new_table_ref = f"A1:{last_col}{last}"
            table.ref = new_table_ref

        workbook.save(plan.destination_path)
        return WriteResult(
            engine="openpyxl",
            rows_written=len(rows),
            first_row=first,
            last_row=last,
            new_table_ref=new_table_ref,
            warnings=warnings,
        )
    finally:
        workbook.close()
