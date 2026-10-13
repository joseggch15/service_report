"""Lectura de los tres libros de Excel (dos fuentes y el destino)."""

from __future__ import annotations

import datetime
import warnings
from dataclasses import dataclass, field
from typing import Optional

import openpyxl

# openpyxl avisa que no soporta la extension de validacion de datos al LEER;
# es inofensivo porque solo se lee el archivo, no se guarda con openpyxl.
warnings.filterwarnings(
    "ignore",
    message="Data Validation extension is not supported and will be removed",
    category=UserWarning,
)

from .parsing import (
    as_int,
    clean_text,
    clean_text_multiline,
    minutes_of,
    parse_date_text,
    parse_time_text,
)

HEADER_ROW = 4
FIRST_DATA_ROW = 5


@dataclass
class ServiceReportRecord:
    excel_row: int
    submission_code: str
    date: Optional[datetime.date]
    date_raw: object
    start: Optional[datetime.time]
    finish: Optional[datetime.time]
    customer: Optional[str]
    department: Optional[str]
    location: Optional[str]
    occurrence: Optional[str]
    occurrence_description: Optional[str]
    detailed_description: Optional[str]
    technician: Optional[str]
    supervisor: Optional[str]
    condition: Optional[str]
    parts: list = field(default_factory=list)  # [(cantidad, numero de parte)]


@dataclass
class FuelTagRecord:
    excel_row: int
    submission_code: str
    install_date: Optional[datetime.date]
    install_time: Optional[datetime.time]
    equipment_id: object
    equipment_model: Optional[str]
    tag_serial: Optional[str]
    installation_type: Optional[str]
    n_tags: object
    supervisor: Optional[str]
    company: Optional[str]
    installed_by: Optional[str]


@dataclass
class DestinationRow:
    excel_row: int
    raw_b: object
    date: Optional[datetime.date]
    start_minutes: Optional[int]
    finish_minutes: Optional[int]
    start_time: Optional[datetime.time]
    finish_time: Optional[datetime.time]
    q_value: object  # ADDITIONAL DESCRIPTION (serial para filas del Fuel Tag Log)
    r_value: object  # DESCRIPTION OF WORK CARRIED OUT (equipo para filas FT)
    job_card: object


@dataclass
class DestinationSheet:
    """Vista de la hoja destino '2024-2025'."""

    sheet_title: str
    table_name: Optional[str]
    table_ref: Optional[str]
    last_data_row: int
    last_job_card_integer: Optional[int]
    rows: list[DestinationRow]


def _iter_data_rows(ws, first_data_row: int = FIRST_DATA_ROW):
    for row in range(first_data_row, ws.max_row + 1):
        yield row


def read_service_report(path) -> list[ServiceReportRecord]:
    """Lee la hoja 'Form Submissions' y la hoja 'Detailed part description' del Service Report."""
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb["Form Submissions"]
        records: list[ServiceReportRecord] = []
        for row in _iter_data_rows(ws):
            code = clean_text(ws.cell(row=row, column=2).value)  # B Submission Code
            if code is None:
                continue
            records.append(
                ServiceReportRecord(
                    excel_row=row,
                    submission_code=str(code),
                    date=parse_date_text(ws.cell(row=row, column=24).value),  # X Date
                    date_raw=ws.cell(row=row, column=24).value,
                    start=parse_time_text(ws.cell(row=row, column=22).value),  # V Service Start
                    finish=parse_time_text(ws.cell(row=row, column=23).value),  # W Service Conclusion
                    customer=clean_text(ws.cell(row=row, column=19).value),  # S Customer
                    department=clean_text(ws.cell(row=row, column=20).value),  # T Department
                    location=clean_text(ws.cell(row=row, column=21).value),  # U Location
                    occurrence=clean_text(ws.cell(row=row, column=25).value),  # Y Occurrance
                    occurrence_description=clean_text(ws.cell(row=row, column=26).value),  # Z
                    detailed_description=clean_text_multiline(ws.cell(row=row, column=27).value),  # AA
                    technician=clean_text(ws.cell(row=row, column=34).value),  # AH Technician
                    supervisor=clean_text(ws.cell(row=row, column=35).value),  # AI Supervisor
                    condition=clean_text(ws.cell(row=row, column=8).value),  # H Condition
                )
            )

        records_by_code = {r.submission_code: r for r in records}

        if "Detailed part description" in wb.sheetnames:
            wparts = wb["Detailed part description"]
            for row in _iter_data_rows(wparts):
                code = clean_text(wparts.cell(row=row, column=2).value)  # B Submission Code
                if code is None:
                    continue
                record = records_by_code.get(str(code))
                if record is not None:
                    record.parts.append(
                        (
                            clean_text(wparts.cell(row=row, column=5).value),  # E Quantity
                            clean_text(wparts.cell(row=row, column=7).value),  # G Part Number
                        )
                    )
        return records
    finally:
        wb.close()


def _split_datetime(value):
    """Separa fecha y hora de un valor nativo o de texto dd/mm/aaaa HH:MM[:SS]."""
    if isinstance(value, datetime.datetime):
        return value.date(), value.time()
    if isinstance(value, datetime.date):
        return value, None
    if isinstance(value, str):
        date_part = parse_date_text(value)
        time_part = None
        if " " in value:
            time_part = parse_time_text(value.split(" ", 1)[1])
        return date_part, time_part
    return None, None


def read_fuel_tag_log(path) -> list[FuelTagRecord]:
    """Lee la hoja 'Form Submissions' del Fuel Tag Log."""
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb["Form Submissions"]
        records: list[FuelTagRecord] = []
        for row in _iter_data_rows(ws):
            code = clean_text(ws.cell(row=row, column=2).value)
            if code is None:
                continue
            dt = ws.cell(row=row, column=19).value  # S Installation Date And Time
            install_date, install_time = _split_datetime(dt)
            records.append(
                FuelTagRecord(
                    excel_row=row,
                    submission_code=str(code),
                    install_date=install_date,
                    install_time=install_time,
                    equipment_id=clean_text(ws.cell(row=row, column=20).value),  # T Equipment Id
                    equipment_model=clean_text(ws.cell(row=row, column=21).value),  # U Equipment Model
                    tag_serial=clean_text(ws.cell(row=row, column=23).value),  # W Tag Serial Number
                    installation_type=clean_text(ws.cell(row=row, column=25).value),  # Y Type Of Installtion
                    n_tags=clean_text(ws.cell(row=row, column=26).value),  # Z #Tags
                    supervisor=clean_text(ws.cell(row=row, column=30).value),  # AD Supervisor
                    company=clean_text(ws.cell(row=row, column=31).value),  # AE Company
                    installed_by=clean_text(ws.cell(row=row, column=34).value),  # AH Installed By
                )
            )
        return records
    finally:
        wb.close()


def read_destination(path, sheet_title="2024-2025", table_name="Table35") -> DestinationSheet:
    """Lee la hoja destino completa (A..AC) y la informacion de la tabla."""
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        ws = wb[sheet_title]
        rows: list[DestinationRow] = []
        last_data_row = 1
        last_job_card = None
        for row in range(2, ws.max_row + 1):
            values = [ws.cell(row=row, column=c).value for c in range(1, 30)]  # A..AC
            if all(v is None for v in values):
                continue
            last_data_row = row
            job_card_int = as_int(values[2])  # C JOB CARD NUMBER
            if job_card_int is not None:
                last_job_card = job_card_int
            rows.append(
                DestinationRow(
                    excel_row=row,
                    raw_b=values[1],
                    date=parse_date_text(values[1]),
                    start_minutes=minutes_of(values[20]),  # U
                    finish_minutes=minutes_of(values[21]),  # V
                    start_time=parse_time_text(values[20]),
                    finish_time=parse_time_text(values[21]),
                    q_value=clean_text(values[16]),  # Q
                    r_value=clean_text(values[17]),  # R
                    job_card=values[2],
                )
            )
        table_ref_str = None
        tables = getattr(ws, "tables", None) or {}
        if table_name in tables:
            table_ref_str = tables[table_name].ref
        return DestinationSheet(
            sheet_title=sheet_title,
            table_name=table_name if table_ref_str else None,
            table_ref=table_ref_str,
            last_data_row=last_data_row,
            last_job_card_integer=last_job_card,
            rows=rows,
        )
    finally:
        wb.close()
