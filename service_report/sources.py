"""Lectura por cabeceras de formularios CSV/Excel y del libro destino."""

from __future__ import annotations

import csv
import datetime
import io
import warnings
from dataclasses import dataclass, field
from pathlib import Path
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
class CalibrationRecord:
    excel_row: int
    submission_code: str
    date: Optional[datetime.date]
    date_raw: object
    start: Optional[datetime.time]
    flow_computer: Optional[str]
    meter_id: Optional[str]
    lead: Optional[str]
    technicians: Optional[str]
    description: Optional[str]
    location: Optional[str]
    supervisor: Optional[str]
    fms_reading: object
    prover_reading: object
    k_factor: object
    condition: Optional[str]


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
    task_group: Optional[str] = None
    service_type: Optional[str] = None
    report_number: Optional[str] = None


@dataclass
class DestinationSheet:
    """Vista de la hoja destino '2024-2025'."""

    sheet_title: str
    table_name: Optional[str]
    table_ref: Optional[str]
    last_data_row: int
    last_job_card_integer: Optional[int]
    rows: list[DestinationRow]


def _header_key(value) -> str:
    """Compara cabeceras sin depender de mayusculas ni espacios exteriores."""
    return " ".join(str(clean_text(value) or "").split()).casefold()


def _mapped_rows(rows, required_headers, label, any_header_prefixes=()):
    """Entrega (fila de origen, valores por cabecera), omitiendo el preambulo."""
    headers = None
    required = {_header_key(value): value for value in required_headers}
    for row_number, values in rows:
        if headers is None:
            candidate = [_header_key(value) for value in values]
            if "submission code" not in candidate:
                continue
            populated = [value for value in candidate if value]
            if len(populated) != len(set(populated)):
                raise ValueError(f"{label}: hay cabeceras duplicadas en la fila {row_number}.")
            missing = [display for key, display in required.items() if key not in candidate]
            if any_header_prefixes and not any(
                header.startswith(any_header_prefixes) for header in candidate
            ):
                missing.append("Meter Id (Tfl0848/Tfl0846/Tfl0847/Lfo L2/Lfo L3)")
            if missing:
                raise ValueError(
                    f"{label}: faltan cabeceras requeridas: {', '.join(missing)}. "
                    "Verifique que selecciono el formulario correcto."
                )
            headers = candidate
            continue
        if len(values) > len(headers) and any(clean_text(v) is not None for v in values[len(headers):]):
            raise ValueError(f"{label}: la fila {row_number} tiene mas valores que cabeceras.")
        mapped = {header: values[index] if index < len(values) else None
                  for index, header in enumerate(headers) if header}
        if clean_text(mapped.get("submission code")) is not None:
            yield row_number, mapped
    if headers is None:
        raise ValueError(f"{label}: no se encontro la cabecera 'Submission Code'.")


def _csv_rows(path):
    raw = Path(path).read_bytes()
    try:
        content = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        content = raw.decode("cp1252")
    # Buscar la cabecera en vez de confiar en Sniffer: los titulos del reporte
    # pueden contener comas aunque el separador real sea punto y coma o tab.
    for delimiter in (",", ";", "\t"):
        rows = []
        reader = csv.reader(io.StringIO(content, newline=""), delimiter=delimiter, strict=True)
        try:
            next_line = 1
            for values in reader:
                rows.append((next_line, values))
                next_line = reader.line_num + 1
        except csv.Error:
            continue
        if any("submission code" in [_header_key(v) for v in values] for _, values in rows):
            return rows
    raise ValueError(
        f"{path}: no se encontro la cabecera 'Submission Code' en un CSV "
        "separado por coma, punto y coma o tabulador."
    )


def _read_source_rows(path, required_headers, sheet_title="Form Submissions", any_header_prefixes=()):
    """Helper comun para las tres fuentes; mantiene el numero de fila original."""
    if Path(path).suffix.casefold() in {".csv", ".tsv"}:
        return list(_mapped_rows(_csv_rows(path), required_headers, str(path), any_header_prefixes))
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        if sheet_title not in wb.sheetnames:
            raise ValueError(f"{path}: no se encontro la hoja '{sheet_title}'.")
        ws = wb[sheet_title]
        return list(_mapped_rows(enumerate(ws.iter_rows(values_only=True), 1), required_headers,
                                 f"{path} ({sheet_title})", any_header_prefixes))
    finally:
        wb.close()


def read_service_report(path) -> list[ServiceReportRecord]:
    """Lee Service Report por cabeceras, incluyendo su hoja de partes en Excel."""
    source_rows = _read_source_rows(path, (
        "Submission Code", "Date", "Service Start", "Service Conclusion", "Occurrance",
    ))
    records = []
    for row, values in source_rows:
        records.append(ServiceReportRecord(
            excel_row=row,
            submission_code=str(clean_text(values["submission code"])),
            date=parse_date_text(values.get("date")),
            date_raw=values.get("date"),
            start=parse_time_text(values.get("service start")),
            finish=parse_time_text(values.get("service conclusion")),
            customer=clean_text(values.get("customer")),
            department=clean_text(values.get("department")),
            location=clean_text(values.get("location")),
            occurrence=clean_text(values.get("occurrance")),
            occurrence_description=clean_text(values.get("ocurrence description")),
            detailed_description=clean_text_multiline(values.get("detailed service description")),
            technician=clean_text(values.get("technician")),
            supervisor=clean_text(values.get("supervisor")),
            condition=clean_text(values.get("condition")),
        ))
    # Un CSV contiene una sola tabla: no interpretar las columnas agregadas de
    # partes como si fueran una hoja detallada ni fabricar registros de partes.
    if Path(path).suffix.casefold() not in {".csv", ".tsv"}:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        try:
            if "Detailed part description" in wb.sheetnames:
                records_by_code = {r.submission_code: r for r in records}
                ws = wb["Detailed part description"]
                parts_rows = _mapped_rows(enumerate(ws.iter_rows(values_only=True), 1),
                                          ("Submission Code", "Quantity", "Part Number"),
                                          f"{path} (Detailed part description)")
                for _, values in parts_rows:
                    record = records_by_code.get(str(clean_text(values["submission code"])))
                    if record is not None:
                        record.parts.append((clean_text(values.get("quantity")),
                                             clean_text(values.get("part number"))))
        finally:
            wb.close()
    return records


def _split_datetime(value):
    """Separa fecha y hora de un valor nativo o de texto dd/mm/aaaa HH:MM[:SS]."""
    if isinstance(value, datetime.datetime):
        return value.date(), value.time()
    if isinstance(value, datetime.date):
        return value, None
    if isinstance(value, str):
        date_part = parse_date_text(value)
        parts = value.strip().split(maxsplit=1)
        time_part = parse_time_text(parts[1]) if len(parts) > 1 else None
        return date_part, time_part
    return None, None


def read_fuel_tag_log(path) -> list[FuelTagRecord]:
    """Lee Fuel Tag Log de CSV o de la hoja 'Form Submissions'."""
    records = []
    source_rows = _read_source_rows(path, (
        "Submission Code", "Installation Date And Time", "Equipment Id", "Tag Serial Number",
    ))
    for row, values in source_rows:
        install_date, install_time = _split_datetime(values.get("installation date and time"))
        records.append(FuelTagRecord(
            excel_row=row,
            submission_code=str(clean_text(values["submission code"])),
            install_date=install_date,
            install_time=install_time,
            equipment_id=clean_text(values.get("equipment id")),
            equipment_model=clean_text(values.get("equipment model")),
            tag_serial=clean_text(values.get("tag serial number")),
            installation_type=clean_text(values.get("type of installtion")),
            n_tags=clean_text(values.get("#tags")),
            supervisor=clean_text(values.get("supervisor")),
            company=clean_text(values.get("company")),
            installed_by=clean_text(values.get("installed by")),
        ))
    return records


_METER_HEADERS = tuple(_header_key(value) for value in (
    "Meter Id (Tfl0848)", "Meter Id (Tfl0846)", "Meter Id (Tfl0847)",
    "Meter Id (Lfo L2)", "Meter Id (Lfo L3)",
))


def read_calibration_report(path) -> list[CalibrationRecord]:
    """Lee Calibration Report usando exclusivamente la fecha de calibracion."""
    source_rows = _read_source_rows(path, (
        "Submission Code", "Flow Computer", "Date & Time Of Calibration", "Calibration Description",
    ), any_header_prefixes=_METER_HEADERS)
    records = []
    for row, values in source_rows:
        meter_columns = [key for key in values if key.startswith(_METER_HEADERS)]
        if not meter_columns:
            raise ValueError(f"{path}: falta una cabecera Meter Id reconocida.")
        meter_values = [clean_text(values[key]) for key in meter_columns]
        meter_values = [value for value in meter_values if value is not None]
        if len({str(value).casefold() for value in meter_values}) > 1:
            raise ValueError(
                f"{path}: la fila {row} tiene varios Meter Id distintos: "
                f"{', '.join(str(value) for value in meter_values)}."
            )
        date_raw = values.get("date & time of calibration")
        calibration_date, calibration_time = _split_datetime(date_raw)
        records.append(CalibrationRecord(
            excel_row=row,
            submission_code=str(clean_text(values["submission code"])),
            date=calibration_date,
            date_raw=date_raw,
            start=calibration_time,
            flow_computer=clean_text(values.get("flow computer")),
            meter_id=meter_values[0] if meter_values else None,
            lead=clean_text(values.get("technician or lead")),
            technicians=clean_text(values.get("technicians")),
            description=clean_text_multiline(values.get("calibration description")),
            location=clean_text(values.get("location")),
            supervisor=clean_text(values.get("supervisor")),
            fms_reading=clean_text(values.get("calibration table - fms reading")),
            prover_reading=clean_text(values.get("calibration table - prover reading")),
            k_factor=clean_text(values.get("calibration table - k-factor")),
            condition=clean_text(values.get("condition")),
        ))
    return records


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
                    task_group=clean_text(values[15]),  # P
                    service_type=clean_text(values[14]),  # O
                    report_number=clean_text(values[24]),  # Y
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
