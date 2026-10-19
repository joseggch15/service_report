"""Transformacion de registros de origen a filas de la hoja destino (N-F-029)."""

from __future__ import annotations

import datetime
from dataclasses import dataclass, field
from typing import Optional

from .normalize import Rules
from .parsing import as_int
from .sources import CalibrationRecord, FuelTagRecord, ServiceReportRecord

COLUMNS = [
    "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O",
    "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC",
]


@dataclass
class NewRow:
    """Una fila nueva lista para escribir en el destino."""

    origin: str  # 'SR' | 'FT' | 'CR'
    source_code: str
    source_row: int
    date: Optional[datetime.date]
    sort_time: Optional[datetime.time]
    cells: dict = field(default_factory=dict)  # letra de columna -> valor (solo B..V)
    warnings: list = field(default_factory=list)

    @property
    def sort_key(self):
        minutes = 24 * 60
        if self.sort_time is not None:
            minutes = self.sort_time.hour * 60 + self.sort_time.minute
        priority = {"SR": 0, "FT": 1, "CR": 2}.get(self.origin, 3)
        return (
            self.date or datetime.date.max,
            minutes,
            priority,
            self.source_row,
        )


def _split_technicians(text: Optional[str], rules: Rules, warnings: list) -> list:
    """Separa por coma, normaliza con la tabla de alias y llena en orden (maximo 4)."""
    if not text:
        return []
    names = [part.strip() for part in str(text).split(",") if part.strip()]
    normalized = []
    for name in names:
        canonical = rules.map_technician(name)
        if canonical:
            normalized.append(canonical)
    if len(normalized) > 4:
        warnings.append(
            f"Se encontraron {len(normalized)} tecnicos; solo caben 4 (Technician 1-4): {names}"
        )
        normalized = normalized[:4]
    return normalized


def _join_parts(parts: list) -> tuple:
    """Devuelve (QTY, PARTS USAGE). Con varias partes: '1, 1' y lista separada por coma."""
    if not parts:
        return None, None
    quantities = []
    numbers = []
    for qty, number in parts:
        quantities.append("" if qty is None else str(qty))
        numbers.append("" if number is None else str(number))
    if len(parts) == 1:
        qty_value = quantities[0]
        qty_out = as_int(qty_value) if qty_value != "" else None
    else:
        qty_out = ", ".join(q for q in quantities)
    parts_out = ", ".join(n for n in numbers if n != "")
    return qty_out, (parts_out or None)


def transform_service_report(record: ServiceReportRecord, rules: Rules) -> NewRow:
    warnings: list[str] = []
    if record.date is None:
        warnings.append(f"Registro {record.submission_code}: fecha ilegible ({record.date_raw!r})")

    technicians = _split_technicians(record.technician, rules, warnings)
    qty, parts_usage = _join_parts(record.parts)
    service_type = rules.map_service_type(record.occurrence)

    cells = {
        "B": record.date,
        "D": rules.type_for_occurrence(record.occurrence),
        "E": rules.map_location(record.location),
        "H": record.supervisor,
        "I": technicians[0] if len(technicians) > 0 else None,
        "J": technicians[1] if len(technicians) > 1 else None,
        "K": technicians[2] if len(technicians) > 2 else None,
        "L": technicians[3] if len(technicians) > 3 else None,
        "M": rules.map_department(record.department),
        "O": service_type,
        "P": service_type,  # TASK GROUP = SERVICE TYPE (patron vigente)
        "Q": record.occurrence_description,
        "R": record.detailed_description,
        "S": qty,
        "T": parts_usage,
        "U": record.start,
        "V": record.finish,
    }
    return NewRow(
        origin="SR",
        source_code=record.submission_code,
        source_row=record.excel_row,
        date=record.date,
        sort_time=record.start,
        cells=cells,
        warnings=warnings,
    )


def transform_fuel_tag_log(record: FuelTagRecord, rules: Rules) -> NewRow:
    warnings: list[str] = []
    if record.install_date is None:
        warnings.append(
            f"Registro {record.submission_code}: fecha de instalacion ilegible"
        )
    service_type = rules.get("fuel_tag_log", "service_type", default=(
        "TAG INSTALLATION/UPDATE/REMOVAL/REPLACEMENT"
    ))
    technician = rules.map_technician(record.installed_by)
    cells = {
        "B": record.install_date,
        "D": rules.type_for_occurrence(service_type),
        "E": rules.get("fuel_tag_log", "ubicacion_por_defecto", default=None),
        "H": record.supervisor,
        "I": technician,
        "J": None,
        "K": None,
        "L": None,
        "M": rules.get("fuel_tag_log", "departamento_por_defecto", default=None),
        "O": service_type,
        "P": service_type,
        "Q": record.tag_serial,
        "R": record.equipment_id,
        "S": as_int(record.n_tags) if record.n_tags is not None else None,
        "T": None,
        "U": record.install_time,
        "V": None,
    }
    return NewRow(
        origin="FT",
        source_code=record.submission_code,
        source_row=record.excel_row,
        date=record.install_date,
        sort_time=record.install_time,
        cells=cells,
        warnings=warnings,
    )


def transform_calibration_report(record: CalibrationRecord, rules: Rules) -> NewRow:
    """Mapeo del Calibration Report basado en las calibraciones historicas."""
    if record.date is None or record.start is None:
        raise ValueError(
            f"Calibration {record.submission_code}, fila {record.excel_row}: "
            f"Date & Time Of Calibration ilegible ({record.date_raw!r})"
        )
    if not record.meter_id:
        raise ValueError(
            f"Calibration {record.submission_code}, fila {record.excel_row}: falta Meter Id"
        )
    warnings: list[str] = []
    technicians = _split_technicians(record.technicians, rules, warnings)
    location = record.location
    location_map = rules.get("calibration_report", "ubicaciones", default={}) or {}
    department_map = rules.get("calibration_report", "departamentos", default={}) or {}
    location_key = str(location or "").strip().upper()
    mapped_location = location_map.get(location_key, rules.map_location(location))
    department = department_map.get(location_key)
    if department is None:
        warnings.append(
            f"Calibration {record.submission_code}: ubicacion sin departamento configurado "
            f"({location!r}); NEWMONT DEPARTMENT queda vacio"
        )
    description = []
    if record.description:
        description.append(record.description)
    readings = []
    for label, value in (
        ("FMS reading", record.fms_reading),
        ("Prover reading", record.prover_reading),
        ("K-factor", record.k_factor),
    ):
        if value is not None:
            readings.append(f"{label}: {value}")
    if readings:
        description.append("\n".join(readings))
    equipment = " - ".join(str(v) for v in (record.flow_computer, record.meter_id) if v)
    cells = {
        "B": record.date,
        "D": rules.get("calibration_report", "tipo", default="MAINTENANCE"),
        "E": mapped_location,
        "H": rules.map_technician(record.lead or record.supervisor),
        "I": technicians[0] if len(technicians) > 0 else None,
        "J": technicians[1] if len(technicians) > 1 else None,
        "K": technicians[2] if len(technicians) > 2 else None,
        "L": technicians[3] if len(technicians) > 3 else None,
        "M": department,
        "O": rules.map_service_type("CALIBRATION"),
        "P": "CALIBRATION",
        "Q": f"{equipment} Calibration",
        "R": "\n\n".join(description) or None,
        "S": None,
        "T": None,
        "U": record.start,
        "V": None,
        "W": None,  # El formulario no registra hora final ni duracion.
        "Y": record.submission_code,
    }
    return NewRow(
        origin="CR", source_code=record.submission_code, source_row=record.excel_row,
        date=record.date, sort_time=record.start, cells=cells, warnings=warnings,
    )
