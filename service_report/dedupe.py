"""Reconocimiento de filas ya registradas en el destino (deduplicacion).

Reglas de emparejamiento (segun los requerimientos):
- Service Report: fecha + hora de inicio + hora de fin.
- Fuel Tag Log: numero de serie de la etiqueta (columna Q del destino) o,
  como respaldo, equipo + fecha (columna R + fecha B del destino).

El emparejamiento respeta la multiplicidad: por ejemplo, 3 registros identicos
en el origen consumen 3 filas del destino; las filas sobrantes del destino se
ignoran y los registros sobrantes del origen se consideran nuevos.
"""

from __future__ import annotations

from collections import Counter, defaultdict
import re
from dataclasses import dataclass, field
from typing import Optional

from .sources import CalibrationRecord, DestinationSheet, FuelTagRecord, ServiceReportRecord


def _norm(value) -> Optional[str]:
    if value is None:
        return None
    text = str(value).strip().upper()
    return text or None


@dataclass
class MatchResult:
    loaded: list = field(default_factory=list)
    new: list = field(default_factory=list)
    duplicates: list = field(default_factory=list)


def _meter_identity(text):
    """Codigo estable del medidor y alias historico LFO (sin codigo MER)."""
    text = str(text or "").upper()
    codes = re.findall(r"\bMER\.\d+\.\d+\.\d+\b", text)
    lane = re.search(r"\bLANE\s*(\d+)\b", text)
    flow = re.search(r"\b(HIGH|MEDIUM|LOW)[\s-]*FLOW\b", text)
    alias = f"LFO:{lane.group(1)}:{flow.group(1)}" if lane and flow else None
    return set(codes), alias


def match_calibration_report(
    records: list[CalibrationRecord], destination: DestinationSheet,
) -> MatchResult:
    """Reconoce codigos CR guardados o fecha/hora/medidor en el historico.

    La misma calibracion puede tener varios envios; no consume multiplicidad.
    Una fila agregada de varios medidores u otra tarea no es una coincidencia.
    """
    report_codes = set()
    meter_keys = set()
    legacy_keys = set()
    for row in destination.rows:
        if _norm(row.report_number):
            report_codes.add(_norm(row.report_number))
        if _norm(row.task_group) != "CALIBRATION":
            continue
        codes, alias = _meter_identity(f"{row.q_value or ''} {row.r_value or ''}")
        if len(codes) == 1:
            meter_keys.add((row.date, row.start_minutes, next(iter(codes))))
        elif not codes and alias:
            legacy_keys.add((row.date, row.start_minutes, alias))

    result = MatchResult()
    seen = {}
    for record in records:
        codes, alias = _meter_identity(record.meter_id)
        meter = next(iter(codes)) if len(codes) == 1 else _norm(record.meter_id)
        start = (record.start.hour * 60 + record.start.minute) if record.start else None
        key = (record.date, start, meter)
        # Datos incompletos nunca se emparejan por una clave de valores vacios.
        valid = record.date is not None and start is not None and meter is not None
        payload = tuple(_norm(value) for value in (
            record.start, record.flow_computer, record.lead, record.technicians,
            record.description, record.location, record.supervisor,
            record.fms_reading, record.prover_reading, record.k_factor, record.condition,
        ))
        if valid and key in seen and seen[key][1] != payload:
            raise ValueError(
                f"Calibration {seen[key][0]} y {record.submission_code}: misma fecha, "
                "hora y medidor con datos diferentes. Revise los envios antes de cargar."
            )
        loaded = _norm(record.submission_code) in report_codes
        if valid:
            loaded = loaded or key in meter_keys or (
                alias is not None and (record.date, start, alias) in legacy_keys
            )
        if loaded:
            result.loaded.append(record)
        elif valid and key in seen:
            result.duplicates.append(record)
        else:
            result.new.append(record)
        if valid:
            seen[key] = (record.submission_code, payload)
    return result


def match_service_report(
    records: list[ServiceReportRecord], destination: DestinationSheet
) -> MatchResult:
    """Empareja por (fecha, inicio, fin) contra todas las filas del destino."""
    available = Counter()
    for row in destination.rows:
        available[(row.date, row.start_minutes, row.finish_minutes)] += 1

    result = MatchResult()
    for record in records:
        key = (
            record.date,
            None if record.start is None else record.start.hour * 60 + record.start.minute,
            None if record.finish is None else record.finish.hour * 60 + record.finish.minute,
        )
        if record.date is not None and available.get(key, 0) > 0:
            available[key] -= 1
            result.loaded.append(record)
        else:
            result.new.append(record)
    return result


def match_fuel_tag_log(
    records: list[FuelTagRecord], destination: DestinationSheet
) -> MatchResult:
    """Empareja por serie de etiqueta (Q) o equipo+fecha (R+B); respeta multiplicidad."""
    rows_by_serial = defaultdict(list)
    serial_available = Counter()
    for row in destination.rows:
        serial = _norm(row.q_value)
        if serial is not None:
            serial_available[serial] += 1
            rows_by_serial[serial].append(row)

    consumed_rows = set()
    result = MatchResult()
    pending = []

    for record in records:
        serial = _norm(record.tag_serial)
        if serial is not None and serial_available.get(serial, 0) > 0:
            serial_available[serial] -= 1
            for row in rows_by_serial[serial]:
                if id(row) not in consumed_rows:
                    consumed_rows.add(id(row))
                    break
            result.loaded.append(record)
        else:
            pending.append(record)

    equip_available = Counter()
    for row in destination.rows:
        equip = _norm(row.r_value)
        if equip is not None and row.date is not None and id(row) not in consumed_rows:
            equip_available[(equip, row.date)] += 1

    for record in pending:
        equip = _norm(record.equipment_id)
        key = (equip, record.install_date) if equip and record.install_date else None
        if key is not None and equip_available.get(key, 0) > 0:
            equip_available[key] -= 1
            result.loaded.append(record)
        else:
            result.new.append(record)
    return result
