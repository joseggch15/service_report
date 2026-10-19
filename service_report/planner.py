"""Planificador: decide que filas son nuevas, las transforma y las numera."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from .dedupe import match_calibration_report, match_fuel_tag_log, match_service_report
from .normalize import Rules, load_rules
from .sources import (
    read_destination,
    read_calibration_report,
    read_fuel_tag_log,
    read_service_report,
)
from .transform import (
    NewRow, transform_calibration_report, transform_fuel_tag_log, transform_service_report,
)


@dataclass
class Plan:
    rules: Rules
    destination_path: Path
    destination_sheet: str
    table_name: Optional[str]
    start_row: int
    last_data_row: int
    first_job_card: int
    new_rows: list[NewRow]
    counts: dict = field(default_factory=dict)
    warnings: list = field(default_factory=list)


def build_plan(
    service_report_path,
    fuel_tag_log_path,
    destination_path,
    rules_path=None,
    sheet_title=None,
    table_name=None,
    calibration_report_path=None,
) -> Plan:
    rules = load_rules(rules_path)
    sheet_title = sheet_title or rules.get("destino", "hoja", default="2024-2025")
    table_name = table_name or rules.get("destino", "tabla", default="Table35")

    sr_records = read_service_report(service_report_path)
    ft_records = read_fuel_tag_log(fuel_tag_log_path)
    cr_records = read_calibration_report(calibration_report_path) if calibration_report_path else []
    destination = read_destination(destination_path, sheet_title=sheet_title, table_name=table_name)

    sr_match = match_service_report(sr_records, destination)
    ft_match = match_fuel_tag_log(ft_records, destination)
    cr_match = match_calibration_report(cr_records, destination)

    new_rows: list[NewRow] = []
    warnings: list[str] = []
    for record in sr_match.new:
        row = transform_service_report(record, rules)
        warnings.extend(row.warnings)
        new_rows.append(row)
    for record in ft_match.new:
        row = transform_fuel_tag_log(record, rules)
        warnings.extend(row.warnings)
        new_rows.append(row)
    for record in cr_match.new:
        row = transform_calibration_report(record, rules)
        warnings.extend(row.warnings)
        new_rows.append(row)
    for record in cr_match.duplicates:
        warnings.append(
            f"Calibration {record.submission_code}: envio duplicado de la misma "
            "fecha, hora y medidor; se omite"
        )

    if rules.get("opciones", "ordenar_nuevas_por_fecha_hora", default=True):
        new_rows.sort(key=lambda r: r.sort_key)

    start_job_card = (destination.last_job_card_integer or 0) + 1
    for offset, row in enumerate(new_rows):
        row.cells["C"] = start_job_card + offset

    counts = {
        "service_report_total": len(sr_records),
        "service_report_ya_cargados": len(sr_match.loaded),
        "service_report_nuevos": len(sr_match.new),
        "fuel_tag_total": len(ft_records),
        "fuel_tag_ya_cargados": len(ft_match.loaded),
        "fuel_tag_nuevos": len(ft_match.new),
        "calibration_total": len(cr_records),
        "calibration_ya_cargados": len(cr_match.loaded),
        "calibration_nuevos": len(cr_match.new),
        "calibration_duplicados_origen": len(cr_match.duplicates),
        "filas_nuevas_total": len(new_rows),
    }
    return Plan(
        rules=rules,
        destination_path=Path(destination_path),
        destination_sheet=sheet_title,
        table_name=destination.table_name,
        start_row=destination.last_data_row + 1,
        last_data_row=destination.last_data_row,
        first_job_card=start_job_card,
        new_rows=new_rows,
        counts=counts,
        warnings=warnings,
    )
