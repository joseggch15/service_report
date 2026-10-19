"""Reporte de la carga: resumen por consola y archivo JSON opcional."""

from __future__ import annotations

import datetime
import json
from pathlib import Path
from typing import Optional

from .planner import Plan
from .writers import WriteResult


def plan_to_dict(plan: Plan, write_result: Optional[WriteResult] = None) -> dict:
    rows = []
    for row in plan.new_rows:
        rows.append(
            {
                "origen": row.origin,
                "codigo": row.source_code,
                "fila_origen": row.source_row,
                "fecha": row.date.isoformat() if row.date else None,
                "hora": row.sort_time.strftime("%H:%M") if row.sort_time else None,
                "job_card": row.cells.get("C"),
                "tipo": row.cells.get("D"),
                "ubicacion": row.cells.get("E"),
                "departamento": row.cells.get("M"),
                "service_type": row.cells.get("O"),
                "descripcion": row.cells.get("Q"),
                "equipo_serie": row.cells.get("R") if row.origin == "FT" else None,
                "serie": row.cells.get("Q") if row.origin == "FT" else None,
                "numero_reporte": row.cells.get("Y"),
                "advertencias": row.warnings,
            }
        )
    data = {
        "generado": datetime.datetime.now().isoformat(timespec="seconds"),
        "destino": str(plan.destination_path),
        "hoja": plan.destination_sheet,
        "tabla": plan.table_name,
        "fila_inicial": plan.start_row,
        "ultima_fila_existente": plan.last_data_row,
        "conteos": plan.counts,
        "advertencias_generales": plan.warnings,
        "filas_nuevas": rows,
    }
    if write_result is not None:
        data["escritura"] = {
            "motor": write_result.engine,
            "filas_escritas": write_result.rows_written,
            "primera_fila": write_result.first_row,
            "ultima_fila": write_result.last_row,
            "respaldo": write_result.backup_path,
            "nueva_ref_tabla": write_result.new_table_ref,
            "advertencias": write_result.warnings,
        }
    return data


def summary_lines(plan: Plan, write_result: Optional[WriteResult], dry_run: bool) -> list:
    """Resumen legible de la carga (consola o interfaz grafica)."""
    counts = plan.counts
    lines = []
    lines.append("=" * 72)
    lines.append("CARGA AUTOMATICA DE FORMULARIOS - HOJA 2024-2025 (N-F-029)")
    lines.append("=" * 72)
    lines.append(
        f"Service Report : {counts['service_report_total']} registros "
        f"({counts['service_report_ya_cargados']} ya cargados, {counts['service_report_nuevos']} nuevos)"
    )
    lines.append(
        f"Fuel Tag Log   : {counts['fuel_tag_total']} registros "
        f"({counts['fuel_tag_ya_cargados']} ya cargados, {counts['fuel_tag_nuevos']} nuevos)"
    )
    lines.append(
        f"Calibration Report: {counts.get('calibration_total', 0)} registros "
        f"({counts.get('calibration_ya_cargados', 0)} ya cargados, "
        f"{counts.get('calibration_nuevos', 0)} nuevos)"
    )
    if counts.get("calibration_duplicados_origen", 0):
        lines.append(
            f"Calibration duplicados en origen: {counts['calibration_duplicados_origen']} omitidos"
        )
    lines.append(f"Filas nuevas   : {counts['filas_nuevas_total']}")
    if plan.new_rows:
        first = plan.new_rows[0].cells.get("C")
        last = plan.new_rows[-1].cells.get("C")
        lines.append(f"JOB CARD NUMBER: {first} a {last} (ordenadas por fecha y hora)")
        lines.append(
            f"Se escriben en las filas {plan.start_row} a "
            f"{plan.start_row + len(plan.new_rows) - 1} de la hoja '{plan.destination_sheet}'"
        )
    if dry_run:
        lines.append("MODO SIMULACION (--dry-run): no se modifico ningun archivo.")
    elif write_result is not None:
        lines.append(f"Motor de escritura: {write_result.engine}")
        if write_result.backup_path:
            lines.append(f"Respaldo: {write_result.backup_path}")
        lines.append(f"Filas escritas: {write_result.rows_written}")
    if plan.warnings:
        lines.append("-" * 72)
        lines.append("Advertencias:")
        for warning in plan.warnings:
            lines.append(f"  - {warning}")
    if write_result is not None and write_result.warnings:
        for warning in write_result.warnings:
            lines.append(f"  - {warning}")
    if plan.new_rows:
        lines.append("-" * 72)
        lines.append(f"{'Origen':<6} {'Codigo':<9} {'Fecha':<11} {'Hora':<6} {'C':<6} Descripcion")
        for row in plan.new_rows:
            date_txt = row.date.strftime("%d/%m/%Y") if row.date else "?"
            time_txt = row.sort_time.strftime("%H:%M") if row.sort_time else "     "
            desc = str(row.cells.get("Q") or row.cells.get("R") or "")
            lines.append(
                f"{row.origin:<6} {row.source_code:<9} {date_txt:<11} {time_txt:<6} "
                f"{str(row.cells.get('C')):<6} {desc[:46]}"
            )
    lines.append("=" * 72)
    return lines


def print_summary(plan: Plan, write_result: Optional[WriteResult], dry_run: bool) -> None:
    print("\n".join(summary_lines(plan, write_result, dry_run)))


def save_json_report(plan: Plan, write_result: Optional[WriteResult], path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(plan_to_dict(plan, write_result), handle, ensure_ascii=False, indent=2)
    return path
