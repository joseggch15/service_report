"""Mapeo, reconocimiento historico y carga repetible de calibraciones."""

import csv
import datetime as dt
from dataclasses import replace
from pathlib import Path

import openpyxl
import pytest
from openpyxl.worksheet.table import Table

from service_report.dedupe import match_calibration_report
from service_report.normalize import load_rules
from service_report.planner import build_plan
from service_report.sources import CalibrationRecord, DestinationRow, DestinationSheet
from service_report.transform import transform_calibration_report
from service_report.writers import write_plan

ROOT = Path(__file__).resolve().parent.parent
RULES = load_rules(ROOT / "config/rules.json")


def calibration(**overrides):
    fields = dict(
        excel_row=5, submission_code="CR-20", date=dt.date(2026, 8, 6),
        date_raw="06/08/2026 09:00:00", start=dt.time(9),
        flow_computer="ST - 2 TFL0846 EXB", meter_id="MER.12.1.5 - Diesel",
        lead="Jader Torres", technicians="Tony Rios, RADI ROUCHON",
        description="Calibration description\nResult pending", location="Workshop",
        supervisor="Another supervisor", fms_reading="217.4", prover_reading="217.3",
        k_factor="na", condition="DONE",
    )
    fields.update(overrides)
    return CalibrationRecord(**fields)


def destination_row(**overrides):
    fields = dict(
        excel_row=10, raw_b="06/08/2026", date=dt.date(2026, 8, 6),
        start_minutes=540, finish_minutes=None, start_time=dt.time(9), finish_time=None,
        q_value="ST846 Diesel Meter Calibration (MER.12.1.5)", r_value="Manual summary",
        job_card=20, task_group="CALIBRATION", service_type="FMS CONFIGURATION, CALIBRATION, GENERAL CHECK",
        report_number=None,
    )
    fields.update(overrides)
    return DestinationRow(**fields)


def destination(*rows):
    return DestinationSheet("2024-2025", "Table35", "A1:AC10", 10, 20, list(rows))


def test_mapping_preserves_description_readings_and_no_invented_duration():
    row = transform_calibration_report(calibration(), RULES)
    assert row.origin == "CR"
    assert row.cells["B"] == dt.date(2026, 8, 6)
    assert row.cells["D"] == "MAINTENANCE"
    assert row.cells["E"] == "WORKSHOP AREA"
    assert row.cells["M"] == "NPI - MINE MAINTENANCE"
    assert row.cells["H"] == "Jader Torres"
    assert row.cells["I"] == "Tony Rios" and row.cells["J"] == "Rouchon Radi"
    assert row.cells["O"] == "FMS CONFIGURATION, CALIBRATION, GENERAL CHECK"
    assert row.cells["P"] == "CALIBRATION"
    assert "MER.12.1.5" in row.cells["Q"]
    assert row.cells["R"] == "Calibration description\nResult pending\n\nFMS reading: 217.4\nProver reading: 217.3\nK-factor: na"
    assert row.cells["U"] == dt.time(9)
    assert row.cells["V"] is None and row.cells["W"] is None
    assert "X" not in row.cells  # DONE no prueba que el medidor este calibrado.
    assert row.cells["Y"] == "CR-20"


def test_lfo_mapping_and_unknown_location():
    row = transform_calibration_report(calibration(location="LFO"), RULES)
    assert row.cells["E"] == "LFO AREA" and row.cells["M"] == "NPI - WAREHOUSE"
    row = transform_calibration_report(calibration(location="Other"), RULES)
    assert row.cells["E"] == "Other" and row.cells["M"] is None
    assert row.warnings


@pytest.mark.parametrize("values", [{"date": None}, {"start": None}, {"meter_id": None}])
def test_invalid_calibration_blocks_write(values):
    with pytest.raises(ValueError, match="CR-20"):
        transform_calibration_report(calibration(**values), RULES)


def test_history_by_meter_date_time_without_description_equality():
    record = calibration()
    match = match_calibration_report([record], destination(destination_row()))
    assert match.loaded == [record] and not match.new
    # Otra tarea y otro medidor simultaneo no son esta calibracion.
    rows = [destination_row(task_group="GENERAL CHECK"), destination_row(q_value="MER.12.1.4")]
    assert match_calibration_report([record], destination(*rows)).new == [record]


def test_legacy_lfo_title_and_source_duplicates():
    record = calibration(meter_id="MER.2.1.2 - LFO Lane 2 Medium Flow")
    duplicate = replace(record, submission_code="CR-21")
    target = destination(destination_row(q_value="Lane 2 Medium Flow Calibration"))
    assert len(match_calibration_report([record, duplicate], target).loaded) == 2
    match = match_calibration_report([record, duplicate], destination())
    assert match.new == [record] and match.duplicates == [duplicate]
    other = replace(record, submission_code="CR-22", meter_id="MER.2.1.1 - LFO Lane 2 High Flow")
    assert len(match_calibration_report([record, other], destination()).new) == 2


def test_report_number_and_incomplete_data_do_not_match_empty_keys():
    record = calibration()
    assert match_calibration_report(
        [record], destination(destination_row(report_number="CR-20", q_value="edited"))
    ).loaded == [record]
    invalid = calibration(date=None, start=None, meter_id=None)
    assert match_calibration_report(
        [invalid], destination(destination_row(date=None, start_minutes=None, q_value=None))
    ).new == [invalid]


def test_conflicting_readings_same_meter_and_time_are_not_silently_dropped():
    record = calibration()
    changed = replace(record, submission_code="CR-21", fms_reading="999")
    with pytest.raises(ValueError, match="datos diferentes"):
        match_calibration_report([record, changed], destination())


def _csv(path, headers, rows=()):
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(headers)
        writer.writerows(rows)
    return path


def test_csv_plan_write_and_second_pass(tmp_path):
    sr = _csv(tmp_path / "sr.csv", [
        "Submission Code", "Date", "Service Start", "Service Conclusion", "Occurrance",
        "Location", "Department", "Technician", "Supervisor", "Ocurrence Description",
        "Detailed Service Description",
    ])
    ft = _csv(tmp_path / "ft.csv", [
        "Submission Code", "Installation Date And Time", "Equipment Id", "Tag Serial Number",
        "Installed By", "#Tags", "Type Of Installtion",
    ])
    cr = _csv(tmp_path / "calibration_report_submissions.csv", [
        "Submission Code", "Flow Computer", "Date & Time Of Calibration", "Report",
        "Meter Id (Tfl0846)", "Calibration Description", "Technician Or Lead", "Technicians", "Location",
    ], [["CR-20", "ST - 2 TFL0846 EXB", "06/08/2026 09:00:00", "10/08/2026",
         "MER.12.1.5 - Diesel", "Line 1\nLine 2, with comma", "Jader Torres", "Tony Rios", "Workshop"],
        ["CR-21", "ST - 2 TFL0846 EXB", "06/08/2026 09:00:00", "10/08/2026",
         "MER.12.1.5 - Diesel", "Line 1\nLine 2, with comma", "Jader Torres", "Tony Rios", "Workshop"]])
    dest = tmp_path / "destination.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "2024-2025"
    ws.append([f"Column {c}" for c in range(1, 30)])
    ws.add_table(Table(displayName="Table35", ref="A1:AC1"))
    wb.save(dest)
    wb.close()
    before = dest.read_bytes()
    plan = build_plan(sr, ft, dest, calibration_report_path=cr)
    assert dest.read_bytes() == before  # Simulacion realmente no escribe.
    assert plan.counts["calibration_total"] == 2
    assert plan.counts["calibration_nuevos"] == 1
    assert plan.counts["calibration_duplicados_origen"] == 1
    result = write_plan(plan, engine="openpyxl", backup=True)
    assert result.rows_written == 1 and Path(result.backup_path).read_bytes() == before
    wb = openpyxl.load_workbook(dest)
    ws = wb["2024-2025"]
    assert ws["B2"].value.date() == dt.date(2026, 8, 6)  # Fecha calibracion, no Report.
    assert ws["U2"].value == dt.time(9)
    assert ws["V2"].value is None and ws["W2"].value is None
    assert ws["Y2"].value == "CR-20" and ws["C2"].value == 1
    assert ws["A2"].value == '=TEXT(B2,"[$-en-US]mmm-yy;@")'
    assert ws.tables["Table35"].ref == "A1:AC2"
    wb.close()
    assert build_plan(sr, ft, dest, calibration_report_path=cr).counts["filas_nuevas_total"] == 0
