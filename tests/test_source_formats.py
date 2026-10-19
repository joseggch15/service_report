"""Lectura de exportaciones CSV y Excel por cabeceras, sin posiciones fijas."""

import csv
import datetime
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from service_report.sources import (  # noqa: E402
    DestinationRow,
    read_calibration_report,
    read_destination,
    read_fuel_tag_log,
    read_service_report,
)


def write_csv(path, headers, rows, *, delimiter=",", encoding="utf-8-sig", title=False):
    with path.open("w", encoding=encoding, newline="") as stream:
        writer = csv.writer(stream, delimiter=delimiter)
        if title:
            writer.writerow(["Report: Calibration, export"])
            writer.writerow(["Generated: 2026-10-19"])
            writer.writerow([])
        writer.writerow(headers)
        writer.writerows(rows)
    return path


def write_xlsx(path, headers, rows, *, title=True, parts=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Form Submissions"
    if title:
        ws.append(["Report: export"])
        ws.append(["Generated: 2026-10-19"])
        ws.append([])
    ws.append(headers)
    for row in rows:
        ws.append(row)
    if parts is not None:
        sheet = wb.create_sheet("Detailed part description")
        sheet.append(["Report: export"])
        sheet.append(["Generated: 2026-10-19"])
        sheet.append([])
        sheet.append(["Part Number", "Submission Code", "Quantity"])
        for row in parts:
            sheet.append(row)
    wb.save(path)
    wb.close()
    return path


SR_HEADERS = [
    "Submission Code", "Date", "Service Start", "Service Conclusion", "Occurrance",
    "Ocurrence Description", "Detailed Service Description", "Customer", "Department",
    "Location", "Technician", "Supervisor", "Condition", "Detailed Part Description - Quantity",
]
SR_ROW = [
    "SRN-1", "18/10/2026", "08:15", "09:20", "GENERAL CHECK", "revision",
    "Primera linea, con coma\nSegunda linea; calibracion", "Newmont", "SCM", "LFO AREA",
    "Jose Perez", "Miguel", "DONE", "2",
]


def test_service_csv_preserves_quoted_multiline_and_does_not_invent_parts(tmp_path):
    path = write_csv(tmp_path / "service.csv", SR_HEADERS, [SR_ROW])
    record, = read_service_report(path)
    assert record.excel_row == 2
    assert record.date == datetime.date(2026, 10, 18)
    assert record.start == datetime.time(8, 15)
    assert record.finish == datetime.time(9, 20)
    assert record.detailed_description == SR_ROW[6]
    assert record.occurrence_description == "revision"
    assert record.parts == []


def test_csv_multiline_tracks_physical_start_line(tmp_path):
    other = list(SR_ROW)
    other[0] = "SRN-2"
    path = write_csv(tmp_path / "service.csv", SR_HEADERS, [SR_ROW, other], title=True)
    records = read_service_report(path)
    assert [record.excel_row for record in records] == [5, 7]


def test_service_xlsx_uses_reordered_headers_and_part_sheet(tmp_path):
    path = write_xlsx(tmp_path / "service.xlsx", SR_HEADERS[::-1], [SR_ROW[::-1]],
                      parts=[("001-A", "SRN-1", 2), ("other", "SRN-2", 1)])
    record, = read_service_report(path)
    assert record.excel_row == 5
    assert record.submission_code == "SRN-1"
    assert record.detailed_description == SR_ROW[6]
    assert record.technician == "Jose Perez"
    assert record.parts == [(2, "001-A")]


def test_fuel_csv_uses_headers_after_title_and_retains_serial_zeros(tmp_path):
    headers = ["Tag Serial Number", "Equipment Id", "Submission Code", "Installation Date And Time",
               "Type Of Installtion", "#Tags", "Installed By", "Equipment Model", "Company", "Supervisor"]
    row = ["0062B88A5", "KE649", "FTIF-1", "18/10/2026 08:05:00", "New", "1",
           "Miguel", "Light vehicle", "HAUKES", "Jay"]
    path = write_csv(tmp_path / "fuel.csv", headers, [row], delimiter=";", title=True)
    record, = read_fuel_tag_log(path)
    assert record.excel_row == 5
    assert record.install_date == datetime.date(2026, 10, 18)
    assert record.install_time == datetime.time(8, 5)
    assert record.tag_serial == "0062B88A5"
    assert record.equipment_id == "KE649"
    assert record.installation_type == "New"
    assert record.installed_by == "Miguel"


def test_fuel_xlsx_native_datetime_with_header_in_first_row(tmp_path):
    path = write_xlsx(tmp_path / "fuel.xlsx",
                      ["Equipment Id", "Installation Date And Time", "Tag Serial Number", "Submission Code"],
                      [["KE10", datetime.datetime(2026, 10, 18, 14, 15), "000123", "FTIF-2"]], title=False)
    record, = read_fuel_tag_log(path)
    assert record.excel_row == 2
    assert record.install_date == datetime.date(2026, 10, 18)
    assert record.install_time == datetime.time(14, 15)
    assert record.tag_serial == "000123"


CR_HEADERS = [
    "Submission Code", "Report", "Submitted At", "Flow Computer", "Meter Id (Tfl0848)",
    "Meter Id (Tfl0846)", "Meter Id (Tfl0847)", "Meter Id (Lfo L2)", "Meter Id (Lfo L3)",
    "Date & Time Of Calibration", "Technician Or Lead", "Technicians", "Calibration Table - Fms Reading",
    "Calibration Table - Prover Reading", "Calibration Table - K-Factor", "Calibration Description",
    "Location", "Supervisor", "Lead Signature", "Condition",
]
CR_ROW = [
    "CR-1", "01/01/2020", "01/01/2021 01:02", "TFL0846", "", "000046", "", "", "",
    "18/10/2026 14:35:00", "Jose Perez", "Miguel, Andres", "1000", "999", "1.001",
    "Medicion, prueba\nSegunda linea; presion", "LFO AREA", "Jay", "signature.png", "DONE",
]


@pytest.mark.parametrize("delimiter,encoding,title", [
    (",", "utf-8-sig", False), (";", "cp1252", True), ("\t", "utf-8", True),
])
def test_calibration_csv_encodings_delimiters_and_header_mapping(tmp_path, delimiter, encoding, title):
    row = list(CR_ROW)
    row[10] = "Jose Perez\N{LATIN SMALL LETTER E WITH ACUTE}"
    path = write_csv(tmp_path / "calibration.csv", CR_HEADERS[::-1], [row[::-1]],
                     delimiter=delimiter, encoding=encoding, title=title)
    record, = read_calibration_report(path)
    assert record.submission_code == "CR-1"
    assert record.date == datetime.date(2026, 10, 18)
    assert record.date_raw == "18/10/2026 14:35:00"
    assert record.start == datetime.time(14, 35)
    assert record.flow_computer == "TFL0846"
    assert record.meter_id == "000046"
    assert record.lead == row[10]
    assert record.technicians == "Miguel, Andres"
    assert record.description == CR_ROW[15]
    assert record.location == "LFO AREA"
    assert record.supervisor == "Jay"
    assert record.fms_reading == "1000"
    assert record.prover_reading == "999"
    assert record.k_factor == "1.001"
    assert record.condition == "DONE"


def test_calibration_xlsx_reordered_headers_and_native_datetime(tmp_path):
    row = list(CR_ROW)
    row[9] = datetime.datetime(2026, 10, 18, 14, 35)
    row[12:15] = [1000, 999, 1.001]
    path = write_xlsx(tmp_path / "calibration.xlsx", CR_HEADERS[::-1], [row[::-1]])
    record, = read_calibration_report(path)
    assert record.excel_row == 5
    assert record.date == datetime.date(2026, 10, 18)
    assert record.start == datetime.time(14, 35)
    assert record.meter_id == "000046"
    assert record.fms_reading == 1000
    assert record.prover_reading == 999
    assert record.k_factor == 1.001


@pytest.mark.parametrize("date_raw", ["", "not a date"])
def test_calibration_never_uses_report_or_submission_as_date(tmp_path, date_raw):
    row = list(CR_ROW)
    row[9] = date_raw
    path = write_csv(tmp_path / "calibration.csv", CR_HEADERS, [row])
    record, = read_calibration_report(path)
    assert record.date is None
    assert record.start is None


def test_calibration_meter_header_prefix_and_blank_prior_columns(tmp_path):
    headers = list(CR_HEADERS)
    headers[5] += " - selected"
    path = write_csv(tmp_path / "calibration.csv", headers, [CR_ROW])
    record, = read_calibration_report(path)
    assert record.meter_id == "000046"


def test_calibration_rejects_conflicting_meter_ids(tmp_path):
    row = list(CR_ROW)
    row[4] = "DIFFERENT"
    path = write_csv(tmp_path / "calibration.csv", CR_HEADERS, [row])
    with pytest.raises(ValueError, match="varios Meter Id distintos"):
        read_calibration_report(path)


@pytest.mark.parametrize("reader,missing", [
    (read_service_report, "Service Start"),
    (read_fuel_tag_log, "Installation Date And Time"),
    (read_calibration_report, "Date & Time Of Calibration"),
])
def test_wrong_form_has_clear_missing_header_error(tmp_path, reader, missing):
    path = write_csv(tmp_path / "wrong.csv", ["Submission Code", "Other Form"], [["X-1", "x"]])
    with pytest.raises(ValueError, match=missing):
        reader(path)


def test_calibration_checks_meter_header_even_when_export_has_no_rows(tmp_path):
    path = write_csv(tmp_path / "empty.csv", [header for header in CR_HEADERS if not header.startswith("Meter Id")], [])
    with pytest.raises(ValueError, match="Meter Id"):
        read_calibration_report(path)


def test_missing_submission_header_has_clear_error(tmp_path):
    path = write_xlsx(tmp_path / "wrong.xlsx", ["A", "B"], [[1, 2]])
    with pytest.raises(ValueError, match="Submission Code"):
        read_service_report(path)


def test_destination_exposes_calibration_matching_fields_with_compatible_defaults(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "2024-2025"
    ws.append(["Month", "Date", "Job Card"])
    ws["B2"] = datetime.datetime(2026, 10, 18)
    ws["C2"] = 123
    ws["O2"] = "FMS CONFIGURATION, CALIBRATION, GENERAL CHECK"
    ws["P2"] = "CALIBRATION"
    ws["Y2"] = "CR-1"
    path = tmp_path / "destination.xlsx"
    wb.save(path)
    wb.close()
    record, = read_destination(path).rows
    assert record.service_type == "FMS CONFIGURATION, CALIBRATION, GENERAL CHECK"
    assert record.task_group == "CALIBRATION"
    assert record.report_number == "CR-1"
    old_style = DestinationRow(2, None, None, None, None, None, None, None, None, None)
    assert old_style.task_group is None
    assert old_style.service_type is None
    assert old_style.report_number is None
