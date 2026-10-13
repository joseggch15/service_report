"""Pruebas unitarias de parseo, normalizacion y transformacion."""

import datetime
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from service_report.normalize import load_rules  # noqa: E402
from service_report.parsing import (  # noqa: E402
    clean_text,
    clean_text_multiline,
    minutes_of,
    parse_date_text,
    parse_time_text,
)
from service_report.sources import FuelTagRecord, ServiceReportRecord  # noqa: E402
from service_report.transform import transform_fuel_tag_log, transform_service_report  # noqa: E402

RULES = load_rules(ROOT / "config" / "rules.json")


class TestParsing:
    def test_parse_date_text_variants(self):
        assert parse_date_text("05/05/2026") == datetime.date(2026, 5, 5)
        assert parse_date_text("14/08/2026 09:58:00") == datetime.date(2026, 8, 14)
        assert parse_date_text(datetime.datetime(2026, 10, 3)) == datetime.date(2026, 10, 3)
        assert parse_date_text("no es fecha") is None
        assert parse_date_text(None) is None

    def test_parse_time_text_variants(self):
        assert parse_time_text("07:30") == datetime.time(7, 30)
        assert parse_time_text("1:30") == datetime.time(1, 30)
        assert parse_time_text(datetime.time(15, 45)) == datetime.time(15, 45)
        assert parse_time_text(datetime.datetime(2026, 1, 1, 8, 5)) == datetime.time(8, 5)
        assert parse_time_text("25:00") is None
        assert parse_time_text(None) is None

    def test_minutes_of(self):
        assert minutes_of("07:30") == 450
        assert minutes_of(datetime.time(0, 0)) == 0
        assert minutes_of(None) is None

    def test_clean_text(self):
        assert clean_text("  hola \xa0 ") == "hola"
        assert clean_text("   ") is None
        assert clean_text(None) is None

    def test_clean_text_multiline(self):
        assert clean_text_multiline("linea1\nlinea2  ") == "linea1\nlinea2"
        assert clean_text_multiline(None) is None


class TestRules:
    def test_type_for_occurrence(self):
        assert RULES.type_for_occurrence("TAG INSTALLATION/UPDATE/REMOVAL/REPLACEMENT") == "FMS"
        assert RULES.type_for_occurrence("PRODUCT DELIVERY") == "FMS"
        assert RULES.type_for_occurrence("GENERAL CHECK") == "MAINTENANCE"
        assert RULES.type_for_occurrence("TROUBLECALL/TROUBLESHOOT") == "MAINTENANCE"
        assert RULES.type_for_occurrence(None) == "MAINTENANCE"

    def test_location_equivalences(self):
        assert RULES.map_location("MINE MAINTENANCE") == "WORKSHOP AREA"
        assert RULES.map_location("BIGTOP") == "MINE SERVICES"
        assert RULES.map_location("LFO AREA") == "LFO AREA"
        assert RULES.map_location(None) is None

    def test_department_equivalences(self):
        assert RULES.map_department("SCM") == "NPI - WAREHOUSE"
        assert RULES.map_department("SUSTAINING CAPEX") == "TSF-PROJECTS"
        assert RULES.map_department("MINE MAINTENANCE") == "NPI - MINE MAINTENANCE"
        assert RULES.map_department("GEOLOGY") == "GEOLOGY"

    def test_service_type_unification(self):
        unified = "FMS CONFIGURATION, CALIBRATION, GENERAL CHECK"
        assert RULES.map_service_type("FMS CONFIGURATION") == unified
        assert RULES.map_service_type("CALIBRATION") == unified
        assert RULES.map_service_type("PRODUCT DELIVERY") == "PRODUCT DELIVERY"

    def test_technician_aliases(self):
        assert RULES.map_technician("MIGUEL VENEGAS") == "Miguel Venegas"
        assert RULES.map_technician("RADI ROUCHON") == "Rouchon Radi"
        assert RULES.map_technician("radi rouvhon") == "Rouchon Radi"
        assert RULES.map_technician("Andres Felipe Murcia Rivera") == "Andres Murcia"
        assert RULES.map_technician("troeno jay") == "TROENO JAY"
        assert RULES.map_technician("Desconocido") == "Desconocido"


def make_sr(**overrides):
    base = dict(
        excel_row=15,
        submission_code="SRN-11",
        date=datetime.date(2026, 5, 9),
        date_raw="09/05/2026",
        start=datetime.time(8, 0),
        finish=datetime.time(10, 17),
        customer="Newmont",
        department="SCM",
        location="LFO AREA",
        occurrence="FIXED_SITE_MAINTENANCE (Strainer check, Pall filter's maintenance, Cleaning bundwall)",
        occurrence_description="coupling check lane 1 ,all 4 pumps",
        detailed_description="open the covers\nvisually check",
        technician="Jay Troenopawiro",
        supervisor="Jay Troenopawiro",
        condition="DONE",
        parts=[],
    )
    base.update(overrides)
    return ServiceReportRecord(**base)


class TestTransformSR:
    def test_basic_mapping(self):
        row = transform_service_report(make_sr(), RULES)
        assert row.origin == "SR"
        assert row.cells["B"] == datetime.date(2026, 5, 9)
        assert row.cells["D"] == "MAINTENANCE"
        assert row.cells["E"] == "LFO AREA"
        assert row.cells["H"] == "Jay Troenopawiro"
        assert row.cells["I"] == "Jay Troenopawiro"
        assert row.cells["M"] == "NPI - WAREHOUSE"
        assert row.cells["P"] == row.cells["O"]
        assert row.cells["U"] == datetime.time(8, 0)
        assert row.cells["V"] == datetime.time(10, 17)
        assert row.cells["S"] is None and row.cells["T"] is None

    def test_technicians_split_and_alias(self):
        row = transform_service_report(
            make_sr(technician="MIGUEL VENEGAS, radi rouchon, jay troenopawiro"), RULES
        )
        assert row.cells["I"] == "Miguel Venegas"
        assert row.cells["J"] == "Rouchon Radi"
        assert row.cells["K"] == "Jay Troenopawiro"
        assert row.cells["L"] is None

    def test_fms_type(self):
        row = transform_service_report(make_sr(occurrence="TAG INSTALLATION/UPDATE/REMOVAL/REPLACEMENT"), RULES)
        assert row.cells["D"] == "FMS"

    def test_parts_single_and_multiple(self):
        row = transform_service_report(make_sr(parts=[("1", "10016022")]), RULES)
        assert row.cells["S"] == 1
        assert row.cells["T"] == "10016022"

        row = transform_service_report(
            make_sr(parts=[("1", "0769780-012"), ("1", "0325790-002")]), RULES
        )
        assert row.cells["S"] == "1, 1"
        assert row.cells["T"] == "0769780-012, 0325790-002"

    def test_location_equivalence(self):
        row = transform_service_report(make_sr(location="MINE MAINTENANCE"), RULES)
        assert row.cells["E"] == "WORKSHOP AREA"


def make_ft(**overrides):
    base = dict(
        excel_row=5,
        submission_code="FTIF-106",
        install_date=datetime.date(2026, 9, 1),
        install_time=datetime.time(8, 5),
        equipment_id="KE649",
        equipment_model="Light vehicle",
        tag_serial="062B88A5",
        installation_type="New",
        n_tags="1",
        supervisor="Miguel Venegas",
        company="HAUKES",
        installed_by="MIGUEL VENEGAS",
    )
    base.update(overrides)
    return FuelTagRecord(**base)


class TestTransformFT:
    def test_basic_mapping(self):
        row = transform_fuel_tag_log(make_ft(), RULES)
        assert row.cells["B"] == datetime.date(2026, 9, 1)
        assert row.cells["D"] == "FMS"
        assert row.cells["E"] is None
        assert row.cells["H"] == "Miguel Venegas"
        assert row.cells["I"] == "Miguel Venegas"
        assert row.cells["M"] is None
        assert row.cells["O"] == "TAG INSTALLATION/UPDATE/REMOVAL/REPLACEMENT"
        assert row.cells["P"] == row.cells["O"]
        assert row.cells["Q"] == "062B88A5"
        assert row.cells["R"] == "KE649"
        assert row.cells["S"] == 1
        assert row.cells["U"] == datetime.time(8, 5)
        assert row.cells["V"] is None


class TestSummary:
    def _plan(self, new_rows):
        from types import SimpleNamespace

        return SimpleNamespace(
            counts={
                "service_report_total": 251,
                "service_report_ya_cargados": 251 - len(new_rows),
                "service_report_nuevos": len(new_rows),
                "fuel_tag_total": 136,
                "fuel_tag_ya_cargados": 136,
                "fuel_tag_nuevos": 0,
                "filas_nuevas_total": len(new_rows),
            },
            new_rows=new_rows,
            start_row=1634,
            destination_sheet="2024-2025",
            warnings=[],
            first_job_card=1770,
        )

    def test_summary_dry_run(self):
        from service_report.report import summary_lines
        from service_report.transform import NewRow

        row = NewRow(
            origin="SR",
            source_code="SRN-1",
            source_row=5,
            date=datetime.date(2026, 5, 5),
            sort_time=datetime.time(8, 0),
            cells={"C": 1770, "Q": "prueba"},
        )
        text = "\n".join(summary_lines(self._plan([row]), None, dry_run=True))
        assert "Filas nuevas   : 1" in text
        assert "MODO SIMULACION" in text
        assert "SRN-1" in text
        assert "1770" in text

    def test_summary_no_rows(self):
        from service_report.report import summary_lines

        text = "\n".join(summary_lines(self._plan([]), None, dry_run=False))
        assert "Filas nuevas   : 0" in text
        assert "no se modifico" not in text
