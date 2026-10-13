"""Prueba de integracion: ejecuta el pipeline completo sobre copias de los libros.

Se salta automaticamente si los archivos reales no estan en el Escritorio.
Nunca modifica los archivos originales: trabaja sobre copias en un directorio temporal.
"""

import datetime
import shutil
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from service_report.planner import build_plan  # noqa: E402
from service_report.writers import write_plan  # noqa: E402

DESKTOP = Path.home() / "Desktop"
SR_PATH = DESKTOP / "service_report_newmont_submissions.xlsx"
FT_PATH = DESKTOP / "newmont_ops_-_fuel_tag_log_form_submissions.xlsx"
DEST_PATH = DESKTOP / "N-F-029 Maintenance, Tag and KPI Log.xlsx"

pytestmark = pytest.mark.skipif(
    not (SR_PATH.exists() and FT_PATH.exists() and DEST_PATH.exists()),
    reason="Los archivos reales no estan disponibles en el Escritorio",
)


@pytest.fixture()
def workdir(tmp_path):
    sr = tmp_path / SR_PATH.name
    ft = tmp_path / FT_PATH.name
    dest = tmp_path / DEST_PATH.name
    shutil.copy2(SR_PATH, sr)
    shutil.copy2(FT_PATH, ft)
    shutil.copy2(DEST_PATH, dest)
    _restore_before_state(dest)
    return tmp_path, sr, ft, dest


def _restore_before_state(dest):
    """Recrea el estado 'antes de la carga': 1633 filas y tabla A1:AC1613.

    La prueba debe ser repetible aunque el libro real ya haya sido actualizado.
    """
    wb = openpyxl.load_workbook(dest, data_only=False)
    try:
        ws = wb["2024-2025"]
        if ws.max_row > 1633:
            ws.delete_rows(1634, ws.max_row - 1633)
        ws.tables["Table35"].ref = "A1:AC1613"
        wb.save(dest)
    finally:
        wb.close()


def test_full_load_and_idempotency(workdir):
    tmp_path, sr, ft, dest = workdir

    plan = build_plan(sr, ft, dest, rules_path=ROOT / "config" / "rules.json")
    counts = plan.counts
    assert counts["service_report_total"] == 251
    assert counts["fuel_tag_total"] == 136
    assert counts["service_report_nuevos"] == 28
    assert counts["fuel_tag_nuevos"] == 7
    assert counts["filas_nuevas_total"] == 35
    assert plan.first_job_card == 1770
    assert plan.start_row == 1634
    assert plan.last_data_row == 1633

    codes = [row.source_code for row in plan.new_rows]
    assert codes[0] == "SRN-23"  # 09/05 01:25, la mas antigua
    assert codes[-1] == "SRN-253"  # 13/10 10:28
    assert codes[-2] == "SRN-252"
    assert codes.count("SRN-11") == 1
    assert "SRN-92" in codes

    # Numeracion correlativa 1770..1804
    card_numbers = [row.cells["C"] for row in plan.new_rows]
    assert card_numbers == list(range(1770, 1805))
    # Orden cronologico
    dates = [(row.date, row.sort_time) for row in plan.new_rows]
    assert dates == sorted(dates)

    # Spot check SRN-6 (20:15-00:15)
    srn6 = next(r for r in plan.new_rows if r.source_code == "SRN-6")
    assert srn6.cells["B"] == datetime.date(2026, 5, 9)
    assert srn6.cells["M"] == "NPI - MINE MAINTENANCE"
    assert srn6.cells["U"] == datetime.time(20, 15)
    assert srn6.cells["V"] == datetime.time(0, 15)
    assert srn6.cells["I"] == "Miguel Venegas"
    assert srn6.cells["J"] == "Jay Troenopawiro"

    # Spot check FTIF-106
    ft106 = next(r for r in plan.new_rows if r.source_code == "FTIF-106")
    assert ft106.cells["Q"] == "062B88A5"
    assert ft106.cells["R"] == "KE649"
    assert ft106.cells["U"] == datetime.time(8, 5)
    assert ft106.cells["V"] is None
    assert ft106.cells["S"] == 1

    # Escritura con el motor openpyxl (solo para pruebas; en produccion se usa COM)
    result = write_plan(plan, engine="openpyxl", backup=True)
    assert result.rows_written == 35
    assert result.first_row == 1634
    assert result.last_row == 1668
    assert result.backup_path is not None
    assert Path(result.backup_path).exists()
    assert result.new_table_ref == "A1:AC1668"

    # Verificar el archivo escrito
    wb = openpyxl.load_workbook(dest, data_only=False)
    ws = wb["2024-2025"]
    assert ws["C1634"].value == 1770
    assert ws["C1668"].value == 1804
    assert ws["A1634"].value == '=TEXT(B1634,"[$-en-US]mmm-yy;@")'
    assert ws["W1634"].value == "=V1634-U1634"
    assert ws["B1634"].number_format == "dd/mm/yy"
    assert ws["C1634"].number_format == "0"
    assert ws["U1634"].number_format == "h:mm"
    # Primera fila nueva = SRN-23
    assert ws["Q1634"].value == "smu tag installation on EQ 774"
    assert ws["E1634"].value == "WORKSHOP AREA"
    assert ws["M1634"].value == "NPI - WAREHOUSE"
    # Tabla ampliada
    assert ws.tables["Table35"].ref == "A1:AC1668"
    wb.close()

    # Idempotencia: una segunda pasada no agrega nada
    plan2 = build_plan(sr, ft, dest, rules_path=ROOT / "config" / "rules.json")
    assert plan2.counts["filas_nuevas_total"] == 0
    assert plan2.counts["service_report_nuevos"] == 0
    assert plan2.counts["fuel_tag_nuevos"] == 0


def test_dry_run_does_not_modify(workdir):
    tmp_path, sr, ft, dest = workdir
    before = dest.read_bytes()
    plan = build_plan(sr, ft, dest, rules_path=ROOT / "config" / "rules.json")
    assert plan.counts["filas_nuevas_total"] == 35
    assert dest.read_bytes() == before
