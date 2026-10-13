"""Interfaz de linea de comandos del cargador de formularios."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .planner import build_plan
from .report import print_summary, save_json_report
from .writers import write_plan

DESKTOP = Path.home() / "Desktop"
DEFAULT_SERVICE_REPORT = DESKTOP / "service_report_newmont_submissions.xlsx"
DEFAULT_FUEL_TAG_LOG = DESKTOP / "newmont_ops_-_fuel_tag_log_form_submissions.xlsx"
DEFAULT_DESTINATION = DESKTOP / "N-F-029 Maintenance, Tag and KPI Log.xlsx"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="service_report",
        description=(
            "Lee las exportaciones Service Report y Fuel Tag Log y agrega solo las "
            "filas nuevas a la tabla de la hoja 2024-2025 del libro N-F-029."
        ),
    )
    parser.add_argument("--service-report", default=str(DEFAULT_SERVICE_REPORT),
                        help="Ruta de service_report_newmont_submissions.xlsx")
    parser.add_argument("--fuel-tag-log", default=str(DEFAULT_FUEL_TAG_LOG),
                        help="Ruta de newmont_ops_-_fuel_tag_log_form_submissions.xlsx")
    parser.add_argument("--destination", default=str(DEFAULT_DESTINATION),
                        help="Ruta de N-F-029 Maintenance, Tag and KPI Log.xlsx")
    parser.add_argument("--rules", default=None, help="Archivo de reglas JSON (por defecto config/rules.json)")
    parser.add_argument("--sheet", default=None, help="Hoja destino (por defecto 2024-2025)")
    parser.add_argument("--table", default=None, help="Tabla destino (por defecto Table35)")
    parser.add_argument("--engine", choices=["auto", "com", "openpyxl"], default="auto",
                        help="Motor de escritura: com (Excel, recomendado), openpyxl, auto")
    parser.add_argument("--dry-run", action="store_true",
                        help="Simula la carga: muestra las filas nuevas sin modificar el destino")
    parser.add_argument("--no-backup", action="store_true", help="No crear copia de respaldo del destino")
    parser.add_argument("--backup-dir", default=None, help="Carpeta para la copia de respaldo")
    parser.add_argument("--report", default=None, help="Guardar reporte JSON en esta ruta")
    parser.add_argument("--gui", action="store_true", help="Abrir la interfaz grafica (ventana)")
    return parser


def main(argv=None) -> int:
    argv = list(sys.argv[1:]) if argv is None else list(argv)

    # Sin argumentos (o solo --gui) se abre la ventana: nunca lanza una carga por
    # accidente; las cargas desde la ventana requieren confirmacion explicita.
    if not argv or argv == ["--gui"]:
        from .gui import run_gui

        return run_gui()

    parser = build_parser()
    args = parser.parse_args(argv)

    if args.gui:
        from .gui import run_gui

        return run_gui()

    for label, path in [
        ("Service Report", args.service_report),
        ("Fuel Tag Log", args.fuel_tag_log),
        ("Destino", args.destination),
    ]:
        if not Path(path).exists():
            print(f"ERROR: no existe el archivo de {label}: {path}", file=sys.stderr)
            return 1

    try:
        plan = build_plan(
            service_report_path=args.service_report,
            fuel_tag_log_path=args.fuel_tag_log,
            destination_path=args.destination,
            rules_path=args.rules,
            sheet_title=args.sheet,
            table_name=args.table,
        )
    except Exception as exc:
        print(f"ERROR al analizar los archivos: {exc}", file=sys.stderr)
        return 1

    write_result = None
    if not args.dry_run and plan.new_rows:
        try:
            write_result = write_plan(
                plan,
                engine=args.engine,
                backup=not args.no_backup,
                backup_dir=args.backup_dir,
            )
        except Exception as exc:
            print(f"ERROR al escribir en el destino: {exc}", file=sys.stderr)
            print("Sugerencia: cierre el archivo en Excel y vuelva a intentar, "
                  "o use --engine openpyxl (pierde graficos/tablas dinamicas).", file=sys.stderr)
            return 1

    print_summary(plan, write_result, dry_run=args.dry_run)

    if args.report:
        report_path = save_json_report(plan, write_result, args.report)
        print(f"Reporte JSON guardado en: {report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
