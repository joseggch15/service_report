"""Interfaz grafica (Tkinter) del cargador de formularios N-F-029.

Ventana con seleccion de archivos, simulacion y carga real, barra de progreso
y detalle de las filas agregadas. No requiere dependencias adicionales.
"""

from __future__ import annotations

import datetime
import queue
import threading
import traceback
from pathlib import Path
from tkinter import BooleanVar, StringVar, Tk, filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from .planner import build_plan
from .report import save_json_report, summary_lines
from .writers import write_plan

try:  # nitidez en pantallas de alta resolucion (Windows)
    import ctypes

    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:  # pragma: no cover - depende de la plataforma
    pass

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DESKTOP = Path.home() / "Desktop"
DEFAULT_SERVICE_REPORT = DESKTOP / "service_report_newmont_submissions.xlsx"
DEFAULT_FUEL_TAG_LOG = DESKTOP / "newmont_ops_-_fuel_tag_log_form_submissions.xlsx"
DEFAULT_CALIBRATION_REPORT = next(
    (
        directory / f"calibration_report_submissions{suffix}"
        for directory in (DESKTOP, Path.home() / "Downloads")
        for suffix in (".csv", ".xlsx")
        if (directory / f"calibration_report_submissions{suffix}").is_file()
    ),
    None,
)
DEFAULT_DESTINATION = DESKTOP / "N-F-029 Maintenance, Tag and KPI Log.xlsx"
RULES_PATH = PROJECT_ROOT / "config" / "rules.json"
REPORTS_DIR = PROJECT_ROOT / "reports"

XLSX_FILTER = [("Libros de Excel", "*.xlsx")]
SOURCE_FILTER = [
    ("Exportaciones CSV o Excel", "*.csv *.xlsx"),
    ("Archivos CSV", "*.csv"),
    ("Libros de Excel", "*.xlsx"),
    ("Todos los archivos", "*.*"),
]


class CargaApp(Tk):
    def __init__(self):
        super().__init__()
        self.title("Carga automatica de formularios - N-F-029 (hoja 2024-2025)")
        self.geometry("900x680")
        self.minsize(780, 560)

        self.sr_var = StringVar(value=str(DEFAULT_SERVICE_REPORT))
        self.ft_var = StringVar(value=str(DEFAULT_FUEL_TAG_LOG))
        self.cr_var = StringVar(value=str(DEFAULT_CALIBRATION_REPORT) if DEFAULT_CALIBRATION_REPORT else "")
        self.dest_var = StringVar(value=str(DEFAULT_DESTINATION))
        self.engine_var = StringVar(value="com")
        self.backup_var = BooleanVar(value=True)

        self._queue: queue.Queue = queue.Queue()
        self._busy = False

        self._build_widgets()
        self.after(120, self._poll_queue)

    # ------------------------------------------------------------------
    # Construccion de la ventana
    # ------------------------------------------------------------------
    def _build_widgets(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except Exception:
            pass

        container = ttk.Frame(self, padding=12)
        container.pack(fill="both", expand=True)

        title = ttk.Label(
            container,
            text="Carga automatica de formularios a la hoja 2024-2025 (N-F-029)",
            font=("Segoe UI", 13, "bold"),
        )
        title.pack(anchor="w")
        ttk.Label(
            container,
            text=(
                "Lee Service Report, Fuel Tag Log y Calibration Report (opcional), reconoce lo ya "
                "registrado y agrega solo las filas nuevas a la tabla del destino."
            ),
            foreground="#444444",
            wraplength=840,
        ).pack(anchor="w", pady=(2, 10))

        files = ttk.LabelFrame(container, text="Archivos", padding=10)
        files.pack(fill="x")
        self._file_row(files, 0, "Service Report:", self.sr_var, DEFAULT_SERVICE_REPORT)
        self._file_row(files, 1, "Fuel Tag Log:", self.ft_var, DEFAULT_FUEL_TAG_LOG)
        self._file_row(files, 2, "Calibration Report (opcional):", self.cr_var, DEFAULT_CALIBRATION_REPORT)
        self._file_row(files, 3, "Destino (N-F-029):", self.dest_var, DEFAULT_DESTINATION, XLSX_FILTER)

        options = ttk.LabelFrame(container, text="Opciones", padding=10)
        options.pack(fill="x", pady=(8, 0))
        ttk.Label(options, text="Motor de escritura:").grid(row=0, column=0, sticky="w")
        combo = ttk.Combobox(
            options,
            textvariable=self.engine_var,
            values=["com", "auto", "openpyxl"],
            state="readonly",
            width=12,
        )
        combo.grid(row=0, column=1, sticky="w", padx=(6, 18))
        ttk.Label(
            options,
            text="(com = Excel, conserva graficos y tablas dinamicas)",
            foreground="#666666",
        ).grid(row=0, column=2, sticky="w")
        ttk.Checkbutton(
            options, text="Crear copia de respaldo del destino", variable=self.backup_var
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))

        actions = ttk.Frame(container)
        actions.pack(fill="x", pady=(10, 0))
        self.btn_simulate = ttk.Button(actions, text="Simular carga (no modifica)", command=self._on_simulate)
        self.btn_simulate.pack(side="left")
        self.btn_load = ttk.Button(actions, text="Cargar ahora", command=self._on_load)
        self.btn_load.pack(side="left", padx=(8, 0))
        self.btn_open_reports = ttk.Button(actions, text="Abrir carpeta de reportes", command=self._open_reports)
        self.btn_open_reports.pack(side="right")

        progress_frame = ttk.Frame(container)
        progress_frame.pack(fill="x", pady=(8, 0))
        self.progress = ttk.Progressbar(progress_frame, mode="indeterminate")
        self.progress.pack(fill="x")
        self.status_var = StringVar(value="Listo. Seleccione los archivos y elija una accion.")
        ttk.Label(progress_frame, textvariable=self.status_var, foreground="#333333").pack(
            anchor="w", pady=(4, 0)
        )

        log_frame = ttk.LabelFrame(container, text="Detalle", padding=6)
        log_frame.pack(fill="both", expand=True, pady=(8, 0))
        self.log = ScrolledText(log_frame, height=18, wrap="none", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True)

    def _file_row(self, parent, row, label, variable, default_path, filetypes=SOURCE_FILTER):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=2)
        entry = ttk.Entry(parent, textvariable=variable, width=78)
        entry.grid(row=row, column=1, sticky="we", padx=(6, 6), pady=2)
        ttk.Button(
            parent,
            text="Examinar...",
            command=lambda: self._browse(variable, default_path, filetypes),
        ).grid(row=row, column=2, sticky="e", pady=2)
        parent.columnconfigure(1, weight=1)

    # ------------------------------------------------------------------
    # Acciones
    # ------------------------------------------------------------------
    def _browse(self, variable: StringVar, default_path: Path | None, filetypes=SOURCE_FILTER):
        initial = Path(variable.get() or default_path or DESKTOP / "calibration_report_submissions.csv")
        filename = filedialog.askopenfilename(
            title="Seleccionar archivo de origen" if filetypes == SOURCE_FILTER else "Seleccionar libro destino",
            initialdir=str(initial.parent if initial.parent.exists() else DESKTOP),
            initialfile=initial.name,
            filetypes=filetypes,
        )
        if filename:
            variable.set(filename)

    def _open_reports(self):
        REPORTS_DIR.mkdir(parents=True, exist_ok=True)
        import os

        os.startfile(str(REPORTS_DIR))  # noqa: S606 - Windows

    def _on_simulate(self):
        self._start_work(dry_run=True)

    def _on_load(self):
        if not messagebox.askokcancel(
            "Confirmar carga",
            "Se agregaran al destino SOLO las filas nuevas de los formularios seleccionados.\n\n"
            "Se creara una copia de respaldo si la opcion esta marcada.\n\n"
            "¿Desea continuar?",
        ):
            return
        self._start_work(dry_run=False)

    # ------------------------------------------------------------------
    # Ejecucion en segundo plano
    # ------------------------------------------------------------------
    def _start_work(self, dry_run: bool):
        if self._busy:
            return
        paths = [Path(self.sr_var.get()), Path(self.ft_var.get()), Path(self.dest_var.get())]
        calibration_path = Path(self.cr_var.get().strip()) if self.cr_var.get().strip() else None
        inputs = list(zip(["Service Report", "Fuel Tag Log", "Destino"], paths))
        if calibration_path is not None:
            inputs.append(("Calibration Report", calibration_path))
        for label, path in inputs:
            if not path.is_file():
                messagebox.showerror("Archivo no encontrado", f"No existe el {label}:\n{path}")
                return

        self._busy = True
        self.btn_simulate.state(["disabled"])
        self.btn_load.state(["disabled"])
        self.progress.start(12)
        self.status_var.set(
            "Simulando carga..." if dry_run else "Leyendo archivos y preparando la carga..."
        )
        self._append_log("=" * 72)
        self._append_log(
            ("SIMULACION" if dry_run else "CARGA REAL")
            + f" - {datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
        )

        worker = threading.Thread(
            target=self._work,
            args=(paths[0], paths[1], paths[2], dry_run, calibration_path),
            daemon=True,
        )
        worker.start()

    def _work(self, sr_path: Path, ft_path: Path, dest_path: Path, dry_run: bool,
              calibration_path: Path | None = None):
        try:
            plan = build_plan(
                sr_path, ft_path, dest_path, rules_path=RULES_PATH,
                calibration_report_path=calibration_path,
            )
            write_result = None
            if not dry_run and plan.new_rows:
                write_result = write_plan(
                    plan, engine=self.engine_var.get(), backup=self.backup_var.get()
                )
            report_path = None
            if not dry_run:
                stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
                report_path = save_json_report(plan, write_result, REPORTS_DIR / f"carga-{stamp}.json")
            lines = summary_lines(plan, write_result, dry_run)
            self._queue.put(("done", (plan, write_result, dry_run, lines, report_path, None)))
        except Exception:
            self._queue.put(("done", (None, None, dry_run, [], None, traceback.format_exc())))

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self._queue.get_nowait()
                if kind == "log":
                    self._append_log(payload)
                elif kind == "done":
                    self._finish(payload)
        except queue.Empty:
            pass
        self.after(120, self._poll_queue)

    def _finish(self, payload):
        plan, write_result, dry_run, lines, report_path, error = payload
        self.progress.stop()
        self.btn_simulate.state(["!disabled"])
        self.btn_load.state(["!disabled"])
        self._busy = False

        if error is not None:
            self.status_var.set("Error durante la ejecucion.")
            self._append_log(error)
            messagebox.showerror(
                "Error",
                "Ocurrio un error durante la ejecucion. Revise el detalle en la ventana.\n\n"
                + error.strip().splitlines()[-1],
            )
            return

        for line in lines:
            self._append_log(line)
        if report_path is not None:
            self._append_log(f"Reporte JSON: {report_path}")

        total = plan.counts["filas_nuevas_total"]
        backup = write_result.backup_path if write_result is not None else None
        if dry_run:
            self.status_var.set(f"Simulacion terminada: {total} filas por agregar (no se modifico nada).")
            messagebox.showinfo(
                "Simulacion terminada",
                f"Filas nuevas detectadas: {total}\n\nNo se modifico ningun archivo.",
            )
        elif total == 0:
            self.status_var.set("El destino ya esta al dia: 0 filas nuevas.")
            messagebox.showinfo("Sin cambios", "El destino ya esta al dia: no hay filas nuevas.")
        else:
            self.status_var.set(f"Carga terminada: {total} filas agregadas (C {plan.first_job_card}-{plan.first_job_card + total - 1}).")
            messagebox.showinfo(
                "Carga completada",
                f"Se agregaron {total} filas nuevas "
                f"(JOB CARD {plan.first_job_card} a {plan.first_job_card + total - 1}).\n\n"
                + (f"Respaldo:\n{backup}" if backup else "Sin respaldo."),
            )

    def _append_log(self, text: str):
        self.log.insert("end", text + "\n")
        self.log.see("end")


def run_gui() -> int:
    app = CargaApp()
    app.mainloop()
    return 0
