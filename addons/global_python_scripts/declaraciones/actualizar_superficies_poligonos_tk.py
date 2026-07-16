#!/usr/bin/env python3
"""Actualiza dimension/superficieRegadio en ge_poligonoscultivo desde Excel.

La herramienta lee un Excel con columnas ``refcat`` y ``superficie(ha)``.
Para la base seleccionada, compara ``refcat`` con
``ge_poligonoscultivo.refcatPoligono`` y prepara cambios sobre ``dimension`` y
``superficieRegadio``. La columna ``superficieCatastral`` solo se muestra como
referencia y no se modifica.
"""

from __future__ import annotations

import argparse
import os
import queue
import re
import tempfile
import threading
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any

import pandas as pd
import pymysql

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover - fallback para entornos sin python-dotenv
    dotenv_values = None


DATABASES = (
    "hidrasmart_is_b1",
    "hidrasmart_is_b2",
    "hidrasmart_is_b3",
    "hidrasmart_is_b4",
    "hidrasmart_is_b5",
)
TABLE_NAME = "ge_poligonoscultivo"
TRUTHY = {"1", "true", "yes", "on", "si", "s", "x"}
AREA_TOLERANCE = Decimal("0.000001")


@dataclass(frozen=True)
class ExcelArea:
    refcat: str
    area: Decimal
    row_numbers: tuple[int, ...]


@dataclass(frozen=True)
class UpdateRow:
    refcat: str
    excel_area: Decimal
    current_dimension: Decimal | None
    current_superficie_regadio: Decimal | None
    superficie_catastral: Decimal | None
    row_numbers: tuple[int, ...]

    @property
    def dimension_difference(self) -> Decimal | None:
        if self.current_dimension is None:
            return None
        return abs(self.current_dimension - self.excel_area)


@dataclass
class Plan:
    database: str
    excel_path: Path
    excel_rows: int
    unique_refcats: int
    repeated_refcats: int
    updates: list[UpdateRow]
    unchanged: list[UpdateRow]
    missing_in_db: list[ExcelArea]
    conflicting_excel: list[str]
    warnings: list[str]
    sql: str
    generated_at: datetime


def script_dir() -> Path:
    return project_root() / "Importar declaraciones"


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def default_excel_path() -> Path:
    return script_dir() / "usuariosParcelasUsos 1_con_refcat.xlsx"


def normalize_header(value: Any) -> str:
    return re.sub(r"\s+", "", str(value or "").strip().lower())


def normalize_refcat(value: Any) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip().upper()
    if text.endswith(".0"):
        text = text[:-2]
    return text


def parse_decimal(value: Any) -> Decimal | None:
    if value is None or pd.isna(value):
        return None
    if isinstance(value, Decimal):
        return value
    text = str(value).strip()
    if not text:
        return None
    text = text.replace(",", ".")
    try:
        return Decimal(text)
    except InvalidOperation:
        return None


def decimals_equal(left: Decimal | None, right: Decimal | None) -> bool:
    if left is None or right is None:
        return left is right
    return abs(left - right) <= AREA_TOLERANCE


def decimal_sql(value: Decimal) -> str:
    return format(value.normalize(), "f")


def sql_string(value: str) -> str:
    return "'" + value.replace("\\", "\\\\").replace("'", "''") + "'"


def quote_ident(value: str) -> str:
    return "`" + value.replace("`", "``") + "`"


def qname(schema: str, table: str) -> str:
    return f"{quote_ident(schema)}.{quote_ident(table)}"


def find_column(columns: list[Any], accepted_normalized_names: set[str]) -> str:
    for column in columns:
        if normalize_header(column) in accepted_normalized_names:
            return str(column)
    accepted = ", ".join(sorted(accepted_normalized_names))
    available = ", ".join(str(column) for column in columns)
    raise ValueError(f"No se encontro columna requerida ({accepted}). Columnas: {available}")


def load_excel_areas(path: Path) -> tuple[dict[str, ExcelArea], int, int, list[str], list[str]]:
    if not path.is_file():
        raise FileNotFoundError(f"No existe el Excel: {path}")

    df = pd.read_excel(path)
    refcat_column = find_column(list(df.columns), {"refcat"})
    area_column = find_column(list(df.columns), {"superficie(ha)"})

    warnings: list[str] = []
    values_by_refcat: dict[str, list[tuple[int, Decimal]]] = {}
    skipped = 0
    for index, row in df.iterrows():
        row_number = int(index) + 2
        refcat = normalize_refcat(row.get(refcat_column))
        area = parse_decimal(row.get(area_column))
        if not refcat or area is None:
            skipped += 1
            continue
        values_by_refcat.setdefault(refcat, []).append((row_number, area))

    if skipped:
        warnings.append(f"Filas ignoradas por refcat/superficie vacia o invalida: {skipped}")

    areas: dict[str, ExcelArea] = {}
    conflicting: list[str] = []
    repeated_refcats = 0
    for refcat, pairs in sorted(values_by_refcat.items()):
        if len(pairs) > 1:
            repeated_refcats += 1
        first_area = pairs[0][1]
        distinct_areas = sorted({area for _, area in pairs})
        if any(not decimals_equal(first_area, area) for area in distinct_areas):
            rows = ", ".join(str(row_number) for row_number, _ in pairs)
            values = ", ".join(decimal_sql(area) for area in distinct_areas)
            conflicting.append(f"{refcat}: filas {rows}; superficies distintas: {values}")
            continue
        areas[refcat] = ExcelArea(
            refcat=refcat,
            area=first_area,
            row_numbers=tuple(row_number for row_number, _ in pairs),
        )

    return areas, len(df), repeated_refcats, conflicting, warnings


def find_env_path(explicit_path: str | None = None) -> Path:
    if explicit_path:
        path = Path(explicit_path).expanduser()
        if path.is_file():
            return path.resolve()
        raise FileNotFoundError(f"No existe el .env indicado: {path}")

    candidates = (
        project_root() / ".env",
        script_dir() / ".env",
        project_root() / "Sincronizar Tabla" / ".env",
        project_root() / "Sincronizar Tabla" / ".env prod",
        project_root() / "Sincronizar Tabla" / ".env prueba",
    )
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError("No se encontro .env en el proyecto.")


def fallback_dotenv_values(path: Path) -> dict[str, str]:
    env: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        env[key.strip()] = value.strip().strip('"').strip("'")
    return env


def load_env(env_path: Path) -> dict[str, Any]:
    env = dict(dotenv_values(env_path)) if dotenv_values else fallback_dotenv_values(env_path)
    host = str(env.get("AZURE_MYSQL_HOST") or "").strip()
    user = str(env.get("AZURE_MYSQL_USER") or env.get("USUARIO") or "").strip()
    password = str(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE") or "").strip()
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST y "
            "AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE."
        )
    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_enabled = str(env.get("AZURE_MYSQL_SSL") or "").strip().lower() in TRUTHY
    if not ssl_enabled:
        return None, None

    pem_value = str(env.get("PEM_CERTIFICATE_DDBB") or "").strip()
    if not pem_value:
        return {}, None

    if "BEGIN CERTIFICATE" in pem_value or "\\n" in pem_value:
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as handle:
                handle.write(pem_value.replace("\\n", "\n"))
        except Exception:
            try:
                os.unlink(temp_path)
            except OSError:
                pass
            raise
        return {"ca": temp_path}, temp_path

    return {"ca": pem_value}, None


def connect_mysql(env: dict[str, Any], database: str) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "database": database,
        "charset": "utf8mb4",
        "autocommit": False,
        "cursorclass": pymysql.cursors.DictCursor,
        "connect_timeout": 10,
        "read_timeout": 180,
        "write_timeout": 180,
    }
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    return pymysql.connect(**kwargs), temp_pem


def close_connection(connection: pymysql.connections.Connection | None, temp_pem: str | None) -> None:
    if connection is not None:
        connection.close()
    if temp_pem and Path(temp_pem).exists():
        Path(temp_pem).unlink()


def fetch_poligonos(connection: pymysql.connections.Connection, database: str) -> dict[str, dict[str, Any]]:
    with connection.cursor() as cursor:
        cursor.execute(
            f"""
            SELECT refcatPoligono, dimension, superficieRegadio, superficieCatastral
            FROM {qname(database, TABLE_NAME)}
            """
        )
        rows = cursor.fetchall()
    return {normalize_refcat(row["refcatPoligono"]): row for row in rows}


def build_update_sql(database: str, updates: list[UpdateRow]) -> str:
    if not updates:
        return "-- No hay cambios que aplicar.\n"

    table = qname(database, TABLE_NAME)
    lines = [
        "START TRANSACTION;",
        "",
    ]
    for row in updates:
        value = decimal_sql(row.excel_area)
        difference = (
            "sin dimension anterior"
            if row.dimension_difference is None
            else decimal_sql(row.dimension_difference)
        )
        excel_rows = ", ".join(str(row_number) for row_number in row.row_numbers)
        lines.extend(
            [
                f"-- diferencia_dimension={difference}; dimension_anterior="
                f"{'' if row.current_dimension is None else decimal_sql(row.current_dimension)}; "
                f"superficie_excel={value}; filas_excel={excel_rows}",
                f"UPDATE {table}",
                f"SET dimension = {value}, superficieRegadio = {value}",
                f"WHERE refcatPoligono = {sql_string(row.refcat)};",
                "",
            ]
        )
    lines.append("COMMIT;")
    return "\n".join(lines) + "\n"


def build_plan(env_path: Path, excel_path: Path, database: str) -> Plan:
    if database not in DATABASES:
        raise ValueError(f"Base no permitida: {database}")

    excel_areas, excel_rows, repeated_refcats, conflicting, warnings = load_excel_areas(excel_path)
    env = load_env(env_path)

    connection: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        with connection.cursor() as cursor:
            cursor.execute("SET SESSION TRANSACTION READ ONLY")
            cursor.execute("START TRANSACTION READ ONLY")
        db_rows = fetch_poligonos(connection, database)
        connection.rollback()
    finally:
        close_connection(connection, temp_pem)

    updates: list[UpdateRow] = []
    unchanged: list[UpdateRow] = []
    missing: list[ExcelArea] = []

    for refcat, excel_area in sorted(excel_areas.items()):
        db_row = db_rows.get(refcat)
        if db_row is None:
            missing.append(excel_area)
            continue

        row = UpdateRow(
            refcat=refcat,
            excel_area=excel_area.area,
            current_dimension=parse_decimal(db_row.get("dimension")),
            current_superficie_regadio=parse_decimal(db_row.get("superficieRegadio")),
            superficie_catastral=parse_decimal(db_row.get("superficieCatastral")),
            row_numbers=excel_area.row_numbers,
        )
        if decimals_equal(row.current_dimension, row.excel_area) and decimals_equal(
            row.current_superficie_regadio, row.excel_area
        ):
            unchanged.append(row)
        else:
            updates.append(row)

    updates.sort(
        key=lambda row: (
            row.dimension_difference is None,
            row.dimension_difference or Decimal("0"),
            row.refcat,
        ),
        reverse=True,
    )
    sql = build_update_sql(database, updates)
    return Plan(
        database=database,
        excel_path=excel_path,
        excel_rows=excel_rows,
        unique_refcats=len(excel_areas),
        repeated_refcats=repeated_refcats,
        updates=updates,
        unchanged=unchanged,
        missing_in_db=missing,
        conflicting_excel=conflicting,
        warnings=warnings,
        sql=sql,
        generated_at=datetime.now(),
    )


def execute_plan(env_path: Path, plan: Plan) -> int:
    if not plan.updates:
        return 0

    env = load_env(env_path)
    connection: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        connection, temp_pem = connect_mysql(env, plan.database)
        with connection.cursor() as cursor:
            cursor.execute("START TRANSACTION")
            affected = 0
            table = qname(plan.database, TABLE_NAME)
            for row in plan.updates:
                cursor.execute(
                    f"""
                    UPDATE {table}
                    SET dimension = %s, superficieRegadio = %s
                    WHERE refcatPoligono = %s
                    """,
                    (row.excel_area, row.excel_area, row.refcat),
                )
                affected += cursor.rowcount
            connection.commit()
            return affected
    except Exception:
        if connection is not None:
            connection.rollback()
        raise
    finally:
        close_connection(connection, temp_pem)


def plan_summary(plan: Plan) -> str:
    return "\n".join(
        [
            f"Generado: {plan.generated_at:%Y-%m-%d %H:%M:%S}",
            f"Excel: {plan.excel_path}",
            f"Base: {plan.database}",
            f"Filas Excel leidas: {plan.excel_rows}",
            f"Refcats unicos validos: {plan.unique_refcats}",
            f"Refcats repetidos en Excel: {plan.repeated_refcats}",
            f"Coincidencias con cambios: {len(plan.updates)}",
            f"Coincidencias sin cambios: {len(plan.unchanged)}",
            f"Refcats del Excel no encontrados en {TABLE_NAME}: {len(plan.missing_in_db)}",
            f"Refcats ignorados por superficies distintas en Excel: {len(plan.conflicting_excel)}",
            "",
            "superficieCatastral se compara y se muestra como referencia, pero no se actualiza.",
            "Solo se actualizan dimension y superficieRegadio con superficie(ha) del Excel.",
        ]
    )


def format_update_rows(rows: list[UpdateRow]) -> str:
    if not rows:
        return "Sin filas.\n"
    lines = [
        (
            "refcatPoligono | diferencia_dimension | superficie_excel | dimension_actual | "
            "superficieRegadio_actual | superficieCatastral | filas_excel"
        ),
        "-" * 145,
    ]
    for row in rows:
        lines.append(
            " | ".join(
                [
                    row.refcat,
                    "SIN DIMENSION" if row.dimension_difference is None else decimal_sql(row.dimension_difference),
                    decimal_sql(row.excel_area),
                    "" if row.current_dimension is None else decimal_sql(row.current_dimension),
                    "" if row.current_superficie_regadio is None else decimal_sql(row.current_superficie_regadio),
                    "" if row.superficie_catastral is None else decimal_sql(row.superficie_catastral),
                    ", ".join(str(item) for item in row.row_numbers),
                ]
            )
        )
    return "\n".join(lines) + "\n"


def format_missing_rows(rows: list[ExcelArea]) -> str:
    if not rows:
        return "Sin filas.\n"
    lines = ["refcat Excel no encontrado | superficie_excel | filas_excel", "-" * 80]
    for row in rows:
        lines.append(
            f"{row.refcat} | {decimal_sql(row.area)} | {', '.join(str(item) for item in row.row_numbers)}"
        )
    return "\n".join(lines) + "\n"


def format_warnings(plan: Plan) -> str:
    parts: list[str] = []
    if plan.warnings:
        parts.extend(["AVISOS", "-" * 80, *plan.warnings, ""])
    if plan.conflicting_excel:
        parts.extend(
            [
                "REFCATS IGNORADOS POR SUPERFICIES DISTINTAS EN EL EXCEL",
                "-" * 80,
                *plan.conflicting_excel,
                "",
            ]
        )
    if plan.missing_in_db:
        parts.extend(["REFCATS NO ENCONTRADOS EN BBDD", "-" * 80, format_missing_rows(plan.missing_in_db)])
    if not parts:
        return "Sin avisos.\n"
    return "\n".join(parts).rstrip() + "\n"


def full_report(plan: Plan) -> str:
    return "\n".join(
        [
            "ACTUALIZACION DE SUPERFICIES DE POLIGONOS DE CULTIVO",
            "=" * 80,
            plan_summary(plan),
            "",
            "CAMBIOS PROPUESTOS",
            "-" * 80,
            format_update_rows(plan.updates).rstrip(),
            "",
            "COINCIDENCIAS SIN CAMBIOS",
            "-" * 80,
            format_update_rows(plan.unchanged).rstrip(),
            "",
            "AVISOS",
            "-" * 80,
            format_warnings(plan).rstrip(),
            "",
            "SQL",
            "-" * 80,
            plan.sql.rstrip(),
            "",
        ]
    )


class SuperficiesPoligonosApp(tk.Tk):
    def __init__(self, env_path: Path) -> None:
        super().__init__()
        self.title("Actualizar superficies ge_poligonoscultivo")
        self.geometry("1280x820")
        self.env_path = env_path
        self.plan: Plan | None = None
        self.queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.worker_running = False

        self.excel_var = tk.StringVar(value=str(default_excel_path()))
        self.database_var = tk.StringVar(value=DATABASES[0])
        self.status_var = tk.StringVar(value=f".env: {self.env_path}")

        self._build_ui()
        self.after(100, self._poll_queue)

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=10)
        root.pack(fill=tk.BOTH, expand=True)

        form = ttk.Frame(root)
        form.pack(fill=tk.X)
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Excel").grid(row=0, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self.excel_var).grid(row=0, column=1, sticky=tk.EW, pady=4)
        ttk.Button(form, text="Seleccionar...", command=self.select_excel).grid(row=0, column=2, padx=(8, 0), pady=4)

        ttk.Label(form, text="Base de datos").grid(row=1, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Combobox(
            form,
            textvariable=self.database_var,
            values=DATABASES,
            state="readonly",
            width=22,
        ).grid(row=1, column=1, sticky=tk.W, pady=4)

        buttons = ttk.Frame(root)
        buttons.pack(fill=tk.X, pady=(8, 8))
        self.preview_button = ttk.Button(buttons, text="Generar vista previa", command=self.start_preview)
        self.preview_button.pack(side=tk.LEFT)
        self.execute_button = ttk.Button(buttons, text="Ejecutar cambios", command=self.start_execute, state=tk.DISABLED)
        self.execute_button.pack(side=tk.LEFT, padx=(8, 0))
        self.save_button = ttk.Button(buttons, text="Guardar TXT", command=self.save_report, state=tk.DISABLED)
        self.save_button.pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(buttons, text="Copiar UPDATEs", command=self.copy_sql).pack(side=tk.LEFT, padx=(8, 0))

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        self.summary_text = self._add_text_tab("Resumen")
        self.changes_text = self._add_text_tab("Cambios")
        self.unchanged_text = self._add_text_tab("Sin cambios")
        self.warnings_text = self._add_text_tab("Avisos")
        self.sql_text = self._add_text_tab("Sentencias UPDATE")

        status = ttk.Label(root, textvariable=self.status_var, anchor=tk.W)
        status.pack(fill=tk.X, pady=(8, 0))

    def _add_text_tab(self, title: str) -> scrolledtext.ScrolledText:
        frame = ttk.Frame(self.notebook)
        text = scrolledtext.ScrolledText(frame, wrap=tk.NONE, font=("Menlo", 12))
        text.pack(fill=tk.BOTH, expand=True)
        self.notebook.add(frame, text=title)
        return text

    def set_text(self, widget: scrolledtext.ScrolledText, value: str) -> None:
        widget.configure(state=tk.NORMAL)
        widget.delete("1.0", tk.END)
        widget.insert(tk.END, value)
        widget.configure(state=tk.NORMAL)

    def set_busy(self, busy: bool) -> None:
        self.worker_running = busy
        state = tk.DISABLED if busy else tk.NORMAL
        self.preview_button.configure(state=state)
        self.execute_button.configure(state=tk.DISABLED if busy or not self.plan or not self.plan.updates else tk.NORMAL)
        self.save_button.configure(state=tk.DISABLED if busy or not self.plan else tk.NORMAL)

    def select_excel(self) -> None:
        selected = filedialog.askopenfilename(
            title="Seleccionar usuariosParcelasUsos 1_con_refcat.xlsx",
            initialdir=str(Path(self.excel_var.get()).expanduser().parent),
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")],
        )
        if selected:
            self.excel_var.set(str(Path(selected).resolve()))

    def start_preview(self) -> None:
        if self.worker_running:
            return
        excel_path = Path(self.excel_var.get()).expanduser().resolve()
        database = self.database_var.get()
        self.plan = None
        self.set_busy(True)
        self.status_var.set("Generando vista previa...")
        threading.Thread(target=self._preview_worker, args=(excel_path, database), daemon=True).start()

    def _preview_worker(self, excel_path: Path, database: str) -> None:
        try:
            plan = build_plan(self.env_path, excel_path, database)
        except Exception as exc:
            self.queue.put(("error", exc))
        else:
            self.queue.put(("plan", plan))

    def start_execute(self) -> None:
        if self.worker_running or self.plan is None:
            return
        if not self.plan.updates:
            messagebox.showinfo("Sin cambios", "No hay cambios que ejecutar.")
            return
        confirmed = messagebox.askyesno(
            "Confirmar actualizacion",
            f"Se actualizaran {len(self.plan.updates)} filas en {self.plan.database}.\n\n"
            "Solo se modifican dimension y superficieRegadio. superficieCatastral no se toca.\n\n"
            "¿Ejecutar ahora?",
        )
        if not confirmed:
            return
        self.set_busy(True)
        self.status_var.set("Ejecutando cambios...")
        threading.Thread(target=self._execute_worker, args=(self.plan,), daemon=True).start()

    def _execute_worker(self, plan: Plan) -> None:
        try:
            affected = execute_plan(self.env_path, plan)
        except Exception as exc:
            self.queue.put(("error", exc))
        else:
            self.queue.put(("executed", affected))

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "plan":
                    self._show_plan(payload)
                elif kind == "executed":
                    self.set_busy(False)
                    self.status_var.set(f"Cambios ejecutados. Filas afectadas: {payload}")
                    messagebox.showinfo("Completado", f"Filas afectadas: {payload}")
                elif kind == "error":
                    self.set_busy(False)
                    self.status_var.set("Error")
                    messagebox.showerror("Error", str(payload))
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    def _show_plan(self, plan: Plan) -> None:
        self.plan = plan
        self.set_text(self.summary_text, plan_summary(plan) + "\n")
        self.set_text(self.changes_text, format_update_rows(plan.updates))
        self.set_text(self.unchanged_text, format_update_rows(plan.unchanged))
        self.set_text(self.warnings_text, format_warnings(plan))
        self.set_text(self.sql_text, plan.sql)
        self.notebook.select(self.sql_text.master)
        self.set_busy(False)
        self.status_var.set(
            f"Vista previa lista: {len(plan.updates)} cambios, "
            f"{len(plan.unchanged)} sin cambios, {len(plan.missing_in_db)} no encontrados."
        )

    def save_report(self) -> None:
        if self.plan is None:
            messagebox.showinfo("Sin vista previa", "Genera primero la vista previa.")
            return
        default_name = f"actualizar_superficies_{self.plan.database}_{datetime.now():%Y%m%d_%H%M%S}.txt"
        selected = filedialog.asksaveasfilename(
            title="Guardar reporte TXT",
            initialdir=str(project_root()),
            initialfile=default_name,
            defaultextension=".txt",
            filetypes=[("Texto", "*.txt"), ("Todos", "*.*")],
        )
        if not selected:
            return
        Path(selected).write_text(full_report(self.plan), encoding="utf-8")
        self.status_var.set(f"Reporte guardado: {selected}")

    def copy_sql(self) -> None:
        sql = self.sql_text.get("1.0", tk.END).strip()
        if not sql:
            return
        self.clipboard_clear()
        self.clipboard_append(sql)
        self.status_var.set("Sentencias UPDATE copiadas al portapapeles.")


def main() -> int:
    parser = argparse.ArgumentParser(description="Tkinter para actualizar superficies de ge_poligonoscultivo.")
    parser.add_argument("--env", help="Ruta al .env. Por defecto busca en la raiz del proyecto.")
    args = parser.parse_args()

    env_path = find_env_path(args.env)
    app = SuperficiesPoligonosApp(env_path)
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
