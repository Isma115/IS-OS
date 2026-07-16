#!/usr/bin/env python3
"""Copias de seguridad de tablas MySQL en un unico INSERT."""

from __future__ import annotations

import datetime as dt
import math
import os
import queue
import sys
import threading
import tkinter as tk
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from typing import Any, Callable

import pymysql


PROJECT_ROOT = Path(__file__).resolve().parents[3]

try:
    from addons.global_python_scripts.consultas.visor_bbdd_relacional import (
        IDENT_RE,
        close_connection,
        connect_mysql,
        load_connection_env,
        q_ident,
        q_table,
        validate_identifier,
    )
except Exception:  # pragma: no cover - permite ejecutar este archivo directamente
    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))
    from addons.global_python_scripts.consultas.visor_bbdd_relacional import (  # type: ignore[no-redef]
        IDENT_RE,
        close_connection,
        connect_mysql,
        load_connection_env,
        q_ident,
        q_table,
        validate_identifier,
    )

try:
    from addons.global_python_scripts.config_store import get_view_config, set_view_config
except Exception:  # pragma: no cover
    get_view_config = None  # type: ignore[assignment]
    set_view_config = None  # type: ignore[assignment]

try:
    from addons.global_python_scripts.ui_widgets import FlatButton
except Exception:  # pragma: no cover
    FlatButton = None  # type: ignore[assignment]


COLORS = {
    "bg": "#0a1320",
    "panel": "#0f1b2d",
    "panel_alt": "#142235",
    "panel_soft": "#18283c",
    "border": "#2a3c55",
    "border_soft": "#1d2d43",
    "text": "#f3f7fb",
    "muted": "#a8b5c6",
    "accent": "#35c28f",
    "accent_hover": "#42d6a2",
    "input": "#08111d",
}

SYSTEM_DATABASES = {"information_schema", "mysql", "performance_schema", "sys"}
SPATIAL_TYPES = {
    "geometry",
    "point",
    "linestring",
    "polygon",
    "multipoint",
    "multilinestring",
    "multipolygon",
    "geometrycollection",
}
PROGRESS_EVERY_ROWS = 500


@dataclass(frozen=True)
class TableRef:
    schema: str
    table: str


@dataclass(frozen=True)
class ColumnMeta:
    name: str
    data_type: str
    ordinal_position: int
    generation_expression: str = ""

    @property
    def is_spatial(self) -> bool:
        return self.data_type.lower() in SPATIAL_TYPES

    @property
    def srid_alias(self) -> str:
        return f"__backup_srid_{self.ordinal_position}"


@dataclass(frozen=True)
class ExportResult:
    schema: str
    table: str
    output_path: Path
    row_count: int
    column_count: int
    skipped_generated_columns: tuple[str, ...] = ()


def quote_sql_string(value: str) -> str:
    escaped = (
        value.replace("\\", "\\\\")
        .replace("\0", "\\0")
        .replace("\n", "\\n")
        .replace("\r", "\\r")
        .replace("\x1a", "\\Z")
        .replace("'", "''")
    )
    return f"'{escaped}'"


def format_timedelta(value: dt.timedelta) -> str:
    total_microseconds = (
        (value.days * 24 * 60 * 60 + value.seconds) * 1_000_000 + value.microseconds
    )
    sign = "-" if total_microseconds < 0 else ""
    total_microseconds = abs(total_microseconds)
    total_seconds, microseconds = divmod(total_microseconds, 1_000_000)
    hours, remainder = divmod(total_seconds, 3600)
    minutes, seconds = divmod(remainder, 60)
    suffix = f".{microseconds:06d}" if microseconds else ""
    return f"{sign}{hours}:{minutes:02d}:{seconds:02d}{suffix}"


def bytes_to_hex(value: bytes | bytearray | memoryview) -> str:
    if isinstance(value, memoryview):
        return value.tobytes().hex()
    return bytes(value).hex()


def sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (bytes, bytearray, memoryview)):
        return "X'" + bytes_to_hex(value) + "'"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        return repr(value) if math.isfinite(value) else quote_sql_string(str(value))
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, dt.datetime):
        return quote_sql_string(value.isoformat(sep=" "))
    if isinstance(value, dt.date):
        return quote_sql_string(value.isoformat())
    if isinstance(value, dt.time):
        return quote_sql_string(value.isoformat())
    if isinstance(value, dt.timedelta):
        return quote_sql_string(format_timedelta(value))
    return quote_sql_string(str(value))


def table_exists(connection: pymysql.connections.Connection, schema: str, table: str) -> bool:
    with connection.cursor() as cursor:
        cursor.execute(
            """
            SELECT COUNT(*) AS total
            FROM information_schema.TABLES
            WHERE TABLE_SCHEMA = %s
              AND TABLE_NAME = %s
              AND TABLE_TYPE = 'BASE TABLE'
            """,
            (schema, table),
        )
        row = cursor.fetchone() or {}
    return int(row.get("total") or 0) > 0


def fetch_databases_and_tables(
    connection: pymysql.connections.Connection,
) -> tuple[list[str], dict[str, list[str]]]:
    with connection.cursor() as cursor:
        cursor.execute("SHOW DATABASES")
        databases = []
        for row in cursor.fetchall():
            value = str(next(iter(row.values()), ""))
            if IDENT_RE.fullmatch(value):
                databases.append(value)

        cursor.execute(
            """
            SELECT TABLE_SCHEMA, TABLE_NAME
            FROM information_schema.TABLES
            WHERE TABLE_TYPE = 'BASE TABLE'
            ORDER BY TABLE_SCHEMA, TABLE_NAME
            """
        )
        tables_by_database: dict[str, list[str]] = {database: [] for database in databases}
        for row in cursor.fetchall():
            schema = str(row["TABLE_SCHEMA"])
            table = str(row["TABLE_NAME"])
            if schema in tables_by_database and IDENT_RE.fullmatch(table):
                tables_by_database[schema].append(table)

    databases.sort(key=lambda item: (item in SYSTEM_DATABASES, item.lower()))
    return databases, tables_by_database


def fetch_columns(connection: pymysql.connections.Connection, schema: str, table: str) -> list[ColumnMeta]:
    with connection.cursor() as cursor:
        cursor.execute(
            """
            SELECT
                COLUMN_NAME,
                DATA_TYPE,
                ORDINAL_POSITION,
                COALESCE(GENERATION_EXPRESSION, '') AS GENERATION_EXPRESSION
            FROM information_schema.COLUMNS
            WHERE TABLE_SCHEMA = %s
              AND TABLE_NAME = %s
            ORDER BY ORDINAL_POSITION
            """,
            (schema, table),
        )
        return [
            ColumnMeta(
                name=str(row["COLUMN_NAME"]),
                data_type=str(row["DATA_TYPE"]).lower(),
                ordinal_position=int(row["ORDINAL_POSITION"]),
                generation_expression=str(row.get("GENERATION_EXPRESSION") or ""),
            )
            for row in cursor.fetchall()
        ]


def insertable_columns(columns: list[ColumnMeta]) -> list[ColumnMeta]:
    return [column for column in columns if not column.generation_expression.strip()]


def build_select_sql(schema: str, table: str, columns: list[ColumnMeta]) -> str:
    parts: list[str] = []
    for column in columns:
        if column.is_spatial:
            parts.append(f"ST_AsWKB({q_ident(column.name)}) AS {q_ident(column.name)}")
            parts.append(f"ST_SRID({q_ident(column.name)}) AS {q_ident(column.srid_alias)}")
        else:
            parts.append(q_ident(column.name))
    return f"SELECT {', '.join(parts)} FROM {q_table(schema, table)}"


def spatial_sql_value(row: dict[str, Any], column: ColumnMeta) -> str:
    value = row.get(column.name)
    if value is None:
        return "NULL"
    if isinstance(value, (bytes, bytearray, memoryview)):
        hex_value = bytes_to_hex(value)
    else:
        hex_value = str(value)
    srid = row.get(column.srid_alias)
    if srid is None:
        return f"ST_GeomFromWKB(X'{hex_value}')"
    return f"ST_GeomFromWKB(X'{hex_value}', {int(srid)})"


def row_values_sql(row: dict[str, Any], columns: list[ColumnMeta]) -> str:
    values = [
        spatial_sql_value(row, column) if column.is_spatial else sql_literal(row.get(column.name))
        for column in columns
    ]
    return "(" + ", ".join(values) + ")"


def insert_prefix(schema: str, table: str, columns: list[ColumnMeta]) -> str:
    column_sql = ", ".join(q_ident(column.name) for column in columns)
    return f"INSERT INTO {q_table(schema, table)} ({column_sql}) VALUES\n"


def write_single_insert_backup(
    connection: pymysql.connections.Connection,
    schema: str,
    table: str,
    output_path: Path,
    columns: list[ColumnMeta],
    skipped_generated_columns: tuple[str, ...],
    progress: Callable[[int], None] | None = None,
) -> int:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = output_path.with_name(output_path.name + ".tmp")
    row_count = 0
    wrote_insert = False
    select_sql = build_select_sql(schema, table, columns)

    try:
        with temp_path.open("w", encoding="utf-8", newline="\n") as handle:
            handle.write(f"-- Copia de seguridad de {q_table(schema, table)}\n")
            handle.write(f"-- Generada: {dt.datetime.now().isoformat(sep=' ', timespec='seconds')}\n")
            handle.write("-- Formato: un unico INSERT multi-fila; BLOB/BINARY como literales hexadecimales.\n")
            if skipped_generated_columns:
                skipped = ", ".join(q_ident(name) for name in skipped_generated_columns)
                handle.write(f"-- Columnas generadas omitidas: {skipped}\n")
            handle.write("\n")

            with connection.cursor(pymysql.cursors.SSDictCursor) as cursor:
                cursor.execute(select_sql)
                for row in cursor:
                    row_dict = dict(row)
                    if not wrote_insert:
                        handle.write(insert_prefix(schema, table, columns))
                        wrote_insert = True
                    else:
                        handle.write(",\n")
                    handle.write("  " + row_values_sql(row_dict, columns))
                    row_count += 1
                    if progress and row_count % PROGRESS_EVERY_ROWS == 0:
                        progress(row_count)

            if wrote_insert:
                handle.write(";\n")
            else:
                handle.write("-- Tabla sin registros: no se genera INSERT.\n")
            handle.write(f"\n-- Registros exportados: {row_count}\n")

        temp_path.replace(output_path)
        return row_count
    except Exception:
        try:
            temp_path.unlink()
        except OSError:
            pass
        raise


def export_table_single_insert(
    env_file: str,
    schema: str,
    table: str,
    output_file: str,
    progress: Callable[[int], None] | None = None,
) -> ExportResult:
    schema = validate_identifier(schema, "Base de datos")
    table = validate_identifier(table, "Tabla")
    output_path = Path(output_file).expanduser().resolve()

    env = load_connection_env(env_file)
    connection: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        connection, temp_pem = connect_mysql(env, schema)
        if not table_exists(connection, schema, table):
            raise ValueError(f"No existe la tabla {schema}.{table}.")
        all_columns = fetch_columns(connection, schema, table)
        columns = insertable_columns(all_columns)
        if not columns:
            raise ValueError(f"La tabla {schema}.{table} no tiene columnas insertables.")
        skipped = tuple(column.name for column in all_columns if column not in columns)
        row_count = write_single_insert_backup(
            connection=connection,
            schema=schema,
            table=table,
            output_path=output_path,
            columns=columns,
            skipped_generated_columns=skipped,
            progress=progress,
        )
        return ExportResult(
            schema=schema,
            table=table,
            output_path=output_path,
            row_count=row_count,
            column_count=len(columns),
            skipped_generated_columns=skipped,
        )
    finally:
        close_connection(connection, temp_pem)


class DatabaseBackupFrame(tk.Frame):
    def __init__(
        self,
        parent: tk.Widget,
        env_path_var: tk.StringVar | None = None,
        config_key: str = "copias_seguridad_bbdd",
    ) -> None:
        super().__init__(parent, bg=COLORS["bg"])
        self.config_key = config_key
        self.config_data = self._load_config_data()
        self.env_path_var = env_path_var or tk.StringVar(value=os.environ.get("HIDRASMART_ENV_PATH", ""))
        self.current_database = tk.StringVar(value=str(self.config_data.get("database") or ""))
        self.current_table = tk.StringVar(value=str(self.config_data.get("table") or ""))
        saved_output_file = str(self.config_data.get("output_file") or "")
        saved_output_dir = str(self.config_data.get("output_dir") or "")
        if not saved_output_dir and saved_output_file:
            saved_output_dir = str(Path(saved_output_file).expanduser().parent)
        self.output_dir_var = tk.StringVar(value=saved_output_dir)
        self.output_file_var = tk.StringVar(value=saved_output_file)
        self.status_var = tk.StringVar(value="Carga las bases de datos para seleccionar una tabla.")
        self.worker_messages: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.databases: list[str] = []
        self.tables_by_database: dict[str, list[str]] = {}
        self.env: dict[str, Any] | None = None
        self.loaded_env_path = ""
        self._save_config_job: str | None = None
        self._busy = False
        self._auto_output_value = ""
        self._action_buttons: list[tk.Widget] = []

        self._build_styles()
        self._build_ui()
        self.after(120, self._poll_worker_messages)
        self.after(250, self.connect_and_load_tree)
        self.bind("<Destroy>", self._on_destroy, add="+")
        for var in (self.current_database, self.current_table, self.output_dir_var, self.output_file_var):
            var.trace_add("write", lambda *_args: self._notify_config_changed())

    def _build_styles(self) -> None:
        style = ttk.Style(self)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure(
            "Backup.Treeview",
            background=COLORS["input"],
            fieldbackground=COLORS["input"],
            foreground=COLORS["text"],
            bordercolor=COLORS["border_soft"],
            rowheight=26,
            font=("Arial", 10),
        )
        style.map(
            "Backup.Treeview",
            background=[("selected", "#12382f")],
            foreground=[("selected", COLORS["text"])],
        )
        style.configure(
            "Backup.TCombobox",
            fieldbackground=COLORS["input"],
            background=COLORS["panel_soft"],
            foreground=COLORS["text"],
        )
        style.configure(
            "Backup.Vertical.TScrollbar",
            background=COLORS["panel_soft"],
            troughcolor=COLORS["input"],
            bordercolor=COLORS["border_soft"],
            arrowcolor=COLORS["muted"],
        )

    def _build_ui(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        left = tk.Frame(self, bg=COLORS["panel"], padx=14, pady=14, width=380)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        left.grid_propagate(False)
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure(3, weight=1)

        tk.Label(
            left,
            text="Copias de seguridad",
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Arial", 16, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 12))

        env_box = tk.Frame(left, bg=COLORS["panel"])
        env_box.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        env_box.grid_columnconfigure(0, weight=1)
        self._entry(env_box, self.env_path_var).grid(row=0, column=0, sticky="ew")
        self._button(env_box, "ENV", self.select_env, 0, 1, bg=COLORS["panel_soft"], padx=(8, 0))
        self._button(env_box, "Cargar", self.connect_and_load_tree, 0, 2, bg=COLORS["accent"], fg="#061c13", padx=(8, 0))

        selector = tk.Frame(left, bg=COLORS["panel"])
        selector.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        selector.grid_columnconfigure(0, weight=1)
        self.database_combo = ttk.Combobox(
            selector,
            textvariable=self.current_database,
            state="readonly",
            style="Backup.TCombobox",
        )
        self.database_combo.grid(row=0, column=0, sticky="ew")
        self.database_combo.bind("<<ComboboxSelected>>", self._on_database_combo_selected)

        tree_box = tk.Frame(left, bg=COLORS["input"], highlightthickness=1, highlightbackground=COLORS["border_soft"])
        tree_box.grid(row=3, column=0, sticky="nsew")
        tree_box.grid_columnconfigure(0, weight=1)
        tree_box.grid_rowconfigure(0, weight=1)
        self.table_tree = ttk.Treeview(tree_box, show="tree", style="Backup.Treeview")
        tree_scroll = ttk.Scrollbar(
            tree_box,
            orient=tk.VERTICAL,
            command=self.table_tree.yview,
            style="Backup.Vertical.TScrollbar",
        )
        self.table_tree.configure(yscrollcommand=tree_scroll.set)
        self.table_tree.grid(row=0, column=0, sticky="nsew")
        tree_scroll.grid(row=0, column=1, sticky="ns")
        self.table_tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.table_tree.bind("<Double-1>", lambda _event: self.export_selected_table())

        output_box = tk.Frame(left, bg=COLORS["panel"])
        output_box.grid(row=4, column=0, sticky="ew", pady=(12, 0))
        output_box.grid_columnconfigure(0, weight=1)

        tk.Label(
            output_box,
            text="Ubicacion",
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Arial", 9, "bold"),
        ).grid(row=0, column=0, sticky="w")
        self._entry(output_box, self.output_dir_var).grid(row=1, column=0, sticky="ew", pady=(4, 0))
        self._button(output_box, "Seleccionar", self.select_output_dir, 1, 1, bg=COLORS["panel_soft"], padx=(8, 0), pady=(4, 0))

        tk.Label(
            output_box,
            text="Archivo",
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Arial", 9, "bold"),
        ).grid(row=2, column=0, sticky="w", pady=(10, 0))
        self._entry(output_box, self.output_file_var).grid(row=3, column=0, sticky="ew", pady=(4, 0))
        self._button(output_box, "Cambiar", self.select_output_file, 3, 1, bg=COLORS["panel_soft"], padx=(8, 0), pady=(4, 0))
        self.export_button = self._button(
            left,
            "Generar INSERT",
            self.export_selected_table,
            5,
            0,
            bg=COLORS["accent"],
            fg="#061c13",
            pady=(12, 0),
        )

        right = tk.Frame(self, bg=COLORS["bg"])
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        summary = tk.Frame(right, bg=COLORS["panel"], padx=14, pady=14)
        summary.grid(row=0, column=0, sticky="ew")
        summary.grid_columnconfigure(1, weight=1)
        tk.Label(summary, text="Tabla", bg=COLORS["panel"], fg=COLORS["muted"], font=("Arial", 10, "bold")).grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        self.selected_label = tk.Label(
            summary,
            textvariable=self._selected_table_text_var(),
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Arial", 13, "bold"),
            anchor="w",
        )
        self.selected_label.grid(row=0, column=1, sticky="ew")
        tk.Label(summary, textvariable=self.status_var, bg=COLORS["panel"], fg=COLORS["muted"], font=("Arial", 11)).grid(
            row=1,
            column=0,
            columnspan=2,
            sticky="ew",
            pady=(8, 0),
        )

        log_panel = tk.Frame(right, bg=COLORS["panel"], padx=14, pady=14)
        log_panel.grid(row=1, column=0, sticky="nsew", pady=(14, 0))
        log_panel.grid_columnconfigure(0, weight=1)
        log_panel.grid_rowconfigure(1, weight=1)
        tk.Label(log_panel, text="Resultado", bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 14, "bold")).grid(
            row=0,
            column=0,
            sticky="w",
            pady=(0, 10),
        )
        self.log_text = ScrolledText(
            log_panel,
            wrap=tk.WORD,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            font=("Menlo", 11),
            height=16,
        )
        self.log_text.grid(row=1, column=0, sticky="nsew")

    def _entry(self, parent: tk.Widget, textvariable: tk.StringVar) -> tk.Entry:
        return tk.Entry(
            parent,
            textvariable=textvariable,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            font=("Arial", 11),
        )

    def _button(
        self,
        parent: tk.Widget,
        text: str,
        command: Callable[[], None],
        row: int,
        column: int,
        *,
        bg: str,
        fg: str = "#f3f7fb",
        padx: tuple[int, int] = (0, 0),
        pady: tuple[int, int] = (0, 0),
    ) -> tk.Widget:
        if FlatButton is not None:
            button = FlatButton(
                parent,
                text=text,
                command=command,
                bg=bg,
                fg=fg,
                hover_bg=COLORS["accent_hover"] if bg == COLORS["accent"] else COLORS["panel_alt"],
                font=("Arial", 11, "bold"),
                padx=12,
                pady=8,
            )
        else:
            button = tk.Button(parent, text=text, command=command, bg=bg, fg=fg, relief=tk.FLAT)
        button.grid(row=row, column=column, sticky="ew", padx=padx, pady=pady)
        self._action_buttons.append(button)
        return button

    def _selected_table_text_var(self) -> tk.StringVar:
        self.selected_table_text = tk.StringVar(value=self._selected_table_text())
        self.current_database.trace_add("write", lambda *_args: self.selected_table_text.set(self._selected_table_text()))
        self.current_table.trace_add("write", lambda *_args: self.selected_table_text.set(self._selected_table_text()))
        return self.selected_table_text

    def _selected_table_text(self) -> str:
        schema = self.current_database.get().strip()
        table = self.current_table.get().strip()
        if schema and table:
            return f"{schema}.{table}"
        if schema:
            return schema
        return "Sin seleccion"

    def _load_config_data(self) -> dict[str, Any]:
        if get_view_config is None:
            return {}
        return get_view_config(self.config_key)

    def _export_config_data(self) -> dict[str, Any]:
        output_file = self.output_file_var.get().strip()
        output_dir = self.output_dir_var.get().strip()
        if not output_dir and output_file:
            output_dir = str(Path(output_file).expanduser().parent)
        return {
            "database": self.current_database.get().strip(),
            "table": self.current_table.get().strip(),
            "output_file": output_file,
            "output_dir": output_dir or str(self.config_data.get("output_dir") or ""),
        }

    def _save_config_now(self) -> None:
        if set_view_config is None:
            return
        if self._save_config_job is not None:
            try:
                self.after_cancel(self._save_config_job)
            except tk.TclError:
                pass
            self._save_config_job = None
        self.config_data.update(self._export_config_data())
        set_view_config(self.config_key, self.config_data)

    def _notify_config_changed(self) -> None:
        if set_view_config is None:
            return
        if self._save_config_job is not None:
            try:
                self.after_cancel(self._save_config_job)
            except tk.TclError:
                self._save_config_job = None
        self._save_config_job = self.after(450, self._save_config_now)

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is self:
            self._save_config_now()

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        for button in self._action_buttons:
            if hasattr(button, "set_enabled"):
                button.set_enabled(not busy)  # type: ignore[attr-defined]
            else:
                button.configure(state=tk.DISABLED if busy else tk.NORMAL)

    def _run_worker(self, label: str, work: Callable[[], Any], done: Callable[[Any], None]) -> None:
        if self._busy:
            return
        self.status_var.set(label)
        self._set_busy(True)

        def target() -> None:
            try:
                self.worker_messages.put(("ok", (done, work())))
            except Exception as exc:
                self.worker_messages.put(("error", exc))

        threading.Thread(target=target, daemon=True).start()

    def _poll_worker_messages(self) -> None:
        try:
            while True:
                kind, payload = self.worker_messages.get_nowait()
                if kind == "progress":
                    self.status_var.set(str(payload))
                    continue
                if kind == "ok":
                    done, result = payload
                    try:
                        done(result)
                    finally:
                        self._set_busy(False)
                    continue
                self.status_var.set(f"Error: {payload}")
                self._set_busy(False)
                messagebox.showerror("Error", str(payload))
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(120, self._poll_worker_messages)

    def select_env(self) -> None:
        current = Path(self.env_path_var.get()).expanduser() if self.env_path_var.get().strip() else PROJECT_ROOT
        initial_dir = str(current.parent if current.is_file() else current)
        path = filedialog.askopenfilename(
            title="Selecciona archivo .env",
            initialdir=initial_dir,
            filetypes=[("Archivos env", ("*.env*", ".env*")), ("Todos los archivos", "*.*")],
        )
        if path:
            self.env_path_var.set(path)
            self.connect_and_load_tree()

    def connect_and_load_tree(self) -> None:
        env_path = self.env_path_var.get().strip()
        if not env_path:
            self.status_var.set("Selecciona un archivo .env.")
            return

        def work() -> tuple[dict[str, Any], list[str], dict[str, list[str]]]:
            env = load_connection_env(env_path)
            connection: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                connection, temp_pem = connect_mysql(env)
                databases, tables_by_database = fetch_databases_and_tables(connection)
                return env, databases, tables_by_database
            finally:
                close_connection(connection, temp_pem)

        def done(result: tuple[dict[str, Any], list[str], dict[str, list[str]]]) -> None:
            self.env, self.databases, self.tables_by_database = result
            self.loaded_env_path = env_path
            self.database_combo["values"] = self.databases
            preferred = self._preferred_database()
            if preferred:
                self.current_database.set(preferred)
            self._render_tree()
            total_tables = sum(len(items) for items in self.tables_by_database.values())
            self.status_var.set(f"{len(self.databases)} bases y {total_tables} tablas cargadas.")
            self._save_config_now()

        self._run_worker("Cargando bases de datos y tablas...", work, done)

    def _preferred_database(self) -> str:
        current = self.current_database.get().strip()
        if current in self.databases:
            return current
        if self.env:
            for key in ("AZURE_MYSQL_DATABASE_HS_IS", "AZURE_MYSQL_DATABASE"):
                configured = str(self.env.get(key) or "").strip()
                if configured in self.databases:
                    return configured
        for database in self.databases:
            if database not in SYSTEM_DATABASES:
                return database
        return self.databases[0] if self.databases else ""

    def _render_tree(self) -> None:
        self.table_tree.delete(*self.table_tree.get_children())
        selected_iid = ""
        current_database = self.current_database.get().strip()
        current_table = self.current_table.get().strip()
        for database in self.databases:
            tables = self.tables_by_database.get(database, [])
            db_iid = f"db:{database}"
            self.table_tree.insert(
                "",
                tk.END,
                iid=db_iid,
                text=f"{database} ({len(tables)})",
                open=database == current_database,
                values=(database, ""),
            )
            if database == current_database and not current_table:
                selected_iid = db_iid
            for table in tables:
                table_iid = f"table:{database}.{table}"
                self.table_tree.insert(db_iid, tk.END, iid=table_iid, text=table, values=(database, table))
                if database == current_database and table == current_table:
                    selected_iid = table_iid
        if selected_iid:
            self.table_tree.selection_set(selected_iid)
            self.table_tree.see(selected_iid)

    def _selected_tree_ref(self) -> TableRef | None:
        selected = self.table_tree.selection()
        if not selected:
            return None
        values = self.table_tree.item(selected[0], "values")
        if not values:
            return None
        schema = str(values[0])
        table = str(values[1]) if len(values) > 1 else ""
        return TableRef(schema, table)

    def _on_database_combo_selected(self, _event: tk.Event) -> None:
        self.current_table.set("")
        self._render_tree()

    def _on_tree_select(self, _event: tk.Event) -> None:
        ref = self._selected_tree_ref()
        if ref is None:
            return
        self.current_database.set(ref.schema)
        self.current_table.set(ref.table)
        if ref.table:
            self._set_default_output_if_needed(ref.schema, ref.table)

    def _set_default_output_if_needed(self, schema: str, table: str, *, force: bool = False) -> None:
        current = self.output_file_var.get().strip()
        if current and current != self._auto_output_value and not force:
            return
        output_dir = self.output_dir_var.get().strip() or str(self.config_data.get("output_dir") or "").strip()
        base_dir = Path(output_dir).expanduser() if output_dir else PROJECT_ROOT / "Copias de seguridad"
        if not self.output_dir_var.get().strip():
            self.output_dir_var.set(str(base_dir))
        timestamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        suggested = str(base_dir / f"backup_{schema}_{table}_{timestamp}.sql")
        self._auto_output_value = suggested
        self.output_file_var.set(suggested)

    def select_output_dir(self) -> None:
        current_dir = self.output_dir_var.get().strip()
        if not current_dir and self.output_file_var.get().strip():
            current_dir = str(Path(self.output_file_var.get()).expanduser().parent)
        initial_dir = str(Path(current_dir).expanduser() if current_dir else PROJECT_ROOT)
        path = filedialog.askdirectory(
            title="Selecciona ubicacion para guardar la copia",
            initialdir=initial_dir,
            mustexist=True,
        )
        if not path:
            return
        self.output_dir_var.set(path)
        schema = self.current_database.get().strip()
        table = self.current_table.get().strip()
        if schema and table:
            self._auto_output_value = ""
            self.output_file_var.set("")
            self._set_default_output_if_needed(schema, table, force=True)

    def select_output_file(self) -> str | None:
        schema = self.current_database.get().strip() or "bbdd"
        table = self.current_table.get().strip() or "tabla"
        current = self.output_file_var.get().strip()
        if current:
            current_path = Path(current).expanduser()
            initial_dir = str(current_path.parent)
            initial_file = current_path.name
        else:
            output_dir = self.output_dir_var.get().strip() or str(self.config_data.get("output_dir") or "").strip()
            initial_dir = str(Path(output_dir).expanduser() if output_dir else PROJECT_ROOT / "Copias de seguridad")
            timestamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
            initial_file = f"backup_{schema}_{table}_{timestamp}.sql"
        path = filedialog.asksaveasfilename(
            title="Guardar copia de seguridad",
            initialdir=initial_dir,
            initialfile=initial_file,
            defaultextension=".sql",
            filetypes=[("SQL", "*.sql"), ("Archivo de texto", "*.txt"), ("Todos los archivos", "*.*")],
        )
        if path:
            self._auto_output_value = ""
            self.output_file_var.set(path)
            self.output_dir_var.set(str(Path(path).expanduser().parent))
            return path
        return None

    def export_selected_table(self) -> None:
        schema = self.current_database.get().strip()
        table = self.current_table.get().strip()
        if not schema or not table:
            messagebox.showwarning("Copias de seguridad", "Selecciona una tabla.")
            return
        self._set_default_output_if_needed(schema, table, force=True)
        output_file = self.select_output_file()
        if not output_file:
            return
        self._save_config_now()

        def progress(row_count: int) -> None:
            self.worker_messages.put(("progress", f"Exportando {schema}.{table}: {row_count} registros..."))

        def work() -> ExportResult:
            return export_table_single_insert(
                env_file=self.env_path_var.get().strip(),
                schema=schema,
                table=table,
                output_file=output_file,
                progress=progress,
            )

        def done(result: ExportResult) -> None:
            skipped = ""
            if result.skipped_generated_columns:
                skipped = "\nColumnas generadas omitidas: " + ", ".join(result.skipped_generated_columns)
            self._append_log(
                "Copia generada\n"
                f"Tabla: {result.schema}.{result.table}\n"
                f"Registros: {result.row_count}\n"
                f"Columnas: {result.column_count}{skipped}\n"
                f"Archivo: {result.output_path}\n"
            )
            self.status_var.set(f"INSERT unico generado: {result.row_count} registros.")
            messagebox.showinfo(
                "Copias de seguridad",
                f"Copia generada correctamente.\nRegistros: {result.row_count}\nArchivo: {result.output_path}",
            )

        self._run_worker(f"Generando INSERT unico de {schema}.{table}...", work, done)

    def _append_log(self, text: str) -> None:
        self.log_text.insert(tk.END, text.rstrip() + "\n\n")
        self.log_text.see(tk.END)


def create_database_backup_view(
    parent: tk.Widget,
    _view: Any = None,
    env_path_var: tk.StringVar | None = None,
) -> tk.Frame:
    config_key = str(getattr(_view, "key", "") or "copias_seguridad_bbdd")
    frame = DatabaseBackupFrame(parent, env_path_var, config_key=config_key)
    frame.grid(row=0, column=0, sticky="nsew")
    return frame


def main() -> None:
    root = tk.Tk()
    root.title("Copias de seguridad BBDD")
    root.geometry("1280x820")
    env_var = tk.StringVar(value=os.environ.get("HIDRASMART_ENV_PATH", ""))
    frame = DatabaseBackupFrame(root, env_var)
    frame.pack(fill=tk.BOTH, expand=True)
    root.mainloop()


if __name__ == "__main__":
    main()
