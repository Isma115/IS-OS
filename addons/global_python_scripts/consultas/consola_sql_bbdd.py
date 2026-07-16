#!/usr/bin/env python3
"""Consola SQL con arbol de bases y exportacion de estructura MySQL."""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from dataclasses import dataclass
from tkinter import messagebox, ttk
from typing import Any, Callable

import pymysql

try:
    from addons.global_python_scripts.consultas.visor_bbdd_relacional import (
        IDENT_RE,
        close_connection,
        connect_mysql,
        display_value,
        load_connection_env,
        q_ident,
        q_table,
    )
except Exception:  # pragma: no cover - permite ejecutar este archivo directamente
    from visor_bbdd_relacional import (  # type: ignore[no-redef]
        IDENT_RE,
        close_connection,
        connect_mysql,
        display_value,
        load_connection_env,
        q_ident,
        q_table,
    )

try:
    from addons.global_python_scripts.ui_widgets import FlatButton
except Exception:  # pragma: no cover
    FlatButton = None  # type: ignore[assignment]

try:
    from addons.global_python_scripts.config_store import get_view_config, set_view_config
except Exception:  # pragma: no cover
    get_view_config = None  # type: ignore[assignment]
    set_view_config = None  # type: ignore[assignment]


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
    "accent_soft": "#12382f",
    "danger": "#b94a48",
    "input": "#08111d",
    "row": "#0d1928",
}

SYSTEM_DATABASES = {"information_schema", "mysql", "performance_schema", "sys"}
READ_SQL_START = {"select", "with", "show", "describe", "desc", "explain"}


@dataclass(frozen=True)
class TableRef:
    schema: str
    table: str


@dataclass(frozen=True)
class QueryResult:
    columns: list[str]
    rows: list[dict[str, Any]]
    message: str


class SqlDatabaseConsoleFrame(tk.Frame):
    def __init__(
        self,
        parent: tk.Widget,
        env_path_var: tk.StringVar | None = None,
        config_key: str = "consola_sql_bbdd",
    ) -> None:
        super().__init__(parent, bg=COLORS["bg"])
        self.config_key = config_key
        self._config_data = self._load_config_data()
        self._save_config_job: str | None = None
        self.env_path_var = env_path_var or tk.StringVar(value=os.environ.get("HIDRASMART_ENV_PATH", ""))
        self.env: dict[str, Any] | None = None
        self.loaded_env_path = ""
        self.databases: list[str] = []
        self.tables_by_database: dict[str, list[str]] = {}
        self.current_database = tk.StringVar(value=str(self._config_data.get("database") or ""))
        self.current_database.trace_add("write", self._on_current_database_changed)
        self.status_var = tk.StringVar(value="Conecta con el .env global para cargar bases y tablas.")
        self.worker_messages: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._build_styles()
        self._build_ui()
        self.after(120, self._poll_worker_messages)
        self.after(250, self.connect_and_load_tree)
        self.bind("<Destroy>", self._on_destroy, add="+")

    def _build_styles(self) -> None:
        style = ttk.Style(self)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("SqlConsole.TFrame", background=COLORS["bg"], borderwidth=0)
        style.configure(
            "SqlConsole.Treeview",
            background=COLORS["input"],
            fieldbackground=COLORS["input"],
            foreground=COLORS["text"],
            bordercolor=COLORS["border_soft"],
            lightcolor=COLORS["border_soft"],
            darkcolor=COLORS["border_soft"],
            rowheight=26,
            font=("Arial", 10),
        )
        style.configure(
            "SqlConsole.Treeview.Heading",
            background=COLORS["panel_soft"],
            foreground=COLORS["text"],
            bordercolor=COLORS["border_soft"],
            lightcolor=COLORS["border_soft"],
            darkcolor=COLORS["border_soft"],
            font=("Arial", 10, "bold"),
            borderwidth=1,
            relief=tk.RAISED,
        )
        style.map(
            "SqlConsole.Treeview",
            background=[("selected", COLORS["accent_soft"])],
            foreground=[("selected", COLORS["text"])],
        )
        style.configure(
            "SqlConsole.Vertical.TScrollbar",
            background=COLORS["panel_soft"],
            troughcolor=COLORS["input"],
            bordercolor=COLORS["border_soft"],
            arrowcolor=COLORS["muted"],
        )
        style.configure(
            "SqlConsole.Horizontal.TScrollbar",
            background=COLORS["panel_soft"],
            troughcolor=COLORS["input"],
            bordercolor=COLORS["border_soft"],
            arrowcolor=COLORS["muted"],
        )
        style.configure("SqlConsole.TCombobox", fieldbackground=COLORS["input"], background=COLORS["panel_soft"])

    def _build_ui(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        left = tk.Frame(self, bg=COLORS["panel"], padx=14, pady=14, width=330)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        left.grid_propagate(False)
        left.grid_rowconfigure(1, weight=1)
        left.grid_columnconfigure(0, weight=1)

        tk.Label(left, text="Bases y tablas", bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 14, "bold")).grid(
            row=0, column=0, sticky="w", pady=(0, 10)
        )

        tree_box = tk.Frame(left, bg=COLORS["panel"])
        tree_box.grid(row=1, column=0, sticky="nsew")
        tree_box.grid_columnconfigure(0, weight=1)
        tree_box.grid_rowconfigure(0, weight=1)

        self.db_tree = ttk.Treeview(tree_box, show="tree", style="SqlConsole.Treeview")
        tree_scroll = ttk.Scrollbar(tree_box, orient=tk.VERTICAL, command=self.db_tree.yview, style="SqlConsole.Vertical.TScrollbar")
        self.db_tree.configure(yscrollcommand=tree_scroll.set)
        self.db_tree.grid(row=0, column=0, sticky="nsew")
        tree_scroll.grid(row=0, column=1, sticky="ns")
        self.db_tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.db_tree.bind("<Double-1>", self._on_tree_double_click)

        buttons = tk.Frame(left, bg=COLORS["panel"])
        buttons.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        buttons.grid_columnconfigure(0, weight=1)
        buttons.grid_columnconfigure(1, weight=1)
        self._button(buttons, "Recargar", self.connect_and_load_tree, 0, 0, bg=COLORS["panel_soft"])
        self._button(buttons, "Copiar todo", self.open_copy_modal, 0, 1, bg=COLORS["accent"], fg="#061c13")

        right = tk.Frame(self, bg=COLORS["bg"])
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        top = tk.Frame(right, bg=COLORS["panel"], padx=14, pady=14)
        top.grid(row=0, column=0, sticky="ew")
        top.grid_columnconfigure(0, weight=1)

        header = tk.Frame(top, bg=COLORS["panel"])
        header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        header.grid_columnconfigure(1, weight=1)
        tk.Label(header, text="Base activa", bg=COLORS["panel"], fg=COLORS["muted"], font=("Arial", 10, "bold")).grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        self.database_combo = ttk.Combobox(
            header,
            textvariable=self.current_database,
            state="readonly",
            style="SqlConsole.TCombobox",
            width=36,
        )
        self.database_combo.grid(row=0, column=1, sticky="w")
        self._button(header, "Ejecutar", self.execute_sql, 0, 2, bg=COLORS["accent"], fg="#061c13", padx=(12, 0))

        editor_box = tk.Frame(top, bg=COLORS["input"], highlightthickness=1, highlightbackground=COLORS["border_soft"])
        editor_box.grid(row=1, column=0, sticky="ew")
        editor_box.grid_columnconfigure(0, weight=1)
        self.sql_text = tk.Text(
            editor_box,
            height=7,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            wrap=tk.NONE,
            font=("Menlo", 12),
            undo=True,
        )
        self.sql_text.grid(row=0, column=0, sticky="ew", padx=10, pady=8)
        saved_sql = str(self._config_data.get("sql_text") or "")
        if saved_sql:
            self.sql_text.insert("1.0", saved_sql)
        self.sql_text.bind("<Command-Return>", lambda _event: self._execute_from_binding())
        self.sql_text.bind("<Control-Return>", lambda _event: self._execute_from_binding())
        self.sql_text.bind("<KeyRelease>", lambda _event: self._notify_config_changed())

        results = tk.Frame(right, bg=COLORS["panel"], padx=14, pady=14)
        results.grid(row=1, column=0, sticky="nsew", pady=(14, 0))
        results.grid_columnconfigure(0, weight=1)
        results.grid_rowconfigure(1, weight=1)

        tk.Label(results, text="Resultados", bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 14, "bold")).grid(
            row=0, column=0, sticky="w", pady=(0, 10)
        )
        table_box = tk.Frame(results, bg=COLORS["panel"])
        table_box.grid(row=1, column=0, sticky="nsew")
        table_box.grid_columnconfigure(0, weight=1)
        table_box.grid_rowconfigure(0, weight=1)
        self.results_table = ttk.Treeview(table_box, show="headings", style="SqlConsole.Treeview")
        y_scroll = ttk.Scrollbar(
            table_box, orient=tk.VERTICAL, command=self.results_table.yview, style="SqlConsole.Vertical.TScrollbar"
        )
        x_scroll = ttk.Scrollbar(
            table_box, orient=tk.HORIZONTAL, command=self.results_table.xview, style="SqlConsole.Horizontal.TScrollbar"
        )
        self.results_table.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.results_table.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        tk.Label(right, textvariable=self.status_var, bg=COLORS["bg"], fg=COLORS["muted"], font=("Arial", 11)).grid(
            row=2, column=0, sticky="ew", pady=(10, 0)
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
        button.grid(row=row, column=column, sticky="ew", padx=padx)
        return button

    def _run_worker(self, label: str, work: Callable[[], Any], done: Callable[[Any], None]) -> None:
        self.status_var.set(label)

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
                if kind == "ok":
                    done, result = payload
                    done(result)
                else:
                    self.status_var.set(f"Error: {payload}")
                    messagebox.showerror("Error", str(payload))
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(120, self._poll_worker_messages)

    def _load_config_data(self) -> dict[str, Any]:
        if get_view_config is None:
            return {}
        return get_view_config(self.config_key)

    def _export_config_data(self) -> dict[str, Any]:
        sql_text = ""
        if hasattr(self, "sql_text"):
            try:
                sql_text = self.sql_text.get("1.0", tk.END).strip()
            except tk.TclError:
                sql_text = str(self._config_data.get("sql_text") or "")
        copy_databases = self._config_data.get("copy_databases", [])
        if not isinstance(copy_databases, list):
            copy_databases = []
        return {
            "database": self.current_database.get().strip(),
            "sql_text": sql_text,
            "copy_databases": [str(item) for item in copy_databases],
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
        self._config_data.update(self._export_config_data())
        set_view_config(self.config_key, self._config_data)

    def _notify_config_changed(self) -> None:
        if set_view_config is None:
            return
        if self._save_config_job is not None:
            try:
                self.after_cancel(self._save_config_job)
            except tk.TclError:
                self._save_config_job = None
        self._save_config_job = self.after(450, self._save_config_now)

    def _on_current_database_changed(self, *_args: object) -> None:
        self._notify_config_changed()

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is self:
            self._save_config_now()

    def _connect(self, database: str | None = None) -> tuple[pymysql.connections.Connection, str | None]:
        env_path = self.env_path_var.get().strip()
        if self.env is None or env_path != self.loaded_env_path:
            self.env = load_connection_env(env_path)
            self.loaded_env_path = env_path
        return connect_mysql(self.env, database)

    def connect_and_load_tree(self) -> None:
        def work() -> tuple[dict[str, Any], list[str], dict[str, list[str]]]:
            env = load_connection_env(self.env_path_var.get().strip())
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = connect_mysql(env)
                with conn.cursor() as cursor:
                    cursor.execute("SHOW DATABASES")
                    db_rows = cursor.fetchall()
                    databases = [
                        str(next(iter(row.values())))
                        for row in db_rows
                        if row and IDENT_RE.fullmatch(str(next(iter(row.values()), "")))
                    ]
                    cursor.execute(
                        """
                        SELECT TABLE_SCHEMA, TABLE_NAME
                        FROM information_schema.TABLES
                        WHERE TABLE_TYPE = 'BASE TABLE'
                        ORDER BY TABLE_SCHEMA, TABLE_NAME
                        """
                    )
                    tables_by_database: dict[str, list[str]] = {db: [] for db in databases}
                    for row in cursor.fetchall():
                        schema = str(row["TABLE_SCHEMA"])
                        table = str(row["TABLE_NAME"])
                        if schema in tables_by_database and IDENT_RE.fullmatch(table):
                            tables_by_database[schema].append(table)
                databases.sort(key=lambda item: (item in SYSTEM_DATABASES, item.lower()))
                return env, databases, tables_by_database
            finally:
                close_connection(conn, temp_pem)

        def done(result: tuple[dict[str, Any], list[str], dict[str, list[str]]]) -> None:
            self.env, self.databases, self.tables_by_database = result
            self.loaded_env_path = self.env_path_var.get().strip()
            self.database_combo["values"] = self.databases
            preferred = self._preferred_database()
            if preferred:
                self.current_database.set(preferred)
            self._render_tree()
            total_tables = sum(len(items) for items in self.tables_by_database.values())
            self.status_var.set(f"{len(self.databases)} bases y {total_tables} tablas cargadas.")
            self._notify_config_changed()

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
        self.db_tree.delete(*self.db_tree.get_children())
        for database in self.databases:
            tables = self.tables_by_database.get(database, [])
            db_iid = f"db:{database}"
            self.db_tree.insert("", tk.END, iid=db_iid, text=f"{database} ({len(tables)})", open=False, values=(database, ""))
            for table in tables:
                self.db_tree.insert(db_iid, tk.END, iid=f"table:{database}.{table}", text=table, values=(database, table))

    def _selected_tree_ref(self) -> TableRef | None:
        selected = self.db_tree.selection()
        if not selected:
            return None
        values = self.db_tree.item(selected[0], "values")
        if not values:
            return None
        schema = str(values[0])
        table = str(values[1]) if len(values) > 1 else ""
        if not table:
            return TableRef(schema, "")
        return TableRef(schema, table)

    def _on_tree_select(self, _event: tk.Event) -> None:
        ref = self._selected_tree_ref()
        if ref is not None:
            self.current_database.set(ref.schema)

    def _on_tree_double_click(self, _event: tk.Event) -> None:
        ref = self._selected_tree_ref()
        if ref is None or not ref.table:
            return
        self.sql_text.delete("1.0", tk.END)
        self.sql_text.insert("1.0", f"SELECT *\nFROM {q_table(ref.schema, ref.table)}\nLIMIT 100;")
        self.current_database.set(ref.schema)
        self._notify_config_changed()

    def _execute_from_binding(self) -> str:
        self.execute_sql()
        return "break"

    def execute_sql(self) -> None:
        sql = self.sql_text.get("1.0", tk.END).strip()
        if not sql:
            messagebox.showwarning("SQL", "Escribe una consulta SQL.")
            return
        first_word = sql.lstrip().split(None, 1)[0].strip("(`").lower() if sql.lstrip().split(None, 1) else ""
        if first_word not in READ_SQL_START:
            confirmed = messagebox.askyesno(
                "Confirmar SQL",
                "La sentencia no parece ser de solo lectura. Se ejecutara contra la base seleccionada. ¿Continuar?",
            )
            if not confirmed:
                return

        database = self.current_database.get().strip() or None
        self._notify_config_changed()

        def work() -> QueryResult:
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = self._connect(database)
                with conn.cursor() as cursor:
                    affected = cursor.execute(sql)
                    if cursor.description:
                        columns = [str(item[0]) for item in cursor.description]
                        rows = list(cursor.fetchall())
                        return QueryResult(columns, rows, f"{len(rows)} filas devueltas.")
                    return QueryResult(["Resultado"], [{"Resultado": f"Sentencia ejecutada. Filas afectadas: {affected}"}], "")
            finally:
                close_connection(conn, temp_pem)

        def done(result: QueryResult) -> None:
            self._show_query_result(result)
            self.status_var.set(result.message or "SQL ejecutado.")

        self._run_worker("Ejecutando SQL...", work, done)

    def _show_query_result(self, result: QueryResult) -> None:
        self.results_table.delete(*self.results_table.get_children())
        self.results_table["columns"] = result.columns
        for column in result.columns:
            width = min(max(110, len(column) * 9), 320)
            self.results_table.heading(column, text=column)
            self.results_table.column(column, width=width, minwidth=70, stretch=True, anchor="w")
        for row in result.rows:
            values = [display_value(row.get(column), max_len=600) for column in result.columns]
            self.results_table.insert("", tk.END, values=values)

    def open_copy_modal(self) -> None:
        if not self.databases:
            messagebox.showwarning("Copiar todo", "Primero carga las bases de datos.")
            return
        modal = tk.Toplevel(self)
        modal.title("Seleccionar bases de datos")
        modal.transient(self.winfo_toplevel())
        modal.grab_set()
        modal.configure(bg=COLORS["panel"])
        modal.geometry("420x520")
        modal.grid_columnconfigure(0, weight=1)
        modal.grid_rowconfigure(1, weight=1)

        tk.Label(
            modal,
            text="Selecciona las bases de datos",
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Arial", 14, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=16, pady=(16, 8))

        list_frame = tk.Frame(modal, bg=COLORS["input"], highlightthickness=1, highlightbackground=COLORS["border_soft"])
        list_frame.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))
        list_frame.grid_columnconfigure(0, weight=1)
        list_frame.grid_rowconfigure(0, weight=1)

        canvas = tk.Canvas(list_frame, bg=COLORS["input"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=canvas.yview, style="SqlConsole.Vertical.TScrollbar")
        content = tk.Frame(canvas, bg=COLORS["input"])
        canvas_window = canvas.create_window((0, 0), window=content, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")
        content.bind("<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda event: canvas.itemconfigure(canvas_window, width=event.width))

        selected_vars: dict[str, tk.BooleanVar] = {}
        saved_databases = self._config_data.get("copy_databases", [])
        saved_set = {str(item) for item in saved_databases} if isinstance(saved_databases, list) else set()
        for database in self.databases:
            default_selected = database in saved_set if saved_set else database not in SYSTEM_DATABASES
            var = tk.BooleanVar(value=default_selected)
            selected_vars[database] = var
            tk.Checkbutton(
                content,
                text=f"{database} ({len(self.tables_by_database.get(database, []))})",
                variable=var,
                bg=COLORS["input"],
                fg=COLORS["text"],
                selectcolor=COLORS["panel_soft"],
                activebackground=COLORS["input"],
                activeforeground=COLORS["text"],
                anchor="w",
                font=("Arial", 11),
            ).pack(fill=tk.X, padx=10, pady=4)

        footer = tk.Frame(modal, bg=COLORS["panel"])
        footer.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 16))
        footer.grid_columnconfigure(0, weight=1)
        self._button(footer, "Cancelar", modal.destroy, 0, 0, bg=COLORS["panel_soft"])
        self._button(
            footer,
            "Aceptar",
            lambda: self._copy_selected_databases(modal, [db for db, var in selected_vars.items() if var.get()]),
            0,
            1,
            bg=COLORS["accent"],
            fg="#061c13",
            padx=(10, 0),
        )

    def _copy_selected_databases(self, modal: tk.Toplevel, databases: list[str]) -> None:
        if not databases:
            messagebox.showwarning("Copiar todo", "Selecciona al menos una base de datos.")
            return
        self._config_data["copy_databases"] = databases
        self._save_config_now()
        modal.destroy()

        def work() -> str:
            return self._build_schema_export(databases)

        def done(text: str) -> None:
            self.clipboard_clear()
            self.clipboard_append(text)
            self.status_var.set(f"Estructura copiada al portapapeles: {len(databases)} bases.")
            messagebox.showinfo("Copiar todo", "La estructura se ha copiado al portapapeles sin datos.")

        self._run_worker("Preparando estructura para el portapapeles...", work, done)

    def _build_schema_export(self, databases: list[str]) -> str:
        safe_databases = [db for db in databases if IDENT_RE.fullmatch(db)]
        if not safe_databases:
            raise ValueError("No hay bases de datos validas para exportar.")
        conn: pymysql.connections.Connection | None = None
        temp_pem: str | None = None
        try:
            conn, temp_pem = self._connect(None)
            placeholders = ", ".join(["%s"] * len(safe_databases))
            with conn.cursor() as cursor:
                cursor.execute(
                    f"""
                    SELECT
                        TABLE_SCHEMA,
                        TABLE_NAME,
                        TABLE_TYPE,
                        ENGINE,
                        TABLE_COLLATION,
                        TABLE_COMMENT
                    FROM information_schema.TABLES
                    WHERE TABLE_SCHEMA IN ({placeholders})
                      AND TABLE_TYPE = 'BASE TABLE'
                    ORDER BY TABLE_SCHEMA, TABLE_NAME
                    """,
                    tuple(safe_databases),
                )
                tables = list(cursor.fetchall())

                cursor.execute(
                    f"""
                    SELECT
                        TABLE_SCHEMA,
                        TABLE_NAME,
                        ORDINAL_POSITION,
                        COLUMN_NAME,
                        COLUMN_TYPE,
                        IS_NULLABLE,
                        COLUMN_DEFAULT,
                        EXTRA,
                        COLUMN_KEY,
                        COLUMN_COMMENT
                    FROM information_schema.COLUMNS
                    WHERE TABLE_SCHEMA IN ({placeholders})
                    ORDER BY TABLE_SCHEMA, TABLE_NAME, ORDINAL_POSITION
                    """,
                    tuple(safe_databases),
                )
                columns = list(cursor.fetchall())

                cursor.execute(
                    f"""
                    SELECT
                        TABLE_SCHEMA,
                        TABLE_NAME,
                        INDEX_NAME,
                        NON_UNIQUE,
                        SEQ_IN_INDEX,
                        COLUMN_NAME
                    FROM information_schema.STATISTICS
                    WHERE TABLE_SCHEMA IN ({placeholders})
                    ORDER BY TABLE_SCHEMA, TABLE_NAME, INDEX_NAME, SEQ_IN_INDEX
                    """,
                    tuple(safe_databases),
                )
                indexes = list(cursor.fetchall())

                cursor.execute(
                    f"""
                    SELECT
                        TABLE_SCHEMA,
                        TABLE_NAME,
                        CONSTRAINT_NAME,
                        COLUMN_NAME,
                        REFERENCED_TABLE_SCHEMA,
                        REFERENCED_TABLE_NAME,
                        REFERENCED_COLUMN_NAME,
                        ORDINAL_POSITION
                    FROM information_schema.KEY_COLUMN_USAGE
                    WHERE TABLE_SCHEMA IN ({placeholders})
                      AND REFERENCED_TABLE_NAME IS NOT NULL
                    ORDER BY TABLE_SCHEMA, TABLE_NAME, CONSTRAINT_NAME, ORDINAL_POSITION
                    """,
                    tuple(safe_databases),
                )
                foreign_keys = list(cursor.fetchall())
            return self._format_schema_export(safe_databases, tables, columns, indexes, foreign_keys)
        finally:
            close_connection(conn, temp_pem)

    def _format_schema_export(
        self,
        databases: list[str],
        tables: list[dict[str, Any]],
        columns: list[dict[str, Any]],
        indexes: list[dict[str, Any]],
        foreign_keys: list[dict[str, Any]],
    ) -> str:
        tables_by_schema: dict[str, list[dict[str, Any]]] = {db: [] for db in databases}
        columns_by_table: dict[tuple[str, str], list[dict[str, Any]]] = {}
        indexes_by_table: dict[tuple[str, str], dict[str, list[dict[str, Any]]]] = {}
        fks_by_table: dict[tuple[str, str], dict[str, list[dict[str, Any]]]] = {}

        for table in tables:
            schema = str(table["TABLE_SCHEMA"])
            tables_by_schema.setdefault(schema, []).append(table)
        for column in columns:
            key = (str(column["TABLE_SCHEMA"]), str(column["TABLE_NAME"]))
            columns_by_table.setdefault(key, []).append(column)
        for index in indexes:
            key = (str(index["TABLE_SCHEMA"]), str(index["TABLE_NAME"]))
            indexes_by_table.setdefault(key, {}).setdefault(str(index["INDEX_NAME"]), []).append(index)
        for fk in foreign_keys:
            key = (str(fk["TABLE_SCHEMA"]), str(fk["TABLE_NAME"]))
            fks_by_table.setdefault(key, {}).setdefault(str(fk["CONSTRAINT_NAME"]), []).append(fk)

        lines: list[str] = [
            "ESTRUCTURA MYSQL (sin datos)",
            "Incluye bases, tablas, columnas, claves primarias, indices y claves foraneas.",
            "",
        ]
        for database in databases:
            lines.append(f"BASE DE DATOS: {database}")
            db_tables = tables_by_schema.get(database, [])
            if not db_tables:
                lines.append("  (sin tablas)")
                lines.append("")
                continue
            for table in db_tables:
                table_name = str(table["TABLE_NAME"])
                key = (database, table_name)
                lines.append(f"  TABLA: {table_name}")
                lines.append(f"    Tipo: {table.get('TABLE_TYPE') or ''}")
                if table.get("ENGINE"):
                    lines.append(f"    Motor: {table.get('ENGINE')}")
                if table.get("TABLE_COLLATION"):
                    lines.append(f"    Collation: {table.get('TABLE_COLLATION')}")
                if table.get("TABLE_COMMENT"):
                    lines.append(f"    Comentario: {table.get('TABLE_COMMENT')}")
                lines.append("    Columnas:")
                for column in columns_by_table.get(key, []):
                    default = column.get("COLUMN_DEFAULT")
                    parts = [
                        f"{column['COLUMN_NAME']} {column['COLUMN_TYPE']}",
                        "NULL" if column.get("IS_NULLABLE") == "YES" else "NOT NULL",
                    ]
                    if default is not None:
                        parts.append(f"DEFAULT {default!r}")
                    if column.get("EXTRA"):
                        parts.append(str(column["EXTRA"]))
                    if column.get("COLUMN_KEY"):
                        parts.append(f"KEY {column['COLUMN_KEY']}")
                    if column.get("COLUMN_COMMENT"):
                        parts.append(f"COMMENT {column['COLUMN_COMMENT']!r}")
                    lines.append(f"      - {' | '.join(parts)}")
                table_indexes = indexes_by_table.get(key, {})
                if table_indexes:
                    lines.append("    Indices:")
                    for index_name, rows in table_indexes.items():
                        rows_sorted = sorted(rows, key=lambda item: int(item["SEQ_IN_INDEX"] or 0))
                        unique_label = "UNIQUE" if str(rows_sorted[0].get("NON_UNIQUE")) == "0" else "INDEX"
                        columns_text = ", ".join(str(item["COLUMN_NAME"]) for item in rows_sorted)
                        lines.append(f"      - {index_name}: {unique_label} ({columns_text})")
                table_fks = fks_by_table.get(key, {})
                if table_fks:
                    lines.append("    Claves foraneas:")
                    for fk_name, rows in table_fks.items():
                        rows_sorted = sorted(rows, key=lambda item: int(item["ORDINAL_POSITION"] or 0))
                        local_cols = ", ".join(str(item["COLUMN_NAME"]) for item in rows_sorted)
                        first = rows_sorted[0]
                        ref_cols = ", ".join(str(item["REFERENCED_COLUMN_NAME"]) for item in rows_sorted)
                        lines.append(
                            "      - "
                            f"{fk_name}: ({local_cols}) -> "
                            f"{first['REFERENCED_TABLE_SCHEMA']}.{first['REFERENCED_TABLE_NAME']} ({ref_cols})"
                        )
                lines.append("")
            lines.append("")
        return "\n".join(lines).rstrip() + "\n"


def create_sql_database_console(parent: tk.Widget, _view: Any = None, env_path_var: tk.StringVar | None = None) -> tk.Frame:
    config_key = str(getattr(_view, "key", "") or "consola_sql_bbdd")
    frame = SqlDatabaseConsoleFrame(parent, env_path_var, config_key=config_key)
    frame.grid(row=0, column=0, sticky="nsew")
    return frame


def main() -> None:
    root = tk.Tk()
    root.title("Consola SQL BBDD")
    root.geometry("1280x820")
    env_var = tk.StringVar(value=os.environ.get("HIDRASMART_ENV_PATH", ""))
    frame = SqlDatabaseConsoleFrame(root, env_var)
    frame.pack(fill=tk.BOTH, expand=True)
    root.mainloop()


if __name__ == "__main__":
    main()
