#!/usr/bin/env python3
"""Visor Tkinter de triggers MySQL por base de datos y tabla."""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from argparse import ArgumentParser
from dataclasses import dataclass
from tkinter import messagebox, ttk
from typing import Any, Callable

import pymysql

try:
    from addons.global_python_scripts.consultas.visor_bbdd_relacional import (
        IDENT_RE,
        close_connection,
        connect_mysql,
        load_connection_env,
        q_table,
    )
except Exception:  # pragma: no cover - permite ejecutar este archivo directamente
    from visor_bbdd_relacional import (  # type: ignore[no-redef]
        IDENT_RE,
        close_connection,
        connect_mysql,
        load_connection_env,
        q_table,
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
    "border_soft": "#1d2d43",
    "text": "#f3f7fb",
    "muted": "#a8b5c6",
    "accent": "#35c28f",
    "accent_hover": "#42d6a2",
    "accent_soft": "#12382f",
    "input": "#08111d",
}
SYSTEM_DATABASES = {"information_schema", "mysql", "performance_schema", "sys"}


@dataclass(frozen=True)
class TableRef:
    schema: str
    table: str


@dataclass(frozen=True)
class TriggerInfo:
    schema: str
    name: str
    table_schema: str
    table_name: str
    timing: str
    event: str
    statement: str
    created: str
    sql_mode: str
    definer: str
    create_sql: str


class DatabaseTriggerViewerFrame(tk.Frame):
    def __init__(
        self,
        parent: tk.Widget,
        env_path_var: tk.StringVar | None = None,
        config_key: str = "visor_triggers_bbdd",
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
        self.current_ref: TableRef | None = None
        self.triggers: list[TriggerInfo] = []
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
        style.configure(
            "TriggerViewer.Treeview",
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
            "TriggerViewer.Treeview.Heading",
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
            "TriggerViewer.Treeview",
            background=[("selected", COLORS["accent_soft"])],
            foreground=[("selected", COLORS["text"])],
        )
        style.configure(
            "TriggerViewer.Vertical.TScrollbar",
            background=COLORS["panel_soft"],
            troughcolor=COLORS["input"],
            bordercolor=COLORS["border_soft"],
            arrowcolor=COLORS["muted"],
        )
        style.configure(
            "TriggerViewer.Horizontal.TScrollbar",
            background=COLORS["panel_soft"],
            troughcolor=COLORS["input"],
            bordercolor=COLORS["border_soft"],
            arrowcolor=COLORS["muted"],
        )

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
        self.db_tree = ttk.Treeview(tree_box, show="tree", style="TriggerViewer.Treeview")
        tree_scroll = ttk.Scrollbar(
            tree_box,
            orient=tk.VERTICAL,
            command=self.db_tree.yview,
            style="TriggerViewer.Vertical.TScrollbar",
        )
        self.db_tree.configure(yscrollcommand=tree_scroll.set)
        self.db_tree.grid(row=0, column=0, sticky="nsew")
        tree_scroll.grid(row=0, column=1, sticky="ns")
        self.db_tree.bind("<<TreeviewSelect>>", self._on_tree_select)

        self._button(left, "Recargar", self.connect_and_load_tree, 2, 0, bg=COLORS["panel_soft"], pady=(12, 0))

        right = tk.Frame(self, bg=COLORS["bg"])
        right.grid(row=0, column=1, sticky="nsew")
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        header = tk.Frame(right, bg=COLORS["panel"], padx=14, pady=14)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)
        self.title_var = tk.StringVar(value="Selecciona una tabla")
        tk.Label(header, textvariable=self.title_var, bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 16, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        self.meta_var = tk.StringVar(value="Se mostraran los triggers asociados a la tabla seleccionada.")
        tk.Label(header, textvariable=self.meta_var, bg=COLORS["panel"], fg=COLORS["muted"], font=("Arial", 11)).grid(
            row=1, column=0, sticky="w", pady=(4, 0)
        )

        body = tk.Frame(right, bg=COLORS["panel"], padx=14, pady=14)
        body.grid(row=1, column=0, sticky="nsew", pady=(14, 0))
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(1, weight=1)
        body.grid_rowconfigure(3, weight=3)

        tk.Label(body, text="Triggers", bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 14, "bold")).grid(
            row=0, column=0, sticky="w", pady=(0, 8)
        )
        trigger_box = tk.Frame(body, bg=COLORS["panel"])
        trigger_box.grid(row=1, column=0, sticky="nsew")
        trigger_box.grid_columnconfigure(0, weight=1)
        trigger_box.grid_rowconfigure(0, weight=1)
        self.trigger_table = ttk.Treeview(
            trigger_box,
            columns=("name", "timing", "event", "created", "definer"),
            show="headings",
            style="TriggerViewer.Treeview",
            height=7,
        )
        for column, label, width in (
            ("name", "Trigger", 220),
            ("timing", "Timing", 90),
            ("event", "Evento", 90),
            ("created", "Creado", 160),
            ("definer", "Definer", 180),
        ):
            self.trigger_table.heading(column, text=label)
            self.trigger_table.column(column, width=width, minwidth=70, stretch=True, anchor="w")
        trigger_y = ttk.Scrollbar(
            trigger_box,
            orient=tk.VERTICAL,
            command=self.trigger_table.yview,
            style="TriggerViewer.Vertical.TScrollbar",
        )
        trigger_x = ttk.Scrollbar(
            trigger_box,
            orient=tk.HORIZONTAL,
            command=self.trigger_table.xview,
            style="TriggerViewer.Horizontal.TScrollbar",
        )
        self.trigger_table.configure(yscrollcommand=trigger_y.set, xscrollcommand=trigger_x.set)
        self.trigger_table.grid(row=0, column=0, sticky="nsew")
        trigger_y.grid(row=0, column=1, sticky="ns")
        trigger_x.grid(row=1, column=0, sticky="ew")
        self.trigger_table.bind("<<TreeviewSelect>>", self._on_trigger_select)

        code_header = tk.Frame(body, bg=COLORS["panel"])
        code_header.grid(row=2, column=0, sticky="ew", pady=(14, 8))
        code_header.grid_columnconfigure(0, weight=1)
        tk.Label(code_header, text="Codigo del trigger", bg=COLORS["panel"], fg=COLORS["text"], font=("Arial", 14, "bold")).grid(
            row=0, column=0, sticky="w"
        )
        self._button(code_header, "Copiar codigo", self.copy_selected_trigger_code, 0, 1, bg=COLORS["accent"], fg="#061c13")

        code_box = tk.Frame(body, bg=COLORS["input"], highlightthickness=1, highlightbackground=COLORS["border_soft"])
        code_box.grid(row=3, column=0, sticky="nsew")
        code_box.grid_columnconfigure(0, weight=1)
        code_box.grid_rowconfigure(0, weight=1)
        self.code_text = tk.Text(
            code_box,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
            wrap=tk.NONE,
            font=("Menlo", 12),
        )
        code_y = ttk.Scrollbar(code_box, orient=tk.VERTICAL, command=self.code_text.yview, style="TriggerViewer.Vertical.TScrollbar")
        code_x = ttk.Scrollbar(code_box, orient=tk.HORIZONTAL, command=self.code_text.xview, style="TriggerViewer.Horizontal.TScrollbar")
        self.code_text.configure(yscrollcommand=code_y.set, xscrollcommand=code_x.set)
        self.code_text.grid(row=0, column=0, sticky="nsew", padx=10, pady=8)
        code_y.grid(row=0, column=1, sticky="ns")
        code_x.grid(row=1, column=0, sticky="ew")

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
        button.grid(row=row, column=column, sticky="ew", pady=pady)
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

    def _save_config_now(self) -> None:
        if set_view_config is None:
            return
        if self._save_config_job is not None:
            try:
                self.after_cancel(self._save_config_job)
            except tk.TclError:
                pass
            self._save_config_job = None
        selected = ""
        if self.current_ref is not None:
            selected = f"{self.current_ref.schema}.{self.current_ref.table}"
        self._config_data.update(
            {
                "selected_table": selected,
                "selected_trigger": self._selected_trigger_name(),
            }
        )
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
            self._render_tree()
            total_tables = sum(len(items) for items in self.tables_by_database.values())
            self.status_var.set(f"{len(self.databases)} bases y {total_tables} tablas cargadas.")
            self._restore_selected_table()

        self._run_worker("Cargando bases de datos y tablas...", work, done)

    def _render_tree(self) -> None:
        self.db_tree.delete(*self.db_tree.get_children())
        for database in self.databases:
            tables = self.tables_by_database.get(database, [])
            db_iid = f"db:{database}"
            self.db_tree.insert("", tk.END, iid=db_iid, text=f"{database} ({len(tables)})", open=False, values=(database, ""))
            for table in tables:
                self.db_tree.insert(db_iid, tk.END, iid=f"table:{database}.{table}", text=table, values=(database, table))

    def _restore_selected_table(self) -> None:
        selected = str(self._config_data.get("selected_table") or "").strip()
        if "." not in selected:
            return
        schema, table = selected.split(".", 1)
        iid = f"table:{schema}.{table}"
        if self.db_tree.exists(iid):
            self.db_tree.selection_set(iid)
            self.db_tree.see(iid)
            parent = self.db_tree.parent(iid)
            if parent:
                self.db_tree.item(parent, open=True)
            self.load_triggers_for_table(TableRef(schema, table))

    def _selected_tree_ref(self) -> TableRef | None:
        selected = self.db_tree.selection()
        if not selected:
            return None
        values = self.db_tree.item(selected[0], "values")
        if not values or len(values) < 2:
            return None
        schema = str(values[0])
        table = str(values[1])
        if not table:
            return None
        return TableRef(schema, table)

    def _on_tree_select(self, _event: tk.Event) -> None:
        ref = self._selected_tree_ref()
        if ref is not None:
            self.load_triggers_for_table(ref)

    def load_triggers_for_table(self, ref: TableRef) -> None:
        self.current_ref = ref
        self.title_var.set(f"{ref.schema}.{ref.table}")
        self.meta_var.set("Cargando triggers de la tabla...")
        self.trigger_table.delete(*self.trigger_table.get_children())
        self._set_code("")
        self._notify_config_changed()

        def work() -> list[TriggerInfo]:
            conn: pymysql.connections.Connection | None = None
            temp_pem: str | None = None
            try:
                conn, temp_pem = self._connect(ref.schema)
                with conn.cursor() as cursor:
                    cursor.execute(
                        """
                        SELECT
                            TRIGGER_SCHEMA,
                            TRIGGER_NAME,
                            EVENT_OBJECT_SCHEMA,
                            EVENT_OBJECT_TABLE,
                            ACTION_TIMING,
                            EVENT_MANIPULATION,
                            ACTION_STATEMENT,
                            COALESCE(CREATED, '') AS CREATED,
                            SQL_MODE,
                            DEFINER
                        FROM information_schema.TRIGGERS
                        WHERE EVENT_OBJECT_SCHEMA = %s
                          AND EVENT_OBJECT_TABLE = %s
                        ORDER BY EVENT_MANIPULATION, ACTION_TIMING, TRIGGER_NAME
                        """,
                        (ref.schema, ref.table),
                    )
                    rows = list(cursor.fetchall())
                    triggers: list[TriggerInfo] = []
                    for row in rows:
                        name = str(row["TRIGGER_NAME"])
                        create_sql = self._show_create_trigger(cursor, str(row["TRIGGER_SCHEMA"]), name)
                        if not create_sql:
                            create_sql = self._format_trigger_from_information_schema(row)
                        triggers.append(
                            TriggerInfo(
                                schema=str(row["TRIGGER_SCHEMA"]),
                                name=name,
                                table_schema=str(row["EVENT_OBJECT_SCHEMA"]),
                                table_name=str(row["EVENT_OBJECT_TABLE"]),
                                timing=str(row["ACTION_TIMING"]),
                                event=str(row["EVENT_MANIPULATION"]),
                                statement=str(row["ACTION_STATEMENT"] or ""),
                                created=str(row["CREATED"] or ""),
                                sql_mode=str(row["SQL_MODE"] or ""),
                                definer=str(row["DEFINER"] or ""),
                                create_sql=create_sql,
                            )
                        )
                    return triggers
            finally:
                close_connection(conn, temp_pem)

        def done(triggers: list[TriggerInfo]) -> None:
            self.triggers = triggers
            self._render_triggers()
            count = len(triggers)
            self.meta_var.set(f"{count} trigger(s) encontrados para la tabla seleccionada.")
            self.status_var.set(f"Triggers cargados: {count}.")

        self._run_worker(f"Cargando triggers de {ref.schema}.{ref.table}...", work, done)

    def _show_create_trigger(self, cursor: pymysql.cursors.DictCursor, schema: str, trigger: str) -> str:
        try:
            cursor.execute(f"SHOW CREATE TRIGGER {q_table(schema, trigger)}")
            row = cursor.fetchone()
            if not row:
                return ""
            for key in ("SQL Original Statement", "Create Trigger"):
                value = row.get(key)
                if value:
                    return str(value).strip()
        except Exception:
            return ""
        return ""

    def _format_trigger_from_information_schema(self, row: dict[str, Any]) -> str:
        return "\n".join(
            [
                f"-- Trigger: {row.get('TRIGGER_SCHEMA')}.{row.get('TRIGGER_NAME')}",
                f"-- Tabla: {row.get('EVENT_OBJECT_SCHEMA')}.{row.get('EVENT_OBJECT_TABLE')}",
                f"-- Momento/evento: {row.get('ACTION_TIMING')} {row.get('EVENT_MANIPULATION')}",
                f"-- Definer: {row.get('DEFINER') or ''}",
                "",
                str(row.get("ACTION_STATEMENT") or "").strip(),
            ]
        ).strip()

    def _render_triggers(self) -> None:
        self.trigger_table.delete(*self.trigger_table.get_children())
        for index, trigger in enumerate(self.triggers):
            self.trigger_table.insert(
                "",
                tk.END,
                iid=str(index),
                values=(trigger.name, trigger.timing, trigger.event, trigger.created, trigger.definer),
            )
        if self.triggers:
            selected_iid = self._saved_trigger_iid()
            self.trigger_table.selection_set(selected_iid)
            self.trigger_table.focus(selected_iid)
            self.trigger_table.see(selected_iid)
            self._show_trigger_code(self.triggers[int(selected_iid)])
        else:
            self._set_code("-- La tabla seleccionada no tiene triggers.")

    def _on_trigger_select(self, _event: tk.Event) -> None:
        selected = self.trigger_table.selection()
        if not selected:
            return
        try:
            trigger = self.triggers[int(selected[0])]
        except (ValueError, IndexError):
            return
        self._show_trigger_code(trigger)
        self._notify_config_changed()

    def _selected_trigger_name(self) -> str:
        selected = self.trigger_table.selection()
        if not selected:
            return ""
        try:
            return self.triggers[int(selected[0])].name
        except (ValueError, IndexError):
            return ""

    def _saved_trigger_iid(self) -> str:
        saved_name = str(self._config_data.get("selected_trigger") or "").strip()
        if saved_name:
            for index, trigger in enumerate(self.triggers):
                if trigger.name == saved_name:
                    return str(index)
        return "0"

    def _show_trigger_code(self, trigger: TriggerInfo) -> None:
        header = "\n".join(
            [
                f"-- Trigger: {trigger.schema}.{trigger.name}",
                f"-- Tabla: {trigger.table_schema}.{trigger.table_name}",
                f"-- Momento/evento: {trigger.timing} {trigger.event}",
                f"-- Creado: {trigger.created}",
                f"-- Definer: {trigger.definer}",
                f"-- SQL_MODE: {trigger.sql_mode}",
                "",
            ]
        )
        self._set_code(header + trigger.create_sql)

    def _set_code(self, text: str) -> None:
        self.code_text.configure(state=tk.NORMAL)
        self.code_text.delete("1.0", tk.END)
        if text:
            self.code_text.insert("1.0", text)
        self.code_text.configure(state=tk.DISABLED)

    def copy_selected_trigger_code(self) -> None:
        text = self.code_text.get("1.0", tk.END).strip()
        if not text:
            messagebox.showwarning("Copiar codigo", "No hay codigo de trigger para copiar.")
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self.status_var.set("Codigo del trigger copiado al portapapeles.")


def create_database_trigger_viewer(
    parent: tk.Widget,
    _view: Any | None = None,
    env_path_var: tk.StringVar | None = None,
) -> DatabaseTriggerViewerFrame:
    config_key = str(getattr(_view, "key", "") or "visor_triggers_bbdd")
    frame = DatabaseTriggerViewerFrame(parent, env_path_var=env_path_var, config_key=config_key)
    frame.pack(fill=tk.BOTH, expand=True)
    return frame


def parse_args() -> Any:
    parser = ArgumentParser(description="Visor de triggers MySQL por base de datos y tabla.")
    parser.add_argument("--env", default=os.environ.get("HIDRASMART_ENV_PATH", ""), help="Ruta del archivo .env de conexion.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    root = tk.Tk()
    root.title("Visor triggers BBDD")
    root.geometry("1280x760")
    env_var = tk.StringVar(value=str(args.env or ""))
    create_database_trigger_viewer(root, env_path_var=env_var)
    root.mainloop()


if __name__ == "__main__":
    main()
