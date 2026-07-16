#!/usr/bin/env python3
"""Consulta hojas Excel con SQL SELECT usando SQLite en memoria."""

from __future__ import annotations

import re
import sqlite3
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import pandas as pd
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "Falta la libreria pandas. Instala dependencias con:\n"
        "python3 -m pip install pandas openpyxl"
    ) from exc


MAX_RENDER_ROWS = 5000
DEFAULT_LIMIT = 200


@dataclass(frozen=True)
class SheetTable:
    sheet_name: str
    table_name: str
    rows: int
    columns: int


def deduplicate_columns(columns: list[object]) -> list[str]:
    seen: dict[str, int] = {}
    result: list[str] = []
    for idx, raw_column in enumerate(columns):
        column = str(raw_column).strip() or f"Columna {idx + 1}"
        count = seen.get(column, 0)
        seen[column] = count + 1
        result.append(column if count == 0 else f"{column}_{count + 1}")
    return result


def sqlite_identifier(value: str) -> str:
    text = unicodedata.normalize("NFKD", value)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[^0-9A-Za-z_]+", "_", text).strip("_").lower()
    if not text:
        text = "hoja"
    if text[0].isdigit():
        text = f"hoja_{text}"
    return text


def sql_quote_identifier(value: str) -> str:
    return f'"{value.replace("\"", "\"\"")}"'


def unique_identifier(base: str, used: set[str]) -> str:
    candidate = base
    suffix = 2
    while candidate in used:
        candidate = f"{base}_{suffix}"
        suffix += 1
    used.add(candidate)
    return candidate


def is_readonly_query(sql: str) -> bool:
    stripped = sql.strip()
    if not stripped:
        return False
    first_token = stripped.split(None, 1)[0].lower()
    if first_token not in {"select", "with"}:
        return False
    blocked_tokens = r"\b(insert|update|delete|drop|alter|create|replace|pragma|attach|detach|vacuum)\b"
    return re.search(blocked_tokens, stripped, flags=re.IGNORECASE) is None


def dataframe_for_sql(dataframe: "pd.DataFrame") -> "pd.DataFrame":
    cleaned = dataframe.copy()
    cleaned.columns = deduplicate_columns(list(cleaned.columns))
    return cleaned.where(pd.notna(cleaned), None)


def dataframe_to_clipboard(dataframe: "pd.DataFrame") -> str:
    if dataframe.empty and len(dataframe.columns) == 0:
        return ""
    return dataframe.to_csv(sep="\t", index=False, lineterminator="\n")


def load_excel_workbook(path: Path) -> tuple[sqlite3.Connection, list[SheetTable]]:
    excel_file = pd.ExcelFile(path)
    sheets = excel_file.sheet_names
    frames = pd.read_excel(excel_file, sheet_name=None, dtype=object)

    connection = sqlite3.connect(":memory:")
    used_names: set[str] = set()
    tables: list[SheetTable] = []

    try:
        for sheet_name in sheets:
            dataframe = dataframe_for_sql(frames[sheet_name])
            table_name = unique_identifier(sqlite_identifier(str(sheet_name)), used_names)
            dataframe.to_sql(table_name, connection, index=False, if_exists="replace")
            tables.append(
                SheetTable(
                    sheet_name=str(sheet_name),
                    table_name=table_name,
                    rows=len(dataframe),
                    columns=len(dataframe.columns),
                )
            )
    except Exception:
        connection.close()
        raise

    return connection, tables


class ExcelSqlFrame(tk.Frame):
    """Panel Tkinter para consultar hojas Excel como tablas SQL."""

    def __init__(self, parent: tk.Widget) -> None:
        super().__init__(parent)

        self.excel_path: Path | None = None
        self.connection: sqlite3.Connection | None = None
        self.tables: list[SheetTable] = []
        self.result_dataframe: pd.DataFrame | None = None
        self._config_change_callback: Callable[[dict[str, Any]], None] | None = None
        self._loading_config = False

        self.file_var = tk.StringVar(value="Ningun Excel cargado")
        self.sheet_var = tk.StringVar()
        self.sheets_sql_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Carga un Excel para consultar sus hojas con SQL.")

        self._build_ui()
        self.sheet_var.trace_add("write", lambda *_args: self._on_sheet_changed())

    def _build_ui(self) -> None:
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")
        top.grid_columnconfigure(1, weight=1)

        ttk.Button(top, text="Cargar Excel", command=self.select_excel).grid(row=0, column=0, padx=(0, 8), pady=4)
        ttk.Label(top, textvariable=self.file_var).grid(row=0, column=1, columnspan=5, sticky="ew", pady=4)

        ttk.Label(top, text="Hoja activa").grid(row=1, column=0, sticky="w", pady=4)
        self.sheet_combo = ttk.Combobox(top, textvariable=self.sheet_var, state="readonly", width=32)
        self.sheet_combo.grid(row=1, column=1, padx=(0, 8), sticky="w", pady=4)
        ttk.Button(top, text="Consulta base", command=self.use_selected_sheet_query).grid(
            row=1, column=2, padx=(0, 8), pady=4
        )
        ttk.Button(top, text="Ejecutar SELECT", command=self.execute_query).grid(row=1, column=3, padx=(0, 8), pady=4)
        ttk.Button(top, text="Copiar resultado", command=self.copy_result).grid(row=1, column=4, padx=(0, 8), pady=4)
        ttk.Button(top, text="Exportar CSV", command=self.export_result).grid(row=1, column=5, pady=4)

        main = ttk.PanedWindow(self, orient=tk.VERTICAL)
        main.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        query_frame = ttk.Frame(main, padding=(0, 0, 0, 8))
        query_frame.grid_columnconfigure(0, weight=1)
        query_frame.grid_rowconfigure(1, weight=1)
        main.add(query_frame, weight=1)

        ttk.Label(query_frame, text="SQL").grid(row=0, column=0, sticky="w", pady=(0, 4))
        self.query_text = tk.Text(query_frame, height=7, wrap="none", undo=True)
        self.query_text.grid(row=1, column=0, sticky="nsew")
        self.query_text.bind("<Control-Return>", lambda _event: self.execute_query())
        self.query_text.bind("<KeyRelease>", lambda _event: self._notify_config_changed())

        query_scroll_y = ttk.Scrollbar(query_frame, orient="vertical", command=self.query_text.yview)
        query_scroll_x = ttk.Scrollbar(query_frame, orient="horizontal", command=self.query_text.xview)
        self.query_text.configure(yscrollcommand=query_scroll_y.set, xscrollcommand=query_scroll_x.set)
        query_scroll_y.grid(row=1, column=1, sticky="ns")
        query_scroll_x.grid(row=2, column=0, sticky="ew")

        sheets_frame = ttk.Frame(main, padding=(0, 0, 0, 8))
        sheets_frame.grid_columnconfigure(0, weight=1)
        main.add(sheets_frame, weight=0)

        ttk.Label(
            sheets_frame,
            text="Hojas cargadas",
            font=("Arial", 9),
            foreground="#9eb0c6",
        ).grid(row=0, column=0, sticky="w", pady=(0, 3))
        sheets_entry = ttk.Entry(sheets_frame, textvariable=self.sheets_sql_var, state="readonly")
        sheets_entry.grid(row=1, column=0, sticky="ew")

        result_frame = ttk.Frame(main)
        result_frame.grid_rowconfigure(1, weight=1)
        result_frame.grid_columnconfigure(0, weight=1)
        main.add(result_frame, weight=5)

        ttk.Label(result_frame, text="Resultado").grid(row=0, column=0, sticky="w", pady=(0, 4))
        self.result_tree = ttk.Treeview(result_frame, show="headings")
        self.result_tree.grid(row=1, column=0, sticky="nsew")

        result_scroll_y = ttk.Scrollbar(result_frame, orient="vertical", command=self.result_tree.yview)
        result_scroll_x = ttk.Scrollbar(result_frame, orient="horizontal", command=self.result_tree.xview)
        self.result_tree.configure(yscrollcommand=result_scroll_y.set, xscrollcommand=result_scroll_x.set)
        result_scroll_y.grid(row=1, column=1, sticky="ns")
        result_scroll_x.grid(row=2, column=0, sticky="ew")

        bottom = ttk.Frame(self, padding=(10, 0, 10, 8))
        bottom.pack(fill="x")
        ttk.Label(bottom, textvariable=self.status_var).pack(side="left", fill="x", expand=True)

    def select_excel(self) -> None:
        path_str = filedialog.askopenfilename(
            title="Seleccionar Excel",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos los archivos", "*.*")],
        )
        if not path_str:
            return
        self._open_excel_path(Path(path_str), show_errors=True)

    def _open_excel_path(self, path: Path, *, preferred_sheet: str | None = None, show_errors: bool = False) -> bool:
        try:
            connection, tables = load_excel_workbook(path)
        except Exception as exc:
            if show_errors:
                messagebox.showerror("Error leyendo Excel", f"No se pudo abrir el Excel:\n{exc}")
            else:
                self.status_var.set(f"No se pudo restaurar el Excel anterior: {exc}")
            return False

        if self.connection is not None:
            self.connection.close()

        self.excel_path = path
        self.connection = connection
        self.tables = tables
        self.file_var.set(str(path))
        self.sheet_combo.configure(values=[table.sheet_name for table in tables])
        if tables:
            selected_sheet = preferred_sheet if preferred_sheet in [table.sheet_name for table in tables] else tables[0].sheet_name
            self.sheet_var.set(selected_sheet)
            self.use_selected_sheet_query()
        self._refresh_sheets_text()
        self._clear_result()
        self.status_var.set(f"Excel cargado: {len(tables)} hojas. Primera hoja seleccionada por defecto.")
        self._notify_config_changed()
        return True

    def _refresh_sheets_text(self) -> None:
        self.sheets_sql_var.set(", ".join(sql_quote_identifier(table.table_name) for table in self.tables))

    def _on_sheet_changed(self) -> None:
        if not self._loading_config:
            self._notify_config_changed()

    def selected_table(self) -> SheetTable | None:
        selected_sheet = self.sheet_var.get()
        for table in self.tables:
            if table.sheet_name == selected_sheet:
                return table
        return self.tables[0] if self.tables else None

    def use_selected_sheet_query(self) -> None:
        table = self.selected_table()
        if table is None:
            return
        self._set_query(f'SELECT *\nFROM "{table.table_name}"\nLIMIT {DEFAULT_LIMIT};')

    def _set_query(self, sql: str) -> None:
        self.query_text.delete("1.0", tk.END)
        self.query_text.insert("1.0", sql)
        self._notify_config_changed()

    def execute_query(self) -> str:
        if self.connection is None:
            messagebox.showwarning("Aviso", "Primero selecciona un Excel.")
            return "break"

        sql = self.current_query()
        if not is_readonly_query(sql):
            messagebox.showwarning("SQL no permitido", "Solo se permiten consultas SELECT o WITH.")
            return "break"

        try:
            result = pd.read_sql_query(sql, self.connection)
        except Exception as exc:
            messagebox.showerror("Error SQL", f"No se pudo ejecutar la consulta:\n{exc}")
            return "break"

        self.result_dataframe = result
        self._show_result(result)
        rendered_note = "" if len(result) <= MAX_RENDER_ROWS else f" (mostrando primeras {MAX_RENDER_ROWS})"
        self.status_var.set(f"Consulta ejecutada: {len(result)} filas, {len(result.columns)} columnas{rendered_note}.")
        self._notify_config_changed()
        return "break"

    def _show_result(self, dataframe: "pd.DataFrame") -> None:
        self.result_tree.delete(*self.result_tree.get_children())
        columns = [str(column) for column in dataframe.columns]
        self.result_tree["columns"] = columns
        for column in columns:
            width = min(max(len(column) * 10, 110), 280)
            self.result_tree.heading(column, text=column)
            self.result_tree.column(column, width=width, anchor="w", minwidth=80, stretch=True)
        for row in dataframe.head(MAX_RENDER_ROWS).itertuples(index=False, name=None):
            values = ["" if value is None else str(value) for value in row]
            self.result_tree.insert("", "end", values=values)

    def _clear_result(self) -> None:
        self.result_dataframe = None
        self.result_tree.delete(*self.result_tree.get_children())
        self.result_tree["columns"] = []

    def current_query(self) -> str:
        return self.query_text.get("1.0", tk.END).strip()

    def copy_result(self) -> None:
        if self.result_dataframe is None:
            messagebox.showwarning("Aviso", "No hay resultado para copiar.")
            return
        text = dataframe_to_clipboard(self.result_dataframe)
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update_idletasks()
        self.status_var.set(f"Resultado copiado: {len(self.result_dataframe)} filas.")

    def export_result(self) -> None:
        if self.result_dataframe is None:
            messagebox.showwarning("Aviso", "No hay resultado para exportar.")
            return
        path_str = filedialog.asksaveasfilename(
            title="Guardar resultado SQL",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv"), ("Excel", "*.xlsx"), ("Todos los archivos", "*.*")],
        )
        if not path_str:
            return
        path = Path(path_str)
        try:
            if path.suffix.lower() == ".xlsx":
                self.result_dataframe.to_excel(path, index=False)
            else:
                self.result_dataframe.to_csv(path, index=False)
        except Exception as exc:
            messagebox.showerror("Error exportando", f"No se pudo exportar el resultado:\n{exc}")
            return
        self.status_var.set(f"Resultado exportado: {path}")

    def set_config_change_callback(self, callback: Callable[[dict[str, Any]], None]) -> None:
        self._config_change_callback = callback

    def apply_config_data(self, config: dict[str, Any]) -> None:
        self._loading_config = True
        try:
            raw_path = str(config.get("excel_path", "") or "").strip()
            preferred_sheet = str(config.get("sheet", "") or "").strip() or None
            if raw_path:
                path = Path(raw_path)
                if path.is_file():
                    self._open_excel_path(path, preferred_sheet=preferred_sheet, show_errors=False)
            query = str(config.get("query", "") or "")
            if query:
                self._set_query(query)
        finally:
            self._loading_config = False

    def export_config_data(self) -> dict[str, Any]:
        return {
            "excel_path": str(self.excel_path) if self.excel_path else "",
            "sheet": self.sheet_var.get(),
            "query": self.current_query(),
        }

    def _notify_config_changed(self) -> None:
        if self._loading_config or self._config_change_callback is None:
            return
        self._config_change_callback(self.export_config_data())

    def destroy(self) -> None:
        if self.connection is not None:
            self.connection.close()
            self.connection = None
        super().destroy()


class ExcelSqlApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Consulta SQL sobre Excel")
        self.minsize(1000, 640)
        frame = ExcelSqlFrame(self)
        frame.pack(fill="both", expand=True)


def main() -> None:
    app = ExcelSqlApp()
    app.mainloop()


if __name__ == "__main__":
    main()
