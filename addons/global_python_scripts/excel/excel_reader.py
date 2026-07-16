#!/usr/bin/env python3
"""
Visor y filtrador generico de Excel con interfaz Tkinter.

Uso:
    python3 bbdd/excel_reader.py
"""

from __future__ import annotations

import math
import re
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


def normalize_text(value: object, *, ignore_accents: bool = True, case_sensitive: bool = False) -> str:
    if value is None:
        return ""

    if isinstance(value, float) and math.isnan(value):
        return ""

    text = str(value).strip()
    if ignore_accents:
        text = unicodedata.normalize("NFKD", text)
        text = "".join(ch for ch in text if not unicodedata.combining(ch))
    if not case_sensitive:
        text = text.casefold()
    return text


def display_value(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    return str(value)


def numeric_series(series: "pd.Series") -> "pd.Series":
    return pd.to_numeric(series.astype(str).str.replace(",", ".", regex=False), errors="coerce")


@dataclass(frozen=True)
class FilterRow:
    column_var: tk.StringVar
    operator_var: tk.StringVar
    value_var: tk.StringVar


class ExcelReaderFrame(tk.Frame):
    FILTER_OPERATORS = [
        "contiene",
        "igual",
        "distinto",
        "empieza por",
        "termina por",
        "vacio",
        "no vacio",
        ">",
        ">=",
        "<",
        "<=",
    ]

    UNIQUE_MODES = {
        "Sin filtro de repetidos": "none",
        "Valores sin repetir (conservar primera fila)": "dedupe_first",
        "Solo valores que aparecen una vez": "only_once",
        "Solo valores repetidos": "duplicates",
    }

    def __init__(self, parent: tk.Widget) -> None:
        super().__init__(parent)

        self.excel_path: Path | None = None
        self.sheet_names: list[str] = []
        self.dataframe: pd.DataFrame | None = None
        self.filtered_dataframe: pd.DataFrame | None = None
        self.filter_rows: list[FilterRow] = []
        self.column_widths: dict[str, int] = {}
        self.hidden_columns: set[str] = set()
        self.selected_cell: tuple[str, str] | None = None
        self.context_column: str | None = None
        self._config_change_callback: Callable[[dict[str, Any]], None] | None = None
        self._loading_config = False

        self.file_var = tk.StringVar(value="Ningun Excel cargado")
        self.sheet_var = tk.StringVar()
        self.quick_search_var = tk.StringVar()
        self.search_var = tk.StringVar()
        self.search_column_var = tk.StringVar(value="Todas")
        self.unique_column_var = tk.StringVar()
        self.unique_mode_var = tk.StringVar(value="Sin filtro de repetidos")
        self.case_sensitive_var = tk.BooleanVar(value=False)
        self.ignore_accents_var = tk.BooleanVar(value=True)
        self.regex_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="Carga un Excel para empezar.")

        self._build_ui()
        self._register_config_traces()

    def _build_ui(self) -> None:
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")

        ttk.Button(top, text="Cargar Excel", command=self.select_excel).grid(row=0, column=0, padx=(0, 8), pady=4)
        ttk.Label(top, textvariable=self.file_var).grid(row=0, column=1, columnspan=8, sticky="w", pady=4)

        ttk.Label(top, text="Hoja").grid(row=1, column=0, sticky="w", pady=4)
        self.sheet_combo = ttk.Combobox(top, textvariable=self.sheet_var, state="readonly", width=28)
        self.sheet_combo.grid(row=1, column=1, padx=(0, 8), sticky="w", pady=4)
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda _event: self.load_selected_sheet())

        ttk.Button(top, text="Recargar hoja", command=self.load_selected_sheet).grid(row=1, column=2, padx=(0, 8), pady=4)
        ttk.Button(top, text="Aplicar filtros", command=self.apply_filters).grid(row=1, column=3, padx=(0, 8), pady=4)
        ttk.Button(top, text="Limpiar filtros", command=self.clear_filters).grid(row=1, column=4, padx=(0, 8), pady=4)
        ttk.Button(top, text="Exportar resultado", command=self.export_filtered).grid(row=1, column=5, padx=(0, 8), pady=4)
        ttk.Button(top, text="Copiar tabla Workbench", command=self.copy_workbench_table).grid(
            row=1, column=6, padx=(0, 8), pady=4
        )

        options = ttk.Frame(top)
        options.grid(row=2, column=0, columnspan=9, sticky="w", pady=(6, 2))
        ttk.Checkbutton(options, text="Distinguir mayusculas", variable=self.case_sensitive_var).grid(
            row=0, column=0, padx=(0, 12), sticky="w"
        )
        ttk.Checkbutton(options, text="Ignorar acentos", variable=self.ignore_accents_var).grid(
            row=0, column=1, padx=(0, 12), sticky="w"
        )
        ttk.Checkbutton(options, text="Busqueda regex", variable=self.regex_var).grid(row=0, column=2, sticky="w")

        notebook = ttk.Notebook(self)
        notebook.pack(fill="x", padx=10)

        simple_tab = ttk.Frame(notebook, padding=8)
        notebook.add(simple_tab, text="Filtros")
        self.filters_frame = ttk.Frame(simple_tab)
        self.filters_frame.grid(row=0, column=0, columnspan=4, sticky="ew")
        ttk.Button(simple_tab, text="Anadir filtro", command=self.add_filter_row).grid(
            row=1, column=0, padx=(0, 8), pady=(8, 0), sticky="w"
        )
        quick_search_entry = ttk.Entry(simple_tab, textvariable=self.quick_search_var, width=34)
        quick_search_entry.grid(row=1, column=1, pady=(8, 0), sticky="w")
        quick_search_entry.bind("<Return>", lambda _event: self.apply_filters())

        unique_tab = ttk.Frame(notebook, padding=8)
        notebook.add(unique_tab, text="Valores unicos")
        ttk.Label(unique_tab, text="Columna").grid(row=0, column=0, padx=(0, 6), sticky="w")
        self.unique_column_combo = ttk.Combobox(unique_tab, textvariable=self.unique_column_var, state="readonly", width=32)
        self.unique_column_combo.grid(row=0, column=1, padx=(0, 12), sticky="w")
        ttk.Label(unique_tab, text="Modo").grid(row=0, column=2, padx=(0, 6), sticky="w")
        ttk.Combobox(
            unique_tab,
            textvariable=self.unique_mode_var,
            values=list(self.UNIQUE_MODES),
            state="readonly",
            width=38,
        ).grid(row=0, column=3, padx=(0, 12), sticky="w")
        ttk.Button(unique_tab, text="Aplicar", command=self.apply_filters).grid(row=0, column=4, sticky="w")

        search_tab = ttk.Frame(notebook, padding=8)
        notebook.add(search_tab, text="Busqueda avanzada")
        ttk.Label(search_tab, text="Buscar").grid(row=0, column=0, padx=(0, 6), sticky="w")
        search_entry = ttk.Entry(search_tab, textvariable=self.search_var, width=34)
        search_entry.grid(row=0, column=1, padx=(0, 12), sticky="w")
        search_entry.bind("<Return>", lambda _event: self.apply_filters())
        ttk.Label(search_tab, text="En columna").grid(row=0, column=2, padx=(0, 6), sticky="w")
        self.search_column_combo = ttk.Combobox(search_tab, textvariable=self.search_column_var, state="readonly", width=32)
        self.search_column_combo.grid(row=0, column=3, padx=(0, 12), sticky="w")
        ttk.Button(search_tab, text="Buscar", command=self.apply_filters).grid(row=0, column=4, sticky="w")

        self.add_filter_row()

        table_frame = ttk.Frame(self, padding=(10, 8, 10, 10))
        table_frame.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(table_frame, show="headings")
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Button-1>", self._select_cell, add="+")
        self.tree.bind("<ButtonRelease-1>", self._capture_column_widths, add="+")
        self.tree.bind("<Double-1>", self._copy_cell_from_event, add="+")
        self.tree.bind("<Control-c>", self.copy_selected_cell, add="+")
        self.tree.bind("<Button-3>", self._open_context_menu, add="+")
        self.tree.bind("<Control-Button-1>", self._open_context_menu, add="+")

        v_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        h_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        bottom = ttk.Frame(self, padding=(10, 0, 10, 8))
        bottom.pack(fill="x")
        ttk.Label(bottom, textvariable=self.status_var).pack(side="left", fill="x", expand=True)

        self.context_menu = tk.Menu(self, tearoff=0)
        self.context_menu.add_command(label="Copiar celda", command=self.copy_selected_cell)
        self.context_menu.add_command(label="Copiar fila", command=self.copy_selected_row)

        self.header_context_menu = tk.Menu(self, tearoff=0)
        self.header_context_menu.add_command(label="Quitar columna", command=self.hide_context_column)
        self.header_context_menu.add_command(label="Restaurar columnas", command=self.restore_hidden_columns)

    def add_filter_row(self) -> None:
        row_index = len(self.filter_rows)
        columns = self._column_options(include_all=False)
        column_var = tk.StringVar(value=columns[0] if columns else "")
        operator_var = tk.StringVar(value="contiene")
        value_var = tk.StringVar()
        filter_row = FilterRow(column_var=column_var, operator_var=operator_var, value_var=value_var)
        self.filter_rows.append(filter_row)
        for var in (column_var, operator_var, value_var):
            var.trace_add("write", lambda *_args: self._notify_config_changed())

        ttk.Label(self.filters_frame, text=f"Filtro {row_index + 1}").grid(
            row=row_index, column=0, padx=(0, 6), pady=3, sticky="w"
        )
        combo = ttk.Combobox(self.filters_frame, textvariable=column_var, values=columns, state="readonly", width=28)
        combo.grid(row=row_index, column=1, padx=(0, 6), pady=3, sticky="w")
        ttk.Combobox(
            self.filters_frame,
            textvariable=operator_var,
            values=self.FILTER_OPERATORS,
            state="readonly",
            width=14,
        ).grid(row=row_index, column=2, padx=(0, 6), pady=3, sticky="w")
        entry = ttk.Entry(self.filters_frame, textvariable=value_var, width=28)
        entry.grid(row=row_index, column=3, padx=(0, 6), pady=3, sticky="w")
        entry.bind("<Return>", lambda _event: self.apply_filters())
        ttk.Button(self.filters_frame, text="Quitar", command=lambda fr=filter_row: self.remove_filter_row(fr)).grid(
            row=row_index, column=4, pady=3, sticky="w"
        )
        self._notify_config_changed()

    def remove_filter_row(self, filter_row: FilterRow) -> None:
        if filter_row in self.filter_rows:
            self.filter_rows.remove(filter_row)
        self._redraw_filter_rows()
        self._notify_config_changed()

    def _redraw_filter_rows(self) -> None:
        current = [
            (row.column_var.get(), row.operator_var.get(), row.value_var.get())
            for row in self.filter_rows
        ]
        for child in self.filters_frame.winfo_children():
            child.destroy()
        self.filter_rows = []
        if not current:
            current = [("", "contiene", "")]
        for column, operator, value in current:
            self.add_filter_row()
            self.filter_rows[-1].column_var.set(column)
            self.filter_rows[-1].operator_var.set(operator)
            self.filter_rows[-1].value_var.set(value)

    def select_excel(self) -> None:
        path_str = filedialog.askopenfilename(
            title="Seleccionar Excel",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos los archivos", "*.*")],
        )
        if not path_str:
            return

        self._open_excel_path(Path(path_str), show_errors=True)

    def _open_excel_path(
        self,
        path: Path,
        *,
        preferred_sheet: str | None = None,
        show_errors: bool = False,
    ) -> bool:
        try:
            excel_file = pd.ExcelFile(path)
        except Exception as exc:
            if show_errors:
                messagebox.showerror("Error leyendo Excel", f"No se pudo abrir el Excel:\n{exc}")
            else:
                self.status_var.set(f"No se pudo restaurar el Excel anterior: {exc}")
            return False

        self.excel_path = path
        self.sheet_names = [str(name) for name in excel_file.sheet_names]
        self.sheet_combo.configure(values=self.sheet_names)
        if self.sheet_names:
            sheet = preferred_sheet if preferred_sheet in self.sheet_names else self.sheet_names[0]
            self.sheet_var.set(sheet)
        self.file_var.set(str(path))
        self.load_selected_sheet()
        self._notify_config_changed()
        return True

    def load_selected_sheet(self) -> None:
        if self.excel_path is None:
            messagebox.showwarning("Aviso", "Primero selecciona un Excel.")
            return

        sheet_name = self.sheet_var.get() or 0
        try:
            dataframe = pd.read_excel(self.excel_path, sheet_name=sheet_name, dtype=object)
        except Exception as exc:
            messagebox.showerror("Error leyendo hoja", f"No se pudo leer la hoja seleccionada:\n{exc}")
            return

        dataframe = dataframe.fillna("")
        dataframe.columns = self._deduplicate_columns([str(column).strip() or f"Columna {idx + 1}" for idx, column in enumerate(dataframe.columns)])
        self.dataframe = dataframe
        self.filtered_dataframe = dataframe
        self.hidden_columns.clear()
        self._refresh_column_controls()
        self._show_dataframe(dataframe, reset_hidden=True)
        self.status_var.set(f"Hoja cargada: {len(dataframe)} registros, {len(dataframe.columns)} columnas.")
        self._notify_config_changed()

    def _deduplicate_columns(self, columns: list[str]) -> list[str]:
        seen: dict[str, int] = {}
        result: list[str] = []
        for column in columns:
            count = seen.get(column, 0)
            seen[column] = count + 1
            if count == 0:
                result.append(column)
            else:
                result.append(f"{column}_{count + 1}")
        return result

    def _refresh_column_controls(self) -> None:
        columns = self._column_options(include_all=False)
        all_columns = self._column_options(include_all=True)
        self.unique_column_combo.configure(values=columns)
        self.search_column_combo.configure(values=all_columns)
        if columns and self.unique_column_var.get() not in columns:
            self.unique_column_var.set(columns[0])
        if self.search_column_var.get() not in all_columns:
            self.search_column_var.set("Todas")
        for row in self.filter_rows:
            old_value = row.column_var.get()
            if old_value not in columns:
                row.column_var.set(columns[0] if columns else "")
        self._redraw_filter_rows()

    def _column_options(self, *, include_all: bool) -> list[str]:
        if self.dataframe is None:
            return ["Todas"] if include_all else []
        columns = [str(column) for column in self.dataframe.columns]
        if include_all:
            return ["Todas", *columns]
        return columns

    def apply_filters(self) -> None:
        if self.dataframe is None:
            messagebox.showwarning("Aviso", "Primero carga un Excel.")
            return

        filtered = self.dataframe.copy()
        try:
            filtered = self._apply_column_filters(filtered)
            filtered = self._apply_quick_search(filtered)
            filtered = self._apply_search(filtered)
            filtered = self._apply_unique_filter(filtered)
        except ValueError as exc:
            messagebox.showwarning("Filtro no valido", str(exc))
            return

        self.filtered_dataframe = filtered
        self._show_dataframe(filtered, reset_hidden=True)
        rendered_note = "" if len(filtered) <= MAX_RENDER_ROWS else f" (mostrando primeras {MAX_RENDER_ROWS})"
        self.status_var.set(f"Resultado: {len(filtered)} de {len(self.dataframe)} registros{rendered_note}.")
        self._notify_config_changed()

    def _apply_column_filters(self, dataframe: "pd.DataFrame") -> "pd.DataFrame":
        filtered = dataframe
        for row in self.filter_rows:
            column = row.column_var.get()
            operator = row.operator_var.get()
            raw_value = row.value_var.get()
            if not column or column not in filtered.columns:
                continue
            if operator not in {"vacio", "no vacio"} and raw_value.strip() == "":
                continue

            mask = self._build_filter_mask(filtered[column], operator, raw_value)
            filtered = filtered[mask]
        return filtered

    def _build_filter_mask(self, series: "pd.Series", operator: str, raw_value: str) -> "pd.Series":
        case_sensitive = self.case_sensitive_var.get()
        ignore_accents = self.ignore_accents_var.get()
        normalized_value = normalize_text(raw_value, ignore_accents=ignore_accents, case_sensitive=case_sensitive)
        normalized_series = series.map(
            lambda value: normalize_text(value, ignore_accents=ignore_accents, case_sensitive=case_sensitive)
        )

        if operator == "vacio":
            return normalized_series == ""
        if operator == "no vacio":
            return normalized_series != ""
        if operator == "igual":
            return normalized_series == normalized_value
        if operator == "distinto":
            return normalized_series != normalized_value
        if operator == "empieza por":
            return normalized_series.str.startswith(normalized_value, na=False)
        if operator == "termina por":
            return normalized_series.str.endswith(normalized_value, na=False)
        if operator == "contiene":
            if self.regex_var.get():
                return self._regex_contains(normalized_series, normalized_value)
            return normalized_series.str.contains(re.escape(normalized_value), na=False, regex=True)
        if operator in {">", ">=", "<", "<="}:
            return self._numeric_compare(series, operator, raw_value)
        raise ValueError(f"Operador no reconocido: {operator}")

    def _numeric_compare(self, series: "pd.Series", operator: str, raw_value: str) -> "pd.Series":
        try:
            target = float(raw_value.strip().replace(",", "."))
        except ValueError as exc:
            raise ValueError(f"El valor '{raw_value}' no es numerico para el operador {operator}.") from exc

        numbers = numeric_series(series)
        operations: dict[str, Callable[[object], object]] = {
            ">": lambda values: values > target,
            ">=": lambda values: values >= target,
            "<": lambda values: values < target,
            "<=": lambda values: values <= target,
        }
        return operations[operator](numbers).fillna(False)

    def _regex_contains(self, series: "pd.Series", pattern: str) -> "pd.Series":
        try:
            re.compile(pattern)
        except re.error as exc:
            raise ValueError(f"Regex no valida: {exc}") from exc
        return series.str.contains(pattern, na=False, regex=True)

    def _apply_search(self, dataframe: "pd.DataFrame") -> "pd.DataFrame":
        query = self.search_var.get().strip()
        if not query:
            return dataframe

        columns = [self.search_column_var.get()]
        if columns == ["Todas"]:
            columns = [str(column) for column in dataframe.columns]
        return self._search_in_columns(dataframe, query, columns)

    def _apply_quick_search(self, dataframe: "pd.DataFrame") -> "pd.DataFrame":
        query = self.quick_search_var.get().strip()
        if not query:
            return dataframe

        return self._search_in_columns(dataframe, query, [str(column) for column in dataframe.columns])

    def _search_in_columns(self, dataframe: "pd.DataFrame", query: str, columns: list[str]) -> "pd.DataFrame":
        valid_columns = [column for column in columns if column in dataframe.columns]
        if not valid_columns:
            return dataframe

        case_sensitive = self.case_sensitive_var.get()
        ignore_accents = self.ignore_accents_var.get()
        normalized_query = normalize_text(query, ignore_accents=ignore_accents, case_sensitive=case_sensitive)
        combined_mask = pd.Series(False, index=dataframe.index)
        for column in valid_columns:
            normalized_series = dataframe[column].map(
                lambda value: normalize_text(value, ignore_accents=ignore_accents, case_sensitive=case_sensitive)
            )
            if self.regex_var.get():
                mask = self._regex_contains(normalized_series, normalized_query)
            else:
                mask = normalized_series.str.contains(re.escape(normalized_query), na=False, regex=True)
            combined_mask = combined_mask | mask
        return dataframe[combined_mask]

    def _apply_unique_filter(self, dataframe: "pd.DataFrame") -> "pd.DataFrame":
        mode = self.UNIQUE_MODES.get(self.unique_mode_var.get(), "none")
        column = self.unique_column_var.get()
        if mode == "none" or not column:
            return dataframe
        if column not in dataframe.columns:
            raise ValueError("Selecciona una columna valida para filtrar repetidos.")

        keys = dataframe[column].map(lambda value: normalize_text(value, ignore_accents=True, case_sensitive=False))
        non_empty = keys != ""
        working = dataframe[non_empty].copy()
        working_keys = keys[non_empty]

        if mode == "dedupe_first":
            return working.loc[~working_keys.duplicated(keep="first")]
        if mode == "only_once":
            counts = working_keys.map(working_keys.value_counts())
            return working[counts == 1]
        if mode == "duplicates":
            counts = working_keys.map(working_keys.value_counts())
            return working[counts > 1]
        return dataframe

    def clear_filters(self) -> None:
        self.quick_search_var.set("")
        self.search_var.set("")
        self.search_column_var.set("Todas")
        self.unique_mode_var.set("Sin filtro de repetidos")
        for row in self.filter_rows:
            row.value_var.set("")
            row.operator_var.set("contiene")
        if self.dataframe is None:
            self.status_var.set("Sin resultados.")
            return
        self.filtered_dataframe = self.dataframe
        self._show_dataframe(self.dataframe, reset_hidden=True)
        self.status_var.set(f"Filtros limpiados. Registros: {len(self.dataframe)}.")
        self._notify_config_changed()

    def export_filtered(self) -> None:
        dataframe = self.filtered_dataframe
        if dataframe is None:
            messagebox.showwarning("Aviso", "No hay datos para exportar.")
            return

        path_str = filedialog.asksaveasfilename(
            title="Guardar resultado filtrado",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv"), ("Todos los archivos", "*.*")],
        )
        if not path_str:
            return

        path = Path(path_str)
        try:
            if path.suffix.lower() == ".csv":
                dataframe.to_csv(path, index=False)
            else:
                dataframe.to_excel(path, index=False)
        except Exception as exc:
            messagebox.showerror("Error exportando", f"No se pudo exportar el resultado:\n{exc}")
            return
        self.status_var.set(f"Resultado exportado: {path}")
        self._notify_config_changed()

    def copy_workbench_table(self) -> None:
        dataframe = self._current_visible_dataframe()
        if dataframe is None:
            messagebox.showwarning("Aviso", "No hay datos para copiar.")
            return
        if len(dataframe.columns) == 0:
            messagebox.showwarning("Aviso", "No quedan columnas visibles para copiar.")
            return

        text = dataframe_to_workbench_clipboard(dataframe)
        if not text:
            messagebox.showwarning("Aviso", "La tabla actual no tiene filas para copiar.")
            return

        self.clipboard_clear()
        self.clipboard_append(text)
        self.update_idletasks()
        self.status_var.set(
            f"Tabla Workbench copiada: {len(dataframe)} filas, {len(dataframe.columns)} columnas visibles, sin cabecera."
        )

    def _current_visible_dataframe(self) -> "pd.DataFrame | None":
        dataframe = self.filtered_dataframe
        if dataframe is None:
            return None

        visible_columns = [str(column) for column in self.tree["columns"]]
        visible_columns = [column for column in visible_columns if column in dataframe.columns]
        if not visible_columns:
            return dataframe.iloc[:, 0:0]
        return dataframe.loc[:, visible_columns]

    def _show_dataframe(self, dataframe: "pd.DataFrame", *, reset_hidden: bool = False) -> None:
        if reset_hidden:
            self.hidden_columns.clear()

        self._capture_column_widths()
        self.tree.delete(*self.tree.get_children())
        columns = [str(col) for col in dataframe.columns if str(col) not in self.hidden_columns]
        self.tree["columns"] = columns

        for col in columns:
            self.tree.heading(col, text=col)
            width = self.column_widths.get(col, min(max(len(col) * 10, 110), 260))
            self.tree.column(col, width=width, anchor="w", minwidth=80, stretch=True)

        for row in dataframe.head(MAX_RENDER_ROWS).itertuples(index=False, name=None):
            row_values = dict(zip([str(col) for col in dataframe.columns], row))
            self.tree.insert("", "end", values=[display_value(row_values.get(column, "")) for column in columns])

    def hide_context_column(self) -> None:
        if self.context_column is None:
            return
        dataframe = self.filtered_dataframe
        if dataframe is None:
            return

        self.hidden_columns.add(self.context_column)
        self._show_dataframe(dataframe)
        self.status_var.set(
            f"Columna ocultada temporalmente: {self.context_column}. Se recuperara al aplicar filtros o buscar."
        )
        self._notify_config_changed()

    def restore_hidden_columns(self) -> None:
        dataframe = self.filtered_dataframe
        if dataframe is None:
            return
        self.hidden_columns.clear()
        self._show_dataframe(dataframe)
        self.status_var.set("Columnas restauradas.")
        self._notify_config_changed()

    def _capture_column_widths(self, _event: object = None) -> None:
        columns = list(self.tree["columns"])
        for col in columns:
            try:
                width = int(self.tree.column(col, "width"))
            except (TypeError, ValueError, tk.TclError):
                continue
            if width > 0:
                self.column_widths[str(col)] = width
        self._notify_config_changed()

    def _cell_from_event(self, event: tk.Event) -> tuple[str, str] | None:
        if self.tree.identify("region", event.x, event.y) != "cell":
            return None
        row_id = self.tree.identify_row(event.y)
        column_id = self.tree.identify_column(event.x)
        if not row_id or not column_id:
            return None
        return row_id, column_id

    def _select_cell(self, event: tk.Event) -> None:
        cell = self._cell_from_event(event)
        if cell is None:
            return
        row_id, column_id = cell
        self.selected_cell = (row_id, column_id)
        self.tree.selection_set(row_id)
        self.tree.focus(row_id)

    def _cell_value(self, row_id: str, column_id: str) -> str:
        values = self.tree.item(row_id, "values")
        try:
            index = int(column_id[1:]) - 1
        except (TypeError, ValueError):
            return ""
        if index < 0 or index >= len(values):
            return ""
        return str(values[index])

    def copy_selected_cell(self, _event: object = None) -> str | None:
        if self.selected_cell is None:
            return None

        row_id, column_id = self.selected_cell
        value = self._cell_value(row_id, column_id)
        self.clipboard_clear()
        self.clipboard_append(value)
        self.update_idletasks()
        self.status_var.set("Celda copiada al portapapeles.")
        return "break"

    def copy_selected_row(self) -> str | None:
        selected = self.tree.selection()
        if not selected:
            return None
        values = [str(value) for value in self.tree.item(selected[0], "values")]
        self.clipboard_clear()
        self.clipboard_append("\t".join(values))
        self.update_idletasks()
        self.status_var.set("Fila copiada al portapapeles.")
        return "break"

    def _copy_cell_from_event(self, event: tk.Event) -> str:
        cell = self._cell_from_event(event)
        if cell is None:
            return "break"
        self.selected_cell = cell
        self.tree.selection_set(cell[0])
        self.tree.focus(cell[0])
        self.copy_selected_cell()
        return "break"

    def _open_context_menu(self, event: tk.Event) -> str:
        region = self.tree.identify("region", event.x, event.y)
        if region == "heading":
            column = self._column_from_heading_event(event)
            if column is None:
                return "break"
            self.context_column = column
            self.header_context_menu.tk_popup(event.x_root, event.y_root)
            return "break"

        cell = self._cell_from_event(event)
        if cell is None:
            return "break"
        self.selected_cell = cell
        self.tree.selection_set(cell[0])
        self.tree.focus(cell[0])
        self.context_menu.tk_popup(event.x_root, event.y_root)
        return "break"

    def _column_from_heading_event(self, event: tk.Event) -> str | None:
        column_id = self.tree.identify_column(event.x)
        if not column_id:
            return None
        try:
            index = int(column_id[1:]) - 1
        except (TypeError, ValueError):
            return None
        columns = [str(column) for column in self.tree["columns"]]
        if index < 0 or index >= len(columns):
            return None
        return columns[index]

    def set_config_change_callback(self, callback: Callable[[dict[str, Any]], None]) -> None:
        self._config_change_callback = callback

    def apply_config_data(self, config: dict[str, Any]) -> None:
        self._loading_config = True
        try:
            self.quick_search_var.set(str(config.get("quick_search", "") or ""))
            self.search_var.set(str(config.get("search", "") or ""))
            self.search_column_var.set(str(config.get("search_column", "") or "Todas"))
            self.unique_column_var.set(str(config.get("unique_column", "") or ""))
            self.unique_mode_var.set(str(config.get("unique_mode", "") or "Sin filtro de repetidos"))
            self.case_sensitive_var.set(bool(config.get("case_sensitive", False)))
            self.ignore_accents_var.set(bool(config.get("ignore_accents", True)))
            self.regex_var.set(bool(config.get("regex", False)))

            raw_filters = config.get("filters", [])
            if isinstance(raw_filters, list) and raw_filters:
                for child in self.filters_frame.winfo_children():
                    child.destroy()
                self.filter_rows = []
                for item in raw_filters:
                    if not isinstance(item, dict):
                        continue
                    self.add_filter_row()
                    self.filter_rows[-1].column_var.set(str(item.get("column", "") or ""))
                    self.filter_rows[-1].operator_var.set(str(item.get("operator", "") or "contiene"))
                    self.filter_rows[-1].value_var.set(str(item.get("value", "") or ""))
                if not self.filter_rows:
                    self.add_filter_row()

            raw_widths = config.get("column_widths", {})
            if isinstance(raw_widths, dict):
                widths: dict[str, int] = {}
                for key, value in raw_widths.items():
                    try:
                        width = int(value)
                    except (TypeError, ValueError):
                        continue
                    if width > 0:
                        widths[str(key)] = width
                self.column_widths = widths

            file_path = str(config.get("excel_path", "") or "").strip()
            sheet_name = str(config.get("sheet", "") or "").strip()
            if file_path and Path(file_path).expanduser().is_file():
                self._open_excel_path(Path(file_path).expanduser(), preferred_sheet=sheet_name or None)
                if self.dataframe is not None:
                    self.apply_filters()
            elif file_path:
                self.file_var.set(file_path)
                self.status_var.set("El Excel guardado ya no existe. Selecciona otro fichero.")
        finally:
            self._loading_config = False

    def export_config_data(self) -> dict[str, Any]:
        return {
            "excel_path": str(self.excel_path or ""),
            "sheet": self.sheet_var.get().strip(),
            "quick_search": self.quick_search_var.get(),
            "search": self.search_var.get(),
            "search_column": self.search_column_var.get(),
            "unique_column": self.unique_column_var.get(),
            "unique_mode": self.unique_mode_var.get(),
            "case_sensitive": bool(self.case_sensitive_var.get()),
            "ignore_accents": bool(self.ignore_accents_var.get()),
            "regex": bool(self.regex_var.get()),
            "filters": [
                {
                    "column": row.column_var.get(),
                    "operator": row.operator_var.get(),
                    "value": row.value_var.get(),
                }
                for row in self.filter_rows
            ],
            "column_widths": dict(self.column_widths),
        }

    def _register_config_traces(self) -> None:
        watched_vars = (
            self.sheet_var,
            self.quick_search_var,
            self.search_var,
            self.search_column_var,
            self.unique_column_var,
            self.unique_mode_var,
            self.case_sensitive_var,
            self.ignore_accents_var,
            self.regex_var,
        )
        for var in watched_vars:
            var.trace_add("write", lambda *_args: self._notify_config_changed())

    def _notify_config_changed(self) -> None:
        if self._loading_config or self._config_change_callback is None:
            return
        self._config_change_callback(self.export_config_data())


def clean_workbench_value(value: object) -> str:
    return display_value(value).replace("\t", " ").replace("\r", " ").replace("\n", " ").strip()


def dataframe_to_workbench_clipboard(dataframe: "pd.DataFrame") -> str:
    lines = []
    for row in dataframe.itertuples(index=False, name=None):
        lines.append("\t".join(clean_workbench_value(value) for value in row))
    return "\n".join(lines)


class ExcelReaderApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Lector y filtrador de Excel")
        self.geometry("1350x780")
        ExcelReaderFrame(self).pack(fill="both", expand=True)


def main() -> None:
    app = ExcelReaderApp()
    app.mainloop()


if __name__ == "__main__":
    main()
