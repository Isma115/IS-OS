#!/usr/bin/env python3
"""Muestra en bruto todas las columnas de atributos de un shapefile."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

try:
    import shapefile
except ImportError:
    raise SystemExit("Falta pyshp. Instala con: python3 -m pip install pyshp")


FILTER_ALL_COLUMNS = "Todas"
FILTER_OPERATORS = (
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
)


@dataclass
class FilterRow:
    column_var: tk.StringVar
    operator_var: tk.StringVar
    value_var: tk.StringVar


def encoding_candidates(shp_path: Path) -> list[str]:
    candidates = ["utf-8"]
    cpg = shp_path.with_suffix(".cpg")
    if cpg.is_file():
        text = cpg.read_text(encoding="utf-8", errors="replace").strip()
        if text and text.lower() != "utf-8":
            candidates.append(text)
    candidates.extend(["cp1252", "latin1"])

    result: list[str] = []
    seen: set[str] = set()
    for encoding in candidates:
        key = encoding.lower()
        if key in seen:
            continue
        seen.add(key)
        result.append(encoding)
    return result


def load_shapefile_data(shp_path: Path, encoding: str) -> tuple[list[str], list[list[Any]]]:
    with shapefile.Reader(str(shp_path), encoding=encoding) as reader:
        fields = [field[0] for field in reader.fields[1:]]
        rows: list[list[Any]] = []
        for record in reader.iterRecords():
            rows.append(["" if value is None else str(value) for value in record])
    return fields, rows


def load_shapefile_data_auto(shp_path: Path) -> tuple[str, list[str], list[list[Any]]]:
    last_error: UnicodeDecodeError | None = None
    for encoding in encoding_candidates(shp_path):
        try:
            fields, rows = load_shapefile_data(shp_path, encoding)
            return encoding, fields, rows
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    if last_error is not None:
        raise last_error
    raise UnicodeDecodeError("shapefile", b"", 0, 1, "no se pudo detectar encoding")


def normalize_filter_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip().casefold()


def parse_filter_number(raw_value: Any) -> Decimal:
    text = str(raw_value).strip().replace(",", ".")
    if not text:
        raise ValueError("Indica un valor numerico para comparar.")
    try:
        return Decimal(text)
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"El valor '{raw_value}' no es numerico.") from exc


def compare_numbers(left: Decimal, operator: str, right: Decimal) -> bool:
    if operator == ">":
        return left > right
    if operator == ">=":
        return left >= right
    if operator == "<":
        return left < right
    if operator == "<=":
        return left <= right
    raise ValueError(f"Operador no reconocido: {operator}")


class RawShapefileWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Ver Shapefile raw")
        self.root.geometry("1200x800")
        self.root.minsize(900, 600)

        self.shp_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Selecciona un fichero .shp")
        self.fields: list[str] = []
        self.rows: list[list[Any]] = []
        self.filtered_rows: list[list[Any]] = []
        self.filter_rows: list[FilterRow] = []

        self._build_ui()

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(2, weight=1)

        form = ttk.Frame(self.root, padding=12)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Shapefile").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(form, textvariable=self.shp_var).grid(
            row=0, column=1, sticky="ew", padx=(8, 8), pady=4
        )
        ttk.Button(form, text="Buscar...", command=self.select_shp).grid(
            row=0, column=2, sticky="ew", pady=4
        )
        ttk.Button(form, text="Cargar", command=self.load_shp).grid(
            row=0, column=3, sticky="ew", pady=4
        )

        filters = ttk.Frame(self.root, padding=(12, 0, 12, 8))
        filters.grid(row=1, column=0, sticky="ew")
        filters.columnconfigure(0, weight=1)

        self.filters_frame = ttk.Frame(filters)
        self.filters_frame.grid(row=0, column=0, sticky="ew")
        self.filters_frame.columnconfigure(3, weight=1)

        filter_buttons = ttk.Frame(filters)
        filter_buttons.grid(row=0, column=1, sticky="ne", padx=(8, 0))
        ttk.Button(filter_buttons, text="Añadir filtro", command=self.add_filter_row).grid(
            row=0, column=0, sticky="ew", pady=(0, 4)
        )
        ttk.Button(filter_buttons, text="Aplicar", command=self.apply_filters).grid(
            row=1, column=0, sticky="ew", pady=(0, 4)
        )
        ttk.Button(filter_buttons, text="Limpiar", command=self.clear_filters).grid(
            row=2, column=0, sticky="ew"
        )
        self.add_filter_row()

        table_frame = ttk.Frame(self.root, padding=(12, 0, 12, 4))
        table_frame.grid(row=2, column=0, sticky="nsew")
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(table_frame, show="headings")
        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        ttk.Label(self.root, textvariable=self.status_var, anchor="w", padding=(12, 4)).grid(
            row=3, column=0, sticky="ew"
        )

    def add_filter_row(
        self,
        column: str | None = None,
        operator: str = "contiene",
        value: str = "",
    ) -> None:
        options = self._column_options()
        selected_column = column if column in options else (options[0] if options else "")
        selected_operator = operator if operator in FILTER_OPERATORS else "contiene"
        filter_row = FilterRow(
            column_var=tk.StringVar(value=selected_column),
            operator_var=tk.StringVar(value=selected_operator),
            value_var=tk.StringVar(value=value),
        )
        self.filter_rows.append(filter_row)
        self._draw_filter_row(filter_row)

    def _draw_filter_row(self, filter_row: FilterRow) -> None:
        row_index = len(self.filter_rows) - 1
        ttk.Label(self.filters_frame, text=f"Filtro {row_index + 1}").grid(
            row=row_index, column=0, padx=(0, 6), pady=3, sticky="w"
        )
        ttk.Combobox(
            self.filters_frame,
            textvariable=filter_row.column_var,
            values=self._column_options(),
            state="readonly",
            width=24,
        ).grid(row=row_index, column=1, padx=(0, 6), pady=3, sticky="w")
        ttk.Combobox(
            self.filters_frame,
            textvariable=filter_row.operator_var,
            values=FILTER_OPERATORS,
            state="readonly",
            width=12,
        ).grid(row=row_index, column=2, padx=(0, 6), pady=3, sticky="w")
        entry = ttk.Entry(self.filters_frame, textvariable=filter_row.value_var, width=32)
        entry.grid(row=row_index, column=3, padx=(0, 6), pady=3, sticky="ew")
        entry.bind("<Return>", lambda _event: self.apply_filters())
        ttk.Button(
            self.filters_frame,
            text="Quitar",
            command=lambda row=filter_row: self.remove_filter_row(row),
        ).grid(row=row_index, column=4, pady=3, sticky="w")

    def remove_filter_row(self, filter_row: FilterRow) -> None:
        if filter_row in self.filter_rows:
            self.filter_rows.remove(filter_row)
        self._redraw_filter_rows()

    def _redraw_filter_rows(self) -> None:
        current = [
            (row.column_var.get(), row.operator_var.get(), row.value_var.get())
            for row in self.filter_rows
        ]
        if not current:
            current = [(None, "contiene", "")]
        for child in self.filters_frame.winfo_children():
            child.destroy()
        self.filter_rows = []
        for column, operator, value in current:
            self.add_filter_row(column=column, operator=operator, value=value)

    def _column_options(self) -> list[str]:
        if not self.fields:
            return []
        return [FILTER_ALL_COLUMNS, *self.fields]

    def select_shp(self) -> None:
        current = Path(self.shp_var.get()).expanduser() if self.shp_var.get() else Path.cwd()
        initial_dir = current.parent if current.is_file() else current
        selected = filedialog.askopenfilename(
            title="Selecciona shapefile",
            initialdir=str(initial_dir if initial_dir.exists() else Path.cwd()),
            filetypes=(("Shapefile", "*.shp *.SHP"), ("Todos", "*.*")),
        )
        if selected:
            self.shp_var.set(selected)
            self.load_shp()

    def load_shp(self) -> None:
        shp_path = Path(self.shp_var.get()).expanduser()
        if not shp_path.is_file():
            messagebox.showwarning("Sin fichero", "Selecciona un .shp valido.")
            return

        try:
            encoding, fields, rows = load_shapefile_data_auto(shp_path)
        except UnicodeDecodeError as exc:
            messagebox.showerror(
                "Error al decodificar",
                f"No se pudo decodificar el shapefile automaticamente.\n{exc}",
            )
            return
        except Exception as exc:
            messagebox.showerror("Error al cargar", str(exc))
            return

        self.fields = fields
        self.rows = rows
        self.filtered_rows = rows
        self._redraw_filter_rows()
        self._show_rows(rows)
        self.status_var.set(
            f"{shp_path.name} | Registros: {len(rows)} | Columnas: {len(fields)} | Encoding: {encoding}"
        )

    def _show_rows(self, rows: list[list[Any]]) -> None:
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = self.fields
        for field in self.fields:
            self.tree.heading(field, text=field, anchor="w")
            self.tree.column(field, width=140, minwidth=60, anchor="w")
        for row in rows:
            self.tree.insert("", tk.END, values=row)

    def apply_filters(self) -> None:
        if not self.rows:
            messagebox.showwarning("Sin datos", "Carga un shapefile primero.")
            return

        try:
            filtered_rows = [
                row for row in self.rows if self._row_matches_all_filters(row)
            ]
        except ValueError as exc:
            messagebox.showwarning("Filtro no valido", str(exc))
            return

        self.filtered_rows = filtered_rows
        self._show_rows(filtered_rows)
        self.status_var.set(
            f"Resultado: {len(filtered_rows)} de {len(self.rows)} registros | Columnas: {len(self.fields)}"
        )

    def clear_filters(self) -> None:
        for row in self.filter_rows:
            row.operator_var.set("contiene")
            row.value_var.set("")
            options = self._column_options()
            row.column_var.set(options[0] if options else "")
        self.filtered_rows = self.rows
        self._show_rows(self.rows)
        if self.rows:
            self.status_var.set(
                f"Filtros limpiados. Registros: {len(self.rows)} | Columnas: {len(self.fields)}"
            )
        else:
            self.status_var.set("Selecciona un fichero .shp")

    def _row_matches_all_filters(self, row: list[Any]) -> bool:
        for filter_row in self.filter_rows:
            column = filter_row.column_var.get()
            operator = filter_row.operator_var.get()
            value = filter_row.value_var.get()
            if not column or operator not in FILTER_OPERATORS:
                continue
            if operator not in {"vacio", "no vacio"} and value.strip() == "":
                continue
            if not self._row_matches_filter(row, column, operator, value):
                return False
        return True

    def _row_matches_filter(
        self,
        row: list[Any],
        column: str,
        operator: str,
        value: str,
    ) -> bool:
        if column == FILTER_ALL_COLUMNS:
            return any(self._cell_matches_filter(cell, operator, value) for cell in row)
        try:
            column_index = self.fields.index(column)
        except ValueError:
            return True
        cell = row[column_index] if column_index < len(row) else ""
        return self._cell_matches_filter(cell, operator, value)

    def _cell_matches_filter(self, cell: Any, operator: str, value: str) -> bool:
        text = normalize_filter_text(cell)
        target = normalize_filter_text(value)
        if operator == "vacio":
            return text == ""
        if operator == "no vacio":
            return text != ""
        if operator == "igual":
            return text == target
        if operator == "distinto":
            return text != target
        if operator == "empieza por":
            return text.startswith(target)
        if operator == "termina por":
            return text.endswith(target)
        if operator == "contiene":
            return target in text
        if operator in {">", ">=", "<", "<="}:
            right = parse_filter_number(value)
            try:
                left = parse_filter_number(cell)
            except ValueError:
                return False
            return compare_numbers(left, operator, right)
        raise ValueError(f"Operador no reconocido: {operator}")


def main() -> int:
    root = tk.Tk()
    try:
        RawShapefileWindow(root)
    except Exception as exc:
        messagebox.showerror("Error inicializando", str(exc))
        return 1
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
