#!/usr/bin/env python3
"""Ventana Tkinter para auditar declaraciones mayores que el poligono.

Solo ejecuta SELECT. La pestaña SQL genera UPDATEs revisables, no los ejecuta.
"""

from __future__ import annotations

import argparse
import os
import queue
import tempfile
import threading
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, scrolledtext, ttk
from typing import Any

import pymysql

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover
    dotenv_values = None


CENTRAL_DB = "hidrasmart_is"
DATABASES = ("hidrasmart_is_b1", "hidrasmart_is_b2", "hidrasmart_is_b3", "hidrasmart_is_b4", "hidrasmart_is_b5")
TRUTHY = {"1", "true", "yes", "on", "si", "s", "x"}
TOLERANCE = 0.0001


@dataclass(frozen=True)
class OverflowCase:
    database: str
    id_campana: int
    id_declaracion: int
    refcat_poligono: str
    parent_refcat: str
    id_cliente: int
    area_poligono: float
    area_ge_parcela: float | None
    area_declarada: float
    total_usos: float
    usos: int
    exceso_usos: float
    exceso_area_declarada: float


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def find_env_path(explicit_path: str | None = None) -> Path:
    if explicit_path:
        path = Path(explicit_path).expanduser().resolve()
        if path.is_file():
            return path
        raise FileNotFoundError(f"No existe el .env indicado: {path}")
    candidates = (
        project_root() / ".env",
        Path(__file__).resolve().parent / ".env",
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


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def load_env(path: Path) -> dict[str, Any]:
    env = dict(dotenv_values(path)) if dotenv_values else fallback_dotenv_values(path)
    host = normalize_text(env.get("AZURE_MYSQL_HOST"))
    user = normalize_text(env.get("AZURE_MYSQL_USER") or env.get("USUARIO"))
    password = normalize_text(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE"))
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST y "
            "AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE."
        )
    env["_ENV_PATH"] = str(path)
    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_enabled = normalize_text(env.get("AZURE_MYSQL_SSL")).lower() in TRUTHY
    if not ssl_enabled:
        return None, None
    pem_value = normalize_text(env.get("PEM_CERTIFICATE_DDBB"))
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


def connect_mysql(env: dict[str, Any]) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "database": CENTRAL_DB,
        "charset": "utf8mb4",
        "autocommit": True,
        "cursorclass": pymysql.cursors.DictCursor,
        "connect_timeout": 10,
        "read_timeout": 180,
        "write_timeout": 60,
    }
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    return pymysql.connect(**kwargs), temp_pem


def close_connection(connection: pymysql.connections.Connection | None, temp_pem: str | None) -> None:
    if connection is not None:
        connection.close()
    if temp_pem and Path(temp_pem).exists():
        Path(temp_pem).unlink()


def qname(database: str, table: str) -> str:
    return f"`{database.replace('`', '``')}`.`{table.replace('`', '``')}`"


def sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, float):
        return f"{value:.4f}"
    if isinstance(value, int):
        return str(value)
    return "'" + str(value).replace("'", "''") + "'"


def table_exists(cur: pymysql.cursors.DictCursor, database: str, table: str) -> bool:
    cur.execute(
        """
        SELECT COUNT(*) AS total
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s
        """,
        (database, table),
    )
    return bool((cur.fetchone() or {}).get("total"))


def fetch_overflow_cases(env: dict[str, Any], progress: callable | None = None) -> list[OverflowCase]:
    connection = None
    temp_pem = None
    try:
        connection, temp_pem = connect_mysql(env)
        cases: list[OverflowCase] = []
        with connection.cursor() as cur:
            for database in DATABASES:
                if progress:
                    progress(f"Consultando {database}...")
                missing_tables = [
                    table
                    for table in ("ge_parcelas", "ge_poligonoscultivo", "aw_declaracionescultivos", "aw_declaracionescultivos_usos")
                    if not table_exists(cur, database, table)
                ]
                if missing_tables:
                    if progress:
                        progress(f"{database}: faltan tablas: {', '.join(missing_tables)}")
                    continue
                pc = qname(database, "ge_poligonoscultivo")
                gp = qname(database, "ge_parcelas")
                dec = qname(database, "aw_declaracionescultivos")
                usos = qname(database, "aw_declaracionescultivos_usos")
                cur.execute(
                    f"""
                    SELECT
                        %s AS database_name,
                        d.idCampana,
                        d.idDeclaracion,
                        d.refcatPoligono,
                        LEFT(d.refcatPoligono, 14) AS parent_refcat,
                        d.idCliente,
                        pc.dimension AS area_poligono,
                        gp.dimension AS area_ge_parcela,
                        d.areaDeclarada AS area_declarada,
                        COALESCE(usos_por_dec.total_usos, 0) AS total_usos,
                        COALESCE(usos_por_dec.usos, 0) AS usos,
                        ROUND(COALESCE(usos_por_dec.total_usos, 0) - pc.dimension, 6) AS exceso_usos,
                        ROUND(d.areaDeclarada - pc.dimension, 6) AS exceso_area_declarada
                    FROM {dec} d
                    INNER JOIN {pc} pc
                        ON pc.refcatPoligono = d.refcatPoligono
                    LEFT JOIN {gp} gp
                        ON gp.refCat = LEFT(d.refcatPoligono, 14)
                    LEFT JOIN (
                        SELECT idDeclaracion, SUM(area) AS total_usos, COUNT(*) AS usos
                        FROM {usos}
                        GROUP BY idDeclaracion
                    ) usos_por_dec
                        ON usos_por_dec.idDeclaracion = d.idDeclaracion
                    WHERE pc.dimension IS NOT NULL
                      AND d.areaDeclarada IS NOT NULL
                      AND COALESCE(usos_por_dec.total_usos, 0) > pc.dimension + %s
                    ORDER BY exceso_usos DESC, d.idCampana, d.refcatPoligono, d.idDeclaracion
                    """,
                    (database, TOLERANCE),
                )
                for row in cur.fetchall():
                    cases.append(
                        OverflowCase(
                            database=str(row["database_name"]),
                            id_campana=int(row["idCampana"]),
                            id_declaracion=int(row["idDeclaracion"]),
                            refcat_poligono=str(row["refcatPoligono"]),
                            parent_refcat=str(row["parent_refcat"]),
                            id_cliente=int(row["idCliente"]),
                            area_poligono=float(row["area_poligono"] or 0),
                            area_ge_parcela=float(row["area_ge_parcela"]) if row.get("area_ge_parcela") is not None else None,
                            area_declarada=float(row["area_declarada"] or 0),
                            total_usos=float(row["total_usos"] or 0),
                            usos=int(row["usos"] or 0),
                            exceso_usos=float(row["exceso_usos"] or 0),
                            exceso_area_declarada=float(row["exceso_area_declarada"] or 0),
                        )
                    )
        return cases
    finally:
        close_connection(connection, temp_pem)


def build_update_sql(cases: list[OverflowCase]) -> str:
    lines = [
        "-- UPDATEs generados para cuadrar ge_poligonoscultivo con ge_parcelas.",
        f"-- Generado: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "-- Revisar antes de ejecutar. Codex no ejecuta estas sentencias.",
        "-- Solo se incluyen casos donde ge_poligonoscultivo.dimension es menor",
        "-- que ge_parcelas.dimension para el mismo refcat padre.",
        "-- No se usa la suma de varias declaraciones para calcular el UPDATE.",
        "",
    ]

    eligible_cases = [
        case
        for case in cases
        if case.area_ge_parcela is not None
        and case.area_ge_parcela > case.area_poligono + TOLERANCE
    ]
    if not eligible_cases:
        lines.append("-- No hay casos donde ge_poligonoscultivo.dimension sea menor que ge_parcelas.dimension.")
        return "\n".join(lines) + "\n"

    lines.extend(["SET FOREIGN_KEY_CHECKS = 0;", "START TRANSACTION;", ""])
    cases_by_target: dict[tuple[str, str], list[OverflowCase]] = {}
    for case in eligible_cases:
        cases_by_target.setdefault((case.database, case.refcat_poligono), []).append(case)

    for (_database, _refcat), target_cases in sorted(cases_by_target.items()):
        case = max(target_cases, key=lambda item: item.area_ge_parcela or 0)
        target = round(float(case.area_ge_parcela or 0), 4)
        pc = qname(case.database, "ge_poligonoscultivo")
        declaration_ids = ", ".join(str(item.id_declaracion) for item in sorted(target_cases, key=lambda item: item.id_declaracion))
        lines.extend(
            [
                f"-- {case.database} | campana={case.id_campana} | refcatPoligono={case.refcat_poligono}",
                f"-- declaraciones afectadas: {declaration_ids}",
                f"-- area_poligono={case.area_poligono:.4f}; area_ge_parcela={target:.4f}; refCat padre={case.parent_refcat}",
                f"UPDATE {pc}",
                "SET",
                f"    `dimension` = {target:.4f},",
                f"    `superficieCatastral` = CASE WHEN `superficieCatastral` IS NULL OR `superficieCatastral` < {target:.4f} THEN {target:.4f} ELSE `superficieCatastral` END,",
                f"    `superficieRegadio` = CASE WHEN `superficieRegadio` IS NULL OR `superficieRegadio` < {target:.4f} THEN {target:.4f} ELSE `superficieRegadio` END",
                f"WHERE `refcatPoligono` = {sql_literal(case.refcat_poligono)}",
                f"  AND (`dimension` IS NULL OR `dimension` < {target:.4f});",
                "",
            ]
        )
    lines.extend(["COMMIT;", "SET FOREIGN_KEY_CHECKS = 1;", ""])
    return "\n".join(lines)


def format_area(value: float | None) -> str:
    if value is None:
        return ""
    return f"{value:.4f}"


class AreaAuditApp:
    def __init__(self, root: tk.Tk, env_path: Path):
        self.root = root
        self.env_path = env_path
        self.env = load_env(env_path)
        self.cases: list[OverflowCase] = []
        self.queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.tree_columns: tuple[str, ...] = ()
        self.tree_headings: dict[str, str] = {}
        self.last_tree_cell: tuple[str, str] | None = None

        root.title("Auditoria areas poligonos vs declaraciones")
        root.geometry("1320x760")
        root.minsize(1000, 600)

        toolbar = ttk.Frame(root, padding=8)
        toolbar.pack(fill=tk.X)
        self.status_var = tk.StringVar(value=f".env: {env_path}")
        ttk.Button(toolbar, text="Actualizar auditoria", command=self.refresh).pack(side=tk.LEFT)
        ttk.Label(toolbar, textvariable=self.status_var).pack(side=tk.LEFT, padx=12)

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

        self.list_frame = ttk.Frame(self.notebook)
        self.sql_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.list_frame, text="Casos")
        self.notebook.add(self.sql_frame, text="Sentencias UPDATE")

        columns = (
            "database",
            "idCampana",
            "idDeclaracion",
            "refcatPoligono",
            "refCat",
            "idCliente",
            "areaPoligono",
            "areaGeParcela",
            "totalUsos",
            "areaDeclarada",
            "excesoUsos",
            "usos",
        )
        self.tree_columns = columns
        self.tree = ttk.Treeview(self.list_frame, columns=columns, show="headings")
        headings = {
            "database": "Base",
            "idCampana": "Campaña",
            "idDeclaracion": "Declaración",
            "refcatPoligono": "Refcat poligono",
            "refCat": "Refcat parcela",
            "idCliente": "Cliente",
            "areaPoligono": "Area poligono",
            "areaGeParcela": "Area ge_parcelas",
            "totalUsos": "Total usos",
            "areaDeclarada": "Area declarada",
            "excesoUsos": "Exceso usos",
            "usos": "Usos",
        }
        self.tree_headings = headings
        widths = {
            "database": 130,
            "idCampana": 70,
            "idDeclaracion": 90,
            "refcatPoligono": 150,
            "refCat": 130,
            "idCliente": 80,
            "areaPoligono": 110,
            "areaGeParcela": 120,
            "totalUsos": 100,
            "areaDeclarada": 120,
            "excesoUsos": 100,
            "usos": 70,
        }
        for column in columns:
            self.tree.heading(column, text=headings[column])
            self.tree.column(column, width=widths[column], anchor=tk.W)
        yscroll = ttk.Scrollbar(self.list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        xscroll = ttk.Scrollbar(self.list_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Button-1>", self.remember_tree_cell, add="+")
        self.tree.bind("<Double-1>", self.copy_current_cell, add="+")
        self.tree.bind("<Control-c>", self.copy_selected_rows)
        self.tree.bind("<Command-c>", self.copy_selected_rows)
        self.tree.bind("<Button-2>", self.show_tree_menu)
        self.tree.bind("<Button-3>", self.show_tree_menu)
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        self.list_frame.rowconfigure(0, weight=1)
        self.list_frame.columnconfigure(0, weight=1)

        self.tree_menu = tk.Menu(self.root, tearoff=False)
        self.tree_menu.add_command(label="Copiar celda", command=self.copy_current_cell)
        self.tree_menu.add_command(label="Copiar filas seleccionadas", command=self.copy_selected_rows)
        self.tree_menu.add_command(label="Copiar todo con cabeceras", command=self.copy_all_rows)

        sql_toolbar = ttk.Frame(self.sql_frame, padding=(0, 0, 0, 6))
        sql_toolbar.pack(fill=tk.X)
        ttk.Button(sql_toolbar, text="Copiar SQL", command=self.copy_sql).pack(side=tk.LEFT)
        ttk.Button(sql_toolbar, text="Guardar SQL", command=self.save_sql).pack(side=tk.LEFT, padx=6)
        self.sql_text = scrolledtext.ScrolledText(self.sql_frame, wrap=tk.NONE, font=("Menlo", 11))
        self.sql_text.pack(fill=tk.BOTH, expand=True)

        self.root.after(100, self.poll_queue)
        self.refresh()

    def refresh(self) -> None:
        self.status_var.set("Consultando BBDD...")
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.sql_text.delete("1.0", tk.END)
        threading.Thread(target=self.worker, daemon=True).start()

    def worker(self) -> None:
        try:
            cases = fetch_overflow_cases(self.env, lambda msg: self.queue.put(("status", msg)))
            self.queue.put(("cases", cases))
        except Exception as exc:
            self.queue.put(("error", exc))

    def poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "status":
                    self.status_var.set(str(payload))
                elif kind == "cases":
                    self.set_cases(payload)
                elif kind == "error":
                    self.status_var.set("Error")
                    messagebox.showerror("Error", str(payload))
        except queue.Empty:
            pass
        self.root.after(100, self.poll_queue)

    def set_cases(self, cases: list[OverflowCase]) -> None:
        self.cases = cases
        for item in self.tree.get_children():
            self.tree.delete(item)
        for case in cases:
            self.tree.insert(
                "",
                tk.END,
                values=(
                    case.database,
                    case.id_campana,
                    case.id_declaracion,
                    case.refcat_poligono,
                    case.parent_refcat,
                    case.id_cliente,
                    format_area(case.area_poligono),
                    format_area(case.area_ge_parcela),
                    format_area(case.total_usos),
                    format_area(case.area_declarada),
                    format_area(case.exceso_usos),
                    case.usos,
                ),
            )
        self.sql_text.delete("1.0", tk.END)
        self.sql_text.insert("1.0", build_update_sql(cases))
        self.status_var.set(f"Casos encontrados: {len(cases)}")

    def remember_tree_cell(self, event: tk.Event) -> None:
        row_id = self.tree.identify_row(event.y)
        column_id = self.tree.identify_column(event.x)
        if not row_id or not column_id:
            return
        try:
            column_index = int(column_id.replace("#", "")) - 1
        except ValueError:
            return
        if 0 <= column_index < len(self.tree_columns):
            self.last_tree_cell = (row_id, self.tree_columns[column_index])

    def selected_or_focused_rows(self) -> tuple[str, ...]:
        selected = self.tree.selection()
        if selected:
            return tuple(selected)
        focused = self.tree.focus()
        return (focused,) if focused else ()

    def row_to_tsv(self, row_id: str) -> str:
        values = self.tree.item(row_id, "values")
        return "\t".join(str(value) for value in values)

    def copy_text_to_clipboard(self, text: str, status: str) -> str:
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.status_var.set(status)
        return "break"

    def copy_current_cell(self, event: tk.Event | None = None) -> str:
        if event is not None:
            self.remember_tree_cell(event)
        if not self.last_tree_cell:
            return "break"
        row_id, column = self.last_tree_cell
        if not self.tree.exists(row_id):
            return "break"
        values = self.tree.item(row_id, "values")
        column_index = self.tree_columns.index(column)
        value = str(values[column_index]) if column_index < len(values) else ""
        return self.copy_text_to_clipboard(value, "Celda copiada al portapapeles.")

    def copy_selected_rows(self, event: tk.Event | None = None) -> str:
        rows = self.selected_or_focused_rows()
        if not rows:
            return "break"
        text = "\n".join(self.row_to_tsv(row_id) for row_id in rows)
        return self.copy_text_to_clipboard(text, f"Filas copiadas: {len(rows)}.")

    def copy_all_rows(self) -> str:
        headers = "\t".join(self.tree_headings[column] for column in self.tree_columns)
        rows = [self.row_to_tsv(row_id) for row_id in self.tree.get_children()]
        text = "\n".join([headers, *rows])
        return self.copy_text_to_clipboard(text, f"Tabla completa copiada: {len(rows)} filas.")

    def show_tree_menu(self, event: tk.Event) -> str:
        self.remember_tree_cell(event)
        row_id = self.tree.identify_row(event.y)
        if row_id and row_id not in self.tree.selection():
            self.tree.selection_set(row_id)
            self.tree.focus(row_id)
        self.tree_menu.tk_popup(event.x_root, event.y_root)
        return "break"

    def copy_sql(self) -> None:
        sql = self.sql_text.get("1.0", tk.END).strip()
        self.root.clipboard_clear()
        self.root.clipboard_append(sql)
        self.status_var.set("SQL copiado al portapapeles.")

    def save_sql(self) -> None:
        path = Path(__file__).resolve().parent / f"updates_areas_poligonos_{datetime.now().strftime('%Y%m%d_%H%M%S')}.sql"
        path.write_text(self.sql_text.get("1.0", tk.END), encoding="utf-8")
        self.status_var.set(f"SQL guardado: {path}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Ventana de auditoria de areas de poligonos vs declaraciones.")
    parser.add_argument("--env", default=None)
    parser.add_argument("--no-gui", action="store_true", help="Solo imprime resumen y SQL por stdout.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    env_path = find_env_path(args.env)
    if args.no_gui:
        env = load_env(env_path)
        cases = fetch_overflow_cases(env, print)
        print(f"Casos encontrados: {len(cases)}")
        print(build_update_sql(cases))
        return 0
    root = tk.Tk()
    AreaAuditApp(root, env_path)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
