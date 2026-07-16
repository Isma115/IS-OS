#!/usr/bin/env python3
"""Interfaz para generar INSERTs nuevos de hidrasmart_is.aw_clientes desde Excel."""

from __future__ import annotations

import datetime as dt
import math
import os
import re
import tempfile
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

import pandas as pd

try:
    import pymysql
except ImportError:  # pragma: no cover
    pymysql = None

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover
    dotenv_values = None


CENTRAL_DB = "hidrasmart_is"
TABLE_NAME = "aw_clientes"
FULL_TABLE_NAME = f"{CENTRAL_DB}.{TABLE_NAME}"
TRUTHY = {"1", "true", "yes", "y", "on", "si", "s"}

EXCEL_TO_DB = {
    "Nombre": "nombre",
    "Apellidos": "apellidos",
    "Población": "dirLocalidad",
    "CP": "dirCodigoPostal",
    "Teléfono": "telefono",
    "Segundo teléfono": "segundoTelefono",
    "Móvil": "movil",
    "Email": "email",
    "NIF": "dni",
    "Votos": "votos",
    "Comentarios": "comentarios",
    "SAT": "SAT",
    "Identificador Contable": "idContable",
    "Forma de pago": "formaPago",
    "Cuenta corriente": "cuentaCorriente",
    "Grupos Gestion": "gruposGestion",
}

INSERT_COLUMNS = [
    "idCliente",
    "nombre",
    "apellidos",
    "dni",
    "telefono",
    "segundoTelefono",
    "movil",
    "email",
    "fechaAlta",
    "fechaBaja",
    "dirCodigoPostal",
    "dirLocalidad",
    "dirNumero",
    "dirTipo",
    "dirNombre",
    "dirBloque",
    "dirEscalera",
    "dirPiso",
    "SAT",
    "idContable",
    "formaPago",
    "cuentaCorriente",
    "gruposGestion",
    "comentarios",
    "votos",
]

STREET_TYPES = {
    "C": "CALLE",
    "C.": "CALLE",
    "C/": "CALLE",
    "CALLE": "CALLE",
    "CL": "CALLE",
    "AV": "AVENIDA",
    "AV.": "AVENIDA",
    "AVDA": "AVENIDA",
    "AVDA.": "AVENIDA",
    "AVENIDA": "AVENIDA",
    "PL": "PLAZA",
    "PZA": "PLAZA",
    "PLAZA": "PLAZA",
    "PASEO": "PASEO",
    "PS": "PASEO",
    "PSO": "PASEO",
    "CM": "CAMINO",
    "CMNO": "CAMINO",
    "CAMINO": "CAMINO",
    "CTRA": "CARRETERA",
    "CRTA": "CARRETERA",
    "CARRETERA": "CARRETERA",
    "RONDA": "RONDA",
    "TRAVESIA": "TRAVESIA",
    "TRVA": "TRAVESIA",
    "BARRIO": "BARRIO",
    "APARTADO": "APARTADO",
    "APDO": "APARTADO",
    "PASEJE": "PASAJE",
    "PASAJE": "PASAJE",
}


def project_root() -> Path:
    path = Path(__file__).resolve()
    for parent in path.parents:
        if (parent / "config.json").is_file() and (parent / "PyScripts").is_dir():
            return parent
    return path.parents[3]


def clean_text(value: object) -> str | None:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value)
    text = text.replace("_x000D_", " ").strip()
    if not text:
        return None
    return re.sub(r"\s+", " ", text)


def to_int(value: object, default: int | None = None) -> int | None:
    text = clean_text(value)
    if text is None:
        return default
    cleaned = text.replace(".", "").replace(",", "")
    match = re.search(r"-?\d+", cleaned)
    if not match:
        return default
    return int(match.group(0))


def normalize_phone(value: object) -> str | None:
    text = clean_text(value)
    if text is None:
        return None
    numeric = re.fullmatch(r"\d+(?:\.0+)?", text)
    if numeric:
        return text.split(".", 1)[0]
    return text


def normalize_dni_key(value: object) -> str:
    text = clean_text(value)
    if text is None:
        return ""
    return re.sub(r"[^A-Z0-9]", "", text.upper())


def sql_escape(value: str) -> str:
    return value.replace("\\", "\\\\").replace("'", "''")


def sql_value(value: object) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, dt.date):
        return f"'{value.isoformat()}'"
    if isinstance(value, int):
        return str(value)
    text = clean_text(value)
    if text is None:
        return "NULL"
    return f"'{sql_escape(text)}'"


def quote_identifier(value: str) -> str:
    if not re.fullmatch(r"[A-Za-z0-9_]+", value):
        raise ValueError(f"Identificador SQL invalido: {value!r}")
    return f"`{value}`"


def split_address(address_raw: object) -> dict[str, object]:
    address = clean_text(address_raw) or "SIN DIRECCION"
    upper = address.upper()

    left, right = upper, ""
    if "," in upper:
        left, right = [chunk.strip() for chunk in upper.split(",", 1)]

    left_parts = left.split()
    first = re.sub(r"[^A-Z/.]", "", left_parts[0]) if left_parts else ""
    street_type = STREET_TYPES.get(first, "CALLE")

    if first in STREET_TYPES and len(left_parts) > 1:
        street_name = " ".join(left_parts[1:])
    else:
        street_name = left

    number_source = f"{right} {upper}".strip()
    m_number = re.search(r"(?:N[ºO]?\s*)?(\d{1,5})", number_source)
    street_number = int(m_number.group(1)) if m_number else 0

    block = None
    stair = None
    floor = None

    block_match = re.search(r"\b(?:BLQ|BLOQUE|PORTAL)\s*([A-Z0-9-]+)", upper)
    if block_match:
        block = block_match.group(1)

    stair_match = re.search(r"\b(?:ESC|ESCALERA)\s*([A-Z0-9-]+)", upper)
    if stair_match:
        stair = stair_match.group(1)

    floor_match = re.search(r"\b(?:PISO|BAJO|ENT|ATICO|ÁTICO|\d+º\s*[A-Z]?)\b", upper)
    if floor_match:
        floor = floor_match.group(0)

    return {
        "dirTipo": street_type,
        "dirNombre": street_name[:45],
        "dirNumero": street_number,
        "dirBloque": block,
        "dirEscalera": stair,
        "dirPiso": floor,
    }


def row_to_record(row: pd.Series, fecha_alta: dt.date) -> dict[str, object]:
    out: dict[str, object] = {}

    for excel_col, db_col in EXCEL_TO_DB.items():
        out[db_col] = row.get(excel_col)

    out.update(split_address(row.get("Dirección")))
    out["idCliente"] = to_int(row.get("Número de usuario"), default=None)
    out["dirCodigoPostal"] = to_int(out.get("dirCodigoPostal"), default=0)
    out["dirNumero"] = to_int(out.get("dirNumero"), default=0)
    out["SAT"] = to_int(out.get("SAT"), default=0)
    out["votos"] = to_int(out.get("votos"), default=0)
    out["idContable"] = to_int(out.get("idContable"), default=None)
    out["fechaAlta"] = fecha_alta
    out["fechaBaja"] = None

    original_nombre = clean_text(out.get("nombre"))
    original_apellidos = clean_text(out.get("apellidos")) or None
    if original_nombre is None and original_apellidos is not None:
        out["nombre"] = original_apellidos
        out["apellidos"] = None
    else:
        out["nombre"] = original_nombre or "SIN_NOMBRE"
        out["apellidos"] = original_apellidos

    out["dni"] = clean_text(out.get("dni")) or "SIN_DNI"
    out["dirLocalidad"] = clean_text(out.get("dirLocalidad")) or "SIN_LOCALIDAD"
    out["dirTipo"] = clean_text(out.get("dirTipo")) or "CALLE"
    out["dirNombre"] = (clean_text(out.get("dirNombre")) or "SIN_DIRECCION")[:45]

    for optional_text in [
        "email",
        "dirBloque",
        "dirEscalera",
        "dirPiso",
        "formaPago",
        "cuentaCorriente",
        "gruposGestion",
        "comentarios",
    ]:
        out[optional_text] = clean_text(out.get(optional_text))

    out["telefono"] = normalize_phone(out.get("telefono"))
    out["segundoTelefono"] = normalize_phone(out.get("segundoTelefono"))
    out["movil"] = normalize_phone(out.get("movil"))
    return out


def build_insert(record: dict[str, object], sql_columns: list[str]) -> str:
    values = [sql_value(record.get(column)) for column in INSERT_COLUMNS]
    column_sql = ", ".join(quote_identifier(column) for column in sql_columns)
    return (
        f"INSERT INTO {quote_identifier(CENTRAL_DB)}.{quote_identifier(TABLE_NAME)} ({column_sql})\n"
        f"VALUES ({', '.join(values)});"
    )


def fallback_dotenv_values(path: Path) -> dict[str, str]:
    env: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        env[key.strip()] = value.strip().strip('"').strip("'")
    return env


def find_env_path() -> Path:
    root = project_root()
    candidates = [
        os.environ.get("HIDRASMART_ENV_PATH"),
        os.environ.get("HIDRASMART_GLOBAL_ENV"),
        str(root / ".env"),
        str(Path.cwd() / ".env"),
    ]
    for raw_path in candidates:
        if not raw_path:
            continue
        path = Path(raw_path).expanduser()
        if path.is_file():
            return path.resolve()
    raise FileNotFoundError("No se encontro el .env del proyecto.")


def load_env(path: Path) -> dict[str, Any]:
    env = dict(dotenv_values(path)) if dotenv_values else fallback_dotenv_values(path)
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
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(pem_value.replace("\\n", "\n"))
        return {"ca": temp_path}, temp_path
    return {"ca": pem_value}, None


def connect_mysql() -> tuple[Any, str | None]:
    if pymysql is None:
        raise RuntimeError("Falta pymysql. Instala con: python3 -m pip install pymysql")
    env = load_env(find_env_path())
    ssl_config, temp_pem = build_ssl_config(env)
    conn = pymysql.connect(
        host=env["_MYSQL_HOST"],
        port=int(env.get("AZURE_MYSQL_PORT", 3306)),
        user=env["_MYSQL_USER"],
        password=env["_MYSQL_PASSWORD"],
        database=CENTRAL_DB,
        charset="utf8mb4",
        cursorclass=pymysql.cursors.DictCursor,
        ssl=ssl_config,
    )
    return conn, temp_pem


def cleanup_temp_pem(temp_pem: str | None) -> None:
    if temp_pem:
        try:
            Path(temp_pem).unlink(missing_ok=True)
        except OSError:
            pass


def fetch_existing_clients() -> tuple[set[int], dict[str, int], list[str]]:
    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql()
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT COLUMN_NAME
                FROM INFORMATION_SCHEMA.COLUMNS
                WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
                ORDER BY ORDINAL_POSITION
                """,
                (CENTRAL_DB, TABLE_NAME),
            )
            live_columns = [str(row["COLUMN_NAME"]) for row in cur.fetchall()]
            by_lower = {column.lower(): column for column in live_columns}
            missing = [column for column in INSERT_COLUMNS if column.lower() not in by_lower]
            if missing:
                raise ValueError(f"Faltan columnas en {FULL_TABLE_NAME}: {', '.join(missing)}")
            insert_columns = [by_lower[column.lower()] for column in INSERT_COLUMNS]

            cur.execute(f"SELECT idCliente, dni FROM {quote_identifier(TABLE_NAME)}")
            existing_ids: set[int] = set()
            existing_dnis: dict[str, int] = {}
            for row in cur.fetchall():
                client_id = to_int(row.get("idCliente"))
                if client_id is None:
                    continue
                existing_ids.add(client_id)
                dni_key = normalize_dni_key(row.get("dni"))
                if dni_key:
                    existing_dnis.setdefault(dni_key, client_id)
            return existing_ids, existing_dnis, insert_columns
    finally:
        if conn is not None:
            conn.close()
        cleanup_temp_pem(temp_pem)


def read_excel_records(excel_path: Path, sheet: str, fecha_alta: dt.date) -> list[dict[str, object]]:
    sheet_name: str | int = sheet.strip() or "0"
    if isinstance(sheet_name, str) and re.fullmatch(r"\d+", sheet_name):
        sheet_name = int(sheet_name)
    df = pd.read_excel(excel_path, sheet_name=sheet_name)
    required_excel = set(EXCEL_TO_DB.keys()) | {"Dirección", "Número de usuario"}
    missing_cols = sorted(required_excel - set(df.columns))
    if missing_cols:
        raise ValueError("Faltan columnas en el Excel: " + ", ".join(missing_cols))

    records: list[dict[str, object]] = []
    for _, row in df.iterrows():
        record = row_to_record(row, fecha_alta=fecha_alta)
        if record.get("idCliente") is not None:
            records.append(record)
    return records


def generate_new_client_inserts(excel_path: Path, sheet: str, fecha_alta: dt.date) -> tuple[str, dict[str, int]]:
    records = read_excel_records(excel_path, sheet, fecha_alta)
    existing_ids, existing_dnis, insert_columns = fetch_existing_clients()

    new_records: list[dict[str, object]] = []
    skipped_by_id = 0
    skipped_by_dni = 0
    skipped_duplicate_dni = 0
    insert_dnis: dict[str, int] = {}

    for record in sorted(records, key=lambda item: int(item["idCliente"])):
        client_id = int(record["idCliente"])
        if client_id in existing_ids:
            skipped_by_id += 1
            continue

        dni_key = normalize_dni_key(record.get("dni"))
        if dni_key and existing_dnis.get(dni_key) is not None:
            skipped_by_dni += 1
            continue
        if dni_key and dni_key != "SIN_DNI" and dni_key in insert_dnis:
            skipped_duplicate_dni += 1
            continue
        if dni_key and dni_key != "SIN_DNI":
            insert_dnis[dni_key] = client_id
        new_records.append(record)

    if new_records:
        sql = "\n\n".join(build_insert(record, insert_columns) for record in new_records)
    else:
        sql = "-- No hay clientes nuevos para insertar."

    stats = {
        "excel": len(records),
        "nuevos": len(new_records),
        "existentes_id": skipped_by_id,
        "existentes_dni": skipped_by_dni,
        "duplicados_lote": skipped_duplicate_dni,
    }
    return sql, stats


class ImportarClientesWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Importar Clientes")
        self.root.geometry("1200x760")
        self.root.minsize(880, 620)

        self.excel_var = tk.StringVar()
        self.sheet_var = tk.StringVar(value="0")
        self.fecha_alta_var = tk.StringVar(value=dt.date.today().isoformat())
        self.status_var = tk.StringVar(value="")

        self._build_ui()

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        controls = ttk.Frame(self.root, padding=12)
        controls.grid(row=0, column=0, sticky="ew")
        controls.columnconfigure(1, weight=1)

        ttk.Label(controls, text="Excel").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(controls, textvariable=self.excel_var).grid(
            row=0, column=1, sticky="ew", padx=(8, 8), pady=3
        )
        ttk.Button(controls, text="Buscar...", command=self.select_excel).grid(
            row=0, column=2, sticky="ew", pady=3
        )
        ttk.Button(controls, text="Generar INSERTs", command=self.generate_sql).grid(
            row=0, column=3, sticky="ew", padx=(8, 0), pady=3
        )

        ttk.Label(controls, text="Hoja").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(controls, textvariable=self.sheet_var, width=18).grid(
            row=1, column=1, sticky="w", padx=(8, 16), pady=3
        )
        ttk.Label(controls, text="Fecha alta").grid(row=1, column=2, sticky="e", pady=3)
        ttk.Entry(controls, textvariable=self.fecha_alta_var, width=14).grid(
            row=1, column=3, sticky="w", padx=(8, 0), pady=3
        )

        output_frame = ttk.Frame(self.root, padding=(12, 0, 12, 8))
        output_frame.grid(row=1, column=0, sticky="nsew")
        output_frame.columnconfigure(0, weight=1)
        output_frame.rowconfigure(0, weight=1)

        self.sql_text = tk.Text(output_frame, wrap="none", undo=True)
        y_scroll = ttk.Scrollbar(output_frame, orient="vertical", command=self.sql_text.yview)
        x_scroll = ttk.Scrollbar(output_frame, orient="horizontal", command=self.sql_text.xview)
        self.sql_text.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.sql_text.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        bottom = ttk.Frame(self.root, padding=(12, 0, 12, 10))
        bottom.grid(row=2, column=0, sticky="ew")
        bottom.columnconfigure(0, weight=1)
        ttk.Label(bottom, textvariable=self.status_var, anchor="w").grid(row=0, column=0, sticky="ew")
        ttk.Button(bottom, text="Copiar", command=self.copy_sql).grid(row=0, column=1, sticky="e")
        ttk.Button(bottom, text="Limpiar", command=self.clear_sql).grid(
            row=0, column=2, sticky="e", padx=(8, 0)
        )

    def select_excel(self) -> None:
        current = Path(self.excel_var.get()).expanduser() if self.excel_var.get() else project_root()
        initial_dir = current.parent if current.is_file() else current
        selected = filedialog.askopenfilename(
            title="Seleccionar Excel de clientes",
            initialdir=str(initial_dir if initial_dir.exists() else project_root()),
            filetypes=(("Excel", "*.xlsx *.xls"), ("Todos", "*.*")),
        )
        if selected:
            self.excel_var.set(selected)

    def generate_sql(self) -> None:
        excel_path = Path(self.excel_var.get()).expanduser()
        if not excel_path.is_file():
            messagebox.showwarning("Sin Excel", "Selecciona un Excel valido.")
            return
        try:
            fecha_alta = dt.date.fromisoformat(self.fecha_alta_var.get().strip())
        except ValueError:
            messagebox.showwarning("Fecha invalida", "La fecha alta debe tener formato YYYY-MM-DD.")
            return

        self.status_var.set("Generando...")
        self.root.update_idletasks()
        try:
            sql, stats = generate_new_client_inserts(excel_path, self.sheet_var.get(), fecha_alta)
        except Exception as exc:
            self.status_var.set("Error")
            messagebox.showerror("Error generando INSERTs", str(exc))
            return

        self.sql_text.delete("1.0", tk.END)
        self.sql_text.insert("1.0", sql)
        self.status_var.set(
            "Excel: {excel} | Nuevos: {nuevos} | Ya existentes id: {existentes_id} | "
            "Ya existentes DNI: {existentes_dni} | Duplicados lote: {duplicados_lote}".format(**stats)
        )

    def copy_sql(self) -> None:
        sql = self.sql_text.get("1.0", tk.END).strip()
        self.root.clipboard_clear()
        self.root.clipboard_append(sql)
        self.status_var.set("SQL copiado")

    def clear_sql(self) -> None:
        self.sql_text.delete("1.0", tk.END)
        self.status_var.set("")


def main() -> int:
    root = tk.Tk()
    try:
        ImportarClientesWindow(root)
    except Exception as exc:
        messagebox.showerror("Error inicializando", str(exc))
        return 1
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
