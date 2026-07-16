#!/usr/bin/env python3
"""Muestra en una tabla los atributos de un shapefile y genera INSERTs/UPDATEs."""

from __future__ import annotations

import re
import os
import tempfile
import json
import tkinter as tk
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

try:
    import shapefile
except ImportError:
    raise SystemExit("Falta pyshp. Instala con: python3 -m pip install pyshp")

try:
    import pymysql
except ImportError:  # pragma: no cover
    pymysql = None

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover
    dotenv_values = None

from pyproj import CRS, Transformer
from shapely.geometry import MultiPolygon, Polygon
from shapely.geometry import shape as shapely_shape
from shapely.ops import transform as shapely_transform
from shapely.wkt import dumps as wkt_dumps


IDENTIFIER_RE = re.compile(r"^[A-Za-z0-9_]+$")
TRUTHY = {"1", "true", "yes", "y", "on", "si", "s"}


def project_root() -> Path:
    path = Path(__file__).resolve()
    for parent in path.parents:
        if (parent / "config.json").is_file() and (parent / "PyScripts").is_dir():
            return parent
    return path.parents[3]


def find_env_path() -> Path:
    candidates = [
        os.environ.get("HIDRASMART_ENV_PATH"),
        os.environ.get("HIDRASMART_GLOBAL_ENV"),
        str(project_root() / ".env"),
        str(Path.cwd() / ".env"),
    ]
    for raw_path in candidates:
        if not raw_path:
            continue
        path = Path(raw_path).expanduser()
        if path.is_file():
            return path.resolve()
    raise FileNotFoundError("No se encontro el .env del proyecto.")


def fallback_dotenv_values(path: Path) -> dict[str, str]:
    env: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        env[key.strip()] = value.strip().strip('"').strip("'")
    return env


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


def connect_mysql(database: str | None = None) -> tuple[Any, str | None, Path]:
    if pymysql is None:
        raise RuntimeError("Falta pymysql. Instala con: python3 -m pip install pymysql")
    env_path = find_env_path()
    env = load_env(env_path)
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "charset": "utf8mb4",
        "cursorclass": pymysql.cursors.DictCursor,
        "ssl": ssl_config,
    }
    if database:
        kwargs["database"] = database
    return pymysql.connect(**kwargs), temp_pem, env_path


def cleanup_temp_pem(temp_pem: str | None) -> None:
    if temp_pem:
        try:
            Path(temp_pem).unlink(missing_ok=True)
        except OSError:
            pass


def fetch_table_columns(database: str, table: str) -> list[str]:
    validate_identifier(database, "Base de datos")
    validate_identifier(table, "Tabla")
    conn, temp_pem, _env_path = connect_mysql()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT COLUMN_NAME
                FROM INFORMATION_SCHEMA.COLUMNS
                WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
                ORDER BY ORDINAL_POSITION
                """,
                (database, table),
            )
            rows = cur.fetchall()
    finally:
        conn.close()
        cleanup_temp_pem(temp_pem)
    return [str(row["COLUMN_NAME"]) for row in rows]


def quote_identifier(value: str) -> str:
    validate_identifier(value, "Identificador")
    return f"`{value}`"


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


def load_shapefile_data(
    shp_path: Path, encoding: str
) -> tuple[list[str], list[list[str]], list[Any]]:
    with shapefile.Reader(str(shp_path), encoding=encoding) as reader:
        fields = [field[0] for field in reader.fields[1:]]
        rows: list[list[str]] = []
        shapes: list[Any] = []
        for shape_record in reader.iterShapeRecords():
            rows.append([str(v) if v is not None else "" for v in shape_record.record])
            shapes.append(shape_record.shape)
    return fields, rows, shapes


def load_shapefile_data_auto(shp_path: Path) -> tuple[str, list[str], list[list[str]], list[Any]]:
    last_error: UnicodeDecodeError | None = None
    for encoding in encoding_candidates(shp_path):
        try:
            fields, rows, shapes = load_shapefile_data(shp_path, encoding)
            return encoding, fields, rows, shapes
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    if last_error is not None:
        raise last_error
    raise UnicodeDecodeError("shapefile", b"", 0, 1, "no se pudo detectar encoding")


def build_transformer(shp_path: Path) -> Any:
    prj_path = shp_path.with_suffix(".PRJ")
    if not prj_path.exists():
        prj_path = shp_path.with_suffix(".prj")
    if not prj_path.exists():
        raise FileNotFoundError(f"No existe el archivo de proyeccion: {prj_path}")
    source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8"))
    return Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True).transform


def force_multipolygon(geometry: Any) -> MultiPolygon:
    if geometry is None or geometry.is_empty:
        raise ValueError("Geometria vacia")
    if isinstance(geometry, MultiPolygon):
        return geometry
    if isinstance(geometry, Polygon):
        return MultiPolygon([geometry])
    polygons = [p for p in getattr(geometry, "geoms", []) if isinstance(p, Polygon)]
    if polygons:
        return MultiPolygon(polygons)
    raise ValueError(f"Geometria no poligonal: {geometry.geom_type}")


def shape_to_multipolygon_wkt(shape_object: Any, transformer: Any) -> str:
    geometry = shapely_shape(shape_object.__geo_interface__)
    geometry_4326 = shapely_transform(transformer, geometry)
    multipolygon = force_multipolygon(geometry_4326)
    return wkt_dumps(multipolygon, rounding_precision=15, trim=True)


def validate_identifier(value: str, label: str) -> str:
    if not IDENTIFIER_RE.fullmatch(value):
        raise ValueError(f"{label} invalido para SQL: {value!r}")
    return value


def sql_string(value: Any) -> str:
    return "'" + str(value).replace("\\", "\\\\").replace("'", "''") + "'"


def sql_nullable_string(value: Any) -> str:
    text = str(value or "").strip()
    return sql_string(text) if text else "NULL"


def sql_number(value: Any) -> str:
    if value in (None, ""):
        return "NULL"
    text = str(value).strip().replace(",", ".")
    if not text:
        return "NULL"
    try:
        number = float(text)
    except ValueError:
        return "NULL"
    return str(int(number)) if number.is_integer() else str(number)


def sql_geometry(wkt: str) -> str:
    return f"ST_GeomFromText({sql_string(wkt)}, 4326)"


def normalize_compare_value(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bytes):
        return value.hex()
    return str(value).strip()


def values_match(shp_value: Any, db_value: Any) -> bool:
    left = normalize_compare_value(shp_value)
    right = normalize_compare_value(db_value)
    if left == right:
        return True
    if not left and not right:
        return True
    try:
        return Decimal(left.replace(",", ".")) == Decimal(right.replace(",", "."))
    except (InvalidOperation, ValueError):
        return False


def format_report_value(value: Any, limit: int = 90) -> str:
    text = normalize_compare_value(value).replace("\n", "\\n")
    if len(text) > limit:
        return text[: limit - 3] + "..."
    return text


def format_db_record_lines(record: dict[str, Any], mapped_columns: set[str]) -> list[str]:
    lines: list[str] = []
    for column, value in record.items():
        marker = "*" if column in mapped_columns else " "
        lines.append(f"  {marker} {column}: {format_report_value(value, limit=140)}")
    return lines


def disable_combobox_mousewheel(combo: ttk.Combobox) -> ttk.Combobox:
    def block_mousewheel(_event: tk.Event) -> str:
        return "break"

    combo.bind("<MouseWheel>", block_mousewheel)
    combo.bind("<Button-4>", block_mousewheel)
    combo.bind("<Button-5>", block_mousewheel)
    return combo


def bind_mousewheel_to_canvas(widget: tk.Widget, canvas: tk.Canvas) -> None:
    def scroll_canvas(event: tk.Event) -> str:
        event_num = getattr(event, "num", None)
        if event_num == 4:
            units = -1
        elif event_num == 5:
            units = 1
        else:
            delta = getattr(event, "delta", 0)
            units = -1 if delta > 0 else 1
        canvas.yview_scroll(units, "units")
        return "break"

    widget.bind("<MouseWheel>", scroll_canvas)
    widget.bind("<Button-4>", scroll_canvas)
    widget.bind("<Button-5>", scroll_canvas)


class VerShapefileWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Comparar SHP y BBDD")
        self.root.geometry("1200x900")
        self.root.minsize(900, 700)

        self.shp_var = tk.StringVar()
        self.status_var = tk.StringVar(value="")
        self.database_var = tk.StringVar(value="hidrasmart_is_b1")
        self.table_var = tk.StringVar(value="ge_parcelas")
        self.id_column_var = tk.StringVar()

        self.fields: list[str] = []
        self.rows: list[list[str]] = []
        self.shapes: list[Any] = []
        self.db_columns: list[str] = []
        self.column_mappings: list[tuple[str, str, bool]] = []
        self.column_mappings_var = tk.StringVar()
        self._syncing_column_mappings_var = False
        self.mapping_status_var = tk.StringVar(value="")
        self.column_mappings_var.trace_add("write", self._on_column_mappings_var_changed)
        self.database_var.trace_add("write", self._on_db_target_changed)
        self.table_var.trace_add("write", self._on_db_target_changed)

        self._build_ui()

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)
        self.root.rowconfigure(3, weight=1)

        form = ttk.Frame(self.root, padding=12)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="SHP").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(form, textvariable=self.shp_var).grid(
            row=0, column=1, sticky="ew", padx=(8, 8), pady=4
        )
        ttk.Button(form, text="Buscar...", command=self.select_shp).grid(
            row=0, column=2, sticky="ew", pady=4
        )
        ttk.Button(form, text="Cargar", command=self.load_shp).grid(
            row=0, column=3, sticky="ew", pady=4
        )

        ttk.Separator(form, orient="horizontal").grid(row=1, column=0, columnspan=4, sticky="ew", pady=6)

        table_frame = ttk.Frame(self.root, padding=(12, 0, 12, 4))
        table_frame.grid(row=1, column=0, sticky="nsew")
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(table_frame, show="headings")
        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        mapping_frame = ttk.Frame(self.root, padding=(12, 4, 12, 4))
        mapping_frame.grid(row=2, column=0, sticky="ew", padx=12, pady=4)
        mapping_frame.columnconfigure(0, weight=1)

        ttk.Button(mapping_frame, text="Mapeo", command=self.open_mapping_modal).grid(
            row=0, column=0, sticky="e"
        )

        sql_form = ttk.Frame(self.root, padding=(12, 0, 12, 4))
        sql_form.grid(row=3, column=0, sticky="nsew")
        sql_form.columnconfigure(0, weight=1)
        sql_form.rowconfigure(1, weight=1)

        controls = ttk.Frame(sql_form)
        controls.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        controls.columnconfigure(10, weight=1)

        ttk.Label(controls, text="BBDD").grid(row=0, column=0, sticky="w")
        ttk.Entry(controls, textvariable=self.database_var, width=20).grid(
            row=0, column=1, sticky="w", padx=(4, 10)
        )
        ttk.Label(controls, text="Tabla").grid(row=0, column=2, sticky="w")
        ttk.Entry(controls, textvariable=self.table_var, width=20).grid(
            row=0, column=3, sticky="w", padx=(4, 10)
        )
        ttk.Label(controls, text="ID").grid(row=0, column=4, sticky="w")
        self.id_combo = ttk.Combobox(
            controls, textvariable=self.id_column_var, state="readonly", width=16
        )
        disable_combobox_mousewheel(self.id_combo)
        self.id_combo.grid(row=0, column=5, sticky="w", padx=(4, 10))

        ttk.Button(controls, text="Comparar", command=self.compare_selected_record).grid(
            row=0, column=6, sticky="w"
        )
        ttk.Button(controls, text="INSERTs", command=self.generate_inserts).grid(
            row=0, column=7, sticky="w", padx=(6, 0)
        )
        ttk.Button(controls, text="UPDATEs", command=self.generate_updates).grid(
            row=0, column=8, sticky="w", padx=(6, 0)
        )

        db_frame = ttk.Frame(sql_form, padding=4)
        db_frame.grid(row=1, column=0, sticky="nsew")
        db_frame.columnconfigure(0, weight=1)
        db_frame.rowconfigure(0, weight=1)

        self.db_tree = ttk.Treeview(db_frame, show="headings")
        db_y = ttk.Scrollbar(db_frame, orient="vertical", command=self.db_tree.yview)
        db_x = ttk.Scrollbar(db_frame, orient="horizontal", command=self.db_tree.xview)
        self.db_tree.configure(yscrollcommand=db_y.set, xscrollcommand=db_x.set)
        self.db_tree.grid(row=0, column=0, sticky="nsew")
        db_y.grid(row=0, column=1, sticky="ns")
        db_x.grid(row=1, column=0, sticky="ew")

        ttk.Label(self.root, textvariable=self.status_var, anchor="w", padding=(12, 4)).grid(
            row=4, column=0, sticky="ew"
        )

    def _on_db_target_changed(self, *_args: object) -> None:
        self.db_columns = []
        self._update_mapping_status()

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
            encoding, fields, rows, shapes = load_shapefile_data_auto(shp_path)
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
        self.shapes = shapes

        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = fields

        for field in fields:
            self.tree.heading(field, text=field, anchor="w")
            self.tree.column(field, width=140, minwidth=60, anchor="w")

        for row in rows:
            self.tree.insert("", tk.END, values=row)

        self._build_column_mapping(fields)

        self.id_combo["values"] = fields
        if fields:
            id_candidates = [f for f in fields if f.upper() in ("ID", "OBJECTID", "FID", "GID")]
            if id_candidates:
                self.id_column_var.set(id_candidates[0])
            else:
                self.id_column_var.set(fields[0])

        self.status_var.set(f"SHP: {len(rows)}")

    def _build_column_mapping(self, fields: list[str]) -> None:
        previous = {shp: (db, active) for shp, db, active in self.column_mappings}
        mappings: list[tuple[str, str, bool]] = []
        for field in fields:
            if field in previous:
                db_name, active = previous[field]
                if self.db_columns and db_name not in self.db_columns:
                    db_name = self._default_db_column_for_shp(field)
                    active = bool(db_name)
            else:
                db_name = self._default_db_column_for_shp(field)
                active = bool(db_name)
            mappings.append((field, db_name, active))
        self.column_mappings = mappings
        self._sync_column_mappings_var()
        self._update_mapping_status()

    def _serialize_column_mappings(self) -> str:
        data = [
            {"shp": shp_field, "db": db_name, "active": bool(active)}
            for shp_field, db_name, active in self.column_mappings
        ]
        return json.dumps(data, ensure_ascii=True, separators=(",", ":"))

    def _deserialize_column_mappings(self, raw: str) -> list[tuple[str, str, bool]]:
        if not raw.strip():
            return []
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            return []
        if not isinstance(data, list):
            return []
        mappings: list[tuple[str, str, bool]] = []
        for item in data:
            if not isinstance(item, dict):
                continue
            shp_field = str(item.get("shp") or "").strip()
            db_name = str(item.get("db") or "").strip()
            active = bool(item.get("active"))
            if shp_field:
                mappings.append((shp_field, db_name, active))
        return mappings

    def _sync_column_mappings_var(self) -> None:
        serialized = self._serialize_column_mappings()
        if self.column_mappings_var.get() == serialized:
            return
        self._syncing_column_mappings_var = True
        try:
            self.column_mappings_var.set(serialized)
        finally:
            self._syncing_column_mappings_var = False

    def _request_config_save(self) -> None:
        save_config = getattr(self, "_hidrasmart_save_config", None)
        if not callable(save_config):
            return
        try:
            save_config()
        except tk.TclError:
            self.root.after_idle(save_config)

    def _on_column_mappings_var_changed(self, *_args: object) -> None:
        if self._syncing_column_mappings_var:
            return
        restored = self._deserialize_column_mappings(self.column_mappings_var.get())
        if not restored:
            return
        self.column_mappings = restored
        if self.fields:
            self._build_column_mapping(self.fields)
        else:
            self._update_mapping_status()

    def _default_db_column_for_shp(self, shp_field: str) -> str:
        if not self.db_columns:
            return shp_field
        if shp_field in self.db_columns:
            return shp_field
        lower_map = {column.lower(): column for column in self.db_columns}
        return lower_map.get(shp_field.lower(), "")

    def _update_mapping_status(self) -> None:
        active = [(shp, db) for shp, db, enabled in self.column_mappings if enabled and db]
        if not self.fields:
            self.mapping_status_var.set("")
        else:
            self.mapping_status_var.set(f"Mapeo: {len(active)}")

    def _get_column_mapping(self) -> dict[str, str]:
        mapping: dict[str, str] = {}
        for shp_field, db_name, active in self.column_mappings:
            if not active:
                continue
            shp_name = shp_field.strip()
            db_name = db_name.strip()
            if shp_name and db_name:
                mapping[shp_name] = db_name
        return mapping

    def _load_db_columns(self) -> list[str]:
        database = self.database_var.get().strip()
        table = self.table_var.get().strip()
        if not database or not table:
            raise ValueError("Indica Base datos y Tabla antes de abrir el mapeo.")
        columns = fetch_table_columns(database, table)
        if not columns:
            raise ValueError(f"No se encontraron columnas para {database}.{table}.")
        self.db_columns = columns
        self._build_column_mapping(self.fields)
        return columns

    def open_mapping_modal(self) -> None:
        if not self.fields:
            messagebox.showwarning("Sin datos", "Carga un shapefile primero.")
            return

        try:
            db_columns = self._load_db_columns()
        except Exception as exc:
            messagebox.showerror("Error cargando columnas BBDD", str(exc))
            return

        modal = tk.Toplevel(self.root)
        modal.title("Mapeo")
        modal.transient(self.root)
        modal.grab_set()
        modal.geometry("720x620")
        modal.minsize(620, 420)
        modal.columnconfigure(0, weight=1)
        modal.rowconfigure(1, weight=1)

        header = ttk.Frame(modal, padding=(12, 12, 12, 4))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(1, weight=1)
        ttk.Label(header, text="SHP").grid(row=0, column=1, sticky="w", padx=(8, 8))
        ttk.Label(header, text="BBDD").grid(row=0, column=2, sticky="w", padx=(8, 0))

        container = ttk.Frame(modal, padding=(12, 0, 12, 8))
        container.grid(row=1, column=0, sticky="nsew")
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=1)

        canvas = tk.Canvas(container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        rows_frame = ttk.Frame(canvas)
        rows_frame.columnconfigure(1, weight=1)
        rows_frame.columnconfigure(2, weight=1)
        window_id = canvas.create_window((0, 0), window=rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        def sync_scroll_region(_event: tk.Event | None = None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def sync_width(event: tk.Event) -> None:
            canvas.itemconfigure(window_id, width=event.width)

        rows_frame.bind("<Configure>", sync_scroll_region)
        canvas.bind("<Configure>", sync_width)
        bind_mousewheel_to_canvas(canvas, canvas)
        bind_mousewheel_to_canvas(rows_frame, canvas)

        row_vars: list[tuple[tk.BooleanVar, tk.StringVar, tk.StringVar]] = []
        for idx, (shp_field, db_field, active) in enumerate(self.column_mappings):
            enabled_var = tk.BooleanVar(value=active)
            shp_var = tk.StringVar(value=shp_field)
            default_db_field = (
                db_field if db_field in db_columns else self._default_db_column_for_shp(shp_field)
            )
            db_var = tk.StringVar(value=default_db_field)
            enabled_check = ttk.Checkbutton(rows_frame, variable=enabled_var)
            enabled_check.grid(
                row=idx, column=0, sticky="w", padx=(0, 8), pady=3
            )
            bind_mousewheel_to_canvas(enabled_check, canvas)
            shp_combo = ttk.Combobox(
                rows_frame,
                textvariable=shp_var,
                values=self.fields,
                state="readonly",
            )
            bind_mousewheel_to_canvas(shp_combo, canvas)
            shp_combo.grid(row=idx, column=1, sticky="ew", padx=(0, 10), pady=3)
            db_combo = ttk.Combobox(
                rows_frame,
                textvariable=db_var,
                values=db_columns,
                state="readonly",
            )
            bind_mousewheel_to_canvas(db_combo, canvas)
            db_combo.grid(row=idx, column=2, sticky="ew", pady=3)
            row_vars.append((enabled_var, shp_var, db_var))

        buttons = ttk.Frame(modal, padding=(12, 0, 12, 12))
        buttons.grid(row=2, column=0, sticky="ew")
        buttons.columnconfigure(0, weight=1)

        def save_mapping() -> None:
            selected: list[tuple[str, str, bool]] = []
            seen_shp: set[str] = set()
            seen_db: set[str] = set()
            for enabled_var, shp_var, db_var in row_vars:
                shp_name = shp_var.get().strip()
                db_name = db_var.get().strip()
                active = bool(enabled_var.get() and shp_name and db_name)
                if active:
                    if shp_name in seen_shp:
                        messagebox.showwarning("Mapeo duplicado", f"La columna SHP esta repetida: {shp_name}")
                        return
                    if db_name in seen_db:
                        messagebox.showwarning("Mapeo duplicado", f"La columna BBDD esta repetida: {db_name}")
                        return
                    seen_shp.add(shp_name)
                    seen_db.add(db_name)
                selected.append((shp_name, db_name, active))
            self.column_mappings = selected
            self._sync_column_mappings_var()
            self._update_mapping_status()
            self._request_config_save()
            modal.destroy()

        ttk.Button(buttons, text="Cancelar", command=modal.destroy).grid(row=0, column=1, sticky="e")
        ttk.Button(buttons, text="Guardar", command=save_mapping).grid(
            row=0, column=2, sticky="e", padx=(8, 0)
        )

    def _prepare_generation(self) -> tuple[str, str, dict[str, str], str, Any] | None:
        if not self.fields or not self.rows:
            messagebox.showwarning("Sin datos", "Carga un shapefile primero.")
            return None

        shp_path = Path(self.shp_var.get()).expanduser()
        database = self.database_var.get().strip()
        table = self.table_var.get().strip()

        try:
            validate_identifier(database, "Base de datos")
            validate_identifier(table, "Tabla")
        except ValueError as exc:
            messagebox.showerror("Error", str(exc))
            return None

        try:
            mapping = self._get_column_mapping()
            if not mapping:
                raise ValueError("No hay columnas mapeadas.")
            for db_name in mapping.values():
                validate_identifier(db_name, "Columna BD")
            transformer = build_transformer(shp_path)
        except Exception as exc:
            messagebox.showerror("Error", str(exc))
            return None

        return database, table, mapping, shp_path, transformer

    def _build_wkt_list(self, transformer: Any) -> tuple[list[str], int]:
        wkt_list: list[str] = []
        error_count = 0
        for shape_obj in self.shapes:
            try:
                wkt_list.append(shape_to_multipolygon_wkt(shape_obj, transformer))
            except Exception:
                wkt_list.append("")
                error_count += 1
        return wkt_list, error_count

    def _selected_shp_record(self) -> tuple[int, dict[str, str]] | None:
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Sin registro", "Selecciona un registro del shapefile en la tabla.")
            return None
        item_id = selected[0]
        values = list(self.tree.item(item_id, "values"))
        row_index = self.tree.index(item_id)
        return row_index, {
            field: str(values[idx]) if idx < len(values) else ""
            for idx, field in enumerate(self.fields)
        }

    def _on_tree_double_click(self, event: tk.Event) -> str:
        row_id = self.tree.identify_row(event.y)
        if row_id:
            self.tree.selection_set(row_id)
            self.tree.focus(row_id)
            self.compare_selected_record()
        return "break"

    def _clear_db_results(self) -> None:
        self.db_tree.delete(*self.db_tree.get_children())
        self.db_tree["columns"] = ()

    def _populate_db_results(self, rows: list[dict[str, Any]], mapped_columns: set[str]) -> None:
        self._clear_db_results()
        if not rows:
            return

        columns = list(rows[0].keys())
        self.db_tree["columns"] = columns
        for column in columns:
            title = f"* {column}" if column in mapped_columns else column
            self.db_tree.heading(column, text=title, anchor="w")
            width = max(90, min(260, len(title) * 11))
            self.db_tree.column(column, width=width, minwidth=60, anchor="w")

        for row in rows:
            values = [format_report_value(row.get(column), limit=180) for column in columns]
            self.db_tree.insert("", tk.END, values=values)

    def _show_sql_output(self, title: str, sql: str) -> None:
        modal = tk.Toplevel(self.root)
        modal.title(title)
        modal.geometry("1000x700")
        modal.minsize(700, 420)
        modal.columnconfigure(0, weight=1)
        modal.rowconfigure(0, weight=1)

        frame = ttk.Frame(modal, padding=8)
        frame.grid(row=0, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        text = tk.Text(frame, wrap="none", font=("Menlo", 11))
        y_scroll = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=text.xview)
        text.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        text.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        text.insert("1.0", sql)

    def _fetch_matching_db_records(
        self,
        database: str,
        table: str,
        mapping: dict[str, str],
        shp_record: dict[str, str],
    ) -> list[dict[str, Any]]:
        validate_identifier(database, "Base de datos")
        validate_identifier(table, "Tabla")
        for column in mapping.values():
            validate_identifier(column, "Columna BBDD")

        where_parts: list[str] = []
        params: list[str] = []
        for shp_column, db_column in mapping.items():
            value = shp_record.get(shp_column, "")
            where_parts.append(f"CAST({quote_identifier(db_column)} AS CHAR) = %s")
            params.append(value)

        query = (
            "SELECT * "
            f"FROM {quote_identifier(database)}.{quote_identifier(table)} "
            f"WHERE {' AND '.join(where_parts)}"
        )

        conn, temp_pem, _env_path = connect_mysql(database)
        try:
            with conn.cursor() as cur:
                cur.execute(query, params)
                return list(cur.fetchall())
        finally:
            conn.close()
            cleanup_temp_pem(temp_pem)

    def compare_selected_record(self) -> None:
        if not self.fields or not self.rows:
            messagebox.showwarning("Sin datos", "Carga un shapefile primero.")
            return

        selected = self._selected_shp_record()
        if selected is None:
            return
        row_index, shp_record = selected

        database = self.database_var.get().strip()
        table = self.table_var.get().strip()

        try:
            if not self.db_columns:
                self._load_db_columns()
            mapping = self._get_column_mapping()
            if not mapping:
                raise ValueError("No hay columnas mapeadas. Pulsa Mapeo y define equivalencias.")
            db_rows = self._fetch_matching_db_records(
                database,
                table,
                mapping,
                shp_record,
            )
        except Exception as exc:
            messagebox.showerror("Error comparando", str(exc))
            return

        if not db_rows:
            self._clear_db_results()
            self.status_var.set("Sin coincidencias")
            return

        self._populate_db_results(db_rows, set(mapping.values()))
        self.status_var.set(f"Coincidencias: {len(db_rows)}")

    def generate_inserts(self) -> None:
        prepared = self._prepare_generation()
        if prepared is None:
            return

        database, table, mapping, shp_path, transformer = prepared
        shp_columns = [f for f in self.fields if f in mapping]
        db_columns = [mapping[f] for f in shp_columns]
        all_columns = db_columns + ["geometrygood"]

        wkt_list, error_count = self._build_wkt_list(transformer)

        lines: list[str] = []
        lines.append(f"USE {database};")
        lines.append("START TRANSACTION;")
        lines.append("")

        count = 0
        for row, wkt in zip(self.rows, wkt_list):
            if not wkt:
                continue

            values: list[str] = []
            for field in shp_columns:
                idx = self.fields.index(field)
                values.append(sql_nullable_string(row[idx]))
            values.append(sql_geometry(wkt))

            lines.append(f"INSERT INTO {database}.{table} ({', '.join(all_columns)})")
            lines.append(f"VALUES ({', '.join(values)});")
            lines.append("")
            count += 1

        lines.append("COMMIT;")

        sql = "\n".join(lines)
        self._show_sql_output("INSERTs", sql)
        self.status_var.set(f"INSERTs: {count}")

    def generate_updates(self) -> None:
        prepared = self._prepare_generation()
        if prepared is None:
            return

        database, table, mapping, shp_path, transformer = prepared
        id_shp = self.id_column_var.get().strip()
        if not id_shp or id_shp not in self.fields:
            messagebox.showwarning("Sin columna id", "Selecciona una columna id valida.")
            return

        id_db = mapping.get(id_shp, id_shp)
        try:
            validate_identifier(id_db, "Columna id BD")
        except ValueError as exc:
            messagebox.showerror("Error", str(exc))
            return

        shp_columns = [f for f in self.fields if f in mapping]
        update_columns = [f for f in shp_columns if f != id_shp]
        update_db_cols = [mapping[f] for f in update_columns]
        set_columns = update_db_cols + ["geometrygood"]

        id_idx = self.fields.index(id_shp)
        wkt_list, error_count = self._build_wkt_list(transformer)

        lines: list[str] = []
        lines.append(f"USE {database};")
        lines.append("START TRANSACTION;")
        lines.append("")

        count = 0
        for row, wkt in zip(self.rows, wkt_list):
            if not wkt:
                continue

            id_value = row[id_idx]
            if not id_value.strip():
                continue

            set_parts: list[str] = []
            for field in update_columns:
                idx = self.fields.index(field)
                db_col = mapping[field]
                set_parts.append(f"{db_col} = {sql_nullable_string(row[idx])}")
            set_parts.append(f"geometrygood = {sql_geometry(wkt)}")

            lines.append(
                f"UPDATE {database}.{table} SET {', '.join(set_parts)} "
                f"WHERE {id_db} = {sql_string(id_value)};"
            )
            lines.append("")
            count += 1

        lines.append("COMMIT;")

        sql = "\n".join(lines)
        self._show_sql_output("UPDATEs", sql)
        self.status_var.set(f"UPDATEs: {count}")

def main() -> int:
    root = tk.Tk()
    try:
        VerShapefileWindow(root)
    except Exception as exc:
        messagebox.showerror("Error inicializando", str(exc))
        return 1
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
