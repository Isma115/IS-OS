#!/usr/bin/env python3
"""
Separador de parcelas por balsa.

Reglas actuales:
- Balsa 1: Sector 1
- Balsa 2: Sectores 2 y 6
- Balsa 3: Sector 3
- Balsa 4: Sector 4
- Balsa 5: Sector 5

La herramienta lee el shapefile de parcelas por sector y muestra en una tabla
los registros agrupados por balsa.
"""

from __future__ import annotations

import sys
from collections import Counter
from pathlib import Path

try:
    from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
    from PySide6.QtGui import QFont
    from PySide6.QtWidgets import (
        QApplication,
        QComboBox,
        QFileDialog,
        QGridLayout,
        QGroupBox,
        QHBoxLayout,
        QHeaderView,
        QLabel,
        QLineEdit,
        QMainWindow,
        QMessageBox,
        QPlainTextEdit,
        QPushButton,
        QSizePolicy,
        QSplitter,
        QStackedWidget,
        QTabBar,
        QTableView,
        QVBoxLayout,
        QWidget,
    )
except ImportError:  # pragma: no cover - solo se usa si falta Qt.
    QApplication = None

try:
    import shapefile
except ImportError:  # pragma: no cover - solo se usa si falta la dependencia.
    shapefile = None

try:
    from pyproj import CRS, Transformer
    from shapely.geometry import MultiPolygon, Polygon
    from shapely.geometry import shape as shapely_shape
    from shapely.ops import transform as shapely_transform
except ImportError:  # pragma: no cover - geometrygood saldra como NULL si falta.
    CRS = None
    Transformer = None
    MultiPolygon = None
    Polygon = None
    shapely_shape = None
    shapely_transform = None


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_INPUT_DIR = BASE_DIR / "ParcelasZZRRPenarroya_por_Sector"
DEFAULT_SUBPARCELAS_PATH = BASE_DIR / "catastro_parcelas" / "SUBPARCE" / "SUBPARCE.shp"
DEFAULT_HISTORICAL_PARCELAS_PATH = BASE_DIR / "catastro_parcelas" / "PARCELA" / "PARCELA.shp"
SECTOR_FIELD_NAME = "Sector"

BALSA_TO_SECTORS = {
    1: (1,),
    2: (2, 6),
    3: (3,),
    4: (4,),
    5: (5,),
}
SECTOR_TO_BALSA = {
    sector: balsa
    for balsa, sectors in BALSA_TO_SECTORS.items()
    for sector in sectors
}
CURRENT_SUBPARCEL_TABLE = "ge_poligonoscultivo"
HISTORICAL_SUBPARCEL_TABLE = "ge_poligonos_cultivo_historico"


def default_source_path() -> Path:
    preferred = DEFAULT_INPUT_DIR / "ParcelasZZRRPenarroya_Sector.shp"
    if preferred.exists():
        return preferred

    matches = sorted(DEFAULT_INPUT_DIR.glob("*.shp"))
    return matches[0] if matches else DEFAULT_INPUT_DIR


def default_historical_source_path() -> Path:
    return DEFAULT_HISTORICAL_PARCELAS_PATH if DEFAULT_HISTORICAL_PARCELAS_PATH.exists() else BASE_DIR


def open_reader(shp_path: Path, encoding: str | None = None) -> "shapefile.Reader":
    if shapefile is None:
        raise RuntimeError(
            "Falta la libreria pyshp. Instalala con: python3 -m pip install pyshp"
        )
    if not shp_path.exists():
        raise FileNotFoundError(f"No existe el archivo: {shp_path}")
    if shp_path.suffix.lower() != ".shp":
        raise ValueError("Selecciona un archivo .shp valido.")

    reader_kwargs: dict[str, object] = {}
    if encoding:
        reader_kwargs["encoding"] = encoding
    return shapefile.Reader(str(shp_path), **reader_kwargs)


def field_names(reader: "shapefile.Reader") -> list[str]:
    return [field.name for field in reader.fields[1:]]


def normalize_sector(value: object) -> int | None:
    if value is None:
        return None

    if isinstance(value, str):
        value = value.strip().replace(",", ".")
        if not value:
            return None

    try:
        numeric_value = float(value)
    except (TypeError, ValueError):
        return None

    if not numeric_value.is_integer():
        return None

    return int(numeric_value)


def normalize_refcat(value: object) -> str:
    return "" if value is None else str(value).strip().upper()


def is_current_record(value: object) -> bool:
    if value is None:
        return True

    text = str(value).strip()
    return text in {"", "0", "99999999"}


def has_fecha_baja(value: object) -> bool:
    return not is_current_record(value)


def geometry_transformer(shp_path: Path) -> object:
    if CRS is None or Transformer is None:
        raise RuntimeError("Faltan pyproj/shapely para transformar geometrygood a EPSG:4326.")

    prj_path = shp_path.with_suffix(".prj")
    if not prj_path.exists():
        raise FileNotFoundError(f"No existe el archivo de proyeccion: {prj_path}")

    source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8"))
    return Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True).transform


def force_multipolygon(geometry: object) -> object | None:
    if geometry is None or geometry.is_empty:
        return None

    if Polygon is not None and isinstance(geometry, Polygon):
        return MultiPolygon([geometry])

    if MultiPolygon is not None and isinstance(geometry, MultiPolygon):
        return geometry

    polygons = [part for part in getattr(geometry, "geoms", []) if isinstance(part, Polygon)]
    if polygons:
        return MultiPolygon(polygons)

    return None


def shape_to_wkt(shape_object: object, transformer: object) -> str | None:
    if shapely_shape is None or shapely_transform is None or shape_object is None:
        return None

    try:
        geometry = shapely_shape(shape_object.__geo_interface__)
        geometry = shapely_transform(transformer, geometry)
        geometry = force_multipolygon(geometry)
    except Exception:
        return None

    if geometry is None or geometry.is_empty:
        return None

    return geometry.wkt


def load_parcel_records_by_balsa(
    shp_path: Path,
) -> tuple[
    list[str],
    dict[int, list[list[object]]],
    dict[str, int],
    dict[str, int],
    Counter[object],
]:
    reader = open_reader(shp_path)
    transformer = geometry_transformer(shp_path)
    names = field_names(reader)
    try:
        sector_index = names.index(SECTOR_FIELD_NAME)
    except ValueError as exc:
        raise ValueError(f"No existe la columna {SECTOR_FIELD_NAME}.") from exc

    try:
        refcat_index = names.index("REFCAT")
    except ValueError as exc:
        raise ValueError("El shapefile de parcelas no contiene la columna REFCAT.") from exc

    display_names = names + ["_GEOMETRY_WKT"]
    records_by_balsa: dict[int, list[list[object]]] = {
        balsa: [] for balsa in BALSA_TO_SECTORS
    }
    refcat_to_balsa: dict[str, int] = {}
    refcat_to_sector: dict[str, int] = {}
    unknown_counts: Counter[object] = Counter()

    for shape_record in reader.iterShapeRecords():
        record = shape_record.record
        raw_sector = record[sector_index]
        sector = normalize_sector(raw_sector)
        balsa = SECTOR_TO_BALSA.get(sector)
        if balsa is None:
            unknown_counts[raw_sector] += 1
            continue

        record_values = list(record)
        record_values.append(shape_to_wkt(shape_record.shape, transformer))
        records_by_balsa[balsa].append(record_values)
        refcat = normalize_refcat(record_values[refcat_index])
        if refcat:
            refcat_to_balsa[refcat] = balsa
            refcat_to_sector[refcat] = sector

    return display_names, records_by_balsa, refcat_to_balsa, refcat_to_sector, unknown_counts


def load_subparcel_records_by_balsa(
    subparcelas_path: Path,
    refcat_to_balsa: dict[str, int],
    refcat_to_sector: dict[str, int],
) -> tuple[
    list[str],
    dict[int, list[list[object]]],
    dict[int, list[list[object]]],
    int,
    int,
]:
    reader = open_reader(subparcelas_path)
    transformer = geometry_transformer(subparcelas_path)
    names = field_names(reader)
    try:
        refcat_index = names.index("REFCAT")
    except ValueError as exc:
        raise ValueError("El shapefile de subparcelas no contiene la columna REFCAT.") from exc
    try:
        fecha_baja_index = names.index("FECHABAJA")
    except ValueError:
        fecha_baja_index = None

    display_names = ["BALSA", "SECTOR_ORIGEN", "LETRA"] + names + ["_GEOMETRY_WKT"]
    current_records_by_balsa: dict[int, list[list[object]]] = {
        balsa: [] for balsa in BALSA_TO_SECTORS
    }
    historical_records_by_balsa: dict[int, list[list[object]]] = {
        balsa: [] for balsa in BALSA_TO_SECTORS
    }
    matched_current = 0
    matched_historical = 0

    letra_index = next(
        (
            names.index(candidate)
            for candidate in ("LETRA", "SUBPARCE", "SUBPARCELA")
            if candidate in names
        ),
        None,
    )

    for shape_record in reader.iterShapeRecords():
        record = shape_record.record
        record_values = list(record)

        refcat = normalize_refcat(record_values[refcat_index])
        balsa = refcat_to_balsa.get(refcat)
        if balsa is None:
            continue

        sector = refcat_to_sector.get(refcat, "")
        letra = ""
        if letra_index is not None:
            letra = str(record_values[letra_index]).strip().upper()

        enriched_record = (
            [balsa, sector, letra]
            + record_values
            + [shape_to_wkt(shape_record.shape, transformer)]
        )
        if fecha_baja_index is not None and has_fecha_baja(record_values[fecha_baja_index]):
            historical_records_by_balsa[balsa].append(enriched_record)
            matched_historical += 1
            continue

        current_records_by_balsa[balsa].append(enriched_record)
        matched_current += 1

    return (
        display_names,
        current_records_by_balsa,
        historical_records_by_balsa,
        matched_current,
        matched_historical,
    )


def build_refcat_sector_lookup(
    parcel_headers: list[str],
    parcel_records_by_balsa: dict[int, list[list[object]]],
    subparcel_headers: list[str],
    subparcel_record_groups: list[dict[int, list[list[object]]]],
) -> tuple[dict[str, int], dict[str, int]]:
    refcat_to_balsa: dict[str, int] = {}
    refcat_to_sector: dict[str, int] = {}

    for balsa, records in parcel_records_by_balsa.items():
        for record in records:
            row = record_to_dict(parcel_headers, record)
            refcat = normalize_refcat(first_value(row, "REFCAT"))
            sector = normalize_sector(first_value(row, SECTOR_FIELD_NAME))
            if not refcat or sector is None:
                continue
            refcat_to_balsa[refcat] = balsa
            refcat_to_sector[refcat] = sector

    for records_by_balsa in subparcel_record_groups:
        for balsa, records in records_by_balsa.items():
            for record in records:
                row = record_to_dict(subparcel_headers, record)
                refcat = normalize_refcat(first_value(row, "REFCAT"))
                sector = normalize_sector(first_value(row, "SECTOR_ORIGEN"))
                if not refcat or sector is None:
                    continue
                refcat_to_balsa.setdefault(refcat, balsa)
                refcat_to_sector.setdefault(refcat, sector)

    return refcat_to_balsa, refcat_to_sector


def load_historical_parcel_records_by_balsa(
    shp_path: Path,
    refcat_to_balsa: dict[str, int],
    refcat_to_sector: dict[str, int],
) -> tuple[list[str], dict[int, list[list[object]]], int, int]:
    reader = open_reader(shp_path, encoding="latin1")
    transformer = geometry_transformer(shp_path)
    names = field_names(reader)
    try:
        refcat_index = names.index("REFCAT")
    except ValueError as exc:
        raise ValueError("El shapefile historico de parcelas no contiene la columna REFCAT.") from exc
    try:
        fecha_baja_index = names.index("FECHABAJA")
    except ValueError as exc:
        raise ValueError(
            "El shapefile historico de parcelas no contiene la columna FECHABAJA."
        ) from exc

    display_names = ["BALSA", "SECTOR_ORIGEN"] + names + ["_GEOMETRY_WKT"]
    records_by_balsa: dict[int, list[list[object]]] = {
        balsa: [] for balsa in BALSA_TO_SECTORS
    }
    matched = 0
    unmatched = 0

    for shape_record in reader.iterShapeRecords():
        record_values = list(shape_record.record)
        if not has_fecha_baja(record_values[fecha_baja_index]):
            continue

        refcat = normalize_refcat(record_values[refcat_index])
        balsa = refcat_to_balsa.get(refcat)
        sector = refcat_to_sector.get(refcat)
        if balsa is None or sector is None:
            unmatched += 1
            continue

        records_by_balsa[balsa].append(
            [balsa, sector] + record_values + [shape_to_wkt(shape_record.shape, transformer)]
        )
        matched += 1

    return display_names, records_by_balsa, matched, unmatched


def record_to_dict(headers: list[str], record: list[object]) -> dict[str, object]:
    return {header.upper(): value for header, value in zip(headers, record)}


def first_value(row: dict[str, object], *field_names_to_try: str) -> object:
    for field_name in field_names_to_try:
        value = row.get(field_name.upper())
        if value not in (None, ""):
            return value
    return None


def sql_string(value: object) -> str:
    text = str(value).strip()
    if not text:
        return "NULL"
    return "'" + text.replace("'", "''") + "'"


def sql_number(value: object) -> str:
    if value in (None, ""):
        return "NULL"

    if isinstance(value, str):
        value = value.strip().replace(",", ".")
        if not value:
            return "NULL"

    try:
        number = float(value)
    except (TypeError, ValueError):
        return "NULL"

    if number.is_integer():
        return str(int(number))
    return str(number)


def sql_date(value: object) -> str:
    if value in (None, ""):
        return "NULL"

    text = str(value).strip()
    if not text or text in {"0", "99999999"}:
        return "NULL"

    if len(text) == 8 and text.isdigit():
        return f"'{text[0:4]}-{text[4:6]}-{text[6:8]}'"

    return sql_string(text)


def sql_geometry(value: object) -> str:
    if value in (None, ""):
        return "NULL"
    return f"ST_GeomFromText({sql_string(value)}, 4326)"


def text_cell(value: object) -> str:
    return "" if value is None else str(value).strip()


def display_date(value: object) -> str:
    text = text_cell(value)
    if not text or text in {"0", "99999999"}:
        return ""
    if len(text) == 8 and text.isdigit():
        return f"{text[0:4]}-{text[4:6]}-{text[6:8]}"
    return text


def build_refcat_poligono(row: dict[str, object]) -> object:
    refcat = first_value(row, "REFCAT")
    letra = first_value(row, "LETRA", "SUBPARCE", "SUBPARCELA")
    if refcat in (None, ""):
        return None

    letra_text = "" if letra in (None, "") else str(letra).strip().upper()
    if not letra_text or letra_text == "0":
        return refcat

    return f"{str(refcat).strip()}{letra_text}"


def build_parcel_insert(
    headers: list[str],
    record: list[object],
    sequence_id: int | None = None,
) -> str:
    row = record_to_dict(headers, record)
    columns = [
        "idParcela",
        "refCat",
        "dimension",
        "provisional",
        "fechaAlta",
        "fechaBaja",
        "idPropietario",
        "geometrygood",
    ]
    values = [
        sql_number(sequence_id),
        sql_string(first_value(row, "REFCAT")),
        sql_number(first_value(row, "AREA", "Shape_Area")),
        "NULL",
        sql_date(first_value(row, "FECHAALTA")),
        sql_date(first_value(row, "FECHABAJA")),
        "NULL",
        sql_geometry(first_value(row, "_GEOMETRY_WKT")),
    ]
    return f"INSERT IGNORE INTO ge_parcelas ({', '.join(columns)}) VALUES ({', '.join(values)});"


def build_subparcel_insert(
    headers: list[str],
    record: list[object],
    sequence_id: int | None = None,
) -> str:
    row = record_to_dict(headers, record)
    columns = [
        "refcatPoligono",
        "idResponsable",
        "fechaAlta",
        "fechaBaja",
        "geometrygood",
        "tipoCultivo",
        "tipoRiego",
        "dimension",
        "poligonoCat",
    ]
    values = [
        sql_string(build_refcat_poligono(row)),
        "NULL",
        sql_date(first_value(row, "FECHAALTA")),
        sql_date(first_value(row, "FECHABAJA")),
        sql_geometry(first_value(row, "_GEOMETRY_WKT")),
        "NULL",
        "NULL",
        sql_number(first_value(row, "AREA", "SUPERFICIE")),
        sql_string(first_value(row, "LETRA", "SUBPARCE", "SUBPARCELA")),
    ]
    return (
        f"INSERT IGNORE INTO {CURRENT_SUBPARCEL_TABLE} ({', '.join(columns)}) "
        f"VALUES ({', '.join(values)});"
    )


def build_historical_parcel_insert(
    headers: list[str],
    record: list[object],
    sequence_id: int | None = None,
) -> str:
    row = record_to_dict(headers, record)
    columns = [
        "id",
        "refCat",
        "dimension",
        "provisional",
        "fechaAlta",
        "fechaBaja",
        "idPropietario",
        "geometrygood",
    ]
    values = [
        sql_number(sequence_id),
        sql_string(first_value(row, "REFCAT")),
        sql_number(first_value(row, "AREA", "Shape_Area")),
        "NULL",
        sql_date(first_value(row, "FECHAALTA")),
        sql_date(first_value(row, "FECHABAJA")),
        "NULL",
        sql_geometry(first_value(row, "_GEOMETRY_WKT")),
    ]
    return (
        f"INSERT IGNORE INTO ge_parcelas_historico ({', '.join(columns)}) "
        f"VALUES ({', '.join(values)});"
    )


def build_historical_subparcel_insert(
    headers: list[str],
    record: list[object],
    sequence_id: int | None = None,
) -> str:
    row = record_to_dict(headers, record)
    columns = [
        "refcatPoligono",
        "idResponsable",
        "fechaAlta",
        "fechaBaja",
        "geometrygood",
        "tipoCultivo",
        "tipoRiego",
    ]
    values = [
        sql_string(build_refcat_poligono(row)),
        "NULL",
        sql_date(first_value(row, "FECHAALTA")),
        sql_date(first_value(row, "FECHABAJA")),
        sql_geometry(first_value(row, "_GEOMETRY_WKT")),
        "NULL",
        "NULL",
    ]
    return (
        f"INSERT IGNORE INTO {HISTORICAL_SUBPARCEL_TABLE} ({', '.join(columns)}) "
        f"VALUES ({', '.join(values)});"
    )


def build_insert_script(
    headers: list[str],
    records: list[list[object]],
    insert_builder: object,
) -> str:
    statements = [
        insert_builder(headers, record, index)
        for index, record in enumerate(records, start=1)
    ]
    return "\n".join(statements) + ("\n" if statements else "")


def build_history_export_text(
    headers: list[str],
    records: list[list[object]],
    is_subparcel: bool,
) -> str:
    if is_subparcel:
        columns = ("REFCAT", "PARCELA", "SUBPARCELA", "FECHABAJA")
    else:
        columns = ("REFCAT", "PARCELA", "FECHABAJA")

    lines = [";".join(columns)]
    for record in records:
        row = record_to_dict(headers, record)
        if is_subparcel:
            values = (
                text_cell(first_value(row, "REFCAT")),
                text_cell(first_value(row, "PARCELA")),
                text_cell(first_value(row, "LETRA", "SUBPARCE", "SUBPARCELA")),
                display_date(first_value(row, "FECHABAJA")),
            )
        else:
            values = (
                text_cell(first_value(row, "REFCAT")),
                text_cell(first_value(row, "PARCELA")),
                display_date(first_value(row, "FECHABAJA")),
            )
        lines.append(";".join(values))

    return "\n".join(lines) + "\n"


class RecordsTableModel(QAbstractTableModel):
    def __init__(self) -> None:
        super().__init__()
        self.headers: list[str] = []
        self.records: list[list[object]] = []
        self.visible_indices: list[int] = []

    def set_records(self, headers: list[str], records: list[list[object]]) -> None:
        self.beginResetModel()
        self.headers = headers
        self.records = records
        self.visible_indices = [
            index for index, header in enumerate(headers) if not header.startswith("_")
        ]
        self.endResetModel()

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self.records)

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self.visible_indices)

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> object:
        if not index.isValid():
            return None

        source_column = self.visible_indices[index.column()]

        if role == Qt.ItemDataRole.DisplayRole:
            value = self.records[index.row()][source_column]
            return "" if value is None else str(value)

        if role == Qt.ItemDataRole.TextAlignmentRole:
            value = self.records[index.row()][source_column]
            if isinstance(value, (int, float)):
                return Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
            return Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter

        return None

    def headerData(
        self,
        section: int,
        orientation: Qt.Orientation,
        role: int = Qt.ItemDataRole.DisplayRole,
    ) -> object:
        if role != Qt.ItemDataRole.DisplayRole:
            return None

        if orientation == Qt.Orientation.Horizontal:
            if 0 <= section < len(self.visible_indices):
                return self.headers[self.visible_indices[section]]
            return None

        return section + 1


class ParcelasPorBalsaWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.parcel_headers: list[str] = []
        self.subparcel_headers: list[str] = []
        self.historical_parcel_headers: list[str] = []
        self.parcel_records_by_balsa: dict[int, list[list[object]]] = {
            balsa: [] for balsa in BALSA_TO_SECTORS
        }
        self.subparcel_records_by_balsa: dict[int, list[list[object]]] = {
            balsa: [] for balsa in BALSA_TO_SECTORS
        }
        self.historical_parcel_records_by_balsa: dict[int, list[list[object]]] = {
            balsa: [] for balsa in BALSA_TO_SECTORS
        }
        self.historical_subparcel_records_by_balsa: dict[int, list[list[object]]] = {
            balsa: [] for balsa in BALSA_TO_SECTORS
        }
        self.history_view_type: str | None = None

        self.setWindowTitle("Separar parcelas por balsa")
        self.resize(1680, 1020)
        self.setMinimumSize(1320, 820)

        self._build_ui()
        self.load_records()

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)

        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(26, 24, 26, 24)
        main_layout.setSpacing(18)

        header = QWidget()
        header.setObjectName("header")
        header_layout = QVBoxLayout(header)
        header_layout.setContentsMargins(24, 20, 24, 20)
        header_layout.setSpacing(6)

        title = QLabel("Separar parcelas por balsa")
        title.setObjectName("title")
        title.setFont(QFont("Arial", 30, QFont.Weight.Bold))
        subtitle = QLabel(
            "Parcelas y subparcelas se agrupan en memoria. Balsa 2 agrupa los sectores 2 y 6."
        )
        subtitle.setObjectName("subtitle")

        header_layout.addWidget(title)
        header_layout.addWidget(subtitle)
        main_layout.addWidget(header)

        controls = QGroupBox("Entrada")
        controls.setObjectName("panel")
        controls_layout = QGridLayout(controls)
        controls_layout.setContentsMargins(20, 24, 20, 18)
        controls_layout.setHorizontalSpacing(14)
        controls_layout.setVerticalSpacing(12)
        controls_layout.setColumnStretch(1, 1)

        self.source_edit = QLineEdit(str(default_source_path()))
        self.source_edit.setMinimumHeight(42)
        self.history_source_edit = QLineEdit(str(default_historical_source_path()))
        self.history_source_edit.setMinimumHeight(42)

        source_button = QPushButton("Examinar")
        source_button.setMinimumHeight(42)
        history_source_button = QPushButton("Examinar")
        history_source_button.setMinimumHeight(42)

        source_button.clicked.connect(self.choose_source)
        history_source_button.clicked.connect(self.choose_history_source)

        controls_layout.addWidget(QLabel("Shapefile de parcelas"), 0, 0)
        controls_layout.addWidget(self.source_edit, 0, 1)
        controls_layout.addWidget(source_button, 0, 2)
        controls_layout.addWidget(QLabel("Shapefile histórico de parcelas"), 1, 0)
        controls_layout.addWidget(self.history_source_edit, 1, 1)
        controls_layout.addWidget(history_source_button, 1, 2)

        main_layout.addWidget(controls)

        toolbar = QHBoxLayout()
        toolbar.setSpacing(12)

        self.balsa_combo = QComboBox()
        self.balsa_combo.setMinimumHeight(42)
        self.balsa_combo.setMinimumWidth(250)
        for balsa, sectors in BALSA_TO_SECTORS.items():
            sectors_text = ", ".join(str(sector) for sector in sectors)
            self.balsa_combo.addItem(f"Balsa {balsa} - sectores {sectors_text}", balsa)
        self.balsa_combo.currentIndexChanged.connect(self.refresh_records_table)

        load_button = QPushButton("Cargar registros")
        export_button = QPushButton("Listar INSERTS")
        historical_button = QPushButton("Listar Histórico")
        load_button.setObjectName("primaryButton")
        export_button.setObjectName("primaryButton")
        historical_button.setObjectName("primaryButton")
        load_button.setMinimumHeight(42)
        export_button.setMinimumHeight(42)
        historical_button.setMinimumHeight(42)
        load_button.clicked.connect(self.load_records)
        export_button.clicked.connect(self.export_inserts)
        historical_button.clicked.connect(self.export_history)

        self.status_label = QLabel("")
        self.status_label.setObjectName("status")
        self.status_label.setMinimumHeight(42)
        self.status_label.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

        toolbar_label = QLabel("Ver registros de")
        toolbar_label.setObjectName("toolbarLabel")
        toolbar.addWidget(toolbar_label)
        toolbar.addWidget(self.balsa_combo)
        toolbar.addWidget(load_button)
        toolbar.addWidget(export_button)
        toolbar.addWidget(historical_button)
        toolbar.addWidget(self.status_label)
        main_layout.addLayout(toolbar)

        records_panel = QGroupBox("Vista de datos")
        records_panel.setObjectName("panel")
        records_layout = QVBoxLayout(records_panel)
        records_layout.setContentsMargins(18, 24, 18, 18)
        records_layout.setSpacing(12)

        self.history_parcel_card = QPushButton()
        self.history_parcel_card.setObjectName("historyCard")
        self.history_parcel_card.setCheckable(True)
        self.history_parcel_card.setMinimumHeight(46)
        self.history_parcel_card.setMinimumWidth(220)
        self.history_parcel_card.clicked.connect(
            lambda checked: self.toggle_history_view("parcelas", checked)
        )

        self.history_subparcel_card = QPushButton()
        self.history_subparcel_card.setObjectName("historyCard")
        self.history_subparcel_card.setCheckable(True)
        self.history_subparcel_card.setMinimumHeight(46)
        self.history_subparcel_card.setMinimumWidth(240)
        self.history_subparcel_card.clicked.connect(
            lambda checked: self.toggle_history_view("subparcelas", checked)
        )

        tabs_header_layout = QHBoxLayout()
        tabs_header_layout.setContentsMargins(0, 0, 0, 0)
        tabs_header_layout.setSpacing(10)

        self.tabs = QTabBar()
        self.tabs.addTab("Parcelas")
        self.tabs.addTab("Subparcelas")
        self.tabs.setCurrentIndex(0)
        self.tabs.currentChanged.connect(self._on_tab_changed)
        tabs_header_layout.addWidget(self.tabs, stretch=0)
        tabs_header_layout.addWidget(self.history_parcel_card, stretch=0)
        tabs_header_layout.addWidget(self.history_subparcel_card, stretch=0)
        tabs_header_layout.addStretch(1)
        records_layout.addLayout(tabs_header_layout)

        self.parcel_model = RecordsTableModel()
        self.parcel_table = self.create_table_view(self.parcel_model)
        self.subparcel_model = RecordsTableModel()
        self.subparcel_table = self.create_table_view(self.subparcel_model)

        self.records_stack = QStackedWidget()
        self.records_stack.addWidget(self.parcel_table)
        self.records_stack.addWidget(self.subparcel_table)

        records_frame = QWidget()
        records_frame.setObjectName("recordsFrame")
        records_frame_layout = QVBoxLayout(records_frame)
        records_frame_layout.setContentsMargins(0, 0, 0, 0)
        records_frame_layout.addWidget(self.records_stack)

        sql_panel = QWidget()
        sql_panel.setObjectName("sqlPanel")
        sql_panel_layout = QVBoxLayout(sql_panel)
        sql_panel_layout.setContentsMargins(0, 0, 0, 0)
        sql_panel_layout.setSpacing(10)

        self.sql_output_title = QLabel("Sentencias generadas")
        self.sql_output_title.setObjectName("sqlOutputTitle")
        sql_panel_layout.addWidget(self.sql_output_title)

        self.sql_output = QPlainTextEdit()
        self.sql_output.setObjectName("sqlOutput")
        self.sql_output.setReadOnly(True)
        self.sql_output.setPlaceholderText(
            "Aquí se listarán los INSERTS generados para la vista actual."
        )
        self.sql_output.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        sql_panel_layout.addWidget(self.sql_output)

        self.records_splitter = QSplitter(Qt.Orientation.Horizontal)
        self.records_splitter.setChildrenCollapsible(False)
        self.records_splitter.addWidget(records_frame)
        self.records_splitter.addWidget(sql_panel)
        self.records_splitter.setStretchFactor(0, 1)
        self.records_splitter.setStretchFactor(1, 1)
        self.records_splitter.setSizes([1, 1])

        records_layout.addWidget(self.records_splitter)
        main_layout.addWidget(records_panel, stretch=1)

        self.apply_styles()

    def create_table_view(self, model: RecordsTableModel) -> QTableView:
        table = QTableView()
        table.setModel(model)
        table.setSelectionBehavior(QTableView.SelectionBehavior.SelectRows)
        table.setAlternatingRowColors(True)
        table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        table.horizontalHeader().setStretchLastSection(True)
        table.verticalHeader().setDefaultSectionSize(30)
        table.setShowGrid(True)
        return table

    def apply_styles(self) -> None:
        self.setStyleSheet(
            """
            QWidget#root {
                background: #0b1120;
                color: #e5e7eb;
                font-size: 14px;
            }
            QWidget {
                color: #e5e7eb;
            }
            QWidget#header {
                background: qlineargradient(
                    x1: 0, y1: 0, x2: 1, y2: 0,
                    stop: 0 #13233f,
                    stop: 0.58 #0f172a,
                    stop: 1 #162033
                );
                border: 1px solid #263a5e;
                border-radius: 12px;
            }
            QLabel#title {
                color: #f9fafb;
                letter-spacing: 0px;
            }
            QLabel#subtitle {
                color: #b8c3d6;
                font-size: 15px;
            }
            QGroupBox#panel {
                background: #111827;
                border: 1px solid #263244;
                border-radius: 10px;
                margin-top: 10px;
                padding-top: 10px;
                font-weight: 600;
            }
            QGroupBox#panel::title {
                subcontrol-origin: margin;
                left: 16px;
                padding: 0 8px;
                color: #e5e7eb;
                background: #0b1120;
            }
            QLineEdit, QComboBox {
                background: #0b1220;
                border: 1px solid #334155;
                border-radius: 8px;
                padding: 8px 12px;
                min-height: 24px;
                color: #f9fafb;
                selection-background-color: #2563eb;
            }
            QLineEdit:focus, QComboBox:focus {
                border: 1px solid #60a5fa;
                background: #0f172a;
            }
            QComboBox QAbstractItemView {
                background: #0f172a;
                border: 1px solid #334155;
                color: #f9fafb;
                selection-background-color: #2563eb;
            }
            QWidget#recordsFrame {
                background: #0f172a;
                border: 1px solid #263244;
                border-radius: 10px;
            }
            QWidget#sqlPanel {
                background: #0f172a;
                border: 1px solid #263244;
                border-radius: 10px;
                padding: 12px;
            }
            QTabBar::tab {
                background: #0b1220;
                border: 1px solid #263244;
                border-radius: 9px;
                color: #94a3b8;
                padding: 11px 22px;
                margin-right: 6px;
                font-weight: 700;
            }
            QTabBar::tab:selected {
                background: #0f172a;
                color: #ffffff;
                border-color: #3b82f6;
            }
            QTabBar::tab:hover {
                color: #e5e7eb;
                background: #162033;
            }
            QPushButton {
                background: #1e293b;
                border: 1px solid #334155;
                border-radius: 8px;
                padding: 9px 16px;
                color: #f9fafb;
                font-weight: 700;
            }
            QPushButton:hover {
                background: #334155;
                border-color: #475569;
            }
            QPushButton#primaryButton {
                background: qlineargradient(
                    x1: 0, y1: 0, x2: 1, y2: 0,
                    stop: 0 #2563eb,
                    stop: 1 #0ea5e9
                );
                border: 1px solid #3b82f6;
                color: #ffffff;
            }
            QPushButton#primaryButton:hover {
                background: qlineargradient(
                    x1: 0, y1: 0, x2: 1, y2: 0,
                    stop: 0 #1d4ed8,
                    stop: 1 #0284c7
                );
            }
            QPushButton#historyCard {
                background: #0b1220;
                border: 1px solid #263244;
                border-radius: 12px;
                color: #dbe4f0;
                padding: 8px 14px;
                text-align: left;
                font-weight: 600;
                font-size: 13px;
            }
            QPushButton#historyCard:hover {
                background: #132038;
                border-color: #3b82f6;
            }
            QPushButton#historyCard:checked {
                background: qlineargradient(
                    x1: 0, y1: 0, x2: 1, y2: 1,
                    stop: 0 #13233f,
                    stop: 1 #1d4ed8
                );
                border: 1px solid #60a5fa;
                color: #ffffff;
            }
            QLabel#toolbarLabel {
                color: #cbd5e1;
                font-weight: 700;
            }
            QLabel#status {
                background: #0f172a;
                border: 1px solid #263244;
                border-radius: 8px;
                color: #cbd5e1;
                padding: 0 14px;
            }
            QLabel#sqlOutputTitle {
                color: #cbd5e1;
                font-weight: 700;
            }
            QTableView {
                background: #0b1220;
                alternate-background-color: #101b2f;
                color: #e5e7eb;
                border: 0;
                border-radius: 8px;
                gridline-color: #1e293b;
                selection-background-color: #1e40af;
                selection-color: #ffffff;
                font-size: 13px;
            }
            QHeaderView::section {
                background: #172033;
                color: #f9fafb;
                border: 0;
                border-right: 1px solid #263244;
                border-bottom: 1px solid #263244;
                padding: 9px;
                font-weight: 700;
            }
            QTableCornerButton::section {
                background: #172033;
                border: 0;
                border-right: 1px solid #263244;
                border-bottom: 1px solid #263244;
            }
            QPlainTextEdit#sqlOutput {
                background: #0b1220;
                color: #e5e7eb;
                border: 1px solid #263244;
                border-radius: 8px;
                padding: 10px;
                selection-background-color: #1e40af;
                font-family: "Menlo", "Consolas", monospace;
                font-size: 12px;
            }
            QSplitter::handle {
                background: #111827;
            }
            QSplitter::handle:horizontal {
                width: 8px;
            }
            QScrollBar:vertical, QScrollBar:horizontal {
                background: #0b1220;
                border: 0;
                margin: 0;
            }
            QScrollBar::handle:vertical, QScrollBar::handle:horizontal {
                background: #334155;
                border-radius: 6px;
                min-height: 28px;
                min-width: 28px;
            }
            QScrollBar::handle:vertical:hover, QScrollBar::handle:horizontal:hover {
                background: #475569;
            }
            """
        )

    def choose_source(self) -> None:
        selected, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar shapefile de parcelas",
            str(DEFAULT_INPUT_DIR if DEFAULT_INPUT_DIR.exists() else BASE_DIR),
            "Shapefile (*.shp);;Todos los archivos (*.*)",
        )
        if selected:
            self.source_edit.setText(selected)
            self.load_records()

    def choose_history_source(self) -> None:
        selected, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar shapefile historico de parcelas",
            str(
                DEFAULT_HISTORICAL_PARCELAS_PATH.parent
                if DEFAULT_HISTORICAL_PARCELAS_PATH.parent.exists()
                else BASE_DIR
            ),
            "Shapefile (*.shp);;Todos los archivos (*.*)",
        )
        if selected:
            self.history_source_edit.setText(selected)
            self.load_records()

    def load_records(self) -> None:
        try:
            (
                parcel_headers,
                parcel_records_by_balsa,
                refcat_to_balsa,
                refcat_to_sector,
                unknown_counts,
            ) = load_parcel_records_by_balsa(
                Path(self.source_edit.text()),
            )
            (
                subparcel_headers,
                subparcel_records_by_balsa,
                historical_subparcel_records_by_balsa,
                matched_subparcel_count,
                historical_subparcel_count,
            ) = load_subparcel_records_by_balsa(
                DEFAULT_SUBPARCELAS_PATH,
                refcat_to_balsa,
                refcat_to_sector,
            )
            historical_refcat_to_balsa, historical_refcat_to_sector = build_refcat_sector_lookup(
                parcel_headers,
                parcel_records_by_balsa,
                subparcel_headers,
                [
                    subparcel_records_by_balsa,
                    historical_subparcel_records_by_balsa,
                ],
            )
            (
                historical_parcel_headers,
                historical_parcel_records_by_balsa,
                matched_historical_parcel_count,
                unmatched_historical_parcel_count,
            ) = load_historical_parcel_records_by_balsa(
                Path(self.history_source_edit.text()),
                historical_refcat_to_balsa,
                historical_refcat_to_sector,
            )
        except Exception as exc:
            self.show_error("Error al cargar registros", str(exc))
            return

        self.parcel_headers = parcel_headers
        self.subparcel_headers = subparcel_headers
        self.historical_parcel_headers = historical_parcel_headers
        self.parcel_records_by_balsa = parcel_records_by_balsa
        self.subparcel_records_by_balsa = subparcel_records_by_balsa
        self.historical_parcel_records_by_balsa = historical_parcel_records_by_balsa
        self.historical_subparcel_records_by_balsa = historical_subparcel_records_by_balsa
        counts = Counter(
            {balsa: len(records) for balsa, records in parcel_records_by_balsa.items()}
        )
        self.refresh_records_table()

        total = sum(counts.values())
        message = f"{total} parcelas y {matched_subparcel_count} subparcelas cargadas"
        message += f". {matched_historical_parcel_count} parcelas historicas relacionadas"
        if unmatched_historical_parcel_count:
            message += (
                f". {unmatched_historical_parcel_count} parcelas historicas sin relacion"
            )
        if historical_subparcel_count:
            message += f". {historical_subparcel_count} subparcelas historicas disponibles"
        if unknown_counts:
            unknown_detail = ", ".join(
                f"{sector}: {count}"
                for sector, count in sorted(
                    unknown_counts.items(), key=lambda item: str(item[0])
                )
            )
            message += f". Sectores sin regla: {unknown_detail}"
        self.status_label.setText(message)

    def display_generated_sql(
        self,
        title: str,
        sql_text: str,
        record_count: int,
        table_name: str,
        balsa: int,
        historical: bool = False,
    ) -> None:
        self.sql_output_title.setText(title)
        self.sql_output.setPlainText(sql_text)
        history_label = " historicos" if historical else ""
        self.status_label.setText(
            f"Listados {record_count} INSERTS{history_label} de {table_name} de balsa {balsa}"
        )

    def refresh_records_table(self) -> None:
        balsa = self.balsa_combo.currentData()
        if self.history_view_type == "parcelas" and self.tabs.currentIndex() != 0:
            self.history_view_type = None
        if self.history_view_type == "subparcelas" and self.tabs.currentIndex() != 1:
            self.history_view_type = None

        self.update_history_cards()
        self.records_stack.setCurrentIndex(self.tabs.currentIndex())

        if self.history_view_type == "parcelas":
            parcel_records = self.historical_parcel_records_by_balsa.get(balsa, [])
            subparcel_records = self.subparcel_records_by_balsa.get(balsa, [])
            self.parcel_model.set_records(self.historical_parcel_headers, parcel_records)
            self.subparcel_model.set_records(self.subparcel_headers, subparcel_records)
            visible_count = len(parcel_records)
            self.status_label.setText(
                f"Balsa {balsa}: {visible_count} parcelas historicas visibles"
            )
            return

        if self.history_view_type == "subparcelas":
            parcel_records = self.parcel_records_by_balsa.get(balsa, [])
            subparcel_records = self.historical_subparcel_records_by_balsa.get(balsa, [])
            self.parcel_model.set_records(self.parcel_headers, parcel_records)
            self.subparcel_model.set_records(self.subparcel_headers, subparcel_records)
            visible_count = len(subparcel_records)
            self.status_label.setText(
                f"Balsa {balsa}: {visible_count} subparcelas historicas visibles"
            )
            return

        parcel_records = self.parcel_records_by_balsa.get(balsa, [])
        subparcel_records = self.subparcel_records_by_balsa.get(balsa, [])
        self.parcel_model.set_records(self.parcel_headers, parcel_records)
        self.subparcel_model.set_records(self.subparcel_headers, subparcel_records)

        if self.tabs.currentIndex() == 0:
            visible_count = len(parcel_records)
            label = "parcelas"
        else:
            visible_count = len(subparcel_records)
            label = "subparcelas"
        self.status_label.setText(f"Balsa {balsa}: {visible_count} {label} visibles")

    def _on_tab_changed(self, index: int) -> None:
        self.records_stack.setCurrentIndex(index)
        self.refresh_records_table()

    def toggle_history_view(self, view_type: str, checked: bool) -> None:
        if checked:
            self.history_view_type = view_type
            self.tabs.setCurrentIndex(0 if view_type == "parcelas" else 1)
        elif self.history_view_type == view_type:
            self.history_view_type = None
        self.refresh_records_table()

    def update_history_cards(self) -> None:
        balsa = self.balsa_combo.currentData()
        parcel_count = len(self.historical_parcel_records_by_balsa.get(balsa, []))
        subparcel_count = len(self.historical_subparcel_records_by_balsa.get(balsa, []))

        self.history_parcel_card.blockSignals(True)
        self.history_subparcel_card.blockSignals(True)
        self.history_parcel_card.setChecked(self.history_view_type == "parcelas")
        self.history_subparcel_card.setChecked(self.history_view_type == "subparcelas")
        self.history_parcel_card.blockSignals(False)
        self.history_subparcel_card.blockSignals(False)

        self.history_parcel_card.setText(
            f"Historico parcelas · {parcel_count}"
        )
        self.history_subparcel_card.setText(
            f"Historico subparcelas · {subparcel_count}"
        )

    def export_inserts(self) -> None:
        balsa = self.balsa_combo.currentData()
        is_parcel_tab = self.tabs.currentIndex() == 0

        if is_parcel_tab:
            headers = self.parcel_headers
            records = self.parcel_records_by_balsa.get(balsa, [])
            table_name = "parcelas"
            sql_text = build_insert_script(headers, records, build_parcel_insert)
        else:
            headers = self.subparcel_headers
            records = self.subparcel_records_by_balsa.get(balsa, [])
            table_name = "subparcelas"
            sql_text = build_insert_script(headers, records, build_subparcel_insert)

        if not records:
            self.show_error(
                "Sin registros",
                f"No hay {table_name} para exportar en la balsa {balsa}.",
            )
            return

        self.display_generated_sql(
            f"INSERTS de {table_name} de balsa {balsa}",
            sql_text,
            len(records),
            table_name,
            balsa,
        )

    def export_history(self) -> None:
        balsa = self.balsa_combo.currentData()
        is_parcel_tab = self.tabs.currentIndex() == 0

        if is_parcel_tab:
            headers = self.historical_parcel_headers
            table_name = "parcelas"
            records = self.historical_parcel_records_by_balsa.get(balsa, [])
        else:
            headers = self.subparcel_headers
            table_name = "subparcelas"
            records = self.historical_subparcel_records_by_balsa.get(balsa, [])

        if not records:
            self.show_error(
                "Sin historico",
                f"No hay {table_name} con fecha de baja en la balsa {balsa}.",
            )
            return

        if is_parcel_tab:
            history_text = build_insert_script(
                headers,
                records,
                build_historical_parcel_insert,
            )
        else:
            history_text = build_insert_script(
                headers,
                records,
                build_historical_subparcel_insert,
            )

        self.display_generated_sql(
            f"INSERTS historicos de {table_name} de balsa {balsa}",
            history_text,
            len(records),
            table_name,
            balsa,
            historical=True,
        )

    def show_error(self, title: str, message: str) -> None:
        QMessageBox.critical(self, title, message)


def main() -> int:
    if shapefile is None:
        print("Falta la libreria pyshp. Instalala con: python3 -m pip install pyshp")
        return 1
    if QApplication is None:
        print("Falta PySide6. Instalala con: python3 -m pip install PySide6")
        return 1

    app = QApplication(sys.argv)
    window = ParcelasPorBalsaWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
