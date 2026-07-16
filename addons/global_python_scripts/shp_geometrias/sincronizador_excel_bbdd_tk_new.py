# #region Configuracion global | Backend | Importaciones, constantes y URLs de Catastro
#!/usr/bin/env python3
"""Generador SQL de sincronizacion Excel/SHP -> BBDD con interfaz Tkinter."""

from __future__ import annotations

import math
import os
import re
import shutil
import ssl
import tempfile
import time
import threading
import traceback
import unicodedata
import tkinter as tk
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from collections import defaultdict
from dataclasses import dataclass, replace
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Iterable

import openpyxl
import pymysql
from dotenv import dotenv_values

DB_NAME_PATTERN = re.compile(r"^hidrasmart_is_b[0-9]+$", re.IGNORECASE)
IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
CATASTRO_DNPRC_URL = (
    "https://ovc.catastro.meh.es/OVCServWeb/OVCWcfCallejero/"
    "COVCCallejero.svc/rest/Consulta_DNPRC"
)
CATASTRO_DNPPP_CODIGOS_URL = (
    "https://ovc.catastro.meh.es/ovcservweb/OVCSWLocalizacionRC/"
    "OVCCallejeroCodigos.asmx/Consulta_DNPPP_Codigos"
)
CATASTRO_WFS_CP_URL = "https://ovc.catastro.meh.es/INSPIRE/wfsCP.aspx"
CATASTRO_REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0 Safari/537.36 HidraSmart-Excel2BBDD/1.0"
    ),
    "Accept": "application/xml,text/xml,*/*;q=0.8",
    "Accept-Language": "es-ES,es;q=0.9",
}
CATASTRO_RETRY_HTTP_STATUS = {403, 429, 500, 502, 503, 504}
CATASTRO_RETRY_DELAYS_SECONDS = (0.0, 2.0, 6.0)
CATASTRO_MIN_REQUEST_INTERVAL_SECONDS = 0.2
_CATASTRO_REQUEST_LOCK = threading.Lock()
_CATASTRO_LAST_REQUEST_AT = 0.0
GEO_SOURCE_SHP = "SHP"
GEO_SOURCE_EXCEL = "Excel"
GEO_SOURCE_OPTIONS = (GEO_SOURCE_SHP, GEO_SOURCE_EXCEL)
DEFAULT_SHP_ENCODING = "latin1"
NETWORK_SOURCE_SRID = 25830
NETWORK_TARGET_SRID = 4326
NETWORK_NODOS_FILENAME = "Nodos de la red.shp"
NETWORK_CONDUCCIONES_FILENAME = "conduc_nodos.shp"

# #endregion

# #region Modelos de datos | Backend | Dataclasses ParcelaRow, PoligonoCultivoSourceRow, AwClienteSyncRow
@dataclass
class ParcelaRow:
    refcat: str
    area: float | None
    fecha_alta: str | None
    fecha_baja: str | None
    sector_num: int | None
    sector: str | None
    paraje: str | None
    termino_municipal: str | None
    poligono: int | None
    parcela: int | None
    geometry_wkt: str | None


@dataclass
class PoligonoCultivoSourceRow:
    refcat_poligono: str
    parent_refcat: str
    sector_num: int | None
    fecha_alta: str | None
    fecha_baja: str | None
    dimension_ha: float | None
    poligono_cat: str | None
    cultivo_aprovechamiento: str | None
    geometry_wkt: str | None


@dataclass(frozen=True)
class AwClienteSyncRow:
    id_cliente: int
    nombre: str
    apellidos: str | None
    dni: str
    telefono: str | None
    segundo_telefono: str | None
    movil: str | None
    email: str | None
    dir_codigo_postal: int
    dir_localidad: str
    dir_numero: int
    dir_tipo: str
    dir_nombre: str
    dir_bloque: str | None
    dir_escalera: str | None
    dir_piso: str | None
    sat: int
    id_contable: int | None
    forma_pago: str | None
    cuenta_corriente: str | None
    grupos_gestion: str | None
    comentarios: str | None
    votos: int


@dataclass(frozen=True)
class CatastroParcelGeometry:
    geometry_wkt: str
    fecha_alta: str | None


@dataclass(frozen=True)
class CatastroParcelaExtras:
    paraje: str | None
    termino_municipal: str | None


@dataclass(frozen=True)
class NetworkFeature:
    attrs: dict[str, Any]
    wkt: str

# #endregion

# #region Mapeos Excel y tipo via | Backend | Alias de cabeceras Excel y tipos de via normalizados
AW_CLIENTES_EXCEL_HEADER_ALIASES = {
    "id_cliente": ("numero de usuario", "n usuario", "n de usuario", "idcliente", "id cliente"),
    "nombre": ("nombre",),
    "apellidos": ("apellidos",),
    "direccion": ("direccion",),
    "poblacion": ("poblacion", "localidad"),
    "cp": ("cp", "codigo postal"),
    "telefono": ("telefono",),
    "segundo_telefono": ("segundo telefono", "telefono 2"),
    "movil": ("movil", "celular"),
    "email": ("email", "correo"),
    "nif": ("nif", "dni"),
    "votos": ("votos",),
    "comentarios": ("comentarios", "observaciones"),
    "sat": ("sat",),
    "id_contable": ("identificador contable", "id contable"),
    "forma_pago": ("forma de pago",),
    "cuenta_corriente": ("cuenta corriente",),
    "grupos_gestion": ("grupos gestion",),
}

AW_CLIENTES_STREET_TYPES = {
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

# #endregion

# #region Normalizacion de datos | Backend | Funciones de transformacion y limpieza de datos
def normalize_refcat(value: Any) -> str:
    return "".join(ch for ch in str(value or "").strip().upper() if ch.isalnum())


def normalize_subparcela(value: Any) -> str:
    txt = normalize_refcat(value)
    if not txt:
        return ""
    txt = txt.lstrip("0")
    if not txt or set(txt) == {"0"}:
        return ""
    return txt


def normalize_subparcela_with_base_a(value: Any) -> str:
    subparcela = normalize_subparcela(value)
    return subparcela if subparcela else "A"


def normalize_sector(value: Any) -> int | None:
    if value is None:
        return None
    txt = str(value).strip().replace(",", ".")
    if not txt:
        return None
    try:
        numeric = float(txt)
    except ValueError:
        return None
    if not numeric.is_integer():
        return None
    return int(numeric)


def normalize_float(value: Any) -> float | None:
    if value is None:
        return None
    txt = str(value).strip().replace(",", ".")
    if not txt:
        return None
    try:
        return float(txt)
    except ValueError:
        return None


def to_hectares(area_m2: float | None) -> float | None:
    if area_m2 is None:
        return None
    return area_m2 / 10000.0


def normalize_date(value: Any) -> str | None:
    txt = str(value or "").strip()
    if not txt or txt in {"0", "99999999"}:
        return None
    if len(txt) == 8 and txt.isdigit():
        return f"{txt[0:4]}-{txt[4:6]}-{txt[6:8]}"
    return txt


def normalize_termino_municipal(value: Any) -> str | None:
    return "ARGAMASILLA DE ALBA"


def normalize_int(value: Any) -> int | None:
    if value is None:
        return None
    txt = "".join(ch for ch in str(value).strip() if ch.isdigit())
    if not txt:
        return None
    return int(txt)


def clean_text(value: Any) -> str:
    return " ".join(str(value or "").strip().split())


def clean_client_text(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).replace("_x000D_", " ").strip()
    if not text:
        return None
    return re.sub(r"\s+", " ", text)


def is_particular_cliente(row: AwClienteSyncRow) -> bool:
    full_name = clean_text(f"{row.nombre} {row.apellidos or ''}").upper()
    # Equivale a SQL: NOT LIKE '% Y %'
    return " Y " not in f" {full_name} "


def areas_similares(area_a: float | None, area_b: float | None, tolerancia: float = 0.01) -> bool:
    if area_a is None or area_b is None:
        return False
    diff = abs(area_a - area_b)
    if diff <= tolerancia:
        return True
    base = max(abs(area_a), abs(area_b), 0.001)
    return diff / base <= 0.02


def normalize_excel_header(value: Any) -> str:
    text = clean_client_text(value) or ""
    normalized = unicodedata.normalize("NFKD", text)
    without_marks = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", without_marks.lower()).strip()


def normalize_phone(value: Any) -> str | None:
    text = clean_client_text(value)
    if text is None:
        return None
    if re.fullmatch(r"\d+(?:\.0+)?", text):
        return text.split(".", 1)[0]
    return text


def to_int_with_default(value: Any, default: int | None) -> int | None:
    parsed = normalize_int(value)
    if parsed is None:
        return default
    return parsed


def split_aw_client_address(address_raw: Any) -> dict[str, Any]:
    address = clean_client_text(address_raw) or "SIN DIRECCION"
    upper = address.upper()

    left, right = upper, ""
    if "," in upper:
        left, right = [chunk.strip() for chunk in upper.split(",", 1)]

    left_parts = left.split()
    first = re.sub(r"[^A-Z/.]", "", left_parts[0]) if left_parts else ""
    street_type = AW_CLIENTES_STREET_TYPES.get(first, "CALLE")

    if first in AW_CLIENTES_STREET_TYPES and len(left_parts) > 1:
        street_name = " ".join(left_parts[1:])
    else:
        street_name = left

    number_source = f"{right} {upper}".strip()
    number_match = re.search(r"(?:N[ºO]?\s*)?(\d{1,5})", number_source)
    street_number = int(number_match.group(1)) if number_match else 0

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


def build_aw_cliente_sync_row(
    *,
    id_cliente: Any,
    nombre: Any,
    apellidos: Any,
    dni: Any,
    telefono: Any,
    segundo_telefono: Any,
    movil: Any,
    email: Any,
    dir_codigo_postal: Any,
    dir_localidad: Any,
    dir_numero: Any,
    dir_tipo: Any,
    dir_nombre: Any,
    dir_bloque: Any,
    dir_escalera: Any,
    dir_piso: Any,
    sat: Any,
    id_contable: Any,
    forma_pago: Any,
    cuenta_corriente: Any,
    grupos_gestion: Any,
    comentarios: Any,
    votos: Any,
) -> AwClienteSyncRow | None:
    client_id = normalize_int(id_cliente)
    if client_id is None or client_id <= 0:
        return None

    clean_nombre = clean_client_text(nombre)
    clean_apellidos = clean_client_text(apellidos)

    if clean_nombre is None and clean_apellidos is not None:
        clean_nombre = clean_apellidos
        clean_apellidos = None
    clean_nombre = clean_nombre or "SIN_NOMBRE"

    dni_txt = clean_client_text(dni) or "SIN_DNI"
    localidad = clean_client_text(dir_localidad) or "SIN_LOCALIDAD"
    tipo = clean_client_text(dir_tipo) or "CALLE"
    nombre_calle = (clean_client_text(dir_nombre) or "SIN_DIRECCION")[:45]

    return AwClienteSyncRow(
        id_cliente=client_id,
        nombre=clean_nombre,
        apellidos=clean_apellidos,
        dni=dni_txt,
        telefono=normalize_phone(telefono),
        segundo_telefono=normalize_phone(segundo_telefono),
        movil=normalize_phone(movil),
        email=clean_client_text(email),
        dir_codigo_postal=to_int_with_default(dir_codigo_postal, default=0) or 0,
        dir_localidad=localidad,
        dir_numero=to_int_with_default(dir_numero, default=0) or 0,
        dir_tipo=tipo,
        dir_nombre=nombre_calle,
        dir_bloque=clean_client_text(dir_bloque),
        dir_escalera=clean_client_text(dir_escalera),
        dir_piso=clean_client_text(dir_piso),
        sat=to_int_with_default(sat, default=0) or 0,
        id_contable=to_int_with_default(id_contable, default=None),
        forma_pago=clean_client_text(forma_pago),
        cuenta_corriente=clean_client_text(cuenta_corriente),
        grupos_gestion=clean_client_text(grupos_gestion),
        comentarios=clean_client_text(comentarios),
        votos=to_int_with_default(votos, default=0) or 0,
    )

# #endregion

# #region Utilidades XML Catastro | Backend | Helpers para parseo de XML y contexto SSL
def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def children(element: ET.Element | None, name: str) -> list[ET.Element]:
    if element is None:
        return []
    return [child for child in list(element) if local_name(child.tag) == name]


def first_child(element: ET.Element | None, name: str) -> ET.Element | None:
    found = children(element, name)
    return found[0] if found else None


def find_path(element: ET.Element | None, *path: str) -> ET.Element | None:
    current = element
    for part in path:
        current = first_child(current, part)
        if current is None:
            return None
    return current


def text_path(element: ET.Element | None, *path: str) -> str:
    found = find_path(element, *path)
    return clean_text(found.text if found is not None else "")


def find_first_descendant(element: ET.Element | None, name: str) -> ET.Element | None:
    if element is None:
        return None
    for candidate in element.iter():
        if local_name(candidate.tag) == name:
            return candidate
    return None


def descendant_text(element: ET.Element | None, name: str) -> str:
    found = find_first_descendant(element, name)
    return clean_text(found.text if found is not None else "")


def find_lorus(dt: ET.Element | None) -> ET.Element | None:
    for path in (("locs", "lors", "lorus"), ("locs", "lous", "lorus")):
        lorus = find_path(dt, *path)
        if lorus is not None:
            return lorus
    if dt is None:
        return None
    for element in dt.iter():
        if local_name(element.tag) == "lorus":
            return element
    return None


def first_descendant_text(element: ET.Element | None, names: tuple[str, ...]) -> str:
    if element is None:
        return ""
    targets = {name.lower() for name in names}
    for candidate in element.iter():
        if local_name(candidate.tag).lower() in targets:
            value = clean_text(candidate.text)
            if value:
                return value
    return ""


def build_ssl_context() -> ssl.SSLContext:
    try:
        import certifi
    except ImportError:
        return ssl.create_default_context()
    return ssl.create_default_context(cafile=certifi.where())


def wait_for_catastro_slot() -> None:
    global _CATASTRO_LAST_REQUEST_AT
    with _CATASTRO_REQUEST_LOCK:
        now = time.monotonic()
        wait_seconds = CATASTRO_MIN_REQUEST_INTERVAL_SECONDS - (now - _CATASTRO_LAST_REQUEST_AT)
        if wait_seconds > 0:
            time.sleep(wait_seconds)
        _CATASTRO_LAST_REQUEST_AT = time.monotonic()


def fetch_catastro_bytes(url: str, timeout: float) -> tuple[bytes | None, str | None]:
    last_error: str | None = None
    for attempt, delay in enumerate(CATASTRO_RETRY_DELAYS_SECONDS, start=1):
        if delay > 0:
            time.sleep(delay)

        wait_for_catastro_slot()
        request = urllib.request.Request(url, headers=CATASTRO_REQUEST_HEADERS)
        try:
            with urllib.request.urlopen(request, timeout=timeout, context=build_ssl_context()) as response:
                return response.read(), None
        except urllib.error.HTTPError as exc:
            last_error = f"error HTTP: {exc}"
            if exc.code not in CATASTRO_RETRY_HTTP_STATUS or attempt == len(CATASTRO_RETRY_DELAYS_SECONDS):
                return None, last_error
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            last_error = f"error HTTP: {exc}"
            if attempt == len(CATASTRO_RETRY_DELAYS_SECONDS):
                return None, last_error

    return None, last_error or "error HTTP desconocido"
# #endregion


# #region API Catastro | Backend | Consultas web de paraje y geometrias WFS
def fetch_paraje_from_catastro(refcat: str, timeout: float = 12.0) -> tuple[str | None, str | None]:
    url = f"{CATASTRO_DNPRC_URL}?{urllib.parse.urlencode({'RefCat': normalize_refcat(refcat)})}"
    body, http_error = fetch_catastro_bytes(url, timeout)
    if body is None:
        return None, http_error
    xml_text = body.decode("utf-8", errors="replace")

    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return None, f"xml invalido: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return None, "; ".join(errors)

    for bico in [element for element in root.iter() if local_name(element.tag) == "bico"]:
        bi = first_child(bico, "bi")
        dt = first_child(bi, "dt")
        lorus = find_lorus(dt)
        paraje = clean_text(text_path(lorus, "npa")).upper()
        if paraje:
            return paraje, None

    for candidate in [element for element in root.iter() if local_name(element.tag) == "rcdnp"]:
        dt = first_child(candidate, "dt")
        lorus = find_lorus(dt)
        paraje = clean_text(text_path(lorus, "npa")).upper()
        if paraje:
            return paraje, None

    return None, "catastro no devolvio paraje"


def _catastro_dt_matches_refcat(dt: ET.Element | None, refcat: str) -> bool:
    ref = normalize_refcat(refcat)
    if len(ref) < 5:
        return False
    loine = find_first_descendant(dt, "loine")
    if loine is None:
        return False
    cod_provincia = clean_text(text_path(loine, "cp")).zfill(2)
    cod_municipio = clean_text(text_path(loine, "cm")).zfill(3)
    return cod_provincia == ref[0:2] and cod_municipio == ref[2:5]


def _extract_parcela_extras_from_dt(dt: ET.Element | None) -> CatastroParcelaExtras:
    lorus = find_lorus(dt)
    paraje = clean_text(text_path(lorus, "npa")).upper() if lorus is not None else ""
    termino = clean_text(text_path(dt, "nm")).upper()
    if not termino:
        termino = first_descendant_text(dt, ("nm", "municipio")).upper()
    return CatastroParcelaExtras(
        paraje=paraje or None,
        termino_municipal=termino or None,
    )


def fetch_parcela_extras_from_catastro(
    refcat: str, timeout: float = 12.0
) -> tuple[CatastroParcelaExtras | None, str | None]:
    refcat = parent_refcat_from_poligono(refcat)
    url = f"{CATASTRO_DNPRC_URL}?{urllib.parse.urlencode({'RefCat': normalize_refcat(refcat)})}"
    body, http_error = fetch_catastro_bytes(url, timeout)
    if body is None:
        return None, http_error
    xml_text = body.decode("utf-8", errors="replace")

    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return None, f"xml invalido: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return None, "; ".join(errors)

    dt_candidates: list[ET.Element] = []
    for bico in [element for element in root.iter() if local_name(element.tag) == "bico"]:
        bi = first_child(bico, "bi")
        dt = first_child(bi, "dt")
        if dt is not None:
            dt_candidates.append(dt)
    for rcdnp in [element for element in root.iter() if local_name(element.tag) == "rcdnp"]:
        dt = first_child(rcdnp, "dt")
        if dt is not None:
            dt_candidates.append(dt)

    if not dt_candidates:
        return None, "catastro no devolvio datos de parcela"

    selected_dt = next(
        (dt for dt in dt_candidates if _catastro_dt_matches_refcat(dt, refcat)),
        dt_candidates[0],
    )
    extras = _extract_parcela_extras_from_dt(selected_dt)
    if extras.paraje or extras.termino_municipal:
        return extras, None
    return None, "catastro no devolvio paraje ni terminoMunicipal"


def wfs_parcels_by_zoning_url(cod_zona: str) -> str:
    return f"{CATASTRO_WFS_CP_URL}?{urllib.parse.urlencode({
        'service': 'wfs',
        'version': '2',
        'request': 'getfeature',
        'STOREDQUERIE_ID': 'GetParcelsByZoning',
        'cod_zona': cod_zona,
        'srsname': 'EPSG::4326',
    })}"


def parse_wfs_exception(xml_text: str) -> str:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        return ""
    errors = [
        clean_text(element.text)
        for element in root.iter()
        if local_name(element.tag) in {"ExceptionText", "ServiceException"}
    ]
    return "; ".join(error for error in errors if error)


def parse_float_list(value: str) -> list[float]:
    numbers: list[float] = []
    for part in clean_text(value).split():
        try:
            numbers.append(float(part))
        except ValueError:
            continue
    return numbers


def format_wkt_number(value: float) -> str:
    return f"{value:.8f}".rstrip("0").rstrip(".")


def read_wfs_ring_wkt_points(ring_element: ET.Element | None) -> list[str]:
    pos_list = find_first_descendant(ring_element, "posList")
    if pos_list is None or not pos_list.text:
        return []
    numbers = parse_float_list(pos_list.text)
    if len(numbers) < 4:
        return []

    points: list[str] = []
    # Catastro devuelve EPSG::4326 como lat lon; WKT usa x y, es decir lon lat.
    for lat, lon in zip(numbers[0::2], numbers[1::2], strict=False):
        points.append(f"{format_wkt_number(lon)} {format_wkt_number(lat)}")
    return points


def wfs_feature_to_multipolygon_wkt(feature: ET.Element) -> str | None:
    polygons: list[str] = []
    for patch in [element for element in feature.iter() if local_name(element.tag) == "PolygonPatch"]:
        exterior = find_path(patch, "exterior", "LinearRing")
        exterior_points = read_wfs_ring_wkt_points(exterior)
        if len(exterior_points) < 4:
            continue
        rings = ["(" + ", ".join(exterior_points) + ")"]
        for interior in children(patch, "interior"):
            interior_points = read_wfs_ring_wkt_points(first_child(interior, "LinearRing"))
            if len(interior_points) >= 4:
                rings.append("(" + ", ".join(interior_points) + ")")
        polygons.append("(" + ", ".join(rings) + ")")

    if not polygons:
        return None
    return "MULTIPOLYGON (" + ", ".join(polygons) + ")"


def normalize_wfs_date(value: str) -> str | None:
    txt = clean_text(value)
    if not txt:
        return None
    return txt.split("T", 1)[0][:10] or None


def parse_wfs_parcel_geometries(xml_text: str) -> tuple[dict[str, CatastroParcelGeometry], str | None]:
    if not xml_text.strip():
        return {}, "respuesta vacia"
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return {}, f"xml WFS invalido: {exc}"

    exception = parse_wfs_exception(xml_text)
    if exception:
        return {}, exception

    geometries: dict[str, CatastroParcelGeometry] = {}
    for element in root.iter():
        if local_name(element.tag) != "CadastralParcel":
            continue
        refcat = normalize_refcat(descendant_text(element, "nationalCadastralReference"))
        if not refcat:
            local_id = descendant_text(element, "localId")
            refcat = normalize_refcat(local_id)
        geometry_wkt = wfs_feature_to_multipolygon_wkt(element)
        fecha_alta = normalize_wfs_date(descendant_text(element, "beginLifespanVersion"))
        if refcat and geometry_wkt:
            geometries[refcat] = CatastroParcelGeometry(
                geometry_wkt=geometry_wkt,
                fecha_alta=fecha_alta,
            )

    return geometries, None if geometries else "catastro no devolvio geometrias de parcelas"


def fetch_parcel_geometries_from_catastro_zoning(
    cod_zona: str, timeout: float = 25.0
) -> tuple[dict[str, CatastroParcelGeometry], str | None]:
    url = wfs_parcels_by_zoning_url(cod_zona)
    body, http_error = fetch_catastro_bytes(url, timeout)
    if body is None:
        return {}, http_error

    xml_text = body.decode("utf-8", errors="replace")
    if "�" in xml_text[:500]:
        xml_text = body.decode("ISO-8859-1", errors="replace")
    return parse_wfs_parcel_geometries(xml_text)
# #endregion

# #region Carga SHP | Backend | Lectura de shapefiles de parcelas y poligonos de cultivo

def resolve_parcelas_shp_file(base_dir: Path) -> Path | None:
    candidates = [
        base_dir / "SHP" / "parcelas" / "parcelas_actualizadas.SHP",
        base_dir / "SHP" / "parcelas" / "parcelas_actualizadas.shp",
        base_dir / "parcelas" / "parcelas_actualizadas.SHP",
        base_dir / "parcelas" / "parcelas_actualizadas.shp",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def load_parcel_geometries_from_shp(base_dir: Path) -> tuple[dict[str, CatastroParcelGeometry], str | None]:
    shp_path = resolve_parcelas_shp_file(base_dir)
    if shp_path is None:
        return {}, "no existe SHP a BBDD/parcelas/parcelas_actualizadas.SHP"

    try:
        import shapefile
        from pyproj import CRS, Transformer
        from shapely.geometry import MultiPolygon, shape as shapely_shape
        from shapely.ops import transform as shapely_transform
    except ImportError as exc:
        return {}, f"dependencia SHP no disponible: {exc}"

    try:
        prj_path = shp_path.with_suffix(".prj")
        source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8")) if prj_path.is_file() else CRS.from_epsg(25830)
        transformer = Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True)
        reader = shapefile.Reader(str(shp_path))
        field_names = [field[0] for field in reader.fields[1:]]
        refcat_field = next((name for name in field_names if normalize_excel_header(name) == "refcat"), None)
        fecha_alta_field = next((name for name in field_names if normalize_excel_header(name) == "fechaalta"), None)
        if refcat_field is None:
            return {}, f"{shp_path.name} no contiene campo REFCAT"

        geometries: dict[str, CatastroParcelGeometry] = {}
        for shape_record in reader.iterShapeRecords():
            record = dict(zip(field_names, shape_record.record, strict=False))
            refcat = normalize_refcat(record.get(refcat_field))
            if not refcat:
                continue
            geom = shapely_shape(shape_record.shape.__geo_interface__)
            geom = shapely_transform(transformer.transform, geom)
            if geom.geom_type == "Polygon":
                geom = MultiPolygon([geom])
            if geom.is_empty:
                continue
            fecha_alta = normalize_date(record.get(fecha_alta_field)) if fecha_alta_field else None
            geometries[refcat] = CatastroParcelGeometry(
                geometry_wkt=geom.wkt,
                fecha_alta=fecha_alta,
            )
    except Exception as exc:
        return {}, f"error leyendo {shp_path.name}: {exc}"

    return geometries, None if geometries else f"{shp_path.name} no contiene geometrias utilizables"


def resolve_default_shp_dir(base_dir: Path) -> Path | None:
    candidates = [
        base_dir / "SHP",
        base_dir,
        base_dir.parent / "SHP",
    ]
    for candidate in candidates:
        if candidate.is_dir():
            return candidate.resolve()
    return None


def resolve_default_network_shp_dir(base_dir: Path) -> Path | None:
    candidates = [
        base_dir.parent / "CapasRed_CRPEP",
        base_dir / "CapasRed_CRPEP",
        base_dir.parent,
        base_dir,
    ]
    for candidate in candidates:
        nodos_path = candidate / NETWORK_NODOS_FILENAME
        conducciones_path = candidate / NETWORK_CONDUCCIONES_FILENAME
        if nodos_path.is_file() and conducciones_path.is_file():
            return candidate.resolve()
    return None


def clean_optional_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        return value or None
    return value


def network_sql_literal(value: Any) -> str:
    value = clean_optional_value(value)
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return "NULL"
        return str(value)
    return "'" + str(value).replace("'", "''") + "'"


def network_geometry_sql(wkt: str | None) -> str:
    if not wkt:
        return "NULL"
    return f"ST_GeomFromText({network_sql_literal(wkt)}, {NETWORK_TARGET_SRID})"


def network_fmt_coord(value: float) -> str:
    return f"{value:.6f}".rstrip("0").rstrip(".")


def network_to_sql_coords(transformer: Any, x: float, y: float) -> tuple[float, float]:
    lon, lat = transformer.transform(x, y)
    return float(lon), float(lat)


def network_point_parts(shape_object: Any, attrs: dict[str, Any]) -> list[tuple[float, float, float]]:
    points = getattr(shape_object, "points", None) or []
    if not points:
        return []
    x, y = points[0]
    z_values = getattr(shape_object, "z", None) or []
    z = attrs.get("Z")
    if clean_optional_value(z) is None and z_values:
        z = z_values[0]
    try:
        z_float = float(z)
    except (TypeError, ValueError):
        z_float = 0.0
    return [(float(x), float(y), z_float)]


def network_line_parts(shape_object: Any) -> list[list[tuple[float, float, float]]]:
    points = getattr(shape_object, "points", None) or []
    if not points:
        return []
    parts = list(getattr(shape_object, "parts", []) or [0]) + [len(points)]
    z_values = getattr(shape_object, "z", None) or []
    all_parts: list[list[tuple[float, float, float]]] = []
    for start, end in zip(parts, parts[1:], strict=False):
        part: list[tuple[float, float, float]] = []
        for idx in range(start, end):
            x, y = points[idx]
            z = z_values[idx] if idx < len(z_values) else 0.0
            part.append((float(x), float(y), float(z)))
        if len(part) >= 2:
            all_parts.append(part)
    return all_parts


def network_coords_to_wkt(
    coords: list[tuple[float, float, float]],
    transformer: Any,
) -> str:
    sql_coords = [network_to_sql_coords(transformer, x, y) for x, y, _z in coords]
    return ", ".join(f"{network_fmt_coord(x)} {network_fmt_coord(y)}" for x, y in sql_coords)


def network_shape_to_wkt(shape_object: Any, attrs: dict[str, Any], transformer: Any) -> str:
    shape_type_name = str(getattr(shape_object, "shapeTypeName", "")).upper()
    if shape_type_name.startswith("POINT"):
        points = network_point_parts(shape_object, attrs)
        if not points:
            return "POINT EMPTY"
        x, y, _z = points[0]
        x, y = network_to_sql_coords(transformer, x, y)
        return f"POINT ({network_fmt_coord(x)} {network_fmt_coord(y)})"

    parts = network_line_parts(shape_object)
    if not parts:
        return "LINESTRING EMPTY"
    if len(parts) == 1:
        return f"LINESTRING ({network_coords_to_wkt(parts[0], transformer)})"
    body = ", ".join(f"({network_coords_to_wkt(part, transformer)})" for part in parts)
    return f"MULTILINESTRING ({body})"


def load_network_layer(path: Path) -> list[NetworkFeature]:
    import shapefile
    from pyproj import Transformer

    transformer = Transformer.from_crs(
        f"EPSG:{NETWORK_SOURCE_SRID}",
        f"EPSG:{NETWORK_TARGET_SRID}",
        always_xy=True,
    )
    last_error: Exception | None = None
    for encoding in (DEFAULT_SHP_ENCODING, "cp1252", "latin1", "utf-8"):
        try:
            with shapefile.Reader(str(path), encoding=encoding) as reader:
                fields = [field[0] for field in reader.fields if field[0] != "DeletionFlag"]
                features: list[NetworkFeature] = []
                for shape_record in reader.iterShapeRecords():
                    attrs = dict(zip(fields, list(shape_record.record), strict=False))
                    wkt = network_shape_to_wkt(shape_record.shape, attrs, transformer)
                    features.append(NetworkFeature(attrs=attrs, wkt=wkt))
                return features
        except UnicodeDecodeError as exc:
            last_error = exc
    raise RuntimeError(f"No se pudo leer {path.name}: {last_error}")


def load_network_features(base_dir: Path | None) -> tuple[list[NetworkFeature], list[NetworkFeature], str]:
    if base_dir is None:
        return [], [], "Aviso: no se encontro carpeta con Nodos de la red.shp y conduc_nodos.shp."

    nodos_path = base_dir / NETWORK_NODOS_FILENAME
    conducciones_path = base_dir / NETWORK_CONDUCCIONES_FILENAME
    missing = [str(path) for path in (nodos_path, conducciones_path) if not path.is_file()]
    if missing:
        return [], [], "Aviso: faltan SHP de nodos/conducciones: " + " | ".join(missing)

    try:
        nodos = load_network_layer(nodos_path)
        conducciones = load_network_layer(conducciones_path)
    except Exception as exc:
        return [], [], f"Aviso: error leyendo nodos/conducciones en {base_dir}: {exc}"

    return (
        nodos,
        conducciones,
        f"SHP nodos/conducciones: {base_dir}. Nodos: {len(nodos)} | Conducciones: {len(conducciones)}.",
    )


def find_shp_file(shp_dir: Path | None, kind: str) -> Path | None:
    if shp_dir is None or not shp_dir.is_dir():
        return None

    shp_files = sorted(path for path in shp_dir.rglob("*") if path.is_file() and path.suffix.lower() == ".shp")
    if not shp_files:
        return None

    def normalized_path(path: Path) -> str:
        try:
            text = str(path.relative_to(shp_dir))
        except ValueError:
            text = str(path)
        return normalize_excel_header(text).replace(" ", "")

    def score(path: Path) -> int:
        text = normalized_path(path)
        if kind == "parcelas":
            if "subparce" in text or "subparcela" in text:
                return -1
            points = 0
            if "parcela" in text:
                points += 10
            if "actualizada" in text:
                points += 2
            return points
        if kind == "subparcelas":
            points = 0
            if "subparce" in text or "subparcela" in text:
                points += 10
            if "actualizada" in text:
                points += 2
            return points
        return 0

    scored = [(score(path), path) for path in shp_files]
    scored = [(points, path) for points, path in scored if points > 0]
    if not scored:
        return None
    scored.sort(key=lambda item: (-item[0], str(item[1]).lower()))
    return scored[0][1].resolve()


def find_subparcelas_actualizadas_shp_file(shp_dir: Path | None) -> Path | None:
    if shp_dir is None or not shp_dir.is_dir():
        return None

    shp_files = sorted(path for path in shp_dir.rglob("*") if path.is_file() and path.suffix.lower() == ".shp")
    if not shp_files:
        return None

    for path in shp_files:
        try:
            relative_text = str(path.relative_to(shp_dir))
        except ValueError:
            relative_text = str(path)
        normalized = normalize_excel_header(relative_text).replace(" ", "")
        if "subparcelasactualizadas" in normalized or "subparceactualizadas" in normalized:
            return path.resolve()
    return None


def first_field_name(field_names: list[str], candidates: tuple[str, ...]) -> str | None:
    normalized_fields = {normalize_excel_header(name): name for name in field_names}
    for candidate in candidates:
        found = normalized_fields.get(normalize_excel_header(candidate))
        if found is not None:
            return found
    return None


def read_shp_transformer(shp_path: Path) -> Any:
    from pyproj import CRS, Transformer

    prj_candidates = [
        shp_path.with_suffix(".prj"),
        shp_path.with_suffix(".PRJ"),
    ]
    prj_path = next((path for path in prj_candidates if path.is_file()), None)
    source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8")) if prj_path is not None else CRS.from_epsg(25830)
    return Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True).transform


def shp_shape_to_multipolygon_wkt(shape_object: Any, transformer: Any) -> str | None:
    from shapely.geometry import MultiPolygon, Polygon, shape as shapely_shape
    from shapely.ops import transform as shapely_transform
    from shapely.wkt import dumps as wkt_dumps

    geometry = shapely_shape(shape_object.__geo_interface__)
    geometry = shapely_transform(transformer, geometry)
    if geometry.is_empty:
        return None
    if isinstance(geometry, Polygon):
        geometry = MultiPolygon([geometry])
    elif not isinstance(geometry, MultiPolygon):
        polygons = [part for part in getattr(geometry, "geoms", []) if isinstance(part, Polygon)]
        if not polygons:
            return None
        geometry = MultiPolygon(polygons)
    return wkt_dumps(geometry, rounding_precision=15, trim=True)


def load_shp_parcelas_rows(shp_dir: Path | None) -> tuple[dict[str, ParcelaRow], str]:
    shp_path = find_shp_file(shp_dir, "parcelas")
    if shp_path is None:
        folder = str(shp_dir) if shp_dir is not None else "sin carpeta SHP"
        return {}, f"Aviso: no se encontro SHP de parcelas en {folder}. No se puede generar ge_parcelas desde SHP."

    try:
        import shapefile
    except ImportError as exc:
        return {}, f"Aviso: dependencia SHP no disponible: {exc}. No se puede generar ge_parcelas desde SHP."

    try:
        transformer = read_shp_transformer(shp_path)
        rows: dict[str, ParcelaRow] = {}
        skipped_rows = 0
        duplicate_rows = 0
        geometry_errors = 0

        with shapefile.Reader(str(shp_path), encoding=DEFAULT_SHP_ENCODING) as reader:
            field_names = [field[0] for field in reader.fields[1:]]
            refcat_field = first_field_name(field_names, ("refcat", "referencia catastral"))
            area_field = first_field_name(field_names, ("area", "superficie"))
            fecha_alta_field = first_field_name(field_names, ("fechaalta", "fecha alta"))
            fecha_baja_field = first_field_name(field_names, ("fechabaja", "fecha baja"))
            sector_field = first_field_name(field_names, ("sector",))
            masa_field = first_field_name(field_names, ("masa", "poligono"))
            parcela_field = first_field_name(field_names, ("parcela",))

            if refcat_field is None:
                return {}, f"Aviso: {shp_path.name} no contiene campo REFCAT. No se puede generar ge_parcelas desde SHP."

            for shape_record in reader.iterShapeRecords():
                record = dict(zip(field_names, shape_record.record, strict=False))
                refcat = parent_refcat_from_poligono(record.get(refcat_field))
                if not refcat:
                    skipped_rows += 1
                    continue
                if refcat in rows:
                    duplicate_rows += 1
                    continue

                sector_num = normalize_sector(record.get(sector_field)) if sector_field else None
                geometry_wkt = None
                try:
                    geometry_wkt = shp_shape_to_multipolygon_wkt(shape_record.shape, transformer)
                except Exception:
                    geometry_errors += 1

                rows[refcat] = ParcelaRow(
                    refcat=refcat,
                    area=normalize_float(record.get(area_field)) if area_field else None,
                    fecha_alta=normalize_date(record.get(fecha_alta_field)) if fecha_alta_field else None,
                    fecha_baja=normalize_date(record.get(fecha_baja_field)) if fecha_baja_field else None,
                    sector_num=sector_num,
                    sector=f"SECTOR {sector_num}" if sector_num is not None else None,
                    paraje=None,
                    termino_municipal=normalize_termino_municipal(None),
                    poligono=normalize_int(record.get(masa_field)) if masa_field else None,
                    parcela=normalize_int(record.get(parcela_field)) if parcela_field else None,
                    geometry_wkt=geometry_wkt,
                )
    except Exception as exc:
        return {}, f"Aviso: error leyendo {shp_path}: {exc}. No se puede generar ge_parcelas desde SHP."

    return (
        rows,
        (
            f"SHP parcelas ge_parcelas: {shp_path}. refcat utilizables: {len(rows)} "
            f"(filas ignoradas: {skipped_rows}, duplicadas: {duplicate_rows}, "
            f"geometrias con error: {geometry_errors})."
        ),
    )


def load_shp_poligonos_cultivo_rows_from_shp(
    shp_path: Path,
    parcela_rows: dict[str, ParcelaRow],
) -> tuple[dict[str, PoligonoCultivoSourceRow], str]:
    try:
        import shapefile
    except ImportError as exc:
        return {}, f"Aviso: dependencia SHP no disponible: {exc}. No se puede generar ge_poligonoscultivo desde SHP."

    try:
        transformer = read_shp_transformer(shp_path)
        source_rows: dict[str, PoligonoCultivoSourceRow] = {}
        skipped_rows = 0
        duplicate_rows = 0
        geometry_errors = 0
        without_sector = 0

        with shapefile.Reader(str(shp_path), encoding=DEFAULT_SHP_ENCODING) as reader:
            field_names = [field[0] for field in reader.fields[1:]]
            refcat_field = first_field_name(field_names, ("refcat", "referencia catastral"))
            subparcela_field = first_field_name(field_names, ("subparce", "subparcela", "letra"))
            area_field = first_field_name(field_names, ("area", "superficie"))
            fecha_alta_field = first_field_name(field_names, ("fechaalta", "fecha alta"))
            fecha_baja_field = first_field_name(field_names, ("fechabaja", "fecha baja"))

            if refcat_field is None or subparcela_field is None:
                return {}, (
                    f"Aviso: {shp_path.name} no contiene campos REFCAT y SUBPARCE. "
                    "No se puede generar ge_poligonoscultivo desde SHP."
                )

            for shape_record in reader.iterShapeRecords():
                record = dict(zip(field_names, shape_record.record, strict=False))
                parent_refcat = parent_refcat_from_poligono(record.get(refcat_field))
                subparcela = normalize_subparcela_with_base_a(record.get(subparcela_field))
                if not parent_refcat:
                    skipped_rows += 1
                    continue

                refcat_poligono = build_refcat_poligono(parent_refcat, subparcela)
                if refcat_poligono in source_rows:
                    duplicate_rows += 1
                    continue

                parent_row = parcela_rows.get(parent_refcat)
                sector_num = parent_row.sector_num if parent_row is not None else None
                if sector_num is None:
                    without_sector += 1

                geometry_wkt = None
                try:
                    geometry_wkt = shp_shape_to_multipolygon_wkt(shape_record.shape, transformer)
                except Exception:
                    geometry_errors += 1

                area_m2 = normalize_float(record.get(area_field)) if area_field else None
                source_rows[refcat_poligono] = PoligonoCultivoSourceRow(
                    refcat_poligono=refcat_poligono,
                    parent_refcat=parent_refcat,
                    sector_num=sector_num,
                    fecha_alta=normalize_date(record.get(fecha_alta_field)) if fecha_alta_field else None,
                    fecha_baja=normalize_date(record.get(fecha_baja_field)) if fecha_baja_field else None,
                    dimension_ha=to_hectares(area_m2),
                    poligono_cat=subparcela,
                    cultivo_aprovechamiento=None,
                    geometry_wkt=geometry_wkt,
                )
    except Exception as exc:
        return {}, f"Aviso: error leyendo {shp_path}: {exc}. No se puede generar ge_poligonoscultivo desde SHP."

    source_rows, singleton_without_letter = normalize_singleton_poligonos_cultivo_refcats(source_rows)

    return (
        source_rows,
        (
            f"SHP poligonos cultivo: {shp_path}. refcat utilizables: {len(source_rows)} "
            f"(filas ignoradas: {skipped_rows}, duplicadas: {duplicate_rows}, "
            f"sin sector heredado: {without_sector}, geometrias con error: {geometry_errors}, "
            f"unicos sin letra: {singleton_without_letter})."
        ),
    )


def load_shp_poligonos_cultivo_rows(
    shp_dir: Path | None,
    parcela_rows: dict[str, ParcelaRow],
) -> tuple[dict[str, PoligonoCultivoSourceRow], str]:
    shp_path = find_shp_file(shp_dir, "subparcelas")
    if shp_path is None:
        folder = str(shp_dir) if shp_dir is not None else "sin carpeta SHP"
        return {}, f"Aviso: no se encontro SHP de subparcelas/poligonos de cultivo en {folder}."
    return load_shp_poligonos_cultivo_rows_from_shp(shp_path, parcela_rows)

# #endregion

# #region Cultivos Catastro | Backend | Consulta de aprovechamiento desde Catastro
def format_subparcela_catastro(value: str) -> str:
    text = clean_text(value).upper()
    if not text or text == "0":
        return "000A"
    if len(text) == 1 and text.isalpha():
        return f"000{text}"
    if text.isdigit():
        return text.zfill(4)
    if len(text) < 4:
        return text.rjust(4, "0")
    return text


def parse_cultivo_map_from_dnprc(xml_text: str, parent_refcat: str) -> tuple[dict[str, str], str | None]:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return {}, f"xml invalido: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return {}, "; ".join(errors)

    parent_refcat = normalize_refcat(parent_refcat)
    cultivo_map: dict[str, str] = {}
    bicos = [element for element in root.iter() if local_name(element.tag) == "bico"]
    total_spr = 0
    spr_without_dspr = 0
    dcc_empty = 0
    dcc_values: list[str] = []

    for bico in bicos:
        sprs = [element for element in bico.iter() if local_name(element.tag) == "spr"]
        if not sprs:
            continue
        total_spr += len(sprs)
        for spr in sprs:
            dspr = first_child(spr, "dspr")
            if dspr is None:
                spr_without_dspr += 1
                continue
            sub = format_subparcela_catastro(text_path(spr, "cspr"))
            cultivo = clean_text(text_path(dspr, "dcc")).upper()
            if not cultivo:
                dcc_empty += 1
                continue
            if len(dcc_values) < 5:
                dcc_values.append(cultivo)
            # clave larga (000A)
            k_long = normalize_refcat(f"{parent_refcat}{sub}")
            cultivo_map[k_long] = cultivo
            # clave corta (A) si aplica
            sub_short = sub.lstrip("0")
            if sub_short:
                k_short = normalize_refcat(f"{parent_refcat}{sub_short}")
                cultivo_map[k_short] = cultivo
            # algunos registros guardan la subparcela base sin sufijo
            if sub == "000A":
                cultivo_map[parent_refcat] = cultivo
    if not cultivo_map:
        sample = ", ".join(dcc_values) if dcc_values else "<sin dcc>"
        return (
            {},
            (
                "catastro no devolvio cultivo/aprovechamiento util "
                f"(bico={len(bicos)}, spr={total_spr}, spr_sin_dspr={spr_without_dspr}, "
                f"dcc_vacio={dcc_empty}, dcc_muestra={sample})"
            ),
        )
    return cultivo_map, None


def fetch_dnprc_xml(refcat: str, timeout: float = 12.0) -> tuple[str | None, str | None]:
    url = f"{CATASTRO_DNPRC_URL}?{urllib.parse.urlencode({'RefCat': normalize_refcat(refcat)})}"
    body, http_error = fetch_catastro_bytes(url, timeout)
    if body is None:
        return None, http_error
    return body.decode("utf-8", errors="replace"), None


def parent_refcat_to_dnppp_codes(parent_refcat: str) -> tuple[str, str, str, str] | None:
    ref = normalize_refcat(parent_refcat)
    if len(ref) < 14:
        return None
    cod_provincia = ref[0:2]
    cod_municipio = ref[2:5]
    poligono = ref[6:9]
    parcela = ref[9:14]
    if not (cod_provincia + cod_municipio + poligono + parcela).isdigit():
        return None
    return cod_provincia, cod_municipio, poligono, parcela


def fetch_dnppp_candidate_refcats(parent_refcat: str, timeout: float = 12.0) -> tuple[list[str], str | None]:
    codes = parent_refcat_to_dnppp_codes(parent_refcat)
    if codes is None:
        return [], "no se pudieron derivar codigos provincia/municipio/poligono/parcela desde refcat"

    cod_provincia, cod_municipio, poligono, parcela = codes
    params = {
        "CodigoProvincia": cod_provincia,
        "CodigoMunicipio": cod_municipio,
        "CodigoMunicipioINE": "",
        "Poligono": poligono,
        "Parcela": parcela,
    }
    url = f"{CATASTRO_DNPPP_CODIGOS_URL}?{urllib.parse.urlencode(params)}"
    body, http_error = fetch_catastro_bytes(url, timeout)
    if body is None:
        return [], f"error HTTP en DNPPP_Codigos: {http_error}"
    xml_text = body.decode("utf-8", errors="replace")

    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return [], f"xml invalido DNPPP_Codigos: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return [], "; ".join(errors)

    refs: list[str] = []
    for rcdnp in [element for element in root.iter() if local_name(element.tag) == "rcdnp"]:
        rc = first_child(rcdnp, "rc")
        pc1 = clean_text(text_path(rc, "pc1"))
        pc2 = clean_text(text_path(rc, "pc2"))
        car = clean_text(text_path(rc, "car"))
        cc1 = clean_text(text_path(rc, "cc1"))
        cc2 = clean_text(text_path(rc, "cc2"))

        ref14 = normalize_refcat(f"{pc1}{pc2}")
        if ref14:
            refs.append(ref14)
        ref20 = normalize_refcat(f"{pc1}{pc2}{car}{cc1}{cc2}")
        if ref20:
            refs.append(ref20)

    refs = list(dict.fromkeys(refs))
    if not refs:
        return [], "DNPPP_Codigos sin referencias candidatas"
    return refs, None


def fetch_cultivo_map_from_catastro(parent_refcat: str, timeout: float = 12.0) -> tuple[dict[str, str], str | None]:
    parent_refcat = normalize_refcat(parent_refcat)[:14]

    xml_text, primary_http_error = fetch_dnprc_xml(parent_refcat, timeout=timeout)
    if xml_text is not None:
        cultivo_map, parse_error = parse_cultivo_map_from_dnprc(xml_text, parent_refcat)
        if cultivo_map:
            return cultivo_map, None
        primary_error = parse_error or "DNPRC sin datos de cultivo"
    else:
        cultivo_map = {}
        primary_error = primary_http_error or "DNPRC sin respuesta"

    candidate_refs, dnppp_error = fetch_dnppp_candidate_refcats(parent_refcat, timeout=timeout)
    if not candidate_refs:
        return {}, f"{primary_error} | fallback DNPPP_Codigos: {dnppp_error or 'sin candidatos'}"

    merged_map: dict[str, str] = {}
    fallback_errors: list[str] = []

    for candidate_ref in candidate_refs:
        xml_candidate, http_error = fetch_dnprc_xml(candidate_ref, timeout=timeout)
        if xml_candidate is None:
            fallback_errors.append(f"{candidate_ref}: {http_error}")
            continue
        candidate_map, parse_error = parse_cultivo_map_from_dnprc(xml_candidate, parent_refcat)
        if candidate_map:
            merged_map.update(candidate_map)
        elif parse_error:
            fallback_errors.append(f"{candidate_ref}: {parse_error}")

    if merged_map:
        return merged_map, None

    details = " | ".join(fallback_errors[:4]) if fallback_errors else "sin detalle adicional"
    return (
        {},
        f"{primary_error} | fallback DNPPP_Codigos sin cultivo ({len(candidate_refs)} candidatos): {details}",
    )


def parse_poligono_parcela(refcat: str) -> tuple[int | None, int | None]:
    if len(refcat) >= 14 and refcat[5:6].isalpha():
        try:
            return int(refcat[6:9]), int(refcat[9:14])
        except ValueError:
            return None, None
    return None, None

# #endregion

# #region Constructores SQL base | Backend | Funciones sql_string, sql_date, sql_geometry y utilidades
def build_refcat_poligono(parent_refcat: str, subparcela: str) -> str:
    if not subparcela:
        return parent_refcat
    return f"{parent_refcat}{subparcela}"


def normalize_singleton_poligonos_cultivo_refcats(
    rows: dict[str, PoligonoCultivoSourceRow],
) -> tuple[dict[str, PoligonoCultivoSourceRow], int]:
    rows_by_parent: dict[str, list[PoligonoCultivoSourceRow]] = defaultdict(list)
    for row in rows.values():
        rows_by_parent[row.parent_refcat].append(row)

    normalized_rows: dict[str, PoligonoCultivoSourceRow] = {}
    normalized_count = 0
    for parent_refcat, parent_rows in rows_by_parent.items():
        if len(parent_rows) == 1:
            row = parent_rows[0]
            normalized_row = replace(row, refcat_poligono=parent_refcat)
            normalized_rows[parent_refcat] = normalized_row
            if row.refcat_poligono != parent_refcat:
                normalized_count += 1
            continue

        for row in parent_rows:
            normalized_rows[row.refcat_poligono] = row

    return normalized_rows, normalized_count


def parent_refcat_from_poligono(refcat_poligono: str) -> str:
    cleaned = normalize_refcat(refcat_poligono)
    return cleaned[:14] if len(cleaned) >= 14 else cleaned


def allowed_sectors_for_schema(schema: str) -> set[int]:
    schema_l = schema.strip().lower()
    mapping = {
        "hidrasmart_is_b1": {1},
        "hidrasmart_is_b2": {2, 6},
        "hidrasmart_is_b3": {3},
        "hidrasmart_is_b4": {4},
        "hidrasmart_is_b5": {5},
    }
    if schema_l not in mapping:
        raise ValueError(
            f"No hay reglas de sector para {schema}. Soportadas: hidrasmart_is_b1..hidrasmart_is_b5."
        )
    return mapping[schema_l]


def sql_string(value: Any) -> str:
    txt = str(value or "").strip()
    if not txt:
        return "NULL"
    return "'" + txt.replace("'", "''") + "'"


def sql_number(value: Any) -> str:
    if value is None:
        return "NULL"
    try:
        num = float(value)
    except (TypeError, ValueError):
        return "NULL"
    if num.is_integer():
        return str(int(num))
    return str(num)


def sql_date(value: str | None) -> str:
    return "NULL" if not value else sql_string(value)


def sql_required_date(value: str | None) -> str:
    return "CURDATE()" if not value else sql_string(value)


def sql_geometry(value: str | None) -> str:
    if not value:
        return "NULL"
    return f"ST_GeomFromText({sql_string(value)}, 4326)"


def sql_parent_fecha_alta(schema: str, row: PoligonoCultivoSourceRow) -> str:
    return (
        f"(SELECT p.fechaAlta FROM {schema}.ge_parcelas p "
        f"WHERE p.refCat = {sql_string(row.parent_refcat)} LIMIT 1)"
    )


def build_values_insert_statement(
    table_name: str,
    columns: list[str],
    rows: list[list[str]],
    *,
    ignore: bool = False,
) -> str:
    if not rows:
        return ""
    insert_keyword = "INSERT IGNORE INTO" if ignore else "INSERT INTO"
    values_sql = ",\n".join(f"({', '.join(row)})" for row in rows)
    return (
        f"{insert_keyword} {table_name} ({', '.join(columns)})\n"
        f"VALUES\n"
        f"{values_sql};"
    )


def normalize_column_name(name: str) -> str:
    return name.strip().lower()


def normalize_table_columns(columns: Iterable[str]) -> set[str]:
    return {normalize_column_name(column) for column in columns}


def has_table_column(table_columns: set[str] | None, column_name: str) -> bool:
    if table_columns is None:
        return True
    return normalize_column_name(column_name) in table_columns


def sql_identifier(identifier: str) -> str:
    if not IDENT_RE.fullmatch(identifier):
        raise ValueError(f"Identificador SQL invalido: {identifier}")
    return identifier


def network_feature_sector(feature: NetworkFeature) -> int | None:
    return normalize_sector(feature.attrs.get("SECTOR"))


def filter_network_features_by_sectors(
    features: list[NetworkFeature],
    allowed_sectors: set[int],
) -> list[NetworkFeature]:
    return [feature for feature in features if network_feature_sector(feature) in allowed_sectors]


NETWORK_NODO_COLUMNS = [
    "idPunto",
    "sector",
    "subsector",
    "descripcion",
    "ventosa",
    "vReg",
    "vCorte",
    "nDemanda",
    "desague",
    "estado",
    "tipo",
    "z",
    "d",
    "icc",
    "iccja",
    "comentario",
    "serina",
    "ramal",
    "tramo",
    "maestro",
    "geometrygood",
]
NETWORK_CONDUCCION_COLUMNS = [
    "idConduccion",
    "ideRamal",
    "idPuntoIn",
    "idPuntoOut",
    "material",
    "diametro",
    "longitud",
    "presionN",
    "geometrygood",
]


def build_nodo_red_values(feature: NetworkFeature) -> list[str]:
    attrs = feature.attrs
    return [
        network_sql_literal(attrs.get("CODIGO")),
        network_sql_literal(attrs.get("SECTOR")),
        network_sql_literal(attrs.get("SUBSECTOR")),
        network_sql_literal(attrs.get("DESCRIPC")),
        network_sql_literal(attrs.get("VENTOSA")),
        network_sql_literal(attrs.get("V_REG")),
        network_sql_literal(attrs.get("V_CORTE")),
        network_sql_literal(attrs.get("N_DEMANDA")),
        network_sql_literal(attrs.get("DESAGUE")),
        network_sql_literal(attrs.get("ESTADO")),
        network_sql_literal(attrs.get("TIPO")),
        network_sql_literal(attrs.get("Z")),
        network_sql_literal(attrs.get("D")),
        network_sql_literal(attrs.get("ICC")),
        network_sql_literal(attrs.get("ICCJA")),
        network_sql_literal(attrs.get("Comentario")),
        network_sql_literal(attrs.get("SERINA")),
        network_sql_literal(attrs.get("Ramal")),
        network_sql_literal(attrs.get("Tramo")),
        network_sql_literal(attrs.get("Maestro")),
        network_geometry_sql(feature.wkt),
    ]


def build_conduccion_red_values(feature: NetworkFeature, fallback_id: int) -> list[str]:
    attrs = feature.attrs
    conduccion_id = clean_optional_value(attrs.get("Code")) or f"COND-{fallback_id:05d}"
    return [
        network_sql_literal(conduccion_id),
        network_sql_literal(attrs.get("Ramal")),
        network_sql_literal(attrs.get("NODO_INI")),
        network_sql_literal(attrs.get("NODO_FIN")),
        network_sql_literal(attrs.get("MATERIAL")),
        network_sql_literal(attrs.get("DIAMETRO")),
        network_sql_literal(attrs.get("Longitud")),
        network_sql_literal(attrs.get("P_N")),
        network_geometry_sql(feature.wkt),
    ]


def build_insert_nodos_red_sql(schema: str, features: list[NetworkFeature]) -> str:
    schema = validate_schema_name(schema)
    rows = [build_nodo_red_values(feature) for feature in features]
    return build_values_insert_statement(
        f"{schema}.ge_puntos_red",
        NETWORK_NODO_COLUMNS,
        rows,
        ignore=True,
    )


def build_insert_conducciones_red_sql(schema: str, features: list[NetworkFeature]) -> str:
    schema = validate_schema_name(schema)
    rows = [
        build_conduccion_red_values(feature, idx)
        for idx, feature in enumerate(features, start=1)
    ]
    return build_values_insert_statement(
        f"{schema}.ge_conducciones",
        NETWORK_CONDUCCION_COLUMNS,
        rows,
        ignore=True,
    )


def build_network_insert_sql_blocks(
    schema: str,
    nodos: list[NetworkFeature],
    conducciones: list[NetworkFeature],
) -> tuple[str, str, dict[str, int]]:
    schema = validate_schema_name(schema)
    allowed_sectors = allowed_sectors_for_schema(schema)
    filtered_nodos = filter_network_features_by_sectors(nodos, allowed_sectors)
    filtered_conducciones = filter_network_features_by_sectors(conducciones, allowed_sectors)
    sectors_text = ", ".join(str(sector) for sector in sorted(allowed_sectors))

    nodos_lines = [
        f"-- Base de datos: {schema}",
        f"-- Sectores incluidos: {sectors_text}",
        "-- INSERT para ge_puntos_red. La sentencia incluye base_de_datos.tabla.",
        f"-- Nodos: {len(filtered_nodos)}",
        "",
    ]
    nodos_insert_sql = build_insert_nodos_red_sql(schema, filtered_nodos)
    if nodos_insert_sql:
        nodos_lines.append(nodos_insert_sql)

    conducciones_lines = [
        f"-- Base de datos: {schema}",
        f"-- Sectores incluidos: {sectors_text}",
        "-- INSERT para ge_conducciones. La sentencia incluye base_de_datos.tabla.",
        "-- Relacion conduccion-nodo tomada de conduc_nodos: NODO_INI -> idPuntoIn, NODO_FIN -> idPuntoOut.",
        f"-- Conducciones: {len(filtered_conducciones)}",
        "",
    ]
    conducciones_insert_sql = build_insert_conducciones_red_sql(schema, filtered_conducciones)
    if conducciones_insert_sql:
        conducciones_lines.append(conducciones_insert_sql)

    stats = {
        "sectores": len(allowed_sectors),
        "nodos": len(filtered_nodos),
        "conducciones": len(filtered_conducciones),
    }
    return "\n".join(nodos_lines).rstrip(), "\n".join(conducciones_lines).rstrip(), stats

# #endregion

# #region Carga Excel | Backend | Lectura de ficheros Excel de clientes, parcelas y relaciones
def resolve_optional_excel_file(base_dir: Path) -> Path | None:
    candidates = [
        base_dir.parent / "ficheros" / "usuariosParcelasUsos.xlsx",
        base_dir / "ficheros" / "usuariosParcelasUsos.xlsx",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def resolve_optional_excel_clientes_file(base_dir: Path) -> Path | None:
    candidates = [
        base_dir.parent / "ficheros" / "Copia de usuarios (4).xlsx",
        base_dir / "ficheros" / "Copia de usuarios (4).xlsx",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def load_excel_clientes_rows(excel_path: Path | None) -> tuple[dict[int, AwClienteSyncRow], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/Copia de usuarios (4).xlsx. No se puede generar SQL de aw_clientes."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar SQL de aw_clientes."

    header_index: dict[str, int] = {}
    for i, cell in enumerate(header_row):
        normalized = normalize_excel_header(cell)
        if normalized and normalized not in header_index:
            header_index[normalized] = i

    def idx_for(field_name: str) -> int | None:
        aliases = AW_CLIENTES_EXCEL_HEADER_ALIASES[field_name]
        for alias in aliases:
            pos = header_index.get(alias)
            if pos is not None:
                return pos
        return None

    id_idx = idx_for("id_cliente")
    if id_idx is None:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columna de id cliente (ej: 'Número de usuario'). "
            "No se puede generar SQL de aw_clientes."
        )

    indexed_fields = {
        "nombre": idx_for("nombre"),
        "apellidos": idx_for("apellidos"),
        "direccion": idx_for("direccion"),
        "poblacion": idx_for("poblacion"),
        "cp": idx_for("cp"),
        "telefono": idx_for("telefono"),
        "segundo_telefono": idx_for("segundo_telefono"),
        "movil": idx_for("movil"),
        "email": idx_for("email"),
        "nif": idx_for("nif"),
        "votos": idx_for("votos"),
        "comentarios": idx_for("comentarios"),
        "sat": idx_for("sat"),
        "id_contable": idx_for("id_contable"),
        "forma_pago": idx_for("forma_pago"),
        "cuenta_corriente": idx_for("cuenta_corriente"),
        "grupos_gestion": idx_for("grupos_gestion"),
    }

    rows_map: dict[int, AwClienteSyncRow] = {}
    skipped_rows = 0
    duplicated_ids = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_client_id = row[id_idx] if id_idx is not None and id_idx < len(row) else None
        if normalize_int(raw_client_id) is None:
            skipped_rows += 1
            continue

        def val(field: str) -> Any:
            index = indexed_fields[field]
            if index is None or index >= len(row):
                return None
            return row[index]

        address_data = split_aw_client_address(val("direccion"))
        normalized = build_aw_cliente_sync_row(
            id_cliente=raw_client_id,
            nombre=val("nombre"),
            apellidos=val("apellidos"),
            dni=val("nif"),
            telefono=val("telefono"),
            segundo_telefono=val("segundo_telefono"),
            movil=val("movil"),
            email=val("email"),
            dir_codigo_postal=val("cp"),
            dir_localidad=val("poblacion"),
            dir_numero=address_data.get("dirNumero"),
            dir_tipo=address_data.get("dirTipo"),
            dir_nombre=address_data.get("dirNombre"),
            dir_bloque=address_data.get("dirBloque"),
            dir_escalera=address_data.get("dirEscalera"),
            dir_piso=address_data.get("dirPiso"),
            sat=val("sat"),
            id_contable=val("id_contable"),
            forma_pago=val("forma_pago"),
            cuenta_corriente=val("cuenta_corriente"),
            grupos_gestion=val("grupos_gestion"),
            comentarios=val("comentarios"),
            votos=val("votos"),
        )
        if normalized is None:
            skipped_rows += 1
            continue

        if normalized.id_cliente in rows_map and rows_map[normalized.id_cliente] != normalized:
            duplicated_ids += 1
        rows_map[normalized.id_cliente] = normalized

    return (
        rows_map,
        (
            f"Excel clientes aw_clientes: {excel_path.name}. Clientes utilizables: {len(rows_map)} "
            f"(filas ignoradas: {skipped_rows}, ids repetidos sobrescritos: {duplicated_ids})."
        ),
    )


def parse_excel_sector(value: Any) -> tuple[int | None, str | None]:
    txt = str(value or "").strip().upper()
    if not txt:
        return None, None
    digits = "".join(ch for ch in txt if ch.isdigit())
    if not digits:
        return None, None
    sector_num = int(digits)
    return sector_num, f"SECTOR {sector_num}"


def load_excel_cliente_parcela_relations(
    excel_path: Path | None,
) -> tuple[dict[tuple[int, int], set[int]], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx. No se puede generar parcela_cliente."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar parcela_cliente."

    headers = [normalize_excel_header(cell) for cell in header_row]
    idx = {h: i for i, h in enumerate(headers)}

    user_header = None
    for candidate in ("nº usuario", "n° usuario", "numero de usuario", "número de usuario", "n usuario", "idcliente", "id cliente"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            user_header = normalized_candidate
            break

    subparcela_header = None
    for candidate in ("subparcela", "sub parcela", "letra", "subparce"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            subparcela_header = normalized_candidate
            break

    refcat_header = None
    for candidate in ("refcat", "refcat parcela", "refcatparcela", "refcatpoligono", "refcat poligono"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            refcat_header = normalized_candidate
            break

    if user_header is None or "poligono" not in idx or "parcela" not in idx:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columnas minimas (nº usuario, poligono, parcela). "
            "No se puede generar parcela_cliente."
        )

    relations: dict[tuple[int, int], set[int]] = defaultdict(set)
    skipped_rows = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if refcat_header is not None:
            refcat = normalize_refcat(row[idx[refcat_header]] if idx[refcat_header] < len(row) else None)
            if len(refcat) > 14:
                skipped_rows += 1
                continue
        if subparcela_header is not None:
            subparcela = normalize_subparcela(
                row[idx[subparcela_header]] if idx[subparcela_header] < len(row) else None
            )
            if subparcela:
                skipped_rows += 1
                continue

        poligono = normalize_int(row[idx["poligono"]])
        parcela = normalize_int(row[idx["parcela"]])
        id_cliente = normalize_int(row[idx[user_header]])
        if poligono is None or parcela is None or id_cliente is None:
            skipped_rows += 1
            continue
        relations[(poligono, parcela)].add(id_cliente)

    total_pairs = sum(len(clientes) for clientes in relations.values())
    return (
        dict(relations),
        (
            f"Excel clientes: {excel_path.name}. Relaciones parcela-cliente: {total_pairs} "
            f"(parcelas: {len(relations)}, filas ignoradas: {skipped_rows})."
        ),
    )


def load_excel_poligono_cliente_relations(
    excel_path: Path | None,
) -> tuple[dict[tuple[int, int, str], set[int]], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx. No se puede generar poligono_cliente."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar poligono_cliente."

    headers = [normalize_excel_header(cell) for cell in header_row]
    idx = {h: i for i, h in enumerate(headers)}

    user_header = None
    for candidate in ("nº usuario", "n° usuario", "numero de usuario", "número de usuario", "n usuario", "idcliente", "id cliente"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            user_header = normalized_candidate
            break

    subparcela_header = None
    for candidate in ("subparcela", "sub parcela", "letra", "subparce"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            subparcela_header = normalized_candidate
            break

    refcat_header = None
    for candidate in ("refcatpoligono", "refcat poligono", "refcat"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            refcat_header = normalized_candidate
            break

    has_poligono_parcela = "poligono" in idx and "parcela" in idx
    if user_header is None or (
        refcat_header is None and (not has_poligono_parcela or subparcela_header is None)
    ):
        return {}, (
            f"Aviso: {excel_path.name} no contiene columnas minimas "
            "(nº usuario y refcat, o nº usuario, poligono, parcela, subparcela). "
            "No se puede generar poligono_cliente."
        )

    relations: dict[tuple[int, int, str], set[int]] = defaultdict(set)
    skipped_rows = 0
    last_subparcela_by_parcela: dict[tuple[int, int], str] = {}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        poligono = None
        parcela = None
        subparcela = ""

        if refcat_header is not None:
            raw_refcat = normalize_refcat(row[idx[refcat_header]])
            key = build_poligono_key(raw_refcat)
            if key is not None:
                poligono, parcela, subparcela = key
                if len(raw_refcat) <= 14:
                    subparcela = ""

        if poligono is None and "poligono" in idx:
            poligono = normalize_int(row[idx["poligono"]])
        if parcela is None and "parcela" in idx:
            parcela = normalize_int(row[idx["parcela"]])
        if not subparcela and subparcela_header is not None:
            subparcela = normalize_subparcela(row[idx[subparcela_header]])
        if not subparcela and poligono is not None and parcela is not None:
            subparcela = last_subparcela_by_parcela.get((poligono, parcela), "")
        if not subparcela and poligono is not None and parcela is not None:
            subparcela = "A"

        id_cliente = normalize_int(row[idx[user_header]])
        if poligono is None or parcela is None or not subparcela or id_cliente is None:
            skipped_rows += 1
            continue
        last_subparcela_by_parcela[(poligono, parcela)] = subparcela
        relations[(poligono, parcela, subparcela)].add(id_cliente)

    total_pairs = sum(len(clientes) for clientes in relations.values())
    return (
        dict(relations),
        (
            f"Excel clientes: {excel_path.name}. Relaciones subparcela-cliente: {total_pairs} "
            f"(subparcelas: {len(relations)}, filas ignoradas: {skipped_rows})."
        ),
    )


def load_excel_refcat_cliente_relations(
    excel_path: Path | None,
) -> tuple[dict[str, set[int]], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera."

    headers = [normalize_excel_header(cell) for cell in header_row]
    idx = {h: i for i, h in enumerate(headers)}

    user_header = None
    for candidate in ("nº usuario", "n° usuario", "numero de usuario", "número de usuario", "n usuario", "idcliente", "id cliente"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            user_header = normalized_candidate
            break

    refcat_header = None
    for candidate in ("refcat", "refcatpoligono", "refcat poligono"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            refcat_header = normalized_candidate
            break

    if user_header is None or refcat_header is None:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columnas minimas (nº usuario, refcat)."
        )

    relations: dict[str, set[int]] = defaultdict(set)
    skipped_rows = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_refcat = row[idx[refcat_header]] if idx[refcat_header] < len(row) else None
        refcat = normalize_refcat(raw_refcat)
        id_cliente = normalize_int(row[idx[user_header]])
        if not refcat or id_cliente is None:
            skipped_rows += 1
            continue
        relations[refcat].add(id_cliente)

    total_pairs = sum(len(clientes) for clientes in relations.values())
    return (
        dict(relations),
        (
            f"Excel clientes por refcat: {excel_path.name}. Relaciones refcat-cliente: {total_pairs} "
            f"(refcats: {len(relations)}, filas ignoradas: {skipped_rows})."
        ),
    )


def load_excel_poligono_areas(
    excel_path: Path | None,
) -> tuple[dict[str, float], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera."

    headers = [normalize_excel_header(cell) for cell in header_row]
    idx = {h: i for i, h in enumerate(headers)}

    refcat_header = None
    for candidate in ("refcat", "refcatpoligono", "refcat poligono"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            refcat_header = normalized_candidate
            break

    dimension_header = None
    for candidate in (
        "superficie(ha)",
        "superficie ha",
        "superficie uso(ha)",
        "superficie uso ha",
        "sup riego(ha)",
        "sup riego ha",
        "superficie catastral (ha)",
        "superficie catastral ha",
    ):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            dimension_header = normalized_candidate
            break

    if refcat_header is None or dimension_header is None:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columnas minimas (refcat, superficie)."
        )

    areas: dict[str, float] = {}
    skipped_rows = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_refcat = row[idx[refcat_header]] if idx[refcat_header] < len(row) else None
        refcat = normalize_refcat(raw_refcat)
        if not refcat:
            skipped_rows += 1
            continue
        dimension_value = row[idx[dimension_header]] if idx[dimension_header] < len(row) else None
        area_ha = normalize_float(dimension_value)
        if area_ha is None:
            skipped_rows += 1
            continue
        areas[refcat] = area_ha

    return (
        areas,
        (
            f"Excel areas poligonos: {excel_path.name}. Areas cargadas: {len(areas)} "
            f"(filas ignoradas: {skipped_rows})."
        ),
    )


def load_excel_poligono_cliente_details(
    excel_path: Path | None,
) -> tuple[dict[str, list[tuple[str, int, float | None]]], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera."

    headers = [normalize_excel_header(cell) for cell in header_row]
    idx = {h: i for i, h in enumerate(headers)}

    user_header = None
    for candidate in ("nº usuario", "n° usuario", "numero de usuario", "número de usuario", "n usuario", "idcliente", "id cliente"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            user_header = normalized_candidate
            break

    refcat_header = None
    for candidate in ("refcat", "refcatpoligono", "refcat poligono"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            refcat_header = normalized_candidate
            break

    dimension_header = None
    for candidate in (
        "superficie(ha)",
        "superficie ha",
        "superficie uso(ha)",
        "superficie uso ha",
        "sup riego(ha)",
        "sup riego ha",
        "superficie catastral (ha)",
        "superficie catastral ha",
    ):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            dimension_header = normalized_candidate
            break

    subparcela_header = None
    for candidate in ("subparcela", "sub parcela", "letra", "subparce"):
        normalized_candidate = normalize_excel_header(candidate)
        if normalized_candidate in idx:
            subparcela_header = normalized_candidate
            break

    if user_header is None or refcat_header is None:
        return {}, f"Aviso: {excel_path.name} no contiene columnas minimas (nº usuario, refcat)."

    details: dict[str, list[tuple[str, int, float | None]]] = defaultdict(list)
    skipped_rows = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_refcat = row[idx[refcat_header]] if idx[refcat_header] < len(row) else None
        refcat = normalize_refcat(raw_refcat)
        if not refcat:
            skipped_rows += 1
            continue

        id_cliente = normalize_int(row[idx[user_header]])
        if id_cliente is None:
            skipped_rows += 1
            continue

        area_ha = None
        if dimension_header is not None and idx[dimension_header] < len(row):
            area_ha = normalize_float(row[idx[dimension_header]])

        parent_refcat = parent_refcat_from_poligono(refcat)

        letter = ""
        if len(refcat) > 14:
            letter = normalize_subparcela(refcat[14:])
        elif subparcela_header is not None and idx[subparcela_header] < len(row):
            letter = normalize_subparcela(row[idx[subparcela_header]])
        if not letter:
            letter = "A"

        details[parent_refcat].append((letter, id_cliente, area_ha))

    return (
        dict(details),
        (
            f"Excel detalles polígono-cliente: {excel_path.name}. Padres: {len(details)} "
            f"(filas ignoradas: {skipped_rows})."
        ),
    )


def first_header_index(headers: dict[str, int], candidates: tuple[str, ...]) -> int | None:
    for candidate in candidates:
        normalized = normalize_excel_header(candidate)
        pos = headers.get(normalized)
        if pos is not None:
            return pos
    return None


def load_excel_parcelas_rows(
    excel_path: Path | None,
) -> tuple[dict[str, ParcelaRow], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx. No se puede generar ge_parcelas desde Excel."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar ge_parcelas."

    headers: dict[str, int] = {}
    for i, cell in enumerate(header_row):
        normalized = normalize_excel_header(cell)
        if normalized and normalized not in headers:
            headers[normalized] = i

    refcat_idx = first_header_index(headers, ("refcat", "refcat parcela", "refcatparcela"))
    if refcat_idx is None:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columna refcat. "
            "No se puede generar ge_parcelas desde Excel."
        )

    sector_idx = first_header_index(headers, ("sector",))
    paraje_idx = first_header_index(headers, ("paraje",))
    termino_idx = first_header_index(headers, ("termino municipal", "terminomunicipal", "municipio"))
    poligono_idx = first_header_index(headers, ("poligono",))
    parcela_idx = first_header_index(headers, ("parcela",))
    dimension_idx = first_header_index(
        headers,
        (
            "superficie(ha)",
            "superficie ha",
            "superficie uso(ha)",
            "superficie uso ha",
            "sup riego(ha)",
            "sup riego ha",
            "superficie catastral (ha)",
            "superficie catastral ha",
        ),
    )

    parcel_data: dict[str, dict[str, Any]] = {}
    skipped_rows = 0
    duplicated_child_refcats = 0
    conflicting_duplicates = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_refcat = row[refcat_idx] if refcat_idx < len(row) else None
        refcat_poligono = normalize_refcat(raw_refcat)
        parent_refcat = parent_refcat_from_poligono(refcat_poligono)
        if not parent_refcat:
            skipped_rows += 1
            continue

        poligono, parcela = parse_poligono_parcela(parent_refcat)
        if poligono is None and poligono_idx is not None and poligono_idx < len(row):
            poligono = normalize_int(row[poligono_idx])
        if parcela is None and parcela_idx is not None and parcela_idx < len(row):
            parcela = normalize_int(row[parcela_idx])

        sector_num = None
        sector_txt = None
        if sector_idx is not None and sector_idx < len(row):
            sector_num, sector_txt = parse_excel_sector(row[sector_idx])

        paraje = None
        if paraje_idx is not None and paraje_idx < len(row):
            paraje = clean_client_text(row[paraje_idx])

        termino_municipal = None
        if termino_idx is not None and termino_idx < len(row):
            termino_municipal = clean_client_text(row[termino_idx])

        dimension_ha = None
        if dimension_idx is not None and dimension_idx < len(row):
            dimension_ha = normalize_float(row[dimension_idx])

        data = parcel_data.setdefault(
            parent_refcat,
            {
                "sector_num": sector_num,
                "sector": sector_txt,
                "paraje": paraje,
                "termino_municipal": termino_municipal,
                "poligono": poligono,
                "parcela": parcela,
                "child_dimensions": {},
            },
        )

        for field, value in (
            ("sector_num", sector_num),
            ("sector", sector_txt),
            ("paraje", paraje),
            ("termino_municipal", termino_municipal),
            ("poligono", poligono),
            ("parcela", parcela),
        ):
            if data.get(field) is None and value is not None:
                data[field] = value
            elif value is not None and data.get(field) not in (None, value):
                conflicting_duplicates += 1

        child_refcat = refcat_poligono or parent_refcat
        child_dimensions: dict[str, float | None] = data["child_dimensions"]
        if child_refcat in child_dimensions:
            duplicated_child_refcats += 1
            if dimension_ha is not None and child_dimensions[child_refcat] not in (None, dimension_ha):
                conflicting_duplicates += 1
            continue
        child_dimensions[child_refcat] = dimension_ha

    rows: dict[str, ParcelaRow] = {}
    for refcat, data in parcel_data.items():
        dimensions = [
            value for value in data["child_dimensions"].values() if value is not None
        ]
        dimension_ha = sum(dimensions) if dimensions else None
        rows[refcat] = ParcelaRow(
            refcat=refcat,
            area=(dimension_ha * 10000.0) if dimension_ha is not None else None,
            fecha_alta=None,
            fecha_baja=None,
            sector_num=data.get("sector_num"),
            sector=data.get("sector"),
            paraje=data.get("paraje"),
            termino_municipal=data.get("termino_municipal"),
            poligono=data.get("poligono"),
            parcela=data.get("parcela"),
            geometry_wkt=None,
        )

    return (
        rows,
        (
            f"Excel parcelas ge_parcelas: {excel_path.name}. refcat padre utilizables: {len(rows)} "
            f"(filas ignoradas: {skipped_rows}, refcat hijos duplicados: {duplicated_child_refcats}, "
            f"duplicadas conflictivas: {conflicting_duplicates})."
        ),
    )


def load_excel_poligonos_cultivo_rows(
    excel_path: Path | None,
) -> tuple[dict[str, PoligonoCultivoSourceRow], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx. No se puede generar ge_poligonoscultivo desde Excel."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar ge_poligonoscultivo."

    headers: dict[str, int] = {}
    for i, cell in enumerate(header_row):
        normalized = normalize_excel_header(cell)
        if normalized and normalized not in headers:
            headers[normalized] = i

    refcat_idx = first_header_index(headers, ("refcat", "refcat poligono", "refcatpoligono"))
    if refcat_idx is None:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columna refcat. "
            "No se puede generar ge_poligonoscultivo desde Excel."
        )

    subparcela_idx = first_header_index(headers, ("subparcela", "sub parcela", "subparce", "letra"))
    sector_idx = first_header_index(headers, ("sector",))
    dimension_idx = first_header_index(
        headers,
        (
            "superficie(ha)",
            "superficie ha",
            "superficie uso(ha)",
            "superficie uso ha",
            "sup riego(ha)",
            "sup riego ha",
            "superficie catastral (ha)",
            "superficie catastral ha",
        ),
    )
    cultivo_idx = first_header_index(headers, ("cultivo", "cultivo aprovechamiento", "cultivoAprovechamiento"))

    source_rows: dict[str, PoligonoCultivoSourceRow] = {}
    skipped_rows = 0
    duplicate_rows = 0
    conflicting_duplicates = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_refcat = row[refcat_idx] if refcat_idx < len(row) else None
        refcat_poligono = normalize_refcat(raw_refcat)
        if not refcat_poligono:
            skipped_rows += 1
            continue

        raw_subparcela = row[subparcela_idx] if subparcela_idx is not None and subparcela_idx < len(row) else None
        subparcela = normalize_subparcela(raw_subparcela) if raw_subparcela is not None else None
        if len(refcat_poligono) == 14:
            subparcela = normalize_subparcela_with_base_a(raw_subparcela)
            refcat_poligono = build_refcat_poligono(refcat_poligono, subparcela)

        parent_refcat = parent_refcat_from_poligono(refcat_poligono)
        if not parent_refcat:
            skipped_rows += 1
            continue

        dimension_ha = None
        if dimension_idx is not None and dimension_idx < len(row):
            dimension_ha = normalize_float(row[dimension_idx])

        cultivo_aprovechamiento = None
        if cultivo_idx is not None and cultivo_idx < len(row):
            cultivo_aprovechamiento = clean_client_text(row[cultivo_idx])

        if not subparcela:
            subparcela = (
                normalize_subparcela_with_base_a(refcat_poligono[14:])
                if len(refcat_poligono) > 14
                else "A"
            )

        sector_num = None
        if sector_idx is not None and sector_idx < len(row):
            sector_num, _sector_txt = parse_excel_sector(row[sector_idx])

        incoming = PoligonoCultivoSourceRow(
            refcat_poligono=refcat_poligono,
            parent_refcat=parent_refcat,
            sector_num=sector_num,
            fecha_alta=None,
            fecha_baja=None,
            dimension_ha=dimension_ha,
            poligono_cat=subparcela,
            cultivo_aprovechamiento=cultivo_aprovechamiento,
            geometry_wkt=None,
        )

        existing = source_rows.get(refcat_poligono)
        if existing is not None:
            duplicate_rows += 1
            if (
                existing.dimension_ha != incoming.dimension_ha
                or existing.poligono_cat != incoming.poligono_cat
                or existing.cultivo_aprovechamiento != incoming.cultivo_aprovechamiento
                or existing.sector_num != incoming.sector_num
            ):
                conflicting_duplicates += 1
            continue

        source_rows[refcat_poligono] = incoming

    source_rows, singleton_without_letter = normalize_singleton_poligonos_cultivo_refcats(source_rows)

    return (
        source_rows,
        (
            f"Excel poligonos cultivo: {excel_path.name}. refcat utilizables: {len(source_rows)} "
            f"(filas ignoradas: {skipped_rows}, duplicadas: {duplicate_rows}, "
            f"duplicadas conflictivas: {conflicting_duplicates}, unicos sin letra: {singleton_without_letter})."
        ),
    )
# #endregion


# #region Conexion y consultas BBDD | Backend | Conexion MySQL y consultas de esquemas y refcats
def resolve_env_file(base_dir: Path) -> Path:
    candidates = [
        base_dir / ".env",
        base_dir.parent / ".env",
        Path.cwd() / ".env",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError("No se encontro .env ni junto al sincronizador ni en la raiz del repositorio.")


def load_env(base_dir: Path) -> tuple[dict[str, Any], Path]:
    env_file = resolve_env_file(base_dir)
    env = dotenv_values(env_file)

    host = env.get("AZURE_MYSQL_HOST")
    user = env.get("AZURE_MYSQL_USER") or env.get("USUARIO")
    password = env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE")
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST y AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD."
        )

    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env, env_file


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_flag = str(env.get("AZURE_MYSQL_SSL", "")).strip().lower() in {"1", "true", "yes", "on"}
    if not ssl_flag:
        return None, None

    pem_value = str(env.get("PEM_CERTIFICATE_DDBB", "") or "").strip()
    if not pem_value:
        return {}, None

    if "BEGIN CERTIFICATE" in pem_value or "\\n" in pem_value:
        pem_text = pem_value.replace("\\n", "\n")
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        os.close(fd)
        Path(temp_path).write_text(pem_text, encoding="utf-8")
        return {"ca": temp_path}, temp_path

    return {"ca": pem_value}, None


def connect_mysql(env: dict[str, Any], database: str | None = None) -> tuple[pymysql.connections.Connection, str | None]:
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

    connection = pymysql.connect(**kwargs)
    return connection, temp_pem


def filter_parcela_rows_by_sectors(rows: dict[str, ParcelaRow], allowed_sectors: set[int]) -> dict[str, ParcelaRow]:
    return {
        refcat: row
        for refcat, row in rows.items()
        if row.sector_num is not None and row.sector_num in allowed_sectors
    }


def filter_poligonos_cultivo_by_sectors(
    rows: dict[str, PoligonoCultivoSourceRow], allowed_sectors: set[int]
) -> dict[str, PoligonoCultivoSourceRow]:
    return {
        refcat_poligono: row
        for refcat_poligono, row in rows.items()
        if row.sector_num is not None and row.sector_num in allowed_sectors
    }


def validate_schema_name(schema: str) -> str:
    if not IDENT_RE.fullmatch(schema):
        raise ValueError(f"Nombre de esquema invalido: {schema}")
    return schema


def fetch_available_hidrasmart_databases(env: dict[str, Any]) -> list[str]:
    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            cursor.execute("SHOW DATABASES LIKE 'hidrasmart_is_b%'")
            rows = cursor.fetchall()
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    values: list[str] = []
    for row in rows:
        db_name = next(iter(row.values()))
        if isinstance(db_name, str) and DB_NAME_PATTERN.fullmatch(db_name):
            values.append(db_name)
    return sorted(values)


def fetch_schema_table_columns(
    env: dict[str, Any],
    schema: str,
    table_names: Iterable[str],
) -> dict[str, set[str]]:
    schema = validate_schema_name(schema)
    tables = sorted({validate_schema_name(table_name) for table_name in table_names})
    if not tables:
        return {}

    conn = None
    temp_pem = None
    columns_map: dict[str, set[str]] = {table_name: set() for table_name in tables}
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            placeholders = ", ".join(["%s"] * len(tables))
            cursor.execute(
                f"""
                SELECT TABLE_NAME, COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME IN ({placeholders})
                """,
                [schema, *tables],
            )
            for row in cursor.fetchall():
                table_name = str(row.get("TABLE_NAME") or "").strip()
                column_name = str(row.get("COLUMN_NAME") or "").strip()
                if table_name and column_name:
                    columns_map.setdefault(table_name, set()).add(normalize_column_name(column_name))
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return columns_map


def fetch_schema_table_column_names(
    env: dict[str, Any],
    schema: str,
    table_names: Iterable[str],
) -> dict[str, list[str]]:
    schema = validate_schema_name(schema)
    tables = sorted({validate_schema_name(table_name) for table_name in table_names})
    if not tables:
        return {}

    conn = None
    temp_pem = None
    columns_map: dict[str, list[str]] = {table_name: [] for table_name in tables}
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            placeholders = ", ".join(["%s"] * len(tables))
            cursor.execute(
                f"""
                SELECT TABLE_NAME, COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME IN ({placeholders})
                ORDER BY TABLE_NAME, ORDINAL_POSITION
                """,
                [schema, *tables],
            )
            for row in cursor.fetchall():
                table_name = str(row.get("TABLE_NAME") or "").strip()
                column_name = str(row.get("COLUMN_NAME") or "").strip()
                if table_name and column_name:
                    columns_map.setdefault(table_name, []).append(column_name)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return columns_map


def find_column_name(columns: Iterable[str], candidates: Iterable[str]) -> str | None:
    by_normalized = {normalize_column_name(column): column for column in columns}
    for candidate in candidates:
        found = by_normalized.get(normalize_column_name(candidate))
        if found:
            return found
    return None


def fetch_primary_key_columns(env: dict[str, Any], schema: str, table_name: str) -> list[str]:
    schema = validate_schema_name(schema)
    table_name = validate_schema_name(table_name)
    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.KEY_COLUMN_USAGE
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME = %s
                  AND CONSTRAINT_NAME = 'PRIMARY'
                ORDER BY ORDINAL_POSITION
                """,
                [schema, table_name],
            )
            return [
                str(row.get("COLUMN_NAME") or "").strip()
                for row in cursor.fetchall()
                if str(row.get("COLUMN_NAME") or "").strip()
            ]
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()


def build_nodos_parcela_update_sql(env: dict[str, Any], schema: str) -> tuple[str, str, dict[str, int | str]]:
    schema = validate_schema_name(schema)
    columns_by_table = fetch_schema_table_column_names(env, schema, ["ge_nodos", "ge_parcelas"])
    nodos_columns = columns_by_table.get("ge_nodos", [])
    parcelas_columns = columns_by_table.get("ge_parcelas", [])
    if not nodos_columns:
        raise ValueError(f"No existe la tabla {schema}.ge_nodos o no tiene columnas visibles.")
    if not parcelas_columns:
        raise ValueError(f"No existe la tabla {schema}.ge_parcelas o no tiene columnas visibles.")

    nodo_refcat_col = find_column_name(nodos_columns, ["refcatParcela"])
    nodo_id_parcela_col = find_column_name(nodos_columns, ["idParcela"])
    parcela_refcat_col = find_column_name(parcelas_columns, ["refCat", "refcat"])
    parcela_id_parcela_col = find_column_name(parcelas_columns, ["idParcela"])
    missing_columns: list[str] = []
    if nodo_refcat_col is None:
        missing_columns.append("ge_nodos.refcatParcela")
    if nodo_id_parcela_col is None:
        missing_columns.append("ge_nodos.idParcela")
    if parcela_refcat_col is None:
        missing_columns.append("ge_parcelas.refCat")
    if parcela_id_parcela_col is None:
        missing_columns.append("ge_parcelas.idParcela")
    if missing_columns:
        raise ValueError("Faltan columnas requeridas: " + ", ".join(missing_columns))

    primary_key_columns = fetch_primary_key_columns(env, schema, "ge_nodos")
    single_primary_key = primary_key_columns[0] if len(primary_key_columns) == 1 else None
    if single_primary_key and normalize_column_name(single_primary_key) == normalize_column_name(nodo_id_parcela_col):
        single_primary_key = None
    nodo_key_col = single_primary_key or find_column_name(
        nodos_columns,
        ["idNodo", "idnodo", "idPunto", "idPuntoRed", "id"],
    )

    schema_sql = sql_identifier(schema)
    n_refcat = sql_identifier(nodo_refcat_col)
    n_id_parcela = sql_identifier(nodo_id_parcela_col)
    p_refcat = sql_identifier(parcela_refcat_col)
    p_id_parcela = sql_identifier(parcela_id_parcela_col)
    n_key = sql_identifier(nodo_key_col) if nodo_key_col else None

    join_condition = f"UPPER(TRIM(n.{n_refcat})) = UPPER(TRIM(p.{p_refcat}))"
    refcat_filter = f"n.{n_refcat} IS NOT NULL AND TRIM(n.{n_refcat}) <> ''"
    different_filter = (
        f"(n.{n_id_parcela} IS NULL "
        f"OR TRIM(CAST(n.{n_id_parcela} AS CHAR)) = '' "
        f"OR n.{n_id_parcela} <> p.{p_id_parcela})"
    )
    order_sql = f"n.{n_key}" if n_key else f"n.{n_refcat}"

    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(f"SELECT COUNT(*) AS total FROM ge_nodos")
            total_nodos = int(cursor.fetchone().get("total") or 0)
            cursor.execute(f"SELECT COUNT(*) AS total FROM ge_nodos n WHERE {refcat_filter}")
            nodos_con_refcat = int(cursor.fetchone().get("total") or 0)
            cursor.execute(
                f"""
                SELECT COUNT(*) AS total
                FROM ge_nodos n
                JOIN ge_parcelas p ON {join_condition}
                WHERE {refcat_filter}
                """
            )
            nodos_con_match = int(cursor.fetchone().get("total") or 0)

            key_select = f"n.{n_key} AS nodo_key," if n_key else "NULL AS nodo_key,"
            cursor.execute(
                f"""
                SELECT
                    {key_select}
                    n.{n_refcat} AS nodo_refcat,
                    n.{n_id_parcela} AS nodo_idParcela_actual,
                    p.{p_refcat} AS parcela_refcat,
                    p.{p_id_parcela} AS parcela_idParcela
                FROM ge_nodos n
                JOIN ge_parcelas p ON {join_condition}
                WHERE {refcat_filter}
                  AND {different_filter}
                ORDER BY {order_sql}
                """
            )
            rows = cursor.fetchall()

            cursor.execute(
                f"""
                SELECT DISTINCT TRIM(n.{n_refcat}) AS refcat_faltante
                FROM ge_nodos n
                LEFT JOIN ge_parcelas p ON {join_condition}
                WHERE {refcat_filter}
                  AND p.{p_id_parcela} IS NULL
                ORDER BY refcat_faltante
                """
            )
            missing_refcats = [
                clean_text(row.get("refcat_faltante"))
                for row in cursor.fetchall()
                if clean_text(row.get("refcat_faltante"))
            ]
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    statements: list[str] = []
    for row in rows:
        nodo_refcat = clean_text(row.get("nodo_refcat"))
        parcela_refcat = clean_text(row.get("parcela_refcat"))
        parcela_id = clean_text(row.get("parcela_idParcela"))
        current_id = clean_text(row.get("nodo_idParcela_actual"))
        if not nodo_refcat or not parcela_id:
            continue

        if n_key:
            where_sql = f"{n_key} = {sql_string(row.get('nodo_key'))}"
        else:
            where_sql = f"{n_refcat} = {sql_string(nodo_refcat)}"

        statements.append(
            "\n".join(
                [
                    f"-- ge_nodos.{n_refcat}={nodo_refcat} -> ge_parcelas.{p_refcat}={parcela_refcat}"
                    + (f" | idParcela actual={current_id}" if current_id else ""),
                    f"UPDATE {schema_sql}.ge_nodos",
                    f"SET {n_id_parcela} = {sql_string(parcela_id)}",
                    f"WHERE {where_sql};",
                ]
            )
        )

    stats: dict[str, int | str] = {
        "total_nodos": total_nodos,
        "nodos_con_refcat_parcela": nodos_con_refcat,
        "nodos_con_match": nodos_con_match,
        "updates": len(statements),
        "nodos_sin_match": max(nodos_con_refcat - nodos_con_match, 0),
        "refcats_faltantes": len(missing_refcats),
        "key_column": n_key or n_refcat,
    }
    missing_refcats_text = "\n".join(missing_refcats)
    if not missing_refcats_text:
        missing_refcats_text = "-- No hay refcatParcela de ge_nodos pendientes de crear en ge_parcelas."
    if not statements:
        return (
            "-- No hay nodos pendientes de actualizar con idParcela desde ge_parcelas.refCat.",
            missing_refcats_text,
            stats,
        )
    return "\n\n".join(statements), missing_refcats_text, stats


def build_nodos_parcela_spatial_update_sql(env: dict[str, Any], schema: str) -> tuple[str, str, dict[str, int | str]]:
    schema = validate_schema_name(schema)
    columns_by_table = fetch_schema_table_column_names(env, schema, ["ge_nodos", "ge_parcelas"])
    nodos_columns = columns_by_table.get("ge_nodos", [])
    parcelas_columns = columns_by_table.get("ge_parcelas", [])
    if not nodos_columns:
        raise ValueError(f"No existe la tabla {schema}.ge_nodos o no tiene columnas visibles.")
    if not parcelas_columns:
        raise ValueError(f"No existe la tabla {schema}.ge_parcelas o no tiene columnas visibles.")

    nodo_refcat_col = find_column_name(nodos_columns, ["refcatParcela"])
    nodo_id_parcela_col = find_column_name(nodos_columns, ["idParcela"])
    nodo_geometry_col = find_column_name(nodos_columns, ["geometrygood"])
    parcela_refcat_col = find_column_name(parcelas_columns, ["refCat", "refcat"])
    parcela_id_parcela_col = find_column_name(parcelas_columns, ["idParcela"])
    parcela_geometry_col = find_column_name(parcelas_columns, ["geometrygood"])

    missing_columns: list[str] = []
    if nodo_refcat_col is None:
        missing_columns.append("ge_nodos.refcatParcela")
    if nodo_id_parcela_col is None:
        missing_columns.append("ge_nodos.idParcela")
    if nodo_geometry_col is None:
        missing_columns.append("ge_nodos.geometrygood")
    if parcela_refcat_col is None:
        missing_columns.append("ge_parcelas.refCat")
    if parcela_id_parcela_col is None:
        missing_columns.append("ge_parcelas.idParcela")
    if parcela_geometry_col is None:
        missing_columns.append("ge_parcelas.geometrygood")
    if missing_columns:
        raise ValueError("Faltan columnas requeridas: " + ", ".join(missing_columns))

    primary_key_columns = fetch_primary_key_columns(env, schema, "ge_nodos")
    single_primary_key = primary_key_columns[0] if len(primary_key_columns) == 1 else None
    if single_primary_key and normalize_column_name(single_primary_key) == normalize_column_name(nodo_id_parcela_col):
        single_primary_key = None
    nodo_key_col = single_primary_key or find_column_name(
        nodos_columns,
        ["idNodo", "idnodo", "idPunto", "idPuntoRed", "id"],
    )
    if nodo_key_col is None:
        raise ValueError(
            "No se encontró una clave única para ge_nodos. Hace falta PRIMARY KEY o una columna tipo idNodo/idPunto/id."
        )

    schema_sql = sql_identifier(schema)
    n_refcat = sql_identifier(nodo_refcat_col)
    n_id_parcela = sql_identifier(nodo_id_parcela_col)
    n_geometry = sql_identifier(nodo_geometry_col)
    p_refcat = sql_identifier(parcela_refcat_col)
    p_id_parcela = sql_identifier(parcela_id_parcela_col)
    p_geometry = sql_identifier(parcela_geometry_col)
    n_key = sql_identifier(nodo_key_col)

    null_refcat_filter = f"(n.{n_refcat} IS NULL OR TRIM(n.{n_refcat}) = '')"
    target_filter = f"{null_refcat_filter} AND n.{n_geometry} IS NOT NULL"
    spatial_condition = (
        f"p.{p_geometry} IS NOT NULL "
        f"AND ST_Intersects(p.{p_geometry}, n.{n_geometry})"
    )

    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(f"SELECT COUNT(*) AS total FROM ge_nodos n WHERE {target_filter}")
            target_nodes = int(cursor.fetchone().get("total") or 0)

            cursor.execute(
                f"""
                SELECT
                    n.{n_key} AS nodo_key,
                    COUNT(*) AS match_count,
                    MIN(p.{p_refcat}) AS parcela_refcat,
                    MIN(p.{p_id_parcela}) AS parcela_idParcela,
                    GROUP_CONCAT(p.{p_refcat} ORDER BY p.{p_refcat} SEPARATOR ', ') AS refcats_match
                FROM ge_nodos n
                JOIN ge_parcelas p ON {spatial_condition}
                WHERE {target_filter}
                GROUP BY n.{n_key}
                ORDER BY n.{n_key}
                """
            )
            rows = cursor.fetchall()
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    statements: list[str] = []
    detail_lines: list[str] = []
    matched_nodes = 0
    ambiguous_nodes = 0
    for row in rows:
        nodo_key = row.get("nodo_key")
        match_count = int(row.get("match_count") or 0)
        refcats_match = clean_text(row.get("refcats_match"))
        if match_count != 1:
            ambiguous_nodes += 1
            detail_lines.append(f"{n_key}={nodo_key} | ambiguo ({match_count} parcelas): {refcats_match}")
            continue

        parcela_refcat = clean_text(row.get("parcela_refcat"))
        parcela_id = clean_text(row.get("parcela_idParcela"))
        if not parcela_refcat or not parcela_id:
            continue

        matched_nodes += 1
        statements.append(
            "\n".join(
                [
                    f"-- ge_nodos.{n_key}={nodo_key} cae dentro de ge_parcelas.{p_refcat}={parcela_refcat}",
                    f"UPDATE {schema_sql}.ge_nodos",
                    f"SET {n_refcat} = {sql_string(parcela_refcat)},",
                    f"    {n_id_parcela} = {sql_string(parcela_id)}",
                    f"WHERE {n_key} = {sql_string(nodo_key)};",
                ]
            )
        )

    without_spatial_match = max(target_nodes - matched_nodes - ambiguous_nodes, 0)
    if without_spatial_match:
        detail_lines.append(f"Nodos objetivo sin coincidencia espacial: {without_spatial_match}")
    if not detail_lines:
        detail_lines.append("-- Todos los nodos objetivo resolubles tienen una única parcela coincidente.")

    stats: dict[str, int | str] = {
        "target_nodes": target_nodes,
        "matched_nodes": matched_nodes,
        "ambiguous_nodes": ambiguous_nodes,
        "without_spatial_match": without_spatial_match,
        "updates": len(statements),
        "key_column": n_key,
    }
    if not statements:
        return (
            "-- No hay nodos con refcatParcela NULL resolubles por geometría.",
            "\n".join(detail_lines),
            stats,
        )
    return "\n\n".join(statements), "\n".join(detail_lines), stats


def fetch_nodos_parcela_old_refcats_text(env: dict[str, Any], schema: str) -> tuple[str, dict[str, int | str]]:
    schema = validate_schema_name(schema)
    columns_by_table = fetch_schema_table_column_names(env, schema, ["ge_nodos", "ge_parcelas"])
    nodos_columns = columns_by_table.get("ge_nodos", [])
    parcelas_columns = columns_by_table.get("ge_parcelas", [])
    if not nodos_columns:
        raise ValueError(f"No existe la tabla {schema}.ge_nodos o no tiene columnas visibles.")
    if not parcelas_columns:
        raise ValueError(f"No existe la tabla {schema}.ge_parcelas o no tiene columnas visibles.")

    nodo_refcat_col = find_column_name(nodos_columns, ["refcatParcela"])
    parcela_refcat_col = find_column_name(parcelas_columns, ["refCat", "refcat"])
    parcela_id_parcela_col = find_column_name(parcelas_columns, ["idParcela"])
    missing_columns: list[str] = []
    if nodo_refcat_col is None:
        missing_columns.append("ge_nodos.refcatParcela")
    if parcela_refcat_col is None:
        missing_columns.append("ge_parcelas.refCat")
    if parcela_id_parcela_col is None:
        missing_columns.append("ge_parcelas.idParcela")
    if missing_columns:
        raise ValueError("Faltan columnas requeridas: " + ", ".join(missing_columns))

    n_refcat = sql_identifier(nodo_refcat_col)
    p_refcat = sql_identifier(parcela_refcat_col)
    p_id_parcela = sql_identifier(parcela_id_parcela_col)
    refcat_filter = f"n.{n_refcat} IS NOT NULL AND TRIM(n.{n_refcat}) <> ''"
    join_condition = f"UPPER(TRIM(n.{n_refcat})) = UPPER(TRIM(p.{p_refcat}))"

    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT TRIM(n.{n_refcat}) AS refcat_antiguo, COUNT(*) AS total
                FROM ge_nodos n
                LEFT JOIN ge_parcelas p ON {join_condition}
                WHERE {refcat_filter}
                  AND p.{p_id_parcela} IS NULL
                GROUP BY TRIM(n.{n_refcat})
                ORDER BY TRIM(n.{n_refcat})
                """
            )
            rows = cursor.fetchall()
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    old_refcats: list[str] = []
    for row in rows:
        refcat_antiguo = clean_text(row.get("refcat_antiguo"))
        if refcat_antiguo:
            old_refcats.append(refcat_antiguo)

    lines = [
        f"-- Total refcatParcela antiguos que no existen en ge_parcelas: {len(old_refcats)}",
        "refcatAntiguo\trefcatNuevo",
    ]
    for refcat_antiguo in old_refcats:
        lines.append(f"{refcat_antiguo}\t")
    if not old_refcats:
        lines.append("-- No hay refcatParcela antiguos pendientes.")
    return "\n".join(lines), {"old_refcats": len(old_refcats)}


def parse_old_refcat_mappings(text: str) -> list[tuple[str, str]]:
    mappings: list[tuple[str, str]] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("--"):
            continue
        parts = re.split(r"\t+|\s{2,}|;", line)
        if len(parts) < 2:
            continue
        old_refcat = normalize_refcat(parts[0])
        new_refcat = normalize_refcat(parts[1])
        if old_refcat in {"REFCATANTIGUO", "REFCAT"}:
            continue
        if old_refcat and new_refcat:
            mappings.append((old_refcat, new_refcat))
    return mappings


def build_nodos_parcela_old_refcats_update_sql(
    env: dict[str, Any],
    schema: str,
    mappings: list[tuple[str, str]],
) -> tuple[str, str, dict[str, int | str]]:
    schema = validate_schema_name(schema)
    columns_by_table = fetch_schema_table_column_names(env, schema, ["ge_nodos", "ge_parcelas"])
    nodos_columns = columns_by_table.get("ge_nodos", [])
    parcelas_columns = columns_by_table.get("ge_parcelas", [])
    if not nodos_columns:
        raise ValueError(f"No existe la tabla {schema}.ge_nodos o no tiene columnas visibles.")
    if not parcelas_columns:
        raise ValueError(f"No existe la tabla {schema}.ge_parcelas o no tiene columnas visibles.")

    nodo_refcat_col = find_column_name(nodos_columns, ["refcatParcela"])
    nodo_id_parcela_col = find_column_name(nodos_columns, ["idParcela"])
    parcela_refcat_col = find_column_name(parcelas_columns, ["refCat", "refcat"])
    parcela_id_parcela_col = find_column_name(parcelas_columns, ["idParcela"])
    missing_columns: list[str] = []
    if nodo_refcat_col is None:
        missing_columns.append("ge_nodos.refcatParcela")
    if nodo_id_parcela_col is None:
        missing_columns.append("ge_nodos.idParcela")
    if parcela_refcat_col is None:
        missing_columns.append("ge_parcelas.refCat")
    if parcela_id_parcela_col is None:
        missing_columns.append("ge_parcelas.idParcela")
    if missing_columns:
        raise ValueError("Faltan columnas requeridas: " + ", ".join(missing_columns))

    schema_sql = sql_identifier(schema)
    n_refcat = sql_identifier(nodo_refcat_col)
    n_id_parcela = sql_identifier(nodo_id_parcela_col)
    p_refcat = sql_identifier(parcela_refcat_col)
    p_id_parcela = sql_identifier(parcela_id_parcela_col)

    deduped_mappings = list(dict.fromkeys(mappings))
    if not deduped_mappings:
        return "-- No hay mappings con refcatNuevo informado.", "", {"updates": 0, "invalid": 0, "mappings": 0}

    new_refcats = sorted({new_refcat for _, new_refcat in deduped_mappings})
    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            placeholders = ", ".join(["%s"] * len(new_refcats))
            cursor.execute(
                f"""
                SELECT TRIM({p_refcat}) AS refcat, {p_id_parcela} AS idParcela
                FROM ge_parcelas
                WHERE UPPER(TRIM({p_refcat})) IN ({placeholders})
                """,
                new_refcats,
            )
            parcel_lookup = {
                normalize_refcat(row.get("refcat")): clean_text(row.get("idParcela"))
                for row in cursor.fetchall()
            }
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    statements: list[str] = []
    detail_lines: list[str] = []
    invalid = 0
    for old_refcat, new_refcat in deduped_mappings:
        parcela_id = parcel_lookup.get(new_refcat)
        if not parcela_id:
            invalid += 1
            detail_lines.append(f"{old_refcat} -> {new_refcat}: refcatNuevo no existe en ge_parcelas")
            continue
        statements.append(
            "\n".join(
                [
                    f"-- ge_nodos.{n_refcat}: {old_refcat} -> {new_refcat}",
                    f"UPDATE {schema_sql}.ge_nodos",
                    f"SET {n_refcat} = {sql_string(new_refcat)},",
                    f"    {n_id_parcela} = {sql_string(parcela_id)}",
                    f"WHERE UPPER(TRIM({n_refcat})) = {sql_string(old_refcat)};",
                ]
            )
        )

    if not detail_lines:
        detail_lines.append("-- Todos los refcatNuevo informados existen en ge_parcelas.")
    stats: dict[str, int | str] = {
        "mappings": len(deduped_mappings),
        "updates": len(statements),
        "invalid": invalid,
    }
    if not statements:
        return "-- No hay UPDATE de refcats antiguos para generar.", "\n".join(detail_lines), stats
    return "\n\n".join(statements), "\n".join(detail_lines), stats


def fetch_db_refcats_by_sectors(env: dict[str, Any], schema: str, allowed_sectors: set[int]) -> set[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: set[str] = set()

    if not allowed_sectors:
        return refcats

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            cursor.execute(f"SELECT refCat FROM ge_parcelas WHERE sector IN ({sector_values})")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.add(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return refcats


def fetch_db_refcats_for_parcela_extras(
    env: dict[str, Any],
    schema: str,
    allowed_sectors: set[int],
    *,
    only_missing: bool,
) -> list[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: list[str] = []
    if not allowed_sectors:
        return refcats

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME = 'ge_parcelas'
                """,
                [schema],
            )
            existing_columns = {
                normalize_column_name(str(item.get("COLUMN_NAME") or ""))
                for item in cursor.fetchall()
                if item.get("COLUMN_NAME")
            }
            if "refcat" not in existing_columns:
                return []

            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            where_parts = [f"sector IN ({sector_values})"] if "sector" in existing_columns else []
            if only_missing:
                missing_parts: list[str] = []
                if "paraje" in existing_columns:
                    missing_parts.append("paraje IS NULL OR TRIM(paraje) = ''")
                if "terminomunicipal" in existing_columns:
                    missing_parts.append("terminoMunicipal IS NULL OR TRIM(terminoMunicipal) = ''")
                if missing_parts:
                    where_parts.append("(" + " OR ".join(f"({part})" for part in missing_parts) + ")")

            where_sql = f"WHERE {' AND '.join(where_parts)}" if where_parts else ""
            cursor.execute(f"SELECT refCat FROM ge_parcelas {where_sql}")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.append(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return list(dict.fromkeys(refcats))


def fetch_db_parcela_ids(env: dict[str, Any], schema: str) -> set[int]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    ids: set[int] = set()
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT idParcela FROM ge_parcelas")
            for row in cursor.fetchall():
                value = row.get("idParcela")
                try:
                    parcela_id = int(value)
                except (TypeError, ValueError):
                    continue
                if parcela_id > 0:
                    ids.add(parcela_id)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return ids


def fetch_db_refcats_without_paraje_or_fecha_alta(env: dict[str, Any], schema: str) -> list[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: list[str] = []
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME = 'ge_parcelas'
                """,
                [schema],
            )
            existing_columns = {
                normalize_column_name(str(item.get("COLUMN_NAME") or ""))
                for item in cursor.fetchall()
                if item.get("COLUMN_NAME")
            }
            if "refcat" not in existing_columns:
                return []

            where_parts: list[str] = []
            if "paraje" in existing_columns:
                where_parts.append("paraje IS NULL OR TRIM(paraje) = ''")
            if "fechaalta" in existing_columns:
                where_parts.append(
                    "fechaAlta IS NULL OR TRIM(CAST(fechaAlta AS CHAR)) = '' "
                    "OR CAST(fechaAlta AS CHAR) IN ('0000-00-00', '0000-00-00 00:00:00')"
                )
            if not where_parts:
                return []

            cursor.execute(
                f"""
                SELECT refCat
                FROM ge_parcelas
                WHERE {' OR '.join(f'({part})' for part in where_parts)}
                """
            )
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.append(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    # Mantener orden estable y sin duplicados.
    return list(dict.fromkeys(refcats))


def fetch_db_refcats_without_geometry(env: dict[str, Any], schema: str) -> list[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: list[str] = []

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT refCat
                FROM ge_parcelas
                WHERE geometrygood IS NULL
                """
            )
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.append(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return list(dict.fromkeys(refcats))


def fetch_db_refcat_poligono_for_cultivo(
    env: dict[str, Any], schema: str, only_missing: bool
) -> list[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: list[str] = []
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            if only_missing:
                cursor.execute(
                    """
                    SELECT refcatPoligono
                    FROM ge_poligonoscultivo
                    WHERE cultivoAprovechamiento IS NULL OR TRIM(cultivoAprovechamiento) = ''
                    """
                )
            else:
                cursor.execute("SELECT refcatPoligono FROM ge_poligonoscultivo")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refcatPoligono"))
                if refcat:
                    refcats.append(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()
    return list(dict.fromkeys(refcats))


def fetch_db_improductivo_poligonos(
    env: dict[str, Any],
    schema: str,
    allowed_sectors: set[int],
    *,
    include_propietarios: bool,
    include_parcela_poligono: bool,
    cultivo_filter: str = "IMPRODUCTIVO",
) -> list[dict[str, Any]]:
    validate_schema_name(schema)
    if not allowed_sectors:
        return []
    if cultivo_filter == "IMPRODUCTIVO":
        cultivo_condition = "UPPER(TRIM(pc.cultivoAprovechamiento)) = 'IMPRODUCTIVO'"
    elif cultivo_filter == "NULL":
        cultivo_condition = "pc.cultivoAprovechamiento IS NULL"
    else:
        raise ValueError(f"Filtro de cultivo no soportado: {cultivo_filter}")

    conn = None
    temp_pem = None
    rows: list[dict[str, Any]] = []
    sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))

    select_parts = [
        "pc.refcatPoligono",
        "LEFT(pc.refcatPoligono, 14) AS refCatPadre",
    ]
    join_parts = [
        "JOIN ge_parcelas p ON LEFT(pc.refcatPoligono, 14) = p.refCat",
    ]
    order_parts = ["pc.refcatPoligono"]

    if include_propietarios:
        select_parts.append("plc.idCliente")
        join_parts.append("LEFT JOIN poligono_cliente plc ON plc.refcatPoligono = pc.refcatPoligono")
        order_parts.append("plc.idCliente")
    else:
        select_parts.append("NULL AS idCliente")

    if include_parcela_poligono:
        select_parts.append("pp.refcatParcela")
        join_parts.append("LEFT JOIN parcela_poligono pp ON pp.refcatPoligono = pc.refcatPoligono")
        order_parts.append("pp.refcatParcela")
    else:
        select_parts.append("NULL AS refcatParcela")

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT {', '.join(select_parts)}
                FROM ge_poligonoscultivo pc
                {' '.join(join_parts)}
                WHERE p.sector IN ({sector_values})
                  AND {cultivo_condition}
                ORDER BY {', '.join(order_parts)}
                """
            )
            rows = list(cursor.fetchall())
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return rows


def fetch_aw_clientes_ids(env: dict[str, Any]) -> tuple[str, set[int]]:
    conn = None
    temp_pem = None
    schema_name = ""
    ids: set[int] = set()
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT TABLE_SCHEMA
                FROM information_schema.TABLES
                WHERE TABLE_NAME = 'aw_clientes'
                ORDER BY (TABLE_SCHEMA = 'hidrasmart_is') DESC, TABLE_SCHEMA ASC
                LIMIT 1
                """
            )
            row = cursor.fetchone()
            if not row:
                raise ValueError("No existe la tabla aw_clientes en ninguna base de datos accesible.")
            schema_name = str(row.get("TABLE_SCHEMA") or "").strip()
            if not schema_name:
                raise ValueError("No se pudo resolver el esquema de aw_clientes.")

            cursor.execute(f"SELECT idCliente FROM {validate_schema_name(schema_name)}.aw_clientes")
            for item in cursor.fetchall():
                value = item.get("idCliente")
                try:
                    client_id = int(value)
                except (TypeError, ValueError):
                    continue
                if client_id > 0:
                    ids.add(client_id)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return schema_name, ids


def fetch_aw_clientes_rows(env: dict[str, Any]) -> tuple[str, dict[int, AwClienteSyncRow]]:
    conn = None
    temp_pem = None
    schema_name = ""
    rows_map: dict[int, AwClienteSyncRow] = {}
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT TABLE_SCHEMA
                FROM information_schema.TABLES
                WHERE TABLE_NAME = 'aw_clientes'
                ORDER BY (TABLE_SCHEMA = 'hidrasmart_is') DESC, TABLE_SCHEMA ASC
                LIMIT 1
                """
            )
            row = cursor.fetchone()
            if not row:
                raise ValueError("No existe la tabla aw_clientes en ninguna base de datos accesible.")
            schema_name = str(row.get("TABLE_SCHEMA") or "").strip()
            if not schema_name:
                raise ValueError("No se pudo resolver el esquema de aw_clientes.")

            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME = 'aw_clientes'
                """,
                [schema_name],
            )
            aw_clientes_columns = {
                normalize_column_name(str(item.get("COLUMN_NAME") or ""))
                for item in cursor.fetchall()
                if item.get("COLUMN_NAME")
            }

            requested_columns = [
                "idCliente",
                "nombre",
                "apellidos",
                "dni",
                "telefono",
                "segundoTelefono",
                "movil",
                "email",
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
            select_parts: list[str] = []
            for column in requested_columns:
                if normalize_column_name(column) in aw_clientes_columns:
                    select_parts.append(f"`{column}`")
                else:
                    select_parts.append(f"NULL AS `{column}`")

            cursor.execute(
                f"SELECT {', '.join(select_parts)} FROM {validate_schema_name(schema_name)}.aw_clientes"
            )
            for db_row in cursor.fetchall():
                normalized = build_aw_cliente_sync_row(
                    id_cliente=db_row.get("idCliente"),
                    nombre=db_row.get("nombre"),
                    apellidos=db_row.get("apellidos"),
                    dni=db_row.get("dni"),
                    telefono=db_row.get("telefono"),
                    segundo_telefono=db_row.get("segundoTelefono"),
                    movil=db_row.get("movil"),
                    email=db_row.get("email"),
                    dir_codigo_postal=db_row.get("dirCodigoPostal"),
                    dir_localidad=db_row.get("dirLocalidad"),
                    dir_numero=db_row.get("dirNumero"),
                    dir_tipo=db_row.get("dirTipo"),
                    dir_nombre=db_row.get("dirNombre"),
                    dir_bloque=db_row.get("dirBloque"),
                    dir_escalera=db_row.get("dirEscalera"),
                    dir_piso=db_row.get("dirPiso"),
                    sat=db_row.get("SAT"),
                    id_contable=db_row.get("idContable"),
                    forma_pago=db_row.get("formaPago"),
                    cuenta_corriente=db_row.get("cuentaCorriente"),
                    grupos_gestion=db_row.get("gruposGestion"),
                    comentarios=db_row.get("comentarios"),
                    votos=db_row.get("votos"),
                )
                if normalized is not None:
                    rows_map[normalized.id_cliente] = normalized
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return schema_name, rows_map


def fetch_db_parcela_key_to_refcats(env: dict[str, Any], schema: str) -> dict[tuple[int, int], set[str]]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[tuple[int, int], set[str]] = defaultdict(set)
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME = 'ge_parcelas'
                """,
                [schema],
            )
            existing_columns = {
                normalize_column_name(str(item.get("COLUMN_NAME") or ""))
                for item in cursor.fetchall()
                if item.get("COLUMN_NAME")
            }
            select_parts = []
            for column in ("refCat", "poligono", "parcela"):
                if normalize_column_name(column) in existing_columns:
                    select_parts.append(f"`{column}`")
                else:
                    select_parts.append(f"NULL AS `{column}`")
            cursor.execute(f"SELECT {', '.join(select_parts)} FROM ge_parcelas")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                poligono = normalize_int(row.get("poligono"))
                parcela = normalize_int(row.get("parcela"))
                if not refcat or poligono is None or parcela is None:
                    continue
                mapping[(poligono, parcela)].add(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return dict(mapping)


def fetch_db_parcela_cliente_map(env: dict[str, Any], schema: str) -> dict[tuple[str, int], int | None]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[tuple[str, int], int | None] = {}
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME = 'parcela_cliente'
                """,
                [schema],
            )
            existing_columns = {
                normalize_column_name(str(item.get("COLUMN_NAME") or ""))
                for item in cursor.fetchall()
                if item.get("COLUMN_NAME")
            }
            select_parts = []
            for column in ("refCat", "idCliente", "porcentajePropiedad"):
                if normalize_column_name(column) in existing_columns:
                    select_parts.append(f"`{column}`")
                else:
                    select_parts.append(f"NULL AS `{column}`")
            cursor.execute(f"SELECT {', '.join(select_parts)} FROM parcela_cliente")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                try:
                    id_cliente = int(row.get("idCliente"))
                except (TypeError, ValueError):
                    continue
                porcentaje_raw = row.get("porcentajePropiedad")
                porcentaje = int(porcentaje_raw) if porcentaje_raw is not None else None
                if refcat and id_cliente > 0:
                    mapping[(refcat, id_cliente)] = porcentaje
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return mapping


def build_poligono_key(refcat_poligono: Any) -> tuple[int, int, str] | None:
    refcat = normalize_refcat(refcat_poligono)
    if not refcat:
        return None
    parent_refcat = parent_refcat_from_poligono(refcat)
    poligono, parcela = parse_poligono_parcela(parent_refcat)
    if poligono is None or parcela is None:
        return None
    # En BBDD hay muchos refcatPoligono de 14 chars (sin sufijo).
    # Para cruce con Excel se consideran subparcela base "A".
    subparcela = normalize_subparcela(refcat[14:]) if len(refcat) > 14 else "A"
    if not subparcela:
        return None
    return poligono, parcela, subparcela


def fetch_db_poligono_key_to_refcats(env: dict[str, Any], schema: str) -> dict[tuple[int, int, str], set[str]]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[tuple[int, int, str], set[str]] = defaultdict(set)
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT refcatPoligono FROM ge_poligonoscultivo")
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                key = build_poligono_key(refcat_poligono)
                if key is None:
                    continue
                mapping[key].add(refcat_poligono)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return dict(mapping)


def fetch_db_poligono_cliente_map(env: dict[str, Any], schema: str) -> dict[tuple[str, int], int | None]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[tuple[str, int], int | None] = {}
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME = 'poligono_cliente'
                """,
                [schema],
            )
            existing_columns = {
                normalize_column_name(str(item.get("COLUMN_NAME") or ""))
                for item in cursor.fetchall()
                if item.get("COLUMN_NAME")
            }
            select_parts = []
            for column in ("refcatPoligono", "idCliente", "porcentajePropiedad"):
                if normalize_column_name(column) in existing_columns:
                    select_parts.append(f"`{column}`")
                else:
                    select_parts.append(f"NULL AS `{column}`")
            cursor.execute(f"SELECT {', '.join(select_parts)} FROM poligono_cliente")
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                try:
                    id_cliente = int(row.get("idCliente"))
                except (TypeError, ValueError):
                    continue
                porcentaje_raw = row.get("porcentajePropiedad")
                porcentaje = int(porcentaje_raw) if porcentaje_raw is not None else None
                if refcat_poligono and id_cliente > 0:
                    mapping[(refcat_poligono, id_cliente)] = porcentaje
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return mapping


def fetch_db_parcela_poligono_keys(env: dict[str, Any], schema: str) -> set[tuple[str, str]]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    keys: set[tuple[str, str]] = set()
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = DATABASE()
                  AND TABLE_NAME = 'parcela_poligono'
                """
            )
            existing_columns = {
                normalize_column_name(str(item.get("COLUMN_NAME") or ""))
                for item in cursor.fetchall()
                if item.get("COLUMN_NAME")
            }
            if not {"refcatpoligono", "refcatparcela"}.issubset(existing_columns):
                return keys

            cursor.execute("SELECT refcatPoligono, refcatParcela FROM parcela_poligono")
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                refcat_parcela = normalize_refcat(row.get("refcatParcela"))
                if refcat_poligono and refcat_parcela:
                    keys.add((refcat_poligono, refcat_parcela))
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return keys
# #endregion

# #region Generadores SQL y fusion origenes | Backend | Construccion de sentencias SQL y combinacion SHP+Excel

def allocate_free_ids(used_ids: set[int], count: int) -> list[int]:
    assigned: list[int] = []
    candidate = 1
    while len(assigned) < count:
        if candidate not in used_ids:
            assigned.append(candidate)
            used_ids.add(candidate)
        candidate += 1
    return assigned


def fetch_db_parent_refcats(env: dict[str, Any], schema: str) -> set[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: set[str] = set()
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT refCat FROM ge_parcelas")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.add(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return refcats


def fetch_db_poligono_refcats(
    env: dict[str, Any], schema: str, allowed_sectors: set[int]
) -> set[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: set[str] = set()

    if not allowed_sectors:
        return refcats

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            cursor.execute(
                f"""
                SELECT pc.refcatPoligono
                FROM ge_poligonoscultivo pc
                JOIN ge_parcelas p ON p.refCat = LEFT(pc.refcatPoligono, 14)
                WHERE p.sector IN ({sector_values})
                """
            )
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                if refcat_poligono:
                    refcats.add(refcat_poligono)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return refcats


def fetch_db_poligono_refcats_for_cultivo_extras(
    env: dict[str, Any],
    schema: str,
    allowed_sectors: set[int],
    *,
    only_missing: bool,
) -> list[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: list[str] = []

    if not allowed_sectors:
        return refcats

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COLUMN_NAME
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s
                  AND TABLE_NAME = 'ge_poligonoscultivo'
                """,
                [schema],
            )
            existing_columns = {
                normalize_column_name(str(item.get("COLUMN_NAME") or ""))
                for item in cursor.fetchall()
                if item.get("COLUMN_NAME")
            }
            if "refcatpoligono" not in existing_columns:
                return []

            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            where_parts = [f"p.sector IN ({sector_values})"]
            if only_missing and "cultivoaprovechamiento" in existing_columns:
                where_parts.append(
                    "(pc.cultivoAprovechamiento IS NULL OR TRIM(pc.cultivoAprovechamiento) = '')"
                )

            cursor.execute(
                f"""
                SELECT pc.refcatPoligono
                FROM ge_poligonoscultivo pc
                JOIN ge_parcelas p ON p.refCat = LEFT(pc.refcatPoligono, 14)
                WHERE {' AND '.join(where_parts)}
                """
            )
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                if refcat_poligono:
                    refcats.append(refcat_poligono)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return list(dict.fromkeys(refcats))


def fetch_db_poligono_areas(
    env: dict[str, Any], schema: str, allowed_sectors: set[int]
) -> dict[str, float]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    areas: dict[str, float] = {}

    if not allowed_sectors:
        return areas

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            cursor.execute(
                f"""
                SELECT pc.refcatPoligono, pc.dimension
                FROM ge_poligonoscultivo pc
                JOIN ge_parcelas p ON p.refCat = LEFT(pc.refcatPoligono, 14)
                WHERE p.sector IN ({sector_values})
                  AND pc.dimension IS NOT NULL
                """
            )
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                dimension = row.get("dimension")
                if refcat_poligono and dimension is not None:
                    try:
                        areas[refcat_poligono] = float(dimension)
                    except (TypeError, ValueError):
                        continue
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return areas


def fetch_db_parcela_areas(
    env: dict[str, Any], schema: str, allowed_sectors: set[int]
) -> dict[str, float]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    areas: dict[str, float] = {}

    if not allowed_sectors:
        return areas

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            cursor.execute(
                f"""
                SELECT refCat, dimension
                FROM ge_parcelas
                WHERE sector IN ({sector_values})
                  AND dimension IS NOT NULL
                """
            )
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                area_value = row.get("dimension")
                if refcat and area_value is not None:
                    try:
                        areas[refcat] = float(area_value)
                    except (TypeError, ValueError):
                        continue
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return areas


def fetch_db_parent_refcat_lookup_for_excel(
    env: dict[str, Any],
    schema: str,
    allowed_sectors: set[int],
) -> dict[tuple[int, int, int], set[str]]:
    validate_schema_name(schema)
    parent_lookup: dict[tuple[int, int, int], set[str]] = defaultdict(set)

    if not allowed_sectors:
        return {}

    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            cursor.execute(
                f"""
                SELECT
                    p.refCat,
                    p.sector
                FROM ge_parcelas p
                WHERE p.sector IN ({sector_values})
                  AND EXISTS (
                      SELECT 1
                      FROM ge_poligonoscultivo pc
                      WHERE LEFT(pc.refcatPoligono, 14) = p.refCat
                  )
                """
            )
            for row in cursor.fetchall():
                parent_refcat = parent_refcat_from_poligono(row.get("refCat"))
                if not parent_refcat:
                    continue

                sector_num, _sector_txt = parse_excel_sector(row.get("sector"))
                poligono, parcela = parse_poligono_parcela(parent_refcat)

                if sector_num is None or poligono is None or parcela is None:
                    continue

                parent_lookup[(sector_num, poligono, parcela)].add(parent_refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return dict(parent_lookup)


def parse_excel_parcela_descriptor(value: Any) -> tuple[int | None, int | None, int | None, str | None]:
    text = clean_text(value).upper()
    if not text:
        return None, None, None, None

    sector_match = re.search(r"\bSEC(?:TOR)?\s*:?\s*(\d+)", text)
    poligono_match = re.search(r"\bPOL(?:IGONO)?\s*:?\s*(\d+)", text)
    parcela_match = re.search(r"\bPAR(?:CELA)?\s*:?\s*(\d+)", text)
    subparcela_match = re.search(r"\bSUB\s*PAR(?:CELA)?\s*:?\s*([A-Z0-9]+)", text)

    sector = int(sector_match.group(1)) if sector_match else None
    poligono = int(poligono_match.group(1)) if poligono_match else None
    parcela = int(parcela_match.group(1)) if parcela_match else None
    subparcela = normalize_subparcela(subparcela_match.group(1)) if subparcela_match else None
    return sector, poligono, parcela, subparcela or None


def find_excel_column_index(
    header_row: tuple[Any, ...],
    candidates: tuple[str, ...],
    *,
    exact_preferred: tuple[str, ...] = (),
) -> int | None:
    exact_values = {item.strip() for item in exact_preferred}
    for i, cell in enumerate(header_row):
        value = str(cell or "").strip()
        if value in exact_values:
            return i

    normalized_candidates = {normalize_excel_header(candidate) for candidate in candidates}
    for i, cell in enumerate(header_row):
        if normalize_excel_header(cell) in normalized_candidates:
            return i
    return None


def complete_excel_refcats_from_db(
    excel_path: Path | None,
    env: dict[str, Any],
    schema: str,
) -> tuple[dict[str, int | str], list[str]]:
    if excel_path is None or not excel_path.is_file():
        raise FileNotFoundError("No existe ficheros/usuariosParcelasUsos.xlsx.")

    allowed_sectors = allowed_sectors_for_schema(schema)
    parent_lookup = fetch_db_parent_refcat_lookup_for_excel(env, schema, allowed_sectors)

    workbook = openpyxl.load_workbook(excel_path)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        raise ValueError(f"{excel_path.name} no tiene cabecera.")

    sector_idx = find_excel_column_index(header_row, ("sector",), exact_preferred=("sector", "Sector"))
    poligono_idx = find_excel_column_index(header_row, ("poligono",), exact_preferred=("poligono", "Poligono"))
    parcela_idx = find_excel_column_index(header_row, ("parcela",), exact_preferred=("parcela", "Parcela"))
    subparcela_idx = find_excel_column_index(
        header_row,
        ("subparcela", "sub parcela", "subparce", "letra"),
        exact_preferred=("subparcela", "Subparcela"),
    )
    descriptor_idx = find_excel_column_index(header_row, ("parcela",), exact_preferred=("PARCELA",))
    refcat_idx = find_excel_column_index(
        header_row,
        ("refcat", "refcat poligono", "refcatpoligono"),
        exact_preferred=("refcat", "REFCAT"),
    )

    if sector_idx is None and descriptor_idx is None:
        raise ValueError("El Excel no contiene columna sector ni descriptor PARCELA.")
    if (poligono_idx is None or parcela_idx is None) and descriptor_idx is None:
        raise ValueError("El Excel no contiene columnas poligono/parcela ni descriptor PARCELA.")

    refcat_column_created = False
    if refcat_idx is None:
        refcat_idx = sheet.max_column
        sheet.cell(row=1, column=refcat_idx + 1).value = "refcat"
        refcat_column_created = True

    stats: dict[str, int | str] = {
        "schema": schema,
        "allowed_sectors": ", ".join(str(sector) for sector in sorted(allowed_sectors)),
        "db_parent_keys": len(parent_lookup),
        "rows_total": max(sheet.max_row - 1, 0),
        "updated": 0,
        "unchanged": 0,
        "overwritten": 0,
        "ignored_sector": 0,
        "missing_required": 0,
        "missing_subparcela": 0,
        "without_match": 0,
        "ambiguous": 0,
        "refcat_column_created": int(refcat_column_created),
    }
    detail_lines: list[str] = []

    def add_detail(message: str) -> None:
        if len(detail_lines) < 250:
            detail_lines.append(message)

    for row_num in range(2, sheet.max_row + 1):
        descriptor = (
            parse_excel_parcela_descriptor(sheet.cell(row=row_num, column=descriptor_idx + 1).value)
            if descriptor_idx is not None
            else (None, None, None, None)
        )
        descriptor_sector, descriptor_poligono, descriptor_parcela, descriptor_subparcela = descriptor

        sector_num = None
        if sector_idx is not None:
            sector_num, _sector_txt = parse_excel_sector(sheet.cell(row=row_num, column=sector_idx + 1).value)
        if sector_num is None:
            sector_num = descriptor_sector

        poligono = (
            normalize_int(sheet.cell(row=row_num, column=poligono_idx + 1).value)
            if poligono_idx is not None
            else None
        )
        parcela = (
            normalize_int(sheet.cell(row=row_num, column=parcela_idx + 1).value)
            if parcela_idx is not None
            else None
        )
        if poligono is None:
            poligono = descriptor_poligono
        if parcela is None:
            parcela = descriptor_parcela

        subparcela = None
        if subparcela_idx is not None:
            subparcela = normalize_subparcela(sheet.cell(row=row_num, column=subparcela_idx + 1).value)
        if not subparcela:
            subparcela = descriptor_subparcela

        if sector_num is None or poligono is None or parcela is None:
            stats["missing_required"] = int(stats["missing_required"]) + 1
            add_detail(f"Fila {row_num}: faltan sector/poligono/parcela.")
            continue

        if sector_num not in allowed_sectors:
            stats["ignored_sector"] = int(stats["ignored_sector"]) + 1
            continue

        if not subparcela:
            stats["missing_subparcela"] = int(stats["missing_subparcela"]) + 1
            add_detail(
                f"Fila {row_num}: falta subparcela en Excel para sector={sector_num}, "
                f"poligono={poligono}, parcela={parcela}."
            )
            continue

        matches = parent_lookup.get((sector_num, poligono, parcela), set())
        if not matches:
            stats["without_match"] = int(stats["without_match"]) + 1
            add_detail(
                f"Fila {row_num}: sin coincidencia en {schema} para sector={sector_num}, "
                f"poligono={poligono}, parcela={parcela}."
            )
            continue

        if len(matches) > 1:
            stats["ambiguous"] = int(stats["ambiguous"]) + 1
            add_detail(
                f"Fila {row_num}: coincidencia ambigua para sector={sector_num}, "
                f"poligono={poligono}, parcela={parcela}: "
                + ", ".join(sorted(matches))
            )
            continue

        resolved_refcat = build_refcat_poligono(next(iter(matches)), subparcela)
        refcat_cell = sheet.cell(row=row_num, column=refcat_idx + 1)
        previous_refcat = normalize_refcat(refcat_cell.value)
        if previous_refcat == resolved_refcat:
            stats["unchanged"] = int(stats["unchanged"]) + 1
            continue
        if previous_refcat:
            stats["overwritten"] = int(stats["overwritten"]) + 1
        refcat_cell.value = resolved_refcat
        stats["updated"] = int(stats["updated"]) + 1

    backup_path = excel_path.with_name(
        f"{excel_path.stem}.backup_refcat_{time.strftime('%Y%m%d_%H%M%S')}{excel_path.suffix}"
    )
    shutil.copy2(excel_path, backup_path)
    workbook.save(excel_path)
    stats["backup_path"] = str(backup_path)
    return stats, detail_lines


def delete_excel_refcat_column(excel_path: Path | None) -> dict[str, int | str]:
    if excel_path is None or not excel_path.is_file():
        raise FileNotFoundError("No existe ficheros/usuariosParcelasUsos.xlsx.")

    workbook = openpyxl.load_workbook(excel_path)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        raise ValueError(f"{excel_path.name} no tiene cabecera.")

    refcat_idx = find_excel_column_index(
        header_row,
        ("refcat", "refcat poligono", "refcatpoligono"),
        exact_preferred=("refcat", "REFCAT"),
    )
    if refcat_idx is None:
        return {
            "deleted": 0,
            "rows_total": max(sheet.max_row - 1, 0),
            "backup_path": "",
        }

    backup_path = excel_path.with_name(
        f"{excel_path.stem}.backup_delete_refcat_{time.strftime('%Y%m%d_%H%M%S')}{excel_path.suffix}"
    )
    shutil.copy2(excel_path, backup_path)
    sheet.delete_cols(refcat_idx + 1, 1)
    workbook.save(excel_path)
    return {
        "deleted": 1,
        "rows_total": max(sheet.max_row - 1, 0),
        "backup_path": str(backup_path),
    }


def build_insert_parcelas_sql(
    schema: str,
    missing_refcats: list[str],
    source_rows: dict[str, ParcelaRow],
    assigned_ids: list[int],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if len(assigned_ids) != len(missing_refcats):
        raise ValueError("La cantidad de idParcela asignados no coincide con los INSERT a generar.")

    grouped_rows: dict[tuple[str, ...], list[list[str]]] = defaultdict(list)
    for refcat, parcela_id in zip(missing_refcats, assigned_ids):
        row = source_rows[refcat]
        pairs: list[tuple[str, str]] = []
        base_values = [
            ("idParcela", str(parcela_id)),
            ("refCat", sql_string(row.refcat)),
            ("provisional", "0"),
            ("sector", sql_string(row.sector)),
            ("paraje", sql_string(row.paraje)),
            ("terminoMunicipal", sql_string(normalize_termino_municipal(row.termino_municipal))),
        ]
        for col, val in base_values:
            if has_table_column(table_columns, col):
                pairs.append((col, val))

        optional_values = [
            ("dimension", sql_number(to_hectares(row.area))),
            ("fechaAlta", sql_date(row.fecha_alta)),
            ("fechaBaja", sql_date(row.fecha_baja)),
            ("poligono", sql_number(row.poligono)),
            ("parcela", sql_number(row.parcela)),
            ("geometrygood", sql_geometry(row.geometry_wkt)),
        ]
        for col, val in optional_values:
            if val != "NULL" and has_table_column(table_columns, col):
                pairs.append((col, val))

        if not pairs or not has_table_column(table_columns, "refCat"):
            continue
        columns = [col for col, _ in pairs]
        values = [val for _, val in pairs]
        grouped_rows[tuple(columns)].append(values)

    statements = [
        build_values_insert_statement(
            f"{schema}.ge_parcelas",
            list(columns),
            rows,
        )
        for columns, rows in grouped_rows.items()
    ]

    return "\n".join(statements)


def build_update_parcelas_sql(
    schema: str,
    db_refcats: list[str],
    source_rows: dict[str, ParcelaRow],
    allowed_sectors: set[int],
    table_columns: set[str] | None = None,
) -> str:
    statements: list[str] = []
    schema = validate_schema_name(schema)

    for refcat in db_refcats:
        row = source_rows.get(refcat)
        if row is None:
            continue

        if not has_table_column(table_columns, "refCat"):
            continue

        set_parts: list[str] = []
        base_sets = [
            ("provisional", "0"),
            ("sector", sql_string(row.sector)),
            ("paraje", sql_string(row.paraje)),
            ("terminoMunicipal", sql_string(normalize_termino_municipal(row.termino_municipal))),
        ]
        for col, val in base_sets:
            if has_table_column(table_columns, col):
                set_parts.append(f"{col} = {val}")
        optional_sets = [
            ("dimension", sql_number(to_hectares(row.area))),
            ("fechaAlta", sql_date(row.fecha_alta)),
            ("fechaBaja", sql_date(row.fecha_baja)),
            ("poligono", sql_number(row.poligono)),
            ("parcela", sql_number(row.parcela)),
            ("geometrygood", sql_geometry(row.geometry_wkt)),
        ]
        for col, val in optional_sets:
            if val != "NULL" and has_table_column(table_columns, col):
                set_parts.append(f"{col} = {val}")
        if not set_parts:
            continue

        statements.append(
            f"UPDATE {schema}.ge_parcelas "
            f"SET {', '.join(set_parts)} "
            f"WHERE refCat = {sql_string(refcat)};"
        )

    return "\n".join(statements)


def build_delete_parcelas_sql(
    schema: str,
    db_only_refcats: list[str],
    allowed_sectors: set[int],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refCat"):
        return ""
    statements = [
        f"DELETE FROM {schema}.ge_parcelas WHERE refCat = {sql_string(refcat)};"
        for refcat in db_only_refcats
    ]
    return "\n".join(statements)


def build_update_parcela_geometry_sql(
    schema: str,
    refcat: str,
    geometry_wkt: str,
    fecha_alta: str | None,
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refCat"):
        return ""
    set_parts: list[str] = []
    if has_table_column(table_columns, "geometrygood"):
        set_parts.append(f"geometrygood = {sql_geometry(geometry_wkt)}")
    if fecha_alta and has_table_column(table_columns, "fechaAlta"):
        set_parts.append(f"fechaAlta = {sql_string(fecha_alta)}")
    if not set_parts:
        return ""
    where_geometry_null = (
        " AND geometrygood IS NULL" if has_table_column(table_columns, "geometrygood") else ""
    )
    return (
        f"UPDATE {schema}.ge_parcelas "
        f"SET {', '.join(set_parts)} "
        f"WHERE refCat = {sql_string(refcat)}{where_geometry_null};"
    )


def build_update_parcela_faltantes_sql(
    schema: str,
    refcat: str,
    *,
    paraje: str | None,
    parcel_geometry: CatastroParcelGeometry | None,
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refCat"):
        return ""

    set_parts: list[str] = []
    if paraje and has_table_column(table_columns, "paraje"):
        set_parts.append(f"paraje = {sql_string(paraje)}")
    if parcel_geometry is not None:
        if has_table_column(table_columns, "geometrygood"):
            set_parts.append(f"geometrygood = {sql_geometry(parcel_geometry.geometry_wkt)}")
        if parcel_geometry.fecha_alta and has_table_column(table_columns, "fechaAlta"):
            set_parts.append(f"fechaAlta = {sql_string(parcel_geometry.fecha_alta)}")
    if not set_parts:
        return ""

    return (
        f"UPDATE {schema}.ge_parcelas "
        f"SET {', '.join(set_parts)} "
        f"WHERE refCat = {sql_string(refcat)};"
    )


def build_update_parcela_extras_sql(
    schema: str,
    refcat: str,
    extras: CatastroParcelaExtras,
    *,
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refCat"):
        return ""

    set_parts: list[str] = []
    if extras.paraje and has_table_column(table_columns, "paraje"):
        set_parts.append(f"paraje = {sql_string(extras.paraje)}")
    if extras.termino_municipal and has_table_column(table_columns, "terminoMunicipal"):
        set_parts.append(f"terminoMunicipal = {sql_string(extras.termino_municipal)}")
    if not set_parts:
        return ""

    return (
        f"UPDATE {schema}.ge_parcelas "
        f"SET {', '.join(set_parts)} "
        f"WHERE refCat = {sql_string(refcat)};"
    )


def build_update_poligono_cultivo_extra_sql(
    schema: str,
    refcat_poligono: str,
    cultivo: str | None,
    *,
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not cultivo:
        return ""
    if not has_table_column(table_columns, "refcatPoligono"):
        return ""
    if not has_table_column(table_columns, "cultivoAprovechamiento"):
        return ""
    return (
        f"UPDATE IGNORE {schema}.ge_poligonoscultivo "
        f"SET cultivoAprovechamiento = {sql_string(cultivo)} "
        f"WHERE refcatPoligono = {sql_string(refcat_poligono)};"
    )


def build_insert_poligonos_sql(
    schema: str,
    missing_refcats: list[str],
    source_rows: dict[str, PoligonoCultivoSourceRow],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)

    grouped_rows: dict[tuple[str, ...], list[list[str]]] = defaultdict(list)
    for refcat_poligono in missing_refcats:
        row = source_rows[refcat_poligono]
        pairs: list[tuple[str, str]] = []
        geometry_value = sql_geometry(row.geometry_wkt)
        base_values = [
            ("refcatPoligono", sql_string(row.refcat_poligono)),
            ("fechaAlta", sql_date(row.fecha_alta) if row.fecha_alta else sql_parent_fecha_alta(schema, row)),
            ("geometrygood", geometry_value),
            ("cultivoAprovechamiento", sql_string(row.cultivo_aprovechamiento)),
            ("poligonoCat", "NULL"),
        ]
        for col, val in base_values:
            if has_table_column(table_columns, col):
                pairs.append((col, val))

        optional_values = [
            ("fechaBaja", sql_date(row.fecha_baja)),
            ("dimension", sql_number(row.dimension_ha)),
        ]
        for col, val in optional_values:
            if val != "NULL" and has_table_column(table_columns, col):
                pairs.append((col, val))

        if not pairs or not has_table_column(table_columns, "refcatPoligono"):
            continue
        columns = [col for col, _ in pairs]
        values = [val for _, val in pairs]
        grouped_rows[tuple(columns)].append(values)

    statements = [
        build_values_insert_statement(
            f"{schema}.ge_poligonoscultivo",
            list(columns),
            rows,
            ignore=True,
        )
        for columns, rows in grouped_rows.items()
    ]

    return "\n".join(statements)


def build_update_poligonos_sql(
    schema: str,
    db_refcats: list[str],
    source_rows: dict[str, PoligonoCultivoSourceRow],
    table_columns: set[str] | None = None,
) -> str:
    statements: list[str] = []
    schema = validate_schema_name(schema)

    for refcat_poligono in db_refcats:
        row = source_rows.get(refcat_poligono)
        if row is None:
            continue
        if not has_table_column(table_columns, "refcatPoligono"):
            continue

        set_parts: list[str] = []
        if has_table_column(table_columns, "fechaAlta"):
            set_parts.append(
                f"fechaAlta = {sql_date(row.fecha_alta) if row.fecha_alta else sql_parent_fecha_alta(schema, row)}"
            )
        optional_sets = [
            ("fechaBaja", sql_date(row.fecha_baja)),
            ("dimension", sql_number(row.dimension_ha)),
        ]
        for col, val in optional_sets:
            if val != "NULL" and has_table_column(table_columns, col):
                set_parts.append(f"{col} = {val}")
        if has_table_column(table_columns, "poligonoCat"):
            set_parts.append("poligonoCat = NULL")
        if has_table_column(table_columns, "cultivoAprovechamiento"):
            set_parts.append(f"cultivoAprovechamiento = {sql_string(row.cultivo_aprovechamiento)}")
        if has_table_column(table_columns, "geometrygood"):
            set_parts.append(f"geometrygood = {sql_geometry(row.geometry_wkt)}")
        if not set_parts:
            continue

        statements.append(
            f"UPDATE IGNORE {schema}.ge_poligonoscultivo "
            f"SET {', '.join(set_parts)} "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)};"
        )

    return "\n".join(statements)


def build_update_poligonos_geometry_sql(
    schema: str,
    db_refcats: list[str],
    source_rows: dict[str, PoligonoCultivoSourceRow],
    table_columns: set[str] | None = None,
) -> str:
    statements: list[str] = []
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refcatPoligono"):
        return ""
    if not has_table_column(table_columns, "geometrygood"):
        return ""

    for refcat_poligono in db_refcats:
        row = source_rows.get(refcat_poligono)
        if row is None:
            continue
        geometry_sql = sql_geometry(row.geometry_wkt)
        statements.append(
            f"UPDATE IGNORE {schema}.ge_poligonoscultivo "
            f"SET geometrygood = {geometry_sql} "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)};"
        )

    return "\n".join(statements)


def build_delete_poligonos_sql(
    schema: str,
    db_only_refcats: list[str],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refcatPoligono"):
        return ""
    statements = [
        f"DELETE IGNORE FROM {schema}.ge_poligonoscultivo WHERE refcatPoligono = {sql_string(refcat_poligono)};"
        for refcat_poligono in db_only_refcats
    ]
    return "\n".join(statements)


def build_insert_parcela_poligono_sql(
    schema: str,
    missing_pairs: list[tuple[str, str]],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refcatPoligono"):
        return ""
    if not has_table_column(table_columns, "refcatParcela"):
        return ""
    rows = [
        [sql_string(refcat_poligono), sql_string(refcat_parcela)]
        for refcat_poligono, refcat_parcela in missing_pairs
    ]
    return build_values_insert_statement(
        f"{schema}.parcela_poligono",
        ["refcatPoligono", "refcatParcela"],
        rows,
        ignore=True,
    )


def build_delete_parcela_poligono_sql(
    schema: str,
    delete_pairs: list[tuple[str, str]],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refcatPoligono"):
        return ""
    if not has_table_column(table_columns, "refcatParcela"):
        return ""
    statements = [
        (
            f"DELETE FROM {schema}.parcela_poligono "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)} "
            f"AND refcatParcela = {sql_string(refcat_parcela)};"
        )
        for refcat_poligono, refcat_parcela in delete_pairs
    ]
    return "\n".join(statements)


def build_insert_parcela_cliente_sql(
    schema: str,
    aw_schema: str,
    missing_pairs: list[tuple[str, int]],
    source_map: dict[tuple[str, int], int | None],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    aw_schema = validate_schema_name(aw_schema)
    if not has_table_column(table_columns, "refCat"):
        return ""
    if not has_table_column(table_columns, "idCliente"):
        return ""
    if not has_table_column(table_columns, "porcentajePropiedad"):
        return ""
    rows = [
        [sql_string(refcat), str(client_id), sql_number(source_map[(refcat, client_id)])]
        for refcat, client_id in missing_pairs
    ]
    return build_values_insert_statement(
        f"{schema}.parcela_cliente",
        ["refCat", "idCliente", "porcentajePropiedad"],
        rows,
        ignore=True,
    )


def build_update_parcela_cliente_sql(
    schema: str,
    update_pairs: list[tuple[str, int]],
    source_map: dict[tuple[str, int], int | None],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refCat"):
        return ""
    if not has_table_column(table_columns, "idCliente"):
        return ""
    if not has_table_column(table_columns, "porcentajePropiedad"):
        return ""
    statements = [
        (
            f"UPDATE {schema}.parcela_cliente "
            f"SET porcentajePropiedad = {sql_number(source_map[(refcat, client_id)])} "
            f"WHERE refCat = {sql_string(refcat)} AND idCliente = {client_id};"
        )
        for refcat, client_id in update_pairs
    ]
    return "\n".join(statements)


def build_delete_parcela_cliente_sql(
    schema: str,
    delete_pairs: list[tuple[str, int]],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refCat"):
        return ""
    if not has_table_column(table_columns, "idCliente"):
        return ""
    statements = [
        (
            f"DELETE FROM {schema}.parcela_cliente "
            f"WHERE refCat = {sql_string(refcat)} AND idCliente = {client_id};"
        )
        for refcat, client_id in delete_pairs
    ]
    return "\n".join(statements)


def build_delete_parcela_cliente_cultivo_sql(
    schema: str,
    delete_pairs: list[tuple[str, int]],
    keep_condition_sql: str,
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refCat"):
        return ""
    if not has_table_column(table_columns, "idCliente"):
        return ""
    statements = [
        (
            f"DELETE FROM {schema}.parcela_cliente "
            f"WHERE refCat = {sql_string(refcat)} AND idCliente = {client_id} "
            "AND NOT EXISTS ("
            "SELECT 1 "
            f"FROM {schema}.ge_poligonoscultivo pc_keep "
            f"JOIN {schema}.poligono_cliente plc_keep "
            "ON plc_keep.refcatPoligono = pc_keep.refcatPoligono "
            f"AND plc_keep.idCliente = {client_id} "
            f"WHERE LEFT(pc_keep.refcatPoligono, 14) = {sql_string(refcat)} "
            f"AND {keep_condition_sql}"
            ");"
        )
        for refcat, client_id in delete_pairs
    ]
    return "\n".join(statements)


def build_delete_parcela_cliente_improductivo_sql(
    schema: str,
    delete_pairs: list[tuple[str, int]],
    table_columns: set[str] | None = None,
) -> str:
    return build_delete_parcela_cliente_cultivo_sql(
        schema,
        delete_pairs,
        "UPPER(TRIM(COALESCE(pc_keep.cultivoAprovechamiento, ''))) <> 'IMPRODUCTIVO'",
        table_columns=table_columns,
    )


def build_insert_poligono_cliente_sql(
    schema: str,
    aw_schema: str,
    missing_pairs: list[tuple[str, int]],
    source_map: dict[tuple[str, int], int | None],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    aw_schema = validate_schema_name(aw_schema)
    if not has_table_column(table_columns, "refcatPoligono"):
        return ""
    if not has_table_column(table_columns, "idCliente"):
        return ""
    if not has_table_column(table_columns, "porcentajePropiedad"):
        return ""
    rows = [
        [
            sql_string(refcat_poligono),
            str(client_id),
            sql_number(source_map[(refcat_poligono, client_id)]),
        ]
        for refcat_poligono, client_id in missing_pairs
    ]
    return build_values_insert_statement(
        f"{schema}.poligono_cliente",
        ["refcatPoligono", "idCliente", "porcentajePropiedad"],
        rows,
        ignore=True,
    )


def build_update_poligono_cliente_sql(
    schema: str,
    update_pairs: list[tuple[str, int]],
    source_map: dict[tuple[str, int], int | None],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refcatPoligono"):
        return ""
    if not has_table_column(table_columns, "idCliente"):
        return ""
    if not has_table_column(table_columns, "porcentajePropiedad"):
        return ""
    statements = [
        (
            f"UPDATE {schema}.poligono_cliente "
            f"SET porcentajePropiedad = {sql_number(source_map[(refcat_poligono, client_id)])} "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)} AND idCliente = {client_id};"
        )
        for refcat_poligono, client_id in update_pairs
    ]
    return "\n".join(statements)


def build_delete_poligono_cliente_sql(
    schema: str,
    delete_pairs: list[tuple[str, int]],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "refcatPoligono"):
        return ""
    if not has_table_column(table_columns, "idCliente"):
        return ""
    statements = [
        (
            f"DELETE FROM {schema}.poligono_cliente "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)} AND idCliente = {client_id};"
        )
        for refcat_poligono, client_id in delete_pairs
    ]
    return "\n".join(statements)


def build_insert_aw_clientes_sql(
    schema: str,
    missing_ids: list[int],
    source_map: dict[int, AwClienteSyncRow],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    grouped_rows: dict[tuple[str, ...], list[list[str]]] = defaultdict(list)
    for client_id in missing_ids:
        row = source_map[client_id]
        if not has_table_column(table_columns, "idCliente"):
            continue
        pairs: list[tuple[str, str]] = []
        values_map = [
            ("idCliente", str(row.id_cliente)),
            ("nombre", sql_string(row.nombre)),
            ("apellidos", sql_string(row.apellidos)),
            ("dni", sql_string(row.dni)),
            ("telefono", sql_string(row.telefono)),
            ("segundoTelefono", sql_string(row.segundo_telefono)),
            ("movil", sql_string(row.movil)),
            ("email", sql_string(row.email)),
            ("fechaAlta", "CURDATE()"),
            ("fechaBaja", "NULL"),
            ("dirCodigoPostal", sql_number(row.dir_codigo_postal)),
            ("dirLocalidad", sql_string(row.dir_localidad)),
            ("dirNumero", sql_number(row.dir_numero)),
            ("dirTipo", sql_string(row.dir_tipo)),
            ("dirNombre", sql_string(row.dir_nombre)),
            ("dirBloque", sql_string(row.dir_bloque)),
            ("dirEscalera", sql_string(row.dir_escalera)),
            ("dirPiso", sql_string(row.dir_piso)),
            ("SAT", sql_number(row.sat)),
            ("idContable", sql_number(row.id_contable)),
            ("formaPago", sql_string(row.forma_pago)),
            ("cuentaCorriente", sql_string(row.cuenta_corriente)),
            ("gruposGestion", sql_string(row.grupos_gestion)),
            ("comentarios", sql_string(row.comentarios)),
            ("votos", sql_number(row.votos)),
        ]
        for col, val in values_map:
            if has_table_column(table_columns, col):
                pairs.append((col, val))
        if not pairs:
            continue
        columns = [col for col, _ in pairs]
        values = [val for _, val in pairs]
        grouped_rows[tuple(columns)].append(values)
    statements = [
        build_values_insert_statement(
            f"{schema}.aw_clientes",
            list(columns),
            rows,
        )
        for columns, rows in grouped_rows.items()
    ]
    return "\n".join(statements)


def build_update_aw_clientes_sql(
    schema: str,
    source_ids: list[int],
    source_map: dict[int, AwClienteSyncRow],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    statements: list[str] = []
    for client_id in source_ids:
        row = source_map[client_id]
        if not has_table_column(table_columns, "idCliente"):
            continue
        set_parts: list[str] = []
        values_map = [
            ("nombre", sql_string(row.nombre)),
            ("apellidos", sql_string(row.apellidos)),
            ("dni", sql_string(row.dni)),
            ("telefono", sql_string(row.telefono)),
            ("segundoTelefono", sql_string(row.segundo_telefono)),
            ("movil", sql_string(row.movil)),
            ("email", sql_string(row.email)),
            ("fechaBaja", "NULL"),
            ("dirCodigoPostal", sql_number(row.dir_codigo_postal)),
            ("dirLocalidad", sql_string(row.dir_localidad)),
            ("dirNumero", sql_number(row.dir_numero)),
            ("dirTipo", sql_string(row.dir_tipo)),
            ("dirNombre", sql_string(row.dir_nombre)),
            ("dirBloque", sql_string(row.dir_bloque)),
            ("dirEscalera", sql_string(row.dir_escalera)),
            ("dirPiso", sql_string(row.dir_piso)),
            ("SAT", sql_number(row.sat)),
            ("idContable", sql_number(row.id_contable)),
            ("formaPago", sql_string(row.forma_pago)),
            ("cuentaCorriente", sql_string(row.cuenta_corriente)),
            ("gruposGestion", sql_string(row.grupos_gestion)),
            ("comentarios", sql_string(row.comentarios)),
            ("votos", sql_number(row.votos)),
        ]
        for col, val in values_map:
            if has_table_column(table_columns, col):
                set_parts.append(f"{col} = {val}")
        if not set_parts:
            continue
        statements.append(
            f"UPDATE {schema}.aw_clientes SET {', '.join(set_parts)} WHERE idCliente = {client_id};"
        )
    return "\n".join(statements)


def build_delete_aw_clientes_sql(
    schema: str,
    delete_ids: list[int],
    table_columns: set[str] | None = None,
) -> str:
    schema = validate_schema_name(schema)
    if not has_table_column(table_columns, "idCliente"):
        return ""
    statements = [f"DELETE FROM {schema}.aw_clientes WHERE idCliente = {client_id};" for client_id in delete_ids]
    return "\n".join(statements)


def build_delete_cliente_relations_sql_all_schemas(
    schemas: list[str],
    delete_ids: list[int],
    schema_tables_columns: dict[str, dict[str, set[str]]] | None = None,
) -> str:
    unique_ids = sorted(set(delete_ids))
    if not unique_ids:
        return ""
    statements: list[str] = []
    for schema in sorted({validate_schema_name(item) for item in schemas}):
        tables_columns = (schema_tables_columns or {}).get(schema, {})
        parcela_columns = tables_columns.get("parcela_cliente")
        poligono_columns = tables_columns.get("poligono_cliente")
        for client_id in unique_ids:
            if has_table_column(parcela_columns, "idCliente"):
                statements.append(f"DELETE FROM {schema}.parcela_cliente WHERE idCliente = {client_id};")
            if has_table_column(poligono_columns, "idCliente"):
                statements.append(f"DELETE FROM {schema}.poligono_cliente WHERE idCliente = {client_id};")
    return "\n".join(statements)


def build_cross_origin_parcelas_rows(
    excel_rows: dict[str, ParcelaRow],
    shp_rows: dict[str, ParcelaRow],
) -> dict[str, ParcelaRow]:
    rows = dict(excel_rows)
    for refcat, shp_row in shp_rows.items():
        excel_row = rows.get(refcat)
        if excel_row is None:
            rows[refcat] = shp_row
            continue

        rows[refcat] = replace(
            excel_row,
            area=excel_row.area if excel_row.area is not None else shp_row.area,
            fecha_alta=excel_row.fecha_alta if excel_row.fecha_alta is not None else shp_row.fecha_alta,
            fecha_baja=excel_row.fecha_baja if excel_row.fecha_baja is not None else shp_row.fecha_baja,
            sector_num=excel_row.sector_num if excel_row.sector_num is not None else shp_row.sector_num,
            sector=excel_row.sector if excel_row.sector is not None else shp_row.sector,
            paraje=excel_row.paraje if excel_row.paraje is not None else shp_row.paraje,
            termino_municipal=(
                excel_row.termino_municipal
                if excel_row.termino_municipal is not None
                else shp_row.termino_municipal
            ),
            poligono=excel_row.poligono if excel_row.poligono is not None else shp_row.poligono,
            parcela=excel_row.parcela if excel_row.parcela is not None else shp_row.parcela,
            geometry_wkt=shp_row.geometry_wkt if shp_row.geometry_wkt is not None else excel_row.geometry_wkt,
        )
    return rows


def build_cross_origin_poligonos_rows(
    excel_rows: dict[str, PoligonoCultivoSourceRow],
    shp_rows: dict[str, PoligonoCultivoSourceRow],
) -> dict[str, PoligonoCultivoSourceRow]:
    geometries_by_refcat = {
        refcat_poligono: row.geometry_wkt
        for refcat_poligono, row in shp_rows.items()
        if row.geometry_wkt
    }
    geometries_by_parent_subparcela = {
        (row.parent_refcat, normalize_subparcela_with_base_a(row.poligono_cat)): row.geometry_wkt
        for row in shp_rows.values()
        if row.geometry_wkt and row.parent_refcat
    }

    rows: dict[str, PoligonoCultivoSourceRow] = {}
    for refcat_poligono, row in excel_rows.items():
        geometry_wkt = geometries_by_refcat.get(refcat_poligono)
        if not geometry_wkt:
            subparcela = row.poligono_cat
            if not subparcela and len(row.refcat_poligono) > 14:
                subparcela = row.refcat_poligono[14:]
            geometry_wkt = geometries_by_parent_subparcela.get(
                (row.parent_refcat, normalize_subparcela_with_base_a(subparcela))
            )

        rows[refcat_poligono] = PoligonoCultivoSourceRow(
            refcat_poligono=row.refcat_poligono,
            parent_refcat=row.parent_refcat,
            sector_num=row.sector_num,
            fecha_alta=row.fecha_alta,
            fecha_baja=row.fecha_baja,
            dimension_ha=row.dimension_ha,
            poligono_cat=row.poligono_cat,
            cultivo_aprovechamiento=row.cultivo_aprovechamiento,
            geometry_wkt=geometry_wkt,
        )
    return rows
# #endregion


# #region App Tkinter - UI y generacion SQL | Vista | Interfaz de usuario y metodos de generacion SQL
class ParcelasSyncApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Origen a BBDD - Generador SQL")
        self.geometry("1500x930")
        self._sql_panels: dict[tk.Text, ttk.LabelFrame] = {}
        self._sql_panel_titles: dict[tk.Text, str] = {}
        self._sql_panel_source_counts: dict[tk.Text, tuple[int, int] | None] = {}
        self._sql_panel_source_labels: dict[tk.Text, tuple[str, str]] = {}

        self.base_dir = Path(__file__).resolve().parents[3] / "SHP a BBDD"

        self.env, self.env_file = load_env(self.base_dir)
        self.geo_source_var = tk.StringVar(value=GEO_SOURCE_SHP)
        self.shp_dir_path = resolve_default_shp_dir(self.base_dir)
        self.excel_relaciones_path = resolve_optional_excel_file(self.base_dir)
        self.excel_path = self.excel_relaciones_path
        self.excel_aw_clientes_path = resolve_optional_excel_clientes_file(self.base_dir)
        self.excel_parcelas_rows, self.excel_parcelas_status = load_excel_parcelas_rows(self.excel_path)
        self.shp_parcelas_rows, self.shp_parcelas_status = load_shp_parcelas_rows(self.shp_dir_path)
        self.excel_cliente_parcela_map, self.excel_cliente_parcela_status = load_excel_cliente_parcela_relations(
            self.excel_relaciones_path
        )
        self.excel_poligono_cliente_map, self.excel_poligono_cliente_status = (
            load_excel_poligono_cliente_relations(self.excel_relaciones_path)
        )
        self.excel_refcat_cliente_map, self.excel_refcat_cliente_status = (
            load_excel_refcat_cliente_relations(self.excel_relaciones_path)
        )
        self.excel_poligono_areas, self.excel_poligono_areas_status = load_excel_poligono_areas(
            self.excel_relaciones_path
        )
        self.excel_poligono_cliente_details, self.excel_poligono_cliente_details_status = (
            load_excel_poligono_cliente_details(self.excel_relaciones_path)
        )
        self.excel_aw_clientes_map, self.excel_aw_clientes_status = load_excel_clientes_rows(
            self.excel_aw_clientes_path
        )
        self.excel_poligonos_cultivo_rows, self.excel_poligonos_cultivo_status = (
            load_excel_poligonos_cultivo_rows(self.excel_relaciones_path)
        )
        self.shp_poligonos_cultivo_rows, self.shp_poligonos_cultivo_status = (
            load_shp_poligonos_cultivo_rows(self.shp_dir_path, self.shp_parcelas_rows)
        )
        self.network_shp_dir_path = resolve_default_network_shp_dir(self.base_dir)
        (
            self.network_nodos,
            self.network_conducciones,
            self.network_status,
        ) = load_network_features(self.network_shp_dir_path)
        self._worker_running = False
        self.force_insert_all_var = tk.BooleanVar(value=False)
        self.cross_origin_var = tk.BooleanVar(value=False)
        self.only_particulares_var = tk.BooleanVar(value=False)
        self.only_missing_extras_var = tk.BooleanVar(value=False)
        self.missing_columns_var = tk.StringVar(value="Columnas faltantes en BBDD: ninguna")
        self._buscador_shp_path: Path | None = None
        self._buscador_shp_field_names: list[str] = []
        self._buscador_shp_records: list[dict[str, Any]] = []

        self._build_ui()
        self.refresh_databases()

    def _selected_geo_source(self) -> str:
        selected = self.geo_source_var.get().strip()
        return selected if selected in GEO_SOURCE_OPTIONS else GEO_SOURCE_SHP

    def _geo_source_label(self) -> str:
        if self._cross_origin_enabled():
            return "origen cruzado (SHP + Excel)"
        source = self._selected_geo_source()
        if source == GEO_SOURCE_SHP:
            return f"SHP ({self.shp_dir_path})" if self.shp_dir_path is not None else "SHP"
        return f"Excel ({self.excel_path})" if self.excel_path is not None else "Excel"

    def _parcelas_source_rows(self) -> dict[str, ParcelaRow]:
        if self._cross_origin_enabled():
            return build_cross_origin_parcelas_rows(self.excel_parcelas_rows, self.shp_parcelas_rows)
        if self._selected_geo_source() == GEO_SOURCE_SHP:
            return self.shp_parcelas_rows
        return self.excel_parcelas_rows

    def _poligonos_cultivo_source_rows(self) -> dict[str, PoligonoCultivoSourceRow]:
        if self._cross_origin_enabled():
            return build_cross_origin_poligonos_rows(
                self.excel_poligonos_cultivo_rows,
                self.shp_poligonos_cultivo_rows,
            )
        if self._selected_geo_source() == GEO_SOURCE_SHP:
            return self.shp_poligonos_cultivo_rows
        # En ge_poligonoscultivo los datos pueden venir del Excel, pero la geometría
        # nunca debe heredarse de la parcela padre: solo se toma del SHP homólogo.
        return build_cross_origin_poligonos_rows(
            self.excel_poligonos_cultivo_rows,
            self.shp_poligonos_cultivo_rows,
        )

    def _reload_shp_sources(self, shp_dir: Path | None) -> None:
        self.shp_dir_path = shp_dir
        self.shp_parcelas_rows, self.shp_parcelas_status = load_shp_parcelas_rows(self.shp_dir_path)
        self.shp_poligonos_cultivo_rows, self.shp_poligonos_cultivo_status = (
            load_shp_poligonos_cultivo_rows(self.shp_dir_path, self.shp_parcelas_rows)
        )

    def _reload_network_shp_sources(self, shp_dir: Path | None) -> None:
        self.network_shp_dir_path = shp_dir
        (
            self.network_nodos,
            self.network_conducciones,
            self.network_status,
        ) = load_network_features(self.network_shp_dir_path)

    def on_geo_source_changed(self, _event: Any = None) -> None:
        self._refresh_status(extra=f"Origen geográfico seleccionado: {self._geo_source_label()}")

    def _on_force_insert_all_changed(self) -> None:
        mode = "activado" if self.force_insert_all_var.get() else "desactivado"
        self._refresh_status(extra=f"Modo 'Generar siempre INSERTs': {mode}")

    def _refresh_geo_source_combo_state(self) -> None:
        if self._worker_running or self._cross_origin_enabled():
            self.geo_source_combo.configure(state="disabled")
        else:
            self.geo_source_combo.configure(state="readonly")

    def _on_cross_origin_changed(self) -> None:
        mode = "activado" if self.cross_origin_var.get() else "desactivado"
        self._refresh_geo_source_combo_state()
        self._refresh_status(extra=f"Modo 'origen cruzado': {mode}")

    def _on_only_particulares_changed(self) -> None:
        mode = "activado" if self.only_particulares_var.get() else "desactivado"
        self._refresh_status(extra=f"Filtro clientes 'solo particulares': {mode}")

    def _reload_excel_parcelas_sources(self, excel_path: Path | None) -> None:
        self.excel_path = excel_path
        self.excel_parcelas_rows, self.excel_parcelas_status = load_excel_parcelas_rows(self.excel_path)
        self.excel_relaciones_path = resolve_optional_excel_file(self.base_dir)
        (
            self.excel_cliente_parcela_map,
            self.excel_cliente_parcela_status,
        ) = load_excel_cliente_parcela_relations(self.excel_relaciones_path)
        (
            self.excel_poligono_cliente_map,
            self.excel_poligono_cliente_status,
        ) = load_excel_poligono_cliente_relations(self.excel_relaciones_path)
        (
            self.excel_refcat_cliente_map,
            self.excel_refcat_cliente_status,
        ) = load_excel_refcat_cliente_relations(self.excel_relaciones_path)
        (
            self.excel_poligono_areas,
            self.excel_poligono_areas_status,
        ) = load_excel_poligono_areas(self.excel_relaciones_path)
        (
            self.excel_poligono_cliente_details,
            self.excel_poligono_cliente_details_status,
        ) = load_excel_poligono_cliente_details(self.excel_relaciones_path)
        (
            self.excel_poligonos_cultivo_rows,
            self.excel_poligonos_cultivo_status,
        ) = load_excel_poligonos_cultivo_rows(self.excel_relaciones_path)

    def _reload_excel_clientes_sources(self, excel_path: Path | None) -> None:
        self.excel_aw_clientes_path = excel_path
        self.excel_aw_clientes_map, self.excel_aw_clientes_status = load_excel_clientes_rows(
            self.excel_aw_clientes_path
        )

    def _pick_excel_file(self, *, title: str, current_path: Path | None) -> Path | None:
        initial_dir = str(current_path.parent if current_path is not None else self.base_dir.parent / "ficheros")
        selected = filedialog.askopenfilename(
            title=title,
            initialdir=initial_dir,
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")],
        )
        if not selected:
            return None
        return Path(selected).resolve()

    def select_excel_parcelas_file(self) -> None:
        selected = self._pick_excel_file(
            title="Seleccionar Excel de parcelas/relaciones cliente-parcela",
            current_path=self.excel_path,
        )
        if selected is None:
            return

        previous_path = self.excel_path
        previous_excel_parcelas_rows = self.excel_parcelas_rows
        previous_excel_parcelas_status = self.excel_parcelas_status
        previous_rel_map = self.excel_cliente_parcela_map
        previous_rel_status = self.excel_cliente_parcela_status
        previous_rel_poligono_map = self.excel_poligono_cliente_map
        previous_rel_poligono_status = self.excel_poligono_cliente_status
        previous_rel_refcat_map = self.excel_refcat_cliente_map
        previous_rel_refcat_status = self.excel_refcat_cliente_status
        previous_poligono_areas = self.excel_poligono_areas
        previous_poligono_areas_status = self.excel_poligono_areas_status
        previous_poligonos_cultivo_rows = self.excel_poligonos_cultivo_rows
        previous_poligonos_cultivo_status = self.excel_poligonos_cultivo_status

        try:
            self._reload_excel_parcelas_sources(selected)
        except Exception as exc:
            self.excel_path = previous_path
            self.excel_parcelas_rows = previous_excel_parcelas_rows
            self.excel_parcelas_status = previous_excel_parcelas_status
            self.excel_cliente_parcela_map = previous_rel_map
            self.excel_cliente_parcela_status = previous_rel_status
            self.excel_poligono_cliente_map = previous_rel_poligono_map
            self.excel_poligono_cliente_status = previous_rel_poligono_status
            self.excel_refcat_cliente_map = previous_rel_refcat_map
            self.excel_refcat_cliente_status = previous_rel_refcat_status
            self.excel_poligono_areas = previous_poligono_areas
            self.excel_poligono_areas_status = previous_poligono_areas_status
            self.excel_poligonos_cultivo_rows = previous_poligonos_cultivo_rows
            self.excel_poligonos_cultivo_status = previous_poligonos_cultivo_status
            messagebox.showerror("Error leyendo Excel", f"No se pudo cargar {selected.name}:\n{exc}")
            return

        self._refresh_status(extra=f"Excel parcelas seleccionado: {selected}")

    def select_shp_folder(self) -> None:
        initial_dir = str(self.shp_dir_path if self.shp_dir_path is not None else self.base_dir)
        selected = filedialog.askdirectory(
            title="Seleccionar carpeta SHP de parcelas/subparcelas",
            initialdir=initial_dir,
        )
        if not selected:
            return

        previous_path = self.shp_dir_path
        previous_parcelas_rows = self.shp_parcelas_rows
        previous_parcelas_status = self.shp_parcelas_status
        previous_poligonos_rows = self.shp_poligonos_cultivo_rows
        previous_poligonos_status = self.shp_poligonos_cultivo_status

        try:
            self._reload_shp_sources(Path(selected).resolve())
        except Exception as exc:
            self.shp_dir_path = previous_path
            self.shp_parcelas_rows = previous_parcelas_rows
            self.shp_parcelas_status = previous_parcelas_status
            self.shp_poligonos_cultivo_rows = previous_poligonos_rows
            self.shp_poligonos_cultivo_status = previous_poligonos_status
            messagebox.showerror("Error leyendo SHP", f"No se pudo cargar la carpeta {selected}:\n{exc}")
            return

        self.geo_source_var.set(GEO_SOURCE_SHP)
        self._refresh_status(extra=f"Carpeta SHP seleccionada: {self.shp_dir_path}")

    def select_network_shp_folder(self) -> None:
        initial_dir = str(self.network_shp_dir_path if self.network_shp_dir_path is not None else self.base_dir.parent)
        selected = filedialog.askdirectory(
            title="Seleccionar carpeta con Nodos de la red.shp y conduc_nodos.shp",
            initialdir=initial_dir,
        )
        if not selected:
            return

        previous_path = self.network_shp_dir_path
        previous_nodos = self.network_nodos
        previous_conducciones = self.network_conducciones
        previous_status = self.network_status
        try:
            self._reload_network_shp_sources(Path(selected).resolve())
        except Exception as exc:
            self.network_shp_dir_path = previous_path
            self.network_nodos = previous_nodos
            self.network_conducciones = previous_conducciones
            self.network_status = previous_status
            messagebox.showerror("Error leyendo SHP", f"No se pudo cargar la carpeta {selected}:\n{exc}")
            return

        self._refresh_status(extra=f"Carpeta nodos/conducciones seleccionada: {self.network_shp_dir_path}")

    def select_excel_clientes_file(self) -> None:
        selected = self._pick_excel_file(
            title="Seleccionar Excel de clientes (aw_clientes)",
            current_path=self.excel_aw_clientes_path,
        )
        if selected is None:
            return

        previous_path = self.excel_aw_clientes_path
        previous_map = self.excel_aw_clientes_map
        previous_status = self.excel_aw_clientes_status
        try:
            self._reload_excel_clientes_sources(selected)
        except Exception as exc:
            self.excel_aw_clientes_path = previous_path
            self.excel_aw_clientes_map = previous_map
            self.excel_aw_clientes_status = previous_status
            messagebox.showerror("Error leyendo Excel", f"No se pudo cargar {selected.name}:\n{exc}")
            return

        self._refresh_status(extra=f"Excel clientes seleccionado: {selected}")

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        top = ttk.Frame(self, padding=10)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(1, weight=1)

        ttk.Label(top, text="Base de datos hidrasmart:").grid(row=0, column=0, sticky="w", padx=(0, 8))

        self.db_combo = ttk.Combobox(top, state="readonly")
        self.db_combo.grid(row=0, column=1, sticky="ew")

        self.btn_recargar = ttk.Button(top, text="Recargar BBDD", command=self.refresh_databases)
        self.btn_recargar.grid(
            row=0, column=2, padx=(8, 0)
        )
        self.btn_generar_ambos = ttk.Button(top, text="Generar SQL", command=self.generate_all_sql)
        self.btn_generar_ambos.grid(
            row=0, column=3, padx=(8, 0)
        )
        self.btn_consultar_faltantes = ttk.Button(top, text="Consultar faltantes", command=self.consultar_faltantes_paraje)
        self.btn_consultar_faltantes.grid(
            row=0, column=4, padx=(8, 0)
        )
        self.btn_excel_parcelas = ttk.Button(
            top, text="Excel parcelas...", command=self.select_excel_parcelas_file
        )
        self.btn_excel_parcelas.grid(row=0, column=5, padx=(8, 0))
        self.btn_excel_clientes = ttk.Button(
            top, text="Excel clientes...", command=self.select_excel_clientes_file
        )
        self.btn_excel_clientes.grid(row=0, column=6, padx=(8, 0))
        self.btn_anomalias = ttk.Button(top, text="Anomalías", command=self.mostrar_anomalias)
        self.btn_anomalias.grid(row=0, column=7, padx=(8, 0))

        ttk.Label(top, text="Origen parcelas/poligonos:").grid(row=1, column=0, sticky="w", pady=(8, 0), padx=(0, 8))
        self.geo_source_combo = ttk.Combobox(
            top,
            state="readonly",
            values=GEO_SOURCE_OPTIONS,
            textvariable=self.geo_source_var,
            width=12,
        )
        self.geo_source_combo.grid(row=1, column=1, sticky="w", pady=(8, 0))
        self.geo_source_combo.bind("<<ComboboxSelected>>", self.on_geo_source_changed)

        self.btn_shp_folder = ttk.Button(top, text="Carpeta SHP...", command=self.select_shp_folder)
        self.btn_shp_folder.grid(row=1, column=2, padx=(8, 0), pady=(8, 0), sticky="w")
        self.force_insert_all_check = ttk.Checkbutton(
            top,
            text="Generar siempre INSERTs (todos los registros del origen)",
            variable=self.force_insert_all_var,
            command=self._on_force_insert_all_changed,
        )
        self.force_insert_all_check.grid(row=1, column=3, columnspan=4, sticky="w", padx=(8, 0), pady=(8, 0))
        self.cross_origin_check = ttk.Checkbutton(
            top,
            text="origen cruzado",
            variable=self.cross_origin_var,
            command=self._on_cross_origin_changed,
        )
        self.cross_origin_check.grid(row=1, column=7, sticky="w", padx=(8, 0), pady=(8, 0))

        self.status_var = tk.StringVar(value="")
        ttk.Label(top, textvariable=self.status_var, justify="left").grid(
            row=2, column=0, columnspan=10, sticky="w", pady=(8, 0)
        )
        tk.Label(
            top,
            textvariable=self.missing_columns_var,
            justify="left",
            anchor="w",
            fg="#9A3412",
        ).grid(row=3, column=0, columnspan=10, sticky="w", pady=(4, 0))

        body = ttk.Frame(self, padding=(10, 0, 10, 10))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.notebook = ttk.Notebook(body)
        self.notebook.grid(row=0, column=0, sticky="nsew")

        self.parcelas_tab = ttk.Frame(self.notebook, padding=8)
        self.poligonos_tab = ttk.Frame(self.notebook, padding=8)
        self.improductivos_tab = ttk.Frame(self.notebook, padding=8)
        self.geometrias_tab = ttk.Frame(self.notebook, padding=8)
        self.extras_tab = ttk.Frame(self.notebook, padding=8)
        self.clientes_parcela_tab = ttk.Frame(self.notebook, padding=8)
        self.clientes_tab = ttk.Frame(self.notebook, padding=8)
        self.buscador_tab = ttk.Frame(self.notebook, padding=8)
        self.anomalias_tab = ttk.Frame(self.notebook, padding=8)
        self.nodos_parcela_tab = ttk.Frame(self.notebook, padding=8)
        self.nodos_conducciones_tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(self.parcelas_tab, text="Parcelas")
        self.notebook.add(self.poligonos_tab, text="Poligonos Cultivo")
        self.notebook.add(self.improductivos_tab, text="Improductivos")
        self.notebook.add(self.geometrias_tab, text="Geometrías")
        self.notebook.add(self.extras_tab, text="Extras")
        self.notebook.add(self.clientes_parcela_tab, text="clientes_parcela")
        self.notebook.add(self.clientes_tab, text="clientes")
        self.notebook.add(self.buscador_tab, text="Buscador")
        self.notebook.add(self.anomalias_tab, text="Anomalías")
        self.notebook.add(self.nodos_parcela_tab, text="Nodos-Parcela")
        self.notebook.add(self.nodos_conducciones_tab, text="Nodos-Conducciones")

        (
            self.parcelas_insert_text,
            self.parcelas_update_text,
            self.parcelas_delete_text,
        ) = self._build_sql_tab(
            self.parcelas_tab,
            "INSERT ge_parcelas",
            "UPDATE (parcelas existentes por refcat)",
            "DELETE (refcats en BBDD que no existen en el origen)",
        )

        self.poligonos_tab.columnconfigure(0, weight=1)
        self.poligonos_tab.rowconfigure(1, weight=1)
        controls = ttk.Frame(self.poligonos_tab)
        controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.only_missing_cultivo_var = tk.BooleanVar(value=False)
        self.only_missing_cultivo_check = ttk.Checkbutton(
            controls,
            text="Solo poligonos con cultivoAprovechamiento NULL",
            variable=self.only_missing_cultivo_var,
        )
        self.only_missing_cultivo_check.grid(row=0, column=0, sticky="w")
        self.only_shp_geometry_poligonos_var = tk.BooleanVar(value=False)
        self.only_shp_geometry_poligonos_check = ttk.Checkbutton(
            controls,
            text="Obtener geometrías SHP",
            variable=self.only_shp_geometry_poligonos_var,
        )
        self.only_shp_geometry_poligonos_check.grid(row=1, column=0, sticky="w")

        poligonos_sql_frame = ttk.Frame(self.poligonos_tab)
        poligonos_sql_frame.grid(row=1, column=0, sticky="nsew")
        (
            self.poligonos_insert_text,
            self.poligonos_update_text,
            self.poligonos_delete_text,
            self.parcela_poligono_insert_text,
            self.parcela_poligono_update_text,
            self.parcela_poligono_delete_text,
        ) = self._build_sql_tab_split(
            poligonos_sql_frame,
            "INSERT ge_poligonoscultivo",
            "UPDATE ge_poligonoscultivo",
            "DELETE ge_poligonoscultivo",
            "INSERT parcela_poligono",
            "UPDATE parcela_poligono",
            "DELETE parcela_poligono",
        )

        self.improductivos_tab.columnconfigure(0, weight=1)
        self.improductivos_tab.rowconfigure(2, weight=1)
        improductivos_controls = ttk.Frame(self.improductivos_tab)
        improductivos_controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.btn_generar_improductivos = ttk.Button(
            improductivos_controls,
            text="Generar DELETE improductivos",
            command=self.generate_improductivos_sql,
        )
        self.btn_generar_improductivos.grid(row=0, column=0, sticky="w")
        self._improductivos_result_label_var = tk.StringVar(
            value="Genera DELETE para cultivoAprovechamiento = IMPRODUCTIVO"
        )
        ttk.Label(self.improductivos_tab, textvariable=self._improductivos_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )
        improductivos_sql_frame = ttk.Frame(self.improductivos_tab)
        improductivos_sql_frame.grid(row=2, column=0, sticky="nsew")
        (
            self.improductivos_poligono_cliente_delete_text,
            self.improductivos_parcela_cliente_delete_text,
            self.improductivos_parcela_poligono_delete_text,
            self.improductivos_ge_poligonos_delete_text,
        ) = self._build_sql_tab_four(
            improductivos_sql_frame,
            "DELETE poligono_cliente",
            "DELETE parcela_cliente",
            "DELETE parcela_poligono",
            "DELETE ge_poligonoscultivo",
        )

        (
            self.parcela_cliente_insert_text,
            self.parcela_cliente_update_text,
            self.parcela_cliente_delete_text,
            self.poligono_cliente_insert_text,
            self.poligono_cliente_update_text,
            self.poligono_cliente_delete_text,
        ) = self._build_sql_tab_split(
            self.clientes_parcela_tab,
            "INSERT parcela_cliente",
            "UPDATE parcela_cliente",
            "DELETE parcela_cliente",
            "INSERT poligono_cliente",
            "UPDATE poligono_cliente",
            "DELETE poligono_cliente",
        )
        self.geometrias_tab.columnconfigure(0, weight=1)
        self.geometrias_tab.rowconfigure(1, weight=1)
        geometrias_controls = ttk.Frame(self.geometrias_tab)
        geometrias_controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.btn_generar_geometrias = ttk.Button(
            geometrias_controls,
            text="Generar geometrías faltantes",
            command=self._start_consultar_faltantes_geometrias,
        )
        self.btn_generar_geometrias.grid(row=0, column=0, sticky="w")
        self.geometrias_update_text = self._make_panel(
            self.geometrias_tab,
            1,
            "UPDATE ge_parcelas.geometrygood desde Catastro/SHP",
        )
        self.extras_tab.columnconfigure(0, weight=1)
        self.extras_tab.rowconfigure(1, weight=1)
        self.extras_tab.rowconfigure(2, weight=1)
        extras_controls = ttk.Frame(self.extras_tab)
        extras_controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.btn_generar_extras = ttk.Button(
            extras_controls,
            text="Generar extras Catastro",
            command=self._start_generar_extras_catastro,
        )
        self.btn_generar_extras.grid(row=0, column=0, sticky="w")
        self.only_missing_extras_check = ttk.Checkbutton(
            extras_controls,
            text="Solo registros con extras vacíos",
            variable=self.only_missing_extras_var,
        )
        self.only_missing_extras_check.grid(row=0, column=1, sticky="w", padx=(8, 0))
        self.extras_parcelas_update_text = self._make_panel(
            self.extras_tab,
            1,
            "UPDATE ge_parcelas.paraje / terminoMunicipal desde Catastro",
        )
        self.extras_poligonos_update_text = self._make_panel(
            self.extras_tab,
            2,
            "UPDATE ge_poligonoscultivo.cultivoAprovechamiento desde Catastro",
        )
        self.clientes_tab.columnconfigure(0, weight=1)
        self.clientes_tab.rowconfigure(1, weight=1)
        clientes_controls = ttk.Frame(self.clientes_tab)
        clientes_controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.only_particulares_check = ttk.Checkbutton(
            clientes_controls,
            text="solo particulares",
            variable=self.only_particulares_var,
            command=self._on_only_particulares_changed,
        )
        self.only_particulares_check.grid(row=0, column=0, sticky="w")
        clientes_sql_frame = ttk.Frame(self.clientes_tab)
        clientes_sql_frame.grid(row=1, column=0, sticky="nsew")
        (
            self.clientes_insert_text,
            self.clientes_update_text,
            self.clientes_delete_text,
        ) = self._build_sql_tab(
            clientes_sql_frame,
            "INSERT aw_clientes",
            "UPDATE aw_clientes",
            "DELETE aw_clientes",
        )

        self.buscador_tab.columnconfigure(0, weight=1)
        self.buscador_tab.rowconfigure(3, weight=1)

        buscador_file_frame = ttk.Frame(self.buscador_tab)
        buscador_file_frame.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        buscador_file_frame.columnconfigure(1, weight=1)

        self.btn_buscador_shp = ttk.Button(
            buscador_file_frame, text="Cargar SHP...", command=self._buscador_cargar_shp
        )
        self.btn_buscador_shp.grid(row=0, column=0, sticky="w", padx=(0, 8))

        self._buscador_shp_label_var = tk.StringVar(value="SHP cargado: ninguno")
        ttk.Label(buscador_file_frame, textvariable=self._buscador_shp_label_var).grid(
            row=0, column=1, sticky="w"
        )

        buscador_search_frame = ttk.Frame(self.buscador_tab)
        buscador_search_frame.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        buscador_search_frame.columnconfigure(1, weight=1)
        buscador_search_frame.columnconfigure(3, weight=1)

        ttk.Label(buscador_search_frame, text="REFCAT:").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self._buscador_search_var = tk.StringVar(value="")
        self._buscador_search_entry = ttk.Entry(
            buscador_search_frame, textvariable=self._buscador_search_var
        )
        self._buscador_search_entry.grid(row=0, column=1, sticky="ew")
        self._buscador_search_entry.bind("<Return>", lambda _e: self._buscador_buscar())

        ttk.Label(buscador_search_frame, text="Sector:").grid(row=0, column=2, sticky="w", padx=(16, 8))
        self._buscador_sector_var = tk.StringVar(value="")
        self._buscador_sector_entry = ttk.Entry(
            buscador_search_frame, textvariable=self._buscador_sector_var, width=10
        )
        self._buscador_sector_entry.grid(row=0, column=3, sticky="w")
        self._buscador_sector_entry.bind("<Return>", lambda _e: self._buscador_buscar())

        self.btn_buscador_buscar = ttk.Button(
            buscador_search_frame, text="Buscar", command=self._buscador_buscar
        )
        self.btn_buscador_buscar.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self._buscador_result_label_var = tk.StringVar(value="")
        ttk.Label(self.buscador_tab, textvariable=self._buscador_result_label_var).grid(
            row=2, column=0, sticky="w", pady=(0, 4)
        )

        buscador_tree_frame = ttk.Frame(self.buscador_tab)
        buscador_tree_frame.grid(row=3, column=0, sticky="nsew")
        buscador_tree_frame.columnconfigure(0, weight=1)
        buscador_tree_frame.rowconfigure(0, weight=1)

        self._buscador_tree = ttk.Treeview(buscador_tree_frame, show="headings", height=20)
        buscador_y_scroll = ttk.Scrollbar(
            buscador_tree_frame, orient="vertical", command=self._buscador_tree.yview
        )
        buscador_x_scroll = ttk.Scrollbar(
            buscador_tree_frame, orient="horizontal", command=self._buscador_tree.xview
        )
        self._buscador_tree.configure(
            yscrollcommand=buscador_y_scroll.set, xscrollcommand=buscador_x_scroll.set
        )
        self._buscador_tree.grid(row=0, column=0, sticky="nsew")
        buscador_y_scroll.grid(row=0, column=1, sticky="ns")
        buscador_x_scroll.grid(row=1, column=0, sticky="ew")
        self._bind_tree_double_click(self._buscador_tree)

        self.anomalias_tab.columnconfigure(0, weight=1)
        self.anomalias_tab.rowconfigure(2, weight=1)

        anomalias_btn_frame = ttk.Frame(self.anomalias_tab)
        anomalias_btn_frame.grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.btn_detectar_refcats_rep = ttk.Button(
            anomalias_btn_frame,
            text="Detectar refcats repetidos",
            command=self.detectar_refcats_repetidos,
        )
        self.btn_detectar_refcats_rep.grid(row=0, column=0, sticky="w")

        self.btn_detectar_geom_duplicadas = ttk.Button(
            anomalias_btn_frame,
            text="Detectar geometrías duplicadas",
            command=self.detectar_geometrias_duplicadas,
        )
        self.btn_detectar_geom_duplicadas.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.btn_completar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Completar REFCAT Excel",
            command=self.completar_refcats_excel_desde_bbdd,
        )
        self.btn_completar_refcats_excel.grid(row=0, column=2, sticky="w", padx=(8, 0))

        self.btn_borrar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Borrar REFCAT Excel",
            command=self.borrar_refcats_excel,
        )
        self.btn_borrar_refcats_excel.grid(row=0, column=3, sticky="w", padx=(8, 0))

        self.btn_parcelas_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Parcelas sin propietario",
            command=self.detectar_parcelas_sin_propietario,
        )
        self.btn_parcelas_sin_propietario.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self.btn_poligonos_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Polígonos sin propietario",
            command=self.detectar_poligonos_sin_propietario,
        )
        self.btn_poligonos_sin_propietario.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self.btn_propietarios_de_mas = ttk.Button(
            anomalias_btn_frame,
            text="Propietarios de más",
            command=self.detectar_propietarios_de_mas,
        )
        self.btn_propietarios_de_mas.grid(row=0, column=6, sticky="w", padx=(8, 0))

        self._anomalias_result_label_var = tk.StringVar(value="Pulsa un botón para detectar anomalías")
        ttk.Label(self.anomalias_tab, textvariable=self._anomalias_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )

        self.nodos_parcela_tab.columnconfigure(0, weight=1)
        self.nodos_parcela_tab.rowconfigure(2, weight=1)

        nodos_controls = ttk.Frame(self.nodos_parcela_tab)
        nodos_controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.btn_generar_nodos_parcela = ttk.Button(
            nodos_controls,
            text="Generar UPDATE idParcela",
            command=self.generate_nodos_parcela_sql,
        )
        self.btn_generar_nodos_parcela.grid(row=0, column=0, sticky="w")
        self.btn_generar_nodos_parcela_geom = ttk.Button(
            nodos_controls,
            text="Resolver NULL por geometría",
            command=self.generate_nodos_parcela_spatial_sql,
        )
        self.btn_generar_nodos_parcela_geom.grid(row=0, column=1, sticky="w", padx=(8, 0))
        self.btn_refcats_antiguos = ttk.Button(
            nodos_controls,
            text="Refcats antiguos",
            command=self.generate_nodos_refcats_antiguos_sql,
        )
        self.btn_refcats_antiguos.grid(row=0, column=2, sticky="w", padx=(8, 0))
        self._refcats_antiguos_counter_var = tk.StringVar(value="Refcats antiguos: 0")
        ttk.Label(nodos_controls, textvariable=self._refcats_antiguos_counter_var).grid(
            row=0, column=3, sticky="w", padx=(12, 0)
        )

        self._nodos_parcela_result_label_var = tk.StringVar(
            value="Genera UPDATE de ge_nodos.idParcela comparando ge_nodos.refcatParcela con ge_parcelas.refCat"
        )
        ttk.Label(
            self.nodos_parcela_tab,
            textvariable=self._nodos_parcela_result_label_var,
            wraplength=1400,
        ).grid(row=1, column=0, sticky="w", pady=(0, 4))

        nodos_split = ttk.Panedwindow(self.nodos_parcela_tab, orient="horizontal")
        nodos_split.grid(row=2, column=0, sticky="nsew")
        nodos_update_frame = ttk.Frame(nodos_split, padding=0)
        nodos_faltantes_frame = ttk.Frame(nodos_split, padding=0)
        nodos_split.add(nodos_update_frame, weight=1)
        nodos_split.add(nodos_faltantes_frame, weight=1)

        self.nodos_parcela_update_text = self._make_panel(
            nodos_update_frame,
            0,
            "UPDATE ge_nodos.idParcela desde ge_parcelas",
        )
        self.nodos_parcela_faltantes_text = self._make_plain_text_panel(
            nodos_faltantes_frame,
            0,
            "refcatParcela faltantes / incidencias",
        )

        self.nodos_conducciones_tab.columnconfigure(0, weight=1)
        self.nodos_conducciones_tab.rowconfigure(2, weight=1)

        red_controls = ttk.Frame(self.nodos_conducciones_tab)
        red_controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.btn_generar_nodos_conducciones = ttk.Button(
            red_controls,
            text="Generar INSERT nodos/conducciones",
            command=self.generate_nodos_conducciones_sql,
        )
        self.btn_generar_nodos_conducciones.grid(row=0, column=0, sticky="w")
        self.btn_network_shp_folder = ttk.Button(
            red_controls,
            text="Carpeta capas red...",
            command=self.select_network_shp_folder,
        )
        self.btn_network_shp_folder.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self._nodos_conducciones_result_label_var = tk.StringVar(
            value="Genera INSERT IGNORE de ge_puntos_red y ge_conducciones filtrando por los sectores de la BBDD seleccionada"
        )
        ttk.Label(
            self.nodos_conducciones_tab,
            textvariable=self._nodos_conducciones_result_label_var,
            wraplength=1400,
        ).grid(row=1, column=0, sticky="w", pady=(0, 4))

        red_split = ttk.Panedwindow(self.nodos_conducciones_tab, orient="horizontal")
        red_split.grid(row=2, column=0, sticky="nsew")
        red_nodos_frame = ttk.Frame(red_split, padding=0)
        red_conducciones_frame = ttk.Frame(red_split, padding=0)
        red_split.add(red_nodos_frame, weight=1)
        red_split.add(red_conducciones_frame, weight=1)

        self.nodos_red_insert_text = self._make_panel(
            red_nodos_frame,
            0,
            "INSERT ge_puntos_red",
        )
        self.conducciones_red_insert_text = self._make_panel(
            red_conducciones_frame,
            0,
            "INSERT ge_conducciones",
        )

    def generate_nodos_conducciones_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        if not self.network_nodos and not self.network_conducciones:
            self._set_text(self.nodos_red_insert_text, "")
            self._set_text(self.conducciones_red_insert_text, "")
            self._set_missing_columns_label([])
            self._nodos_conducciones_result_label_var.set(self.network_status)
            self._refresh_status(extra=f"[Nodos-Conducciones] {self.network_status}")
            return

        try:
            nodos_sql, conducciones_sql, stats = build_network_insert_sql_blocks(
                schema,
                self.network_nodos,
                self.network_conducciones,
            )
        except Exception as exc:
            messagebox.showerror("Error generando Nodos-Conducciones", f"No se pudo generar SQL:\n{exc}")
            return

        self._set_text(self.nodos_red_insert_text, nodos_sql)
        self._set_text(self.conducciones_red_insert_text, conducciones_sql)
        self._set_panel_source_counts(self.nodos_red_insert_text)
        self._set_panel_source_counts(self.conducciones_red_insert_text)
        self._set_missing_columns_label([])
        self._nodos_conducciones_result_label_var.set(
            f"BBDD: {schema} | sectores: {stats['sectores']} | "
            f"nodos: {stats['nodos']} | conducciones: {stats['conducciones']} | origen: {self.network_shp_dir_path}"
        )
        self._refresh_status(
            extra=(
                f"[Nodos-Conducciones] BBDD: {schema} | INSERT nodos: {stats['nodos']} | "
                f"INSERT conducciones: {stats['conducciones']}"
            )
        )

    def generate_nodos_parcela_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return
        try:
            sql, missing_refcats_text, stats = build_nodos_parcela_update_sql(self.env, schema)
        except Exception as exc:
            messagebox.showerror("Error generando Nodos-Parcela", f"No se pudo generar SQL:\n{exc}")
            return

        self._set_text(self.nodos_parcela_update_text, sql)
        self._set_plain_text(self.nodos_parcela_faltantes_text, missing_refcats_text)
        self._nodos_parcela_result_label_var.set(
            f"BBDD: {schema} | nodos: {stats['total_nodos']} | con refcatParcela: {stats['nodos_con_refcat_parcela']} | "
            f"con parcela coincidente: {stats['nodos_con_match']} | refcats faltantes: {stats['refcats_faltantes']} | "
            f"UPDATE generados: {stats['updates']} | condición WHERE: {stats['key_column']}"
        )
        self._refresh_status(extra=f"Nodos-Parcela generado para {schema}: {stats['updates']} UPDATE(s)")

    def generate_nodos_parcela_spatial_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return
        try:
            sql, detail_text, stats = build_nodos_parcela_spatial_update_sql(self.env, schema)
        except Exception as exc:
            messagebox.showerror("Error resolviendo Nodos-Parcela por geometría", f"No se pudo generar SQL:\n{exc}")
            return

        self._set_text(self.nodos_parcela_update_text, sql)
        self._set_plain_text(self.nodos_parcela_faltantes_text, detail_text)
        self._nodos_parcela_result_label_var.set(
            f"BBDD: {schema} | nodos con refcatParcela NULL y geometría: {stats['target_nodes']} | "
            f"resueltos: {stats['matched_nodes']} | ambiguos: {stats['ambiguous_nodes']} | "
            f"sin coincidencia espacial: {stats['without_spatial_match']} | "
            f"UPDATE generados: {stats['updates']} | condición WHERE: {stats['key_column']}"
        )
        self._refresh_status(
            extra=f"Nodos-Parcela por geometría generado para {schema}: {stats['updates']} UPDATE(s)"
        )

    def generate_nodos_refcats_antiguos_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        mappings = parse_old_refcat_mappings(self.nodos_parcela_faltantes_text.get("1.0", tk.END))
        if mappings:
            try:
                sql, detail_text, stats = build_nodos_parcela_old_refcats_update_sql(
                    self.env,
                    schema,
                    mappings,
                )
            except Exception as exc:
                messagebox.showerror("Error generando Refcats antiguos", f"No se pudo generar SQL:\n{exc}")
                return

            self._set_text(self.nodos_parcela_update_text, sql)
            self._set_plain_text(self.nodos_parcela_faltantes_text, detail_text)
            self._nodos_parcela_result_label_var.set(
                f"BBDD: {schema} | mappings informados: {stats['mappings']} | "
                f"UPDATE generados: {stats['updates']} | refcatNuevo inválidos: {stats['invalid']}"
            )
            self._refcats_antiguos_counter_var.set(f"Refcats antiguos: {stats['mappings']}")
            self._refresh_status(extra=f"Refcats antiguos generado para {schema}: {stats['updates']} UPDATE(s)")
            return

        try:
            table_text, stats = fetch_nodos_parcela_old_refcats_text(self.env, schema)
        except Exception as exc:
            messagebox.showerror("Error consultando Refcats antiguos", f"No se pudo consultar:\n{exc}")
            return

        self._set_text(
            self.nodos_parcela_update_text,
            "-- Rellena la segunda columna refcatNuevo en el panel derecho y pulsa de nuevo 'Refcats antiguos'.",
        )
        self._set_plain_text(self.nodos_parcela_faltantes_text, table_text)
        self._nodos_parcela_result_label_var.set(
            f"BBDD: {schema} | refcatParcela antiguos pendientes: {stats['old_refcats']}"
        )
        self._refcats_antiguos_counter_var.set(f"Refcats antiguos: {stats['old_refcats']}")
        self._refresh_status(extra=f"Refcats antiguos listados para {schema}: {stats['old_refcats']}")

    def _build_sql_tab(
        self,
        parent: ttk.Frame,
        title_insert: str,
        title_update: str,
        title_delete: str,
    ) -> tuple[tk.Text, tk.Text, tk.Text]:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        parent.rowconfigure(2, weight=1)

        insert_text = self._make_panel(parent, 0, title_insert)
        update_text = self._make_panel(parent, 1, title_update)
        delete_text = self._make_panel(parent, 2, title_delete)
        return insert_text, update_text, delete_text

    def _build_sql_tab_split(
        self,
        parent: ttk.Frame,
        left_title_insert: str,
        left_title_update: str,
        left_title_delete: str,
        right_title_insert: str,
        right_title_update: str,
        right_title_delete: str,
    ) -> tuple[tk.Text, tk.Text, tk.Text, tk.Text, tk.Text, tk.Text]:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)

        split = ttk.Panedwindow(parent, orient="horizontal")
        split.grid(row=0, column=0, sticky="nsew")

        left = ttk.Frame(split, padding=0)
        right = ttk.Frame(split, padding=0)
        split.add(left, weight=1)
        split.add(right, weight=1)

        left_insert, left_update, left_delete = self._build_sql_tab(
            left,
            left_title_insert,
            left_title_update,
            left_title_delete,
        )
        right_insert, right_update, right_delete = self._build_sql_tab(
            right,
            right_title_insert,
            right_title_update,
            right_title_delete,
        )
        return left_insert, left_update, left_delete, right_insert, right_update, right_delete

    def _build_sql_tab_four(
        self,
        parent: ttk.Frame,
        title_top_left: str,
        title_bottom_left: str,
        title_top_right: str,
        title_bottom_right: str,
    ) -> tuple[tk.Text, tk.Text, tk.Text, tk.Text]:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)

        split = ttk.Panedwindow(parent, orient="horizontal")
        split.grid(row=0, column=0, sticky="nsew")

        left = ttk.Frame(split, padding=0)
        right = ttk.Frame(split, padding=0)
        split.add(left, weight=1)
        split.add(right, weight=1)

        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=1)
        left.rowconfigure(1, weight=1)
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)

        top_left_text = self._make_panel(left, 0, title_top_left)
        bottom_left_text = self._make_panel(left, 1, title_bottom_left)
        top_right_text = self._make_panel(right, 0, title_top_right)
        bottom_right_text = self._make_panel(right, 1, title_bottom_right)
        return top_left_text, bottom_left_text, top_right_text, bottom_right_text

    def _make_panel(self, parent: ttk.Frame, row: int, title: str) -> tk.Text:
        panel = ttk.LabelFrame(parent, text=title, padding=6)
        panel.grid(row=row, column=0, sticky="nsew", pady=(0, 8))
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(0, weight=1)

        txt = tk.Text(panel, wrap="none", font=("Menlo", 11))
        y_scroll = ttk.Scrollbar(panel, orient="vertical", command=txt.yview)
        x_scroll = ttk.Scrollbar(panel, orient="horizontal", command=txt.xview)
        txt.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        txt.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        self._sql_panels[txt] = panel
        self._sql_panel_titles[txt] = title
        self._sql_panel_source_counts[txt] = None
        self._sql_panel_source_labels[txt] = ("Excel", "SHP")
        self._refresh_panel_counter(txt)
        return txt

    def _make_plain_text_panel(self, parent: ttk.Frame, row: int, title: str) -> tk.Text:
        panel = ttk.LabelFrame(parent, text=title, padding=6)
        panel.grid(row=row, column=0, sticky="nsew", pady=(0, 8))
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(0, weight=1)

        txt = tk.Text(panel, wrap="none", font=("Menlo", 11))
        y_scroll = ttk.Scrollbar(panel, orient="vertical", command=txt.yview)
        x_scroll = ttk.Scrollbar(panel, orient="horizontal", command=txt.xview)
        txt.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        txt.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        return txt

    def _count_sql_statements(self, content: str) -> int:
        # Cada sentencia generada termina con ';'
        count = 0
        for part in content.split(";"):
            sql_lines = [
                line.strip()
                for line in part.splitlines()
                if line.strip() and not line.strip().startswith("--")
            ]
            if sql_lines:
                count += 1
        return count

    def _refresh_panel_counter(self, widget: tk.Text) -> None:
        panel = self._sql_panels.get(widget)
        base_title = self._sql_panel_titles.get(widget)
        if panel is None or base_title is None:
            return
        content = widget.get("1.0", tk.END)
        count = self._count_sql_statements(content)
        source_counts = self._sql_panel_source_counts.get(widget)
        source_suffix = ""
        if source_counts is not None:
            excel_count, shp_count = source_counts
            excel_label, shp_label = self._sql_panel_source_labels.get(widget, ("Excel", "SHP"))
            source_suffix = f" | {excel_label}: {excel_count} | {shp_label}: {shp_count}"
        panel.configure(text=f"{base_title} ({count}){source_suffix}")

    def _set_panel_source_counts(
        self,
        widget: tk.Text,
        *,
        excel_count: int | None = None,
        shp_count: int | None = None,
        excel_label: str = "Excel",
        shp_label: str = "SHP",
    ) -> None:
        if excel_count is None or shp_count is None:
            self._sql_panel_source_counts[widget] = None
        else:
            self._sql_panel_source_counts[widget] = (excel_count, shp_count)
            self._sql_panel_source_labels[widget] = (excel_label, shp_label)
        self._refresh_panel_counter(widget)

    def _set_cross_panel_source_counts(
        self,
        widget: tk.Text,
        *,
        excel_count: int,
        shp_count: int,
        excel_label: str = "Excel",
        shp_label: str = "SHP",
    ) -> None:
        if self._cross_origin_enabled():
            self._set_panel_source_counts(
                widget,
                excel_count=excel_count,
                shp_count=shp_count,
                excel_label=excel_label,
                shp_label=shp_label,
            )
        else:
            self._set_panel_source_counts(widget)

    def refresh_databases(self) -> None:
        try:
            databases = fetch_available_hidrasmart_databases(self.env)
        except Exception as exc:
            messagebox.showerror("Error de conexion", f"No se pudieron cargar las BBDD:\n{exc}")
            return

        self.db_combo["values"] = databases
        if databases:
            self.db_combo.current(0)

        self._set_missing_columns_label([])
        self._refresh_status(extra=f"BBDD detectadas: {len(databases)}")

    def _refresh_status(self, extra: str = "") -> None:
        if self._cross_origin_enabled():
            parcelas_status = "\n".join((self.shp_parcelas_status, self.excel_parcelas_status))
            poligonos_status = "\n".join((self.excel_poligonos_cultivo_status, self.shp_poligonos_cultivo_status))
        elif self._selected_geo_source() == GEO_SOURCE_SHP:
            parcelas_status = self.shp_parcelas_status
            poligonos_status = self.shp_poligonos_cultivo_status
        else:
            parcelas_status = self.excel_parcelas_status
            poligonos_status = self.excel_poligonos_cultivo_status

        lines = [
            f".env: {self.env_file}",
            f"Origen geográfico: {self._geo_source_label()}",
            (
                "INSERT mode: todos los registros del origen"
                if self.force_insert_all_var.get()
                else "INSERT mode: solo registros faltantes en BBDD"
            ),
            parcelas_status,
            self.excel_cliente_parcela_status,
            self.excel_poligono_cliente_status,
            poligonos_status,
            self.excel_aw_clientes_status,
            self.network_status,
        ]
        if extra:
            lines.append(extra)
        self.status_var.set("\n".join(lines))

    def _set_text(self, widget: tk.Text, content: str) -> None:
        widget.delete("1.0", tk.END)
        widget.insert("1.0", content)
        self._refresh_panel_counter(widget)

    def _set_plain_text(self, widget: tk.Text, content: str) -> None:
        widget.delete("1.0", tk.END)
        widget.insert("1.0", content)

    def _append_line(self, widget: tk.Text, line: str) -> None:
        if widget.get("1.0", tk.END).strip():
            widget.insert(tk.END, "\n")
        widget.insert(tk.END, line)
        self._refresh_panel_counter(widget)
        widget.see(tk.END)
        self.update_idletasks()

    def _log(self, text: str) -> None:
        print(f"[Excel2BBDD] {text}", flush=True)

    def _set_worker_running(self, running: bool) -> None:
        self._worker_running = running
        self.btn_consultar_faltantes.configure(state="disabled" if running else "normal")
        self.only_missing_cultivo_check.configure(state="disabled" if running else "normal")
        self.only_shp_geometry_poligonos_check.configure(state="disabled" if running else "normal")
        self.btn_excel_parcelas.configure(state="disabled" if running else "normal")
        self.btn_excel_clientes.configure(state="disabled" if running else "normal")
        self.btn_shp_folder.configure(state="disabled" if running else "normal")
        self.force_insert_all_check.configure(state="disabled" if running else "normal")
        self.cross_origin_check.configure(state="disabled" if running else "normal")
        self.only_particulares_check.configure(state="disabled" if running else "normal")
        self._refresh_geo_source_combo_state()
        self.btn_generar_geometrias.configure(state="disabled" if running else "normal")
        self.btn_buscador_shp.configure(state="disabled" if running else "normal")
        self.btn_buscador_buscar.configure(state="disabled" if running else "normal")
        self.btn_detectar_refcats_rep.configure(state="disabled" if running else "normal")
        self.btn_detectar_geom_duplicadas.configure(state="disabled" if running else "normal")
        if hasattr(self, "btn_completar_refcats_excel"):
            self.btn_completar_refcats_excel.configure(state="disabled" if running else "normal")
        if hasattr(self, "btn_borrar_refcats_excel"):
            self.btn_borrar_refcats_excel.configure(state="disabled" if running else "normal")
        if hasattr(self, "btn_generar_improductivos"):
            self.btn_generar_improductivos.configure(state="disabled" if running else "normal")
        if hasattr(self, "btn_generar_nodos_parcela"):
            self.btn_generar_nodos_parcela.configure(state="disabled" if running else "normal")
        if hasattr(self, "btn_generar_nodos_parcela_geom"):
            self.btn_generar_nodos_parcela_geom.configure(state="disabled" if running else "normal")
        if hasattr(self, "btn_refcats_antiguos"):
            self.btn_refcats_antiguos.configure(state="disabled" if running else "normal")
        if hasattr(self, "btn_generar_nodos_conducciones"):
            self.btn_generar_nodos_conducciones.configure(state="disabled" if running else "normal")
        if hasattr(self, "btn_network_shp_folder"):
            self.btn_network_shp_folder.configure(state="disabled" if running else "normal")

    def _selected_schema(self) -> str | None:
        schema = self.db_combo.get().strip()
        if not schema:
            messagebox.showwarning("Seleccion requerida", "Selecciona una base de datos en el combobox.")
            return None
        return schema

    def _insert_all_enabled(self) -> bool:
        return bool(self.force_insert_all_var.get())

    def _cross_origin_enabled(self) -> bool:
        return bool(self.cross_origin_var.get())

    def _only_particulares_enabled(self) -> bool:
        return bool(self.only_particulares_var.get())

    def _cross_parcelas_source_counts(
        self,
        refcats: Iterable[str],
        allowed_sectors: set[int],
    ) -> tuple[int, int]:
        shp_refcats = set(filter_parcela_rows_by_sectors(self.shp_parcelas_rows, allowed_sectors).keys())
        excel_refcats = set(filter_parcela_rows_by_sectors(self.excel_parcelas_rows, allowed_sectors).keys())
        excel_count = 0
        shp_count = 0
        for refcat in refcats:
            if refcat in shp_refcats:
                shp_count += 1
            elif refcat in excel_refcats:
                excel_count += 1
        return excel_count, shp_count

    def _cross_poligonos_source_counts(
        self,
        refcats: Iterable[str],
        source_rows: dict[str, PoligonoCultivoSourceRow],
    ) -> tuple[int, int]:
        refcat_list = list(refcats)
        excel_count = len(refcat_list)
        shp_count = sum(1 for refcat in refcat_list if source_rows.get(refcat) and source_rows[refcat].geometry_wkt)
        return excel_count, shp_count

    def _set_missing_columns_label(self, warnings: list[str]) -> None:
        if not warnings:
            self.missing_columns_var.set("Columnas faltantes en BBDD: ninguna")
            return
        self.missing_columns_var.set("Columnas faltantes en BBDD: " + " | ".join(warnings))

    def _build_missing_columns_warning(
        self,
        *,
        schema: str,
        table_name: str,
        available_columns: set[str] | None,
        expected_columns: list[str],
    ) -> str | None:
        if available_columns is None:
            return None
        missing = [col for col in expected_columns if not has_table_column(available_columns, col)]
        if not missing:
            return None
        return f"{schema}.{table_name}: {', '.join(missing)}"

    def generate_parcelas_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        source_rows_all = self._parcelas_source_rows()
        source_label = self._geo_source_label()

        if not source_rows_all:
            self._set_text(self.parcelas_insert_text, "")
            self._set_text(self.parcelas_update_text, "")
            self._set_text(self.parcelas_delete_text, "")
            self._set_cross_panel_source_counts(
                self.parcelas_insert_text,
                excel_count=0,
                shp_count=0,
                excel_label="Excel padres",
                shp_label="SHP parcelas",
            )
            self._set_cross_panel_source_counts(
                self.parcelas_update_text,
                excel_count=0,
                shp_count=0,
                excel_label="Excel padres",
                shp_label="SHP parcelas",
            )
            self._set_panel_source_counts(self.parcelas_delete_text)
            self._set_missing_columns_label([])
            self._refresh_status(
                extra=(
                    f"[Parcelas] BBDD: {schema} | sin refcat utilizables en {source_label} "
                    "para generar ge_parcelas."
                )
            )
            return

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            source_rows = filter_parcela_rows_by_sectors(source_rows_all, allowed_sectors)
            db_refcats = fetch_db_refcats_by_sectors(self.env, schema, allowed_sectors)
            used_ids = fetch_db_parcela_ids(self.env, schema)
            ge_parcelas_columns = fetch_schema_table_columns(self.env, schema, ["ge_parcelas"]).get(
                "ge_parcelas", set()
            )
        except Exception as exc:
            messagebox.showerror("Error de consulta", f"No se pudo preparar SQL de parcelas para {schema}:\n{exc}")
            return

        source_refcats = set(source_rows.keys())
        extra_excel_refcats = (
            set(source_rows.keys()) - set(filter_parcela_rows_by_sectors(self.shp_parcelas_rows, allowed_sectors).keys())
            if self._cross_origin_enabled()
            else set()
        )
        extra_excel_text = (
            f"padres extra Excel sin geometría: {len(extra_excel_refcats)} | "
            if self._cross_origin_enabled()
            else ""
        )
        missing_in_db = sorted(source_refcats - db_refcats)
        insert_target_refcats = (
            sorted(source_refcats) if self._insert_all_enabled() else missing_in_db
        )
        only_in_db = sorted(db_refcats - source_refcats)
        db_refcats_sorted = sorted(db_refcats)
        assigned_ids = allocate_free_ids(set(used_ids), len(insert_target_refcats))

        insert_sql = build_insert_parcelas_sql(
            schema,
            insert_target_refcats,
            source_rows,
            assigned_ids,
            table_columns=ge_parcelas_columns,
        )
        update_sql = build_update_parcelas_sql(
            schema,
            db_refcats_sorted,
            source_rows,
            allowed_sectors,
            table_columns=ge_parcelas_columns,
        )
        delete_sql = build_delete_parcelas_sql(
            schema,
            only_in_db,
            allowed_sectors,
            table_columns=ge_parcelas_columns,
        )

        self._set_text(self.parcelas_insert_text, insert_sql)
        self._set_text(self.parcelas_update_text, update_sql)
        self._set_text(self.parcelas_delete_text, delete_sql)
        insert_excel_count, insert_shp_count = self._cross_parcelas_source_counts(
            insert_target_refcats,
            allowed_sectors,
        )
        update_excel_count, update_shp_count = self._cross_parcelas_source_counts(
            sorted(db_refcats & source_refcats),
            allowed_sectors,
        )
        self._set_cross_panel_source_counts(
            self.parcelas_insert_text,
            excel_count=insert_excel_count,
            shp_count=insert_shp_count,
            excel_label="Excel padres",
            shp_label="SHP parcelas",
        )
        self._set_cross_panel_source_counts(
            self.parcelas_update_text,
            excel_count=update_excel_count,
            shp_count=update_shp_count,
            excel_label="Excel padres",
            shp_label="SHP parcelas",
        )
        self._set_panel_source_counts(self.parcelas_delete_text)
        self._set_missing_columns_label(
            [
                warning
                for warning in [
                    self._build_missing_columns_warning(
                        schema=schema,
                        table_name="ge_parcelas",
                        available_columns=ge_parcelas_columns,
                        expected_columns=[
                            "idParcela",
                            "refCat",
                            "provisional",
                            "sector",
                            "paraje",
                            "terminoMunicipal",
                            "dimension",
                            "fechaAlta",
                            "fechaBaja",
                            "poligono",
                            "parcela",
                            "geometrygood",
                        ],
                    )
                ]
                if warning
            ]
        )

        self._refresh_status(
            extra=(
                f"[Parcelas] BBDD: {schema} | sectores: {sorted(allowed_sectors)} | "
                f"{source_label} filtrado(refcat): {len(source_refcats)} | ge_parcelas(refcat): {len(db_refcats)} | "
                f"{extra_excel_text}"
                f"INSERT: {len(insert_target_refcats)} | UPDATE: {update_sql.count('UPDATE ')} | DELETE: {len(only_in_db)}"
            )
        )

    def generate_poligonos_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        if self.only_shp_geometry_poligonos_var.get():
            self._generate_poligonos_geometry_updates_from_shp(schema)
            return

        source_rows_all = self._poligonos_cultivo_source_rows()
        source_label = self._geo_source_label()

        if not source_rows_all:
            self._set_text(self.poligonos_insert_text, "")
            self._set_text(self.poligonos_update_text, "")
            self._set_text(self.poligonos_delete_text, "")
            self._set_text(self.parcela_poligono_insert_text, "")
            self._set_text(self.parcela_poligono_update_text, "")
            self._set_text(self.parcela_poligono_delete_text, "")
            self._set_cross_panel_source_counts(
                self.poligonos_insert_text,
                excel_count=0,
                shp_count=0,
                excel_label="Excel datos",
                shp_label="geometrías SHP",
            )
            self._set_cross_panel_source_counts(
                self.poligonos_update_text,
                excel_count=0,
                shp_count=0,
                excel_label="Excel datos",
                shp_label="geometrías SHP",
            )
            self._set_panel_source_counts(self.poligonos_delete_text)
            self._set_panel_source_counts(self.parcela_poligono_insert_text)
            self._set_panel_source_counts(self.parcela_poligono_update_text)
            self._set_panel_source_counts(self.parcela_poligono_delete_text)
            self._set_missing_columns_label([])
            self._refresh_status(
                extra=(
                    f"[Poligonos] BBDD: {schema} | sin refcat utilizables en "
                    f"{source_label} para generar ge_poligonoscultivo."
                )
            )
            return

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            source_rows = filter_poligonos_cultivo_by_sectors(
                source_rows_all, allowed_sectors
            )
            db_parent_refcats = fetch_db_refcats_by_sectors(self.env, schema, allowed_sectors)
            db_refcats = fetch_db_poligono_refcats(self.env, schema, allowed_sectors)
            db_parcela_poligono_keys_all = fetch_db_parcela_poligono_keys(self.env, schema)
            tables_columns = fetch_schema_table_columns(
                self.env,
                schema,
                ["ge_poligonoscultivo", "parcela_poligono"],
            )
            ge_poligonos_columns = tables_columns.get("ge_poligonoscultivo", set())
            parcela_poligono_columns = tables_columns.get("parcela_poligono", set())
        except Exception as exc:
            messagebox.showerror(
                "Error de consulta",
                f"No se pudo preparar SQL de ge_poligonoscultivo/parcela_poligono para {schema}:\n{exc}",
            )
            return

        if not source_rows:
            db_parcela_poligono_keys = {
                key for key in db_parcela_poligono_keys_all if key[0] in db_refcats
            }
            self._set_text(self.poligonos_insert_text, "")
            self._set_text(self.poligonos_update_text, "")
            self._set_text(
                self.poligonos_delete_text,
                build_delete_poligonos_sql(
                    schema,
                    sorted(db_refcats),
                    table_columns=ge_poligonos_columns,
                ),
            )
            self._set_text(self.parcela_poligono_insert_text, "")
            self._set_text(self.parcela_poligono_update_text, "")
            self._set_text(
                self.parcela_poligono_delete_text,
                build_delete_parcela_poligono_sql(
                    schema,
                    sorted(db_parcela_poligono_keys),
                    table_columns=parcela_poligono_columns,
                ),
            )
            self._set_cross_panel_source_counts(
                self.poligonos_insert_text,
                excel_count=0,
                shp_count=0,
                excel_label="Excel datos",
                shp_label="geometrías SHP",
            )
            self._set_cross_panel_source_counts(
                self.poligonos_update_text,
                excel_count=0,
                shp_count=0,
                excel_label="Excel datos",
                shp_label="geometrías SHP",
            )
            self._set_panel_source_counts(self.poligonos_delete_text)
            self._set_panel_source_counts(self.parcela_poligono_insert_text)
            self._set_panel_source_counts(self.parcela_poligono_update_text)
            self._set_panel_source_counts(self.parcela_poligono_delete_text)
            self._set_missing_columns_label(
                [
                    warning
                    for warning in [
                        self._build_missing_columns_warning(
                            schema=schema,
                            table_name="ge_poligonoscultivo",
                            available_columns=ge_poligonos_columns,
                            expected_columns=[
                                "refcatPoligono",
                                "fechaAlta",
                                "geometrygood",
                                "cultivoAprovechamiento",
                                "poligonoCat",
                                "fechaBaja",
                                "dimension",
                            ],
                        ),
                        self._build_missing_columns_warning(
                            schema=schema,
                            table_name="parcela_poligono",
                            available_columns=parcela_poligono_columns,
                            expected_columns=["refcatPoligono", "refcatParcela"],
                        )
                    ]
                    if warning
                ]
            )
            self._refresh_status(
                extra=(
                    f"[Poligonos] BBDD: {schema} | sectores: {sorted(allowed_sectors)} | "
                    f"sin refcat del origen {source_label} para esos sectores. "
                    f"DELETE parcela_poligono: {len(db_parcela_poligono_keys)}"
                )
            )
            return

        source_refcats = set(source_rows.keys())
        cross_geometry_found = sum(1 for row in source_rows.values() if row.geometry_wkt)
        cross_geometry_missing = len(source_rows) - cross_geometry_found
        cross_geometry_text = (
            f"geometría SHP: {cross_geometry_found} OK / {cross_geometry_missing} sin match | "
            if self._cross_origin_enabled()
            else ""
        )
        missing_in_db = sorted(source_refcats - db_refcats)
        insert_target_refcats = (
            sorted(source_refcats) if self._insert_all_enabled() else missing_in_db
        )
        only_in_db = sorted(db_refcats - source_refcats)
        common_refcats = sorted(db_refcats & source_refcats)
        expected_parcela_poligono_keys = {
            (row.refcat_poligono, row.parent_refcat)
            for row in source_rows.values()
            if row.parent_refcat in db_parent_refcats
        }
        db_parcela_poligono_keys = {
            key for key in db_parcela_poligono_keys_all if key[0] in db_refcats
        }
        missing_parcela_poligono = sorted(expected_parcela_poligono_keys - db_parcela_poligono_keys)
        only_in_db_parcela_poligono = sorted(db_parcela_poligono_keys - expected_parcela_poligono_keys)

        insert_sql = build_insert_poligonos_sql(
            schema,
            insert_target_refcats,
            source_rows,
            table_columns=ge_poligonos_columns,
        )
        update_sql = build_update_poligonos_sql(
            schema,
            common_refcats,
            source_rows,
            table_columns=ge_poligonos_columns,
        )
        delete_sql = build_delete_poligonos_sql(
            schema,
            only_in_db,
            table_columns=ge_poligonos_columns,
        )
        insert_parcela_poligono_sql = build_insert_parcela_poligono_sql(
            schema,
            missing_parcela_poligono,
            table_columns=parcela_poligono_columns,
        )
        delete_parcela_poligono_sql = build_delete_parcela_poligono_sql(
            schema,
            only_in_db_parcela_poligono,
            table_columns=parcela_poligono_columns,
        )

        self._set_text(self.poligonos_insert_text, insert_sql)
        self._set_text(self.poligonos_update_text, update_sql)
        self._set_text(self.poligonos_delete_text, delete_sql)
        self._set_text(self.parcela_poligono_insert_text, insert_parcela_poligono_sql)
        self._set_text(self.parcela_poligono_update_text, "")
        self._set_text(self.parcela_poligono_delete_text, delete_parcela_poligono_sql)
        insert_excel_count, insert_shp_count = self._cross_poligonos_source_counts(
            insert_target_refcats,
            source_rows,
        )
        update_excel_count, update_shp_count = self._cross_poligonos_source_counts(
            common_refcats,
            source_rows,
        )
        self._set_cross_panel_source_counts(
            self.poligonos_insert_text,
            excel_count=insert_excel_count,
            shp_count=insert_shp_count,
            excel_label="Excel datos",
            shp_label="geometrías SHP",
        )
        self._set_cross_panel_source_counts(
            self.poligonos_update_text,
            excel_count=update_excel_count,
            shp_count=update_shp_count,
            excel_label="Excel datos",
            shp_label="geometrías SHP",
        )
        self._set_panel_source_counts(self.poligonos_delete_text)
        self._set_panel_source_counts(self.parcela_poligono_insert_text)
        self._set_panel_source_counts(self.parcela_poligono_update_text)
        self._set_panel_source_counts(self.parcela_poligono_delete_text)

        self._set_missing_columns_label(
            [
                warning
                for warning in [
                    self._build_missing_columns_warning(
                        schema=schema,
                        table_name="ge_poligonoscultivo",
                        available_columns=ge_poligonos_columns,
                        expected_columns=[
                            "refcatPoligono",
                            "fechaAlta",
                            "geometrygood",
                            "cultivoAprovechamiento",
                            "poligonoCat",
                            "fechaBaja",
                            "dimension",
                        ],
                    ),
                    self._build_missing_columns_warning(
                        schema=schema,
                        table_name="parcela_poligono",
                        available_columns=parcela_poligono_columns,
                        expected_columns=["refcatPoligono", "refcatParcela"],
                    )
                ]
                if warning
            ]
        )

        self._refresh_status(
            extra=(
                f"[Poligonos] BBDD: {schema} | sectores: {sorted(allowed_sectors)} | "
                f"{source_label}(refcat): {len(source_refcats)} | "
                f"{cross_geometry_text}"
                f"ge_poligonoscultivo(refcatPoligono): {len(db_refcats)} | "
                f"INSERT: {len(insert_target_refcats)} | "
                f"UPDATE: {self._count_sql_statements(update_sql)} | "
                f"DELETE: {self._count_sql_statements(delete_sql)} | "
                f"parcela_poligono esperado: {len(expected_parcela_poligono_keys)} | "
                f"INSERT relación: {len(missing_parcela_poligono)} | "
                f"DELETE relación: {len(only_in_db_parcela_poligono)}"
            )
        )

    def _generate_poligonos_geometry_updates_from_shp(self, schema: str) -> None:
        shp_path = find_subparcelas_actualizadas_shp_file(self.shp_dir_path)
        if shp_path is None:
            folder = str(self.shp_dir_path) if self.shp_dir_path is not None else "sin carpeta SHP"
            self._set_text(self.poligonos_insert_text, "")
            self._set_text(self.poligonos_update_text, "")
            self._set_text(self.poligonos_delete_text, "")
            self._set_text(self.parcela_poligono_insert_text, "")
            self._set_text(self.parcela_poligono_update_text, "")
            self._set_text(self.parcela_poligono_delete_text, "")
            self._set_panel_source_counts(self.poligonos_insert_text)
            self._set_panel_source_counts(self.poligonos_update_text)
            self._set_panel_source_counts(self.poligonos_delete_text)
            self._set_panel_source_counts(self.parcela_poligono_insert_text)
            self._set_panel_source_counts(self.parcela_poligono_update_text)
            self._set_panel_source_counts(self.parcela_poligono_delete_text)
            messagebox.showwarning(
                "SHP no encontrado",
                f"No se encontro SHP de subparcelas_actualizadas en {folder}.",
            )
            return

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            shp_rows_all, _status = load_shp_poligonos_cultivo_rows_from_shp(shp_path, self.shp_parcelas_rows)
            shp_rows = filter_poligonos_cultivo_by_sectors(shp_rows_all, allowed_sectors)
            db_refcats = fetch_db_poligono_refcats(self.env, schema, allowed_sectors)
            ge_poligonos_columns = fetch_schema_table_columns(
                self.env,
                schema,
                ["ge_poligonoscultivo"],
            ).get("ge_poligonoscultivo", set())
        except Exception as exc:
            messagebox.showerror(
                "Error de consulta",
                f"No se pudo preparar UPDATE de geometrías para ge_poligonoscultivo en {schema}:\n{exc}",
            )
            return

        source_refcats = set(shp_rows.keys())
        common_refcats = sorted(source_refcats & db_refcats)
        update_sql = build_update_poligonos_geometry_sql(
            schema,
            common_refcats,
            shp_rows,
            table_columns=ge_poligonos_columns,
        )

        self._set_text(self.poligonos_insert_text, "")
        self._set_text(self.poligonos_update_text, update_sql)
        self._set_text(self.poligonos_delete_text, "")
        self._set_text(self.parcela_poligono_insert_text, "")
        self._set_text(self.parcela_poligono_update_text, "")
        self._set_text(self.parcela_poligono_delete_text, "")
        self._set_panel_source_counts(self.poligonos_insert_text)
        self._set_panel_source_counts(self.poligonos_update_text)
        self._set_panel_source_counts(self.poligonos_delete_text)
        self._set_panel_source_counts(self.parcela_poligono_insert_text)
        self._set_panel_source_counts(self.parcela_poligono_update_text)
        self._set_panel_source_counts(self.parcela_poligono_delete_text)
        self._set_missing_columns_label(
            [
                warning
                for warning in [
                    self._build_missing_columns_warning(
                        schema=schema,
                        table_name="ge_poligonoscultivo",
                        available_columns=ge_poligonos_columns,
                        expected_columns=["refcatPoligono", "geometrygood"],
                    )
                ]
                if warning
            ]
        )

        self._refresh_status(
            extra=(
                f"[Poligonos] BBDD: {schema} | modo: geometrías SHP ({shp_path.name}) | "
                f"sectores: {sorted(allowed_sectors)} | SHP(refcat): {len(source_refcats)} | "
                f"ge_poligonoscultivo(refcatPoligono): {len(db_refcats)} | "
                f"UPDATE geometrygood: {self._count_sql_statements(update_sql)}"
            )
        )

    def generate_improductivos_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        self._set_text(self.improductivos_poligono_cliente_delete_text, "")
        self._set_text(self.improductivos_parcela_cliente_delete_text, "")
        self._set_text(self.improductivos_parcela_poligono_delete_text, "")
        self._set_text(self.improductivos_ge_poligonos_delete_text, "")
        for widget in (
            self.improductivos_poligono_cliente_delete_text,
            self.improductivos_parcela_cliente_delete_text,
            self.improductivos_parcela_poligono_delete_text,
            self.improductivos_ge_poligonos_delete_text,
        ):
            self._set_panel_source_counts(widget)

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            tables_columns = fetch_schema_table_columns(
                self.env,
                schema,
                [
                    "ge_parcelas",
                    "ge_poligonoscultivo",
                    "poligono_cliente",
                    "parcela_cliente",
                    "parcela_poligono",
                ],
            )
            ge_parcelas_columns = tables_columns.get("ge_parcelas", set())
            ge_poligonos_columns = tables_columns.get("ge_poligonoscultivo", set())
            poligono_cliente_columns = tables_columns.get("poligono_cliente", set())
            parcela_cliente_columns = tables_columns.get("parcela_cliente", set())
            parcela_poligono_columns = tables_columns.get("parcela_poligono", set())
        except Exception as exc:
            messagebox.showerror(
                "Error de consulta",
                f"No se pudo preparar SQL de improductivos para {schema}:\n{exc}",
            )
            return

        warnings = [
            warning
            for warning in [
                self._build_missing_columns_warning(
                    schema=schema,
                    table_name="ge_parcelas",
                    available_columns=ge_parcelas_columns,
                    expected_columns=["refCat", "sector"],
                ),
                self._build_missing_columns_warning(
                    schema=schema,
                    table_name="ge_poligonoscultivo",
                    available_columns=ge_poligonos_columns,
                    expected_columns=["refcatPoligono", "cultivoAprovechamiento"],
                ),
                self._build_missing_columns_warning(
                    schema=schema,
                    table_name="poligono_cliente",
                    available_columns=poligono_cliente_columns,
                    expected_columns=["refcatPoligono", "idCliente"],
                ),
                self._build_missing_columns_warning(
                    schema=schema,
                    table_name="parcela_cliente",
                    available_columns=parcela_cliente_columns,
                    expected_columns=["refCat", "idCliente"],
                ),
                self._build_missing_columns_warning(
                    schema=schema,
                    table_name="parcela_poligono",
                    available_columns=parcela_poligono_columns,
                    expected_columns=["refcatPoligono", "refcatParcela"],
                ),
            ]
            if warning
        ]
        self._set_missing_columns_label(warnings)

        base_columns_ok = (
            has_table_column(ge_parcelas_columns, "refCat")
            and has_table_column(ge_parcelas_columns, "sector")
            and has_table_column(ge_poligonos_columns, "refcatPoligono")
            and has_table_column(ge_poligonos_columns, "cultivoAprovechamiento")
        )
        if not base_columns_ok:
            self._improductivos_result_label_var.set(
                "No se puede consultar IMPRODUCTIVO: faltan columnas base en ge_parcelas/ge_poligonoscultivo"
            )
            self._refresh_status(extra="[Improductivos] No se pudo generar SQL por columnas base faltantes.")
            return

        include_propietarios = has_table_column(
            poligono_cliente_columns, "refcatPoligono"
        ) and has_table_column(poligono_cliente_columns, "idCliente")
        include_parcela_poligono = has_table_column(
            parcela_poligono_columns, "refcatPoligono"
        ) and has_table_column(parcela_poligono_columns, "refcatParcela")

        try:
            rows_improductivos = fetch_db_improductivo_poligonos(
                self.env,
                schema,
                allowed_sectors,
                include_propietarios=include_propietarios,
                include_parcela_poligono=include_parcela_poligono,
                cultivo_filter="IMPRODUCTIVO",
            )
            rows_null = fetch_db_improductivo_poligonos(
                self.env,
                schema,
                allowed_sectors,
                include_propietarios=include_propietarios,
                include_parcela_poligono=include_parcela_poligono,
                cultivo_filter="NULL",
            )
        except Exception as exc:
            messagebox.showerror(
                "Error de consulta",
                f"No se pudieron consultar polígonos improductivos/null en {schema}:\n{exc}",
            )
            self._improductivos_result_label_var.set("Error consultando polígonos improductivos/null")
            return

        def collect_delete_targets(
            rows: list[dict[str, Any]],
        ) -> tuple[set[str], set[tuple[str, int]], set[tuple[str, int]], set[tuple[str, str]]]:
            refcats_poligono: set[str] = set()
            poligono_cliente_pairs: set[tuple[str, int]] = set()
            parcela_cliente_pairs: set[tuple[str, int]] = set()
            parcela_poligono_pairs: set[tuple[str, str]] = set()

            for row in rows:
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                refcat_padre = normalize_refcat(row.get("refCatPadre")) or parent_refcat_from_poligono(
                    refcat_poligono
                )
                if not refcat_poligono:
                    continue
                refcats_poligono.add(refcat_poligono)

                id_cliente = normalize_int(row.get("idCliente"))
                if id_cliente is not None and id_cliente > 0:
                    poligono_cliente_pairs.add((refcat_poligono, id_cliente))
                    if refcat_padre:
                        parcela_cliente_pairs.add((refcat_padre, id_cliente))

                refcat_parcela = normalize_refcat(row.get("refcatParcela"))
                if refcat_parcela:
                    parcela_poligono_pairs.add((refcat_poligono, refcat_parcela))

            return refcats_poligono, poligono_cliente_pairs, parcela_cliente_pairs, parcela_poligono_pairs

        (
            refcats_poligono_improductivos,
            poligono_cliente_pairs_improductivos,
            parcela_cliente_pairs_improductivos,
            parcela_poligono_pairs_improductivos,
        ) = collect_delete_targets(rows_improductivos)
        (
            refcats_poligono_null,
            poligono_cliente_pairs_null,
            parcela_cliente_pairs_null,
            parcela_poligono_pairs_null,
        ) = collect_delete_targets(rows_null)

        poligono_cliente_delete_sql = build_delete_poligono_cliente_sql(
            schema,
            sorted(poligono_cliente_pairs_improductivos),
            table_columns=poligono_cliente_columns,
        )
        parcela_cliente_delete_sql = build_delete_parcela_cliente_improductivo_sql(
            schema,
            sorted(parcela_cliente_pairs_improductivos),
            table_columns=parcela_cliente_columns,
        )
        parcela_poligono_delete_sql = build_delete_parcela_poligono_sql(
            schema,
            sorted(parcela_poligono_pairs_improductivos),
            table_columns=parcela_poligono_columns,
        )
        ge_poligonos_delete_sql = build_delete_poligonos_sql(
            schema,
            sorted(refcats_poligono_improductivos),
            table_columns=ge_poligonos_columns,
        )

        poligono_cliente_null_delete_sql = build_delete_poligono_cliente_sql(
            schema,
            sorted(poligono_cliente_pairs_null),
            table_columns=poligono_cliente_columns,
        )
        parcela_cliente_null_delete_sql = build_delete_parcela_cliente_cultivo_sql(
            schema,
            sorted(parcela_cliente_pairs_null),
            "pc_keep.cultivoAprovechamiento IS NOT NULL",
            table_columns=parcela_cliente_columns,
        )
        parcela_poligono_null_delete_sql = build_delete_parcela_poligono_sql(
            schema,
            sorted(parcela_poligono_pairs_null),
            table_columns=parcela_poligono_columns,
        )
        ge_poligonos_null_delete_sql = build_delete_poligonos_sql(
            schema,
            sorted(refcats_poligono_null),
            table_columns=ge_poligonos_columns,
        )

        def build_optional_sections(required_sql: str, optional_sql: str) -> str:
            return "\n\n".join(
                [
                    "-- cultivoAprovechamiento = 'IMPRODUCTIVO'",
                    required_sql.strip() or "-- Sin sentencias",
                    "-- OPCIONAL: cultivoAprovechamiento IS NULL",
                    optional_sql.strip() or "-- Sin sentencias",
                ]
            )

        self._set_text(
            self.improductivos_poligono_cliente_delete_text,
            build_optional_sections(poligono_cliente_delete_sql, poligono_cliente_null_delete_sql),
        )
        self._set_text(
            self.improductivos_parcela_cliente_delete_text,
            build_optional_sections(parcela_cliente_delete_sql, parcela_cliente_null_delete_sql),
        )
        self._set_text(
            self.improductivos_parcela_poligono_delete_text,
            build_optional_sections(parcela_poligono_delete_sql, parcela_poligono_null_delete_sql),
        )
        self._set_text(
            self.improductivos_ge_poligonos_delete_text,
            build_optional_sections(ge_poligonos_delete_sql, ge_poligonos_null_delete_sql),
        )

        sectors_display = ", ".join(str(sector) for sector in sorted(allowed_sectors))
        self._improductivos_result_label_var.set(
            f"Sectores: {sectors_display} | IMPRODUCTIVO: {len(refcats_poligono_improductivos)} polígono(s) | "
            f"OPCIONAL NULL: {len(refcats_poligono_null)} polígono(s)"
        )
        self._refresh_status(
            extra=(
                f"[Improductivos] BBDD: {schema} | sectores: {sectors_display} | "
                f"IMPRODUCTIVO ge_poligonoscultivo: {len(refcats_poligono_improductivos)} | "
                f"OPCIONAL NULL ge_poligonoscultivo: {len(refcats_poligono_null)} | "
                f"DELETE poligono_cliente: "
                f"{self._count_sql_statements(poligono_cliente_delete_sql)}/"
                f"{self._count_sql_statements(poligono_cliente_null_delete_sql)} opcional | "
                f"DELETE parcela_cliente: "
                f"{self._count_sql_statements(parcela_cliente_delete_sql)}/"
                f"{self._count_sql_statements(parcela_cliente_null_delete_sql)} opcional | "
                f"DELETE parcela_poligono: "
                f"{self._count_sql_statements(parcela_poligono_delete_sql)}/"
                f"{self._count_sql_statements(parcela_poligono_null_delete_sql)} opcional | "
                f"DELETE ge_poligonoscultivo: "
                f"{self._count_sql_statements(ge_poligonos_delete_sql)}/"
                f"{self._count_sql_statements(ge_poligonos_null_delete_sql)} opcional"
            )
        )

    def generate_all_sql(self) -> None:
        selected_tab = self.nametowidget(self.notebook.select())
        if selected_tab == self.parcelas_tab:
            self.generate_parcelas_sql()
        elif selected_tab == self.poligonos_tab:
            self.generate_poligonos_sql()
        elif selected_tab == self.improductivos_tab:
            self.generate_improductivos_sql()
        elif selected_tab == self.clientes_parcela_tab:
            self.generate_clientes_parcela_sql()
        elif selected_tab == self.clientes_tab:
            self.generate_clientes_sql()
        elif selected_tab == self.geometrias_tab:
            self._start_consultar_faltantes_geometrias()
        elif selected_tab == self.buscador_tab:
            messagebox.showinfo("Info", "La vista Buscador no genera SQL.")
        elif selected_tab == self.anomalias_tab:
            messagebox.showinfo("Info", "Usa los botones de la vista Anomalías para detectar problemas.")
        elif selected_tab == self.nodos_parcela_tab:
            self.generate_nodos_parcela_sql()
        elif selected_tab == self.nodos_conducciones_tab:
            self.generate_nodos_conducciones_sql()
        else:
            self.generate_parcelas_sql()
            self.generate_poligonos_sql()
            self.generate_clientes_parcela_sql()
            self.generate_clientes_sql()
            self._start_consultar_faltantes_geometrias()
# #endregion

# #region App Tkinter - Workers asincronos | Funcionalidad | Hilos de consulta Catastro en segundo plano
    def generate_clientes_parcela_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return
        only_particulares = self._only_particulares_enabled()
        has_excel_relaciones = bool(self.excel_poligono_cliente_details)

        if not has_excel_relaciones and not only_particulares:
            self._set_text(self.parcela_cliente_insert_text, "")
            self._set_text(self.parcela_cliente_update_text, "")
            self._set_text(self.parcela_cliente_delete_text, "")
            self._set_text(self.poligono_cliente_insert_text, "")
            self._set_text(self.poligono_cliente_update_text, "")
            self._set_text(self.poligono_cliente_delete_text, "")
            self._set_missing_columns_label([])
            self._refresh_status(
                extra=(
                    f"[clientes_parcela] BBDD: {schema} | sin relaciones utilizables en Excel para generar "
                    "parcela_cliente ni poligono_cliente."
                )
            )
            return

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            aw_schema, aw_client_rows = fetch_aw_clientes_rows(self.env)
            db_parcela_refcats = fetch_db_refcats_by_sectors(self.env, schema, allowed_sectors)
            db_relations = fetch_db_parcela_cliente_map(self.env, schema)
            db_relations_poligono = fetch_db_poligono_cliente_map(self.env, schema)
            db_poligono_refcats = fetch_db_poligono_refcats(self.env, schema, allowed_sectors)
            db_poligono_areas = fetch_db_poligono_areas(self.env, schema, allowed_sectors)
            schema_tables_columns = fetch_schema_table_columns(
                self.env,
                schema,
                ["parcela_cliente", "poligono_cliente"],
            )
            parcela_cliente_columns = schema_tables_columns.get("parcela_cliente", set())
            poligono_cliente_columns = schema_tables_columns.get("poligono_cliente", set())
        except Exception as exc:
            messagebox.showerror(
                "Error de consulta",
                f"No se pudo preparar SQL de parcela_cliente/poligono_cliente para {schema}:\n{exc}",
            )
            return

        aw_client_ids_all = set(aw_client_rows.keys())
        aw_client_ids_excluidos_no_particulares: set[int] = set()
        aw_client_ids = aw_client_ids_all
        if only_particulares:
            aw_client_ids = {client_id for client_id, row in aw_client_rows.items() if is_particular_cliente(row)}
            aw_client_ids_excluidos_no_particulares = aw_client_ids_all - aw_client_ids

        status_lines: list[str] = []

        def cliente_permitido(
            id_cliente: int,
            *,
            missing_set: set[int],
            excluded_set: set[int],
        ) -> bool:
            if only_particulares and id_cliente in aw_client_ids_excluidos_no_particulares:
                excluded_set.add(id_cliente)
                return False
            if id_cliente not in aw_client_ids:
                missing_set.add(id_cliente)
                return False
            return True

        db_poligono_refcats_by_parent: dict[str, set[str]] = defaultdict(set)
        for db_poligono_refcat in db_poligono_refcats:
            db_poligono_refcats_by_parent[parent_refcat_from_poligono(db_poligono_refcat)].add(
                db_poligono_refcat
            )

        poligono_owners: dict[str, int] = {}
        singleton_area_filtered = 0
        singleton_sin_match = 0
        poligonos_directos = 0
        poligonos_sin_excel = 0

        for parent_refcat, poligono_refcats in db_poligono_refcats_by_parent.items():
            if len(poligono_refcats) == 1:
                db_refcat = next(iter(poligono_refcats))
                db_area = db_poligono_areas.get(db_refcat)
                excel_rows = self.excel_poligono_cliente_details.get(parent_refcat, [])

                if not excel_rows:
                    poligonos_sin_excel += 1
                    continue

                if len(excel_rows) == 1:
                    _letter, id_cliente, _area = excel_rows[0]
                    poligono_owners[db_refcat] = id_cliente
                    continue

                area_matches: list[tuple[str, int]] = []
                for letter, id_cliente, area_ha in excel_rows:
                    if areas_similares(area_ha, db_area):
                        area_matches.append((letter, id_cliente))

                if area_matches:
                    if len(area_matches) < len(excel_rows):
                        singleton_area_filtered += 1
                    area_matches.sort(key=lambda x: x[0])
                    _selected_letter, selected_client = area_matches[-1]
                    poligono_owners[db_refcat] = selected_client
                else:
                    singleton_sin_match += 1
                    sorted_rows = sorted(excel_rows, key=lambda x: x[0])
                    _letter, fallback_client, _area = sorted_rows[-1]
                    poligono_owners[db_refcat] = fallback_client
            else:
                for db_refcat in poligono_refcats:
                    letra_db = normalize_subparcela(db_refcat[14:]) if len(db_refcat) > 14 else ""
                    if letra_db:
                        excel_rows_parent = self.excel_poligono_cliente_details.get(parent_refcat, [])
                        matched_client: int | None = None
                        for letter, id_cliente, _area in excel_rows_parent:
                            if letter == letra_db:
                                matched_client = id_cliente
                        if matched_client is not None:
                            poligono_owners[db_refcat] = matched_client
                            poligonos_directos += 1
                        else:
                            refcat_clients = self.excel_refcat_cliente_map.get(db_refcat, set())
                            if refcat_clients:
                                poligono_owners[db_refcat] = max(refcat_clients)
                                poligonos_directos += 1
                            else:
                                poligonos_sin_excel += 1
                    else:
                        poligonos_sin_excel += 1

        source_relations: dict[tuple[str, int], int | None] = {}
        source_relations_poligono: dict[tuple[str, int], int | None] = {}
        clientes_no_encontrados: set[int] = set()
        clientes_excluidos_no_particulares: set[int] = set()
        clientes_no_encontrados_poligono: set[int] = set()
        clientes_excluidos_no_particulares_poligono: set[int] = set()

        for db_refcat, id_cliente in poligono_owners.items():
            if cliente_permitido(
                id_cliente,
                missing_set=clientes_no_encontrados_poligono,
                excluded_set=clientes_excluidos_no_particulares_poligono,
            ):
                source_relations_poligono[(db_refcat, id_cliente)] = None

        parcela_owners: dict[str, set[int]] = {}
        for parent_refcat in db_parcela_refcats:
            poligono_refcats = db_poligono_refcats_by_parent.get(parent_refcat, set())
            owners: set[int] = set()
            for poligono_refcat in poligono_refcats:
                owner = poligono_owners.get(poligono_refcat)
                if owner is not None:
                    owners.add(owner)
            if owners:
                parcela_owners[parent_refcat] = owners

        for parent_refcat, owners in parcela_owners.items():
            for id_cliente in owners:
                if cliente_permitido(
                    id_cliente,
                    missing_set=clientes_no_encontrados,
                    excluded_set=clientes_excluidos_no_particulares,
                ):
                    source_relations[(parent_refcat, id_cliente)] = None

        source_keys = set(source_relations.keys())
        db_keys = set(db_relations.keys())
        db_keys_particulares = (
            {key for key in db_keys if key[1] in aw_client_ids} if only_particulares else db_keys
        )
        db_keys_no_particulares = db_keys - db_keys_particulares
        missing_in_db = sorted(source_keys - db_keys_particulares)
        insert_target_relations = (
            sorted(source_keys) if self._insert_all_enabled() else missing_in_db
        )
        if has_excel_relaciones:
            only_in_db = sorted((db_keys_particulares - source_keys) | db_keys_no_particulares)
        else:
            only_in_db = sorted(db_keys_no_particulares)
        source_keys_sorted = sorted(source_keys)

        insert_sql = build_insert_parcela_cliente_sql(
            schema,
            aw_schema,
            insert_target_relations,
            source_relations,
            table_columns=parcela_cliente_columns,
        )
        update_sql = build_update_parcela_cliente_sql(
            schema,
            source_keys_sorted,
            source_relations,
            table_columns=parcela_cliente_columns,
        )
        delete_sql = build_delete_parcela_cliente_sql(
            schema,
            only_in_db,
            table_columns=parcela_cliente_columns,
        )

        self._set_text(self.parcela_cliente_insert_text, insert_sql)
        self._set_text(self.parcela_cliente_update_text, update_sql)
        self._set_text(self.parcela_cliente_delete_text, delete_sql)

        status_lines.append(
            f"[clientes_parcela] BBDD: {schema} | aw_clientes: {aw_schema} ({len(aw_client_ids)} ids) | "
            f"ge_parcelas: {len(db_parcela_refcats)} refcats | "
            f"parcelas padre con propietarios: {len(parcela_owners)} | "
            f"relaciones(refCat,idCliente): {len(source_keys)} | parcela_cliente actual: {len(db_keys)} | "
            f"INSERT: {len(insert_target_relations)} | UPDATE: {len(source_keys_sorted)} | DELETE: {len(only_in_db)} | "
            f"idCliente inexistente en aw_clientes: {len(clientes_no_encontrados)}"
            + (
                f" | idCliente excluido por no particular: {len(clientes_excluidos_no_particulares)}"
                if only_particulares
                else ""
            )
            + (
                f" | relaciones DELETE por no particulares: {len(db_keys_no_particulares)} "
                f"(clientes excluidos: {len(aw_client_ids_excluidos_no_particulares)})"
                if only_particulares
                else ""
            )
        )

        source_keys_poligono = set(source_relations_poligono.keys())
        db_keys_poligono = set(db_relations_poligono.keys())
        db_keys_poligono_particulares = (
            {key for key in db_keys_poligono if key[1] in aw_client_ids}
            if only_particulares
            else db_keys_poligono
        )
        db_keys_poligono_no_particulares = db_keys_poligono - db_keys_poligono_particulares
        missing_in_db_poligono = sorted(source_keys_poligono - db_keys_poligono_particulares)
        insert_target_poligono_relations = (
            sorted(source_keys_poligono) if self._insert_all_enabled() else missing_in_db_poligono
        )
        if has_excel_relaciones:
            only_in_db_poligono = sorted(
                (db_keys_poligono_particulares - source_keys_poligono) | db_keys_poligono_no_particulares
            )
        else:
            only_in_db_poligono = sorted(db_keys_poligono_no_particulares)
        source_keys_poligono_sorted = sorted(source_keys_poligono)

        insert_sql_poligono = build_insert_poligono_cliente_sql(
            schema,
            aw_schema,
            insert_target_poligono_relations,
            source_relations_poligono,
            table_columns=poligono_cliente_columns,
        )
        update_sql_poligono = build_update_poligono_cliente_sql(
            schema,
            source_keys_poligono_sorted,
            source_relations_poligono,
            table_columns=poligono_cliente_columns,
        )
        delete_sql_poligono = build_delete_poligono_cliente_sql(
            schema,
            only_in_db_poligono,
            table_columns=poligono_cliente_columns,
        )

        self._set_text(self.poligono_cliente_insert_text, insert_sql_poligono)
        self._set_text(self.poligono_cliente_update_text, update_sql_poligono)
        self._set_text(self.poligono_cliente_delete_text, delete_sql_poligono)

        status_lines.append(
            f"[poligono_cliente] ge_poligonoscultivo: {len(db_poligono_refcats)} refcats | "
            f"polígonos con propietario asignado: {len(poligono_owners)} | "
            f"polígonos directos (con letra): {poligonos_directos} | "
            f"polígonos sin Excel: {poligonos_sin_excel} | "
            f"singleton filtrados por área: {singleton_area_filtered} | "
            f"singleton sin match área: {singleton_sin_match} | "
            f"relaciones(refcatPoligono,idCliente): {len(source_keys_poligono)} | "
            f"poligono_cliente actual: {len(db_keys_poligono)} | INSERT: {len(insert_target_poligono_relations)} | "
            f"UPDATE: {len(source_keys_poligono_sorted)} | DELETE: {len(only_in_db_poligono)} | "
            f"idCliente inexistente en aw_clientes: {len(clientes_no_encontrados_poligono)}"
            + (
                f" | idCliente excluido por no particular: {len(clientes_excluidos_no_particulares_poligono)}"
                if only_particulares
                else ""
            )
            + (
                f" | relaciones DELETE por no particulares: {len(db_keys_poligono_no_particulares)}"
                if only_particulares
                else ""
            )
        )

        self._set_missing_columns_label(
            [
                warning
                for warning in [
                    self._build_missing_columns_warning(
                        schema=schema,
                        table_name="parcela_cliente",
                        available_columns=parcela_cliente_columns,
                        expected_columns=["refCat", "idCliente", "porcentajePropiedad"],
                    ),
                    self._build_missing_columns_warning(
                        schema=schema,
                        table_name="poligono_cliente",
                        available_columns=poligono_cliente_columns,
                        expected_columns=["refcatPoligono", "idCliente", "porcentajePropiedad"],
                    ),
                ]
                if warning
            ]
        )
        self._refresh_status(extra="\n".join(status_lines))

    def generate_clientes_sql(self) -> None:
        only_particulares = self._only_particulares_enabled()
        if not self.excel_aw_clientes_map and not only_particulares:
            self._set_text(self.clientes_insert_text, "")
            self._set_text(self.clientes_update_text, "")
            self._set_text(self.clientes_delete_text, "")
            self._set_missing_columns_label([])
            self._refresh_status(
                extra="[clientes] Sin Excel utilizable para sincronizar aw_clientes."
            )
            return

        try:
            aw_schema, db_rows = fetch_aw_clientes_rows(self.env)
            aw_clientes_columns = fetch_schema_table_columns(
                self.env,
                aw_schema,
                ["aw_clientes"],
            ).get("aw_clientes", set())
            hidrasmart_schemas = fetch_available_hidrasmart_databases(self.env)
            hidrasmart_relation_columns: dict[str, dict[str, set[str]]] = {}
            for hidra_schema in hidrasmart_schemas:
                hidrasmart_relation_columns[hidra_schema] = fetch_schema_table_columns(
                    self.env,
                    hidra_schema,
                    ["parcela_cliente", "poligono_cliente"],
                )
        except Exception as exc:
            messagebox.showerror("Error de consulta", f"No se pudo preparar SQL de aw_clientes:\n{exc}")
            return

        source_rows = self.excel_aw_clientes_map
        db_rows_all = db_rows
        filtered_out_excel = 0
        filtered_out_db = 0
        forced_delete_non_particulares = 0
        if only_particulares:
            source_rows = {
                client_id: row
                for client_id, row in self.excel_aw_clientes_map.items()
                if is_particular_cliente(row)
            }
            db_rows = {
                client_id: row for client_id, row in db_rows_all.items() if is_particular_cliente(row)
            }
            db_non_particular_ids = {
                client_id
                for client_id, row in db_rows_all.items()
                if not is_particular_cliente(row)
            }
            filtered_out_excel = len(self.excel_aw_clientes_map) - len(source_rows)
            filtered_out_db = len(db_rows_all) - len(db_rows)
            forced_delete_non_particulares = len(db_non_particular_ids)
        else:
            db_non_particular_ids: set[int] = set()

        source_ids = set(source_rows.keys())
        db_ids = set(db_rows.keys())

        missing_in_db = sorted(source_ids - db_ids)
        insert_target_ids = sorted(source_ids) if self._insert_all_enabled() else missing_in_db
        common_ids = sorted(source_ids & db_ids)
        only_in_db_set = set(db_ids - source_ids)
        if only_particulares:
            only_in_db_set |= db_non_particular_ids
        only_in_db = sorted(only_in_db_set)

        insert_sql = build_insert_aw_clientes_sql(
            aw_schema,
            insert_target_ids,
            source_rows,
            table_columns=aw_clientes_columns,
        )
        update_sql = build_update_aw_clientes_sql(
            aw_schema,
            common_ids,
            source_rows,
            table_columns=aw_clientes_columns,
        )
        delete_relations_sql = build_delete_cliente_relations_sql_all_schemas(
            hidrasmart_schemas,
            only_in_db,
            schema_tables_columns=hidrasmart_relation_columns,
        )
        delete_aw_clientes_sql = build_delete_aw_clientes_sql(
            aw_schema,
            only_in_db,
            table_columns=aw_clientes_columns,
        )
        delete_sql = "\n".join(part for part in [delete_relations_sql, delete_aw_clientes_sql] if part)

        self._set_text(self.clientes_insert_text, insert_sql)
        self._set_text(self.clientes_update_text, update_sql)
        self._set_text(self.clientes_delete_text, delete_sql)
        self._set_missing_columns_label(
            [
                warning
                for warning in [
                    self._build_missing_columns_warning(
                        schema=aw_schema,
                        table_name="aw_clientes",
                        available_columns=aw_clientes_columns,
                        expected_columns=[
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
                        ],
                    )
                ]
                if warning
            ]
        )

        self._refresh_status(
            extra=(
                f"[clientes] aw_clientes: {aw_schema} | Excel: {len(source_ids)} | BBDD: {len(db_ids)} | "
                f"INSERT: {len(insert_target_ids)} | UPDATE: {len(common_ids)} | DELETE: {len(only_in_db)}"
                f" | esquemas hidrasmart revisados: {len(hidrasmart_schemas)}"
                + (
                    f" | Filtro solo particulares activo (excluidos Excel: {filtered_out_excel}, BBDD: {filtered_out_db}, "
                    f"DELETE forzados no particulares: {forced_delete_non_particulares})"
                    if only_particulares
                    else ""
                )
            )
        )

    def _on_tree_right_click(self, tree: ttk.Treeview, event) -> None:
        region = tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        column = tree.identify_column(event.x)
        item_id = tree.identify_row(event.y)
        if not item_id or not column:
            return
        column_idx = int(column.replace("#", "")) - 1
        values = tree.item(item_id, "values")
        if column_idx < len(values):
            value = str(values[column_idx])
            if not value:
                return
            menu = tk.Menu(tree, tearoff=0)
            menu.add_command(label=f"Copiar: {value[:50]}", command=lambda v=value: (self.clipboard_clear(), self.clipboard_append(v)))
            menu.post(event.x_root, event.y_root)

    def _copy_tree_cell_from_event(self, tree: ttk.Treeview, event) -> str | None:
        if tree.identify("region", event.x, event.y) != "cell":
            return None
        column = tree.identify_column(event.x)
        item_id = tree.identify_row(event.y)
        if not item_id or not column:
            return None
        column_idx = int(column.replace("#", "")) - 1
        values = tree.item(item_id, "values")
        if column_idx >= len(values):
            return None
        value = str(values[column_idx])
        self.clipboard_clear()
        self.clipboard_append(value)
        return "break"

    def _bind_tree_double_click(self, tree: ttk.Treeview) -> None:
        tree.bind("<Button-3>", lambda e: self._on_tree_right_click(tree, e))
        tree.bind("<Double-1>", lambda e: self._copy_tree_cell_from_event(tree, e))

    def _buscador_cargar_shp(self) -> None:
        if self._worker_running:
            return
        initial_dir = str(
            self._buscador_shp_path.parent
            if self._buscador_shp_path is not None
            else (self.shp_dir_path if self.shp_dir_path is not None else self.base_dir)
        )
        selected = filedialog.askopenfilename(
            title="Seleccionar shapefile (parcelas o poligonos de cultivo)",
            initialdir=initial_dir,
            filetypes=[("Shapefile", "*.shp"), ("Todos", "*.*")],
        )
        if not selected:
            return

        shp_path = Path(selected).resolve()
        try:
            import shapefile as _shapefile
        except ImportError as exc:
            messagebox.showerror("Dependencia faltante", f"No se pudo importar pyshp: {exc}")
            return

        try:
            encodings_to_try = [DEFAULT_SHP_ENCODING, "utf-8", "cp1252"]
            records: list[dict[str, Any]] = []
            field_names: list[str] = []
            last_error: Exception | None = None
            for encoding in encodings_to_try:
                try:
                    with _shapefile.Reader(str(shp_path), encoding=encoding) as reader:
                        field_names = [field[0] for field in reader.fields[1:]]
                        for record in reader.iterRecords():
                            values = list(record)
                            records.append(dict(zip(field_names, values, strict=False)))
                    last_error = None
                    break
                except UnicodeDecodeError as exc:
                    last_error = exc
                    continue
            if last_error is not None:
                raise last_error
        except Exception as exc:
            messagebox.showerror("Error leyendo SHP", f"No se pudo cargar {shp_path.name}:\n{exc}")
            return

        self._buscador_shp_path = shp_path
        self._buscador_shp_field_names = field_names
        self._buscador_shp_records = records
        self._buscador_shp_label_var.set(f"SHP cargado: {shp_path} ({len(records)} registros)")
        self._buscador_result_label_var.set("")

        for col in self._buscador_tree["columns"]:
            self._buscador_tree.heading(col, text="")
            self._buscador_tree.column(col, width=50)
        self._buscador_tree["columns"] = field_names
        for field in field_names:
            self._buscador_tree.heading(field, text=field)
            self._buscador_tree.column(field, anchor="w", width=140, minwidth=60)

        for item in self._buscador_tree.get_children():
            self._buscador_tree.delete(item)

        self._refresh_status(extra=f"Buscador: SHP cargado {shp_path.name} ({len(records)} registros)")

    def _buscador_buscar(self) -> None:
        if not self._buscador_shp_path or not self._buscador_shp_records:
            messagebox.showwarning("SHP no cargado", "Carga un shapefile antes de buscar.")
            return

        search_term = normalize_refcat(self._buscador_search_var.get())
        sector_filter = normalize_sector(self._buscador_sector_var.get())
        if not search_term and sector_filter is None:
            messagebox.showwarning("Busqueda vacia", "Introduce un REFCAT o sector para buscar.")
            return

        refcat_field = None
        for field in self._buscador_shp_field_names:
            if normalize_excel_header(field) in ("refcat", "referencia catastral", "refcatastral"):
                refcat_field = field
                break
        if refcat_field is None:
            for field in self._buscador_shp_field_names:
                if "refcat" in normalize_excel_header(field):
                    refcat_field = field
                    break

        sector_field = None
        if sector_filter is not None:
            sector_field = first_field_name(self._buscador_shp_field_names, ("sector",))

        for item in self._buscador_tree.get_children():
            self._buscador_tree.delete(item)

        matches = 0
        for record in self._buscador_shp_records:
            record_refcat = normalize_refcat(record.get(refcat_field, "")) if refcat_field else ""
            refcat_match = not search_term or search_term in record_refcat

            sector_match = True
            if sector_filter is not None and sector_field is not None:
                record_sector = normalize_sector(record.get(sector_field))
                sector_match = record_sector == sector_filter

            if refcat_match and sector_match:
                values = []
                for field in self._buscador_shp_field_names:
                    value = record.get(field, "")
                    values.append(clean_text(value) if value is not None else "")
                self._buscador_tree.insert("", "end", values=values)
                matches += 1

        filter_desc_parts = []
        if search_term:
            filter_desc_parts.append(f"REFCAT '{search_term}'")
        if sector_filter is not None:
            filter_desc_parts.append(f"sector {sector_filter}")
        filter_desc = " + ".join(filter_desc_parts)

        self._buscador_result_label_var.set(
            f"Resultados: {matches} registro(s) encontrado(s) para {filter_desc}"
        )

    def mostrar_anomalias(self) -> None:
        self.notebook.select(self.anomalias_tab)

    def borrar_refcats_excel(self) -> None:
        for widget in self.anomalias_tab.winfo_children():
            widget.destroy()

        anomalias_btn_frame = ttk.Frame(self.anomalias_tab)
        anomalias_btn_frame.grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.btn_detectar_refcats_rep = ttk.Button(
            anomalias_btn_frame,
            text="Detectar refcats repetidos",
            command=self.detectar_refcats_repetidos,
        )
        self.btn_detectar_refcats_rep.grid(row=0, column=0, sticky="w")

        self.btn_detectar_geom_duplicadas = ttk.Button(
            anomalias_btn_frame,
            text="Detectar geometrías duplicadas",
            command=self.detectar_geometrias_duplicadas,
        )
        self.btn_detectar_geom_duplicadas.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.btn_completar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Completar REFCAT Excel",
            command=self.completar_refcats_excel_desde_bbdd,
        )
        self.btn_completar_refcats_excel.grid(row=0, column=2, sticky="w", padx=(8, 0))

        self.btn_borrar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Borrar REFCAT Excel",
            command=self.borrar_refcats_excel,
        )
        self.btn_borrar_refcats_excel.grid(row=0, column=3, sticky="w", padx=(8, 0))

        self.btn_parcelas_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Parcelas sin propietario",
            command=self.detectar_parcelas_sin_propietario,
        )
        self.btn_parcelas_sin_propietario.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self.btn_poligonos_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Polígonos sin propietario",
            command=self.detectar_poligonos_sin_propietario,
        )
        self.btn_poligonos_sin_propietario.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self.btn_propietarios_de_mas = ttk.Button(
            anomalias_btn_frame,
            text="Propietarios de más",
            command=self.detectar_propietarios_de_mas,
        )
        self.btn_propietarios_de_mas.grid(row=0, column=6, sticky="w", padx=(8, 0))

        self._anomalias_result_label_var = tk.StringVar(value="Borrando columna refcat...")
        ttk.Label(self.anomalias_tab, textvariable=self._anomalias_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )

        self.anomalias_tab.columnconfigure(0, weight=1)
        self.anomalias_tab.rowconfigure(2, weight=1)

        anomalias_text_frame = ttk.Frame(self.anomalias_tab)
        anomalias_text_frame.grid(row=2, column=0, sticky="nsew")
        anomalias_text_frame.columnconfigure(0, weight=1)
        anomalias_text_frame.rowconfigure(0, weight=1)

        self._anomalias_text = tk.Text(anomalias_text_frame, wrap="none", font=("Menlo", 11))
        anomalias_y_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="vertical", command=self._anomalias_text.yview
        )
        anomalias_x_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="horizontal", command=self._anomalias_text.xview
        )
        self._anomalias_text.configure(
            yscrollcommand=anomalias_y_scroll.set, xscrollcommand=anomalias_x_scroll.set
        )
        self._anomalias_text.grid(row=0, column=0, sticky="nsew")
        anomalias_y_scroll.grid(row=0, column=1, sticky="ns")
        anomalias_x_scroll.grid(row=1, column=0, sticky="ew")
        self.update_idletasks()

        try:
            stats = delete_excel_refcat_column(self.excel_relaciones_path)
            self._reload_excel_parcelas_sources(self.excel_relaciones_path)
        except Exception as exc:
            messagebox.showerror("Error borrando refcat", f"No se pudo borrar la columna refcat:\n{exc}")
            self._anomalias_result_label_var.set("Error borrando refcat")
            self._anomalias_text.delete("1.0", tk.END)
            self._anomalias_text.insert(tk.END, traceback.format_exc())
            return

        self._anomalias_text.delete("1.0", tk.END)
        self._anomalias_text.insert(tk.END, "=== Borrar columna REFCAT Excel ===\n")
        self._anomalias_text.insert(tk.END, f"Excel: {self.excel_relaciones_path}\n")
        self._anomalias_text.insert(tk.END, f"Filas Excel revisadas: {stats['rows_total']}\n")
        if stats["deleted"]:
            self._anomalias_text.insert(tk.END, "Columna refcat borrada: sí\n")
            self._anomalias_text.insert(tk.END, f"Backup: {stats['backup_path']}\n")
            self._anomalias_result_label_var.set("Columna refcat borrada del Excel")
            self._refresh_status(extra="[Anomalías] Columna refcat borrada del Excel.")
        else:
            self._anomalias_text.insert(tk.END, "Columna refcat borrada: no existía\n")
            self._anomalias_result_label_var.set("El Excel no tenía columna refcat")
            self._refresh_status(extra="[Anomalías] El Excel no tenía columna refcat para borrar.")

    def completar_refcats_excel_desde_bbdd(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        for widget in self.anomalias_tab.winfo_children():
            widget.destroy()

        anomalias_btn_frame = ttk.Frame(self.anomalias_tab)
        anomalias_btn_frame.grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.btn_detectar_refcats_rep = ttk.Button(
            anomalias_btn_frame,
            text="Detectar refcats repetidos",
            command=self.detectar_refcats_repetidos,
        )
        self.btn_detectar_refcats_rep.grid(row=0, column=0, sticky="w")

        self.btn_detectar_geom_duplicadas = ttk.Button(
            anomalias_btn_frame,
            text="Detectar geometrías duplicadas",
            command=self.detectar_geometrias_duplicadas,
        )
        self.btn_detectar_geom_duplicadas.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.btn_completar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Completar REFCAT Excel",
            command=self.completar_refcats_excel_desde_bbdd,
        )
        self.btn_completar_refcats_excel.grid(row=0, column=2, sticky="w", padx=(8, 0))

        self.btn_borrar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Borrar REFCAT Excel",
            command=self.borrar_refcats_excel,
        )
        self.btn_borrar_refcats_excel.grid(row=0, column=3, sticky="w", padx=(8, 0))

        self.btn_parcelas_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Parcelas sin propietario",
            command=self.detectar_parcelas_sin_propietario,
        )
        self.btn_parcelas_sin_propietario.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self.btn_poligonos_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Polígonos sin propietario",
            command=self.detectar_poligonos_sin_propietario,
        )
        self.btn_poligonos_sin_propietario.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self.btn_propietarios_de_mas = ttk.Button(
            anomalias_btn_frame,
            text="Propietarios de más",
            command=self.detectar_propietarios_de_mas,
        )
        self.btn_propietarios_de_mas.grid(row=0, column=6, sticky="w", padx=(8, 0))

        self._anomalias_result_label_var = tk.StringVar(value="Completando refcats desde BBDD...")
        ttk.Label(self.anomalias_tab, textvariable=self._anomalias_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )

        self.anomalias_tab.columnconfigure(0, weight=1)
        self.anomalias_tab.rowconfigure(2, weight=1)

        anomalias_text_frame = ttk.Frame(self.anomalias_tab)
        anomalias_text_frame.grid(row=2, column=0, sticky="nsew")
        anomalias_text_frame.columnconfigure(0, weight=1)
        anomalias_text_frame.rowconfigure(0, weight=1)

        self._anomalias_text = tk.Text(anomalias_text_frame, wrap="none", font=("Menlo", 11))
        anomalias_y_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="vertical", command=self._anomalias_text.yview
        )
        anomalias_x_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="horizontal", command=self._anomalias_text.xview
        )
        self._anomalias_text.configure(
            yscrollcommand=anomalias_y_scroll.set, xscrollcommand=anomalias_x_scroll.set
        )
        self._anomalias_text.grid(row=0, column=0, sticky="nsew")
        anomalias_y_scroll.grid(row=0, column=1, sticky="ns")
        anomalias_x_scroll.grid(row=1, column=0, sticky="ew")

        self.update_idletasks()

        try:
            stats, detail_lines = complete_excel_refcats_from_db(self.excel_relaciones_path, self.env, schema)
            self._reload_excel_parcelas_sources(self.excel_relaciones_path)
        except Exception as exc:
            messagebox.showerror("Error completando refcats", f"No se pudo completar la columna refcat:\n{exc}")
            self._anomalias_result_label_var.set("Error completando refcats")
            self._anomalias_text.delete("1.0", tk.END)
            self._anomalias_text.insert(tk.END, traceback.format_exc())
            return

        self._anomalias_text.delete("1.0", tk.END)
        self._anomalias_text.insert(tk.END, "=== Completar REFCAT Excel desde BBDD ===\n")
        self._anomalias_text.insert(tk.END, f"Excel: {self.excel_relaciones_path}\n")
        self._anomalias_text.insert(tk.END, f"BBDD: {stats['schema']}\n")
        self._anomalias_text.insert(tk.END, f"Sectores permitidos: {stats['allowed_sectors']}\n")
        self._anomalias_text.insert(tk.END, f"Backup: {stats['backup_path']}\n\n")
        self._anomalias_text.insert(tk.END, f"Claves BBDD por sector/polígono/parcela: {stats['db_parent_keys']}\n")
        self._anomalias_text.insert(tk.END, f"Filas Excel revisadas: {stats['rows_total']}\n")
        self._anomalias_text.insert(tk.END, f"Columna refcat creada: {'sí' if stats['refcat_column_created'] else 'no'}\n")
        self._anomalias_text.insert(tk.END, f"Filas actualizadas: {stats['updated']}\n")
        self._anomalias_text.insert(tk.END, f"Filas ya correctas: {stats['unchanged']}\n")
        self._anomalias_text.insert(tk.END, f"Refcats existentes sobrescritos: {stats['overwritten']}\n")
        self._anomalias_text.insert(tk.END, f"Filas ignoradas por sector: {stats['ignored_sector']}\n")
        self._anomalias_text.insert(tk.END, f"Filas con datos mínimos incompletos: {stats['missing_required']}\n")
        self._anomalias_text.insert(tk.END, f"Filas sin subparcela/letra: {stats['missing_subparcela']}\n")
        self._anomalias_text.insert(tk.END, f"Filas sin coincidencia: {stats['without_match']}\n")
        self._anomalias_text.insert(tk.END, f"Filas ambiguas: {stats['ambiguous']}\n")

        if detail_lines:
            self._anomalias_text.insert(tk.END, "\n=== Detalle (máximo 250 líneas) ===\n")
            self._anomalias_text.insert(tk.END, "\n".join(detail_lines))

        self._anomalias_result_label_var.set(
            f"REFCAT Excel: {stats['updated']} actualizada(s), "
            f"{stats['without_match']} sin coincidencia, {stats['ambiguous']} ambigua(s)"
        )
        self._refresh_status(
            extra=(
                f"[Anomalías] REFCAT Excel completado desde {schema}. "
                f"Actualizadas: {stats['updated']} | sin coincidencia: {stats['without_match']} | "
                f"ambiguas: {stats['ambiguous']}"
            )
        )

    def detectar_refcats_repetidos(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        self._anomalias_result_label_var.set("Consultando base de datos...")
        self.update_idletasks()

        for widget in self.anomalias_tab.winfo_children():
            widget.destroy()

        anomalias_btn_frame = ttk.Frame(self.anomalias_tab)
        anomalias_btn_frame.grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.btn_detectar_refcats_rep = ttk.Button(
            anomalias_btn_frame,
            text="Detectar refcats repetidos",
            command=self.detectar_refcats_repetidos,
        )
        self.btn_detectar_refcats_rep.grid(row=0, column=0, sticky="w")

        self.btn_detectar_geom_duplicadas = ttk.Button(
            anomalias_btn_frame,
            text="Detectar geometrías duplicadas",
            command=self.detectar_geometrias_duplicadas,
        )
        self.btn_detectar_geom_duplicadas.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.btn_completar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Completar REFCAT Excel",
            command=self.completar_refcats_excel_desde_bbdd,
        )
        self.btn_completar_refcats_excel.grid(row=0, column=2, sticky="w", padx=(8, 0))

        self.btn_borrar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Borrar REFCAT Excel",
            command=self.borrar_refcats_excel,
        )
        self.btn_borrar_refcats_excel.grid(row=0, column=3, sticky="w", padx=(8, 0))

        self.btn_parcelas_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Parcelas sin propietario",
            command=self.detectar_parcelas_sin_propietario,
        )
        self.btn_parcelas_sin_propietario.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self.btn_poligonos_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Polígonos sin propietario",
            command=self.detectar_poligonos_sin_propietario,
        )
        self.btn_poligonos_sin_propietario.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self.btn_propietarios_de_mas = ttk.Button(
            anomalias_btn_frame,
            text="Propietarios de más",
            command=self.detectar_propietarios_de_mas,
        )
        self.btn_propietarios_de_mas.grid(row=0, column=6, sticky="w", padx=(8, 0))

        self._anomalias_result_label_var = tk.StringVar(value="")
        ttk.Label(self.anomalias_tab, textvariable=self._anomalias_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )

        self.anomalias_tab.columnconfigure(0, weight=1)
        self.anomalias_tab.rowconfigure(2, weight=1)

        anomalias_text_frame = ttk.Frame(self.anomalias_tab)
        anomalias_text_frame.grid(row=2, column=0, sticky="nsew")
        anomalias_text_frame.columnconfigure(0, weight=1)
        anomalias_text_frame.rowconfigure(0, weight=1)

        self._anomalias_text = tk.Text(anomalias_text_frame, wrap="none", font=("Menlo", 11))
        anomalias_y_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="vertical", command=self._anomalias_text.yview
        )
        anomalias_x_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="horizontal", command=self._anomalias_text.xview
        )
        self._anomalias_text.configure(
            yscrollcommand=anomalias_y_scroll.set, xscrollcommand=anomalias_x_scroll.set
        )
        self._anomalias_text.grid(row=0, column=0, sticky="nsew")
        anomalias_y_scroll.grid(row=0, column=1, sticky="ns")
        anomalias_x_scroll.grid(row=1, column=0, sticky="ew")

        self._anomalias_text.delete("1.0", tk.END)

        try:
            conn, temp_pem = connect_mysql(self.env, database=schema)
        except Exception as exc:
            messagebox.showerror("Error de conexion", f"No se pudo conectar a {schema}:\n{exc}")
            self._anomalias_result_label_var.set("Error de conexion")
            return

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))

            refcats_parcelas: dict[str, int] = {}
            refcats_poligonos: dict[str, int] = {}

            with conn.cursor() as cursor:
                cursor.execute(
                    f"""
                    SELECT refCat, COUNT(*) as cnt
                    FROM ge_parcelas
                    WHERE sector IN ({sector_values})
                    GROUP BY refCat
                    HAVING cnt > 1
                    """
                )
                for row in cursor.fetchall():
                    refcat = normalize_refcat(row.get("refCat"))
                    if refcat:
                        refcats_parcelas[refcat] = int(row.get("cnt", 0))

            with conn.cursor() as cursor:
                cursor.execute(
                    f"""
                    SELECT pc.refcatPoligono, COUNT(*) as cnt
                    FROM ge_poligonoscultivo pc
                    INNER JOIN ge_parcelas p ON LEFT(pc.refcatPoligono, 14) = p.refCat
                    WHERE p.sector IN ({sector_values})
                    GROUP BY pc.refcatPoligono
                    HAVING cnt > 1
                    """
                )
                for row in cursor.fetchall():
                    refcat = normalize_refcat(row.get("refcatPoligono"))
                    if refcat:
                        refcats_poligonos[refcat] = int(row.get("cnt", 0))

            sectors_display = ", ".join(str(s) for s in sorted(allowed_sectors))
            self._anomalias_text.insert(tk.END, f"Sectores filtrados: {sectors_display}\n\n")
            self._anomalias_text.insert(tk.END, "=== ge_parcelas ===\n")
            if refcats_parcelas:
                for refcat in sorted(refcats_parcelas.keys()):
                    self._anomalias_text.insert(tk.END, f"{refcat}\t{refcats_parcelas[refcat]}\n")
            else:
                self._anomalias_text.insert(tk.END, "(sin refcats repetidos)\n")

            self._anomalias_text.insert(tk.END, "\n=== ge_poligonoscultivo ===\n")
            if refcats_poligonos:
                for refcat in sorted(refcats_poligonos.keys()):
                    self._anomalias_text.insert(tk.END, f"{refcat}\t{refcats_poligonos[refcat]}\n")
            else:
                self._anomalias_text.insert(tk.END, "(sin refcats repetidos)\n")

            total_parcelas = len(refcats_parcelas)
            total_poligonos = len(refcats_poligonos)
            sectors_display = ", ".join(str(s) for s in sorted(allowed_sectors))
            self._anomalias_result_label_var.set(
                f"Sectores: {sectors_display} | "
                f"ge_parcelas: {total_parcelas} refcat(s) repetido(s) | "
                f"ge_poligonoscultivo: {total_poligonos} refcat(s) repetido(s)"
            )

        except Exception as exc:
            messagebox.showerror("Error de consulta", f"No se pudieron detectar refcats repetidos:\n{exc}")
            self._anomalias_result_label_var.set("Error en la consulta")
        finally:
            conn.close()
            if temp_pem and Path(temp_pem).exists():
                Path(temp_pem).unlink()

    def detectar_geometrias_duplicadas(self) -> None:
        for widget in self.anomalias_tab.winfo_children():
            widget.destroy()

        anomalias_btn_frame = ttk.Frame(self.anomalias_tab)
        anomalias_btn_frame.grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.btn_detectar_refcats_rep = ttk.Button(
            anomalias_btn_frame,
            text="Detectar refcats repetidos",
            command=self.detectar_refcats_repetidos,
        )
        self.btn_detectar_refcats_rep.grid(row=0, column=0, sticky="w")

        self.btn_detectar_geom_duplicadas = ttk.Button(
            anomalias_btn_frame,
            text="Detectar geometrías duplicadas",
            command=self.detectar_geometrias_duplicadas,
        )
        self.btn_detectar_geom_duplicadas.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.btn_completar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Completar REFCAT Excel",
            command=self.completar_refcats_excel_desde_bbdd,
        )
        self.btn_completar_refcats_excel.grid(row=0, column=2, sticky="w", padx=(8, 0))

        self.btn_borrar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Borrar REFCAT Excel",
            command=self.borrar_refcats_excel,
        )
        self.btn_borrar_refcats_excel.grid(row=0, column=3, sticky="w", padx=(8, 0))

        self.btn_parcelas_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Parcelas sin propietario",
            command=self.detectar_parcelas_sin_propietario,
        )
        self.btn_parcelas_sin_propietario.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self.btn_poligonos_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Polígonos sin propietario",
            command=self.detectar_poligonos_sin_propietario,
        )
        self.btn_poligonos_sin_propietario.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self.btn_propietarios_de_mas = ttk.Button(
            anomalias_btn_frame,
            text="Propietarios de más",
            command=self.detectar_propietarios_de_mas,
        )
        self.btn_propietarios_de_mas.grid(row=0, column=6, sticky="w", padx=(8, 0))

        self._anomalias_result_label_var = tk.StringVar(value="")
        ttk.Label(self.anomalias_tab, textvariable=self._anomalias_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )

        self.anomalias_tab.columnconfigure(0, weight=1)
        self.anomalias_tab.rowconfigure(2, weight=1)

        split_frame = ttk.Frame(self.anomalias_tab)
        split_frame.grid(row=2, column=0, sticky="nsew")
        split_frame.columnconfigure(0, weight=1)
        split_frame.columnconfigure(1, weight=1)
        split_frame.rowconfigure(0, weight=1)

        left_frame = ttk.LabelFrame(split_frame, text="Refcats duplicados (misma base, diferente letra / área similar)", padding=6)
        left_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        left_frame.columnconfigure(0, weight=1)
        left_frame.rowconfigure(0, weight=1)

        self._anomalias_text = tk.Text(left_frame, wrap="none", font=("Menlo", 11))
        left_y_scroll = ttk.Scrollbar(left_frame, orient="vertical", command=self._anomalias_text.yview)
        left_x_scroll = ttk.Scrollbar(left_frame, orient="horizontal", command=self._anomalias_text.xview)
        self._anomalias_text.configure(
            yscrollcommand=left_y_scroll.set, xscrollcommand=left_x_scroll.set
        )
        self._anomalias_text.grid(row=0, column=0, sticky="nsew")
        left_y_scroll.grid(row=0, column=1, sticky="ns")
        left_x_scroll.grid(row=1, column=0, sticky="ew")

        right_frame = ttk.LabelFrame(split_frame, text="DELETE para duplicados (mantiene última letra)", padding=6)
        right_frame.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        right_frame.columnconfigure(0, weight=1)
        right_frame.rowconfigure(0, weight=1)

        self._anomalias_delete_text = tk.Text(right_frame, wrap="none", font=("Menlo", 11))
        right_y_scroll = ttk.Scrollbar(right_frame, orient="vertical", command=self._anomalias_delete_text.yview)
        right_x_scroll = ttk.Scrollbar(right_frame, orient="horizontal", command=self._anomalias_delete_text.xview)
        self._anomalias_delete_text.configure(
            yscrollcommand=right_y_scroll.set, xscrollcommand=right_x_scroll.set
        )
        self._anomalias_delete_text.grid(row=0, column=0, sticky="nsew")
        right_y_scroll.grid(row=0, column=1, sticky="ns")
        right_x_scroll.grid(row=1, column=0, sticky="ew")

        self._anomalias_text.delete("1.0", tk.END)
        self._anomalias_delete_text.delete("1.0", tk.END)

        schema = self._selected_schema() or "schema"

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)

            refcats_por_padre_parcelas: dict[str, list[tuple[str, float | None]]] = {}
            for refcat, row in self.excel_parcelas_rows.items():
                if row.sector_num not in allowed_sectors:
                    continue
                parent = refcat[:14] if len(refcat) >= 14 else refcat
                if parent not in refcats_por_padre_parcelas:
                    refcats_por_padre_parcelas[parent] = []
                refcats_por_padre_parcelas[parent].append((refcat, row.area))

            refcats_por_padre_poligonos: dict[str, list[tuple[str, float | None]]] = {}
            for refcat, row in self.excel_poligonos_cultivo_rows.items():
                if row.sector_num not in allowed_sectors:
                    continue
                parent = refcat[:14] if len(refcat) >= 14 else refcat
                if parent not in refcats_por_padre_poligonos:
                    refcats_por_padre_poligonos[parent] = []
                refcats_por_padre_poligonos[parent].append((refcat, row.dimension_ha))

            def detectar_duplicados(
                refcats_por_padre: dict[str, list[tuple[str, float | None]]],
                nombre_tabla: str,
                campo_refcat: str,
            ) -> tuple[list[tuple[str, list[tuple[str, float | None]]]], list[str]]:
                grupos_duplicados: list[tuple[str, list[tuple[str, float | None]]]] = []
                delete_statements: list[str] = []
                area_tolerance = 0.1

                for parent_refcat, refcats_data in sorted(refcats_por_padre.items()):
                    if len(refcats_data) < 2:
                        continue

                    refcats_con_letra: list[tuple[str, float | None]] = []
                    refcats_sin_letra: list[tuple[str, float | None]] = []

                    for refcat, area in refcats_data:
                        if len(refcat) > 14 and refcat[14:].isalpha():
                            refcats_con_letra.append((refcat, area))
                        else:
                            refcats_sin_letra.append((refcat, area))

                    grupo_actual: list[tuple[str, float | None]] = []

                    if len(refcats_con_letra) > 1:
                        grupo_actual.extend(refcats_con_letra)
                        sorted_con_letra = sorted(
                            refcats_con_letra,
                            key=lambda r: r[0][14:] if len(r[0]) > 14 else ""
                        )
                        for refcat_to_delete, _ in sorted_con_letra[:-1]:
                            delete_statements.append(
                                f"DELETE FROM {schema}.{nombre_tabla} WHERE {campo_refcat} = {sql_string(refcat_to_delete)};"
                            )

                    for refcat_sin, area_sin in refcats_sin_letra:
                        if area_sin is None:
                            continue
                        similares: list[tuple[str, float | None]] = []
                        for refcat_comp, area_comp in refcats_data:
                            if refcat_comp == refcat_sin:
                                continue
                            if area_comp is None:
                                continue
                            if abs(area_sin - area_comp) <= area_tolerance:
                                similares.append((refcat_comp, area_comp))

                        if similares:
                            if refcat_sin not in [r[0] for r in grupo_actual]:
                                grupo_actual.append((refcat_sin, area_sin))
                            for sim in similares:
                                if sim[0] not in [r[0] for r in grupo_actual]:
                                    grupo_actual.append(sim)

                    if len(grupo_actual) > 1:
                        grupos_duplicados.append((parent_refcat, grupo_actual))

                return grupos_duplicados, delete_statements

            duplicados_parcelas, deletes_parcelas = detectar_duplicados(
                refcats_por_padre_parcelas, "ge_parcelas", "refCat"
            )
            duplicados_poligonos, deletes_poligonos = detectar_duplicados(
                refcats_por_padre_poligonos, "ge_poligonoscultivo", "refcatPoligono"
            )

            sectors_display = ", ".join(str(s) for s in sorted(allowed_sectors))
            self._anomalias_text.insert(tk.END, f"Sectores filtrados: {sectors_display}\n\n")
            self._anomalias_text.insert(tk.END, "=== ge_parcelas - Refcats duplicados ===\n")
            if duplicados_parcelas:
                for i, (parent_refcat, refcats_data) in enumerate(duplicados_parcelas, 1):
                    self._anomalias_text.insert(tk.END, f"\nGrupo {i} (padre: {parent_refcat}, {len(refcats_data)} registros):\n")
                    for refcat, area in sorted(refcats_data, key=lambda x: x[0]):
                        area_str = f"{area:.4f} ha" if area is not None else "N/A"
                        letra = refcat[14:] if len(refcat) > 14 else "(sin letra)"
                        clientes = self.excel_refcat_cliente_map.get(refcat, set())
                        clientes_str = ", ".join(str(c) for c in sorted(clientes)) if clientes else "sin cliente"
                        self._anomalias_text.insert(tk.END, f"  {refcat} [{letra}] - {area_str} - idCliente: {clientes_str}\n")
            else:
                self._anomalias_text.insert(tk.END, "(sin refcats duplicados)\n")

            self._anomalias_text.insert(tk.END, "\n=== ge_poligonoscultivo - Refcats duplicados ===\n")
            if duplicados_poligonos:
                for i, (parent_refcat, refcats_data) in enumerate(duplicados_poligonos, 1):
                    self._anomalias_text.insert(tk.END, f"\nGrupo {i} (padre: {parent_refcat}, {len(refcats_data)} registros):\n")
                    for refcat, dimension in sorted(refcats_data, key=lambda x: x[0]):
                        dim_str = f"{dimension:.4f} ha" if dimension is not None else "N/A"
                        letra = refcat[14:] if len(refcat) > 14 else "(sin letra)"
                        clientes = self.excel_refcat_cliente_map.get(refcat, set())
                        clientes_str = ", ".join(str(c) for c in sorted(clientes)) if clientes else "sin cliente"
                        self._anomalias_text.insert(tk.END, f"  {refcat} [{letra}] - {dim_str} - idCliente: {clientes_str}\n")
            else:
                self._anomalias_text.insert(tk.END, "(sin refcats duplicados)\n")

            all_deletes = deletes_parcelas + deletes_poligonos
            if all_deletes:
                self._anomalias_delete_text.insert(tk.END, "\n".join(all_deletes))
            else:
                self._anomalias_delete_text.insert(tk.END, "-- No hay registros duplicados para eliminar")

            total_grupos_parcelas = len(duplicados_parcelas)
            total_refcats_parcelas = sum(len(v) for _, v in duplicados_parcelas)
            total_grupos_poligonos = len(duplicados_poligonos)
            total_refcats_poligonos = sum(len(v) for _, v in duplicados_poligonos)
            total_deletes = len(all_deletes)
            sectors_display = ", ".join(str(s) for s in sorted(allowed_sectors))
            self._anomalias_result_label_var.set(
                f"Sectores: {sectors_display} | "
                f"ge_parcelas: {total_grupos_parcelas} grupo(s), {total_refcats_parcelas} refcat(s) | "
                f"ge_poligonoscultivo: {total_grupos_poligonos} grupo(s), {total_refcats_poligonos} refcat(s) | "
                f"DELETE generados: {total_deletes}"
            )

        except Exception as exc:
            messagebox.showerror("Error de análisis", f"No se pudieron detectar refcats duplicados en Excel:\n{exc}")
            self._anomalias_result_label_var.set("Error en el análisis")

    def detectar_propietarios_de_mas(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        self._anomalias_result_label_var.set("Consultando propietarios de más...")
        self.update_idletasks()

        for widget in self.anomalias_tab.winfo_children():
            widget.destroy()

        anomalias_btn_frame = ttk.Frame(self.anomalias_tab)
        anomalias_btn_frame.grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.btn_detectar_refcats_rep = ttk.Button(
            anomalias_btn_frame,
            text="Detectar refcats repetidos",
            command=self.detectar_refcats_repetidos,
        )
        self.btn_detectar_refcats_rep.grid(row=0, column=0, sticky="w")

        self.btn_detectar_geom_duplicadas = ttk.Button(
            anomalias_btn_frame,
            text="Detectar geometrías duplicadas",
            command=self.detectar_geometrias_duplicadas,
        )
        self.btn_detectar_geom_duplicadas.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.btn_completar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Completar REFCAT Excel",
            command=self.completar_refcats_excel_desde_bbdd,
        )
        self.btn_completar_refcats_excel.grid(row=0, column=2, sticky="w", padx=(8, 0))

        self.btn_borrar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Borrar REFCAT Excel",
            command=self.borrar_refcats_excel,
        )
        self.btn_borrar_refcats_excel.grid(row=0, column=3, sticky="w", padx=(8, 0))

        self.btn_parcelas_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Parcelas sin propietario",
            command=self.detectar_parcelas_sin_propietario,
        )
        self.btn_parcelas_sin_propietario.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self.btn_poligonos_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Polígonos sin propietario",
            command=self.detectar_poligonos_sin_propietario,
        )
        self.btn_poligonos_sin_propietario.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self.btn_propietarios_de_mas = ttk.Button(
            anomalias_btn_frame,
            text="Propietarios de más",
            command=self.detectar_propietarios_de_mas,
        )
        self.btn_propietarios_de_mas.grid(row=0, column=6, sticky="w", padx=(8, 0))

        self._anomalias_result_label_var = tk.StringVar(value="")
        ttk.Label(self.anomalias_tab, textvariable=self._anomalias_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )

        self.anomalias_tab.columnconfigure(0, weight=1)
        self.anomalias_tab.rowconfigure(2, weight=1)

        anomalias_text_frame = ttk.Frame(self.anomalias_tab)
        anomalias_text_frame.grid(row=2, column=0, sticky="nsew")
        anomalias_text_frame.columnconfigure(0, weight=1)
        anomalias_text_frame.rowconfigure(0, weight=1)

        self._anomalias_text = tk.Text(anomalias_text_frame, wrap="none", font=("Menlo", 11))
        anomalias_y_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="vertical", command=self._anomalias_text.yview
        )
        anomalias_x_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="horizontal", command=self._anomalias_text.xview
        )
        self._anomalias_text.configure(
            yscrollcommand=anomalias_y_scroll.set, xscrollcommand=anomalias_x_scroll.set
        )
        self._anomalias_text.grid(row=0, column=0, sticky="nsew")
        anomalias_y_scroll.grid(row=0, column=1, sticky="ns")
        anomalias_x_scroll.grid(row=1, column=0, sticky="ew")

        self._anomalias_text.delete("1.0", tk.END)

        conn = None
        temp_pem = None
        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            sectors_display = ", ".join(str(s) for s in sorted(allowed_sectors))

            try:
                conn, temp_pem = connect_mysql(self.env, database=schema)
            except Exception as exc:
                messagebox.showerror("Error de conexion", f"No se pudo conectar a {schema}:\n{exc}")
                self._anomalias_result_label_var.set("Error de conexion")
                return

            parcelas_con_propietarios_de_mas: list[dict[str, Any]] = []
            poligonos_con_propietarios_de_mas: list[dict[str, Any]] = []

            with conn.cursor() as cursor:
                cursor.execute(
                    f"""
                    SELECT
                        p.refCat,
                        COUNT(DISTINCT pcult.refcatPoligono) AS poligonos_count,
                        COUNT(DISTINCT pcl.idCliente) AS propietarios_parcela_count,
                        GROUP_CONCAT(DISTINCT pcult.refcatPoligono ORDER BY pcult.refcatPoligono SEPARATOR ', ') AS poligonos,
                        GROUP_CONCAT(DISTINCT pcl.idCliente ORDER BY pcl.idCliente SEPARATOR ', ') AS propietarios_parcela,
                        GROUP_CONCAT(DISTINCT polcl.idCliente ORDER BY polcl.idCliente SEPARATOR ', ') AS propietarios_poligonos
                    FROM ge_parcelas p
                    LEFT JOIN ge_poligonoscultivo pcult ON LEFT(pcult.refcatPoligono, 14) = p.refCat
                    LEFT JOIN parcela_cliente pcl ON pcl.refCat = p.refCat
                    LEFT JOIN poligono_cliente polcl ON polcl.refcatPoligono = pcult.refcatPoligono
                    WHERE p.sector IN ({sector_values})
                    GROUP BY p.refCat
                    HAVING propietarios_parcela_count > poligonos_count
                    ORDER BY propietarios_parcela_count - poligonos_count DESC, p.refCat
                    """
                )
                parcelas_con_propietarios_de_mas = list(cursor.fetchall())

                cursor.execute(
                    f"""
                    SELECT
                        pcult.refcatPoligono,
                        LEFT(pcult.refcatPoligono, 14) AS refCatPadre,
                        COUNT(DISTINCT polcl.idCliente) AS propietarios_poligono_count,
                        GROUP_CONCAT(DISTINCT polcl.idCliente ORDER BY polcl.idCliente SEPARATOR ', ') AS propietarios_poligono
                    FROM ge_poligonoscultivo pcult
                    INNER JOIN ge_parcelas p ON LEFT(pcult.refcatPoligono, 14) = p.refCat
                    LEFT JOIN poligono_cliente polcl ON polcl.refcatPoligono = pcult.refcatPoligono
                    WHERE p.sector IN ({sector_values})
                    GROUP BY pcult.refcatPoligono, LEFT(pcult.refcatPoligono, 14)
                    HAVING propietarios_poligono_count > 1
                    ORDER BY propietarios_poligono_count DESC, pcult.refcatPoligono
                    """
                )
                poligonos_con_propietarios_de_mas = list(cursor.fetchall())

            self._anomalias_text.insert(tk.END, f"Sectores filtrados: {sectors_display}\n\n")
            self._anomalias_text.insert(
                tk.END,
                "Regla: propietarios distintos en parcela_cliente <= polígonos de cultivo de la parcela padre.\n"
                "También se revisa que cada polígono de cultivo tenga como máximo un propietario en poligono_cliente.\n\n",
            )

            self._anomalias_text.insert(
                tk.END,
                "=== Parcelas con más propietarios que polígonos de cultivo ===\n\n",
            )
            if parcelas_con_propietarios_de_mas:
                for row in parcelas_con_propietarios_de_mas:
                    refcat = normalize_refcat(row.get("refCat"))
                    poligonos_count = int(row.get("poligonos_count") or 0)
                    propietarios_count = int(row.get("propietarios_parcela_count") or 0)
                    exceso = propietarios_count - poligonos_count
                    propietarios_parcela = row.get("propietarios_parcela") or "(sin propietarios)"
                    propietarios_poligonos = row.get("propietarios_poligonos") or "(sin propietarios en polígonos)"
                    poligonos = row.get("poligonos") or "(sin polígonos de cultivo)"

                    self._anomalias_text.insert(
                        tk.END,
                        f"{refcat} | polígonos: {poligonos_count} | propietarios parcela: {propietarios_count} | exceso: {exceso}\n",
                    )
                    self._anomalias_text.insert(tk.END, f"  Polígonos: {poligonos}\n")
                    self._anomalias_text.insert(tk.END, f"  Propietarios parcela_cliente: {propietarios_parcela}\n")
                    self._anomalias_text.insert(tk.END, f"  Propietarios poligono_cliente: {propietarios_poligonos}\n\n")
            else:
                self._anomalias_text.insert(tk.END, "(sin parcelas con propietarios de más)\n\n")

            self._anomalias_text.insert(
                tk.END,
                "=== Polígonos de cultivo con más de un propietario ===\n\n",
            )
            if poligonos_con_propietarios_de_mas:
                for row in poligonos_con_propietarios_de_mas:
                    refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                    refcat_padre = normalize_refcat(row.get("refCatPadre"))
                    propietarios_count = int(row.get("propietarios_poligono_count") or 0)
                    propietarios = row.get("propietarios_poligono") or "(sin propietarios)"
                    self._anomalias_text.insert(
                        tk.END,
                        f"{refcat_poligono} | padre: {refcat_padre} | propietarios polígono: {propietarios_count}\n",
                    )
                    self._anomalias_text.insert(tk.END, f"  Propietarios poligono_cliente: {propietarios}\n\n")
            else:
                self._anomalias_text.insert(tk.END, "(sin polígonos con propietarios de más)\n")

            self._anomalias_result_label_var.set(
                f"Sectores: {sectors_display} | "
                f"Parcelas con propietarios de más: {len(parcelas_con_propietarios_de_mas)} | "
                f"Polígonos con propietarios de más: {len(poligonos_con_propietarios_de_mas)}"
            )

        except Exception as exc:
            messagebox.showerror("Error de consulta", f"No se pudieron detectar propietarios de más:\n{exc}")
            self._anomalias_result_label_var.set("Error en la consulta")
        finally:
            if conn is not None:
                conn.close()
            if temp_pem and Path(temp_pem).exists():
                Path(temp_pem).unlink()

    def detectar_parcelas_sin_propietario(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        self._anomalias_result_label_var.set("Consultando parcelas sin propietario...")
        self.update_idletasks()

        for widget in self.anomalias_tab.winfo_children():
            widget.destroy()

        anomalias_btn_frame = ttk.Frame(self.anomalias_tab)
        anomalias_btn_frame.grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.btn_detectar_refcats_rep = ttk.Button(
            anomalias_btn_frame,
            text="Detectar refcats repetidos",
            command=self.detectar_refcats_repetidos,
        )
        self.btn_detectar_refcats_rep.grid(row=0, column=0, sticky="w")

        self.btn_detectar_geom_duplicadas = ttk.Button(
            anomalias_btn_frame,
            text="Detectar geometrías duplicadas",
            command=self.detectar_geometrias_duplicadas,
        )
        self.btn_detectar_geom_duplicadas.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.btn_completar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Completar REFCAT Excel",
            command=self.completar_refcats_excel_desde_bbdd,
        )
        self.btn_completar_refcats_excel.grid(row=0, column=2, sticky="w", padx=(8, 0))

        self.btn_borrar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Borrar REFCAT Excel",
            command=self.borrar_refcats_excel,
        )
        self.btn_borrar_refcats_excel.grid(row=0, column=3, sticky="w", padx=(8, 0))

        self.btn_parcelas_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Parcelas sin propietario",
            command=self.detectar_parcelas_sin_propietario,
        )
        self.btn_parcelas_sin_propietario.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self.btn_poligonos_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Polígonos sin propietario",
            command=self.detectar_poligonos_sin_propietario,
        )
        self.btn_poligonos_sin_propietario.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self.btn_propietarios_de_mas = ttk.Button(
            anomalias_btn_frame,
            text="Propietarios de más",
            command=self.detectar_propietarios_de_mas,
        )
        self.btn_propietarios_de_mas.grid(row=0, column=6, sticky="w", padx=(8, 0))

        self._anomalias_result_label_var = tk.StringVar(value="")
        ttk.Label(self.anomalias_tab, textvariable=self._anomalias_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )

        self.anomalias_tab.columnconfigure(0, weight=1)
        self.anomalias_tab.rowconfigure(2, weight=1)

        anomalias_text_frame = ttk.Frame(self.anomalias_tab)
        anomalias_text_frame.grid(row=2, column=0, sticky="nsew")
        anomalias_text_frame.columnconfigure(0, weight=1)
        anomalias_text_frame.rowconfigure(0, weight=1)

        self._anomalias_text = tk.Text(anomalias_text_frame, wrap="none", font=("Menlo", 11))
        anomalias_y_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="vertical", command=self._anomalias_text.yview
        )
        anomalias_x_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="horizontal", command=self._anomalias_text.xview
        )
        self._anomalias_text.configure(
            yscrollcommand=anomalias_y_scroll.set, xscrollcommand=anomalias_x_scroll.set
        )
        self._anomalias_text.grid(row=0, column=0, sticky="nsew")
        anomalias_y_scroll.grid(row=0, column=1, sticky="ns")
        anomalias_x_scroll.grid(row=1, column=0, sticky="ew")

        self._anomalias_text.delete("1.0", tk.END)

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))

            parcelas_sin_propietario: list[str] = []

            try:
                conn, temp_pem = connect_mysql(self.env, database=schema)
            except Exception as exc:
                messagebox.showerror("Error de conexion", f"No se pudo conectar a {schema}:\n{exc}")
                self._anomalias_result_label_var.set("Error de conexion")
                return

            with conn.cursor() as cursor:
                cursor.execute(
                    f"""
                    SELECT p.refCat
                    FROM ge_parcelas p
                    LEFT JOIN parcela_cliente pc ON p.refCat = pc.refCat
                    WHERE p.sector IN ({sector_values})
                      AND pc.refCat IS NULL
                    ORDER BY p.refCat
                    """
                )
                for row in cursor.fetchall():
                    refcat = normalize_refcat(row.get("refCat"))
                    if refcat:
                        parcelas_sin_propietario.append(refcat)

            conn.close()
            if temp_pem and Path(temp_pem).exists():
                Path(temp_pem).unlink()

            sectors_display = ", ".join(str(s) for s in sorted(allowed_sectors))
            self._anomalias_text.insert(tk.END, f"Sectores filtrados: {sectors_display}\n\n")
            self._anomalias_text.insert(tk.END, "=== Parcelas sin propietario en parcela_cliente ===\n\n")

            insert_statements: list[str] = []

            if parcelas_sin_propietario:
                for refcat in parcelas_sin_propietario:
                    excel_rows = self.excel_poligono_cliente_details.get(refcat, [])
                    en_excel = bool(excel_rows)
                    suffix = " (Aparece en Excel)" if en_excel else ""
                    self._anomalias_text.insert(tk.END, f"{refcat}{suffix}\n")

                    if en_excel:
                        if len(excel_rows) == 1:
                            _letter, id_cliente, _area = excel_rows[0]
                            insert_statements.append(
                                f"INSERT IGNORE INTO {schema}.parcela_cliente (refCat, idCliente, porcentajePropiedad) "
                                f"VALUES ({sql_string(refcat)}, {id_cliente}, NULL);"
                            )
                        else:
                            client_ids = sorted({id_cliente for _letter, id_cliente, _area in excel_rows})
                            for id_cliente in client_ids:
                                insert_statements.append(
                                    f"INSERT IGNORE INTO {schema}.parcela_cliente (refCat, idCliente, porcentajePropiedad) "
                                    f"VALUES ({sql_string(refcat)}, {id_cliente}, NULL);"
                                )
            else:
                self._anomalias_text.insert(tk.END, "(todas las parcelas tienen propietario)\n")

            if insert_statements:
                self._anomalias_text.insert(tk.END, "\n=== INSERT statements para parcelas sin propietario ===\n\n")
                for stmt in insert_statements:
                    self._anomalias_text.insert(tk.END, f"{stmt}\n")

            self._anomalias_result_label_var.set(
                f"Sectores: {sectors_display} | Parcelas sin propietario: {len(parcelas_sin_propietario)} | "
                f"INSERT generados: {len(insert_statements)}"
            )

        except Exception as exc:
            messagebox.showerror("Error de consulta", f"No se pudieron detectar parcelas sin propietario:\n{exc}")
            self._anomalias_result_label_var.set("Error en la consulta")

    def detectar_poligonos_sin_propietario(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        self._anomalias_result_label_var.set("Consultando polígonos sin propietario...")
        self.update_idletasks()

        for widget in self.anomalias_tab.winfo_children():
            widget.destroy()

        anomalias_btn_frame = ttk.Frame(self.anomalias_tab)
        anomalias_btn_frame.grid(row=0, column=0, sticky="w", pady=(0, 6))

        self.btn_detectar_refcats_rep = ttk.Button(
            anomalias_btn_frame,
            text="Detectar refcats repetidos",
            command=self.detectar_refcats_repetidos,
        )
        self.btn_detectar_refcats_rep.grid(row=0, column=0, sticky="w")

        self.btn_detectar_geom_duplicadas = ttk.Button(
            anomalias_btn_frame,
            text="Detectar geometrías duplicadas",
            command=self.detectar_geometrias_duplicadas,
        )
        self.btn_detectar_geom_duplicadas.grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.btn_completar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Completar REFCAT Excel",
            command=self.completar_refcats_excel_desde_bbdd,
        )
        self.btn_completar_refcats_excel.grid(row=0, column=2, sticky="w", padx=(8, 0))

        self.btn_borrar_refcats_excel = ttk.Button(
            anomalias_btn_frame,
            text="Borrar REFCAT Excel",
            command=self.borrar_refcats_excel,
        )
        self.btn_borrar_refcats_excel.grid(row=0, column=3, sticky="w", padx=(8, 0))

        self.btn_parcelas_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Parcelas sin propietario",
            command=self.detectar_parcelas_sin_propietario,
        )
        self.btn_parcelas_sin_propietario.grid(row=0, column=4, sticky="w", padx=(8, 0))

        self.btn_poligonos_sin_propietario = ttk.Button(
            anomalias_btn_frame,
            text="Polígonos sin propietario",
            command=self.detectar_poligonos_sin_propietario,
        )
        self.btn_poligonos_sin_propietario.grid(row=0, column=5, sticky="w", padx=(8, 0))

        self.btn_propietarios_de_mas = ttk.Button(
            anomalias_btn_frame,
            text="Propietarios de más",
            command=self.detectar_propietarios_de_mas,
        )
        self.btn_propietarios_de_mas.grid(row=0, column=6, sticky="w", padx=(8, 0))

        self._anomalias_result_label_var = tk.StringVar(value="")
        ttk.Label(self.anomalias_tab, textvariable=self._anomalias_result_label_var).grid(
            row=1, column=0, sticky="w", pady=(0, 4)
        )

        self.anomalias_tab.columnconfigure(0, weight=1)
        self.anomalias_tab.rowconfigure(2, weight=1)

        anomalias_text_frame = ttk.Frame(self.anomalias_tab)
        anomalias_text_frame.grid(row=2, column=0, sticky="nsew")
        anomalias_text_frame.columnconfigure(0, weight=1)
        anomalias_text_frame.rowconfigure(0, weight=1)

        self._anomalias_text = tk.Text(anomalias_text_frame, wrap="none", font=("Menlo", 11))
        anomalias_y_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="vertical", command=self._anomalias_text.yview
        )
        anomalias_x_scroll = ttk.Scrollbar(
            anomalias_text_frame, orient="horizontal", command=self._anomalias_text.xview
        )
        self._anomalias_text.configure(
            yscrollcommand=anomalias_y_scroll.set, xscrollcommand=anomalias_x_scroll.set
        )
        self._anomalias_text.grid(row=0, column=0, sticky="nsew")
        anomalias_y_scroll.grid(row=0, column=1, sticky="ns")
        anomalias_x_scroll.grid(row=1, column=0, sticky="ew")

        self._anomalias_text.delete("1.0", tk.END)

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))

            poligonos_sin_propietario: list[str] = []

            try:
                conn, temp_pem = connect_mysql(self.env, database=schema)
            except Exception as exc:
                messagebox.showerror("Error de conexion", f"No se pudo conectar a {schema}:\n{exc}")
                self._anomalias_result_label_var.set("Error de conexion")
                return

            with conn.cursor() as cursor:
                cursor.execute(
                    f"""
                    SELECT pc.refcatPoligono
                    FROM ge_poligonoscultivo pc
                    LEFT JOIN poligono_cliente plc ON pc.refcatPoligono = plc.refcatPoligono
                    JOIN ge_parcelas p ON LEFT(pc.refcatPoligono, 14) = p.refCat
                    WHERE p.sector IN ({sector_values})
                      AND plc.refcatPoligono IS NULL
                    ORDER BY pc.refcatPoligono
                    """
                )
                for row in cursor.fetchall():
                    refcat = normalize_refcat(row.get("refcatPoligono"))
                    if refcat:
                        poligonos_sin_propietario.append(refcat)

            conn.close()
            if temp_pem and Path(temp_pem).exists():
                Path(temp_pem).unlink()

            sectors_display = ", ".join(str(s) for s in sorted(allowed_sectors))
            self._anomalias_text.insert(tk.END, f"Sectores filtrados: {sectors_display}\n\n")
            self._anomalias_text.insert(tk.END, "=== Polígonos de cultivo sin propietario en poligono_cliente ===\n\n")

            insert_statements: list[str] = []

            if poligonos_sin_propietario:
                for refcat in poligonos_sin_propietario:
                    en_excel = False
                    id_cliente_resuelto: int | None = None

                    if len(refcat) > 14:
                        parent = parent_refcat_from_poligono(refcat)
                        letra = normalize_subparcela(refcat[14:])
                        excel_rows = self.excel_poligono_cliente_details.get(parent, [])
                        en_excel = any(letter == letra for letter, _id, _area in excel_rows)
                        if en_excel:
                            for letter, id_cliente, _area in excel_rows:
                                if letter == letra:
                                    id_cliente_resuelto = id_cliente
                                    break
                    else:
                        excel_rows = self.excel_poligono_cliente_details.get(refcat, [])
                        en_excel = bool(excel_rows)
                        if en_excel and excel_rows:
                            if len(excel_rows) == 1:
                                _letter, id_cliente_resuelto, _area = excel_rows[0]
                            else:
                                area_matches: list[tuple[str, int]] = []
                                for letter, id_cliente, area_ha in excel_rows:
                                    area_matches.append((letter, id_cliente))
                                area_matches.sort(key=lambda x: x[0])
                                _selected_letter, id_cliente_resuelto = area_matches[-1]

                    suffix = " (Aparece en Excel)" if en_excel else ""
                    self._anomalias_text.insert(tk.END, f"{refcat}{suffix}\n")

                    if en_excel and id_cliente_resuelto is not None:
                        insert_statements.append(
                            f"INSERT IGNORE INTO {schema}.poligono_cliente (refcatPoligono, idCliente, porcentajePropiedad) "
                            f"VALUES ({sql_string(refcat)}, {id_cliente_resuelto}, NULL);"
                        )
            else:
                self._anomalias_text.insert(tk.END, "(todos los polígonos tienen propietario)\n")

            if insert_statements:
                self._anomalias_text.insert(tk.END, "\n=== INSERT statements para polígonos sin propietario ===\n\n")
                for stmt in insert_statements:
                    self._anomalias_text.insert(tk.END, f"{stmt}\n")

            self._anomalias_result_label_var.set(
                f"Sectores: {sectors_display} | Polígonos sin propietario: {len(poligonos_sin_propietario)} | "
                f"INSERT generados: {len(insert_statements)}"
            )

        except Exception as exc:
            messagebox.showerror("Error de consulta", f"No se pudieron detectar polígonos sin propietario:\n{exc}")
            self._anomalias_result_label_var.set("Error en la consulta")

    def _start_generar_extras_catastro(self) -> None:
        if self._worker_running:
            return

        schema = self._selected_schema()
        if not schema:
            return
        only_missing = bool(self.only_missing_extras_var.get())
        self._set_text(self.extras_parcelas_update_text, "")
        self._set_text(self.extras_poligonos_update_text, "")
        self._set_panel_source_counts(self.extras_parcelas_update_text)
        self._set_panel_source_counts(self.extras_poligonos_update_text)
        self._set_worker_running(True)
        mode = "solo vacíos" if only_missing else "todos los registros"
        self._refresh_status(
            extra=f"[Extras Catastro] Ejecutando consulta en segundo plano para {schema} ({mode})..."
        )
        threading.Thread(
            target=self._worker_generar_extras_catastro,
            args=(schema, only_missing),
            daemon=True,
        ).start()

    def _worker_generar_extras_catastro(self, schema: str, only_missing: bool) -> None:
        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            parcela_refcats = fetch_db_refcats_for_parcela_extras(
                self.env,
                schema,
                allowed_sectors,
                only_missing=only_missing,
            )
            poligono_refcats = fetch_db_poligono_refcats_for_cultivo_extras(
                self.env,
                schema,
                allowed_sectors,
                only_missing=only_missing,
            )
            tables_columns = fetch_schema_table_columns(
                self.env,
                schema,
                ["ge_parcelas", "ge_poligonoscultivo"],
            )
            ge_parcelas_columns = tables_columns.get("ge_parcelas", set())
            ge_poligonos_columns = tables_columns.get("ge_poligonoscultivo", set())
        except Exception as exc:
            self._log(f"ERROR preparando extras Catastro: {exc}")
            self._log(traceback.format_exc())
            self.after(
                0,
                lambda e=exc: (
                    self._set_worker_running(False),
                    messagebox.showerror(
                        "Error de consulta",
                        f"No se pudo preparar Extras Catastro para {schema}:\n{e}",
                    ),
                ),
            )
            return

        started = time.time()
        ok_parcelas = 0
        ok_paraje = 0
        ok_termino = 0
        errores_parcelas = 0
        ok_poligonos = 0
        errores_poligonos = 0
        parcela_cache: dict[str, CatastroParcelaExtras | None] = {}
        cultivo_cache: dict[str, dict[str, str]] = {}
        mode = "solo vacíos" if only_missing else "todos"

        for index, refcat in enumerate(parcela_refcats, start=1):
            refcat = parent_refcat_from_poligono(refcat)
            extras = parcela_cache.get(refcat)
            if refcat not in parcela_cache:
                extras, error = fetch_parcela_extras_from_catastro(refcat)
                parcela_cache[refcat] = extras
                if error and extras is None:
                    self._log(
                        f"[Extras parcelas {index}/{len(parcela_refcats)}] ERROR Catastro ref={refcat}: {error}"
                    )

            if extras is None:
                errores_parcelas += 1
                continue

            line = build_update_parcela_extras_sql(
                schema,
                refcat,
                extras,
                table_columns=ge_parcelas_columns,
            )
            if line:
                ok_parcelas += 1
                if extras.paraje and has_table_column(ge_parcelas_columns, "paraje"):
                    ok_paraje += 1
                if extras.termino_municipal and has_table_column(ge_parcelas_columns, "terminoMunicipal"):
                    ok_termino += 1
                self.after(0, lambda l=line: self._append_line(self.extras_parcelas_update_text, l))
            else:
                errores_parcelas += 1

        for index, refcat_poligono in enumerate(poligono_refcats, start=1):
            refcat_poligono = normalize_refcat(refcat_poligono)
            parent_refcat = parent_refcat_from_poligono(refcat_poligono)
            cultivo_map = cultivo_cache.get(parent_refcat)
            if cultivo_map is None:
                cultivo_map, error = fetch_cultivo_map_from_catastro(parent_refcat)
                cultivo_cache[parent_refcat] = cultivo_map
                if error and not cultivo_map:
                    self._log(
                        f"[Extras cultivo {index}/{len(poligono_refcats)}] ERROR Catastro parent={parent_refcat}: {error}"
                    )

            cultivo = cultivo_map.get(refcat_poligono) if cultivo_map else None
            if not cultivo and len(refcat_poligono) == 14 and cultivo_map:
                cultivo = cultivo_map.get(build_refcat_poligono(refcat_poligono, "A"))
            if not cultivo:
                sample_keys = ", ".join(list(cultivo_map.keys())[:5]) if cultivo_map else "<sin claves>"
                self._log(
                    f"[Extras cultivo {index}/{len(poligono_refcats)}] SIN MATCH ref={refcat_poligono} "
                    f"parent={parent_refcat}. Claves muestra: {sample_keys}"
                )
                errores_poligonos += 1
                continue

            line = build_update_poligono_cultivo_extra_sql(
                schema,
                refcat_poligono,
                cultivo,
                table_columns=ge_poligonos_columns,
            )
            if line:
                ok_poligonos += 1
                self.after(0, lambda l=line: self._append_line(self.extras_poligonos_update_text, l))
            else:
                errores_poligonos += 1

        elapsed = time.time() - started
        self._log(
            f"Extras Catastro finalizado. schema={schema}, modo={mode}, "
            f"parcelas={len(parcela_refcats)}, update_parcelas={ok_parcelas}, "
            f"poligonos={len(poligono_refcats)}, update_poligonos={ok_poligonos}, tiempo={elapsed:.1f}s"
        )
        self.after(
            0,
            lambda: (
                self._set_missing_columns_label(
                    [
                        warning
                        for warning in [
                            self._build_missing_columns_warning(
                                schema=schema,
                                table_name="ge_parcelas",
                                available_columns=ge_parcelas_columns,
                                expected_columns=["refCat", "paraje", "terminoMunicipal"],
                            ),
                            self._build_missing_columns_warning(
                                schema=schema,
                                table_name="ge_poligonoscultivo",
                                available_columns=ge_poligonos_columns,
                                expected_columns=["refcatPoligono", "cultivoAprovechamiento"],
                            ),
                        ]
                        if warning
                    ]
                ),
                self._set_worker_running(False),
                self._refresh_status(
                    extra=(
                        f"[Extras Catastro] BBDD: {schema} ({mode}) | "
                        f"parcelas revisadas: {len(parcela_refcats)} | UPDATE parcelas: {ok_parcelas} "
                        f"(paraje: {ok_paraje}, terminoMunicipal: {ok_termino}, sin sentencia: {errores_parcelas}) | "
                        f"polígonos revisados: {len(poligono_refcats)} | UPDATE cultivo: {ok_poligonos} "
                        f"(sin match/error: {errores_poligonos}) | "
                        f"consultas parcela: {len(parcela_cache)} | consultas cultivo padre: {len(cultivo_cache)} | "
                        f"tiempo: {elapsed:.1f}s"
                    )
                ),
            ),
        )

    def consultar_faltantes_paraje(self) -> None:
        if self._worker_running:
            return

        selected_tab = self.nametowidget(self.notebook.select())
        if selected_tab == self.poligonos_tab:
            self._start_consultar_faltantes_cultivo_poligonos()
            return
        if selected_tab == self.geometrias_tab:
            self._start_consultar_faltantes_geometrias()
            return
        if selected_tab == self.extras_tab:
            self._start_generar_extras_catastro()
            return
        if selected_tab == self.clientes_parcela_tab or selected_tab == self.clientes_tab:
            messagebox.showinfo(
                "Accion no disponible",
                "Las vistas clientes_parcela y clientes no usan 'Consultar faltantes'. Usa 'Generar SQL Todo'.",
            )
            return

        schema = self._selected_schema()
        if not schema:
            return
        self._set_text(self.parcelas_update_text, "")
        self._set_panel_source_counts(self.parcelas_update_text)
        self._set_worker_running(True)
        self._refresh_status(extra=f"[Faltantes paraje/fechaAlta/geometría] Ejecutando consulta en segundo plano para {schema}...")
        threading.Thread(
            target=self._worker_consultar_faltantes_paraje,
            args=(schema,),
            daemon=True,
        ).start()

    def _worker_consultar_faltantes_paraje(self, schema: str) -> None:
        try:
            refcats = fetch_db_refcats_without_paraje_or_fecha_alta(self.env, schema)
            ge_parcelas_columns = fetch_schema_table_columns(
                self.env,
                schema,
                ["ge_parcelas"],
            ).get("ge_parcelas", set())
        except Exception as exc:
            self.after(
                0,
                lambda e=exc: (
                    self._set_worker_running(False),
                    messagebox.showerror(
                        "Error de consulta",
                        f"No se pudieron consultar parcelas sin paraje/fechaAlta en {schema}:\n{e}",
                    ),
                ),
            )
            return

        if not refcats:
            self.after(
                0,
                lambda: (
                    self._set_worker_running(False),
                    self._refresh_status(
                        extra=f"[Faltantes paraje/fechaAlta] BBDD: {schema} | no hay parcelas con paraje o fechaAlta pendientes."
                    ),
                ),
            )
            return

        ok = 0
        ok_paraje = 0
        ok_geometry = 0
        ok_fecha_alta = 0
        errors = 0
        started = time.time()
        zoning_cache: dict[str, tuple[dict[str, CatastroParcelGeometry], str | None]] = {}

        for index, refcat in enumerate(refcats, start=1):
            refcat = normalize_refcat(refcat)
            paraje, _error = fetch_paraje_from_catastro(refcat)

            parcel_geometry = None
            cod_zona = refcat[:9]
            if len(cod_zona) >= 9:
                cached = zoning_cache.get(cod_zona)
                if cached is None:
                    geometries, geometry_error = fetch_parcel_geometries_from_catastro_zoning(cod_zona)
                    zoning_cache[cod_zona] = (geometries, geometry_error)
                    if geometry_error and not geometries:
                        self._log(f"[Faltantes paraje {index}/{len(refcats)}] ERROR Catastro zona={cod_zona}: {geometry_error}")
                else:
                    geometries, _geometry_error = cached
                parcel_geometry = geometries.get(refcat)

            line = build_update_parcela_faltantes_sql(
                schema,
                refcat,
                paraje=paraje,
                parcel_geometry=parcel_geometry,
                table_columns=ge_parcelas_columns,
            )
            if line:
                ok += 1
                if paraje and has_table_column(ge_parcelas_columns, "paraje"):
                    ok_paraje += 1
                if parcel_geometry is not None and has_table_column(ge_parcelas_columns, "geometrygood"):
                    ok_geometry += 1
                if (
                    parcel_geometry is not None
                    and parcel_geometry.fecha_alta
                    and has_table_column(ge_parcelas_columns, "fechaAlta")
                ):
                    ok_fecha_alta += 1
                self.after(0, lambda l=line: self._append_line(self.parcelas_update_text, l))
            else:
                errors += 1

        elapsed = time.time() - started
        self.after(
            0,
            lambda: (
                self._set_missing_columns_label(
                    [
                        warning
                        for warning in [
                            self._build_missing_columns_warning(
                                schema=schema,
                                table_name="ge_parcelas",
                                available_columns=ge_parcelas_columns,
                                expected_columns=["refCat", "paraje", "geometrygood", "fechaAlta"],
                            )
                        ]
                        if warning
                    ]
                ),
                self._set_worker_running(False),
                self._refresh_status(
                    extra=(
                        f"[Faltantes paraje/fechaAlta/geometría] BBDD: {schema} | revisadas: {len(refcats)} | "
                        f"UPDATE: {ok} | paraje: {ok_paraje} | fechaAlta: {ok_fecha_alta} | "
                        f"geometría Catastro: {ok_geometry} | "
                        f"sin sentencia: {errors} | zonas consultadas: {len(zoning_cache)} | tiempo: {elapsed:.1f}s"
                    )
                ),
            ),
        )

    def _start_consultar_faltantes_geometrias(self) -> None:
        if self._worker_running:
            return

        schema = self._selected_schema()
        if not schema:
            return
        self._set_text(self.geometrias_update_text, "")
        self._set_worker_running(True)
        self._refresh_status(
            extra=f"[Geometrías] Consultando geometrías faltantes en Catastro/SHP para {schema}..."
        )
        threading.Thread(
            target=self._worker_consultar_faltantes_geometrias,
            args=(schema,),
            daemon=True,
        ).start()

    def _worker_consultar_faltantes_geometrias(self, schema: str) -> None:
        try:
            refcats = fetch_db_refcats_without_geometry(self.env, schema)
            ge_parcelas_columns = fetch_schema_table_columns(
                self.env,
                schema,
                ["ge_parcelas"],
            ).get("ge_parcelas", set())
            self._log(
                f"Consultar geometrías iniciado. schema={schema}, refcats={len(refcats)}"
            )
        except Exception as exc:
            self._log(f"ERROR consultando refCat sin geometrygood: {exc}")
            self._log(traceback.format_exc())
            self.after(
                0,
                lambda e=exc: (
                    self._set_worker_running(False),
                    messagebox.showerror(
                        "Error de consulta",
                        f"No se pudieron consultar parcelas sin geometrygood en {schema}:\n{e}",
                    ),
                ),
            )
            return

        if not refcats:
            self.after(
                0,
                lambda: (
                    self._set_worker_running(False),
                    self._refresh_status(
                        extra=f"[Geometrías] BBDD: {schema} | no hay parcelas con geometrygood NULL."
                    ),
                ),
            )
            return

        ok = 0
        ok_catastro = 0
        ok_shp = 0
        errors = 0
        started = time.time()
        zoning_cache: dict[str, tuple[dict[str, CatastroParcelGeometry], str | None]] = {}
        shp_cache: dict[str, CatastroParcelGeometry] | None = None
        shp_error: str | None = None

        for index, refcat in enumerate(refcats, start=1):
            refcat = normalize_refcat(refcat)
            cod_zona = refcat[:9]
            if len(cod_zona) < 9:
                errors += 1
                self._log(f"[{index}/{len(refcats)}] REFCAT inválido para zona: {refcat}")
                continue

            cached = zoning_cache.get(cod_zona)
            if cached is None:
                geometries, error = fetch_parcel_geometries_from_catastro_zoning(cod_zona)
                zoning_cache[cod_zona] = (geometries, error)
                if error and not geometries:
                    self._log(f"[{index}/{len(refcats)}] ERROR Catastro zona={cod_zona}: {error}")
            else:
                geometries, error = cached

            parcel_geometry = geometries.get(refcat)
            source = "Catastro"
            if not parcel_geometry:
                sample_keys = ", ".join(list(geometries.keys())[:5]) if geometries else "<sin claves>"
                self._log(
                    f"[{index}/{len(refcats)}] SIN GEOMETRÍA ref={refcat} zona={cod_zona}. "
                    f"Claves disponibles muestra: {sample_keys}. Probando fallback SHP."
                )
                if shp_cache is None and shp_error is None:
                    shp_cache, shp_error = load_parcel_geometries_from_shp(self.base_dir)
                    if shp_error:
                        self._log(f"Fallback SHP no disponible: {shp_error}")
                    else:
                        self._log(f"Fallback SHP cargado: {len(shp_cache)} geometrías.")
                if shp_cache is not None:
                    parcel_geometry = shp_cache.get(refcat)
                    source = "SHP"

            if not parcel_geometry:
                errors += 1
                self._log(f"[{index}/{len(refcats)}] SIN GEOMETRÍA ref={refcat} en Catastro ni SHP.")
                continue

            line = build_update_parcela_geometry_sql(
                schema,
                refcat,
                parcel_geometry.geometry_wkt,
                parcel_geometry.fecha_alta,
                table_columns=ge_parcelas_columns,
            )
            if line:
                self.after(0, lambda l=line: self._append_line(self.geometrias_update_text, l))
                ok += 1
                if source == "SHP":
                    ok_shp += 1
                else:
                    ok_catastro += 1
                fecha_info = f", fechaAlta={parcel_geometry.fecha_alta}" if parcel_geometry.fecha_alta else ""
                self._log(
                    f"[{index}/{len(refcats)}] UPDATE geometrygood{fecha_info} generado para {refcat} desde {source}"
                )
            else:
                self._log(
                    f"[{index}/{len(refcats)}] No se generó UPDATE para {refcat}: faltan columnas en ge_parcelas."
                )

        elapsed = time.time() - started
        self._log(
            f"Consultar geometrías finalizado. schema={schema}, revisadas={len(refcats)}, "
            f"updates={ok}, catastro={ok_catastro}, shp={ok_shp}, errores={errors}, "
            f"zonas={len(zoning_cache)}, tiempo={elapsed:.1f}s"
        )
        self.after(
            0,
            lambda: (
                self._set_missing_columns_label(
                    [
                        warning
                        for warning in [
                            self._build_missing_columns_warning(
                                schema=schema,
                                table_name="ge_parcelas",
                                available_columns=ge_parcelas_columns,
                                expected_columns=["refCat", "geometrygood", "fechaAlta"],
                            )
                        ]
                        if warning
                    ]
                ),
                self._set_worker_running(False),
                self._refresh_status(
                    extra=(
                        f"[Geometrías] BBDD: {schema} | revisadas: {len(refcats)} | "
                        f"UPDATE: {ok} (Catastro: {ok_catastro}, SHP: {ok_shp}) | "
                        f"errores/sin match: {errors} | "
                        f"zonas consultadas: {len(zoning_cache)} | tiempo: {elapsed:.1f}s"
                    )
                ),
            ),
        )

    def _start_consultar_faltantes_cultivo_poligonos(self) -> None:
        if self._worker_running:
            return

        schema = self._selected_schema()
        if not schema:
            return
        only_missing = bool(self.only_missing_cultivo_var.get())
        self._set_text(self.poligonos_update_text, "")
        self._set_worker_running(True)
        mode = "solo NULL" if only_missing else "todos los poligonos"
        self._refresh_status(
            extra=f"[Faltantes cultivo] Ejecutando consulta en segundo plano para {schema} ({mode})..."
        )
        threading.Thread(
            target=self._worker_consultar_faltantes_cultivo_poligonos,
            args=(schema, only_missing),
            daemon=True,
        ).start()

    def _worker_consultar_faltantes_cultivo_poligonos(self, schema: str, only_missing: bool) -> None:
        try:
            sql_mode = (
                "WHERE cultivoAprovechamiento IS NULL OR TRIM(cultivoAprovechamiento)=''"
                if only_missing
                else "todos los registros"
            )
            self._log(
                f"Consultar faltantes cultivo iniciado. schema={schema}, modo={'solo NULL' if only_missing else 'todos'} ({sql_mode})"
            )
            refcats_poligono = fetch_db_refcat_poligono_for_cultivo(
                self.env, schema, only_missing=only_missing
            )
            ge_poligonos_columns = fetch_schema_table_columns(
                self.env,
                schema,
                ["ge_poligonoscultivo"],
            ).get("ge_poligonoscultivo", set())
            self._log(f"Registros objetivo recuperados: {len(refcats_poligono)}")
        except Exception as exc:
            self._log(f"ERROR consultando refcatPoligono objetivo: {exc}")
            self._log(traceback.format_exc())
            self.after(
                0,
                lambda e=exc: (
                    self._set_worker_running(False),
                    messagebox.showerror(
                        "Error de consulta",
                        f"No se pudieron consultar poligonos sin cultivoAprovechamiento en {schema}:\n{e}",
                    ),
                ),
            )
            return

        if not refcats_poligono:
            self.after(
                0,
                lambda: (
                    self._set_worker_running(False),
                    self._refresh_status(
                        extra=(
                            f"[Faltantes cultivo] BBDD: {schema} | sin registros para el modo "
                            f"{'solo NULL' if only_missing else 'todos'}."
                        )
                    ),
                ),
            )
            return

        ok = 0
        errors = 0
        started = time.time()
        parent_cache: dict[str, dict[str, str]] = {}

        for index, refcat_poligono in enumerate(refcats_poligono, start=1):
            parent_refcat = normalize_refcat(refcat_poligono)[:14]
            cultivo_map = parent_cache.get(parent_refcat)
            if cultivo_map is None:
                cultivo_map, error = fetch_cultivo_map_from_catastro(parent_refcat)
                parent_cache[parent_refcat] = cultivo_map
                if error and not cultivo_map:
                    self._log(
                        f"[{index}/{len(refcats_poligono)}] ERROR Catastro parent={parent_refcat} ref={refcat_poligono}: {error}"
                    )
                    errors += 1
                    continue
            cultivo = cultivo_map.get(normalize_refcat(refcat_poligono))
            if not cultivo:
                sample_keys = ", ".join(list(cultivo_map.keys())[:5]) if cultivo_map else "<sin claves>"
                self._log(
                    f"[{index}/{len(refcats_poligono)}] SIN MATCH ref={refcat_poligono} parent={parent_refcat}. "
                    f"Claves disponibles muestra: {sample_keys}"
                )
                errors += 1
                continue

            line = (
                f"UPDATE IGNORE {schema}.ge_poligonoscultivo "
                f"SET cultivoAprovechamiento = {sql_string(cultivo)} "
                f"WHERE refcatPoligono = {sql_string(refcat_poligono)};"
            )
            if has_table_column(ge_poligonos_columns, "cultivoAprovechamiento") and has_table_column(
                ge_poligonos_columns, "refcatPoligono"
            ):
                self._log(f"[{index}/{len(refcats_poligono)}] UPDATE generado para {refcat_poligono}")
                self.after(0, lambda l=line: self._append_line(self.poligonos_update_text, l))
                ok += 1
            else:
                errors += 1

        elapsed = time.time() - started
        self._log(
            f"Consultar faltantes cultivo finalizado. schema={schema}, modo={'solo NULL' if only_missing else 'todos'}, "
            f"revisadas={len(refcats_poligono)}, updates={ok}, errores={errors}, tiempo={elapsed:.1f}s"
        )
        self.after(
            0,
            lambda: (
                self._set_missing_columns_label(
                    [
                        warning
                        for warning in [
                            self._build_missing_columns_warning(
                                schema=schema,
                                table_name="ge_poligonoscultivo",
                                available_columns=ge_poligonos_columns,
                                expected_columns=["refcatPoligono", "cultivoAprovechamiento"],
                            )
                        ]
                        if warning
                    ]
                ),
                self._set_worker_running(False),
                self._refresh_status(
                    extra=(
                        f"[Faltantes cultivo] BBDD: {schema} ({'solo NULL' if only_missing else 'todos'}) | "
                        f"revisadas: {len(refcats_poligono)} | "
                        f"UPDATE: {ok} | errores: {errors} | tiempo: {elapsed:.1f}s"
                    )
                ),
            ),
        )
# #endregion


# #region Punto de entrada | Backend | Funcion main y ejecucion de la aplicacion
def main() -> None:
    app = ParcelasSyncApp()
    app.mainloop()


if __name__ == "__main__":
    main()
# #endregion
