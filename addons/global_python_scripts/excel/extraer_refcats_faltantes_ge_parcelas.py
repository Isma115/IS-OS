#!/usr/bin/env python3
"""Extrae refcats faltantes comparando Excel con ge_parcelas o ge_poligonoscultivo."""

from __future__ import annotations

import argparse
import csv
import os
import re
import tempfile
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pymysql
from dotenv import dotenv_values
from openpyxl import load_workbook

IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
PARCELA_TEXT_RE = re.compile(
    r"Sec\s*[:\-]?\s*(?P<sec>\d+).*?Pol\s*[:\-]?\s*(?P<pol>\d+).*?Par\s*[:\-]?\s*(?P<par>\d+)"
    r"(?:.*?SubPar\s*[:\-]?\s*(?P<sub>[A-Za-z0-9:]+))?",
    flags=re.IGNORECASE,
)


@dataclass(frozen=True, order=True)
class ParentKey:
    sector: int
    poligono: int
    parcela: int


@dataclass
class ParentExcelInfo:
    rows_count: int = 0
    parcela_text_sample: str = ""


@dataclass
class SubparcelExcelInfo:
    sector: int
    poligono: int
    parcela: int
    subparcela: str
    rows_count: int = 0
    parcela_text_sample: str = ""
    subparcela_sample: str = ""


def iter_base_dirs() -> list[Path]:
    script_dir = Path(__file__).resolve().parent
    bases: list[Path] = []
    seen: set[Path] = set()

    def add(path: Path) -> None:
        resolved = path.resolve()
        if resolved not in seen:
            seen.add(resolved)
            bases.append(resolved)

    add(Path.cwd())
    add(script_dir)
    add(script_dir.parent)

    for start in (Path.cwd(), script_dir, script_dir.parent):
        for parent in [start.resolve(), *start.resolve().parents]:
            add(parent)
    return bases


def resolve_input_path(path: Path, description: str) -> Path:
    if path.is_absolute() and path.is_file():
        return path
    if path.is_file():
        return path.resolve()

    for base in iter_base_dirs():
        candidate = (base / path).resolve()
        if candidate.is_file():
            return candidate

    target_name = path.name
    roots = iter_base_dirs()[:6]
    for root in roots:
        try:
            for candidate in root.rglob(target_name):
                if candidate.is_file():
                    return candidate.resolve()
        except OSError:
            continue

    raise FileNotFoundError(f"No existe {description}: {path}")


def validate_identifier(name: str, label: str) -> str:
    if not IDENT_RE.fullmatch(name):
        raise ValueError(f"{label} invalido: {name!r}")
    return name


def sector_to_schema(sector: int) -> str:
    if sector == 1:
        return "hidrasmart_is_b1"
    if sector in (2, 6):
        return "hidrasmart_is_b2"
    raise ValueError("Sector no soportado. Usa 1, 2 o 6.")


def clean_alnum_upper(value: Any) -> str:
    return "".join(ch for ch in str(value or "").upper() if ch.isalnum())


def normalize_int(value: Any) -> int | None:
    digits = "".join(ch for ch in str(value or "") if ch.isdigit())
    return int(digits) if digits else None


def normalize_sector(value: Any) -> int | None:
    return normalize_int(value)


def normalize_subparcela(value: Any) -> str:
    text = clean_alnum_upper(value)
    if not text:
        return ""
    if set(text) == {"0"}:
        return ""
    text = text.lstrip("0") or ""
    if set(text) == {"0"}:
        return ""
    return text


def parse_parcela_text(value: Any) -> tuple[int | None, int | None, int | None, str]:
    text = str(value or "").strip()
    if not text:
        return None, None, None, ""

    match = PARCELA_TEXT_RE.search(text)
    if not match:
        return None, None, None, ""

    sub = normalize_subparcela(match.group("sub") or "")
    return int(match.group("sec")), int(match.group("pol")), int(match.group("par")), sub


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


def connect_mysql(env: dict[str, Any]) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem_path = build_ssl_config(env)

    connection = pymysql.connect(
        host=env["AZURE_MYSQL_HOST"],
        port=int(env.get("AZURE_MYSQL_PORT", 3306)),
        user=env["AZURE_MYSQL_USER"],
        password=env["AZURE_MYSQL_PASSWORD"],
        database=env.get("AZURE_MYSQL_DATABASE_HS_IS") or env.get("AZURE_MYSQL_DATABASE") or "",
        charset="utf8mb4",
        cursorclass=pymysql.cursors.DictCursor,
        ssl=ssl_config,
    )
    return connection, temp_pem_path


def infer_refcat_prefix(connection: pymysql.connections.Connection, schema: str, sector: int) -> str:
    schema = validate_identifier(schema, "Esquema")
    sector_txt = f"SECTOR {sector}"

    query = (
        f"SELECT LEFT(refCat, 6) AS pref, COUNT(*) AS n "
        f"FROM `{schema}`.`ge_parcelas` "
        f"WHERE sector = %s "
        f"GROUP BY LEFT(refCat, 6) ORDER BY n DESC LIMIT 1"
    )
    with connection.cursor() as cursor:
        cursor.execute(query, (sector_txt,))
        row = cursor.fetchone()

    if row and row.get("pref"):
        return str(row["pref"]).upper()
    raise RuntimeError(f"No se pudo inferir prefijo refcat para {schema} y {sector_txt}")


def read_excel_data(
    excel_path: Path,
    sheet_name: str | None,
    sector: int,
    tabla: str,
    refcat_prefix: str,
) -> tuple[dict[ParentKey, ParentExcelInfo], dict[str, SubparcelExcelInfo]]:
    workbook = load_workbook(excel_path, read_only=True, data_only=True)

    if sheet_name:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"La hoja {sheet_name!r} no existe en {excel_path}")
        worksheet = workbook[sheet_name]
    else:
        worksheet = workbook[workbook.sheetnames[0]]

    headers_row = next(worksheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not headers_row:
        raise ValueError("El Excel no tiene cabecera")

    raw_headers = [str(cell).strip() if cell is not None else "" for cell in headers_row]
    headers = [header.lower() for header in raw_headers]
    header_positions: defaultdict[str, list[int]] = defaultdict(list)
    for i, name in enumerate(headers):
        header_positions[name].append(i)
    index = {name: positions[-1] for name, positions in header_positions.items()}

    required = ("sector", "poligono", "parcela")
    missing = [col for col in required if col not in index]
    if missing:
        raise ValueError(f"Faltan columnas obligatorias en el Excel: {', '.join(missing)}")

    parcela_text_idx = header_positions.get("parcela", [index["parcela"]])[0]
    parcela_num_idx = index["parcela"]
    subparcela_idx = index.get("subparcela")

    parent_map: dict[ParentKey, ParentExcelInfo] = {}
    subparcel_map: dict[str, SubparcelExcelInfo] = {}

    for row in worksheet.iter_rows(min_row=2, values_only=True):
        sec_txt, pol_txt, par_txt, sub_txt = parse_parcela_text(row[parcela_text_idx])

        sec = sec_txt if sec_txt is not None else normalize_sector(row[index["sector"]])
        if sec != sector:
            continue

        pol = pol_txt if pol_txt is not None else normalize_int(row[index["poligono"]])
        par = par_txt if par_txt is not None else normalize_int(row[parcela_num_idx])
        if pol is None or par is None or pol <= 0 or par <= 0:
            continue

        parcela_text_sample = str(row[parcela_text_idx] or "").strip()
        key = ParentKey(sector=sec, poligono=pol, parcela=par)

        pinfo = parent_map.get(key)
        if pinfo is None:
            pinfo = ParentExcelInfo()
            parent_map[key] = pinfo
        pinfo.rows_count += 1
        if not pinfo.parcela_text_sample:
            pinfo.parcela_text_sample = parcela_text_sample

        if tabla == "ge_poligonoscultivo":
            sub_col = normalize_subparcela(row[subparcela_idx]) if subparcela_idx is not None else ""
            sub = sub_txt or sub_col
            refcat = f"{refcat_prefix}{pol:03d}{par:05d}{sub}"

            sinfo = subparcel_map.get(refcat)
            if sinfo is None:
                sinfo = SubparcelExcelInfo(sector=sec, poligono=pol, parcela=par, subparcela=sub)
                subparcel_map[refcat] = sinfo
            sinfo.rows_count += 1
            if not sinfo.parcela_text_sample:
                sinfo.parcela_text_sample = parcela_text_sample
            if not sinfo.subparcela_sample and subparcela_idx is not None:
                sinfo.subparcela_sample = str(row[subparcela_idx] or "").strip()

    return parent_map, subparcel_map


def fetch_db_parent_keys(connection: pymysql.connections.Connection, schema: str, sector: int) -> set[ParentKey]:
    schema = validate_identifier(schema, "Esquema")
    sector_txt = f"SECTOR {sector}"

    keys: set[ParentKey] = set()
    query = f"SELECT poligono, parcela FROM `{schema}`.`ge_parcelas` WHERE sector = %s"
    with connection.cursor() as cursor:
        cursor.execute(query, (sector_txt,))
        for row in cursor.fetchall():
            pol = normalize_int(row.get("poligono"))
            par = normalize_int(row.get("parcela"))
            if pol is None or par is None or pol <= 0 or par <= 0:
                continue
            keys.add(ParentKey(sector=sector, poligono=pol, parcela=par))
    return keys


def fetch_db_poligono_refcats(connection: pymysql.connections.Connection, schema: str, sector: int) -> set[str]:
    schema = validate_identifier(schema, "Esquema")
    sector_txt = f"SECTOR {sector}"

    refcats: set[str] = set()
    query = (
        f"SELECT pc.refcatPoligono "
        f"FROM `{schema}`.`ge_poligonoscultivo` pc "
        f"JOIN `{schema}`.`ge_parcelas` p ON p.refCat = LEFT(pc.refcatPoligono, 14) "
        f"WHERE p.sector = %s"
    )
    with connection.cursor() as cursor:
        cursor.execute(query, (sector_txt,))
        for row in cursor.fetchall():
            ref = clean_alnum_upper(row.get("refcatPoligono"))
            if ref:
                refcats.add(ref)
    return refcats


def write_parents_csv(
    output_path: Path,
    missing_keys: list[ParentKey],
    excel_map: dict[ParentKey, ParentExcelInfo],
    refcat_prefix: str,
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=[
                "refcat",
                "sector",
                "poligono",
                "parcela",
                "apariciones_excel",
                "parcela_excel_ejemplo",
            ],
        )
        writer.writeheader()

        for key in missing_keys:
            info = excel_map[key]
            writer.writerow(
                {
                    "refcat": f"{refcat_prefix}{key.poligono:03d}{key.parcela:05d}",
                    "sector": f"SECTOR {key.sector}",
                    "poligono": key.poligono,
                    "parcela": key.parcela,
                    "apariciones_excel": info.rows_count,
                    "parcela_excel_ejemplo": info.parcela_text_sample,
                }
            )


def write_subparcels_csv(
    output_path: Path,
    missing_refcats: list[str],
    excel_map: dict[str, SubparcelExcelInfo],
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=[
                "refcat",
                "sector",
                "poligono",
                "parcela",
                "subparcela",
                "apariciones_excel",
                "parcela_excel_ejemplo",
                "subparcela_excel_ejemplo",
            ],
        )
        writer.writeheader()

        for refcat in missing_refcats:
            info = excel_map[refcat]
            writer.writerow(
                {
                    "refcat": refcat,
                    "sector": f"SECTOR {info.sector}",
                    "poligono": info.poligono,
                    "parcela": info.parcela,
                    "subparcela": info.subparcela,
                    "apariciones_excel": info.rows_count,
                    "parcela_excel_ejemplo": info.parcela_text_sample,
                    "subparcela_excel_ejemplo": info.subparcela_sample,
                }
            )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Compara Excel con ge_parcelas o ge_poligonoscultivo y exporta refcats faltantes "
            "segun el sector indicado."
        )
    )
    parser.add_argument(
        "tabla",
        choices=["ge_parcelas", "ge_poligonoscultivo"],
        help="Tabla a comparar contra el Excel.",
    )
    parser.add_argument(
        "--sector",
        type=int,
        required=True,
        choices=[1, 2, 6],
        help="Sector de trabajo. 1->hidrasmart_is_b1, 2/6->hidrasmart_is_b2.",
    )
    parser.add_argument(
        "--env-file",
        type=Path,
        default=Path(".env"),
        help="Ruta al .env con credenciales MySQL.",
    )
    parser.add_argument(
        "--excel",
        type=Path,
        default=Path("ficheros/usuariosParcelasUsos.xlsx"),
        help="Ruta al Excel usuariosParcelasUsos.xlsx.",
    )
    parser.add_argument(
        "--sheet",
        default=None,
        help="Nombre de hoja Excel. Si se omite, usa la primera.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="CSV de salida. Si se omite, se genera en ficheros/.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    env_file = resolve_input_path(args.env_file, "el fichero de entorno")
    excel_file = resolve_input_path(args.excel, "el Excel")

    env = dotenv_values(env_file)
    required_env = ["AZURE_MYSQL_HOST", "AZURE_MYSQL_USER", "AZURE_MYSQL_PASSWORD"]
    missing_env = [key for key in required_env if not env.get(key)]
    if missing_env:
        raise ValueError(f"Faltan variables en .env: {', '.join(missing_env)}")

    schema = sector_to_schema(args.sector)

    temp_pem_path = None
    connection: pymysql.connections.Connection | None = None
    try:
        connection, temp_pem_path = connect_mysql(env)
        refcat_prefix = infer_refcat_prefix(connection, schema, args.sector)

        excel_parent_map, excel_subparcel_map = read_excel_data(
            excel_path=excel_file,
            sheet_name=args.sheet,
            sector=args.sector,
            tabla=args.tabla,
            refcat_prefix=refcat_prefix,
        )

        if args.tabla == "ge_parcelas":
            db_parent_keys = fetch_db_parent_keys(connection, schema, args.sector)
            missing = sorted(set(excel_parent_map.keys()) - db_parent_keys)
        else:
            db_subparcel_refcats = fetch_db_poligono_refcats(connection, schema, args.sector)
            missing = sorted(set(excel_subparcel_map.keys()) - db_subparcel_refcats)
    finally:
        if connection is not None:
            connection.close()
        if temp_pem_path and Path(temp_pem_path).exists():
            Path(temp_pem_path).unlink()

    default_output = Path(f"ficheros/refcats_faltantes_{args.tabla}_sector_{args.sector}.csv")
    output_path = args.output if args.output is not None else default_output
    if not output_path.is_absolute():
        output_path = (env_file.parent / output_path).resolve()

    if args.tabla == "ge_parcelas":
        write_parents_csv(output_path, missing, excel_parent_map, refcat_prefix)
        print(f"Claves unicas en Excel (padre): {len(excel_parent_map)}")
        print(f"Claves en {schema}.ge_parcelas para SECTOR {args.sector}: {len(db_parent_keys)}")
    else:
        write_subparcels_csv(output_path, missing, excel_subparcel_map)
        print(f"Refcats unicos en Excel (subparcelas): {len(excel_subparcel_map)}")
        print(f"Refcats en {schema}.ge_poligonoscultivo para SECTOR {args.sector}: {len(db_subparcel_refcats)}")

    print(f"Refcats faltantes detectados: {len(missing)}")
    print(f"Prefijo refcat inferido: {refcat_prefix}")
    print(f"Esquema usado: {schema}")
    print(f".env usado: {env_file}")
    print(f"Excel usado: {excel_file}")
    print(f"CSV generado: {output_path}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
