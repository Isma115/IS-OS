#!/usr/bin/env python3
"""Busca en Catastro oficial refcats faltantes del Excel.

No modifica el Excel. Genera CSV/TXT con resultados univocos y no resueltos.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import ssl
import sys
import time
import unicodedata
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[3]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
from addons.global_python_scripts.declaraciones import importar_declaraciones as decl  # noqa: E402


DNPPP_URL = (
    "https://ovc.catastro.meh.es/ovcservweb/OVCSWLocalizacionRC/"
    "OVCCallejeroCodigos.asmx/Consulta_DNPPP_Codigos"
)
MUNICIPIOS_URL = (
    "https://ovc.catastro.meh.es/ovcservweb/OVCSWLocalizacionRC/"
    "OVCCallejeroCodigos.asmx/ConsultaMunicipio"
)
DEFAULT_PROVINCIA = "13"
DEFAULT_PROVINCIA_NOMBRE = "CIUDAD REAL"
DEFAULT_OUTPUT_DIR_NAME = "refcats_faltantes_catastro"
REQUEST_DELAY = 0.15


@dataclass(frozen=True)
class MissingRow:
    row_number: int
    sector: int | None
    database: str | None
    poligono: int | None
    parcela: int | None
    subparcela: str
    paraje: str
    parcela_label: str
    fallback_refcat: str


@dataclass(frozen=True)
class CatastroCandidate:
    refcat14: str
    municipio: str
    municipio_code: str
    poligono: str
    parcela: str
    paraje: str


def parse_parcela_label(label: str) -> tuple[int | None, int | None, str]:
    text = decl.normalize_text(label)
    poligono: int | None = None
    parcela: int | None = None
    subparcela = ""

    pol_match = re.search(r"\bPol\s*:?\s*(\d+)", text, flags=re.IGNORECASE)
    if pol_match:
        poligono = int(pol_match.group(1))

    par_match = re.search(r"\bPar\s*:?\s*(\d+)", text, flags=re.IGNORECASE)
    if par_match:
        parcela = int(par_match.group(1))

    sub_match = re.search(r"\bSubPar\s*:?\s*([A-Za-z0-9]+)", text, flags=re.IGNORECASE)
    if sub_match:
        subparcela = decl.normalize_subparcela(sub_match.group(1))

    return poligono, parcela, subparcela


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Busca refcats vacios del Excel en Catastro oficial.")
    parser.add_argument("--excel", default=str(decl.default_excel_path()))
    parser.add_argument("--env", default=None)
    parser.add_argument("--output-dir", default="")
    parser.add_argument(
        "--all-municipios",
        action="store_true",
        help="Si los prefijos conocidos no resuelven, prueba todos los municipios de Ciudad Real.",
    )
    return parser.parse_args()


def normalize_plain(value: Any) -> str:
    text = decl.normalize_text(value).casefold()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "", text)


def output_dir_from_args(args: argparse.Namespace) -> Path:
    if args.output_dir:
        return Path(args.output_dir).expanduser().resolve()
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return decl.script_dir() / DEFAULT_OUTPUT_DIR_NAME / stamp


def find_missing_refcat_rows(excel_path: Path) -> tuple[list[MissingRow], dict[str, Any]]:
    frame = pd.read_excel(excel_path, sheet_name=0)
    parcela_label_column = "PARCELA" if "PARCELA" in frame.columns else decl.find_excel_column(frame, ["PARCELA"])
    columns = {
        "sector": decl.find_excel_column(frame, ["sector"]),
        "poligono": decl.find_excel_column(frame, ["poligono"]),
        "parcela": decl.find_excel_column(frame, ["parcela"]),
        "subparcela": decl.find_excel_column(frame, ["subparcela"]),
        "refcat": decl.find_excel_column(frame, ["refcat"]),
        "paraje": decl.find_excel_column(frame, ["paraje"]),
        "parcela_label": parcela_label_column,
    }
    missing_required = [name for name in ("sector", "poligono", "parcela", "refcat") if columns[name] is None]
    if missing_required:
        raise ValueError("Faltan columnas en el Excel: " + ", ".join(missing_required))

    rows: list[MissingRow] = []
    prefix_counter: Counter[str] = Counter()
    for _index, row in frame.iterrows():
        refcat = decl.normalize_refcat(row.get(columns["refcat"]))
        if refcat:
            if len(refcat) >= 6:
                prefix_counter[refcat[:6]] += 1
            continue

        row_number = int(_index) + 2
        sector = decl.parse_excel_sector(row.get(columns["sector"]))
        parcela_label = decl.normalize_text(row.get(columns["parcela_label"])) if columns["parcela_label"] else ""
        label_poligono, label_parcela, label_subparcela = parse_parcela_label(parcela_label)
        poligono = label_poligono if label_poligono is not None else decl.normalize_int(row.get(columns["poligono"]))
        parcela = label_parcela if label_parcela is not None else decl.normalize_int(row.get(columns["parcela"]))
        raw_subparcela = decl.normalize_subparcela(row.get(columns["subparcela"])) if columns["subparcela"] else ""
        subparcela = label_subparcela or raw_subparcela
        fallback_refcat = decl.build_excel_refcat_candidate_values(poligono, parcela, subparcela or None)
        rows.append(
            MissingRow(
                row_number=row_number,
                sector=sector,
                database=decl.sector_database(sector) if sector is not None else None,
                poligono=poligono,
                parcela=parcela,
                subparcela=subparcela,
                paraje=decl.normalize_text(row.get(columns["paraje"])) if columns["paraje"] else "",
                parcela_label=parcela_label,
                fallback_refcat=fallback_refcat,
            )
        )

    metadata = {
        "total_rows": len(frame),
        "prefix_counter_excel": dict(prefix_counter.most_common()),
    }
    return rows, metadata


def fetch_db_prefixes(env: dict[str, Any]) -> dict[str, dict[str, int]]:
    result: dict[str, dict[str, int]] = {}
    for database in decl.DATABASE_SECTORS:
        connection = None
        temp_pem = None
        try:
            connection, temp_pem = decl.connect_mysql(env, database)
            with connection.cursor() as cursor:
                cursor.execute(
                    """
                    SELECT LEFT(refcatPoligono, 6) AS prefix, COUNT(*) AS total
                    FROM ge_poligonoscultivo
                    WHERE refcatPoligono IS NOT NULL AND refcatPoligono <> ''
                    GROUP BY LEFT(refcatPoligono, 6)
                    ORDER BY total DESC
                    """
                )
                result[database] = {str(row["prefix"]): int(row["total"]) for row in cursor.fetchall()}
        finally:
            decl.close_connection(connection, temp_pem)
    return result


def municipio_code_from_prefix(prefix: str) -> str | None:
    match = re.fullmatch(r"13(\d{3})A", prefix.upper())
    if not match:
        return None
    return match.group(1)


def candidate_municipios_from_prefixes(prefixes: list[str]) -> list[str]:
    codes: list[str] = []
    for prefix in prefixes:
        code = municipio_code_from_prefix(prefix)
        if code and code not in codes:
            codes.append(code)
    return codes


def ssl_context() -> ssl.SSLContext:
    try:
        import certifi

        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return ssl.create_default_context()


def catastro_get_xml(url: str, params: dict[str, str]) -> ET.Element:
    time.sleep(REQUEST_DELAY)
    full_url = f"{url}?{urllib.parse.urlencode(params)}"
    request = urllib.request.Request(full_url, headers={"User-Agent": "HidraSmart-Catastro-Audit/1.0"})
    with urllib.request.urlopen(request, timeout=20, context=ssl_context()) as response:
        body = response.read().decode("utf-8", errors="replace")
    return ET.fromstring(body)


def local_name(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def first_text(element: ET.Element, names: list[str]) -> str:
    wanted = {name.lower() for name in names}
    for item in element.iter():
        if local_name(item.tag).lower() in wanted and item.text:
            return item.text.strip()
    return ""


def element_text(element: ET.Element, name: str) -> str:
    lname = name.lower()
    for child in element:
        if local_name(child.tag).lower() == lname and child.text:
            return child.text.strip()
    return ""


def parse_refcat14_from_rc(rc: ET.Element | None) -> str:
    if rc is None:
        return ""
    pc1 = element_text(rc, "pc1")
    pc2 = element_text(rc, "pc2")
    return decl.normalize_refcat(f"{pc1}{pc2}") if pc1 or pc2 else ""


def first_child_by_name(element: ET.Element | None, name: str) -> ET.Element | None:
    if element is None:
        return None
    lname = name.lower()
    for child in element:
        if local_name(child.tag).lower() == lname:
            return child
    return None


def parse_municipios(root: ET.Element) -> list[tuple[str, str]]:
    municipios: list[tuple[str, str]] = []
    for muni in root.iter():
        if local_name(muni.tag).lower() != "muni":
            continue
        locat = next((child for child in muni if local_name(child.tag).lower() == "locat"), None)
        loine = next((child for child in muni if local_name(child.tag).lower() == "loine"), None)
        name = first_text(locat or muni, ["nm", "nmuni", "denominacion"])
        code = first_text(loine or muni, ["cm", "cmc", "codmun", "municipio"])
        if code and len(code) > 3:
            code = code[-3:]
        if code and name:
            municipios.append((code.zfill(3), name))
    return list(dict.fromkeys(municipios))


def fetch_all_ciudad_real_municipios() -> list[str]:
    try:
        root = catastro_get_xml(MUNICIPIOS_URL, {"Provincia": DEFAULT_PROVINCIA, "Municipio": ""})
    except Exception:
        root = catastro_get_xml(MUNICIPIOS_URL, {"Provincia": DEFAULT_PROVINCIA_NOMBRE, "Municipio": ""})
    return [code for code, _name in parse_municipios(root)]


def query_dnppp(municipio_code: str, poligono: int, parcela: int) -> list[CatastroCandidate]:
    params = {
        "CodigoProvincia": DEFAULT_PROVINCIA,
        "CodigoMunicipio": municipio_code.zfill(3),
        "CodigoMunicipioINE": "",
        "Poligono": str(poligono).zfill(3),
        "Parcela": str(parcela).zfill(5),
    }
    root = catastro_get_xml(DNPPP_URL, params)
    errors = [item.text.strip() for item in root.iter() if local_name(item.tag).lower() == "err" and item.text]
    if errors:
        return []

    candidates: list[CatastroCandidate] = []
    for rcdnp in root.iter():
        if local_name(rcdnp.tag).lower() not in {"rcdnp", "bico"}:
            continue
        rc = next((child for child in rcdnp.iter() if local_name(child.tag).lower() == "rc"), None)
        refcat14 = parse_refcat14_from_rc(rc)
        if not refcat14:
            continue
        dt = next((child for child in rcdnp.iter() if local_name(child.tag).lower() == "dt"), None)
        lorus = next((child for child in rcdnp.iter() if local_name(child.tag).lower() == "lorus"), None)
        paraje_scope = lorus if lorus is not None else rcdnp
        municipio_scope = dt if dt is not None else rcdnp
        paraje = first_text(paraje_scope, ["npa", "ldt", "paraje", "np"])
        municipio = first_text(municipio_scope, ["nm", "nmuni", "municipio"])
        candidates.append(
            CatastroCandidate(
                refcat14=refcat14,
                municipio=municipio,
                municipio_code=municipio_code.zfill(3),
                poligono=str(poligono),
                parcela=str(parcela),
                paraje=paraje,
            )
        )
    unique: dict[str, CatastroCandidate] = {}
    for candidate in candidates:
        unique[candidate.refcat14] = candidate
    return list(unique.values())


def matches_paraje(row: MissingRow, candidate: CatastroCandidate) -> bool:
    expected = normalize_plain(row.paraje)
    actual = normalize_plain(candidate.paraje)
    if not expected or not actual:
        return True
    return expected == actual or expected in actual or actual in expected


def resolve_row(
    row: MissingRow,
    municipio_codes: list[str],
    all_municipios: list[str],
) -> tuple[str, list[CatastroCandidate], str]:
    if row.poligono is None or row.parcela is None:
        return "SIN_POLIGONO_PARCELA", [], "Faltan poligono/parcela."

    tried_codes: list[str] = []
    candidates: list[CatastroCandidate] = []
    for code in municipio_codes:
        tried_codes.append(code)
        candidates.extend(query_dnppp(code, row.poligono, row.parcela))

    if not candidates and all_municipios:
        for code in all_municipios:
            if code in tried_codes:
                continue
            tried_codes.append(code)
            candidates.extend(query_dnppp(code, row.poligono, row.parcela))

    unique_by_refcat = {candidate.refcat14: candidate for candidate in candidates}
    unique = list(unique_by_refcat.values())
    paraje_matches = [candidate for candidate in unique if matches_paraje(row, candidate)]

    if len(paraje_matches) == 1:
        return "UNIVOCO_PARAJE", paraje_matches, ",".join(tried_codes)
    if len(unique) == 1:
        return "UNIVOCO_SIN_VALIDAR_PARAJE", unique, ",".join(tried_codes)
    if not unique:
        return "SIN_RESULTADO", [], ",".join(tried_codes)
    if paraje_matches:
        return "MULTIPLE_CON_PARAJE", paraje_matches, ",".join(tried_codes)
    return "MULTIPLE", unique, ",".join(tried_codes)


def write_csv(path: Path, rows: list[dict[str, Any]], fieldnames: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def main() -> int:
    args = parse_args()
    excel_path = Path(args.excel).expanduser().resolve()
    output_dir = output_dir_from_args(args)
    output_dir.mkdir(parents=True, exist_ok=True)
    env = decl.load_env(decl.resolve_env_file(args.env))

    missing_rows, metadata = find_missing_refcat_rows(excel_path)
    db_prefixes = fetch_db_prefixes(env)
    prefixes = sorted(
        set(metadata["prefix_counter_excel"])
        | {prefix for values in db_prefixes.values() for prefix in values}
    )
    municipio_codes = candidate_municipios_from_prefixes(prefixes)
    all_municipios = fetch_all_ciudad_real_municipios() if args.all_municipios else []

    result_rows: list[dict[str, Any]] = []
    accepted_rows: list[dict[str, Any]] = []
    status_counter: Counter[str] = Counter()
    for index, row in enumerate(missing_rows, 1):
        print(f"{index}/{len(missing_rows)} fila {row.row_number}: pol={row.poligono} parc={row.parcela}", flush=True)
        status, candidates, tried = resolve_row(row, municipio_codes, all_municipios)
        status_counter[status] += 1
        candidate_text = " | ".join(
            f"{candidate.refcat14} ({candidate.municipio_code}, {candidate.paraje})"
            for candidate in candidates
        )
        refcat = candidates[0].refcat14 if status in {"UNIVOCO_PARAJE", "UNIVOCO_SIN_VALIDAR_PARAJE"} and len(candidates) == 1 else ""
        result = {
            "excel_row": row.row_number,
            "sector": row.sector,
            "database": row.database or "",
            "poligono": row.poligono,
            "parcela": row.parcela,
            "subparcela": row.subparcela,
            "paraje_excel": row.paraje,
            "parcela_excel": row.parcela_label,
            "fallback_refcat_13019A": row.fallback_refcat,
            "status": status,
            "refcat_catastro": refcat,
            "candidatos": candidate_text,
            "municipios_probados": tried,
        }
        result_rows.append(result)
        if refcat:
            accepted_rows.append(result)

    fieldnames = [
        "excel_row",
        "sector",
        "database",
        "poligono",
        "parcela",
        "subparcela",
        "paraje_excel",
        "parcela_excel",
        "fallback_refcat_13019A",
        "status",
        "refcat_catastro",
        "candidatos",
        "municipios_probados",
    ]
    write_csv(output_dir / "refcats_faltantes_catastro_todos.csv", result_rows, fieldnames)
    write_csv(output_dir / "refcats_faltantes_catastro_univocos.csv", accepted_rows, fieldnames)
    metadata.update(
        {
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "excel": str(excel_path),
            "missing_rows": len(missing_rows),
            "prefixes_detected": prefixes,
            "municipio_codes_from_prefixes": municipio_codes,
            "all_municipios_enabled": bool(args.all_municipios),
            "status_counter": dict(status_counter),
            "db_prefixes": db_prefixes,
        }
    )
    (output_dir / "resumen.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2), encoding="utf-8")
    lines = [
        "REFCATS FALTANTES - CATASTRO",
        f"Excel: {excel_path}",
        f"Filas sin refcat: {len(missing_rows)}",
        f"Prefijos detectados: {', '.join(prefixes)}",
        f"Codigos municipio probados por defecto: {', '.join(municipio_codes)}",
        f"Busqueda todos municipios Ciudad Real: {'si' if args.all_municipios else 'no'}",
        f"Estados: {dict(status_counter)}",
        f"Univocos aceptados: {len(accepted_rows)}",
        "",
        "Archivos:",
        "- refcats_faltantes_catastro_todos.csv",
        "- refcats_faltantes_catastro_univocos.csv",
        "- resumen.json",
    ]
    (output_dir / "resumen.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Salida: {output_dir}", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
