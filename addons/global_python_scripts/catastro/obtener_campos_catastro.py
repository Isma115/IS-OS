#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import re
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable


API_URL = (
    "https://ovc.catastro.meh.es/OVCServWeb/OVCWcfCallejero/"
    "COVCCallejero.svc/rest/Consulta_DNPRC"
)
CSV_COLUMNS = [
    "refcat",
    "PARCELA",
    "poligono",
    "parcela",
    "subparcela",
    "sector",
    "paraje",
    "municipio",
]
REFCAT_RE = re.compile(r"[A-Za-z0-9]{14,20}")


@dataclass(frozen=True)
class RefcatInput:
    refcat: str
    source: Path
    line: int


@dataclass(frozen=True)
class CatastroRow:
    refcat: str
    poligono: str
    parcela: str
    subparcela: str
    sector: str
    paraje: str
    municipio: str

    @property
    def parcela_excel(self) -> str:
        sector_number = only_digits(self.sector)
        if not sector_number or not self.poligono or not self.parcela or not self.subparcela:
            return ""
        if int(self.poligono) == 0 and int(self.parcela) == 0:
            return ""
        return (
            f"Sec:{int(sector_number)}-"
            f"Pol:{int(self.poligono)}-"
            f"Par{int(self.parcela)}-"
            f"SubPar{self.subparcela}"
        )

    def as_csv_row(self) -> dict[str, str]:
        return {
            "refcat": self.refcat,
            "PARCELA": self.parcela_excel,
            "poligono": self.poligono,
            "parcela": self.parcela,
            "subparcela": self.subparcela,
            "sector": self.sector,
            "paraje": self.paraje,
            "municipio": self.municipio,
        }


def only_digits(value: str) -> str:
    return "".join(ch for ch in value if ch.isdigit())


def normalize_refcat(value: str) -> str:
    return "".join(ch for ch in value.strip().upper() if ch.isalnum())


def iter_refcats(balsas_dir: Path) -> list[RefcatInput]:
    inputs: list[RefcatInput] = []
    for txt_path in sorted(balsas_dir.glob("*.txt")):
        with txt_path.open("r", encoding="utf-8-sig", errors="ignore") as file:
            for line_number, line in enumerate(file, start=1):
                for match in REFCAT_RE.findall(line):
                    refcat = normalize_refcat(match)
                    if refcat:
                        inputs.append(RefcatInput(refcat, txt_path, line_number))
    return inputs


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


def clean_text(value: str | None) -> str:
    return " ".join((value or "").strip().split())


def zfill_int(value: str, width: int) -> str:
    digits = only_digits(value)
    return digits.zfill(width) if digits else ""


def format_subparcela(value: str) -> str:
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


def read_sector_dbf(dbf_path: Path) -> dict[str, str]:
    if not dbf_path.exists():
        return {}

    with dbf_path.open("rb") as file:
        header = file.read(32)
        if len(header) < 32:
            return {}

        record_count = int.from_bytes(header[4:8], "little")
        header_length = int.from_bytes(header[8:10], "little")
        record_length = int.from_bytes(header[10:12], "little")

        fields: list[tuple[str, str, int]] = []
        while True:
            descriptor = file.read(32)
            if not descriptor or descriptor[0] == 0x0D:
                break
            name = descriptor[:11].split(b"\x00", 1)[0].decode("ascii", errors="ignore")
            field_type = chr(descriptor[11])
            length = descriptor[16]
            fields.append((name, field_type, length))

        try:
            refcat_index = next(i for i, (name, _type, _len) in enumerate(fields) if name.upper() == "REFCAT")
            sector_index = next(i for i, (name, _type, _len) in enumerate(fields) if name.upper() == "SECTOR")
        except StopIteration:
            return {}

        file.seek(header_length)
        mapping: dict[str, str] = {}
        for _ in range(record_count):
            record = file.read(record_length)
            if len(record) < record_length or record[:1] == b"*":
                continue

            values: list[str] = []
            offset = 1
            for _name, _field_type, length in fields:
                raw = record[offset : offset + length]
                offset += length
                values.append(decode_dbf_value(raw))

            refcat = normalize_refcat(values[refcat_index])
            sector_value = clean_text(values[sector_index])
            sector_number = only_digits(sector_value)
            if refcat and sector_number:
                mapping[refcat] = f"SECTOR {int(sector_number)}"

        return mapping


def decode_dbf_value(raw: bytes) -> str:
    for encoding in ("utf-8", "cp1252", "latin1"):
        try:
            return raw.decode(encoding).strip()
        except UnicodeDecodeError:
            continue
    return raw.decode("latin1", errors="ignore").strip()


def default_sector_db(script_dir: Path) -> Path:
    return (
        script_dir.parent
        / "Filtrar_parcelas_subparcelas"
        / "ParcelasZZRRPenarroya_por_Sector"
        / "ParcelasZZRRPenarroya_Sector.dbf"
    )


def sector_from_balsa(source: Path) -> str:
    match = re.search(r"balsa\s*([0-9]+)", source.stem, flags=re.IGNORECASE)
    return f"SECTOR {int(match.group(1))}" if match else ""


def find_lorus(dt: ET.Element | None) -> ET.Element | None:
    for path in (
        ("locs", "lors", "lorus"),
        ("locs", "lous", "lorus"),
    ):
        lorus = find_path(dt, *path)
        if lorus is not None:
            return lorus

    if dt is None:
        return None

    for element in dt.iter():
        if local_name(element.tag) == "lorus":
            return element
    return None


def poligono_parcela_from_refcat(refcat: str) -> tuple[str, str]:
    refcat = normalize_refcat(refcat)
    if len(refcat) >= 14 and refcat[5:6].isalpha():
        poligono = refcat[6:9]
        parcela = refcat[9:14]
        if poligono.isdigit() and parcela.isdigit():
            return poligono.zfill(3), parcela.zfill(5)
    return "", ""


def has_zero_poligono_parcela(row: CatastroRow) -> bool:
    try:
        return int(row.poligono) == 0 and int(row.parcela) == 0
    except ValueError:
        return False


def fetch_catastro_xml(
    refcat: str,
    cache_dir: Path,
    timeout: float,
    retries: int,
    delay: float,
    force: bool,
    ssl_context: ssl.SSLContext,
) -> tuple[str, str | None]:
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_path = cache_dir / f"{refcat}.xml"
    if cache_path.exists() and not force:
        return cache_path.read_text(encoding="utf-8", errors="ignore"), None

    params = urllib.parse.urlencode({"RefCat": refcat})
    url = f"{API_URL}?{params}"
    headers = {"User-Agent": "HidraSmart-Catastro/1.0"}
    last_error: str | None = None

    for attempt in range(1, retries + 1):
        try:
            request = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(request, timeout=timeout, context=ssl_context) as response:
                body = response.read().decode("utf-8", errors="replace")
            cache_path.write_text(body, encoding="utf-8")
            if delay > 0:
                time.sleep(delay)
            return body, None
        except (urllib.error.URLError, TimeoutError, OSError) as exc:
            last_error = str(exc)
            if attempt < retries:
                time.sleep(max(delay, 0.5) * attempt)

    if delay > 0:
        time.sleep(delay)
    return "", last_error or "error desconocido"


def build_ssl_context(verify_ssl: bool) -> ssl.SSLContext:
    if not verify_ssl:
        return ssl._create_unverified_context()

    try:
        import certifi
    except ImportError:
        return ssl.create_default_context()

    return ssl.create_default_context(cafile=certifi.where())


def parse_catastro_response(
    refcat: str,
    xml_text: str,
    sector: str,
) -> tuple[list[CatastroRow], str | None]:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return [blank_row(refcat, sector)], f"XML no valido: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return [blank_row(refcat, sector)], "; ".join(errors)

    rows: list[CatastroRow] = []
    for bico in [element for element in root.iter() if local_name(element.tag) == "bico"]:
        rows.extend(rows_from_bico(refcat, bico, sector))

    if not rows:
        for candidate in [element for element in root.iter() if local_name(element.tag) == "rcdnp"]:
            row = row_from_candidate(refcat, candidate, sector)
            if row is not None:
                rows.append(row)

    rows = [
        row
        for row in dedupe_rows(rows)
        if row.poligono and row.parcela and not has_zero_poligono_parcela(row)
    ]
    if rows:
        missing_paraje = [row.refcat for row in rows if not row.paraje]
        if missing_paraje:
            return rows, "Catastro no devolvio paraje para la referencia"
        return rows, None

    return [blank_row(refcat, sector)], "Catastro no devolvio poligono/parcela validos para la referencia"


def rows_from_bico(refcat: str, bico: ET.Element, sector: str) -> list[CatastroRow]:
    bi = first_child(bico, "bi")
    dt = first_child(bi, "dt")
    base_row = row_from_dt(refcat, dt, sector)
    if base_row is None:
        return []

    subparcelas = subparcelas_from_bico(bico)

    return dedupe_rows(
        [
            CatastroRow(
                refcat=base_row.refcat,
                poligono=base_row.poligono,
                parcela=base_row.parcela,
                subparcela=subparcela,
                sector=base_row.sector,
                paraje=base_row.paraje,
                municipio=base_row.municipio,
            )
            for subparcela in subparcelas
        ]
    )


def subparcelas_from_bico(bico: ET.Element) -> list[str]:
    values: list[str] = []
    for spr in [element for element in bico.iter() if local_name(element.tag) == "spr"]:
        values.append(format_subparcela(text_path(spr, "cspr")))

    if not values:
        return ["000A"]

    return list(dict.fromkeys(values))


def row_from_candidate(refcat: str, candidate: ET.Element, sector: str) -> CatastroRow | None:
    return row_from_dt(refcat, first_child(candidate, "dt"), sector)


def row_from_dt(refcat: str, dt: ET.Element | None, sector: str) -> CatastroRow | None:
    lorus = find_lorus(dt)
    cpp = first_child(lorus, "cpp")
    poligono = zfill_int(text_path(cpp, "cpo"), 3)
    parcela = zfill_int(text_path(cpp, "cpa"), 5)
    if not poligono or not parcela:
        poligono, parcela = poligono_parcela_from_refcat(refcat)

    if not poligono or not parcela:
        return None

    return CatastroRow(
        refcat=refcat,
        poligono=poligono,
        parcela=parcela,
        subparcela="000A",
        sector=sector,
        paraje=clean_text(text_path(lorus, "npa")).upper(),
        municipio=clean_text(text_path(dt, "nm")).upper(),
    )


def dedupe_rows(rows: Iterable[CatastroRow]) -> list[CatastroRow]:
    unique: dict[tuple[str, str, str, str, str, str, str], CatastroRow] = {}
    for row in rows:
        key = (
            row.refcat,
            row.poligono,
            row.parcela,
            row.subparcela,
            row.sector,
            row.paraje,
            row.municipio,
        )
        unique.setdefault(key, row)
    return list(unique.values())


def blank_row(refcat: str, sector: str) -> CatastroRow:
    return CatastroRow(
        refcat=refcat,
        poligono="",
        parcela="",
        subparcela="",
        sector=sector,
        paraje="",
        municipio="",
    )


def write_rows(output_path: Path, rows: Iterable[CatastroRow]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        for row in rows:
            writer.writerow(row.as_csv_row())


def csv_has_content(output_path: Path) -> bool:
    return output_path.exists() and output_path.stat().st_size > 0


def read_existing_rows(output_path: Path) -> list[dict[str, str]]:
    if not csv_has_content(output_path):
        return []

    with output_path.open("r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)
        missing_columns = [column for column in CSV_COLUMNS if column not in (reader.fieldnames or [])]
        if missing_columns:
            raise ValueError(f"Faltan columnas en {output_path}: {', '.join(missing_columns)}")
        return [
            {column: clean_text(row.get(column, "")) for column in CSV_COLUMNS}
            for row in reader
            if normalize_refcat(row.get("refcat", ""))
        ]


def load_existing_refcats(output_path: Path) -> set[str]:
    return {
        normalize_refcat(row.get("refcat", ""))
        for row in read_existing_rows(output_path)
        if normalize_refcat(row.get("refcat", ""))
    }


def is_rezagado_row(row: dict[str, str]) -> bool:
    return bool(normalize_refcat(row.get("refcat", ""))) and any(
        not clean_text(row.get(column, ""))
        for column in ("PARCELA", "poligono", "parcela", "paraje")
    )


def load_rezagado_refcats(output_path: Path) -> set[str]:
    return {
        normalize_refcat(row.get("refcat", ""))
        for row in read_existing_rows(output_path)
        if is_rezagado_row(row)
    }


def write_csv_dict_rows(output_path: Path, rows: Iterable[dict[str, str]]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = output_path.with_suffix(f"{output_path.suffix}.tmp")
    with tmp_path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)
    tmp_path.replace(output_path)


def replace_refcat_rows(output_path: Path, refcat: str, rows: Iterable[CatastroRow]) -> None:
    replacement_rows = [row.as_csv_row() for row in rows]
    existing_rows = read_existing_rows(output_path)
    output_rows: list[dict[str, str]] = []
    replaced = False

    for existing_row in existing_rows:
        if normalize_refcat(existing_row.get("refcat", "")) == refcat:
            if not replaced:
                output_rows.extend(replacement_rows)
                replaced = True
            continue
        output_rows.append(existing_row)

    if not replaced:
        output_rows.extend(replacement_rows)

    write_csv_dict_rows(output_path, output_rows)


def append_row(output_path: Path, row: CatastroRow) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    needs_header = not csv_has_content(output_path)
    with output_path.open("a", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=CSV_COLUMNS)
        if needs_header:
            writer.writeheader()
        writer.writerow(row.as_csv_row())
        file.flush()


def write_errors(output_path: Path, errors: list[tuple[str, str, str, int]]) -> None:
    if not errors:
        if output_path.exists():
            output_path.unlink()
        return
    with output_path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=["refcat", "error", "archivo", "linea"])
        writer.writeheader()
        for refcat, error, source, line in errors:
            writer.writerow({"refcat": refcat, "error": error, "archivo": source, "linea": line})


def append_error(output_path: Path, refcat: str, error: str, source: Path, line: int) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    needs_header = not csv_has_content(output_path)
    row = {"refcat": refcat, "error": error, "archivo": str(source), "linea": str(line)}
    if not needs_header and error_row_exists(output_path, row):
        return

    with output_path.open("a", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=["refcat", "error", "archivo", "linea"])
        if needs_header:
            writer.writeheader()
        writer.writerow(row)
        file.flush()


def error_row_exists(output_path: Path, row: dict[str, str]) -> bool:
    with output_path.open("r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file)
        return any(
            clean_text(existing.get("refcat", "")) == row["refcat"]
            and clean_text(existing.get("error", "")) == row["error"]
            and clean_text(existing.get("archivo", "")) == row["archivo"]
            and clean_text(existing.get("linea", "")) == row["linea"]
            for existing in reader
        )


def build_arg_parser() -> argparse.ArgumentParser:
    project_root = Path(__file__).resolve().parents[3]
    script_dir = project_root / "Obtener nuevos campos API"
    ficheros_dir = project_root / "ficheros"
    parser = argparse.ArgumentParser(
        description="Genera un CSV de parcelas consultando la API oficial de Catastro."
    )
    parser.add_argument("--balsas-dir", type=Path, default=script_dir / "balsas")
    parser.add_argument("--output", type=Path, default=ficheros_dir / "parcelas_catastro.csv")
    parser.add_argument("--errors-output", type=Path, default=None)
    parser.add_argument("--cache-dir", type=Path, default=script_dir / ".catastro_cache")
    parser.add_argument("--sector-db", type=Path, default=default_sector_db(script_dir))
    parser.add_argument("--no-sector-db", action="store_true")
    parser.add_argument("--delay", type=float, default=0.35)
    parser.add_argument("--timeout", type=float, default=20.0)
    parser.add_argument("--retries", type=int, default=3)
    parser.add_argument("--limit", type=int, default=0, help="Procesa solo N refcats para pruebas.")
    parser.add_argument("--force", action="store_true", help="Ignora la cache XML local.")
    parser.add_argument(
        "--reprocess-existing",
        action="store_true",
        help="Vuelve a consultar refcats aunque ya existan en el CSV de salida.",
    )
    parser.add_argument(
        "--no-verify-ssl",
        action="store_true",
        help="Desactiva la verificacion SSL solo si tu Python no encuentra certificados.",
    )
    return parser


def main() -> int:
    args = build_arg_parser().parse_args()
    inputs = iter_refcats(args.balsas_dir)
    if args.limit > 0:
        inputs = inputs[: args.limit]

    if not inputs:
        print(f"No se encontraron referencias catastrales en {args.balsas_dir}", file=sys.stderr)
        return 1

    sector_map: dict[str, str] = {}
    if not args.no_sector_db:
        sector_map = read_sector_dbf(args.sector_db)
        if sector_map:
            print(f"Mapa de sectores cargado: {len(sector_map)} refcats desde {args.sector_db}")
        else:
            print("No se cargo mapa de sectores; se usara el numero de balsa como respaldo.")

    errors_output = args.errors_output or args.output.with_name(f"{args.output.stem}_errores.csv")
    existing_refcats = load_existing_refcats(args.output)
    rezagado_refcats = load_rezagado_refcats(args.output)
    complete_existing_refcats = existing_refcats - rezagado_refcats
    if args.reprocess_existing:
        skipped_refcats: set[str] = set()
    else:
        skipped_refcats = complete_existing_refcats

    if complete_existing_refcats and not args.reprocess_existing:
        print(f"Refcats completas ya presentes en el CSV: {len(complete_existing_refcats)}. Se omitiran.")
    if rezagado_refcats and not args.reprocess_existing:
        print(f"Refcats rezagadas en el CSV: {len(rezagado_refcats)}. Se reprocesaran y sustituiran.")

    to_process = [item for item in inputs if item.refcat not in skipped_refcats]
    skipped = len(inputs) - len(to_process)
    total = len(to_process)
    ssl_context = build_ssl_context(verify_ssl=not args.no_verify_ssl)

    if total == 0:
        print(f"No hay referencias nuevas ni rezagadas que consultar. CSV existente: {args.output}")
        return 0

    error_count = 0
    replaced_count = 0
    appended_count = 0
    for index, item in enumerate(to_process, start=1):
        sector = sector_map.get(item.refcat) or sector_from_balsa(item.source)
        should_replace = item.refcat in existing_refcats
        xml_text, fetch_error = fetch_catastro_xml(
            refcat=item.refcat,
            cache_dir=args.cache_dir,
            timeout=args.timeout,
            retries=args.retries,
            delay=args.delay,
            force=args.force,
            ssl_context=ssl_context,
        )

        if fetch_error:
            if not should_replace:
                append_row(args.output, blank_row(item.refcat, sector))
                appended_count += 1
            append_error(errors_output, item.refcat, fetch_error, item.source, item.line)
            error_count += 1
        else:
            parsed_rows, parse_error = parse_catastro_response(item.refcat, xml_text, sector)
            if should_replace:
                replace_refcat_rows(args.output, item.refcat, parsed_rows)
                replaced_count += 1
            else:
                for row in parsed_rows:
                    append_row(args.output, row)
                appended_count += 1
            if parse_error:
                append_error(errors_output, item.refcat, parse_error, item.source, item.line)
                error_count += 1

        if index == 1 or index % 25 == 0 or index == total:
            print(f"{index}/{total} refcats procesadas", flush=True)

    print(f"CSV generado: {args.output}")
    if skipped:
        print(f"Refcats omitidas por estar completas en el CSV: {skipped}")
    if appended_count:
        print(f"Refcats nuevas anadidas: {appended_count}")
    if replaced_count:
        print(f"Refcats sustituidas en el CSV: {replaced_count}")
    if error_count:
        print(f"Errores encontrados: {errors_output} ({error_count})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
