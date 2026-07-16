from __future__ import annotations

import argparse
import re
import tempfile
from collections import Counter, defaultdict
from pathlib import Path

import pymysql
from dotenv import dotenv_values
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[3]
EXCEL_PATH = ROOT / "Importar declaraciones" / "2usuariosParcelasUsos 1_con_refcat.xlsx"
ENV_PATH = ROOT / ".env"
OUTPUT_PATH = ROOT / "Importar declaraciones" / "parcelas_balsa_equivocada.txt"

SHEET_NAME = "listadoSuperficiesUsos"
DATABASES = {
    "b1": "hidrasmart_is_b1",
    "b2": "hidrasmart_is_b2",
    "b3": "hidrasmart_is_b3",
    "b4": "hidrasmart_is_b4",
    "b5": "hidrasmart_is_b5",
}
SECTOR_TO_BALSA = {
    "1": "b1",
    "2": "b2",
    "6": "b2",
    "3": "b3",
    "4": "b4",
    "5": "b5",
}


def normalize_refcat(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip().upper()


def normalize_sector(value: object) -> str:
    if value is None:
        return ""
    match = re.search(r"\d+", str(value))
    return match.group(0) if match else str(value).strip()


def iter_chunks(values: list[str], size: int = 700):
    for start in range(0, len(values), size):
        yield values[start : start + size]


def load_expected_balsas(excel_path: Path) -> tuple[dict[str, str], Counter]:
    workbook = load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[SHEET_NAME]
    headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
    refcat_idx = headers.index("refcat")
    sector_idx = headers.index("sector")

    refcat_balsas: dict[str, Counter] = defaultdict(Counter)
    stats = Counter()

    for row in sheet.iter_rows(min_row=2, values_only=True):
        stats["excel_rows"] += 1
        refcat = normalize_refcat(row[refcat_idx])
        if not refcat:
            stats["empty_refcat_rows"] += 1
            continue

        sector = normalize_sector(row[sector_idx])
        expected_balsa = SECTOR_TO_BALSA.get(sector)
        if not expected_balsa:
            stats[f"unknown_sector:{sector}"] += 1
            continue

        refcat_balsas[refcat][expected_balsa] += 1

    conflicts = {
        refcat: counts for refcat, counts in refcat_balsas.items() if len(counts) > 1
    }
    if conflicts:
        raise RuntimeError(
            "Hay refcats con más de una balsa esperada en el Excel: "
            + ", ".join(sorted(conflicts)[:20])
        )

    expected = {refcat: next(iter(counts)) for refcat, counts in refcat_balsas.items()}
    stats["unique_excel_refcats"] = len(expected)
    workbook.close()
    return expected, stats


def connect(database: str, env: dict[str, str], ca_path: str):
    return pymysql.connect(
        host=env["AZURE_MYSQL_HOST"],
        user=env["AZURE_MYSQL_USER"],
        password=env["AZURE_MYSQL_PASSWORD"],
        port=int(env.get("AZURE_MYSQL_PORT") or 3306),
        database=database,
        ssl={"ca": ca_path},
        charset="utf8mb4",
        connect_timeout=15,
        read_timeout=60,
        cursorclass=pymysql.cursors.DictCursor,
    )


def fetch_actual_balsas(refcats: list[str], env: dict[str, str], ca_path: str) -> dict[str, set[str]]:
    actual: dict[str, set[str]] = defaultdict(set)
    for balsa, database in DATABASES.items():
        with connect(database, env, ca_path) as connection:
            with connection.cursor() as cursor:
                for chunk in iter_chunks(refcats):
                    placeholders = ",".join(["%s"] * len(chunk))
                    cursor.execute(
                        f"SELECT refCat FROM ge_parcelas WHERE refCat IN ({placeholders})",
                        chunk,
                    )
                    for row in cursor.fetchall():
                        refcat = normalize_refcat(row["refCat"])
                        if refcat:
                            actual[refcat].add(balsa)
    return actual


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Audita parcelas cuya balsa real no coincide con la balsa esperada del Excel."
    )
    parser.add_argument("--excel", type=Path, default=EXCEL_PATH, help="Excel de usuariosParcelasUsos con refcat y sector.")
    parser.add_argument("--env", type=Path, default=ENV_PATH, help="Ruta del .env del proyecto.")
    parser.add_argument("--output", type=Path, default=OUTPUT_PATH, help="Ruta del TXT de salida.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    expected, stats = load_expected_balsas(args.excel)
    refcats = sorted(expected)

    env = dotenv_values(args.env)
    certificate = env.get("PEM_CERTIFICATE_DDBB")
    if not certificate:
        raise RuntimeError(f"Falta PEM_CERTIFICATE_DDBB en el .env: {args.env}")

    with tempfile.NamedTemporaryFile("w", delete=True) as cert_file:
        cert_file.write(certificate)
        cert_file.flush()
        actual = fetch_actual_balsas(refcats, env, cert_file.name)

    wrong_rows: list[tuple[str, str, str]] = []
    for refcat, expected_balsa in expected.items():
        for actual_balsa in actual.get(refcat, set()):
            if actual_balsa != expected_balsa:
                wrong_rows.append((actual_balsa, expected_balsa, refcat))

    balsa_order = {balsa: index for index, balsa in enumerate(DATABASES)}
    wrong_rows.sort(key=lambda item: (balsa_order[item[0]], balsa_order[item[1]], item[2]))

    output_path = args.output.expanduser()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        "\n".join(f"({refcat}) {actual_balsa} -> {expected_balsa}" for actual_balsa, expected_balsa, refcat in wrong_rows)
        + ("\n" if wrong_rows else ""),
        encoding="utf-8",
    )

    print(f"Excel filas: {stats['excel_rows']}")
    print(f"Refcats Excel únicos con sector válido: {stats['unique_excel_refcats']}")
    print(f"Filas Excel sin refcat: {stats['empty_refcat_rows']}")
    print(f"Refcats encontrados en ge_parcelas: {len(actual)}")
    print(f"Refcats Excel no encontrados en ninguna ge_parcelas: {len(set(expected) - set(actual))}")
    print(f"Líneas generadas: {len(wrong_rows)}")
    print(f"Salida: {output_path}")


if __name__ == "__main__":
    main()
