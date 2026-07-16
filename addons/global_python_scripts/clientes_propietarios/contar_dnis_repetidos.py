#!/usr/bin/env python3
"""Cuenta DNIs repetidos en un fichero SQL.

Soporta sentencias INSERT del estilo:
INSERT INTO ... (col1, dni, col3) VALUES (..., '12345678A', ...);
"""

from __future__ import annotations

import argparse
from collections import Counter
from pathlib import Path
import re


def split_sql_statements(sql_text: str) -> list[str]:
    statements: list[str] = []
    chunk: list[str] = []
    in_string = False
    i = 0

    while i < len(sql_text):
        ch = sql_text[i]
        chunk.append(ch)

        if ch == "'":
            if in_string and i + 1 < len(sql_text) and sql_text[i + 1] == "'":
                chunk.append(sql_text[i + 1])
                i += 1
            else:
                in_string = not in_string
        elif ch == ";" and not in_string:
            stmt = "".join(chunk).strip()
            if stmt:
                statements.append(stmt)
            chunk = []
        i += 1

    tail = "".join(chunk).strip()
    if tail:
        statements.append(tail)
    return statements


def find_matching_paren(text: str, open_idx: int) -> int:
    depth = 0
    in_string = False
    i = open_idx
    while i < len(text):
        ch = text[i]
        if ch == "'":
            if in_string and i + 1 < len(text) and text[i + 1] == "'":
                i += 1
            else:
                in_string = not in_string
        elif not in_string:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    return i
        i += 1
    raise ValueError("No se encontró paréntesis de cierre.")


def split_sql_csv(text: str) -> list[str]:
    parts: list[str] = []
    buf: list[str] = []
    in_string = False
    depth = 0
    i = 0

    while i < len(text):
        ch = text[i]
        if ch == "'":
            buf.append(ch)
            if in_string and i + 1 < len(text) and text[i + 1] == "'":
                buf.append(text[i + 1])
                i += 1
            else:
                in_string = not in_string
        elif not in_string and ch == "(":
            depth += 1
            buf.append(ch)
        elif not in_string and ch == ")":
            depth -= 1
            buf.append(ch)
        elif not in_string and depth == 0 and ch == ",":
            parts.append("".join(buf).strip())
            buf = []
        else:
            buf.append(ch)
        i += 1

    if buf:
        parts.append("".join(buf).strip())
    return parts


def normalize_sql_value(value: str) -> str | None:
    v = value.strip()
    if not v or v.upper() == "NULL":
        return None
    if v.startswith("'") and v.endswith("'"):
        v = v[1:-1].replace("''", "'")
    return v.strip() or None


def extract_dnis_from_insert(statement: str) -> list[str]:
    raw = statement.strip()
    upper_raw = raw.upper()
    insert_pos = upper_raw.find("INSERT INTO")
    if insert_pos == -1:
        return []

    s = raw[insert_pos:]
    upper = s.upper()

    values_match = re.search(r"\bVALUES\b", upper)
    if not values_match:
        return []
    values_pos = values_match.start()

    first_paren = s.find("(")
    if first_paren == -1 or first_paren > values_pos:
        return []
    cols_end = find_matching_paren(s, first_paren)
    columns = [c.strip().strip("`") for c in split_sql_csv(s[first_paren + 1 : cols_end])]

    values_paren = s.find("(", values_pos)
    if values_paren == -1:
        return []
    values_end = find_matching_paren(s, values_paren)
    values = split_sql_csv(s[values_paren + 1 : values_end])

    if len(columns) != len(values):
        return []

    dnis: list[str] = []
    for col, raw_value in zip(columns, values):
        if col.lower() == "dni":
            dni = normalize_sql_value(raw_value)
            if dni:
                dnis.append(dni)
    return dnis


def count_repeated_dnis(sql_path: Path) -> Counter[str]:
    text = sql_path.read_text(encoding="utf-8")
    statements = split_sql_statements(text)
    counter: Counter[str] = Counter()
    for stmt in statements:
        for dni in extract_dnis_from_insert(stmt):
            counter[dni] += 1
    return counter


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Cuenta DNIs repetidos en un fichero SQL.")
    parser.add_argument("--input", help="Ruta del fichero .sql (opcional)")
    parser.add_argument("--min-count", type=int, default=2, help="Frecuencia mínima para mostrar")
    parser.add_argument("--top", type=int, default=20, help="Máximo de DNIs a listar")
    return parser.parse_args()


def resolve_sql_path(input_arg: str | None) -> Path:
    if input_arg:
        return Path(input_arg)

    script_dir = Path(__file__).resolve().parent
    preferred = script_dir / "inserts_aw_clientes.sql"
    if preferred.exists():
        return preferred

    sql_files = sorted(script_dir.glob("*.sql"))
    if len(sql_files) == 1:
        return sql_files[0]
    if not sql_files:
        raise FileNotFoundError(
            f"No se encontró ningún .sql junto al script en: {script_dir}"
        )
    raise ValueError(
        "Hay varios .sql junto al script. Indica uno con --input."
    )


def main() -> None:
    args = parse_args()
    sql_path = resolve_sql_path(args.input)
    if not sql_path.exists():
        raise FileNotFoundError(f"No existe el fichero: {sql_path}")

    counter = count_repeated_dnis(sql_path)
    repeated = [(dni, n) for dni, n in counter.items() if n >= args.min_count]
    repeated.sort(key=lambda x: (-x[1], x[0]))

    total_dnis = sum(counter.values())
    unique_dnis = len(counter)
    repeated_distinct = len(repeated)
    repeated_rows = sum(n for _, n in repeated)

    print(f"Fichero: {sql_path}")
    print(f"DNIs totales encontrados: {total_dnis}")
    print(f"DNIs únicos: {unique_dnis}")
    print(f"DNIs repetidos (distintos): {repeated_distinct}")
    print(f"Registros involucrados en repetidos: {repeated_rows}")

    if not repeated:
        print("No hay DNIs repetidos con el umbral indicado.")
        return

    print("")
    print(f"Top {min(args.top, len(repeated))} DNIs repetidos (dni -> veces):")
    for dni, n in repeated[: args.top]:
        print(f"{dni} -> {n}")


if __name__ == "__main__":
    main()
