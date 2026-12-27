#!/usr/bin/env python3
# noqa: S603
"""Lee el Excel de revisión y envía las filas directamente al Google Sheet via Apps Script.

Usage:
    python3 send_to_sheets.py [--simular] <xlsx_path> <script_url>

El script lee las filas del Excel (ya corregidas por la usuaria), construye
el payload JSON y hace un POST al Apps Script con action=write_batch. El Apps
Script (apps-script/EscribirLote.gs) omite los movimientos que ya están en la
hoja, así que repetir un envío no duplica filas.

La clave de acceso se lee de la variable de entorno GASTOS_CLAVE.

Con --simular no se escribe nada: solo dice qué se añadiría y qué se omitiría.
"""

import argparse
import os
import re
import sys
from datetime import date, datetime
from pathlib import Path

import requests
from openpyxl import load_workbook


COLUMNS_TO_SEND = ["Date", "Paid by", "Income/expense", "Amount", "Category",
                   "Subcategory", "Common", "Quien se beneficia"]


def parse_date(value) -> str:
    """Devuelve YYYY-MM-DD; Excel puede guardar la celda como texto o como fecha."""
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m-%d")
    return datetime.strptime(str(value).strip(), "%d/%m/%Y").strftime("%Y-%m-%d")


def parse_amount(value) -> float:
    """Acepta el número de Excel o el texto europeo de la revisión ("-1.234,56")."""
    if isinstance(value, (int, float)):
        return round(float(value), 2)
    text = re.sub(r"[\s€]", "", str(value)).replace("\u2212", "-")
    # Sin coma, "1.234" podría ser mil o uno coma dos: mejor parar que adivinar.
    if not re.fullmatch(r"[+-]?(\d+|\d{1,3}(\.\d{3})+)(,\d{1,2})?", text) or (
        "." in text and "," not in text
    ):
        raise ValueError(f"importe no reconocido: {value!r}")
    return float(text.replace(".", "").replace(",", "."))


def read_xlsx(xlsx_path: Path) -> list[dict]:
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb.active

    header = [cell.value for cell in ws[1]]
    missing = [c for c in COLUMNS_TO_SEND if c not in header]
    if missing:
        raise ValueError(f"faltan columnas en el Excel: {', '.join(missing)}")

    rows, errors = [], []
    for number, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        values = dict(zip(header, row))
        if all(values[c] in (None, "") for c in COLUMNS_TO_SEND):
            continue
        clean = {c: "" if values[c] is None else str(values[c]).strip() for c in COLUMNS_TO_SEND}
        try:
            clean["Date"] = parse_date(values["Date"])
            clean["Amount"] = parse_amount(values["Amount"])
        except ValueError as e:
            errors.append(f"fila {number}: {e}")
            continue
        rows.append(clean)
    if errors:
        raise ValueError("no se ha enviado nada, corrige el Excel:\n  " + "\n  ".join(errors))
    return rows


def send_batch(rows: list[dict], script_url: str, clave: str, dry_run: bool = False) -> dict:
    # La simulación es otra acción, y no una opción de write_batch, para que un
    # Apps Script que no la conozca la rechace en vez de escribir las filas.
    action = "simulate_batch" if dry_run else "write_batch"
    try:
        resp = requests.post(
            script_url,
            params={"clave": clave},
            json={"action": action, "rows": rows},
            timeout=90,
            allow_redirects=True
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        # Los errores de requests incluyen la URL completa, con la clave dentro
        return {"status": "error", "message": str(e).replace(clave, "***")}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("xlsx_path", type=Path)
    parser.add_argument("script_url")
    parser.add_argument("--simular", action="store_true", help="No escribe; solo muestra qué pasaría")
    args = parser.parse_args()

    if not args.xlsx_path.exists():
        print(f"ERROR: no encuentro el archivo {args.xlsx_path}")
        return 1

    clave = os.environ.get("GASTOS_CLAVE", "").strip()
    if not clave:
        print("ERROR: falta la clave de acceso en la variable GASTOS_CLAVE")
        return 1

    try:
        rows = read_xlsx(args.xlsx_path)
    except ValueError as e:
        print(f"ERROR: {e}")
        return 1
    if not rows:
        print("No hay filas para enviar.")
        return 0

    print(f"{'Simulando el envío de' if args.simular else 'Enviando'} {len(rows)} filas a Google Sheets...")
    result = send_batch(rows, args.script_url, clave, args.simular)

    if result.get("status") == "unauthorized":
        print("ERROR: clave incorrecta. No se ha escrito ninguna fila.")
        return 1
    # Un Apps Script antiguo no devuelve "skipped": no se puede dar por bueno.
    if result.get("status") != "ok" or "skipped" not in result:
        print(f"ERROR: {result.get('message', result)}")
        return 1

    if args.simular:
        print(f"SIMULACIÓN: se añadirían {result['pending']} filas. No se ha escrito nada.")
    else:
        print(f"OK: {result['written']} filas escritas en el Sheet.")
    skipped = result["skipped"]
    if skipped:
        print(f"Omitidas {len(skipped)} que ya estaban en la hoja (misma fecha, pagador e importe):")
        for s in skipped:
            print(f"  {s['date']}  {s['amount']:.2f}  {s['subcategory']!r}"
                  f" -> ya en la fila {s['existing_row']}: {s['existing_subcategory']!r}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
