"""Recorre el envío completo: Excel de revisión -> send_to_sheets.py -> Apps Script."""

import csv
import json
import os
import subprocess
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

import requests
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / ".claude/skills/categorizar-gastos-banco/scripts"
HEADER = ["Year", "Month", "Date", "Paid by", "Income/expense", "Amount", "Category",
          "Subcategory", "Common", "Quien se beneficia", "Marin disfruta"]


def movement(day, amount, concept, **extra):
    return {"Year": "2026", "Month": "enero", "Date": day, "Paid by": "Viboras",
            "Income/expense": "Gasto", "Amount": amount, "Category": "Compra",
            "Subcategory": concept, "Common": "No", "Quien se beneficia": "Viboras", **extra}


class EnvioTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.server = subprocess.Popen(["node", str(ROOT / "tests/hoja_simulada.js")],
                                       stdout=subprocess.PIPE, text=True)
        self.addCleanup(self.server.stdout.close)
        self.addCleanup(self.server.wait)
        self.addCleanup(self.server.kill)
        self.url = f"http://127.0.0.1:{int(self.server.stdout.readline())}"

    def excel(self, rows):
        reference = self.dir / "cabecera.csv"
        with reference.open("w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow(HEADER)
        data, out = self.dir / "in.json", self.dir / "revision.xlsx"
        data.write_text(json.dumps({"output_path": str(out), "rows": rows}), encoding="utf-8")
        subprocess.run([sys.executable, str(SCRIPTS / "generate_xlsx.py"), str(data),
                        "--reference", str(reference)], check=True, capture_output=True)
        return out

    def send(self, path, *flags, clave="clave-de-prueba"):
        r = subprocess.run([sys.executable, str(SCRIPTS / "send_to_sheets.py"), *flags,
                            str(path), self.url], capture_output=True, text=True,
                           env={**os.environ, "GASTOS_CLAVE": clave})
        self.assertEqual(r.stderr, "")
        return r.returncode, r.stdout

    def expenses(self):
        return [r for r in requests.get(self.url, timeout=10).json()[1:] if r[2] != ""]

    def test_enviar_dos_veces_no_duplica(self):
        path = self.excel([movement("10/01/2026", "-2,50", "Café"),
                           movement("10/01/2026", "-2,50", "Café"),
                           movement("11/01/2026", "-1.234,56", "+Sofá"),
                           movement("12/01/2026", "-3,00", "A"), movement("13/01/2026", "-4,00", "B"),
                           movement("14/01/2026", "-5,00", "C")])
        code, out = self.send(path)
        self.assertEqual(code, 0, out)
        self.assertIn("OK: 6 filas", out)
        first = self.expenses()
        self.assertEqual(len(first), 7)
        self.assertEqual(first[3][5], -1234.56)
        self.assertEqual(first[3][7], "'+Sofá")
        # Van justo debajo del último gasto, con las fórmulas de su propia fila.
        self.assertEqual([r[10] for r in first], [f"=F{n}" for n in range(2, 9)])
        self.assertEqual([r[0] for r in first], [f"=C{n}" for n in range(2, 9)])

        code, out = self.send(path)
        self.assertEqual(code, 0, out)
        self.assertIn("OK: 0 filas", out)
        self.assertIn("Omitidas 6", out)
        self.assertEqual(self.expenses(), first)

    def test_solo_anade_lo_que_falta(self):
        self.send(self.excel([movement("10/01/2026", "-2,50", "Café")]))
        path = self.excel([movement("10/01/2026", "-2,50", "Otro nombre", Category="Casa"),
                           movement("10/01/2026", "-2,50", "Segundo café"),
                           movement("05/01/2026", "-10,00", "Panadería")])
        _, out = self.send(path)
        self.assertIn("OK: 1 filas", out)
        self.assertIn("ya en la fila 2: 'Pan'", out)
        self.assertEqual(len(self.expenses()), 3)

    def test_celdas_que_excel_convierte_en_fecha_y_numero(self):
        path = self.excel([movement("03/09/2026", "-24,11", "Súper")])
        self.send(path)
        wb = load_workbook(path)
        wb.active["C2"], wb.active["F2"] = datetime(2026, 9, 3), -24.11
        wb.save(path)
        _, out = self.send(path)
        self.assertIn("OK: 0 filas", out)

    def test_sin_la_clave_correcta_no_escribe(self):
        before = self.expenses()
        path = self.excel([movement("10/01/2026", "-2,50", "Café")])
        for clave in ("", "otra"):
            code, out = self.send(path, clave=clave)
            self.assertEqual(code, 1, out)
        self.assertEqual(self.expenses(), before)

    def test_simular_no_escribe(self):
        before = self.expenses()
        _, out = self.send(self.excel([movement("10/01/2026", "-2,50", "Café")]), "--simular")
        self.assertIn("se añadirían 1 filas", out)
        self.assertEqual(self.expenses(), before)

    def test_un_dato_malo_no_deja_el_lote_a_medias(self):
        before = self.expenses()
        good = movement("10/01/2026", "-2,50", "Café")
        for bad in (movement("31/02/2026", "-1,00", "x"), movement("11/01/2026", "-1.234", "x"),
                    movement("11/01/2026", "-1,00", "x", Common="Quizás")):
            code, out = self.send(self.excel([good, bad]))
            self.assertEqual(code, 1, out)
            self.assertIn("ERROR", out)
        self.assertEqual(self.expenses(), before)


if __name__ == "__main__":
    unittest.main()
