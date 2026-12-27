"""preparar -> decidir -> aprender con un extracto y un histórico inventados."""

import csv
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

SCRIPT = Path(__file__).resolve().parents[1] / ".claude/skills/categorizar-gastos-banco/scripts/extracto.py"
HEADER = ["Year", "Month", "Date", "Paid by", "Income/expense", "Amount", "Category",
          "Subcategory", "Common", "Quien se beneficia"]


class ExtractoTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.datos = self.dir / "skills-data"
        self.datos.mkdir()
        self.csv(self.datos / "historico-gastos.csv", [HEADER] + [
            ["2026", "enero", f"0{d}/01/2026", "Viboras", "Gasto", "-10,00", "Compra", "Mercadona",
             "Sí", "Marin;Viboras"] for d in (1, 2, 3)])

    def csv(self, path, rows, delimiter=","):
        with path.open("w", newline="", encoding="utf-8") as f:
            csv.writer(f, delimiter=delimiter).writerows(rows)

    def run_script(self, *args):
        env = {k: v for k, v in os.environ.items() if not k.startswith("GASTOS_")}
        return subprocess.run([sys.executable, str(SCRIPT), "--datos", str(self.datos), *args],
                              capture_output=True, text=True, env=env)

    def rows(self):
        excel = next((self.dir / "revisiones").glob("*.xlsx"))
        values = list(load_workbook(excel).active.values)
        return excel, [dict(zip(values[0], v)) for v in values[1:]]

    def prepare(self, movements):
        path = self.dir / "banco.csv"
        self.csv(path, [["Tipo", "Fecha de inicio", "Descripción", "Importe", "Comisión", "State"]] + movements)
        result = self.run_script("preparar", str(path), "--cuenta", "revolut-viboras", "--desde", "04/01/2026")
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        return result.stdout

    def movement(self, day, concept, amount, state="COMPLETADO", kind="Pago con tarjeta"):
        return [kind, f"2026-01-{day:02d} 10:00:00", concept, amount, "0.00", state]

    def test_filters_and_categorizes(self):
        out = self.prepare([
            self.movement(4, "Antiguo", "-1.00"),
            self.movement(5, "Mercadona Carabanchel", "-24.11"),
            self.movement(6, "Bar Nuevo", "-3.00"),
            self.movement(7, "Bar Nuevo", "-4.00"),
            self.movement(8, "Recarga de Apple Pay", "100.00", kind="Recargas"),
            self.movement(9, "Netflix", "-8.99", state="PENDIENTE"),
        ])
        _, rows = self.rows()
        self.assertEqual([r["Subcategory"] for r in rows], ["Mercadona", "Bar Nuevo", "Bar Nuevo"])
        self.assertEqual(rows[0]["Amount"], "-24,11")
        self.assertIn("DUDAS (1)", out)
        self.assertIn("EXCLUIDOS (2)", out)

    def test_decision_is_remembered(self):
        self.prepare([self.movement(6, "Bar Nuevo", "-3.00")])
        result = self.run_script("decidir", json.dumps({"D1": {"Category": "Ocio gastronómico"}}))
        self.assertEqual(result.returncode, 0, result.stdout)
        self.assertNotIn("DUDAS", self.prepare([self.movement(7, "Bar Nuevo", "-5.00")]))
        self.assertEqual(self.rows()[1][0]["Category"], "Ocio gastronómico")

    def test_hand_edits_are_kept_and_learned(self):
        self.prepare([self.movement(6, "Bar Nuevo", "-3.00")])
        excel, _ = self.rows()
        book = load_workbook(excel)
        book.active["G2"] = "Cultura"
        book.save(excel)
        self.assertEqual(self.run_script("decidir", '{"D1": {"Category": "Casa"}}').returncode, 1)
        self.assertEqual(self.run_script("aprender", str(excel)).returncode, 0)
        rules = json.loads((self.datos / "reglas.json").read_text(encoding="utf-8"))
        self.assertEqual(rules["bar nuevo"], {"Category": "Cultura"})

    def test_rows_already_in_sheet_and_semicolon_bbva(self):
        path = self.dir / "bbva.csv"
        self.csv(path, [["Fecha", "Concepto", "Movimiento", "Importe"],
                        ["03/01/2026", "Mercadona", "Pago con tarjeta", "-10,00"],
                        ["03/01/2026", "Mercadona", "Pago con tarjeta", "-1.010,50"]], delimiter=";")
        result = self.run_script("preparar", str(path), "--cuenta", "bbva-viboras", "--desde", "01/01/2026")
        self.assertIn("ya en la hoja", result.stdout)
        self.assertEqual([r["Amount"] for r in self.rows()[1]], ["-1010,50"])


if __name__ == "__main__":
    unittest.main()
