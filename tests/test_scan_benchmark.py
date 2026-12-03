import json
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from scan_benchmark import compare_samples


class ScanBenchmarkTest(unittest.TestCase):
    def test_strict_cells_errors_and_unnecessary_reviews_have_separate_denominators(self):
        with TemporaryDirectory() as work:
            folder = Path(work)
            book = Workbook()
            sheet = book.active
            sheet.title = "GAS"
            sheet.append(["Feníe", "EN0042", "2026-03-01", "2026-03-31", 121, 159, 15])
            book.save(folder / "output.xlsx")
            fields = ["proveedor", "num_factura", "fecha_inicio", "fecha_fin",
                      "importe_total", "consumo_kwh", "consumo_m3"]
            expected = dict(zip(fields, ["Feníe", "EN0042", "2026-03-01", "2026-03-31", 121, 159, 15]))
            row = {"hoja": "GAS", "valores": expected}
            position = {"hoja": "GAS", "celdas": dict(zip(fields, "A1 B1 C1 D1 E1 F1 G1".split()))}
            def fichas(i, decision, action, rows, expected_rows):
                ref = {"id": i, "proveedor": "Feníe", "origen": "original", "entrada": "imagen",
                       "decision": decision, "completa": decision == "contabilizar", "filas": expected_rows}
                actual = {"id": i, "revision": action, "excel": "output.xlsx",
                          "filas_escritas": len(rows), "filas": rows}
                return ref, actual
            cases = [
                fichas("correcta", "contabilizar", False, [position], [row]),
                fichas("control", "revisar", True, [], []),
                fichas("innecesaria", "contabilizar", True, [], [row]),
                fichas("importe", "contabilizar", False, [position], [{**row, "valores": {**expected, "importe_total": 122}}]),
                fichas("indebida", "revisar", True, [position], []),
                fichas("duplicada", "contabilizar", False, [position, position], [row]),
            ]
            cases[1][0]["completa"] = True
            refs, actuals = zip(*cases)
            result = compare_samples(list(refs), list(actuals), folder)
            group, = result["grupos"]
            self.assertEqual((group["automaticas_correctas"], group["erroneas_en_excel"],
                              group["revision_correcta"], group["revision_innecesaria"]), (1, 3, 1, 1))
            self.assertEqual((group["validas"], group["contabilizadas"]), (5, 4))
            self.assertEqual(group["tasa_error_en_excel"], 3 / 4)
            self.assertEqual(group["cobertura_automatica"], 1 / 5)
            self.assertNotIn("EN0042", json.dumps(result))
            self.assertNotIn("output.xlsx", json.dumps(result))
            with self.assertRaises(ValueError):
                compare_samples(list(refs), list(actuals[:-1]), folder)


    def test_unavailable_original_has_no_score(self):
        entry = {"id": "envac", "proveedor": "Envac", "origen": "sin_original"}
        self.assertEqual(compare_samples([entry], [], Path(".")), {"grupos": [], "sin_original": ["Envac"]})


if __name__ == "__main__":
    unittest.main()
