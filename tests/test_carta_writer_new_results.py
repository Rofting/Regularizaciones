import sys
import tempfile
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
CORE_DIR = PROJECT_ROOT / "core"
if str(CORE_DIR) not in sys.path:
    sys.path.insert(0, str(CORE_DIR))

import gestor_bd
from carta_writer import obtener_todos_los_vecinos_con_repartos


class CartaWriterNewResultsTest(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        path = str(Path(self.directory.name) / "carta.db")
        gestor_bd.crear_bd(path)
        self.connection = gestor_bd.conectar(path)
        self.community = gestor_bd.obtener_o_crear_comunidad(self.connection, "TEST", "Comunidad")
        self.owner = self.connection.execute(
            "INSERT INTO propietarios(id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,?,?)",
            (self.community, "A-1", "Vecino"),
        ).lastrowid
        self.period = self.connection.execute(
            "INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin) VALUES (?,?,?,?)",
            (self.community, "2024-2025", "2024-08-01", "2025-07-31"),
        ).lastrowid
        self.connection.executemany(
            "INSERT INTO lecturas_vecino(id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado) VALUES (?,?,?,?,?)",
            [(self.owner, self.period, "ACS", "2024-08-01", 100), (self.owner, self.period, "ACS", "2025-07-31", 112)],
        )
        self.connection.executemany(
            "INSERT INTO owner_concept_results(id_propietario,id_periodo,concept_key,consumption,billed_cents,actual_cents,difference_cents) VALUES (?,?,?,?,?,?,?)",
            [(self.owner, self.period, "acs_fixed", None, 1000, 900, -100), (self.owner, self.period, "acs_variable", 12, 2000, 2500, 500)],
        )
        self.connection.commit()

    def tearDown(self):
        self.connection.close()
        self.directory.cleanup()

    def test_reads_phase_one_results_when_legacy_repartos_are_empty(self):
        rows = obtener_todos_los_vecinos_con_repartos(self.connection, self.community, self.period, ("acs_variable",))
        self.assertEqual(1, len(rows))
        self.assertEqual(12.0, rows[0]["acs"]["consumo_real"])
        self.assertEqual(20.0, rows[0]["acs"]["importe_cobrado"])
        self.assertEqual(25.0, rows[0]["acs"]["importe_real"])



class CartaChartsTest(unittest.TestCase):
    def test_missing_own_reading_is_distinguished_from_zero(self):
        from consumption_charts import household_bands

        self.assertEqual("Sin lectura propia", household_bands(None, [0, 10]).owner_label("m³"))
        self.assertEqual("Su vivienda: Bajo (0 m³)", household_bands(0, [0, 10]).owner_label("m³"))

    def test_tables_and_signature_precede_all_chart_images(self):
        from docx import Document
        from carta_writer import generar_carta

        concept = {"label": "ACS", "importe_cobrado": 10.0, "importe_real": 12.0, "diferencia": 2.0}
        fixture = {
            "vecino": {"nombre": "Ana", "vivienda": "1 11"},
            "periodo": {"nombre": "2026", "fecha_inicio": "2026-01-01", "fecha_fin": "2026-12-31"},
            "total": {"cobrado": 10.0, "real": 12.0, "diferencia": 2.0},
            "acs": {**concept, "consumo_real": 30.0},
            "identity": {"signature": "Firma de prueba"},
            "consumo_grafica": {"unit": "m³", "owner_consumption": 30, "neighbor_consumptions": [10, 30]},
        }
        with tempfile.TemporaryDirectory() as directory:
            for concepts in ([concept], []):
                with self.subTest(canonical=bool(concepts)):
                    path = Path(directory) / "carta.docx"
                    generar_carta({**fixture, "conceptos": concepts},
                                  str(PROJECT_ROOT / "plantillas" / "Plantilla_Cartas.docx"), str(path))
                    doc = Document(path)
                    blocks = list(doc.element.body)
                    texts = [" ".join(block.xpath(".//w:t/text()")) for block in blocks]
                    signature = texts.index("Firma de prueba")
                    self.assertLess(next(i for i, t in enumerate(texts) if "30 días" in t), signature)
                    self.assertLess(signature, next(i for i, t in enumerate(texts) if "Cobrado y coste real" in t))
                    pictures = [i for i, block in enumerate(blocks) if block.xpath(".//w:drawing")]
                    self.assertEqual(2, sum(len(block.xpath(".//w:drawing")) for block in blocks))
                    self.assertTrue(all(i > signature for i in pictures))
                    if concepts:
                        tables = [[[c.text for c in row.cells] for row in table.rows] for table in doc.tables]
                        self.assertIn([["Concepto", "Cobrado", "Coste real", "Diferencia"],
                                       ["ACS", "10,00 €", "12,00 €", "+ 2,00 €"],
                                       ["TOTAL", "10,00 €", "12,00 €", "+ 2,00 €"]], tables)
                    self.assertIn("Vivienda 1 11", texts[:signature])
                    self.assertTrue(any("Ejercicio 2026" in t for t in texts[:signature]))

    def test_classic_balance_names_the_next_receipt_and_formats_the_unsigned_amount(self):
        from docx import Document
        from carta_writer import _caja_resultado

        for difference, label, amount, action in (
            (2.50, "Total a pagar", "2,50 €", "Se cargará"),
            (-6.50, "Saldo a su favor", "6,50 €", "Se descontará"),
            (0, "Saldo liquidado", "0,00 €", "no requiere ajuste"),
        ):
            with self.subTest(difference=difference):
                document = Document()
                _caja_resultado(document, difference)
                caption, value = document.tables[0].rows[0].cells
                self.assertEqual(caption.paragraphs[0].text, label)
                self.assertIn(action, caption.paragraphs[1].text)
                self.assertEqual(value.text, amount)
                self.assertEqual(value.paragraphs[0].runs[0].font.size.pt, 24)

    def test_each_consumption_series_gets_its_own_chart(self):
        from docx import Document
        from carta_writer import generar_carta

        series = [
            {"title": "Agua caliente sanitaria", "owner_consumption": 72.4,
             "neighbor_consumptions": [20, 50, 72.4, 110], "history": [("2024-2025", 65)],
             "current_label": "2025-2026", "unit": "m³"},
            {"title": "Calefacción", "owner_consumption": 3120,
             "neighbor_consumptions": [900, 3120, 5000], "history": [],
             "current_label": "2025-2026", "unit": "kWh"},
        ]
        data = {
            "vecino": {"nombre": "Ana", "vivienda": "1A"},
            "periodo": {"nombre": "2025-2026", "fecha_inicio": "2025-09-01", "fecha_fin": "2026-08-31"},
            "total": {"cobrado": 0, "real": 0, "diferencia": 0},
            "conceptos": [{"label": "ACS", "importe_cobrado": 10, "importe_real": 12, "diferencia": 2}],
            "consumo_grafica": {"series": series},
        }
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "carta.docx"
            generar_carta(data, str(PROJECT_ROOT / "plantillas" / "Plantilla_Cartas.docx"), str(output))
            document = Document(str(output))
            self.assertEqual(4, len(document.inline_shapes))  # importes, dos tartas y un histórico real
            paragraphs = "\n".join(document.element.body.xpath(".//w:t/text()"))
            self.assertIn("Agua caliente sanitaria", paragraphs)
            self.assertIn("Calefacción", paragraphs)
            self.assertIn("3.120 kWh", paragraphs)
            from docx.table import Table
            elements = document.element.body.xpath(".//w:tbl[w:tr/w:tc/w:p/w:r/w:t='Bajo']")
            self.assertEqual(2, len(elements))
            for element, expected in zip(elements, ("Medio", "Alto")):
                rows = Table(element, document).rows
                marked = [row for row in rows if row.cells[1]._tc.xpath("w:tcPr/w:shd[@w:fill='FDEDEF']")]
                self.assertEqual([expected], [row.cells[1].text for row in marked])
                self.assertIn(f"Su vivienda: {expected}", paragraphs)
            self.assertEqual("Cobrado a cuenta 10,00 €. Coste real 12,00 €.",
                             document.inline_shapes[0]._inline.docPr.get("descr"))
            self.assertIn("30 días", paragraphs)

if __name__ == "__main__":
    unittest.main()
