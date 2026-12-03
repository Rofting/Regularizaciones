import json
from contextlib import closing
from datetime import date
from pathlib import Path
import sys
import tempfile
import unittest

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'core'))
import case_ingestion
import document_review
import excel_generator
import expedient_service
import gestor_bd
from source_analysis import analyse_pdf_pipeline
from test_source_preview import write_pdf


# Expected destination for gas and electricity respectively.
# None is an existing provider review. 'conflict' requires a supply review.
SUPPLIERS = (
    ('Endesa Energía SA Unipersonal', None, 'ELECTRICIDAD'),
    ('Energía XXI Comercializadora de Referencia', 'conflict', 'ELECTRICIDAD'),
    ('Baser Comercializadora de Referencia', 'GAS', 'conflict'),
    ('Naturgy Clientes S.A.U.', 'GAS', None),
    ('Ríos Renovables', 'conflict', 'conflict'),
    ('TotalEnergies Electricidad y Gas España, S.A.U.', None, 'ELECTRICIDAD'),
    ('Feníe Energía', 'conflict', 'ELECTRICIDAD'),
)


class InvoiceSupplyReviewTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.providers = json.loads((ROOT / 'config/proveedores.json').read_text(encoding='utf-8'))

    def test_supply_in_fourteen_pdfs_through_the_regenerated_workbook(self):
        for supplier, gas, electricity in SUPPLIERS:
            for printed, expected in (('GAS NATURAL', gas), ('ELECTRICIDAD', electricity)):
                with self.subTest(supplier=supplier, printed=printed), tempfile.TemporaryDirectory() as folder:
                    self.check_invoice(Path(folder), supplier, printed, expected)

    def check_invoice(self, root, supplier, printed, expected):
        pdf = root / 'documento.pdf'
        write_pdf(pdf, [[
            f'FACTURA DE {printed}', f'Emisor: {supplier}', 'Cliente: Comunidad de prueba',
            'Número de factura: SUM20260042', 'Fecha de factura: 03/04/2026',
            'Periodo de facturación: del 01/03/2026 al 31/03/2026',
            f'Consumo de {printed}: 438 kWh', 'Base imponible: 100,00 EUR',
            'IVA: 21,00 EUR', 'TOTAL FACTURA: 121,00 EUR',
        ]])
        db = root / 'gestion.db'
        gestor_bd.crear_bd(str(db))
        with closing(gestor_bd.conectar(str(db))) as con:
            community = gestor_bd.obtener_o_crear_comunidad(con, 'ALBA', 'Comunidad de ensayo')
            case = expedient_service.create_case(con, community, name='2026',
                start_date=date(2026, 1, 1), end_date=date(2026, 12, 31))
            expedient_service.link_case_to_period(con, case.id_case)
            result = analyse_pdf_pipeline(pdf, connection=con, community_code='ALBA', providers=self.providers)
            con.commit()
            def ingest():
                return case_ingestion.add_analysed_document_to_case(con, case.id_case,
                    source_path=pdf, archive_root=root / 'archivo', analysis=result)
            ingest()
            case_ingestion.finalize_case_source_intake(con, case.id_case)
            issues = document_review.list_open_issues(con, case.id_case)
            if expected == 'conflict':
                self.assertEqual(['tipo_suministro'], [issue.field_name for issue in issues])
                self.assertIn('catálogo', issues[0].message)
                self.assertFalse(result.candidates.get('tipo_suministro'))
            elif expected is None:
                self.assertTrue(issues)
            else:
                self.assertFalse(issues)
            sheet = expected if expected in ('GAS', 'ELECTRICIDAD') else None
            self.check_book(con, db, root, sheet)
            if supplier == 'Feníe Energía' and printed == 'GAS NATURAL':
                document_review.resolve_issue(con, issues[0].id_issue, value='GAS',
                                              reason='Gas natural confirmado en el PDF')
                ingest()
                case_ingestion.finalize_case_source_intake(con, case.id_case)
                self.assertFalse(document_review.list_open_issues(con, case.id_case))
                self.check_book(con, db, root, 'GAS')

    def check_book(self, con, db, root, expected):
        count = int(expected is not None)
        self.assertEqual(count, con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
        exported = excel_generator.regenerar_excel_comunidad('ALBA', ruta_bd=str(db),
            ruta_excels=str(root / 'excel'), project_root=ROOT, log=lambda _: None)
        self.assertTrue(exported['ok'], exported['errores'])
        self.assertEqual(count, exported['filas_escritas'])
        with closing(load_workbook(exported['archivo'], read_only=True, data_only=True)) as book:
            matches = [sheet for sheet in ('GAS', 'ELECTRICIDAD', 'OTROS GASTOS')
                       for row in book[sheet].values for value in row if value == 121]
        self.assertEqual([expected] if expected else [], matches)

    def test_only_declared_supplies_can_contradict_the_profile(self):
        from invoice_extractors import invoice_supply_conflict
        for text, profile in (
            ('FACTURA DE ELECTRICIDAD\nEmisor: Electricidad y Gas España\nAverías de gas natural', 'ELECTRICIDAD'),
            ('FACTURA\nEmisor: Servicios de Gas Natural\nCoste energía eléctrica noviembre', 'MANTENIMIENTO'),
            ('Factura de mantenimiento de caldera de gas', 'MANTENIMIENTO'),
            ('Factura de gasóleo', 'GASOLEO'),
        ):
            with self.subTest(text=text):
                self.assertIsNone(invoice_supply_conflict(text, profile))
        for text in ('Factura de la luz', 'Tipo de suministro: electricidad',
                     'Factura rectificativa de energía eléctrica', 'Factura de gas y luz'):
            with self.subTest(text=text):
                self.assertIn('ELECTRICIDAD', invoice_supply_conflict(text, 'GAS'))

    def test_classic_import_returns_a_reviewable_invoice(self):
        from lector_pdf import procesar_archivo
        from source_analysis import analyse_pdf
        with tempfile.TemporaryDirectory() as folder:
            pdf = Path(folder) / 'documento.pdf'
            write_pdf(pdf, [['Factura de gas natural', 'Ríos Renovables', 'TOTAL FACTURA: 121,00 EUR']])
            result = procesar_archivo(str(pdf), 'ALBA', proveedores=self.providers)
            self.assertFalse(result['ok'])
            self.assertEqual('SUMINISTRO_NO_COINCIDE', result['motivo'])
            analysis = analyse_pdf(pdf, pdf_processor=lambda *_: result)
            self.assertEqual('invoice', analysis.kind)
            self.assertEqual('RIOS_RENOVABLES', analysis.provider_key)
            self.assertIn('tipo_suministro', analysis.required_fields)
            self.assertIsNone(analysis.candidates['tipo_suministro'])
