from contextlib import closing
from datetime import date
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'core'))
import case_ingestion
import document_review
import expedient_service
import gestor_bd
from document_text_service import TextExtraction, get_document_text
from provider_registry import ProviderMatch
from source_analysis import analyse_pdf_pipeline
from test_source_preview import write_pdf

CATALOG = json.loads((ROOT / 'config/proveedores.json').read_text(encoding='utf-8'))
HEAD = ['FACTURA DE ELECTRICIDAD', 'Emisor: Endesa Energía SA Unipersonal',
        'Número de factura: EN20260042', 'Fecha de factura: 03/04/2026',
        'Periodo de facturación: del 01/03/2026 al 31/03/2026',
        'Base imponible: 100,00 EUR', 'IVA: 21,00 EUR', 'TOTAL FACTURA: 121,00 EUR']


def write_boiler_invoice(path, *, known_issuer):
    if known_issuer:
        header = ['Instalaciones Zaragoza S.L.', 'CIF B99091316', 'Factura Número # F260009',
                  'Fecha: 25/05/2026']
        amounts = ['Base imponible: 180,00 EUR', 'IVA: 37,80 EUR', 'TOTAL A PAGAR: 217,80 EUR']
    else:
        header = ['Taller de Prueba SL', 'CIF B00000018', 'Factura Número # A260301',
                  'Fecha: 25/03/2026']
        amounts = ['Base imponible: 262,00 EUR', 'IVA: 55,02 EUR', 'TOTAL A PAGAR: 317,02 EUR']
    write_pdf(path, [header + ['MANTENIMIENTO DE SALAS DE CALDERAS'] + amounts])


def write_lift_invoice(path, issuer, tax_id, month, description):
    write_pdf(path, [[issuer, f'CIF {tax_id}', 'FACTURA', f'Número de factura: AS202600{month}',
                      f'Fecha de factura: 25/0{month}/2026',
                      f'Periodo de facturación: del 01/0{month}/2026 al 25/0{month}/2026',
                      description, 'Base imponible: 100,00 EUR', 'IVA: 21,00 EUR',
                      'TOTAL FACTURA: 121,00 EUR']])


class ScanWorkflowTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.path = self.root / 'factura.pdf'
        self.db = self.root / 'gestion.db'
        gestor_bd.crear_bd(str(self.db))
        self.con = gestor_bd.conectar(str(self.db))
        self.addCleanup(self.con.close)
        community = gestor_bd.obtener_o_crear_comunidad(self.con, 'ALBA', 'Comunidad de ensayo')
        self.case = expedient_service.create_case(self.con, community, name='2026', start_date=date(2026,1,1), end_date=date(2026,12,31))
        expedient_service.link_case_to_period(self.con,self.case.id_case)

    def analyse(self, **args):
        return analyse_pdf_pipeline(self.path, connection=self.con, community_code='ALBA', providers=CATALOG, **args)

    def ingest(self, analysis):
        case_ingestion.add_analysed_document_to_case(self.con, self.case.id_case, source_path=self.path, archive_root=self.root/'archivo', analysis=analysis)
        case_ingestion.finalize_case_source_intake(self.con,self.case.id_case)
        return document_review.list_open_issues(self.con,self.case.id_case)

    def test_confirmed_supplier_outside_the_catalog_is_not_asked_again(self):
        def invoice(filename, month):
            self.path = self.root / filename
            write_pdf(self.path, [['Taller de Prueba SL', 'CIF B00000018', 'FACTURA',
                f'Número de factura: QA202600{month}', f'Fecha de factura: 25/0{month}/2026',
                f'Periodo de facturación: del 01/0{month}/2026 al 25/0{month}/2026',
                'Base imponible: 100,00 EUR', 'IVA: 21,00 EUR', 'TOTAL FACTURA: 121,00 EUR']])

        invoice('primera.pdf', 3)
        self.analyse(forced_provider='Taller de Prueba SL')  # confirmación del gestor
        invoice('segunda.pdf', 4)
        analysis = self.analyse()
        self.assertEqual('provider_learned', analysis.disposition)
        issues = self.ingest(analysis)
        self.assertFalse([issue for issue in issues if issue.code == 'PROVIDER_UNKNOWN'])
        reason = self.con.execute(
            "SELECT eligibility_reason FROM source_documents WHERE original_name='segunda.pdf'"
        ).fetchone()[0]
        self.assertNotEqual('provider_unknown', reason)

    def test_filename_cannot_assign_or_teach_a_supplier(self):
        from lector_pdf import procesar_archivo
        from source_analysis import load_learned_tax_ids

        for month, filename in ((3, 'Tiersan marzo.pdf'), (4, 'Abril.pdf')):
            with self.subTest(filename=filename):
                self.path = self.root / filename
                write_pdf(self.path, [['Taller de Prueba SL', 'CIF B00000018', 'FACTURA',
                    f'Número de factura: QA202600{month}', f'Fecha de factura: 25/0{month}/2026',
                    'Base imponible: 100,00 EUR', 'IVA: 21,00 EUR', 'TOTAL FACTURA: 121,00 EUR']])
                analysis = self.analyse()
                self.assertIsNone(analysis.provider_key)
                if month == 3:
                    self.assertEqual('provider_uncertain', analysis.disposition)
                    self.assertEqual('Tiersan', analysis.candidates['proveedor'])
                    classic = procesar_archivo(str(self.path), 'ALBA', proveedores=CATALOG)
                    self.assertEqual('PROVEEDOR_DUDOSO', classic.get('motivo'))
                    # Sin conexión: la confirmación de ejemplo no debe enseñar nada a la base.
                    manual = analyse_pdf_pipeline(
                        self.path, connection=None, community_code='ALBA', providers=CATALOG,
                        forced_provider='Taller de Prueba SL',
                    )
                    self.assertEqual('Taller de Prueba SL', manual.candidates['proveedor'])
                self.assertNotIn('B00000018', load_learned_tax_ids(self.con))
                issues = self.ingest(analysis)
                document = self.con.execute(
                    "SELECT id_document,provider_key,eligibility_reason FROM source_documents WHERE original_name=?",
                    (filename,),
                ).fetchone()
                self.assertEqual((None, 'provider_unknown'), tuple(document)[1:])
                self.assertTrue(any(i.id_document == document[0] and i.code == 'PROVIDER_UNKNOWN' for i in issues))
                self.assertEqual(0, self.con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
        with closing(gestor_bd.conectar(str(self.db))) as reopened:
            self.assertNotIn('B00000018', load_learned_tax_ids(reopened))

    def test_classic_reader_does_not_assign_the_customer_as_the_issuer(self):
        from lector_pdf import procesar_archivo
        write_pdf(self.path, [['FACTURA', 'Taller de Prueba SL', 'CIF B00000018',
            'Cliente: Ríos Renovables', 'Número de factura: FP202603', 'Fecha de factura: 31/03/2026',
            'Total factura: 121,00 EUR', '31/03/2026 121,00 € BIC']])
        result = procesar_archivo(str(self.path), 'ALBA', proveedores=CATALOG)
        self.assertFalse(result['ok'])
        self.assertIn(result['motivo'], ('PROVEEDOR_DUDOSO', 'PROVEEDOR_NO_IDENTIFICADO'))

    def test_classic_invoice_without_heading_cannot_use_filename_as_issuer(self):
        from lector_pdf import procesar_archivo
        self.path = self.root / 'LEBAL marzo.pdf'
        write_pdf(self.path, [['Taller de Prueba SL', 'CIF B00000018',
                              'Fecha: 25/03/2026', 'Total 121,00 €']])
        result = procesar_archivo(str(self.path), 'ALBA', proveedores=CATALOG)
        self.assertFalse(result['ok'])
        self.assertEqual('PROVEEDOR_DUDOSO', result['motivo'])

    def test_lift_brand_does_not_teach_workshop_tax_id_after_committed_reanalysis(self):
        from lector_pdf import procesar_archivo
        from source_analysis import load_learned_tax_ids

        write_lift_invoice(self.path, 'Taller de Prueba SL', 'B00000018', 3, 'repuesto para ascensor Schindler')
        analysis = self.analyse()
        self.assertIsNone(analysis.provider_key)
        self.assertIn('PROVIDER_UNKNOWN', [issue.code for issue in self.ingest(analysis)])
        classic = procesar_archivo(str(self.path), 'ALBA', proveedores=CATALOG)
        self.assertFalse(classic['ok'])
        case_ingestion.reanalyze_case_documents(self.con, self.case.id_case, archive_root=self.root / 'archivo')
        self.con.commit()
        with closing(gestor_bd.conectar(str(self.db))) as reopened:
            self.assertNotIn('B00000018', load_learned_tax_ids(reopened))
            self.assertEqual(0, reopened.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
            self.assertIn('PROVIDER_UNKNOWN', [i.code for i in document_review.list_open_issues(reopened, self.case.id_case)])

        # La decisión manual sobre una factura tampoco incorpora un nuevo CIF a la entidad verificada.
        self.analyse(forced_provider='SCHINDLER')
        self.con.commit()
        self.assertNotIn('B00000018', load_learned_tax_ids(self.con))

    def test_boiler_maintenance_description_is_not_the_issuer(self):
        from lector_pdf import procesar_archivo
        write_boiler_invoice(self.path, known_issuer=False)
        analysis = self.analyse()
        self.assertIsNone(analysis.provider_key)
        self.assertFalse(analysis.candidates.get('proveedor'))
        self.assertIn('PROVIDER_UNKNOWN', [issue.code for issue in self.ingest(analysis)])
        self.assertEqual(0, self.con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
        classic = procesar_archivo(str(self.path), 'ALBA', proveedores=CATALOG)
        self.assertEqual('PROVEEDOR_NO_IDENTIFICADO', classic.get('motivo'))

        self.path = self.root / 'mayo.pdf'
        write_boiler_invoice(self.path, known_issuer=True)
        control = self.analyse()
        self.assertEqual('MANTENIMIENTOS_ZARAGOZA', control.provider_key)
        self.ingest(control)
        rows = self.con.execute('SELECT num_factura, importe_total FROM facturas').fetchall()
        self.assertEqual([('F260009', 217.80)], [tuple(row) for row in rows])

    def test_probable_issuer_requires_its_own_confirmation(self):
        write_pdf(self.path, [HEAD + ['Consumo facturado: 215 kWh']])
        match = ProviderMatch('ENDESA_LUZ_GENERAL','medium','provider:fuzzy:v1',('endesa','91%'))
        with patch('source_analysis.resolve_provider',return_value=match):
            result=self.analyse()
            self.assertEqual('provider_uncertain',result.disposition)
            issues=self.ingest(result)
            self.assertIn('document.provider',[i.field_name for i in issues])
            self.assertEqual(0,self.con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
            self.assertEqual('high',self.analyse(forced_provider='ENDESA_LUZ_GENERAL').confidence)

    def test_distinct_invoice_numbers_block_accounting(self):
        second=[line.replace('EN20260042','EN20260043') for line in HEAD]
        write_pdf(self.path,[HEAD,second])
        result=self.analyse()
        self.assertEqual('multiple_invoices',result.disposition)
        issues = self.ingest(result)
        self.assertEqual(['MULTIPLE_INVOICES'], [i.code for i in issues])
        with self.assertRaisesRegex(ValueError, 'Separa'):
            document_review.resolve_issue(self.con, issues[0].id_issue, value='invoice', reason='Prueba')
        document_review.resolve_issue(self.con, issues[0].id_issue, value='other', reason='Sustituido por documentos separados')
        self.assertEqual(0,self.con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])

    def test_mixed_pdf_recovers_period_consumption_from_page_five(self):
        from PIL import Image, ImageDraw
        from matplotlib import pyplot as plt
        from matplotlib.backends.backend_pdf import PdfPages
        image=Image.new('RGB',(1400,600),'white')
        ImageDraw.Draw(image).text((40,60),'Consumo facturado: 215 kWh',fill='black')
        with PdfPages(self.path) as pdf:
            for lines in (HEAD, ['Anexo A'], ['Anexo B'], ['Anexo C']):
                fig = plt.figure(figsize=(8, 11))
                for i, line in enumerate(lines):
                    fig.text(.1, .9-i*.045, line)
                pdf.savefig(fig)
                plt.close(fig)
            fig, ax = plt.subplots(figsize=(8, 11))
            ax.imshow(image)
            ax.axis('off')
            pdf.savefig(fig)
            plt.close(fig)
        called=[]
        def read_page(path,first,last):
            called.append((first,last))
            return 'Consumo facturado: 215 kWh' if first==last==5 else ''
        result=self.analyse(provider_detail_extractor=read_page)
        self.assertIn((5,5),called)
        self.assertEqual('215',result.candidates['consumo_kwh'])

    def test_timed_out_file_retries_and_then_reuses_good_result(self):
        self.path.write_bytes(b'controlled sample')
        calls=[]
        def extractor(path,max_pages):
            calls.append(path)
            if len(calls)==1:
                raise TimeoutError('prueba')
            return TextExtraction('Factura recuperada','pdf_text',(1,),{},1,False)
        def read():
            return get_document_text(self.con,self.path,extractor=extractor)
        self.assertEqual('timeout',read().method)
        self.assertEqual('Factura recuperada',read().text)
        self.assertTrue(read().from_cache)
        self.assertEqual(2,len(calls))

    def test_disputed_scan_replaces_old_suggestion_and_preserves_a_manual_value(self):
        from dataclasses import replace
        from invoice_extractors import FieldEvidence
        from source_preview import evidence_for_issue
        write_pdf(self.path, [HEAD + ['Consumo facturado: 215 kWh']])
        first = replace(self.analyse(), confidence='medium')
        def save(analysis):
            return case_ingestion.add_analysed_document_to_case(self.con, self.case.id_case,
                source_path=self.path, archive_root=self.root/'archivo', analysis=analysis).document.id_document
        doc = save(first)
        disputed = FieldEvidence('121', 'low', 'ocr', {'page': 1, 'bbox_norm': [.2,.3,.5,.4],
            'fragment': 'TOTAL FACTURA 121,00 EUR', 'recheck': '127'}, 'field-reread:v1')
        revised = replace(first, field_evidence={**first.field_evidence,'importe_total':disputed})
        save(revised)
        def amount():
            return self.con.execute("SELECT value FROM extraction_candidates WHERE id_document=? AND field_name='importe_total'",(doc,)).fetchone()[0]
        self.assertIsNone(amount())
        self.assertEqual((.2,.3,.5,.4),evidence_for_issue(self.con,doc,'importe_total').bbox_norm)
        issue = next(i for i in document_review.list_open_issues(self.con,self.case.id_case) if i.field_name=='importe_total')
        document_review.resolve_issue(self.con,issue.id_issue,value='121,00',reason='Comprobado en la factura')
        save(revised)
        self.assertEqual('121,00',amount())
