from contextlib import closing
from datetime import date
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'core'))
import case_ingestion
import document_review
import excel_generator
import expedient_service
import gestor_bd
from source_analysis import _mixed_energy_analysis

COVER = '''TotalEnergies
¿Cuánto tengo que pagar?
156,37 €
Fecha emisión: 21.06.2023
Factura electricidad y servicios nº XX12 por valor de 127,78 euros
Factura gas nº XX13 por valor de 28,59 euros
Periodo facturación elec.: 15.03.2023-15.05.2023
Periodo facturación gas: 20.04.2023-19.06.2023'''
DETAIL = '''Total electricidad 94,58 €
Total tasas e impuestos 5,22 €
SERVICIOS Periodo facturación: 19.04.2023-18.06.2023
Total servicios 23,12 €
Total tasas e impuestos 4,86 €
IMPORTE TOTAL ELECTRICIDAD Y SERVICIOS 127,78 €'''


def parts():
    return {kind: dict(importe_total=value, fecha_inicio=start, fecha_fin=end)
            for kind, value, start, end in (
                ('ELECTRICIDAD', '99,80', '15/03/2023', '15/05/2023'),
                ('GAS', '28,59', '20/04/2023', '19/06/2023'),
                ('MANTENIMIENTO', '27,98', '19/04/2023', '18/06/2023'))}


class TotalEnergiesTest(unittest.TestCase):
    def test_importes_propuestos_solo_si_cuadran_los_impuestos(self):
        data = _mixed_energy_analysis(None, COVER + '\n' + DETAIL).candidates
        self.assertEqual('99.80', data.get('importe_electricidad'))
        self.assertEqual('27.98', data.get('importe_servicios'))
        self.assertEqual('19/04/2023 – 18/06/2023', data['periodo_servicios'])
        for bad in (DETAIL.replace('5,22','5,21'), DETAIL.replace('5,22 €','5,22 € IMPORTE TOTAL ELECTRICIDAD + TASAS E IMPUESTOS 98,80 €'), DETAIL.replace('4,86 €','4,86 € Total tasas e impuestos 0,00 €')):
            self.assertNotIn('importe_servicios', _mixed_energy_analysis(None, COVER + '\n' + bad).candidates)

    def test_revision_atomica_y_excel_sin_duplicar(self):
        import mixed_energy_review as review
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            db = root / 'prueba.db'
            gestor_bd.crear_bd(str(db))
            with closing(gestor_bd.conectar(str(db))) as con:
                cd = con.execute("INSERT INTO comunidades(codigo,nombre,num_viviendas) VALUES ('ALBA','Prado Verde',4)").lastrowid
                con.commit()
                case = expedient_service.create_case(con, cd, name='2023', start_date=date(2023,1,1), end_date=date(2023,12,31))
                pdf = root / 'factura.pdf'
                pdf.write_bytes(b'prueba documental')
                def ingest():
                    return case_ingestion.add_analysed_document_to_case(con, case.id_case, source_path=pdf,
                        archive_root=root/'fuentes', analysis=_mixed_energy_analysis(None, COVER+'\n'+DETAIL))
                ingest()
                issue, = document_review.list_open_issues(con, case.id_case)
                self.assertEqual('156.37', review.details(con, issue.id_issue)['total_documento_conjunto'])
                def resolve(values):
                    return review.resolve(con, case.id_case, issue.id_issue, parts=values)
                bad = parts()
                bad['ELECTRICIDAD']['importe_total'] = '99,79'
                with self.assertRaises(ValueError):
                    resolve(bad)
                self.assertEqual(0, con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
                self.assertEqual(1, len(document_review.list_open_issues(con, case.id_case)))
                resolve(parts())
                resolve(parts())
                ingest()
                self.assertFalse(document_review.list_open_issues(con, case.id_case))
                self.assertFalse(case_ingestion.list_pending_sources(con, case.id_case))
                self.assertEqual(3, con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
            with patch.object(excel_generator, 'BASE_DIR', root):
                result = excel_generator.regenerar_historico_revisado(db, cd, root)
            self.assertTrue(result['ok'], result['errores'])
            with closing(load_workbook(result['archivo'])) as wb:
                self.assertEqual(99.80, wb['ELECTRICIDAD']['H12'].value)
                self.assertEqual(28.59, wb['GAS']['L12'].value)
                self.assertEqual(27.98, wb['OTROS GASTOS']['F10'].value)
