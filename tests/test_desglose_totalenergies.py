from contextlib import closing
from datetime import date
from pathlib import Path
import sys
import sqlite3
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


ELEC = '''ELECTRICIDAD Período facturación: 15.03.2023-15.05.2023
Consumo Período Cantidad Precio Total sin IVA
15.03.2023 - 15.05.2023 215 kWh 0,369845 €/kWh
Regalo 10 kWh -10 kWh Regalo kWh pendientes de aplicar: 0 kWh
Potencia 3,45 kW'''
GAS = '''GAS Período facturación: 20.04.2023-19.06.2023
Consumo Período Cantidad Precio Total sin IVA
20.04.2023 - 19.06.2023 159 kWh 0,14300000 €/kWh
Regalo 35 kWh -35 kWh Disponibilidad
Impuesto sobre Hidrocarburos 159 kWh
IMPORTE TOTAL GAS NATURAL + TASAS E IMPUESTOS 28,59 €
Información adicional: La lectura actual (real) a fecha 19.06.2023 ha sido: 32.343 m³;
El consumo ha sido 15 m³ = 159,00 kWh; factor de conversión (10,6000 kWh/m³)
IMPORTE TOTAL GAS 28,59 €
Consumo medio del código postal 311,10 kWh'''


def parts():
    return {kind: dict(importe_total=value, fecha_inicio=start, fecha_fin=end)
            for kind, value, start, end in (
                ('ELECTRICIDAD', '99,80', '15/03/2023', '15/05/2023'),
                ('GAS', '28,59', '20/04/2023', '19/06/2023'),
                ('MANTENIMIENTO', '27,98', '19/04/2023', '18/06/2023'))}


class TotalEnergiesTest(unittest.TestCase):
    def test_consumo_de_la_fila_fechada_de_cada_suministro(self):
        def extract(elec=ELEC, gas=GAS):
            return _mixed_energy_analysis(None, '\n'.join((COVER, elec, DETAIL, gas))).candidates
        self.assertEqual('215', extract().get('consumo_kwh_electricidad'))
        self.assertEqual('159', extract().get('consumo_kwh_gas'))
        self.assertEqual('0', extract(gas=GAS.replace('159 kWh 0,143', '0 kWh 0,143')).get('consumo_kwh_gas'))
        self.assertNotIn('consumo_kwh_gas', extract(gas=GAS.replace('159 kWh 0,143', '15 m³ 0,143')))
        self.assertNotIn('consumo_kwh_gas', extract(gas=GAS.replace('159 kWh 0,143', '159 €/kWh 0,143')))
        self.assertNotIn('consumo_kwh_gas', extract(gas=GAS.replace('19.06.2023 159', '18.06.2023 159')))
        self.assertNotIn('consumo_kwh_gas', extract(gas=GAS.replace('Regalo 35', '20.04.2023 - 19.06.2023 40 kWh Regalo 35')))

    def test_volumen_solo_de_la_equivalencia_del_consumo_de_gas(self):
        statement = 'El consumo ha sido 15 m³ = 159,00 kWh'
        def extract(replacement):
            gas = GAS.replace(statement, replacement)
            return _mixed_energy_analysis(None, '\n'.join((COVER, ELEC, DETAIL, gas))).candidates
        for phrase in (statement, 'El consumo ha sido: 15 m3 = 159 kWh'):
            self.assertEqual('15', extract(phrase).get('consumo_m3_gas'))
        for phrase in ('Factor de conversión: 10,6000 kWh/m³', 'Lectura del contador: 15 m³',
                       'SERVICIOS Periodo facturación: 20.04.2023-19.06.2023 ' + statement,
                       'El consumo ha sido 15 m³ = 160 kWh', statement + '; El consumo ha sido 16 m³ = 159 kWh'):
            data = extract(phrase)
            self.assertNotIn('consumo_m3_gas', data)
            self.assertEqual('159', data['consumo_kwh_gas'])

    def test_equivalencia_con_millares_y_decimal(self):
        for space in (' ', '\u00a0', '\u202f'):
            gas = GAS.replace('159 kWh 0,143', f'12{space}345 kWh 0,143').replace(
                '15 m³ = 159,00 kWh', f'1{space}234,50 m³ = 12{space}345,00 kWh')
            data = _mixed_energy_analysis(None, '\n'.join((COVER, ELEC, DETAIL, gas))).candidates
            self.assertEqual('12345', data.get('consumo_kwh_gas'))
            self.assertEqual('1234.5', data.get('consumo_m3_gas'))
            wrong = gas.replace('345,00 kWh', '346,00 kWh')
            self.assertNotIn('consumo_m3_gas', _mixed_energy_analysis(None, COVER+'\n'+wrong).candidates)

    def test_importes_propuestos_solo_si_cuadran_los_impuestos(self):
        data = _mixed_energy_analysis(None, COVER + '\n' + DETAIL).candidates
        self.assertEqual('99.80', data.get('importe_electricidad'))
        self.assertEqual('27.98', data.get('importe_servicios'))
        self.assertEqual('19/04/2023 – 18/06/2023', data['periodo_servicios'])
        for bad in (DETAIL.replace('5,22','5,21'), DETAIL.replace('5,22 €','5,22 € IMPORTE TOTAL ELECTRICIDAD + TASAS E IMPUESTOS 98,80 €'), DETAIL.replace('4,86 €','4,86 € Total tasas e impuestos 0,00 €')):
            self.assertNotIn('importe_servicios', _mixed_energy_analysis(None, COVER + '\n' + bad).candidates)

    def test_detalle_en_segunda_pagina_y_fallo_de_ocr(self):
        from document_text_service import TextExtraction
        from source_analysis import analyse_pdf_pipeline
        from unittest.mock import Mock
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'dual.pdf'
            path.write_bytes(b'prueba de portada')
            def analyze(text, detail_reader):
                return analyse_pdf_pipeline(path, connection=None, community_code='ALBA', providers={},
                    text_extractor=lambda *_: TextExtraction(text, 'pdf_text', (1,), {}, 0, False),
                    provider_detail_extractor=detail_reader)
            reader = Mock(side_effect=lambda path, first, last: (ELEC+'\n'+DETAIL) if first==2 else GAS)
            result = analyze(COVER, reader)
            self.assertEqual([(path,2,2),(path,3,3)], [c.args for c in reader.call_args_list])
            self.assertEqual('159', result.candidates.get('consumo_kwh_gas'))
            gas_only = Mock(return_value=GAS)
            self.assertEqual('159', analyze(COVER+'\n'+ELEC+'\n'+DETAIL, gas_only).candidates.get('consumo_kwh_gas'))
            gas_only.assert_called_once_with(path,3,3)
            partial = analyze('\n'.join((COVER, ELEC.replace('215 kWh', '?'), DETAIL, GAS)),
                              Mock(return_value=ELEC+'\n'+DETAIL)).candidates
            self.assertEqual(('215','159','99.80'), tuple(partial[k] for k in (
                'consumo_kwh_electricidad','consumo_kwh_gas','importe_electricidad')))
            self.assertEqual(('99.80','27.98'), tuple(result.candidates[k] for k in ('importe_electricidad','importe_servicios')))
            volume_only = Mock(return_value=GAS)
            initial = '\n'.join((COVER,ELEC,DETAIL,GAS.replace('El consumo ha sido','Sin equivalencia')))
            self.assertEqual('15', analyze(initial, volume_only).candidates.get('consumo_m3_gas'))
            volume_only.assert_called_once_with(path,3,3)
            other_bill = GAS.replace('159 kWh 0,143','158 kWh 0,143').replace('159,00 kWh','158,00 kWh')
            self.assertNotIn('consumo_m3_gas', analyze(initial, Mock(return_value=other_bill)).candidates)
            self.assertEqual('2023-06-21', result.candidates['fecha_factura'])
            fallback = analyze(COVER, Mock(side_effect=TimeoutError('OCR agotado')))
            self.assertEqual('mixed_energy_supply', fallback.disposition)
            self.assertEqual('28.59', fallback.candidates['importe_gas'])
            self.assertNotIn('importe_electricidad', fallback.candidates)
            already_read = Mock(side_effect=AssertionError('El detalle ya consta en el documento'))
            self.assertEqual('27.98', analyze('\n'.join((COVER,ELEC,DETAIL,GAS)), already_read).candidates['importe_servicios'])
            already_read.assert_not_called()

    def test_consumos_en_desglose_nuevo_y_anterior(self):
        import mixed_energy_review as review
        for mode in ('nuevo', 'anterior', 'anterior_kwh', 'corregido', 'descartado', 'cero'):
            legacy = mode == 'anterior'
            luz, gas = (0, 27.5) if mode == 'corregido' else (215, 159)
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as folder:
                root = Path(folder)
                db = root / 'prueba.db'
                gestor_bd.crear_bd(str(db))
                with closing(gestor_bd.conectar(str(db))) as con:
                    community = con.execute("INSERT INTO comunidades(codigo,nombre,num_viviendas) VALUES ('ALBA','Prado Verde',4)").lastrowid
                    con.commit()
                    case = expedient_service.create_case(con, community, name='2023', start_date=date(2023,1,1), end_date=date(2023,12,31))
                    pdf = root / 'dual.pdf'
                    pdf.write_bytes(b'factura de prueba')
                    def ingest(text):
                        return case_ingestion.add_analysed_document_to_case(con, case.id_case, source_path=pdf,
                            archive_root=root/'fuentes', analysis=_mixed_energy_analysis(None, text))
                    complete = '\n'.join((COVER, ELEC, DETAIL, GAS))
                    initial = complete.replace('El consumo ha sido', 'Sin equivalencia') if mode == 'anterior_kwh' else complete
                    ingest(COVER+'\n'+DETAIL if legacy else initial)
                    issue, = document_review.list_open_issues(con, case.id_case)
                    confirmed = parts()
                    if not legacy:
                        confirmed['ELECTRICIDAD']['consumo_kwh'] = str(luz)
                        confirmed['GAS']['consumo_kwh'] = str(gas).replace('.', ',')
                    if mode in ('nuevo', 'cero'):
                        confirmed['GAS']['consumo_m3'] = '15' if mode == 'nuevo' else '0'
                    if mode == 'cero':
                        with self.assertRaises(review.ReviewConfirmationRequired):
                            review.resolve(con,case.id_case,issue.id_issue,parts=confirmed)
                    ids = review.resolve(con,case.id_case,issue.id_issue,parts=confirmed,
                                         justification='Volumen comprobado' if mode == 'cero' else None)
                    ingest(complete)
                    self.assertEqual(ids, review.resolve(con,case.id_case,issue.id_issue,parts=confirmed))
                    rows = con.execute('SELECT tipo_suministro, consumo_total, unidad_consumo FROM facturas').fetchall()
                    self.assertEqual({'ELECTRICIDAD':(luz,'kWh'),'GAS':(gas,'kWh'),'MANTENIMIENTO':(None,None)},
                                     {r[0]:(r[1],r[2]) for r in rows})
                    self.assertEqual(1, con.execute('SELECT count(*) FROM manual_corrections').fetchone()[0])
                with patch.object(excel_generator,'BASE_DIR',root):
                    result = excel_generator.regenerar_historico_revisado(db,community,root)
                self.assertTrue(result['ok'],result['errores'])
                with closing(load_workbook(result['archivo'])) as wb:
                    self.assertEqual(luz,wb['ELECTRICIDAD']['E12'].value)
                    self.assertEqual(gas,wb['GAS']['I12'].value)
                    expected_m3 = {'nuevo': 15, 'anterior': 15, 'anterior_kwh': 15, 'cero': 0}.get(mode)
                    self.assertEqual(expected_m3, wb['GAS']['H12'].value)
                    self.assertIn('=I12', (wb['GAS']['T12'].value, wb['GAS']['U12'].value))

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
                def ingest(text=COVER+'\n'+DETAIL):
                    return case_ingestion.add_analysed_document_to_case(con, case.id_case, source_path=pdf,
                        archive_root=root/'fuentes', analysis=_mixed_energy_analysis(None, text))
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
                swapped = parts()
                swapped['ELECTRICIDAD']['importe_total'], swapped['MANTENIMIENTO']['importe_total'] = '27,98', '99,80'
                with self.assertRaises(review.ReviewConfirmationRequired):
                    resolve(swapped)
                # El fallo del tercer concepto revierte también las dos primeras filas y sus vínculos.
                con.execute("""CREATE TEMP TRIGGER fail_third BEFORE INSERT ON facturas
                    WHEN NEW.tipo_suministro='MANTENIMIENTO' BEGIN SELECT RAISE(FAIL,'prueba de escritura'); END""")
                with self.assertRaises((ValueError, sqlite3.Error)):
                    resolve(parts())
                self.assertEqual(0, con.execute('SELECT COUNT(*) FROM archivos_procesados').fetchone()[0])
                self.assertEqual(0, con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
                con.execute('DROP TRIGGER fail_third')
                resolve(parts())
                resolve(parts())
                ingest()
                self.assertFalse(document_review.list_open_issues(con, case.id_case))
                self.assertFalse(case_ingestion.list_pending_sources(con, case.id_case))
                self.assertEqual(3, con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
                con.commit()
                with patch.object(excel_generator, 'BASE_DIR', root):
                    blocked = excel_generator.regenerar_historico_revisado(db, cd, root)
                self.assertFalse(blocked['ok'])
                self.assertIn('consumo válido', str(blocked['errores']))
                ingest('\n'.join((COVER, ELEC, DETAIL, GAS)))
                self.assertEqual(3, con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
                # Una segunda digitalización puede tener otra huella y el mismo contenido.
                pdf.write_bytes(b'otra digitalizacion del mismo documento')
                ingest()
                other, = document_review.list_open_issues(con, case.id_case)
                with self.assertRaises(review.ReviewConfirmationRequired):
                    review.resolve(con, case.id_case, other.id_issue, parts=parts())
                self.assertEqual(3, con.execute('SELECT COUNT(*) FROM facturas').fetchone()[0])
            with patch.object(excel_generator, 'BASE_DIR', root):
                result = excel_generator.regenerar_historico_revisado(db, cd, root)
            self.assertTrue(result['ok'], result['errores'])
            with closing(load_workbook(result['archivo'])) as wb:
                self.assertEqual(215, wb['ELECTRICIDAD']['E12'].value)
                self.assertEqual(159, wb['GAS']['I12'].value)
                self.assertEqual(15, wb['GAS']['H12'].value)
                self.assertEqual(99.80, wb['ELECTRICIDAD']['H12'].value)
                self.assertEqual(28.59, wb['GAS']['L12'].value)
                self.assertEqual(27.98, wb['OTROS GASTOS']['F10'].value)
