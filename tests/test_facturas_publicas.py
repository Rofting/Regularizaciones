import json
import sqlite3
import sys
import tempfile
import unittest
from contextlib import closing
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'core'))
import document_text_service as text_service
import excel_generator
import excel_writer
import gestor_bd
from source_analysis import analyse_pdf_pipeline


class FacturasPublicasTest(unittest.TestCase):
    def analyze(self, text):
        config = json.loads((ROOT / 'config/proveedores.json').read_text(encoding='utf-8'))
        with tempfile.TemporaryDirectory() as folder:
            pdf = Path(folder) / 'documento.pdf'
            pdf.write_bytes(b'PDF de prueba')
            return analyse_pdf_pipeline(pdf, connection=None, community_code='ALBA', providers=config,
                text_extractor=lambda *_: text_service.TextExtraction(text, 'pdf_text', (1,), {}, 0, False),
                provider_detail_extractor=lambda *_: '')

    def test_numero_y_consumo_del_periodo_endesa(self):
        result = self.analyze('Endesa Energía SAU CIF A81948077\nDATOS DE LA FACTURA\nNº de factura: PMR201N0268874\nReferencia: 12344\nFecha emisión factura: 03/06/2022\nPeriodo de facturación: del 30/04/2022 a 31/05/2022\nRESUMEN DE LA FACTURA\nTotal 828,92 €\nConsumo total 5.804 kWh\nConsumo último año 71.612 kWh')
        self.assertEqual('ENDESA_LUZ_GENERAL',result.provider_key)
        self.assertEqual('PMR201N0268874',result.candidates['num_factura'])
        for field in ('consumo_kwh','consumo_total'):
            self.assertEqual(5804,float(result.candidates[field]))

    def test_factura_con_dos_periodos_queda_en_revision(self):
        result=self.analyze('TotalEnergies\nTu factura de energía y servicios\nFactura electricidad y servicios nº XX123\nFactura gas natural nº XX124\nPeriodo facturación elec.: 15.03.2023-15.05.2023\nPeriodo facturación gas: 20.04.2023-19.06.2023\nTotal factura 156,37 €')
        self.assertEqual('mixed_energy_supply',result.disposition)
        self.assertEqual('TotalEnergies',result.candidates['proveedor'])
        self.assertEqual('15/03/2023 – 15/05/2023',result.candidates['periodo_electricidad'])
        self.assertEqual('20/04/2023 – 19/06/2023',result.candidates['periodo_gas'])
        self.assertNotIn('importe_total',result.candidates)
        from document_classifier import is_totalenergies_dual_invoice
        self.assertFalse(is_totalenergies_dual_invoice('TotalEnergies Electricidad y Gas España\nFactura de electricidad\nEmergencias gas natural'))

    def test_importes_duales_solo_informativos_y_conciliados(self):
        portada = (
            'TotalEnergies\n¿Cuánto tengo que pagar?\n156,37 €\n'
            'Factura electricidad y servicios nº XX12 por valor de 127.78 euros\n'
            'Factura gas nº XX13 por valor de 28,59 euros'
        )
        analisis = self.analyze(portada)
        self.assertEqual('mixed_energy_supply', analisis.disposition)
        self.assertEqual('127.78', analisis.candidates['importe_electricidad_y_servicios'])
        self.assertEqual('28.59', analisis.candidates['importe_gas'])
        self.assertEqual('156.37', analisis.candidates['total_documento_conjunto'])
        self.assertIn('127,78 €', analisis.review_message)
        self.assertNotIn('importe_total', analisis.candidates)
        for texto in (portada.replace('156,37', '165,37'),
                      portada.replace('por valor de 28,59', 'base imponible 28,59')):
            with self.subTest(texto=texto):
                self.assertNotIn('importe_gas', self.analyze(texto).candidates)

    def test_agua_con_numero_tachado(self):
        result=self.analyze('OFICINA MUNICIPAL DEL AGUA\nAyuntamiento de Zaragoza\nFACTURA Nº\nen su cuenta el 15-04-2014\nTOTAL RECIBO AYUNTAMIENTO 38,74\nTOTAL A PAGAR AYUNTAMIENTO 38,74\nECOCIUDAD ZARAGOZA\nTOTAL RECIBO E.Z. 22,77\nTOTAL A PAGAR E.Z. 22,77\nTOTAL A PAGAR 61,51\nConsumo (m³) 36\nLectura anterior (m²)\n170\n03-10-13\nÜltima lectura (m²)\n206\n09-01-14')
        self.assertEqual('AGUA_ZARAGOZA',result.provider_key)
        self.assertIn('num_factura',result.required_fields)
        self.assertFalse(result.candidates.get('num_factura'))
        self.assertFalse(result.candidates.get('fecha_factura'))
        self.assertEqual(('2013-10-03','2014-01-09'),tuple(result.candidates[k] for k in ('fecha_inicio','fecha_fin')))
        self.assertEqual(36,float(result.candidates['consumo_m3']))
        self.assertEqual(61.51,float(result.candidates['importe_total']))

    def test_envac_concepto_mensual(self):
        result=self.analyze('ENVAC IBERIA S.A.\nCIF A78779550\nFACTURA\nN.º Factura: CAT/133\nRegistro contable: 444984\nFecha factura: 23/05/2025\nCoste energía eléctrica noviembre de 2024\nBase imponible: 13.698,82 EUR\nIVA: 2.876,75 EUR\nTotal factura: 16.575,57 EUR')
        self.assertEqual(('CAT/133','2024-11-01','2024-11-30'), tuple(result.candidates[k] for k in ('num_factura','fecha_inicio','fecha_fin')))
        self.assertEqual(16575.57,float(result.candidates['importe_total']))

    def test_ocr_preserva_pie_y_lee_imagen_grande(self):
        page=MagicMock(width=600,height=800)
        page.extract_text.return_value='Factura de la llum en el anexo de esta memoria universitaria. Página 155.'
        page.images=[dict(width=570,height=730)]
        doc=MagicMock();doc.__enter__.return_value.pages=[page]
        scanned=SimpleNamespace(text='Nº de factura: PMR201N0268874',status='rapidocr',detail='OK')
        with patch('pdfplumber.open',return_value=doc), patch('lector_pdf.extraer_texto_ocr_con_diagnostico',return_value=scanned):
            text=text_service._default_extract(Path('ejemplo.pdf'),2)
        self.assertEqual('pdf_text_ocr',text.method)
        self.assertIn('155',text.text)
        self.assertIn('PMR201N0268874',text.text)

    def test_historico_portable_sin_plantilla_de_despacho(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'Historico.xlsx'
            excel_writer.crear_plantilla_excel(str(path), codigo='ALBA', nombre='Prado Verde')
            with closing(load_workbook(path)) as book:
                for year, row in [('2024', 15), ('2025', 20)]:
                    sums = {'elec': row}
                    name = excel_writer.crear_hoja_analisis(book, year, sums)
                    self.assertEqual('ANALISIS ' + year, name)
                    excel_writer.actualizar_hoja_resumen(book, year, name, sums)
                    self.assertEqual(f'=ELECTRICIDAD!H{row}', book[name]['H25'].value)
                    self.assertEqual('=SUM(H24:H30)', book[name]['H31'].value)
                summary = book['RESUMEN']
                self.assertEqual(('2024', '2025'), (summary['D8'].value, summary['E8'].value))
                self.assertEqual("='ANALISIS 2025'!H31", summary['E16'].value)
                self.assertEqual('=SUM(D16:E16)', summary['C16'].value)

    def test_excel_con_intervalos_del_mismo_ano(self):
        with tempfile.TemporaryDirectory() as folder:
            root=Path(folder);db=root/'gestion.db';gestor_bd.crear_bd(str(db))
            with closing(sqlite3.connect(db)) as con:
                cd=con.execute("INSERT INTO comunidades(codigo,nombre,num_viviendas) VALUES ('ALBA','Prado Verde',4)").lastrowid
                for name,start,end,total in [('Enero 2022','2022-01-01','2022-01-31',11),('Febrero 2022','2022-02-01','2022-02-28',22)]:
                    period=con.execute('INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin) VALUES(?,?,?,?)',(cd,name,start,end)).lastrowid
                    con.execute('INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,proveedor,fecha_factura,fecha_inicio,fecha_fin,importe_total,consumo_total,unidad_consumo,termino_fijo,termino_variable) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',(cd,period,'ELECTRICIDAD','Endesa',end,start,end,total,55,'kWh',2,3))
                con.execute('INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,proveedor,num_factura,fecha_factura,fecha_inicio,fecha_fin,importe_total) VALUES(?,?,?,?,?,?,?,?,?)',(cd,period,'MANTENIMIENTO','Envac','CAT/133',end,start,end,16575.57))
                con.commit()
            result=excel_generator.regenerar_excel_comunidad('ALBA',ruta_bd=str(db),ruta_excels=str(root/'excel'),project_root=ROOT)
            self.assertTrue(result['ok'],result['errores'])
            self.assertEqual(3,result['filas_escritas'])
            with closing(load_workbook(result['archivo'])) as wb:
                for key,amount in [('P20220101-20220131',11),('P20220201-20220228',22)]:
                    row=excel_writer._encontrar_bloque_año(wb['ELECTRICIDAD'],key)
                    self.assertEqual(amount,wb['ELECTRICIDAD'].cell(row+1,8).value)
                ws=wb['OTROS GASTOS'];col=next(c.column_letter for c in ws[5] if c.value=='P20220201-20220228')
                self.assertEqual(16575.57,ws[f'{col}10'].value)
                self.assertIn('CAT/133',ws[f'{col}10'].comment.text)

