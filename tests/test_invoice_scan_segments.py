import sys
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'core'))
import invoice_extractors as invoice

class ScanSegmentsTest(unittest.TestCase):
    period = '01/03/2026 – 31/03/2026'

    def kwh(self, rows):
        text = 'ELECTRICIDAD PERIODO DE FACTURACION: 01/03/2026 - 31/03/2026 CONSUMO ' + rows + ' POTENCIA'
        return invoice.extract_totalenergies_period_kwh(text, 'ELECTRICIDAD', self.period)

    def test_previous_period_never_beats_current_total(self):
        for label in ('periodo anterior', 'mes pasado', 'facturación previa'):
            old = f'Consumo {label}: 800 kWh'
            self.assertEqual(invoice.period_consumption(old, 'consumo_kwh')[0], 'excluded')
            for lines in ((old, 'Consumo total 120 kWh'), ('Consumo total 120 kWh', old)):
                self.assertEqual(invoice.period_consumption('\n'.join(lines), 'consumo_kwh')[:2],
                                 ('found', '120'))

    def test_grouped_and_signed_quantities(self):
        for printed, expected in [('1 234', '1234'), ('2 000', '2000'), ('1\u202f234,50', '1234.5'),
                                  ('1\u00a0234 567', '1234567'), ('−80', '-80'), ('-80', '-80'),
                                  ('− 1 234,50', '-1234.5'), ('0', '0')]:
            for unit, key in [('kWh', 'consumo_kwh'), ('m³', 'consumo_m3')]:
                with self.subTest(printed=printed, unit=unit):
                    self.assertEqual(invoice.period_consumption(f'Consumo del periodo {printed} {unit}', key)[:2],
                                     ('found', expected))

    def test_bill_period_beats_chart_and_price(self):
        text = 'Consumo total: 5.804 kWh (últimos 12 meses)\nPotencia contratada 4,6 kW\nPrecio unitario 0,13 EUR/kWh\nConsumo del periodo: 215 kWh'
        self.assertEqual(invoice.period_consumption(text,'consumo_kwh')[:2], ('found','215'))

    def test_history_and_conflicting_rows(self):
        self.assertEqual(invoice.period_consumption('Consumo total: 5.804 kWh al año','consumo_kwh')[0], 'excluded')
        self.assertEqual(invoice.period_consumption('Consumo facturado: 9 kWh\nConsumo facturado: 8 kWh','consumo_kwh')[0], 'ambiguous')

    def test_units_zero_and_missing(self):
        text = 'Consumo facturado: 159 kWh\nVolumen facturado: 0 m³'
        self.assertEqual(invoice.period_consumption(text,'consumo_m3')[:2], ('found','0'))
        self.assertEqual(invoice.period_consumption(text,'consumo_kwh')[:2], ('found','159'))
        self.assertEqual(invoice.period_consumption('Volumen facturado: sin lectura','consumo_m3')[0], 'none')

    def test_totalenergies_single_or_split_period(self):
        self.assertEqual(self.kwh('01/03/2026 - 31/03/2026 215 KWH'), '215')
        self.assertEqual(self.kwh('01/03/2026 - 15/03/2026 100 KWH X 0,19 EUR + 16/03/2026 - 31/03/2026 115 KWH X 0,22 EUR'), '215')

    def test_totalenergies_ambiguous_or_incomplete_rows(self):
        for dates in ['14/03/2026 - 31/03/2026','17/03/2026 - 31/03/2026','01/03/2026 - 15/03/2026']:
            with self.subTest(dates=dates):
                self.assertIsNone(self.kwh('01/03/2026 - 15/03/2026 100 KWH ' + dates + ' 115 KWH'))
        self.assertIsNone(self.kwh('01/03/2026 - 31/03/2026 9 KWH/DIA'))

    def test_repeated_headers_references_and_two_invoices(self):
        first = 'FACTURA DE ELECTRICIDAD\nNúmero de factura: EN20260042\nTOTAL FACTURA: 121,00 EUR\nFactura rectificada nº ANT2025\n'
        self.assertEqual(invoice.invoice_header_numbers(first + first), ('EN20260042',))
        self.assertEqual(invoice.invoice_header_numbers(first + 'FACTURA DE GAS\nFactura nº: GN20260089'), ('EN20260042','GN20260089'))
        self.assertEqual(invoice.invoice_header_numbers('TOTAL FACTURA 121\nFactura: 121,00 EUR'), ())

    def test_endesa_total_is_not_a_tariff_band_or_an_annual_total(self):
        page = 'Consumo P1\n0 kWh\nConsumo P4\n2.600 kWh\nConsumo total\n5.804 kWh\nConsumo último año 71.612 kWh'
        self.assertEqual(invoice.period_consumption(page, 'consumo_kwh')[:2], ('found', '5804'))
        self.assertEqual(invoice.period_consumption('Consumo P4\n2.600 kWh', 'consumo_kwh')[0], 'excluded')

    def test_meter_volume_must_equal_the_printed_difference(self):
        rows = 'Lectura Actual:\nLectura Anterior:\nConsumo:\nLectura Facilitada\n2.453,00 m*\n2.412,00 m*\n41,00 m3'
        self.assertEqual(invoice.period_consumption(rows, 'consumo_m3')[:2], ('found', '41'))
        self.assertIsNone(invoice.period_consumption(rows.replace('2.453','2.500'),'consumo_m3')[1])

    def test_dual_cover_does_not_hide_an_attached_invoice(self):
        dual = 'TotalEnergies\nTu factura de energía y servicios\nFactura electricidad y servicios nº XX123\nFactura gas natural nº XX124\n'
        self.assertFalse(invoice.batched_invoice_numbers(dual + 'Número de factura: XX123\nNúmero de factura: XX124'))
        self.assertEqual(invoice.batched_invoice_numbers(dual + 'Número de factura: EN20260043'), ('EN20260043',))
