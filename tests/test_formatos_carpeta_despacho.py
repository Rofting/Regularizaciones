"""Formatos vistos en las facturas reales del despacho, con datos inventados."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "core"))

from document_classifier import classify_document
from document_text_service import TextExtraction
from invoice_extractors import batched_invoice_numbers, extract_invoice_fields, period_consumption
from provider_registry import load_provider_registry
from source_analysis import _generic_invoice_profile, analyse_pdf_pipeline

CATALOG = load_provider_registry(Path(__file__).resolve().parents[1] / "config" / "proveedores.json")


def fields(text, provider=None):
    profile = CATALOG[provider] if provider else _generic_invoice_profile()
    return {name: item.value for name, item in extract_invoice_fields(profile, text).fields.items()}


class FormatosCarpetaTest(unittest.TestCase):
    def analyse(self, text):
        import tempfile
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        path = Path(folder.name) / "factura.pdf"
        path.write_bytes(text.encode())
        return analyse_pdf_pipeline(
            path, connection=None, community_code="901", provider_registry=CATALOG,
            text_extractor=lambda _path, _pages: TextExtraction(text, "pdf_text", (1,), {}, 1, False),
            provider_detail_extractor=lambda *_args: "")

    def test_date_and_number_in_a_header_row(self):
        found = fields("TIERSAN, S.L\nNº DE FACTURA FECHA\nC.I.F : B 00000000\n0131/26 25/03/2026\nFACTURA\n"
                       "SUBTOTAL 1.882,00 €\nTIPO IMPOSITIVO 10%\nIMPUESTOS 188,20 €\nTOTAL 2 .070,20 €", "TIERSAN")
        self.assertEqual(("2026-03-25", "0131/26", "2070.20"),
                         (found["fecha_factura"], found["num_factura"], found["importe_total"]))

    def test_due_date_is_not_taken_as_the_invoice_date(self):
        found = fields("FACTURA\nVENCIMIENTO FACTURA FECHA\n05/03/2026 25/02/2026\nTOTAL FACTURA 18,26 €")
        self.assertNotEqual("2026-03-05", found.get("fecha_factura"))

    def test_document_table_reads_the_total_with_vat_and_not_the_base(self):
        found = fields("DOCUMENTO NÚMERO PÁGINA FECHA\nFactura 1 000408 1 28/02/2026\n"
                       "ARTÍCULO DESCRIPCIÓN CANTIDAD PRECIO UNIDAD SUBTOTAL DTO. TOTAL\n1 MMTO. LIMPIEZA 1 573,76 573,76\n"
                       "TIPO IMPORTE DESCUENTO PRONTO PAGO PORTES FINANCIACIÓN BASE I.V.A. R.E.\n"
                       "21,00 573,76 573,76 120,49\nOBSERVACIONES: Cuenta cliente 694,25")
        self.assertEqual(("2026-02-28", "694.25"), (found["fecha_factura"], found["importe_total"]))

    def test_unreconciled_total_equal_to_the_base_is_asked_instead_of_guessed(self):
        found = fields("FACTURA\nBASE IMPONIBLE 100,00\nIVA 21,00\nTOTAL 100,00")
        self.assertNotIn("importe_total", found)

    def test_scanned_stacked_header_and_month_with_hyphens(self):
        found = fields("FECHA FACTURA\nN° FACTURA\nCIF / NIF\n31-MAR-26\n39.821\n04 DE MARZO DE 2026")
        self.assertEqual("2026-03-31", found["fecha_factura"])

    def test_cubic_metres_unit_is_not_glued_to_the_energy(self):
        self.assertEqual("152312", period_consumption("Consumo (real) 13.261 m3 152.312 kWh", "consumo_kwh")[1])

    def test_ocr_confusion_between_o_and_zero_is_one_invoice(self):
        self.assertEqual((), batched_invoice_numbers("Factura núm: FMDVADJ007\nFactura núm: FMDVADJO07"))
        self.assertEqual(2, len(batched_invoice_numbers("Factura núm: FMDVADJ007\nFactura núm: FMDVADJ008")))

    def test_fenie_bands_and_terms(self):
        found = fields("Término de energía variable Importe Total\n"
                       "P1: 0,03 €/kWh + 0 ,06 €/kWh = 0 ,205033€/kWh x 1 , 1 9 kWh = 0 , 2 4 € 0,65 €\n"
                       "P2: 0,01 €/kWh = 0 ,123700€/kWh x 1 , 2 1 kWh = 0 , 1 5 €\nTérmino de potencia\n"
                       "P1: 0,06 €/kW día= 0,105229 €/kW díax 10,000kW x 31 días= 3 2 , 6 2 €\n42,44 €\n"
                       "P2: 0,00 €/kW día= 9 , 8 2 €\nExcesos de Potencia Exceso Precio Total\n"
                       "Lectura Actual: 360,37 60,95\nActiva Lectura Anterior: 359,18 59,74\nConsumo: 1,19 1,21\n"
                       "Reactiva\nConsumo: 124,00 66,00", "FENIE_ENERGIA")
        self.assertEqual(("2.40", "42.44", "0.65"),
                         (found["consumo_kwh"], found["termino_fijo"], found["termino_variable"]))

    def test_service_without_period_uses_the_invoice_date(self):
        result = self.analyse("ECHEMAN S.A.\nNº Factura Fecha NºCliente\nA26/561 25/02/2026 2.810\nFACTURA\n"
                              "CIF B00000000\nBase imponible 15,09 €\nI.V.A 21% de 15,09 € 3,17 €\nTOTAL FACTURA 18,26€")
        self.assertEqual(("2026-02-25", "2026-02-25"),
                         (result.candidates["fecha_inicio"], result.candidates["fecha_fin"]))

    def test_unknown_service_only_leaves_the_service_to_ask(self):
        result = self.analyse("FACTURA\nCIF B00000000\nFecha 24/02/2026\nVálvula 1 46,00\nTOTAL\n55,66\n"
                              "Base % IVA Cuota IVA RECIBO Vto. Importe\n46,00 21% 9,66 BANCO 10/03/2026 55,66")
        self.assertEqual(("2026-02-24", "55.66", None), (
            result.candidates.get("fecha_inicio"), result.candidates.get("importe_total"),
            result.candidates.get("tipo_suministro")))

    def test_detail_lines_do_not_replace_the_invoice_total(self):
        found = fields("DOCUMENTO NÚMERO PÁGINA FECHA\nFactura 1 000684 1 28/02/2026\nSUBTOTAL DTO. TOTAL\n"
                       "1 LIMPIEZA 1 1.964,10 1.964,10\n2 GARAJE 1 160,06 160,06\nBASE I.V.A. R.E.\n"
                       "21,00 2.124,16 2.124,16 446,07\nCuenta cliente 2.570,23")
        self.assertEqual("2570.23", found["importe_total"])

    def test_more_invoice_date_headers(self):
        for text, expected in (("NÚMERO FECHA COD. CLIENTE\nFACTURA\n1114 25/02/2026 5058", "2026-02-25"),
                               ("FECHA : Nº PAG.\nFactura 16.02.2026 1121919500 1", "2026-02-16"),
                               ("FACTURA\n50014 Zaragoza FECHA 31/03/2026", "2026-03-31"),
                               ("FACTURA\nvisita en fecha 27/02/2026", None)):
            with self.subTest(text=text):
                self.assertEqual(expected, fields(text).get("fecha_factura"))

    def test_naturgy_price_bands_add_up_to_the_billed_energy(self):
        text = "Gas 111.760 kWhx 0,063031 €/kWh\n30.480 kWh x 0,070234 €/kWh\n142.240 kWhx 0,002340 €/kWh"
        self.assertEqual(("found", "142240"), period_consumption(text, "consumo_kwh")[:2])

    def test_year_or_date_at_the_end_of_the_name_is_not_a_community(self):
        from community_discovery import code_from_path
        for name, code in (("SIN_COMUNIDAD - Limpieza feb 2026.pdf", None),
                           ("Agua Caliente 151124 a 271224.pdf", None),
                           ("Limpieza feb 2026 644.pdf", "644"), ("644 - Limpieza feb 2026.pdf", "644"),
                           ("Factura comunidad 123456.pdf", "123456")):
            with self.subTest(name=name):
                self.assertEqual(code, code_from_path(Path("varios") / name))

    def test_metered_supply_without_period_is_still_asked(self):
        result = self.analyse("FENIE ENERGIA\nFACTURA\nCIF A00000000\nFecha de Factura: 09/04/2026\n"
                              "BASE IMPONIBLE 45,29\nIVA 9,51\nTOTAL FACTURA: 54,80€")
        self.assertFalse(result.candidates.get("fecha_inicio"))

    def test_statements_notices_and_worksheets_are_kept_as_support(self):
        for text in ("Estado de Cuenta\n17/03/2026\nESTADO DE CUENTA\nCIF/NIF N° Factura Vencimiento\nTOTAL: € 1,879.77",
                     "A V I S O I M P O R T A N T E\nProcederemos a la SUSTITUCIÓN DE LOS CONTADORES DE AGUA CALIENTE",
                     "PARTE MANTENIMIENTO PREVENTIVO\nN° PARTE\nASCENSOR Nº",
                     "SERVICIO MANTENIMIENTO CALEFACCION\nREVISION\nTemp.-humos\nRendimiento"):
            with self.subTest(text=text[:30]):
                self.assertEqual("other", classify_document(text, "x.pdf").kind)

    def test_abbreviated_invoice_label(self):
        text = "Nº FRA.: 288 FECHA: 01-03-26\nNIF.: H00000000\nBASE IMPONIBLE 100,00\nIVA 21,00\nTOTAL 121,00"
        self.assertEqual("invoice", classify_document(text, "x.pdf").kind)
        self.assertEqual("2026-03-01", fields(text)["fecha_factura"])


if __name__ == "__main__":
    unittest.main()
