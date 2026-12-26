import sys
import unittest
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
CORE_DIR = PROJECT_ROOT / "core"
if str(CORE_DIR) not in sys.path:
    sys.path.insert(0, str(CORE_DIR))

from invoice_extractors import extract_invoice_fields, period_consumption
from provider_registry import ProviderProfile


def profile(extractor_family: str) -> ProviderProfile:
    return ProviderProfile(
        key="SYNTHETIC",
        display_name="Proveedor sintético",
        tax_ids=(),
        aliases=("PROVEEDOR SINTETICO",),
        document_types=("invoice",),
        service_family="MANTENIMIENTO",
        extractor_family=extractor_family,
        required_signatures=(),
        excluded_signatures=(),
        legacy={},
    )


class InvoiceExtractorsTest(unittest.TestCase):
    def test_standard_invoice_returns_field_level_evidence(self):
        result = extract_invoice_fields(
            profile("standard_spanish_invoice"),
            "Factura F-9 Fecha 01/04/2026 Periodo 01/03/2026 a 31/03/2026 "
            "Base imponible 100,00 € IVA 21,00 € Total 121,00 €",
        )
        self.assertEqual("2026-03-01", result.fields["fecha_inicio"].value)
        self.assertEqual("2026-03-31", result.fields["fecha_fin"].value)
        self.assertEqual("121.00", result.fields["importe_total"].value)
        self.assertEqual("high", result.fields["importe_total"].confidence)

    def test_total_that_does_not_reconcile_is_not_high_confidence(self):
        result = extract_invoice_fields(
            profile("standard_spanish_invoice"),
            "Factura F-9 Base imponible 100,00 € IVA 21,00 € Total 999,00 €",
        )
        self.assertNotEqual("high", result.fields["importe_total"].confidence)
        self.assertIn("total_not_reconciled", result.diagnostics)

    def test_unlabelled_numbers_are_never_dates_or_totals(self):
        result = extract_invoice_fields(
            profile("standard_spanish_invoice"), "1231 1233 131231"
        )
        self.assertNotIn("fecha_inicio", result.fields)
        self.assertNotIn("importe_total", result.fields)

    def test_electricity_family_extracts_labelled_consumption(self):
        result = extract_invoice_fields(
            profile("electricity"),
            "Factura F-10 Periodo 01/04/2026 a 30/04/2026 "
            "Consumo total 1.234 kWh Total factura 250,00 €",
        )
        self.assertEqual("1234", result.fields["consumo_kwh"].value)
        self.assertEqual("MANTENIMIENTO", result.fields["tipo_suministro"].value)

    def test_all_supported_families_are_registered(self):
        families = (
            "standard_spanish_invoice",
            "electricity",
            "gas_fuel",
            "periodic_maintenance",
            "elevators",
            "boilers_hvac",
            "metering_management",
            "water_public_fees",
        )
        for family in families:
            with self.subTest(family=family):
                result = extract_invoice_fields(
                    profile(family), "Factura F-1 Total factura 10,00 €"
                )
                self.assertEqual("10.00", result.fields["importe_total"].value)


class InvoiceExtractorsRobustnessTest(unittest.TestCase):
    def extract(self, text, family="standard_spanish_invoice"):
        return extract_invoice_fields(profile(family), text)

    def test_summary_table_with_values_on_the_next_line(self):
        result = self.extract(
            "Base imponible % IVA Cuota IVA Total factura\n100,00 21 21,00 121,00\n"
        )
        self.assertEqual("100.00", result.fields["base_imponible"].value)
        self.assertEqual("21.00", result.fields["iva"].value)
        self.assertEqual("121.00", result.fields["importe_total"].value)
        self.assertEqual("high", result.fields["importe_total"].confidence)

    def test_reconciliation_skips_subtotals_and_tax_base_on_the_iva_line(self):
        result = self.extract(
            "Subtotal 1.000,00 €\nIVA 21% s/ 1.000,00 210,00 €\nTOTAL FACTURA 1.210,00 €"
        )
        self.assertEqual("210.00", result.fields["iva"].value)
        self.assertEqual("1210.00", result.fields["importe_total"].value)
        self.assertEqual("high", result.fields["importe_total"].confidence)

    def test_total_iva_line_is_not_the_invoice_total(self):
        result = self.extract("Total IVA 21,00\nTotal a pagar 121,00 €")
        self.assertEqual("121.00", result.fields["importe_total"].value)

    def test_dates_written_in_words_and_with_two_digit_years(self):
        result = self.extract(
            "Fecha de emisión: 5 de abril de 2026\nPeriodo de facturación: del 1/3/26 al 31/3/26"
        )
        self.assertEqual("2026-04-05", result.fields["fecha_factura"].value)
        self.assertEqual("2026-03-01", result.fields["fecha_inicio"].value)
        self.assertEqual("2026-03-31", result.fields["fecha_fin"].value)

    def test_period_with_en_dash_and_between_form(self):
        dash = self.extract("Periodo de consumo 01/03/2026 – 31/03/2026")
        self.assertEqual("2026-03-31", dash.fields["fecha_fin"].value)
        between = self.extract("Consumo entre el 01/03/2026 y el 31/03/2026")
        self.assertEqual("2026-03-01", between.fields["fecha_inicio"].value)

    def test_inverted_or_impossible_period_is_discarded(self):
        inverted = self.extract("Periodo 31/03/2026 a 01/03/2026")
        self.assertNotIn("fecha_inicio", inverted.fields)
        self.assertIn("period_inverted", inverted.diagnostics)
        impossible = self.extract("Periodo 31/02/2026 a 01/03/2026")
        self.assertNotIn("fecha_inicio", impossible.fields)

    def test_invoice_number_needs_a_digit_and_is_never_a_date(self):
        self.assertNotIn("num_factura", self.extract("FACTURA ELECTRICIDAD comunidad").fields)
        self.assertNotIn("num_factura", self.extract("Factura 01/04/2026").fields)
        self.assertEqual(
            "FE-2026/123", self.extract("Número de factura: FE-2026/123").fields["num_factura"].value
        )
        self.assertEqual("A-77", self.extract("Factura nº A-77").fields["num_factura"].value)

    def test_credit_note_amounts_keep_their_sign(self):
        self.assertEqual("-121.00", self.extract("Total a pagar 121,00- €").fields["importe_total"].value)
        self.assertEqual("-121.00", self.extract("Total a pagar -121,00 €").fields["importe_total"].value)

    def test_english_formatted_amounts(self):
        self.assertEqual("1234.56", self.extract("Total factura 1,234.56 EUR").fields["importe_total"].value)

    def test_service_type_is_inferred_only_without_a_profile_and_when_unambiguous(self):
        generic = ProviderProfile("U", "U", (), (), ("invoice",), "", "standard_spanish_invoice", (), (), {})
        inferred = extract_invoice_fields(generic, "Factura 1 suministro de gas natural")
        self.assertEqual("GAS", inferred.fields["tipo_suministro"].value)
        self.assertEqual("medium", inferred.fields["tipo_suministro"].confidence)
        ambiguous = extract_invoice_fields(generic, "Factura 1 gas natural y electricidad")
        self.assertNotIn("tipo_suministro", ambiguous.fields)
        known = extract_invoice_fields(profile("standard_spanish_invoice"), "Factura 1 gas natural")
        self.assertEqual("MANTENIMIENTO", known.fields["tipo_suministro"].value)

    def test_cups_is_extracted_for_energy_families(self):
        result = self.extract(
            "Factura F-1 CUPS: ES 0031 3007 1835 4001 RR0F Consumo facturado 1.234 kWh", "electricity"
        )
        self.assertEqual("ES0031300718354001RR0F", result.fields["cups"].value)
        self.assertEqual("1234", result.fields["consumo_kwh"].value)

    def test_water_consumption_with_cubic_metres(self):
        result = self.extract("Consumo facturado: 45 m³ Total 30,00 €", "water_public_fees")
        self.assertEqual("45", result.fields["consumo_m3"].value)


if __name__ == "__main__":
    unittest.main()


class GasConversionFactorTest(unittest.TestCase):
    def test_the_conversion_factor_is_not_a_second_consumption(self):
        text = """Consumo gas 347kWh 0,062484€/kWh 21,68€
Consumo kWh:30 m³ x 11,567 kWh* 347kWh
*Conversión: 1 m³ = 11,567 kWh"""

        status, value, _fragment = period_consumption(text, "consumo_kwh")

        self.assertEqual(("found", "347"), (status, str(value)))


class TotalEnergiesPeriodTotalTest(unittest.TestCase):
    """El pie de TotalEnergies trae promedios y comparativas junto al total real."""

    FOOTER = """Total (kWh): 84.684,16 Factor de conversión 11,52322200
Lectura Anterior Estimada 91.879m3 30/03/2026 Su consumo medio diario en el periodo de facturado ha sido 24.841,21 kWh
Su consumo medio diario en los últimos 14 meses ha sido de 2.288,76 kWh
Lectura Actual Estimada 99.228m3 23/04/2026 Su consumo acumulado del último año ha sido de 84.684,16 KWh
Consumo 7.349m3 84.684kWh
Ajuste 0kWh
Total: 7.349m3 84.684kWh
El consumo medio de tu mismo código postal en abril del 2026 ha sido de 0,00 kWh."""

    def test_the_labelled_period_total_wins_over_averages_and_comparisons(self):
        status, value, _fragment = period_consumption(self.FOOTER, "consumo_kwh")

        self.assertEqual(("found", "84684.16"), (status, str(value)))

    def test_without_the_label_an_average_is_never_taken_as_the_consumption(self):
        footer = self.FOOTER.replace("Total (kWh): 84.684,16 Factor de conversión 11,52322200\n", "")

        _status, value, _fragment = period_consumption(footer, "consumo_kwh")

        self.assertNotEqual("24841.21", str(value))
        self.assertNotEqual("0.00", str(value))


class ZaragozaWaterBillTest(unittest.TestCase):
    """El recibo del agua de Zaragoza es uno: portada AB y detalle SC."""

    PORTADA = (
        "FACTURA N° 00000038887AB00092500237479\n"
        "Importe total abastecimiento\n85,25\nTOTAL A PAGAR\n175,14\n"
    )
    DETALLE = (
        "Detalle abastecimiento\nCuota fija\nDías\n€/día Colectivo Tarifa bonif. Importe (€)\n"
        "30\n1,744129\n52,32\nCuota variable\nImporte €\n42,82\nTotal cuota varíable\n42,82\n"
        "Total abastecimiento\n95,14\n(Cuota fija + Cuota variable)\n"
        "CUOTA FIJA ECOCIUDAD ZARAGOZA\nFACTURA N°00000038887SC00092500237479\n"
        "Días\n€/día\nColectivo Tarifa bonif. Importe (€)\n30\n1,228943\n36,87\n"
        "Total cuota variable\n50,37\nTotal saneamiento\n87,24\n(Cuota fija + Cuota variable)\n"
    )

    def test_concept_numbers_of_the_same_bill_are_not_separate_invoices(self):
        from invoice_extractors import batched_invoice_numbers

        self.assertEqual((), batched_invoice_numbers(self.PORTADA + self.DETALLE))
        other = self.DETALLE.replace("00000038887SC", "00000099999SC")
        self.assertNotEqual((), batched_invoice_numbers(self.PORTADA + other))

    def test_a_fixed_quota_lost_by_ocr_is_recovered_from_its_block_total(self):
        from lector_pdf import extraer_datos_agua_zaragoza

        # «e1,228943»: el símbolo € leído como letra rompía el segundo bloque.
        broken = self.DETALLE.replace("1,228943", "e1,228943")
        datos = extraer_datos_agua_zaragoza(
            self.PORTADA + broken, {"regex": {"importe_total": r"TOTAL A PAGAR\s+([\d.,]+)"}},
        )

        self.assertAlmostEqual(85.65, datos["termino_fijo"], places=2)
        self.assertAlmostEqual(175.14, datos["termino_fijo"] + datos["termino_variable"], places=2)

    METER = (
        "Consumo (m³)\n69\nlitros/día\nLectura anterior (m³)\n1.850 23-02-26\n"
        "Última lectura (m³)\n1.919 21-03-26\nPrecio último m³ consumido (€)\n1,50\n"
        "(*) Consumo medio histórico = 2.274 litros/día\n1 m³ = 1 metro cubico = 1.000 litros\n"
    )

    def test_volume_is_read_when_both_meter_readings_confirm_it(self):
        self.assertEqual(("found", "69"), period_consumption(self.METER, "consumo_m3")[:2])
        doubtful = self.METER.replace("1.919", "1.991")
        self.assertNotEqual("found", period_consumption(doubtful, "consumo_m3")[0])

    def test_ocr_accent_does_not_lose_the_supply_variable_quota(self):
        from lector_pdf import extraer_datos_agua_zaragoza

        datos = extraer_datos_agua_zaragoza(
            self.PORTADA + self.DETALLE, {"regex": {"importe_total": r"TOTAL A PAGAR\s+([\d.,]+)"}},
        )

        # (52,32 + 36,87) fijo y (42,82 + 50,37) variable, escalados al total.
        self.assertAlmostEqual(175.14, datos["termino_fijo"] + datos["termino_variable"], places=2)
        self.assertAlmostEqual(85.65, datos["termino_fijo"], places=2)
