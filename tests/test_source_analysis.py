import sys
import tempfile
import unittest
import json
import sqlite3
from pathlib import Path
from unittest import mock


PROJECT_ROOT = Path(__file__).resolve().parents[1]
CORE_DIR = PROJECT_ROOT / "core"
if str(CORE_DIR) not in sys.path:
    sys.path.insert(0, str(CORE_DIR))

import source_analysis
import lector_pdf
import community_discovery
from document_text_service import TextExtraction
from invoice_extractors import FieldEvidence
from provider_registry import provider_registry_from_payload


class SourceAnalysisTest(unittest.TestCase):
    def test_missing_fields_trigger_bounded_cached_ocr_on_later_pages(self):
        from test_source_preview import write_pdf

        registry = provider_registry_from_payload({"proveedores": {
            "ACME": {
                "tax_ids": ["B12345678"], "aliases": ["ACME ENERGIA"],
                "document_types": ["invoice"], "service_family": "ELECTRICIDAD",
                "extractor_family": "electricity", "required_signatures": [r"\bFACTURA\b"],
                "regex": {
                    "termino_fijo": r"Fijo (?P<valor>[\d,]+)",
                    "termino_variable": r"Variable (?P<valor>[\d,]+)",
                },
            },
        }})
        cover = "ACME ENERGIA B12345678 FACTURA F-12 Fecha factura: 03/03/2026 Total factura"
        per_page = {
            2: "Anexo sin cifras de consumo",
            3: "Consumo total 450 kWh",
            4: ("Periodo de facturacion 01/02/2026 al 28/02/2026 "
                "Base imponible 100,00 EUR IVA 21,00 EUR Total factura 121,00 EUR "
                "Fijo 10,00 Variable 90,00"),
        }
        calls = []

        def read_page(_path, first, last):
            self.assertEqual(first, last)
            calls.append(first)
            return per_page[first]

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "factura.pdf"
            write_pdf(path, [["Portada"], ["Anexo"], ["Consumo"], ["Importe"]])
            connection = sqlite3.connect(":memory:")
            connection.execute(
                """CREATE TABLE document_text_cache (
                    sha256 TEXT NOT NULL, extractor_version TEXT NOT NULL,
                    text_content TEXT NOT NULL, method TEXT NOT NULL,
                    pages_json TEXT NOT NULL, diagnostics_json TEXT NOT NULL,
                    duration_ms INTEGER NOT NULL, created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    PRIMARY KEY (sha256, extractor_version))"""
            )
            try:
                for _ in range(2):
                    result = source_analysis.analyse_pdf_pipeline(
                        path, connection=connection, community_code="658",
                        provider_registry=registry,
                        text_extractor=lambda *_: TextExtraction(
                            cover, "rapidocr", (1,), {}, 1, False),
                        provider_detail_extractor=read_page,
                    )
                pages = [row[0] for row in connection.execute(
                    "SELECT extractor_version FROM document_text_cache "
                    "WHERE extractor_version LIKE 'invoice-ocr-page:%' ORDER BY extractor_version"
                )]
                complete_cover = cover + " " + per_page[3] + " " + per_page[4]
                source_analysis.analyse_pdf_pipeline(
                    path, connection=None, community_code="658",
                    provider_registry=registry,
                    text_extractor=lambda *_: TextExtraction(
                        complete_cover, "rapidocr", (1,), {}, 1, False),
                    provider_detail_extractor=read_page,
                )
                early_calls = []
                source_analysis.analyse_pdf_pipeline(
                    path, connection=None, community_code="658",
                    provider_registry=registry,
                    text_extractor=lambda *_: TextExtraction(
                        cover, "rapidocr", (1,), {}, 1, False),
                    provider_detail_extractor=lambda _path, first, _last: (
                        early_calls.append(first) or
                        (per_page[3] + " " + per_page[4] if first == 3 else "Anexo")
                    ),
                )
            finally:
                connection.close()
        self.assertEqual([2, 3, 4], calls)
        self.assertEqual([2, 3], early_calls)
        self.assertEqual([f"invoice-ocr-page:{page}:v1" for page in (2, 3, 4)], pages)
        self.assertEqual(("2026-02-01", "2026-02-28", "121.00", "450"),
                         tuple(result.candidates[key] for key in
                               ("fecha_inicio", "fecha_fin", "importe_total", "consumo_kwh")))
        self.assertEqual(("10.0", "90.0"),
                         (result.candidates["termino_fijo"], result.candidates["termino_variable"]))

    def test_connected_pdf_analysis_uses_global_pipeline_and_field_evidence(self):
        registry = provider_registry_from_payload({"proveedores": {
            "ACME": {
                "tax_ids": ["B12345678"],
                "aliases": ["ACME ENERGIA"],
                "document_types": ["invoice"],
                "service_family": "ELECTRICIDAD",
                "extractor_family": "electricity",
                "required_signatures": [r"\bFACTURA\b"],
                "excluded_signatures": [r"\bPRESUPUESTO\b"],
            },
        }})
        text = (
            "ACME ENERGIA B12345678 FACTURA F-12 Fecha factura: 03/03/2026 "
            "Periodo de facturacion 01/02/2026 al 28/02/2026 "
            "Base imponible 100,00 EUR IVA 21,00 EUR Total factura 121,00 EUR "
            "Consumo total 450 kWh"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "factura.pdf"
            path.write_bytes(b"synthetic-pdf")
            connection = sqlite3.connect(":memory:")
            connection.execute(
                """CREATE TABLE document_text_cache (
                    sha256 TEXT NOT NULL, extractor_version TEXT NOT NULL,
                    text_content TEXT NOT NULL, method TEXT NOT NULL,
                    pages_json TEXT NOT NULL, diagnostics_json TEXT NOT NULL,
                    duration_ms INTEGER NOT NULL, created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    PRIMARY KEY (sha256, extractor_version)
                )"""
            )
            try:
                result = source_analysis.analyse_source(
                    path,
                    community_code="658",
                    connection=connection,
                    provider_registry=registry,
                    text_extractor=lambda *_: TextExtraction(
                        text, "pdf_text", (1,), {}, 2, False,
                    ),
                )
            finally:
                connection.close()

        self.assertEqual("invoice", result.kind)
        self.assertEqual("ACME", result.provider_key)
        self.assertEqual("121.00", result.candidates["importe_total"])
        self.assertEqual("450", result.candidates["consumo_kwh"])
        self.assertEqual("high", result.field_evidence["importe_total"].confidence)
        self.assertIn("ACME ENERGIA", result.locator.fragment)
        self.assertNotIn(r"\bFACTURA\b", result.locator.fragment)

    def test_connected_pdf_analysis_excludes_quote_before_provider_resolution(self):
        registry = provider_registry_from_payload({"proveedores": {
            "ACME": {
                "tax_ids": [], "aliases": ["ACME"],
                "document_types": ["invoice"],
                "service_family": "MANTENIMIENTO",
                "extractor_family": "periodic_maintenance",
                "required_signatures": [r"\bFACTURA\b"],
                "excluded_signatures": [r"\bPRESUPUESTO\b"],
            },
        }})
        text = "ACME PRESUPUESTO P-8 Fecha 03/03/2026 Total 121,00 EUR"
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "presupuesto.pdf"
            path.write_bytes(b"synthetic-pdf")
            connection = sqlite3.connect(":memory:")
            try:
                result = source_analysis.analyse_source(
                    path,
                    community_code="658",
                    connection=connection,
                    provider_registry=registry,
                    text_extractor=lambda *_: TextExtraction(
                        text, "pdf_text", (1,), {}, 2, False,
                    ),
                )
            finally:
                connection.close()

        self.assertEqual("other", result.kind)
        self.assertEqual("non_operational", result.disposition)
        self.assertIn("presupuesto", result.review_message.lower())

    def test_connected_pipeline_keeps_mature_legacy_extraction_automatic(self):
        text = (
            "INSTALACIONES ZARAGOZA S.L. B99091316 FACTURA Número F2523682 "
            "Fecha: 04/07/2025 Base imponible 100,00 EUR "
            "IVA 21,00 EUR TOTAL A PAGAR: 121,00 EUR"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "mantenimiento.pdf"
            path.write_bytes(b"synthetic-pdf")
            connection = sqlite3.connect(":memory:")
            try:
                result = source_analysis.analyse_source(
                    path,
                    community_code="644",
                    connection=connection,
                    text_extractor=lambda *_: TextExtraction(
                        text, "pdf_text", (1,), {}, 2, False,
                    ),
                )
            finally:
                connection.close()

        self.assertEqual("MANTENIMIENTOS_ZARAGOZA", result.provider_key)
        self.assertEqual("high", result.confidence)
        self.assertEqual("2025-07-04", result.candidates["fecha_inicio"])
        self.assertEqual("2025-07-04", result.candidates["fecha_fin"])
        self.assertEqual("121.00", result.candidates["importe_total"])

    def test_field_evidence_remains_available_through_legacy_candidates(self):
        evidence = FieldEvidence(
            value="121.00",
            confidence="high",
            source="text",
            locator={"fragment": "Total 121,00 EUR"},
            rule_id="test:total:v1",
        )

        result = source_analysis.SourceAnalysis.invoice(
            provider_key="SYNTHETIC",
            field_evidence={"importe_total": evidence},
        )

        self.assertEqual("121.00", result.candidates["importe_total"])
        self.assertIs(evidence, result.field_evidence["importe_total"])
        self.assertEqual("SYNTHETIC", result.provider_key)

    def test_mail_filename_extracts_community_and_service_hint(self):
        evidence = community_discovery.filename_evidence(
            Path("644 - Limpieza mar 2026.pdf")
        )

        self.assertEqual("644", evidence.community_code)
        self.assertEqual("LIMPIEZA", evidence.supply_hint)
        self.assertEqual((3, 2026), (evidence.month, evidence.year))
        self.assertEqual("habitual", evidence.category)

    def test_global_intake_groups_two_communities_without_selected_context(self):
        proposal = community_discovery.build_global_intake((
            Path("644 - Limpieza mar 2026.pdf"),
            Path("658 - Factura abr 2026.pdf"),
        ))

        self.assertEqual(("644", "658"), tuple(item.community_code for item in proposal.groups))
        self.assertEqual((), proposal.unassigned_paths)

    def test_mail_invoice_suffix_routes_to_its_community(self):
        evidence = community_discovery.filename_evidence(
            Path("Factura_01_601.pdf")
        )

        self.assertEqual("601", evidence.community_code)

    def test_selected_case_partition_rejects_another_community(self):
        accepted, foreign = community_discovery.partition_sources_for_community(
            (
                Path("Factura_01_601.pdf"),
                Path("644_agua.pdf"),
                Path("factura_sin_codigo.pdf"),
            ),
            "644",
        )

        self.assertEqual(
            (Path("644_agua.pdf"), Path("factura_sin_codigo.pdf")), accepted,
        )
        self.assertEqual((Path("Factura_01_601.pdf"),), foreign)

    def test_invoice_result_requires_only_missing_invoice_fields(self):
        result = source_analysis.analyse_pdf(
            Path("invoice.pdf"),
            pdf_processor=lambda *_: {"ok": True, "tipo": "FACTURA", "datos": {
                "fecha_inicio": "2026-01-01", "fecha_fin": "2026-01-31", "importe_total": 42.5,
            }},
        )
        self.assertEqual("invoice", result.kind)
        self.assertEqual(("fecha_inicio", "fecha_fin", "importe_total"), result.required_fields)
        self.assertEqual("42.5", result.candidates["importe_total"])

    def test_reading_result_never_requires_invoice_fields(self):
        result = source_analysis.analyse_pdf(
            Path("meters.pdf"),
            pdf_processor=lambda *_: {"ok": True, "tipo": "LECTURA_METRIGEST", "datos": {"tipo": "ACS"}},
        )
        self.assertEqual("reading", result.kind)
        self.assertEqual((), result.required_fields)

    def test_unknown_tabular_file_creates_one_classification_review(self):
        result = source_analysis.classify_headers(("Referencia", "Observacion"), suffix=".csv")
        self.assertEqual("unknown", result.kind)
        self.assertTrue(result.review_message.startswith("No se ha podido identificar"))

    def test_property_and_dwelling_headers_classify_owner_lists(self):
        for header in ("Propiedad", "Vivienda"):
            with self.subTest(header=header):
                result = source_analysis.classify_headers((header, "Nombre"), suffix=".csv")
                self.assertEqual("owners", result.kind)

    @mock.patch("lector_pdf.procesar_archivo")
    def test_default_pdf_analysis_uses_project_provider_configuration(self, processor):
        processor.return_value = {
            "ok": True,
            "tipo": "FACTURA",
            "datos": {"fecha_inicio": "2026-01-01", "fecha_fin": "2026-01-31", "importe_total": 42.5},
        }

        source_analysis.analyse_pdf(Path("invoice.pdf"), community_code="658")

        processor.assert_called_once_with(
            "invoice.pdf", "658",
            ruta_proveedores=str(PROJECT_ROOT / "config" / "proveedores.json"),
        )

    def test_legacy_pdf_reader_finds_project_provider_configuration(self):
        providers = lector_pdf.cargar_proveedores()

        self.assertTrue(providers)

    @mock.patch("lector_pdf.procesar_archivo")
    def test_analyse_pdf_passes_a_preloaded_catalog_to_the_reader(self, processor):
        providers = {"proveedores": {}}
        processor.return_value = {"ok": True, "tipo": "FACTURA", "datos": {}}

        source_analysis.analyse_pdf(
            Path("invoice.pdf"),
            community_code="658", providers=providers,
        )

        processor.assert_called_once_with(
            "invoice.pdf", "658",
            ruta_proveedores=str(PROJECT_ROOT / "config" / "proveedores.json"),
            proveedores=providers,
        )

    def test_provider_catalog_is_loaded_once_per_path(self):
        lector_pdf.cargar_proveedores.cache_clear()
        config = str(PROJECT_ROOT / "config" / "proveedores.json")
        import provider_registry
        with mock.patch(
            "provider_registry.load_catalog_payload", wraps=provider_registry.load_catalog_payload,
        ) as load:
            lector_pdf.cargar_proveedores(config)
            lector_pdf.cargar_proveedores(config)

        self.assertEqual(1, load.call_count)
        lector_pdf.cargar_proveedores.cache_clear()

    def test_unknown_provider_invoice_with_number_date_and_total_is_classified(self):
        result = source_analysis.analyse_pdf(
            Path("naturgy.pdf"),
            pdf_processor=lambda *_args, **_kwargs: {
                "ok": False,
                "motivo": "PROVEEDOR_NO_IDENTIFICADO",
                "detalle": "Ningún proveedor reconocido",
                "fragment": (
                    "Factura N.º FE26390022198715 Fecha de emisión: 08/06/2026 "
                    "Total a pagar 326,98 €"
                ),
            },
        )

        self.assertEqual("invoice", result.kind)
        self.assertEqual("medium", result.confidence)
        self.assertEqual("326,98", result.candidates["importe_total"])

    def test_unstructured_unknown_pdf_remains_classification_review(self):
        result = source_analysis.analyse_pdf(
            Path("nota.pdf"),
            pdf_processor=lambda *_args, **_kwargs: {
                "ok": False,
                "motivo": "PROVEEDOR_NO_IDENTIFICADO",
                "fragment": "Aviso interno",
            },
        )

        self.assertEqual("unknown", result.kind)
        self.assertIn("PROVEEDOR_NO_IDENTIFICADO", result.review_message)

    def test_catalogue_identifies_mantenimientos_zaragoza_invoice(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "INSTALACIONES ZARAGOZA S.L. MANTENIMIENTO DE SALAS DE CALDERAS",
            "F2524083.pdf", providers,
        )

        self.assertEqual("MANTENIMIENTOS_ZARAGOZA", key)
        self.assertEqual("MANTENIMIENTO", config["tipo_suministro"])

    def test_global_maintenance_profile_reads_new_format_for_any_community(self):
        text = (
            "MANTENIMIENTOS ZARAGOZA S.L. FACTURA Nº: 2026-05-601-1 "
            "Fecha de emisión: 05 de mayo de 2026 DATOS DEL CLIENTE: "
            "NIF/CIF del cliente: H1000601A Código interno de cliente: 601 "
            "CONCEPTO DE LOS SERVICIOS: Cuota de mantenimiento integral mensual. "
            "Base Imponible: 450 EUR IVA (21%): 94.5 EUR "
            "TOTAL A PAGAR: 544.5 EUR"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "Factura_01_601.pdf"
            path.touch()
            with mock.patch("lector_pdf.extraer_texto", return_value=text):
                result = source_analysis.analyse_pdf(path, community_code="601")

        self.assertEqual("invoice", result.kind)
        self.assertEqual("high", result.confidence)
        self.assertEqual("2026-05-05", result.candidates["fecha_inicio"])
        self.assertEqual("2026-05-05", result.candidates["fecha_fin"])
        self.assertEqual("544.5", result.candidates["importe_total"])
        self.assertEqual("MANTENIMIENTO", result.candidates["tipo_suministro"])

    def test_maintenance_invoice_for_another_community_is_non_operational(self):
        text = (
            "MANTENIMIENTOS ZARAGOZA S.L. FACTURA Nº: 2026-05-601-1 "
            "Fecha de emisión: 05 de mayo de 2026 "
            "Código interno de cliente: 601 TOTAL A PAGAR: 544.5 EUR"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "Factura_01_601.pdf"
            path.touch()
            with mock.patch("lector_pdf.extraer_texto", return_value=text):
                result = source_analysis.analyse_pdf(path, community_code="644")

        self.assertEqual("other", result.kind)
        self.assertEqual("high", result.confidence)
        self.assertEqual((), result.required_fields)
        self.assertIn("601", result.review_message)

    def test_bank_transfer_receipt_is_informational_not_an_invoice(self):
        text = (
            "Bankinter Adeudo por transferencia Número de transferencia 15052026008018400001 "
            "Ordenante METRIGEST GESTION DE CONSUMO SL Beneficiario CDAD.PROP. "
            "Fecha emisión Importe 15-05-26 2.325,96 "
            "El presente documento acredita que Bankinter ha recibido la orden BKBKESMM"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "bankinter-644.pdf"
            path.touch()
            with mock.patch("lector_pdf.extraer_texto", return_value=text):
                result = source_analysis.analyse_pdf(path, community_code="644")

        self.assertEqual("other", result.kind)
        self.assertEqual("high", result.confidence)
        self.assertEqual((), result.required_fields)
        self.assertIn("justificante", result.review_message.lower())

    def test_catalogue_identifies_naturgy_clientes_gas_invoice(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "Naturgy Clientes, S.A.U. Estás en mercado libre. Hola, aquí tienes tu factura de gas. "
            "Nº de factura: FE263900221987 Período gas: del 26/04/2026 al 29/05/2026 "
            "Total a pagar 326,98 €",
            "naturgy.pdf", providers,
        )

        self.assertEqual("NATURGY_CLIENTES_GAS", key)
        self.assertEqual("GAS", config["tipo_suministro"])

    def test_catalogue_identifies_naturgy_iberia_legacy_gas_invoice(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "Naturgy Iberia, S.A. - Mercado Libre Hola, aquí tienes tu factura de gas. "
            "Nº factura: FE25321495922757 "
            "Gas: del 25.07.2025 al 27.07.2025 Total a pagar 31,77 €",
            "naturgy-iberia.pdf", providers,
        )

        self.assertEqual("NATURGY_CLIENTES_GAS", key)
        self.assertEqual("GAS", config["tipo_suministro"])

    def test_catalogue_rejects_naturgy_iberia_without_gas_invoice_evidence(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "Naturgy Iberia, S.A. - Mercado Libre. Comunicado de mantenimiento.",
            "comunicado.pdf", providers,
        )

        self.assertIsNone(key)
        self.assertIsNone(config)

    def test_catalogue_rejects_naturgy_payment_notice_without_invoice_number(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "Naturgy Clientes, S.A.U. Aviso de pago pendiente de tu factura de gas. "
            "Período gas: del 25/06/2026 al 23/07/2026 Total a pagar 537,74 €",
            "aviso-naturgy.pdf", providers,
        )

        self.assertIsNone(key)
        self.assertIsNone(config)

    def test_catalogue_rejects_detailed_naturgy_payment_reminder(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "AVISO DE PAGO Naturgy Clientes, S.A.U. Hola, aquí tienes tu factura de gas. "
            "Nº de factura: FE263900221987 Período gas: del 26/04/2026 al 29/05/2026 "
            "Total a pagar 326,98 €. Esta factura está pendiente.",
            "aviso-detallado-naturgy.pdf", providers,
        )

        self.assertIsNone(key)
        self.assertIsNone(config)

    def test_naturgy_iberia_profile_extracts_dot_dates_consumption_and_total(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["NATURGY_CLIENTES_GAS"]

        result = lector_pdf.extraer_datos_factura(
            "Nº factura: FE25321495922757 Fecha de emisión: 13.08.2025 "
            "Gas: del 25.07.2025 al 27.07.2025 Total a pagar 31,77 € "
            "Consumo kWh: 30 347kWh",
            config,
        )

        self.assertEqual("2025-07-25", result["fecha_inicio"])
        self.assertEqual("2025-07-27", result["fecha_fin"])
        self.assertEqual(347.0, result["consumo_kwh"])
        self.assertEqual(31.77, result["importe_total"])

    def test_naturgy_profile_ignores_chart_axis_before_explicit_total(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["NATURGY_CLIENTES_GAS"]

        result = lector_pdf.extraer_datos_factura(
            "Naturgy Clientes, S.A.U. Período gas: del 25/06/2026 al 23/07/2026 "
            "Total a pagar\n4500\n537, 74 €\nTotal gas 444,41 €\n"
            "Total a pagar 537,74 €",
            config,
        )

        self.assertEqual(537.74, result["importe_total"])

    def test_naturgy_profile_reads_ocr_total_after_chart_axis(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["NATURGY_CLIENTES_GAS"]

        result = lector_pdf.extraer_datos_factura(
            "Naturgy Clientes, S.A.U. aquí tienes tu factura de gas. "
            "Total a pagar 60000 € 45000 6.279, 49€ Gas 5.189,66€",
            config,
        )

        self.assertEqual(6279.49, result["importe_total"])

    def test_zaragoza_water_profile_uses_meter_reading_dates_from_ocr(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["AGUA_ZARAGOZA"]

        result = lector_pdf.extraer_datos_factura(
            "OFICINA MUNICIPAL DEL AGUA TOTAL A PAGAR 175,14 € "
            "Lectura anterior (m3) 1.401 20-08-25 "
            "Ultima lectura (m3) 1.445 21-09-25",
            config,
        )

        self.assertEqual("2025-08-20", result["fecha_inicio"])
        self.assertEqual("2025-09-21", result["fecha_fin"])

    def test_zaragoza_water_profile_reads_multiline_mojibake_meter_dates(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["AGUA_ZARAGOZA"]

        result = lector_pdf.extraer_datos_factura(
            "OFICINA MUNICIPAL DEL AGUA TOTAL A PAGAR 200,61 €\n"
            "Lectura anterior (m�)\n1.445 21-09-25\n"
            "�ltima lectura (m�)\n1.509 21-10-25",
            config,
        )

        self.assertEqual("2025-09-21", result["fecha_inicio"])
        self.assertEqual("2025-10-21", result["fecha_fin"])

    def test_zaragoza_water_processor_retries_the_counter_region_for_required_dates(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        cover_text = (
            "OFICINA MUNICIPAL DEL AGUA Ayuntamiento de Zaragoza "
            "FACTURA Nº 0001 en su cuenta el 16-02-2026 "
            "TOTAL A PAGAR 177,84"
        )
        counter_text = (
            "Lectura anterior (m3) 1.509 21-10-25\n"
            "Ultima lectura (m3) 1.569 15-11-25"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "water.pdf"
            path.touch()
            with (
                mock.patch("lector_pdf.extraer_texto", return_value=cover_text),
                mock.patch(
                    "lector_pdf._extraer_texto_contador_agua_ocr",
                    return_value=counter_text,
                    create=True,
                ) as counter_ocr,
            ):
                result = lector_pdf.procesar_archivo(
                    str(path), "658", proveedores=providers,
                )

        self.assertTrue(result["ok"])
        self.assertEqual("2025-10-21", result["datos"]["fecha_inicio"])
        self.assertEqual("2025-11-15", result["datos"]["fecha_fin"])
        counter_ocr.assert_called_once_with(str(path))

    def test_zaragoza_water_detail_page_recovers_real_invoice_values(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["AGUA_ZARAGOZA"]
        text = (
            "TOTAL A PAGAR 175,14 Consumo (m³) 44 "
            "Lectura anterior (m³) 1.401 20-08-25 "
            "Última lectura (m³) 1.445 21-09-25\n"
            "Fecha de emisión 27/10/25 Fecha de vencimiento 15/12/25\n"
            "Detalle abastecimiento Cuota fija Periodo facturado del 20-08-25 al 21-09-25 "
            "Días €/día Colectivo Tarifa bonif. Importe (€) 32 1,744129 55,81 "
            "Total cuota variable 29,44 Total abastecimiento 85,25\n"
            "CUOTA FIJA ECOCIUDAD ZARAGOZA Periodo facturado del 20-08-25 al 21-09-25 "
            "Días €/día Colectivo Tarifa bonif. Importe (€) 32 1,228943 39,33 "
            "Total cuota variable 34,63 Total saneamiento 73,96"
        )

        result = lector_pdf.extraer_datos_agua_zaragoza(text, config)

        self.assertEqual("2025-10-27", result["fecha_factura"])
        self.assertEqual("2025-08-20", result["fecha_inicio"])
        self.assertEqual("2025-09-21", result["fecha_fin"])
        self.assertEqual(44.0, result["consumo_total"])
        self.assertEqual(104.66, result["termino_fijo"])
        self.assertEqual(70.48, result["termino_variable"])
        self.assertEqual(175.14, result["importe_total"])

    def test_naturgy_detail_page_recovers_consumption_and_tax_included_components(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["NATURGY_CLIENTES_GAS"]
        text = (
            "N.º de factura: FE26390008723694 Fecha de emisión: 02/03/2026 "
            "Período gas: del 23/01/2026 al 25/02/2026 Total a pagar 6.279,49 €\n"
            "Consumo gas 67.785 kWh x 0,070234 €/kWh 4.760,81 € "
            "Impuesto Especial sobre hidrocarburos 158,62 € "
            "Término fijo 34 días x 7,638503 €/día 259,71 € "
            "Alquiler de contador 34 días x 0,309370 €/día 10,52 € "
            "Total gas 5.189,66 € IVA (21%) 1.089,83 € Total a pagar 6.279,49 €"
        )

        result = lector_pdf.extraer_datos_naturgy(text, config)

        self.assertEqual("FE26390008723694", result["num_factura"])
        self.assertEqual("2026-03-02", result["fecha_factura"])
        self.assertEqual(67785.0, result["consumo_total"])
        self.assertEqual(326.98, result["termino_fijo"])
        self.assertEqual(5952.51, result["termino_variable"])
        self.assertEqual(6279.49, result["importe_total"])

    def test_legacy_naturgy_processor_reads_its_configured_detail_page(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        cover = (
            "Naturgy Clientes S.A.U. Aqui tienes tu factura de gas "
            "N.º de factura: FE26390008723694 "
            "Fecha de emisión: 02/03/2026 Período gas: del 23/01/2026 al 25/02/2026 "
            "Total a pagar 6.279,49 €"
        )
        detail = (
            "Consumo gas 67.785 kWh x 0,070234 €/kWh 4.760,81 € "
            "Término fijo 34 días x 7,638503 €/día 259,71 € "
            "Alquiler de contador 34 días x 0,309370 €/día 10,52 € "
            "Total gas 5.189,66 € IVA (21%) 1.089,83 € Total a pagar 6.279,49 €"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "naturgy.pdf"
            path.touch()
            with (
                mock.patch("lector_pdf.extraer_texto", return_value=cover),
                mock.patch("lector_pdf.extraer_texto_paginas_ocr", return_value=detail) as detail_ocr,
            ):
                result = lector_pdf.procesar_archivo(
                    str(path), "658", proveedores=providers,
                )

        self.assertTrue(result["ok"])
        self.assertEqual(67785.0, result["datos"]["consumo_total"])
        self.assertEqual(326.98, result["datos"]["termino_fijo"])
        detail_ocr.assert_called_once_with(str(path), 2, 2)

    def test_connected_water_pipeline_uses_cached_provider_detail_ocr(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        registry = provider_registry_from_payload(providers)
        cover = (
            "OFICINA MUNICIPAL DEL AGUA Ayuntamiento de Zaragoza FACTURA Nº 0001 "
            "TOTAL A PAGAR 175,14 Consumo (m³) 44"
        )
        detail = (
            "Fecha de emisión 27/10/25 Periodo facturado del 20-08-25 al 21-09-25 "
            "Cuota fija Importe (€) 32 1,744129 55,81 Total cuota variable 29,44 "
            "CUOTA FIJA ECOCIUDAD Importe (€) 32 1,228943 39,33 "
            "Total cuota variable 34,63"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "agua.pdf"
            path.write_bytes(b"synthetic-pdf")
            result = source_analysis.analyse_pdf_pipeline(
                path,
                connection=None,
                community_code="658",
                providers=providers,
                provider_registry=registry,
                text_extractor=lambda *_: TextExtraction(
                    cover, "rapidocr", (1,), {}, 1, False,
                ),
                provider_detail_extractor=lambda *_: detail,
            )

        self.assertEqual("AGUA_ZARAGOZA", result.provider_key)
        self.assertEqual("2025-10-27", result.candidates["fecha_factura"])
        self.assertEqual("44.0", result.candidates["consumo_total"])
        self.assertEqual("104.66", result.candidates["termino_fijo"])
        self.assertEqual("70.48", result.candidates["termino_variable"])

    def test_connected_water_pipeline_persists_and_reuses_provider_detail_ocr(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        registry = provider_registry_from_payload(providers)
        cover = (
            "OFICINA MUNICIPAL DEL AGUA Ayuntamiento de Zaragoza FACTURA Nº 0001 "
            "TOTAL A PAGAR 175,14 Consumo (m³) 44"
        )
        detail = (
            "Fecha de emisión 27/10/25 Periodo facturado del 20-08-25 al 21-09-25 "
            "Cuota fija Importe (€) 32 1,744129 55,81 Total cuota variable 29,44 "
            "CUOTA FIJA ECOCIUDAD Importe (€) 32 1,228943 39,33 "
            "Total cuota variable 34,63"
        )
        detail_extractor = mock.Mock(return_value=detail)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "agua.pdf"
            path.write_bytes(b"synthetic-pdf")
            connection = sqlite3.connect(":memory:")
            connection.execute(
                """CREATE TABLE document_text_cache (
                    sha256 TEXT NOT NULL, extractor_version TEXT NOT NULL,
                    text_content TEXT NOT NULL, method TEXT NOT NULL,
                    pages_json TEXT NOT NULL, diagnostics_json TEXT NOT NULL,
                    duration_ms INTEGER NOT NULL, created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    PRIMARY KEY (sha256, extractor_version)
                )"""
            )
            for _ in range(2):
                source_analysis.analyse_pdf_pipeline(
                    path,
                    connection=connection,
                    community_code="658",
                    providers=providers,
                    provider_registry=registry,
                    text_extractor=lambda *_: TextExtraction(
                        cover, "rapidocr", (1,), {}, 1, False,
                    ),
                    provider_detail_extractor=detail_extractor,
                )
            versions = dict(connection.execute(
                "SELECT extractor_version, COUNT(*) FROM document_text_cache GROUP BY extractor_version"
            ).fetchall())
            connection.close()

        detail_extractor.assert_called_once()
        self.assertEqual(1, versions["provider-detail:AGUA_ZARAGOZA:2-2:v1"])

    def test_naturgy_profile_interprets_dotted_kwh_as_thousands(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["NATURGY_CLIENTES_GAS"]

        result = lector_pdf.extraer_datos_factura(
            "Naturgy Clientes, S.A.U. Período gas: del 25/06/2026 al 23/07/2026 "
            "Consumo gas 4.011 kWh Total a pagar 537,74 €",
            config,
        )

        self.assertEqual(4011.0, result["consumo_kwh"])

    def test_catalogue_identifies_endesa_electricity_without_a_community_cups(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "DATOSDELAFACTURA Nºfactura:P26CON005275625 "
            "Periododefacturación:del31/12/2025a31/01/2026 "
            "EndesaEnergía,S.A.Unipersonal. CIFA81948077. "
            "RESUMENDELAFACTURA Potencia 16,13€ Energía 177,54€ Total 248,75€",
            "factura-endesa.pdf", providers,
        )

        self.assertEqual("ENDESA_LUZ_GENERAL", key)
        self.assertEqual("ELECTRICIDAD", config["tipo_suministro"])

    def test_catalogue_does_not_classify_endesa_name_without_invoice_evidence(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "Aviso de mantenimiento de Endesa Energía, S.A. Unipersonal. CIF A81948077.",
            "aviso.pdf", providers,
        )

        self.assertIsNone(key)
        self.assertIsNone(config)

    def test_catalogue_does_not_classify_endesa_payment_notice_without_invoice_number(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "DATOS DE LA FACTURA RESUMEN DE LA FACTURA Endesa Energía, S.A. "
            "Unipersonal. CIF A81948077. Este aviso informa de un recibo pendiente.",
            "aviso-cobro.pdf", providers,
        )

        self.assertIsNone(key)
        self.assertIsNone(config)

    def test_general_endesa_profile_extracts_collapsed_electricity_consumption(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["ENDESA_LUZ_GENERAL"]

        result = lector_pdf.extraer_datos_factura(
            "DATOSDELAFACTURA Nºfactura:P26CON005275625 "
            "Periododefacturación:del31/12/2025a31/01/2026(31días) "
            "EndesaEnergía,S.A.Unipersonal. CIFA81948077. "
            "ConsumoTotal 1.124,785 kWh Total 248,75€",
            config,
        )

        self.assertEqual(1124.785, result["consumo_kwh"])

    def test_catalogue_identifies_totalenergies_gas_invoice(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "Factura gas TotalEnergies Electricidad y Gas España, S.A.U. "
            "TOTAL IMPORTE FACTURA 6.988,29 €",
            "FGAS_2600026546.pdf", providers,
        )

        self.assertEqual("TOTALENERGIES_GAS", key)
        self.assertEqual("GAS", config["tipo_suministro"])

    def test_totalenergies_electricity_document_is_not_classified_as_gas(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "Factura electricidad TotalEnergies Electricidad y Gas España, S.A.U. "
            "TOTAL IMPORTE FACTURA 125,00 €",
            "electricidad.pdf", providers,
        )

        self.assertEqual("TOTALENERGIES_ELECTRICIDAD", key)
        self.assertEqual("ELECTRICIDAD", config["tipo_suministro"])

    def test_totalenergies_profile_extracts_the_invoice_period_and_total(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["TOTALENERGIES_GAS"]

        result = lector_pdf.extraer_datos_factura(
            "Nº Factura: FGAS2600026546 FECHA FACTURA: 28 de abril de 2026 "
            "Periodo de facturación: De 31/03/2026 al 23/04/2026 "
            "Total (kWh): 84.684,16 TOTAL IMPORTE FACTURA 6.988,29 €",
            config,
        )

        self.assertEqual("2026-03-31", result["fecha_inicio"])
        self.assertEqual("2026-04-23", result["fecha_fin"])
        self.assertEqual(84684.16, result["consumo_kwh"])
        self.assertEqual(6988.29, result["importe_total"])

    def test_catalogue_keeps_mizar_invoices_under_instalaciones_zaragoza(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "Factura Número # F260009 MANTENIMIENTOS "
            "INSTALACIONES ZARAGOZA\nS.L. B99091316 Aviso de fuga de ACS",
            "MIZAR_F260009.pdf", providers,
        )

        self.assertEqual("MANTENIMIENTOS_ZARAGOZA", key)
        self.assertEqual("MANTENIMIENTO", config["tipo_suministro"])

    def test_catalogue_identifies_gomez_group_metering_service_invoice(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "FACTURA GOMEZ GROUP METERING, S.L.U. B80853237 F.FACTURA F. VCTO. "
            "Nº FACTURA LF26022852 "
            "MEDITRADE DEL EBRO SERVICIO DE LECTURA, FACTURACIÓN Y MANTENIMIENTO "
            "DE CONTADORES CONFORME CONTRATO EN VIGOR TOTAL FACTURA 125,24 €",
            "lectura-contadores.pdf", providers,
        )

        self.assertEqual("GOMEZ_GROUP_METERING", key)
        self.assertEqual("MANTENIMIENTO", config["tipo_suministro"])

    def test_gomez_group_metering_profile_extracts_invoice_date_and_total(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["GOMEZ_GROUP_METERING"]

        result = lector_pdf.extraer_datos_factura(
            "F.FACTURA F. VCTO. Nº FACTURA RAZÓN SOCIAL LF26022852 02/03/2026 "
            "06/03/2026 GOMEZ GROUP METERING, S.L.U. TOTAL FACTURA ... 125,24 €",
            config,
        )

        self.assertEqual("LF26022852", result["num_factura"])
        self.assertEqual("2026-03-02", result["fecha_factura"])
        self.assertEqual(125.24, result["importe_total"])

    def test_gomez_group_metering_anchors_date_to_invoice_header(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["GOMEZ_GROUP_METERING"]

        result = lector_pdf.extraer_datos_factura(
            "Fecha de prestación 01/02/2026 F.FACTURA F. VCTO. Nº FACTURA "
            "RAZÓN SOCIAL LF26022852 02/03/2026 06/03/2026 TOTAL FACTURA 125,24 €",
            config,
        )

        self.assertEqual("2026-03-02", result["fecha_factura"])

    def test_gomez_group_metering_infers_full_month_from_billed_readings_label(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["GOMEZ_GROUP_METERING"]

        result = lector_pdf.extraer_datos_factura(
            "F.FACTURA F. VCTO. Nº FACTURA LF25040215 01/07/2025 05/07/2025 "
            "SERVICIO DE LECTURA, FACTURACIÓN Y MANTENIMIENTO DE CONTADORES. "
            "LECTURAS FACTURADAS: 2025 JUL TOTAL FACTURA 121,00 €",
            config,
        )

        self.assertEqual("2025-07-01", result["fecha_inicio"])
        self.assertEqual("2025-07-31", result["fecha_fin"])

    def test_maintenance_profile_uses_invoice_date_when_no_service_period_exists(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["MANTENIMIENTOS_ZARAGOZA"]

        result = lector_pdf.extraer_datos_factura(
            "INSTALACIONES ZARAGOZA S.L. Factura Número F2523682 "
            "Fecha 04/07/2025 MANTENIMIENTO DE SALAS DE CALDERAS F2523682 - 100,00 €",
            config,
        )

        self.assertEqual("2025-07-04", result["fecha_inicio"])
        self.assertEqual("2025-07-04", result["fecha_fin"])

    def test_catalogue_rejects_gomez_payment_notice_without_service_evidence(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "GOMEZ GROUP METERING, S.L.U. FACTURA pendiente LF26022852 "
            "TOTAL FACTURA 125,24 €. Consulte el estado de su pago.",
            "aviso-gomez.pdf", providers,
        )

        self.assertIsNone(key)
        self.assertIsNone(config)

    def test_catalogue_rejects_detailed_gomez_payment_reminder(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "RECORDATORIO DE PAGO GOMEZ GROUP METERING, S.L.U. F.FACTURA F. VCTO. "
            "Nº FACTURA RAZÓN SOCIAL LF26022852 SERVICIO DE LECTURA, FACTURACIÓN "
            "Y MANTENIMIENTO DE CONTADORES CONFORME CONTRATO EN VIGOR TOTAL FACTURA 125,24 €",
            "aviso-detallado-gomez.pdf", providers,
        )

        self.assertIsNone(key)
        self.assertIsNone(config)

    def test_catalogue_rejects_gomez_service_text_without_structured_invoice_header(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        key, config = lector_pdf.identificar_proveedor(
            "GOMEZ GROUP METERING, S.L.U. Nº FACTURA LF26022852 "
            "SERVICIO DE LECTURA, FACTURACIÓN Y MANTENIMIENTO DE CONTADORES "
            "TOTAL FACTURA 125,24 €",
            "gomez-sin-cabecera.pdf", providers,
        )

        self.assertIsNone(key)
        self.assertIsNone(config)

    def test_gomez_group_metering_profile_reads_legacy_total_before_label(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["GOMEZ_GROUP_METERING"]

        result = lector_pdf.extraer_datos_factura(
            "FACTURA\nGOMEZ GROUP METERING, S.L.U.\nNº FACTURA\nRAZÓN SOCIAL\n"
            "LF25040215 01/07/2025 05/07/2025\nCONCEPTO CANTIDAD PRECIO IMPORTE\n"
            "100,00 €\nBASE IMPONIBLE ...\nI.V.A. 100,00 € (21%) 21,00 €\n"
            "Cargo IBAN: ES41\nFORMA DE PAGO:\n121,00 €\nTOTAL FACTURA ...\n",
            config,
        )

        self.assertEqual(121.0, result["importe_total"])

    def test_gomez_group_metering_profile_reads_total_before_payment_label(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        config = providers["proveedores"]["GOMEZ_GROUP_METERING"]

        result = lector_pdf.extraer_datos_factura(
            "FACTURA GOMEZ GROUP METERING, S.L.U. LF25008221 02/01/2025 06/01/2025 "
            "LECTURAS FACTURADAS: 2025 ENE 100,00 € BASE IMPONIBLE "
            "I.V.A. 100,00 € (21%) 21,00 € Cargo IBAN: ES41 0081 1986 5600 "
            "0119 1920 121,00 € FORMA DE PAGO: TOTAL FACTURA ...",
            config,
        )

        self.assertEqual(121.0, result["importe_total"])

    def test_meditrade_readings_accept_short_year_and_ignore_report_footers(self):
        import xlwt

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "lecturas.xls"
            workbook = xlwt.Workbook()
            sheet = workbook.add_sheet("xmlrep")
            for row_index, row in enumerate((
                ("MEDITRADE DEL EBRO",),
                ("LISTADO DEL CONSUMO ENTRE DOS LECTURAS",),
                ("Cod.", "Propiedad", "Nombre", "", "", "", "01/6", "03/2026", "", "", "8 CONS. ACS"),
                (659, "PA2-1A", "VECINO", "", "", "", 144, 150, "", "", 6),
                (999, "   ", "C.P. PINTOR AGUAYO", "", "", "", 0, 0, "", "", 0),
                ("", "", "Totales....", "", "", "", 144, 150, "", "", 6),
            )):
                for column, value in enumerate(row):
                    sheet.write(row_index, column, value)
            workbook.save(str(path))

            analysis = source_analysis.analyse_tabular(path)

        self.assertEqual("reading", analysis.kind)
        self.assertEqual(1, len(json.loads(analysis.candidates["vecinos"])))
        self.assertEqual("ACS", analysis.candidates["tipo"])
        self.assertEqual("2026-01-01", analysis.candidates["fecha_inicio"])
        self.assertEqual("2026-03-31", analysis.candidates["fecha_fin"])

    def test_meditrade_xlsx_ignores_footer_with_empty_property_cell(self):
        from openpyxl import Workbook

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "lecturas.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Cod.", "Propiedad", "Nombre", "11/2025", "1/2026"])
            sheet.append([659, "PA2-1A", "VECINO", 144, 150])
            sheet.append([None, None, "Totales....", 144, 150])
            workbook.save(path)
            workbook.close()

            analysis = source_analysis.analyse_tabular(path)

        self.assertEqual("reading", analysis.kind)
        self.assertEqual(1, len(json.loads(analysis.candidates["vecinos"])))

    def test_meditrade_blank_final_reading_is_preserved_as_zero_for_review(self):
        import xlwt

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "lecturas-con-vacio.xls"
            workbook = xlwt.Workbook()
            sheet = workbook.add_sheet("xmlrep")
            for row_index, row in enumerate((
                ("Cod.", "Propiedad", "Nombre", "7/2024", "7/2025", "8 CONS. ACS"),
                (659, "PA2-1A", "VECINO", 117, "", ""),
            )):
                for column, value in enumerate(row):
                    sheet.write(row_index, column, value)
            workbook.save(str(path))

            analysis = source_analysis.analyse_tabular(path)

        self.assertEqual("reading", analysis.kind)
        rows = json.loads(analysis.candidates["vecinos"])
        self.assertEqual(117.0, rows[0]["val_ant"])
        self.assertEqual(0.0, rows[0]["val_act"])
        self.assertEqual("ACS", analysis.candidates["tipo"])

    def test_meditrade_owner_report_collects_following_email_line(self):
        import xlwt

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "propietarios.xls"
            workbook = xlwt.Workbook()
            sheet = workbook.add_sheet("propietarios")
            for row_index, row in enumerate((
                ("DATOS DE PROPIETARIOS",),
                ("Código", "Propiedad", "Nombre", "NIF", "Coeficiente"),
                ("000659", "PA2-1A", "ANA VECINA", "12345678A", "1,460000"),
                ("e-mail : ana@example.com",),
                ("Bloque:", "0002 -"),
            )):
                for column, value in enumerate(row):
                    sheet.write(row_index, column, value)
            workbook.save(str(path))

            analysis = source_analysis.analyse_tabular(path)

        self.assertEqual("owners", analysis.kind)
        self.assertEqual(
            [{"codigo_vivienda": "PA2-1A", "nombre_propietario": "ANA VECINA",
              "coeficiente": 1.46, "email": "ana@example.com"}],
            json.loads(analysis.candidates["propietarios"]),
        )

    def test_owner_table_accepts_enteros_participacion_header(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "propietarios-644.csv"
            path.write_text(
                "Codigo Vivienda;Nombre Propietario;Enteros Participación\n"
                "1-A;ANA VECINA;0,676\n",
                encoding="utf-8",
            )

            analysis = source_analysis.analyse_tabular(path)

        self.assertEqual("owners", analysis.kind)
        self.assertEqual(
            [{"codigo_vivienda": "1-A", "nombre_propietario": "ANA VECINA",
              "coeficiente": 0.676}],
            json.loads(analysis.candidates["propietarios"]),
        )

    def test_reference_workbook_is_not_mistaken_for_a_source_invoice(self):
        from openpyxl import Workbook

        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "ESTUDIO ACS.xlsx"
            workbook = Workbook()
            workbook.active.title = "DATOS"
            for name in ("GAS", "ELECTRICIDAD", "AGUA", "LECTURAS ACS M3", "ANALISIS"):
                workbook.create_sheet(name)
            workbook.save(path)
            workbook.close()

            analysis = source_analysis.analyse_tabular(path)

        self.assertEqual("other", analysis.kind)
        self.assertIn("modelo", analysis.review_message.lower())

    @mock.patch("pytesseract.image_to_string", return_value="texto OCR")
    @mock.patch("pdf2image.convert_from_path", return_value=[object()])
    def test_ocr_limits_scanned_pdf_to_the_invoice_cover_page(self, convert, _ocr):
        with mock.patch("sys.platform", "linux"):
            self.assertEqual("texto OCR", lector_pdf.extraer_texto_ocr("factura.pdf"))

        convert.assert_called_once_with(
            "factura.pdf", dpi=200, poppler_path=None, first_page=1, last_page=1,
        )

    def test_image_only_pdf_is_routed_to_ocr_before_pdfplumber(self):
        with tempfile.TemporaryDirectory() as directory:
            scanned = Path(directory) / "escaneado.pdf"
            native = Path(directory) / "nativo.pdf"
            scanned.write_bytes(b"%PDF-1.7 /XObject /Image /Image")
            native.write_bytes(b"%PDF-1.7 /Font /ToUnicode /Image")

            self.assertTrue(lector_pdf._pdf_probablemente_escaneado(scanned))
            self.assertFalse(lector_pdf._pdf_probablemente_escaneado(native))

    def test_ocr_normalisation_recovers_split_euro_cents(self):
        text = "Total a pagar 6.279 49€"
        self.assertEqual(
            "Total a pagar 6.279,49€", lector_pdf._normalizar_decimales_ocr(text),
        )

    def test_rapidocr_result_is_used_before_the_tesseract_fallback(self):
        with mock.patch("lector_pdf._rapidocr_text", return_value="NATURGY CLIENTES GAS"):
            result = lector_pdf.extraer_texto_ocr_con_diagnostico("factura_escaneada.png")

        self.assertEqual("NATURGY CLIENTES GAS", result.text)
        self.assertEqual("rapidocr", result.status)

    def test_provider_detection_normalises_common_ocr_spacing_and_accents(self):
        providers = {
            "proveedores": {
                "TOTAL": {
                    "nombre_display": "TotalEnergies",
                    "tipo_suministro": "GAS",
                    "firmas_identificacion": ["TOTAL ENERGIES"],
                },
            },
        }

        key, _config = lector_pdf.identificar_proveedor(
            "T0TAL   ENERGÍES factura de gas", "factura.pdf", providers,
        )

        self.assertEqual("TOTAL", key)

    def test_provider_detection_rejects_equal_evidence(self):
        providers = {
            "proveedores": {
                "UNO": {"nombre_display": "Uno", "tipo_suministro": "GAS", "firmas_identificacion": ["ACME"]},
                "DOS": {"nombre_display": "Dos", "tipo_suministro": "GAS", "firmas_identificacion": ["ACME"]},
            },
        }

        self.assertEqual((None, None), lector_pdf.identificar_proveedor("Factura ACME", "factura.pdf", providers))

    def test_unreadable_scan_reports_diagnostic_without_install_instructions(self):
        providers = {"proveedores": {}}
        diagnostic = lector_pdf.OCRResult(
            text="", status="no_text",
            detail="El OCR no obtuvo texto legible de la primera página.",
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "scan.pdf"
            path.touch()
            with (
                mock.patch("lector_pdf.extraer_texto", return_value=""),
                mock.patch(
                    "lector_pdf.extraer_texto_ocr_con_diagnostico",
                    return_value=diagnostic,
                ),
            ):
                result = lector_pdf.procesar_archivo(str(path), "658", proveedores=providers)

        self.assertFalse(result["ok"])
        self.assertEqual("SIN_TEXTO", result["motivo"])
        self.assertIn("OCR no obtuvo texto", result["detalle"])
        self.assertNotIn("instala", result["detalle"].lower())
        self.assertNotIn("descarga", result["detalle"].lower())

    def test_totalenergies_credit_note_is_accepted_as_a_negative_invoice(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        text = (
            "Factura gas TotalEnergies Electricidad y Gas España, S.A.U. "
            "Nº Factura: ABOGAS2600002334 FECHA FACTURA: 8 de junio de 2026 "
            "Periodo de facturación: De 31/03/2026 al 23/04/2026 "
            "Total (kWh): 84.684,16 TOTAL IMPORTE FACTURA -6.988,29 €"
        )
        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "credit.pdf"
            path.touch()
            with mock.patch("lector_pdf.extraer_texto", return_value=text):
                result = lector_pdf.procesar_archivo(
                    str(path), "658", proveedores=providers,
                )

        self.assertTrue(result["ok"])
        self.assertEqual("FACTURA", result["tipo"])
        self.assertEqual(-6988.29, result["datos"]["importe_total"])

    def test_invoice_analysis_never_renames_the_archived_source_file(self):
        providers = lector_pdf.cargar_proveedores(
            str(PROJECT_ROOT / "config" / "proveedores.json")
        )
        text = (
            "Factura gas TotalEnergies Electricidad y Gas España, S.A.U. "
            "CIF/NIF: H50385863 Nº Factura: FGAS2600026546 "
            "FECHA FACTURA: 28 de abril de 2026 "
            "Periodo de facturación: De 31/03/2026 al 23/04/2026 "
            "Total (kWh): 84.684,16 TOTAL IMPORTE FACTURA 6.988,29 €"
        )
        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "archived-source.pdf"
            path.touch()
            with mock.patch("lector_pdf.extraer_texto", return_value=text):
                result = lector_pdf.procesar_archivo(
                    str(path), "658", proveedores=providers,
                )

            self.assertTrue(path.exists())
            self.assertFalse((path.parent / "658_archived-source.pdf").exists())

        self.assertTrue(result["ok"])


class TabularRobustnessTest(unittest.TestCase):
    def workbook(self, directory, sheets):
        from openpyxl import Workbook
        book = Workbook()
        book.remove(book.active)
        for title, rows in sheets:
            sheet = book.create_sheet(title)
            for row in rows:
                sheet.append(row)
        path = Path(directory) / "datos.xlsx"
        book.save(path)
        return path

    def test_data_on_a_later_sheet_is_found_behind_a_cover_sheet(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self.workbook(directory, [
                ("Portada", [["Informe de la comunidad"]]),
                ("Datos", [["Vivienda", "Nombre", "Coeficiente (%)"], ["1A", "Ana", "1,5"]]),
            ])
            analysis = source_analysis.analyse_tabular(path)
        self.assertEqual("owners", analysis.kind)

    def test_headers_with_units_and_extra_words_still_match(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self.workbook(directory, [("Lecturas", [
                ["Vivienda", "Servicio", "Fecha lectura anterior", "Fecha lectura actual",
                 "Lectura anterior (m3)", "Lectura actual (m3)"],
                ["1A", "ACS", "01/01/26", "01/02/26", "1.234,5 m3", "1,250.75"],
            ])])
            analysis = source_analysis.analyse_tabular(path)
        self.assertEqual("reading", analysis.kind)
        rows = json.loads(analysis.candidates["vecinos"])
        self.assertEqual(
            ("2026-01-01", 1234.5, 1250.75),
            (rows[0]["fecha_ant"], rows[0]["val_ant"], rows[0]["val_act"]),
        )

    def test_exact_header_wins_over_a_longer_header_with_the_same_prefix(self):
        with tempfile.TemporaryDirectory() as directory:
            path = self.workbook(directory, [("Lecturas", [
                ["Vivienda", "Tipo", "Tipo contador", "Fecha ant", "Fecha act", "Val ant", "Val act"],
                ["1A", "ACS", "X", "2026-01-01", "2026-02-01", 1, 2],
            ])])
            analysis = source_analysis.analyse_tabular(path)
        self.assertEqual("reading", analysis.kind)

    def test_cp1252_csv_is_readable(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "propietarios.csv"
            path.write_bytes("Vivienda;Nombre;Coeficiente\n1A;José Muñoz;1,5\n".encode("cp1252"))
            analysis = source_analysis.analyse_tabular(path)
        self.assertEqual("owners", analysis.kind)
        self.assertIn("Muñoz", analysis.candidates["propietarios"])

    def test_number_parser_handles_both_decimal_conventions(self):
        parse = source_analysis._tabular_number
        self.assertEqual(1234.5, parse("1.234,5"))
        self.assertEqual(1234.56, parse("1,234.56"))
        self.assertEqual(1234567.0, parse("1.234.567"))
        self.assertEqual(12.5, parse("12,5 m3"))
        with self.assertRaises(ValueError):
            parse("-3")



class ProviderLearningTest(unittest.TestCase):
    """El proveedor confirmado se usa y su CIF se aprende para la siguiente factura."""

    REGISTRY = provider_registry_from_payload({"proveedores": {
        "ACME": {
            "aliases": ["ACME ENERGIA"], "document_types": ["invoice"],
            "service_family": "GAS", "extractor_family": "gas_fuel",
            "required_signatures": [r"\bFACTURA\b"],
        },
    }})
    INVOICE = (
        "FACTURA F-{n} Fecha factura: 03/03/2026 Emisor CIF: A-95.758.389 "
        "Cliente Comunidad de Propietarios NIF H12345674 "
        "Periodo de facturacion 01/02/2026 al 28/02/2026 "
        "Base imponible 100,00 EUR IVA 21,00 EUR Total factura 121,00 EUR"
    )

    def setUp(self):
        from contextlib import redirect_stdout
        from io import StringIO
        import gestor_bd
        self.directory = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(Path(self.directory.name) / "g.db"))
        self.connection = gestor_bd.conectar(str(Path(self.directory.name) / "g.db"))

    def tearDown(self):
        self.connection.close()
        self.directory.cleanup()

    def analyse(self, text, name, **kwargs):
        path = Path(self.directory.name) / name
        path.write_bytes(name.encode())
        return source_analysis.analyse_source(
            path, community_code="658", connection=self.connection,
            provider_registry=self.REGISTRY,
            text_extractor=lambda *_: TextExtraction(text, "pdf_text", (1,), {}, 1, False),
            **kwargs,
        )

    def test_confirmed_provider_is_used_and_its_tax_id_recognises_the_next_invoice(self):
        unknown = self.analyse(self.INVOICE.format(n=1), "a.pdf")
        self.assertIsNone(unknown.provider_key)

        confirmed = self.analyse(self.INVOICE.format(n=1), "a.pdf", forced_provider="acme energia")
        self.assertEqual("ACME", confirmed.provider_key)
        self.assertEqual("GAS", confirmed.candidates["tipo_suministro"])
        self.assertEqual(
            {"A95758389": "ACME"}, source_analysis.load_learned_tax_ids(self.connection),
        )

        # Otra factura del mismo emisor sin su nombre: se reconoce por el CIF.
        later = self.analyse(self.INVOICE.format(n=2), "b.pdf")
        self.assertEqual("ACME", later.provider_key)

    def test_office_tax_id_is_never_learned_as_the_issuer(self):
        import office_settings
        office_settings.save_office_settings(
            self.connection, office_settings.OfficeSettings(name="Despacho", tax_id="B50000009"),
        )
        text = self.INVOICE.format(n=5) + " A la atención del administrador CIF B50000009"
        self.analyse(text, "e.pdf", forced_provider="ACME")
        self.assertEqual({"A95758389": "ACME"}, source_analysis.load_learned_tax_ids(self.connection))

    def test_ambiguous_documents_do_not_teach_a_tax_id(self):
        text = self.INVOICE.format(n=3) + " Distribuidora CIF B50000009 ACME ENERGIA"
        self.analyse(text, "c.pdf")
        self.assertEqual({}, source_analysis.load_learned_tax_ids(self.connection))

    def test_unknown_forced_provider_keeps_the_name(self):
        result = self.analyse(self.INVOICE.format(n=4), "d.pdf", forced_provider="Talleres Pepe")
        self.assertIsNone(result.provider_key)
        self.assertEqual("Talleres Pepe", result.candidates["proveedor"])

    def test_provider_outside_the_catalog_is_learned_from_its_tax_id(self):
        first = self.analyse(self.INVOICE.format(n=6), "f.pdf", forced_provider="Talleres Pepe")
        self.assertEqual("Talleres Pepe", first.candidates["proveedor"])
        self.assertEqual(
            {"A95758389": "Talleres Pepe"}, source_analysis.load_custom_issuers(self.connection),
        )

        # La siguiente factura del mismo emisor ya no pide confirmación.
        later = self.analyse(self.INVOICE.format(n=7), "g.pdf")
        self.assertEqual("Talleres Pepe", later.candidates["proveedor"])
        self.assertEqual("provider_learned", later.disposition)
        self.assertIsNone(later.provider_key)

    def test_a_learned_issuer_is_not_renamed_by_a_later_confirmation(self):
        self.analyse(self.INVOICE.format(n=8), "h.pdf", forced_provider="Talleres Pepe")
        self.analyse(self.INVOICE.format(n=9), "i.pdf", forced_provider="Otro nombre")
        self.assertEqual(
            {"A95758389": "Talleres Pepe"}, source_analysis.load_custom_issuers(self.connection),
        )

    def test_known_custom_issuer_cannot_win_by_eliminating_an_unknown_tax_id(self):
        self.analyse(self.INVOICE.format(n=10), "a.pdf", forced_provider="Talleres Pepe")
        for first, second in (("A95758389", "B00000018"), ("B00000018", "A95758389")):
            with self.subTest(first=first):
                text = f"Otro Taller SL\nCIF {first}\nFACTURA F-11\nSubcontratista CIF {second}\nIVA 21%\nTOTAL 121 EUR"
                result = self.analyse(text, "b.pdf")
                self.assertEqual("invoice", result.kind)
                self.assertNotEqual("provider_learned", result.disposition)
                self.assertFalse(result.candidates.get("proveedor"))

    def test_ambiguous_tax_ids_do_not_teach_a_custom_issuer(self):
        text = self.INVOICE.format(n=10) + " Distribuidora CIF B50000009"
        self.analyse(text, "j.pdf", forced_provider="Talleres Pepe")
        self.assertEqual({}, source_analysis.load_custom_issuers(self.connection))



class CreditNoteConsumptionSignTest(unittest.TestCase):
    """El PDF de un abono imprime el consumo sin signo; el importe va en negativo."""

    def test_a_negative_credit_note_gets_a_negative_consumption(self):
        candidates = {"importe_total": "-6988.29", "consumo_kwh": "84684.16", "consumo_total": "84684.16"}
        evidence = {"consumo_kwh": FieldEvidence("84684.16", "high", "text", {}, "period-consumption:v1")}

        source_analysis._negate_credit_note_consumption(candidates, evidence)

        self.assertEqual("-84684.16", candidates["consumo_kwh"])
        self.assertEqual("-84684.16", candidates["consumo_total"])
        self.assertEqual("-84684.16", evidence["consumo_kwh"].value)

    def test_a_normal_invoice_and_an_already_negative_consumption_are_left_alone(self):
        normal = {"importe_total": "6988.29", "consumo_kwh": "84684.16"}
        credit = {"importe_total": "-10.00", "consumo_kwh": "-5"}

        source_analysis._negate_credit_note_consumption(normal, {})
        source_analysis._negate_credit_note_consumption(credit, {})

        self.assertEqual("84684.16", normal["consumo_kwh"])
        self.assertEqual("-5", credit["consumo_kwh"])

    def test_a_credit_note_without_consumption_is_not_invented(self):
        candidates = {"importe_total": "-10.00", "consumo_kwh": "0"}

        source_analysis._negate_credit_note_consumption(candidates, {})

        self.assertEqual("0", candidates["consumo_kwh"])

    def test_a_normal_invoice_left_negative_by_a_previous_balance_keeps_its_consumption(self):
        candidates = {"importe_total": "-15.40", "termino_variable": "188.16", "consumo_kwh": "980"}

        source_analysis._negate_credit_note_consumption(candidates, {}, "invoice")

        self.assertEqual("980", candidates["consumo_kwh"])

    def test_a_credit_note_printing_its_breakdown_unsigned_is_still_compensated(self):
        candidates = {"importe_total": "-15.40", "termino_variable": "188.16", "consumo_kwh": "980"}

        source_analysis._negate_credit_note_consumption(candidates, {}, "credit_note")

        self.assertEqual("-980", candidates["consumo_kwh"])

    def test_a_credit_note_read_as_invoice_is_recognised_by_its_negative_charges(self):
        candidates = {"importe_total": "-6988.29", "base_imponible": "-6352.99",
                      "termino_variable": "-5565.93", "consumo_kwh": "84684.16"}

        source_analysis._negate_credit_note_consumption(candidates, {}, "invoice")

        self.assertEqual("-84684.16", candidates["consumo_kwh"])


class NegativeNaturgyTotalTest(unittest.TestCase):
    """Un saldo a favor deja la factura en negativo; perder el signo la cobraría."""

    def _total(self, text):
        providers = lector_pdf.cargar_proveedores(str(PROJECT_ROOT / "config" / "proveedores.json"))
        config = providers["proveedores"]["NATURGY_CLIENTES_GAS"]
        return lector_pdf.extraer_datos_factura(text, config)["importe_total"]

    def test_the_minus_sign_of_the_total_is_kept(self):
        for text in ("Total a pagar -15,40 €", "Total a pagar\n4500\n-15,40 €", "-15,40 € Total a pagar"):
            with self.subTest(text=text):
                self.assertEqual(-15.40, self._total(text))

    def test_a_dash_joined_to_a_previous_number_is_not_a_sign(self):
        self.assertEqual(326.98, self._total("Total a pagar 2026-326,98 €"))


if __name__ == "__main__":
    unittest.main()
