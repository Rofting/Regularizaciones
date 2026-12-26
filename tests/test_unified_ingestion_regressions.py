"""Regressions for the complete analysed-source producer/consumer workflow."""
import json
import sqlite3
import unittest
from contextlib import closing
from pathlib import Path
from datetime import date
from types import SimpleNamespace
from unittest.mock import patch

from tests import test_expedient_flow
from tests.test_expedient_ui import FakeWidget
import case_ingestion
import case_distribution
import case_letter_service
import database_reset
import db_migrations
import document_review
import excel_export_service
import expedient_service
import expedient_ui
import gestor_bd
import source_analysis
from excel_profiles import ConceptRule
from source_analysis import SourceAnalysis, SourceLocator


class UnifiedIngestionRegressionTest(unittest.TestCase):
    setUp = test_expedient_flow.ExpedientFlowTest.setUp
    tearDown = test_expedient_flow.ExpedientFlowTest.tearDown
    add_later_reading = test_expedient_flow.ExpedientFlowTest.add_later_reading
    add_confirmed_reading = test_expedient_flow.ExpedientFlowTest.add_confirmed_reading
    _prepare_structural_case = test_expedient_flow.ExpedientFlowTest._prepare_structural_case

    def ingest(self, analysis, path=None, case=None):
        self.connection.commit()
        return case_ingestion.add_analysed_document_to_case(
            self.connection, (case or self.case).id_case,
            source_path=path or self.source_path, archive_root=self.archive_root,
            analysis=analysis,
        ).document

    def confirm(self, document, case=None):
        return case_ingestion.confirm_source_candidates(
            self.connection, (case or self.case).id_case, document.id_document,
            confirmed_by="Jose",
        )

    def invoice_analysis(self):
        return source_analysis.analyse_pdf(self.source_path, pdf_processor=lambda *_: {
            "ok": True, "tipo": "FACTURA", "datos": {
                "tipo_suministro": "GAS", "fecha_inicio": "2026-01-01",
                "fecha_fin": "2026-01-31", "importe_total": 128.10,
                "termino_fijo": 28.10, "termino_variable": 100.0,
            },
        })

    def test_second_pdf_same_total_different_consumption_requires_review(self):
        for index, usage in enumerate(("1000", "1200")):
            pdf = self.root / f"version{index}.pdf"
            pdf.write_bytes(f"%PDF-1.4 consumo {usage}".encode())
            values = dict(self.invoice_analysis().candidates, num_factura="F-100",
                          cups_o_referencia="SINTETICO", consumo_total=usage, unidad_consumo="kWh")
            document = case_ingestion.add_document_to_case(
                self.connection, self.case.id_case, source_path=pdf, archive_root=self.archive_root,
                document_kind="invoice", candidates=values, required_fields=()).document
            case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        rows = self.connection.execute("SELECT consumo_total FROM facturas").fetchall()
        self.assertEqual([1000], [row[0] for row in rows])
        self.assertEqual("consumo_total", self.connection.execute(
            "SELECT field_name FROM review_issues WHERE code='INVOICE_CONFLICT' AND status='open'"
        ).fetchone()[0])

    def test_clean_analysed_invoice_is_applied_automatically(self):
        self.ingest(self.invoice_analysis())
        self._prepare_structural_case()
        self.assertEqual("ready_for_calculation", document_review.validate_case_ready(
            self.connection, self.case.id_case,
        ).status)
        self.assertEqual(1, self.connection.execute("SELECT COUNT(*) FROM facturas").fetchone()[0])

    def test_empty_intake_does_not_advance_an_expedient_without_sources(self):
        automatic, ready = case_ingestion.finalize_case_source_intake(
            self.connection, self.case.id_case,
        )

        self.assertEqual(0, automatic)
        self.assertFalse(ready)
        self.assertEqual(
            "draft",
            expedient_service.get_case(self.connection, self.case.id_case).status,
        )

    def test_invoice_outside_case_uses_the_dedicated_dismissal_issue(self):
        self.connection.execute(
            """INSERT INTO excel_template_profiles
               (id_comunidad,profile_key,profile_version,template_relative_path,
                template_sha256,profile_sha256,status)
               VALUES (?,'658_acs_v1','1','plantillas/comunidades/658/658_acs_v1.xlsx',
                       'template','profile','active')""",
            (self.community_id,),
        )
        self.connection.commit()
        document = self.ingest(SourceAnalysis.invoice({
            "proveedor": "Naturgy Clientes S.A.U.",
            "tipo_suministro": "GAS",
            "fecha_inicio": "2024-01-01",
            "fecha_fin": "2024-01-31",
            "importe_total": "31.77",
        }, confidence="high"))

        issue = document_review.list_open_issues(
            self.connection, self.case.id_case,
        )[0]
        self.assertEqual("INVOICE_OUTSIDE_PERIOD", issue.code)
        self.assertEqual("document.eligibility", issue.field_name)
        self.assertEqual(0, self.connection.execute(
            "SELECT COUNT(*) FROM facturas WHERE archivo_origen=?",
            (str(document.archived_path),),
        ).fetchone()[0])

    def test_reanalysis_replaces_legacy_eligibility_issue_and_can_be_dismissed(self):
        self.connection.execute(
            """INSERT INTO excel_template_profiles
               (id_comunidad,profile_key,profile_version,template_relative_path,
                template_sha256,profile_sha256,status)
               VALUES (?,'658_acs_v1','1','plantillas/comunidades/658/658_acs_v1.xlsx',
                       'template','profile','active')""",
            (self.community_id,),
        )
        self.connection.commit()
        analysis = SourceAnalysis.invoice({
            "proveedor": "Naturgy Clientes S.A.U.",
            "tipo_suministro": "GAS",
            "fecha_inicio": "2024-01-01",
            "fecha_fin": "2024-01-31",
            "importe_total": "31.77",
        }, confidence="high")
        document = self.ingest(analysis)
        self.connection.execute(
            "DELETE FROM review_issues WHERE id_document=?",
            (document.id_document,),
        )
        document_review.create_review_issue(
            self.connection,
            self.case.id_case,
            document.id_document,
            code="ELIGIBILITY_REVIEW_REQUIRED",
            field_name="document.eligibility",
            detected_value="period_outside_case",
            message="Incidencia heredada de una versión anterior",
        )

        case_ingestion.reanalyze_case_documents(
            self.connection,
            self.case.id_case,
            analyser=lambda _path: analysis,
        )

        issues = document_review.list_open_issues(
            self.connection, self.case.id_case,
        )
        self.assertEqual(["INVOICE_OUTSIDE_PERIOD"], [issue.code for issue in issues])
        document_review.dismiss_invoice_outside_period(
            self.connection,
            issues[0].id_issue,
            reason="Pertenece a otro ejercicio",
            dismissed_by="gestora",
        )
        self._prepare_structural_case()
        self.assertEqual(
            "under_review",
            document_review.validate_case_ready(
                self.connection, self.case.id_case,
            ).status,
        )

    def test_confirmation_applies_invoice_and_export_input_changes_after_correction(self):
        document = self.ingest(self.invoice_analysis())
        self._prepare_structural_case()
        self.assertTrue(callable(getattr(case_ingestion, "confirm_source_candidates", None)),
                        "Production ingestion needs a reachable confirmation operation")
        self.confirm(document)
        profile = SimpleNamespace(key="test", version="1", source_sha256="test",
                                  active_modules=(), concepts=(), onboarding_configuration={})
        context = excel_export_service._input_case_context(self.connection, self.case.id_case)
        before = excel_export_service._input_hash(self.connection, context, profile)
        self.assertEqual(128.1, self.connection.execute("SELECT importe_total FROM facturas").fetchone()[0])
        issue = document_review.create_review_issue(
            self.connection, self.case.id_case, document.id_document,
            code="CHECK", field_name="importe_total", message="Comprobar total",
        )
        document_review.resolve_issue(self.connection, issue.id_issue, value="129.10", reason="Original")
        self.assertEqual(129.1, self.connection.execute("SELECT importe_total FROM facturas").fetchone()[0])
        self.assertNotEqual(before, excel_export_service._input_hash(self.connection, context, profile))
        self.assertEqual("ready_for_calculation", document_review.validate_case_ready(
            self.connection, self.case.id_case).status)

    def test_reanalysis_with_new_candidates_blocks_export_until_confirmation(self):
        document = self.ingest(self.invoice_analysis())
        self._prepare_structural_case()
        self.confirm(document)
        document_review.validate_case_ready(self.connection, self.case.id_case)
        candidates = dict(self.invoice_analysis().candidates)
        candidates["proveedor"] = "Proveedor detectado"
        case_ingestion.reanalyze_case_documents(self.connection, self.case.id_case,
            analyser=lambda _: SourceAnalysis.invoice(candidates))
        with self.assertRaisesRegex(excel_export_service.ExportBlockedError, "confirm|valid|revis"):
            excel_export_service._case_context(self.connection, self.case.id_case)

    def test_reanalysis_of_manual_reading_classification_recreates_required_issues(self):
        document = self.ingest(SourceAnalysis.unknown())
        classification_issue = document_review.list_open_issues(
            self.connection, self.case.id_case,
        )[0]
        document_review.resolve_issue(
            self.connection, classification_issue.id_issue,
            value="reading", reason="Clasificación comprobada manualmente",
        )
        document_review.record_candidates(
            self.connection, document.id_document, {"tipo": "ACS"},
            source="manual", validation_status="validated",
        )

        case_ingestion.reanalyze_case_documents(
            self.connection, self.case.id_case,
            analyser=lambda _: SourceAnalysis.unknown(),
        )

        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(
            {"fecha_inicio", "fecha_fin", "vecinos"},
            {issue.field_name for issue in issues},
        )
        stored = self.connection.execute(
            """SELECT value, source, validation_status FROM extraction_candidates
               WHERE id_document=? AND field_name='tipo'""",
            (document.id_document,),
        ).fetchone()
        self.assertEqual(("ACS", "manual", "validated"), tuple(stored))

    def test_reanalysis_auto_corrects_unmistakable_invoice_misclassified_as_reading(self):
        document = self.ingest(SourceAnalysis.unknown())
        issue = document_review.list_open_issues(self.connection, self.case.id_case)[0]
        document_review.resolve_issue(
            self.connection, issue.id_issue,
            value="reading", reason="Clasificación inicial",
        )

        case_ingestion.reanalyze_case_documents(
            self.connection, self.case.id_case,
            analyser=lambda _: SourceAnalysis.invoice({
                "proveedor": "OFICINA MUNICIPAL DEL AGUA",
                "tipo_suministro": "AGUA", "fecha_inicio": "2026-01-01",
                "fecha_fin": "2026-01-31", "importe_total": "177.84",
            }, confidence="high"),
        )

        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual((), issues)
        stored_kind = self.connection.execute(
            "SELECT document_kind FROM source_documents WHERE id_document=?",
            (document.id_document,),
        ).fetchone()[0]
        self.assertEqual("invoice", stored_kind)
        audit = self.connection.execute(
            """SELECT corrected_value,resolved_by FROM manual_corrections AS correction
               JOIN review_issues AS issue ON issue.id_issue=correction.id_issue
               WHERE issue.id_document=? AND issue.field_name='document_kind'
               ORDER BY correction.id_correction DESC LIMIT 1""",
            (document.id_document,),
        ).fetchone()
        self.assertEqual(("invoice", "deteccion_automatica"), tuple(audit))

    def test_unknown_reanalysis_does_not_erase_previous_candidates(self):
        document = self.ingest(SourceAnalysis.invoice({
            "proveedor": "Proveedor fiable",
            "tipo_suministro": "GAS",
            "fecha_inicio": "2026-01-01",
            "fecha_fin": "2026-01-31",
            "importe_total": "128.10",
        }, confidence="medium"))

        case_ingestion.reanalyze_case_documents(
            self.connection, self.case.id_case,
            analyser=lambda _: SourceAnalysis.unknown(),
        )

        stored = {
            row["field_name"]: row["value"]
            for row in self.connection.execute(
                "SELECT field_name,value FROM extraction_candidates WHERE id_document=?",
                (document.id_document,),
            ).fetchall()
        }
        self.assertEqual("Proveedor fiable", stored["proveedor"])
        self.assertEqual("128.10", stored["importe_total"])
        self.assertEqual("2026-01-01", stored["fecha_inicio"])
        self.assertEqual("2026-01-31", stored["fecha_fin"])

    def test_reanalysis_replaces_invalid_manual_type_with_high_confidence_extraction(self):
        rows = [{
            "vivienda": "A", "fecha_ant": "2026-01-01", "val_ant": 1,
            "fecha_act": "2026-01-31", "val_act": 2,
        }]
        document = self.ingest(SourceAnalysis(
            "reading", "medium", {
                "tipo": "ACS", "fecha_inicio": "2026-01-01",
                "fecha_fin": "2026-01-31", "vecinos": json.dumps(rows),
            }, (),
        ))
        document_review.record_candidates(
            self.connection, document.id_document, {"tipo": "12123"},
            source="manual", validation_status="validated",
        )

        case_ingestion.reanalyze_case_documents(
            self.connection, self.case.id_case,
            analyser=lambda _: SourceAnalysis.reading({
                "tipo": "ACS", "fecha_inicio": "2026-01-01",
                "fecha_fin": "2026-01-31", "vecinos": json.dumps(rows),
            }),
        )

        stored = self.connection.execute(
            """SELECT value,source FROM extraction_candidates
               WHERE id_document=? AND field_name='tipo'""",
            (document.id_document,),
        ).fetchone()
        self.assertEqual("ACS", stored["value"])
        self.assertIn(stored["source"], {"analysis", "analysis_recovery"})
        audit = self.connection.execute(
            """SELECT original_value,corrected_value,resolved_by
               FROM manual_corrections AS correction
               JOIN review_issues AS issue ON issue.id_issue=correction.id_issue
               WHERE issue.id_document=? AND issue.field_name='tipo'
               ORDER BY correction.id_correction DESC LIMIT 1""",
            (document.id_document,),
        ).fetchone()
        self.assertEqual(("12123", "ACS", "deteccion_automatica"), tuple(audit))

    def test_reanalysis_recovers_a_manual_invoice_date_far_outside_service_period(self):
        document = self.ingest(SourceAnalysis.invoice({
            "proveedor": "Naturgy Clientes S.A.U.",
            "tipo_suministro": "GAS",
            "fecha_factura": "2021-11-20",
            "fecha_inicio": "2026-01-23",
            "fecha_fin": "2026-02-25",
            "importe_total": "6279.49",
        }, confidence="medium"))
        document_review.record_candidates(
            self.connection,
            document.id_document,
            {"fecha_factura": "2021-11-20"},
            source="manual",
            validation_status="validated",
        )

        case_ingestion.reanalyze_case_documents(
            self.connection,
            self.case.id_case,
            analyser=lambda _: SourceAnalysis.invoice({
                "proveedor": "Naturgy Clientes S.A.U.",
                "tipo_suministro": "GAS",
                "fecha_factura": "2026-03-02",
                "fecha_inicio": "2026-01-23",
                "fecha_fin": "2026-02-25",
                "importe_total": "6279.49",
            }, confidence="high"),
        )

        stored = self.connection.execute(
            """SELECT value,source FROM extraction_candidates
               WHERE id_document=? AND field_name='fecha_factura'""",
            (document.id_document,),
        ).fetchone()
        self.assertEqual(("2026-03-02", "analysis_recovery"), tuple(stored))
        audit = self.connection.execute(
            """SELECT original_value,corrected_value,resolved_by
               FROM manual_corrections AS correction
               JOIN review_issues AS issue ON issue.id_issue=correction.id_issue
               WHERE issue.id_document=? AND issue.field_name='fecha_factura'
               ORDER BY correction.id_correction DESC LIMIT 1""",
            (document.id_document,),
        ).fetchone()
        self.assertEqual(
            ("2021-11-20", "2026-03-02", "deteccion_automatica"), tuple(audit),
        )

    def test_resolving_classification_updates_effective_document_kind_immediately(self):
        document = self.ingest(SourceAnalysis.unknown())
        issue = document_review.list_open_issues(self.connection, self.case.id_case)[0]

        document_review.resolve_issue(
            self.connection, issue.id_issue,
            value="invoice", reason="Contenido de factura comprobado",
        )

        stored_kind = self.connection.execute(
            "SELECT document_kind FROM source_documents WHERE id_document=?",
            (document.id_document,),
        ).fetchone()[0]
        self.assertEqual("invoice", stored_kind)

    def test_invoice_candidates_misclassified_as_reading_request_reclassification(self):
        document = case_ingestion.add_document_to_case(
            self.connection, self.case.id_case,
            source_path=self.source_path, archive_root=self.archive_root,
            document_kind="reading",
            candidates={
                "tipo_suministro": "AGUA", "fecha_inicio": "2026-01-01",
                "fecha_fin": "2026-01-31", "importe_total": "177.84",
            },
            required_fields=(),
        ).document
        self.connection.execute(
            """UPDATE source_documents
               SET classification_confidence='low', status='under_review'
               WHERE id_document=?""",
            (document.id_document,),
        )

        case_ingestion.ensure_pending_source_issues(self.connection, self.case.id_case)

        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(1, len(issues))
        self.assertEqual("DOCUMENT_CLASSIFICATION_REQUIRED", issues[0].code)
        self.assertEqual("document_kind", issues[0].field_name)
        document_review.resolve_issue(
            self.connection, issues[0].id_issue,
            value="invoice", reason="El contenido corresponde a una factura",
        )
        confirmed = case_ingestion.confirm_source_candidates(
            self.connection, self.case.id_case, document.id_document,
            confirmed_by="Jose",
        )
        self.assertEqual("validated", confirmed.status)
        self.assertEqual(1, self.connection.execute("SELECT COUNT(*) FROM facturas").fetchone()[0])

    def test_pending_reading_with_invalid_type_becomes_actionable(self):
        rows = [{
            "vivienda": "A", "fecha_ant": "2026-01-01", "val_ant": 0,
            "fecha_act": "2026-01-31", "val_act": 0,
        }]
        document = case_ingestion.add_document_to_case(
            self.connection, self.case.id_case,
            source_path=self.reading_file, archive_root=self.archive_root,
            document_kind="reading",
            candidates={"tipo": "12123", "vecinos": json.dumps(rows)},
            required_fields=(),
        ).document
        self.connection.execute(
            """UPDATE source_documents
               SET classification_confidence='low', status='under_review'
               WHERE id_document=?""",
            (document.id_document,),
        )

        ensure = getattr(case_ingestion, "ensure_pending_source_issues", None)
        self.assertTrue(callable(ensure), "Pending sources need an actionable review operation")
        ensure(self.connection, self.case.id_case)

        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(["tipo"], [issue.field_name for issue in issues])
        with self.assertRaisesRegex(ValueError, "ACS|CALEFACCION"):
            document_review.resolve_issue(
                self.connection, issues[0].id_issue,
                value="12123", reason="Valor copiado del documento",
            )

    def test_pending_source_with_invalid_structured_data_becomes_actionable(self):
        document = case_ingestion.add_document_to_case(
            self.connection, self.case.id_case,
            source_path=self.reading_file, archive_root=self.archive_root,
            document_kind="reading",
            candidates={"vecinos": "{contenido dañado"},
            required_fields=(),
        ).document
        self.connection.execute(
            """UPDATE source_documents
               SET classification_confidence='medium', status='under_review'
               WHERE id_document=?""",
            (document.id_document,),
        )

        case_ingestion.ensure_pending_source_issues(self.connection, self.case.id_case)

        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(["vecinos"], [issue.field_name for issue in issues])
        self.assertIn("formato", issues[0].message.lower())

    def test_pending_invoice_with_invalid_amount_becomes_actionable(self):
        document = case_ingestion.add_document_to_case(
            self.connection, self.case.id_case,
            source_path=self.source_path, archive_root=self.archive_root,
            document_kind="invoice",
            candidates={
                "tipo_suministro": "GAS", "fecha_inicio": "2026-01-01",
                "fecha_fin": "2026-01-31", "importe_total": "no-numérico",
            },
            required_fields=(),
        ).document
        self.connection.execute(
            """UPDATE source_documents
               SET classification_confidence='medium', status='under_review'
               WHERE id_document=?""",
            (document.id_document,),
        )

        case_ingestion.ensure_pending_source_issues(self.connection, self.case.id_case)

        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(["importe_total"], [issue.field_name for issue in issues])

    def test_direct_invoice_application_always_requires_both_period_dates(self):
        document = case_ingestion.add_document_to_case(
            self.connection, self.case.id_case,
            source_path=self.source_path, archive_root=self.archive_root,
            document_kind="invoice",
            candidates={"tipo_suministro": "GAS", "importe_total": "128.10"},
            required_fields=(),
        ).document
        self.connection.execute(
            """UPDATE extraction_candidates SET validation_status='validated'
               WHERE id_document=?""",
            (document.id_document,),
        )

        with self.assertRaisesRegex(ValueError, "fecha_inicio.*fecha_fin"):
            case_ingestion.apply_confirmed_source(
                self.connection, self.case.id_case, document.id_document,
            )
        self.assertEqual(
            0, self.connection.execute("SELECT COUNT(*) FROM facturas").fetchone()[0],
        )

    def test_invoice_confirmation_does_not_apply_rejected_required_dates(self):
        document = self.ingest(self.invoice_analysis())
        self.connection.execute("UPDATE extraction_candidates SET validation_status='rejected' WHERE id_document=? AND field_name='fecha_inicio'", (document.id_document,))
        with self.assertRaisesRegex(ValueError, "fecha_inicio"):
            self.confirm(document)
        # La factura limpia se publicó al analizarla; rechazar una fecha después
        # impide confirmarla de nuevo, pero no borra el dato ya aplicado.
        self.assertEqual(1, self.connection.execute("SELECT COUNT(*) FROM facturas").fetchone()[0])

    def test_ui_source_review_reaches_canonical_invoice(self):
        self.ingest(self.invoice_analysis())
        self.assertTrue(callable(getattr(expedient_ui, "open_confirm_sources_dialog", None)),
                        "Complete extracted candidates need a reachable UI confirmation")
        app = SimpleNamespace(ruta_bd_expedientes=self.database_path,
            _refrescar_lista_expedientes=lambda **_: None, _refrescar_expediente=lambda: None,
            log=lambda *_: None, after=lambda *_: None)
        panel = FakeWidget()
        with patch.object(expedient_ui, "_dialog", return_value=panel), \
            patch.multiple(expedient_ui.ctk, CTkFrame=FakeWidget, CTkScrollableFrame=FakeWidget,
                           CTkLabel=FakeWidget, CTkButton=FakeWidget), \
             patch.object(expedient_ui.messagebox, "showwarning"):
            expedient_ui.open_confirm_sources_dialog(app, self.case.id_case)
        self.assertEqual(128.1, self.connection.execute("SELECT importe_total FROM facturas").fetchone()[0])

    def test_confirm_sources_dialog_does_not_announce_an_excel_that_is_still_blocked(self):
        """Un expediente sin fuentes decía «Ya puedes generar el Excel oficial»."""
        scheduled = []
        app = SimpleNamespace(
            ruta_bd_expedientes=self.database_path, _refrescar_lista_expedientes=lambda **_: None,
            _refrescar_expediente=lambda: None, log=lambda *_: None,
            after=lambda _delay, action: scheduled.append(action))
        dialog = FakeWidget()
        with patch.object(expedient_ui, "_dialog", return_value=dialog), \
            patch.object(expedient_ui.UIM, "fuente", return_value=None), \
            patch.multiple(expedient_ui.ctk, CTkFrame=FakeWidget, CTkScrollableFrame=FakeWidget,
                           CTkLabel=FakeWidget, CTkButton=FakeWidget):
            expedient_ui.open_confirm_sources_dialog(app, self.case.id_case)
        shown = " ".join(str(widget.options.get("text", "")) for widget in dialog.descendants())
        self.assertEqual([], scheduled)
        self.assertNotIn("listo para generar", shown)
        self.assertIn("todavía no tiene fuentes", shown)

    def test_confirm_sources_dialog_leaves_a_finished_case_as_it_is(self):
        """Con las cartas generadas la ventana se abría en blanco."""
        for status in ("calculated", "reconciled", "deliveries_generated", "closed"):
            with self.subTest(status=status):
                self.connection.execute("UPDATE regularization_cases SET estado=?", (status,))
                self.connection.commit()
                scheduled, dialog = [], FakeWidget()
                app = SimpleNamespace(ruta_bd_expedientes=self.database_path,
                                      after=lambda _delay, action: scheduled.append(action))
                with patch.object(expedient_ui, "_dialog", return_value=dialog), \
                    patch.object(expedient_ui.UIM, "fuente", return_value=None), \
                    patch.multiple(expedient_ui.ctk, CTkFrame=FakeWidget, CTkScrollableFrame=FakeWidget,
                                   CTkLabel=FakeWidget, CTkButton=FakeWidget):
                    expedient_ui.open_confirm_sources_dialog(app, self.case.id_case)
                shown = " ".join(str(w.options.get("text", "")) for w in dialog.descendants())
                self.assertIn("ya están confirmadas", shown)
                self.assertEqual([], scheduled)
                self.assertEqual(status, self.connection.execute(
                    "SELECT estado FROM regularization_cases").fetchone()[0])

    def test_manual_amounts_and_provider_reach_the_invoice_as_the_guide_says(self):
        """La ayuda propone «1.245,50»; se aceptaba y fallaba al confirmar."""
        document = self.ingest(SourceAnalysis.invoice({
            "tipo_suministro": "GAS", "fecha_inicio": "2026-01-01", "fecha_fin": "2026-01-31",
            "num_factura": "X1", "fecha_factura": "2026-01-31"}, confidence="medium"))
        for field, value in (("importe_total", "1.245,50"), ("consumo_total", "1.079"),
                             ("document.provider", "Aguas del Pueblo S.L.")):
            document_review.create_review_issue(
                self.connection, self.case.id_case, document.id_document,
                code="MISSING_REQUIRED_FIELD", field_name=field, message="Falta")
        for issue in document_review.list_open_issues(self.connection, self.case.id_case):
            value = {"importe_total": "1.245,50", "consumo_total": "1.079",
                     "document.provider": "Aguas del Pueblo S.L."}[issue.field_name]
            document_review.resolve_issue(self.connection, issue.id_issue, value=value, reason="Visto en el PDF")
        self.confirm(document)
        self.assertEqual((1245.5, 1079.0, "Aguas del Pueblo S.L."), tuple(self.connection.execute(
            "SELECT importe_total,consumo_total,proveedor FROM facturas").fetchone()))

    def test_confirm_sources_dialog_can_confirm_a_complete_medium_confidence_source(self):
        analysis = SourceAnalysis.invoice({
            "tipo_suministro": "GAS", "fecha_inicio": "2026-01-01",
            "fecha_fin": "2026-01-31", "importe_total": "128.10",
        }, confidence="medium")
        document = self.ingest(analysis)
        self.assertTrue(document_review.case_has_unapplied_sources(
            self.connection, self.case.id_case,
        ))
        app = SimpleNamespace(
            ruta_bd_expedientes=self.database_path,
            _refrescar_lista_expedientes=lambda **_: None,
            _refrescar_expediente=lambda: None,
            log=lambda *_: None,
            after=lambda *_: None,
        )
        dialog = FakeWidget()
        with patch.object(expedient_ui, "_dialog", return_value=dialog), \
            patch.object(expedient_ui.UIM, "fuente", return_value=None), \
            patch.multiple(
                expedient_ui.ctk,
                CTkFrame=FakeWidget, CTkScrollableFrame=FakeWidget,
                CTkLabel=FakeWidget, CTkButton=FakeWidget,
            ), \
            patch.object(expedient_ui.messagebox, "showinfo"), \
            patch.object(expedient_ui.messagebox, "showwarning"):
            expedient_ui.open_confirm_sources_dialog(app, self.case.id_case)
            button = next(
                widget for widget in dialog.descendants()
                if widget.options.get("text") == "Confirmar fuente"
            )
            button.options["command"]()

        self.assertFalse(document_review.case_has_unapplied_sources(
            self.connection, self.case.id_case,
        ))
        status = self.connection.execute(
            "SELECT status FROM source_documents WHERE id_document=?",
            (document.id_document,),
        ).fetchone()[0]
        self.assertEqual("validated", status)

    def test_pdf_structured_readings_survive_analysis_storage_and_application(self):
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Vecino')", (self.community_id,))
        rows = [{"vivienda": "A", "tipo": "ACS", "fecha_ant": "2026-01-01", "val_ant": 100,
                 "fecha_act": "2026-01-31", "val_act": 120}]
        analysis = source_analysis.analyse_pdf(self.source_path, pdf_processor=lambda *_: {
            "ok": True, "tipo": "LECTURA_METRIGEST", "datos": {"vecinos": rows}})
        self.assertEqual(rows, json.loads(analysis.candidates["vecinos"]))
        self.confirm(self.ingest(analysis))
        self.assertEqual([100.0, 120.0], [r[0] for r in self.connection.execute(
            "SELECT valor_acumulado FROM lecturas_vecino ORDER BY fecha_lectura")])

    def _confirm_dwelling_readings(self, codes, readings):
        self.connection.executemany(
            "INSERT INTO propietarios(id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,?,?)",
            [(self.community_id, code, f"Vecino {code}") for code in codes],
        )
        self.connection.commit()
        self.reading_file.write_text(
            "vivienda;tipo;fecha_ant;val_ant;fecha_act;val_act\n" + "".join(
                f"{code};ACS;2026-01-01;{start};2026-01-31;{end}\n"
                for code, start, end in readings
            ), encoding="utf-8",
        )
        analysis = source_analysis.analyse_tabular(self.reading_file)
        document = case_ingestion.add_document_to_case(
            self.connection, self.case.id_case, source_path=self.reading_file,
            archive_root=self.archive_root, document_kind="reading",
            candidates=analysis.candidates, required_fields=(),
        ).document
        self.confirm(document)
        return [tuple(row) for row in self.connection.execute(
            """SELECT p.codigo_vivienda, r.fecha_lectura, r.valor_acumulado
               FROM period_readings r JOIN propietarios p USING(id_propietario)
               WHERE p.id_comunidad=? AND r.tipo='ACS'
               ORDER BY p.codigo_vivienda, r.fecha_lectura""", (self.community_id,),
        )]

    def test_distinct_dwelling_codes_keep_their_own_readings(self):
        rows = self._confirm_dwelling_readings(
            ("1 11", "11 1"), (("1 11", 10, 40), ("11 1", 5, 15)),
        )
        self.assertEqual([
            ("1 11", "2026-01-01", 10), ("1 11", "2026-01-31", 40),
            ("11 1", "2026-01-01", 5), ("11 1", "2026-01-31", 15),
        ], rows)
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_compact_dwelling_code_requires_review_when_ambiguous(self):
        rows = self._confirm_dwelling_readings(("1 11", "11 1"), (("111", 10, 40),))
        self.assertEqual([], rows)
        issues = self.connection.execute(
            "SELECT code, detected_value FROM review_issues WHERE id_case=? AND status='open'",
            (self.case.id_case,),
        ).fetchall()
        self.assertEqual([("UNMATCHED_OWNER", "111 (ACS)")], [tuple(row) for row in issues])
        count = self.connection.execute("SELECT COUNT(*) FROM reading_observations").fetchone()[0]
        self.assertEqual(0, count)

    def test_registered_compact_code_takes_precedence(self):
        rows = self._confirm_dwelling_readings(("111", "1 11", "11 1"), (("111", 7, 23),))
        self.assertEqual([("111", "2026-01-01", 7), ("111", "2026-01-31", 23)], rows)
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_reading_csv_with_complete_rows_is_applied(self):
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Vecino')", (self.community_id,))
        self.reading_file.write_text("vivienda;tipo;fecha_ant;val_ant;fecha_act;val_act\nA;ACS;2026-01-01;100;2026-01-31;120\n", encoding="utf-8")
        analysis = source_analysis.analyse_tabular(self.reading_file)
        self.assertIn("vecinos", analysis.candidates)
        self.confirm(self.ingest(analysis, self.reading_file))
        self.assertEqual(2, self.connection.execute("SELECT COUNT(*) FROM lecturas_vecino").fetchone()[0])

    def test_confirmed_reading_format_is_reused_and_changed_columns_are_reviewed(self):
        from reading_tables import parse_reading_rows
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Vecino')", (self.community_id,))
        self.reading_file.write_text(
            "ista metering Lecturas ACS\nVivienda;Lectura 01/01/2026;Lectura 31/01/2026;Consumo\nA;100;120;20\n",
            encoding="utf-8",
        )
        analysis = source_analysis.analyse_tabular(self.reading_file, connection=self.connection)
        self.assertEqual("medium", analysis.confidence)
        document = self.ingest(analysis, self.reading_file)
        self.assertEqual(0, self.connection.execute("SELECT COUNT(*) FROM learned_reading_formats").fetchone()[0])
        self.confirm(document)
        learned = self.connection.execute("SELECT company,confirmed_by,id_document FROM learned_reading_formats").fetchone()
        self.assertEqual(("ISTA", "Jose", document.id_document), tuple(learned))
        rows = [["Vivienda", "Lectura 01/02/2026", "Lectura 28/02/2026", "Consumo"], ["B", 30, 40, 10]]
        with patch("reading_tables._classify_header", return_value=[]):
            reused = parse_reading_rows(rows, "ista metering ACS Comunidad diferente", connection=self.connection)
        self.assertEqual("2026-02-28", reused.rows[0]["fecha_act"])
        self.assertEqual("B", reused.rows[0]["vivienda"])
        self.assertEqual("high", reused.confidence)
        from document_text_service import TextExtraction
        with patch("reading_tables.tables_from_pdf", return_value=rows):
            pdf_analysis = source_analysis.analyse_source(
                self.source_path, community_code="OTRA", connection=self.connection,
                text_extractor=lambda *_: TextExtraction("ista metering Informe de lecturas ACS", "pdf_text", (1,), {}, 1, False),
            )
        self.assertEqual("reading", pdf_analysis.kind)
        self.assertEqual("high", pdf_analysis.confidence)
        self.assertEqual("2026-02-28", pdf_analysis.candidates["fecha_fin"])
        # El mismo mapeo sirve en otro expediente sin copiar viviendas ni fechas.
        from openpyxl import Workbook
        other_id = gestor_bd.obtener_o_crear_comunidad(self.connection, "OTRA", "Otra comunidad")
        other_case = expedient_service.create_case(
            self.connection, other_id, name="Febrero", start_date=date(2026, 2, 1), end_date=date(2026, 2, 28),
        )
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'B','Otro vecino')", (other_id,))
        workbook = Workbook()
        workbook.active.append(["ista metering ACS"])
        for row in rows:
            workbook.active.append(row)
        other_path = self.root / "otro-informe.xlsx"
        workbook.save(other_path)
        workbook.close()
        analysis = source_analysis.analyse_source(other_path, community_code="OTRA", connection=self.connection)
        other_document = self.ingest(analysis, other_path, other_case)
        self.assertEqual("validated", other_document.status)
        self.assertEqual([30.0, 40.0], [r[0] for r in self.connection.execute(
            "SELECT valor_acumulado FROM lecturas_vecino l JOIN propietarios p USING(id_propietario) WHERE p.id_comunidad=? ORDER BY fecha_lectura", (other_id,))])
        self.assertEqual(("Jose", document.id_document), tuple(self.connection.execute(
            "SELECT confirmed_by,id_document FROM learned_reading_formats").fetchone()))
        changed = parse_reading_rows(
            [["Vivienda", "Consumo", "Lectura 01/02/2026", "Lectura 28/02/2026"], ["B", 10, 30, 40]],
            "ista metering ACS", connection=self.connection,
        )
        self.assertEqual("medium", changed.confidence)
        self.assertIn("formato_lecturas_modificado", changed.diagnostics)
        changed_path = self.root / "columnas-cambiadas.csv"
        changed_path.write_text("ista metering ACS\nVivienda;Consumo;Lectura 01/02/2026;Lectura 28/02/2026\nB;10;30;40\n", encoding="utf-8")
        changed_document = self.ingest(
            source_analysis.analyse_tabular(changed_path, connection=self.connection), changed_path, other_case,
        )
        issues = document_review.list_open_issues(self.connection, other_case.id_case)
        self.assertEqual("READING_FORMAT_REVIEW", issues[0].code)
        self.assertIn("Las columnas difieren", issues[0].message)
        with self.assertRaisesRegex(ValueError, "incidencias"):
            self.confirm(changed_document, other_case)
        document_review.resolve_issue(self.connection, issues[0].id_issue, value="Columnas comprobadas", reason="Coincide con la fuente", resolved_by="Jose")
        self.confirm(changed_document, other_case)
        self.assertEqual(2, self.connection.execute("SELECT COUNT(*) FROM learned_reading_formats").fetchone()[0])
        rows[1][-1] = 99
        incoherent = parse_reading_rows(rows, "ista metering ACS", connection=self.connection)
        self.assertEqual("medium", incoherent.confidence)
        self.assertIn("consumo_no_cuadra:1/1", incoherent.diagnostics)

    def test_reading_learning_ignores_old_versions_and_damaged_mappings(self):
        from reading_tables import parse_reading_rows
        from reading_formats import EXTRACTOR_VERSION
        rows = [["Vivienda", "Lectura 01/01/2026", "Lectura 31/01/2026", "Consumo"], ["A", 100, 120, 20]]
        parsed = parse_reading_rows(rows, "ista metering ACS", connection=self.connection)
        metadata = parsed.format_metadata
        self.connection.execute(
            "INSERT INTO learned_reading_formats(company,header_signature,extractor_version,mapping_json,confirmed_by) VALUES (?,?,?,?,?)",
            (metadata["company"], metadata["header_signature"], "old-extractor", json.dumps(metadata["mapping"]), "Jose"),
        )
        old = parse_reading_rows(rows, "ista metering ACS", connection=self.connection)
        self.assertEqual("medium", old.confidence)
        self.connection.execute(
            "INSERT INTO learned_reading_formats(company,header_signature,extractor_version,mapping_json,confirmed_by) VALUES (?,?,?,?,?)",
            (metadata["company"], metadata["header_signature"], EXTRACTOR_VERSION, "broken-json", "Jose"),
        )
        damaged = parse_reading_rows(rows, "ista metering ACS", connection=self.connection)
        self.assertEqual("medium", damaged.confidence)
        other_company = parse_reading_rows(rows, "Techem ACS", connection=self.connection)
        self.assertEqual("medium", other_company.confidence)
        unknown = parse_reading_rows(rows, "ACS", connection=self.connection)
        self.assertIsNone(unknown.format_metadata)

    def test_one_incoherent_reading_among_many_requires_review(self):
        from reading_tables import parse_reading_rows
        rows = [["Vivienda", "Lectura 01/01/2026", "Lectura 31/01/2026", "Consumo"]]
        rows += [[str(i), 100, 120, 20] for i in range(20)]
        rows[-1][-1] = 99
        table = parse_reading_rows(rows, "Techem ACS")
        self.assertEqual("medium", table.confidence)
        self.assertIn("consumo_no_cuadra:1/20", table.diagnostics)

    def test_incomplete_reading_csv_stays_reviewable(self):
        analysis = source_analysis.analyse_tabular(self.reading_file)
        self.assertTrue(analysis.kind == "unknown" or analysis.required_fields,
                        "Recognized headers without usable rows must require review")
        self.ingest(analysis, self.reading_file)
        self.assertTrue(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_owner_csv_rows_can_be_confirmed_and_applied(self):
        self.reading_file.write_text("Fdenominacion;Nombre;Coeficiente;Email\nA;Vecino A;1,25;a@example.com\n", encoding="utf-8")
        analysis = source_analysis.analyse_tabular(self.reading_file)
        self.assertIn("propietarios", analysis.candidates)
        self.confirm(self.ingest(analysis, self.reading_file))
        owner = self.connection.execute("SELECT codigo_vivienda,coeficiente FROM propietarios").fetchone()
        self.assertEqual(("A", 1.25), tuple(owner))

    def test_legacy_204_generated_issues_are_reconciled_without_losing_manual_outcomes(self):
        for index in range(68):
            path = self.source_path.with_name(f"legacy-{index}.pdf")
            path.write_text(f"Legacy {index}")
            case_ingestion.add_document_to_case(
                self.connection, self.case.id_case, source_path=path, archive_root=self.archive_root,
                document_kind="invoice", candidates={},
                required_fields=("fecha_inicio", "fecha_fin", "importe_total"))
        document_id = self.connection.execute("SELECT id_document FROM source_documents LIMIT 1").fetchone()[0]
        manual = document_review.create_review_issue(
            self.connection, self.case.id_case, document_id, code="MISSING_REQUIRED_FIELD",
            field_name="manual_check", message="Revisar contrato firmado")
        resolved = document_review.list_open_issues(self.connection, self.case.id_case)[0]
        document_review.resolve_issue(self.connection, resolved.id_issue, value="2026-01-01", reason="Fecha verificada")
        self.connection.execute("DROP VIEW period_readings")
        self.connection.execute("DROP TABLE counter_reset_targets")
        self.connection.execute("DROP TABLE reading_periods")
        for column in ("source_context", "confirmed_by", "confirmed_at"):
            self.connection.execute(f"ALTER TABLE source_documents DROP COLUMN {column}")
        self.connection.execute("ALTER TABLE review_issues DROP COLUMN origin")
        self.connection.execute("DELETE FROM schema_migrations WHERE version>=7")
        self.connection.commit()
        db_migrations.migrate(self.connection)
        case_ingestion.reanalyze_case_documents(self.connection, self.case.id_case,
                                               analyser=lambda _: SourceAnalysis.reading())
        self.assertEqual([manual.id_issue], [i.id_issue for i in document_review.list_open_issues(self.connection, self.case.id_case)])
        self.assertEqual(1, self.connection.execute("SELECT COUNT(*) FROM manual_corrections").fetchone()[0])

    def test_migration_preserves_explicit_manual_issues_created_after_provenance_was_added(self):
        document = case_ingestion.add_document_to_case(self.connection, self.case.id_case,
            source_path=self.source_path, archive_root=self.archive_root,
            document_kind="invoice", candidates={}, required_fields=()).document
        manual = document_review.create_review_issue(self.connection, self.case.id_case, document.id_document,
            code="MISSING_REQUIRED_FIELD", field_name="importe_total",
            message="Falta el campo requerido: importe_total")
        self.connection.execute("UPDATE schema_migrations SET applied_at='2026-01-01 00:00:00' WHERE version=7")
        self.connection.execute("UPDATE review_issues SET created_at='2026-01-02 00:00:00' WHERE id_issue=?", (manual.id_issue,))
        self.connection.execute("DELETE FROM schema_migrations WHERE version=8")
        self.connection.commit()
        db_migrations.migrate(self.connection)
        case_ingestion.reanalyze_case_documents(self.connection, self.case.id_case,
                                               analyser=lambda _: SourceAnalysis.reading())
        self.assertEqual([manual.id_issue], [issue.id_issue for issue in document_review.list_open_issues(self.connection, self.case.id_case)])

    def test_shared_boundary_reading_is_available_to_both_periods_and_consumers(self):
        from openpyxl import Workbook
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Vecino')", (self.community_id,))
        header = "vivienda;tipo;fecha_ant;val_ant;fecha_act;val_act\n"
        self.reading_file.write_text(header + "A;ACS;2026-01-01;100;2026-01-31;120\n", encoding="utf-8")
        first = self.ingest(source_analysis.analyse_tabular(self.reading_file), self.reading_file)
        self.confirm(first)
        second_case = expedient_service.create_case(self.connection, self.community_id,
            name="Febrero", start_date=date(2026, 1, 31), end_date=date(2026, 2, 28))
        self.reading_file.write_text(header + "A;ACS;2026-01-31;120;2026-02-28;140\n", encoding="utf-8")
        second = self.ingest(source_analysis.analyse_tabular(self.reading_file), self.reading_file, second_case)
        self.confirm(second, second_case)
        owner_id = self.connection.execute("SELECT id_propietario FROM propietarios").fetchone()[0]
        concept = ConceptRule("acs_variable", "consumption", "unused", None, True)
        for case in (self.case, second_case):
            context = excel_export_service._input_case_context(self.connection, case.id_case)
            weights = case_distribution._consumption_weights(self.connection, context, concept, [owner_id])
            self.assertEqual(20, weights[owner_id])
            profile = SimpleNamespace(active_modules=("ACS",), concepts=(), onboarding_configuration={})
            excel_export_service._validate_normalized_inputs(self.connection, context, profile)
            for key in ("acs_variable_actual", "acs_fixed_actual"):
                self.connection.execute("INSERT INTO period_parameters(id_comunidad,id_periodo,parameter_key,numeric_value) VALUES (?,?,?,0)",
                    (self.community_id, context["id_periodo"], key))
            workbook = Workbook()
            workbook.active.title = "ACS"
            excel_export_service._write_meter_readings(self.connection, workbook, context, "ACS",
                {"sheet": "ACS", "start_row": 1, "end_row": 2,
                 "input_columns": {"initial": "A", "final": "B"}, "derived_columns": {"consumption": "C"}},
                materialize_consumption=True)
            self.assertEqual((100, 120, 20) if case == self.case else (120, 140, 20),
                tuple(workbook.active.cell(1, column).value for column in range(1, 4)))
            workbook.close()
        for case, expected_history in (
            (self.case, [("Febrero", 20.0)]),
            (second_case, [(self.case.name, 20.0)]),
        ):
            context = excel_export_service._input_case_context(self.connection, case.id_case)
            graph = case_letter_service._consumption_graphs(
                self.connection, context, [{"id_propietario": owner_id}],
            )[owner_id]
            with self.subTest(case=case.name, graph="current"):
                self.assertEqual(20.0, graph["owner_consumption"])
                self.assertEqual([20.0], graph["neighbor_consumptions"])
                self.assertEqual("m³", graph["unit"])
            with self.subTest(case=case.name, graph="historical"):
                self.assertEqual(expected_history, graph["history"])
        self.assertEqual(3, self.connection.execute("SELECT COUNT(*) FROM lecturas_vecino").fetchone()[0])
        original_period = excel_export_service._input_case_context(
            self.connection, self.case.id_case,
        )["id_periodo"]
        self.assertEqual(original_period, self.connection.execute(
            "SELECT id_periodo FROM lecturas_vecino WHERE fecha_lectura='2026-01-31'",
        ).fetchone()[0])

    def test_counter_decrease_uses_source_interval_inside_case(self):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin='2026-02-28' WHERE id_case=?", (self.case.id_case,))
        document = self.add_confirmed_reading(final=5)
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(["COUNTER_RESET"], [item.code for item in issues])
        later = self._reading_document([("2026-01-01", 100, "2026-02-28", 150)], dwelling="A")
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, later.id_document)
        self.assertFalse(document_review.case_has_unapplied_sources(self.connection, self.case.id_case))
        rows = self.connection.execute("SELECT fecha_lectura,valor_acumulado FROM lecturas_vecino ORDER BY fecha_lectura").fetchall()
        self.assertEqual([("2026-01-01", 100), ("2026-01-31", 100), ("2026-02-28", 150)], [tuple(r) for r in rows])
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def _check_same_day(self, end, wrong, fixed):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin=? WHERE id_case=?",
                                (end, self.case.id_case))
        first = self.add_confirmed_reading(final=wrong)
        def apply(doc):
            case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, doc.id_document)
        apply(first)
        self.assertEqual(["COUNTER_RESET"], [i.code for i in
                         document_review.list_open_issues(self.connection, self.case.id_case)])
        replacement = self._reading_document([("2026-01-01", 100, "2026-01-31", fixed)], dwelling="A")
        apply(replacement)
        apply(first)
        apply(replacement)
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))
        for doc in (first, replacement):
            self.assertEqual("validated", self.connection.execute(
                "SELECT status FROM source_documents WHERE id_document=?", (doc.id_document,)
            ).fetchone()[0])
        self.assertEqual([(fixed, "real", None)], [tuple(row) for row in self.connection.execute(
            "SELECT valor_acumulado,estado,metodo_estimacion FROM lecturas_vecino WHERE fecha_lectura='2026-01-31'")])
        self.assertEqual([wrong, fixed], [row[0] for row in self.connection.execute(
            "SELECT observed_value FROM reading_observations WHERE fecha_lectura='2026-01-31' ORDER BY id_observation")])

    def test_same_day_zero_corrected_at_close(self):
        self._check_same_day("2026-01-31", 0, 150)

    def test_same_day_third_source_cannot_undo_correction(self):
        self._check_same_day("2026-01-31", 0, 150)
        other = self._reading_document([("2026-01-01", 100, "2026-01-31", 5)], dwelling="A")
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, other.id_document)
        issue, = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual((other.id_document, "READING_CONFLICT"), (issue.id_document, issue.code))
        self.assertEqual((150, "real"), tuple(self.connection.execute(
            "SELECT valor_acumulado,estado FROM lecturas_vecino WHERE fecha_lectura='2026-01-31'"
        ).fetchone()))

    def test_same_day_early_correction(self):
        self._check_same_day("2026-02-28", 5, 150)

    def test_same_day_eve_real_zero_consumption(self):
        self._check_same_day("2026-02-01", 5, 100)

    def test_same_day_does_not_replace_approved_estimate(self):
        first = self.add_confirmed_reading(final=5)
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, first.id_document)
        issue, = document_review.list_open_issues(self.connection, self.case.id_case)
        document_review.approve_counter_reset_estimate(
            self.connection, issue.id_issue, consumption="7", reason="Verificado", approved_by="gestor")
        other = self._reading_document([("2026-01-01", 100, "2026-01-31", 150)], dwelling="A")
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, other.id_document)
        self.assertEqual(["READING_CONFLICT"], [i.code for i in
                         document_review.list_open_issues(self.connection, self.case.id_case)])
        self.assertEqual((107, "counter_reset_manual"), tuple(self.connection.execute(
            "SELECT valor_acumulado,metodo_estimacion FROM lecturas_vecino WHERE fecha_lectura='2026-01-31'"
        ).fetchone()))

    def _check_closing_drop(self, final, end):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin=? WHERE id_case=?",
                                (end, self.case.id_case))
        document = self.add_confirmed_reading(final=final)
        def apply():
            case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        apply()
        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(["COUNTER_RESET"], [issue.code for issue in issues])
        self.assertEqual(f"100 -> {final}", issues[0].detected_value)
        row = self.connection.execute(
            """SELECT l.valor_acumulado,l.estado,o.observed_value,o.status
               FROM reading_observations o JOIN lecturas_vecino l ON l.id_lectura=o.effective_reading_id
               WHERE o.id_document=? AND o.fecha_lectura='2026-01-31'""", (document.id_document,),
        ).fetchone()
        self.assertEqual((final, "contador_averiado", final, "review_required"), tuple(row))
        document_review.approve_counter_reset_estimate(
            self.connection, issues[0].id_issue, consumption="7",
            reason="Cambio comprobado", approved_by="gestor",
        )
        apply()
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))
        self.assertEqual((107, "counter_reset_manual"), tuple(self.connection.execute(
            "SELECT valor_acumulado,metodo_estimacion FROM lecturas_vecino WHERE fecha_lectura='2026-01-31'"
        ).fetchone()))

    def test_closing_drop_on_eve_requires_review(self):
        self._check_closing_drop(5, "2026-02-01")

    def test_early_close_uses_original_value_for_approval(self):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin='2026-07-31' WHERE id_case=?",
                                (self.case.id_case,))
        document = self.add_confirmed_reading(final=5)
        for _ in range(2):
            case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(["COUNTER_RESET"], [issue.code for issue in issues])
        self.assertEqual("reading.A.ACS|2026-01-01/2026-01-31", issues[0].field_name)
        document_review.approve_counter_reset_estimate(
            self.connection, issues[0].id_issue, consumption="7", reason="Verificado", approved_by="gestor",
        )
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))
        self.assertEqual(("5", "107"), tuple(self.connection.execute(
            "SELECT original_value,corrected_value FROM manual_corrections WHERE id_issue=?",
            (issues[0].id_issue,),
        ).fetchone()))

    def test_zero_final_requires_review(self):
        self._check_closing_drop(0, "2026-01-31")

    def test_zero_intermediate_reading_keeps_raw_observation_and_carries_previous_value(self):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin='2026-02-28' WHERE id_case=?",
                                (self.case.id_case,))
        document = self.add_confirmed_reading(final=0)
        self.add_later_reading()

        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)

        observations = self.connection.execute(
            """SELECT fecha_lectura,observed_value,status
                 FROM reading_observations ORDER BY fecha_lectura"""
        ).fetchall()
        effective = self.connection.execute(
            """SELECT valor_acumulado,estado,metodo_estimacion
                 FROM lecturas_vecino WHERE fecha_lectura='2026-01-31'"""
        ).fetchone()
        self.assertEqual(
            [("2026-01-01", 100, "observed"), ("2026-01-31", 0, "carried_forward")],
            [tuple(row) for row in observations],
        )
        self.assertEqual((100, "estimado", "carry_forward_zero"), tuple(effective))
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_provisional_drop_blocks_only_while_used_as_final(self):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin='2026-02-28' WHERE id_case=?",
                                (self.case.id_case,))
        document = self.add_confirmed_reading(final=0)
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        case = self.connection.execute("SELECT * FROM regularization_cases WHERE id_case=?",
                                       (self.case.id_case,)).fetchone()
        checks = ((case_distribution, case_distribution.DistributionBlockedError),
                  (excel_export_service, excel_export_service.ExportBlockedError))
        for module, error in checks:
            with self.assertRaisesRegex(error, "Revisa el cierre de ACS de la vivienda A"):
                module._boundary_reading_dates(self.connection, case, "ACS")
        self.connection.execute(
            """INSERT INTO lecturas_vecino (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado)
               SELECT id_propietario,id_periodo,tipo,'2026-02-28',150 FROM lecturas_vecino LIMIT 1"""
        )
        for module, _ in checks:
            self.assertEqual(("2026-01-01", "2026-02-28"),
                             module._boundary_reading_dates(self.connection, case, "ACS"))

    def test_zero_reading_without_prior_value_stays_open_for_review(self):
        self.connection.execute(
            """INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario)
               VALUES (?,'B','Vecino B')""",
            (self.community_id,),
        )
        self.connection.commit()
        document = case_ingestion.add_document_to_case(
            self.connection,
            self.case.id_case,
            source_path=self.reading_file,
            archive_root=self.archive_root,
            document_kind="reading",
            candidates={"vecinos": json.dumps([{
                "vivienda": "B", "tipo": "ACS", "fecha_ant": "2026-01-01",
                "val_ant": 0, "fecha_act": "2026-01-31", "val_act": 0,
            }])},
            required_fields=(),
        ).document

        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)

        self.assertEqual("review_required", self.connection.execute(
            "SELECT status FROM reading_observations WHERE observed_value=0 ORDER BY id_observation LIMIT 1"
        ).fetchone()[0])
        self.assertTrue(document_review.list_open_issues(self.connection, self.case.id_case))

    def _two_reset_intervals(self):
        con, case_id = self.connection, self.case.id_case
        doc = self.add_confirmed_reading(final=5)
        case_ingestion.apply_confirmed_source(con, case_id, doc.id_document)
        full, = document_review.list_open_issues(con, case_id)
        owner, period = con.execute(
            "SELECT id_propietario,id_periodo FROM lecturas_vecino WHERE fecha_lectura='2026-01-01'"
        ).fetchone()
        ids = [con.execute("""INSERT INTO lecturas_vecino
            (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado)
            VALUES (?,?,'ACS',?,?,?)""", (owner, period, day, value, state)).lastrowid
            for day, value, state in (("2026-01-10", 120, "real"), ("2026-01-20", 4, "contador_averiado"))]
        extra = []
        for n, suffix in enumerate(("", "|2026-01-10/2026-01-20")):
            name = f"parcial-{n}.csv"
            source = con.execute("""INSERT INTO source_documents
                (id_case,original_name,archived_path,sha256,document_kind,status)
                VALUES (?,?,?,?,'reading','under_review')""", (case_id, name, name, name)).lastrowid
            extra.append(document_review.create_review_issue(
                con, case_id, source, code="COUNTER_RESET", field_name="reading.A.ACS" + suffix,
                message="Lectura parcial",
            ))
        con.execute("INSERT INTO counter_reset_targets(id_issue,initial_reading_id,final_reading_id) VALUES (?,?,?)",
                    (extra[0].id_issue, *ids))
        con.commit()
        return full, *extra

    def test_reset_preview_uses_linked_dates_and_decimal_consumption(self):
        full, old, dated = self._two_reset_intervals()
        preview = document_review.counter_reset_preview(self.connection, old.id_issue)
        self.assertEqual(("2026-01-10", "2026-01-20", 120, 4),
                         (preview.start, preview.end, preview.previous, preview.observed))
        self.assertEqual("133.5", str(preview.estimated_end("13,5")))
        with self.assertRaises(ValueError):
            preview.estimated_end("-1")
        self.assertEqual(3, len(document_review.list_open_issues(self.connection, self.case.id_case)))
        self.assertEqual(0, self.connection.execute("SELECT COUNT(*) FROM manual_corrections").fetchone()[0])

    def test_reset_bad_interval_never_falls_back_to_whole_case(self):
        full, old, dated = self._two_reset_intervals()
        for issue, suffix in ((dated, "sin-fecha"), (dated, "2026-02-31/2026-03-01"),
                              (dated, "2026-01-20/2026-01-10"), (old, "2026-01-01/2026-01-31")):
            with self.subTest(suffix=suffix):
                self.connection.execute("UPDATE review_issues SET field_name=? WHERE id_issue=?",
                                        ("reading.A.ACS|" + suffix, issue.id_issue))
                with self.assertRaisesRegex(LookupError, "intervalo"):
                    document_review.counter_reset_preview(self.connection, issue.id_issue)
        self.assertEqual(3, len(document_review.list_open_issues(self.connection, self.case.id_case)))

    def test_reset_preview_rejects_stale_individual_and_bulk(self):
        full, old, dated = self._two_reset_intervals()
        con = self.connection
        preview = document_review.counter_reset_preview(con, old.id_issue)
        con.execute("UPDATE lecturas_vecino SET valor_acumulado=6 WHERE id_lectura=?", (preview.final_id,))
        with self.assertRaisesRegex(LookupError, "han cambiado"):
            document_review.approve_counter_reset_estimate(
                con, old.id_issue, consumption="13", reason="Prueba", approved_by="gestor", expected=preview)
        with self.assertRaisesRegex(LookupError, "han cambiado"):
            document_review.carry_forward_counter_resets_for_source(
                con, case_id=self.case.id_case, document_id=old.id_document, reason="Prueba",
                approved_by="gestor", expected={old.id_issue: preview})
        with self.assertRaisesRegex(LookupError, "grupo"):
            document_review.carry_forward_counter_resets_for_source(
                con, case_id=self.case.id_case, document_id=old.id_document, reason="Prueba",
                approved_by="gestor", expected={})
        self.assertEqual(3, len(document_review.list_open_issues(con, self.case.id_case)))
        self.assertEqual(0, con.execute("SELECT COUNT(*) FROM manual_corrections").fetchone()[0])

    def test_reset_interval_does_not_close_another_pair_or_leak_on_reimport(self):
        from importar_lecturas_metrigest import _counter_reset_status
        full, partial, duplicate = self._two_reset_intervals()
        con = self.connection
        document_review.approve_counter_reset_estimate(
            con, full.id_issue, consumption="7", reason="Mes", approved_by="gestor")
        self.assertEqual([partial.id_issue, duplicate.id_issue], [
            item.id_issue for item in document_review.list_open_issues(con, self.case.id_case)])
        self.assertIsNone(_counter_reset_status(con, full.id_document, "reading.A.ACS", "2026-01-10", "2026-01-20"))
        self.assertEqual("averiado", con.execute(
            "SELECT estado_contador_acs FROM propietarios WHERE codigo_vivienda='A'").fetchone()[0])
        document_review.approve_counter_reset_estimate(
            con, duplicate.id_issue, consumption="13", reason="Parcial", approved_by="gestor")
        self.assertFalse(document_review.list_open_issues(con, self.case.id_case))
        self.assertEqual([133, 107], [r[0] for r in con.execute(
            "SELECT valor_acumulado FROM lecturas_vecino WHERE estado='estimado' ORDER BY fecha_lectura")])
        self.assertEqual(2, con.execute("SELECT COUNT(*) FROM manual_corrections").fetchone()[0])

    def test_bulk_reset_only_resolves_matching_interval(self):
        full, partial, duplicate = self._two_reset_intervals()
        self.assertEqual(1, document_review.carry_forward_counter_resets_for_source(
            self.connection, case_id=self.case.id_case, document_id=partial.id_document,
            reason="Parcial", approved_by="gestor"))
        pending, = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(full.id_issue, pending.id_issue)
        self.assertEqual("resolved", self.connection.execute(
            "SELECT status FROM review_issues WHERE id_issue=?", (duplicate.id_issue,)).fetchone()[0])

    def _grouped_readings(self, initial, final):
        self.connection.executemany(
            "INSERT OR IGNORE INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,?,?)",
            [(self.community_id, code, code) for code in ("1 11", "11 1")],
        )
        self.connection.commit()
        document = case_ingestion.add_document_to_case(
            self.connection, self.case.id_case, source_path=self.reading_file,
            archive_root=self.archive_root, document_kind="reading",
            candidates={"vecinos": json.dumps([
                dict(vivienda=code, tipo="ACS", fecha_ant="2026-01-01", fecha_act="2026-01-31",
                     val_ant=initial, val_act=final) for code in ("1 11", "11 1")
            ])}, required_fields=(),
        ).document
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(2, len(issues))
        return document, {i.field_name: i.id_issue for i in issues}

    def test_individual_zero_only_confirms_selected_dwelling(self):
        doc, ids = self._grouped_readings(0, 0)
        args = dict(case_id=self.case.id_case, document_id=doc.id_document, reason="Contrastado", approved_by="gestor")
        selected = ids["reading.11 1.ACS"]
        confirm = document_review.confirm_initial_zero_readings_for_source
        self.assertEqual(1, confirm(self.connection, issue_id=selected, **args))
        with self.assertRaises(LookupError):
            confirm(self.connection, issue_id=selected, **args)
        pending, = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(ids["reading.1 11.ACS"], pending.id_issue)
        self.assertEqual(1, confirm(self.connection, **args))
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_group_after_one_estimate_only_carries_remaining_dwelling(self):
        doc, ids = self._grouped_readings(100, 5)
        document_review.approve_counter_reset_estimate(
            self.connection, ids["reading.11 1.ACS"], consumption="13", reason="Verificado", approved_by="gestor")
        self.assertEqual(1, document_review.carry_forward_counter_resets_for_source(
            self.connection, case_id=self.case.id_case, document_id=doc.id_document,
            reason="Mantener", approved_by="gestor"))
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, doc.id_document)
        self.assertEqual({"1 11": 100, "11 1": 113}, dict(self.connection.execute(
            """SELECT codigo_vivienda,valor_acumulado FROM lecturas_vecino JOIN propietarios USING(id_propietario)
               WHERE fecha_lectura='2026-01-31'""")))
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_confirming_initial_zeroes_for_one_source_applies_them_in_bulk(self):
        self.connection.execute(
            """INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario)
               VALUES (?,'B','Vecino B')""",
            (self.community_id,),
        )
        self.connection.commit()
        document = case_ingestion.add_document_to_case(
            self.connection,
            self.case.id_case,
            source_path=self.reading_file,
            archive_root=self.archive_root,
            document_kind="reading",
            candidates={"vecinos": json.dumps([{
                "vivienda": "B", "tipo": "ACS", "fecha_ant": "2026-01-01",
                "val_ant": 0, "fecha_act": "2026-01-31", "val_act": 0,
            }])},
            required_fields=(),
        ).document
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)

        approve = getattr(document_review, "confirm_initial_zero_readings_for_source", None)
        self.assertTrue(callable(approve), "La fuente debe poder confirmar sus ceros iniciales en bloque")
        resolved = approve(
            self.connection, case_id=self.case.id_case, document_id=document.id_document,
            reason="Primer informe disponible", approved_by="Jose",
        )

        self.assertEqual(1, resolved)
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))
        readings = self.connection.execute(
            """SELECT fecha_lectura,valor_acumulado,estado,metodo_estimacion
                 FROM lecturas_vecino ORDER BY fecha_lectura"""
        ).fetchall()
        self.assertEqual(
            [("2026-01-01", 0, "real", "confirmed_initial_zero"),
             ("2026-01-31", 0, "estimado", "carry_forward_zero")],
            [tuple(row) for row in readings],
        )
        self.assertEqual(
            [("observed",), ("carried_forward",)],
            [tuple(row) for row in self.connection.execute(
                "SELECT status FROM reading_observations ORDER BY fecha_lectura"
            )],
        )

    def _reading_document(self, rows, dwelling="B"):
        # Un archivo distinto por informe: con el mismo contenido sería el mismo documento.
        source = Path(self.reading_file).with_name(f"lecturas_{abs(hash(str(rows)))}.csv")
        source.write_text(str(rows), encoding="utf-8")
        return case_ingestion.add_document_to_case(
            self.connection, self.case.id_case, source_path=str(source),
            archive_root=self.archive_root, document_kind="reading",
            candidates={"vecinos": json.dumps([
                {"vivienda": dwelling, "tipo": "ACS", "fecha_ant": a, "val_ant": va,
                 "fecha_act": b, "val_act": vb} for a, va, b, vb in rows
            ])},
            required_fields=(),
        ).document

    def _prepare_zero_chain_case(self):
        self.connection.execute(
            "UPDATE regularization_cases SET fecha_inicio='2025-07-01',fecha_fin='2026-07-31' WHERE id_case=?",
            (self.case.id_case,),
        )
        self.connection.execute(
            "INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'B','Vecino B')",
            (self.community_id,),
        )
        self.connection.commit()

    def test_zero_that_arrived_first_keeps_the_reading_confirmed_later(self):
        """Los informes no se confirman en orden: el cero espera a la lectura anterior."""
        self._prepare_zero_chain_case()
        zero = self._reading_document([("2026-02-01", 0, "2026-03-31", 0)])
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, zero.id_document)
        self.assertTrue(any(
            issue.code == "READING_ZERO_REVIEW"
            for issue in document_review.list_open_issues(self.connection, self.case.id_case)
        ))

        real = self._reading_document([("2025-11-30", 590, "2026-01-31", 599)])
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, real.id_document)

        self.assertFalse([
            issue for issue in document_review.list_open_issues(self.connection, self.case.id_case)
            if issue.code == "READING_ZERO_REVIEW"
        ])
        readings = {
            row["fecha_lectura"]: (row["valor_acumulado"], row["estado"])
            for row in self.connection.execute(
                "SELECT fecha_lectura,valor_acumulado,estado FROM lecturas_vecino"
            )
        }
        self.assertEqual((599.0, "estimado"), readings["2026-03-31"])
        self.assertEqual((599.0, "estimado"), readings["2026-02-01"])

    def test_carried_reading_follows_a_real_reading_confirmed_after_it(self):
        """Una lectura conservada no se queda con el valor viejo (consumo perdido)."""
        self._prepare_zero_chain_case()
        first = self._reading_document([("2025-07-31", 579, "2025-11-30", 590)])
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, first.id_document)
        later = self._reading_document([("2026-03-31", 0, "2026-07-31", 16)])
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, later.id_document)
        middle = self._reading_document([("2025-11-30", 590, "2026-01-31", 599)])
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, middle.id_document)

        final = self.connection.execute(
            "SELECT valor_acumulado FROM lecturas_vecino WHERE fecha_lectura='2026-07-31'"
        ).fetchone()
        self.assertEqual(599.0, final["valor_acumulado"])

    def test_omitting_a_readings_file_removes_only_what_it_alone_supported(self):
        self._prepare_zero_chain_case()
        first = self._reading_document([("2025-07-31", 579, "2025-11-30", 590)])
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, first.id_document)
        second = self._reading_document([("2025-11-30", 590, "2026-01-31", 599)])
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, second.id_document)

        def dates():
            return [row["fecha_lectura"] for row in self.connection.execute(
                """SELECT fecha_lectura FROM lecturas_vecino l
                   JOIN propietarios p USING(id_propietario)
                   WHERE p.codigo_vivienda='B' ORDER BY fecha_lectura"""
            )]

        self.assertEqual(["2025-07-31", "2025-11-30", "2026-01-31"], dates())
        document_review.ignore_source_document(
            self.connection, self.case.id_case, first.id_document,
            reason="Informe equivocado", dismissed_by="gestor",
        )
        # La de 30/11 la respalda también el segundo informe.
        self.assertEqual(["2025-11-30", "2026-01-31"], dates())
        document_review.ignore_source_document(
            self.connection, self.case.id_case, second.id_document,
            reason="Informe equivocado", dismissed_by="gestor",
        )
        self.assertEqual([], dates())

    def test_omitting_a_copy_keeps_the_readings_loaded_when_the_community_was_created(self):
        self._prepare_zero_chain_case()
        # El alta carga las lecturas sin observaciones: sólo «fuente» dice de dónde salen.
        archived = str(Path(self.archive_root) / "alta_lecturas.xlsx")
        original = self.connection.execute(
            """INSERT INTO source_documents
               (id_case,original_name,archived_path,sha256,document_kind,status)
               VALUES (?, 'lecturas.xlsx', ?, ?, 'meter_reading_excel', 'validated')""",
            (self.case.id_case, archived, "c" * 64)).lastrowid
        period = self.connection.execute(
            "SELECT id_periodo FROM regularization_cases WHERE id_case=?", (self.case.id_case,)).fetchone()[0]
        self.connection.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente)
               SELECT id_propietario,?,'ACS','2025-07-31',579,'real',? FROM propietarios
               WHERE codigo_vivienda='B'""", (period, archived))
        self.connection.commit()
        copy = self._reading_document([("2025-07-31", 579, "2025-11-30", 590)])
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, copy.id_document)

        def dates():
            return [r[0] for r in self.connection.execute(
                "SELECT fecha_lectura FROM lecturas_vecino ORDER BY fecha_lectura")]

        self.assertEqual(["2025-07-31", "2025-11-30"], dates())
        document_review.ignore_source_document(
            self.connection, self.case.id_case, copy.id_document, reason="Copia", dismissed_by="gestor")
        self.assertEqual(["2025-07-31"], dates())
        self.assertNotEqual(original, copy.id_document)

    def test_confirming_zeroes_preserves_an_approved_counter_reset_reading(self):
        self.connection.execute(
            """UPDATE regularization_cases
               SET fecha_inicio='2025-07-01',fecha_fin='2026-07-31' WHERE id_case=?""",
            (self.case.id_case,),
        )
        self.connection.execute(
            """INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario)
               VALUES (?,'B','Vecino B')""",
            (self.community_id,),
        )
        owner_id = self.connection.execute(
            "SELECT id_propietario FROM propietarios WHERE id_comunidad=? AND codigo_vivienda='B'",
            (self.community_id,),
        ).fetchone()[0]
        period_id = expedient_service.link_case_to_period(self.connection, self.case.id_case)
        self.connection.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente)
               VALUES (?,?,'ACS','2025-07-01',9,'real','histórico')""",
            (owner_id, period_id),
        )
        self.connection.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente)
               VALUES (?,?,'ACS','2026-01-31',10,'real','lectura posterior')""",
            (owner_id, period_id),
        )
        self.connection.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,
                metodo_estimacion,fuente,approved_by,approved_at)
               VALUES (?,?,'ACS','2026-07-31',9,'estimado','counter_reset_carry_forward',
                       'informe anterior','Jose',datetime('now'))""",
            (owner_id, period_id),
        )
        self.connection.commit()
        document = case_ingestion.add_document_to_case(
            self.connection,
            self.case.id_case,
            source_path=self.reading_file,
            archive_root=self.archive_root,
            document_kind="reading",
            candidates={"vecinos": json.dumps([{
                "vivienda": "B", "tipo": "ACS", "fecha_ant": "2025-07-01",
                "val_ant": 9, "fecha_act": "2026-07-31", "val_act": 0,
            }])},
            required_fields=(),
        ).document
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))
        document_review.create_review_issue(
            self.connection, self.case.id_case, document.id_document,
            code="READING_ZERO_REVIEW", field_name="reading.B.ACS",
            message="Estado pendiente creado antes de aceptar reinicios aprobados",
        )

        resolved = document_review.confirm_initial_zero_readings_for_source(
            self.connection, case_id=self.case.id_case, document_id=document.id_document,
            reason="La fuente posterior contiene 0, pero ya existe una lectura aprobada", approved_by="Jose",
        )

        self.assertEqual(1, resolved)
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))
        self.assertEqual(
            [
                ("2025-07-01", 9, "real"),
                ("2026-01-31", 10, "real"),
                ("2026-07-31", 9, "estimado"),
            ],
            [tuple(row) for row in self.connection.execute(
                "SELECT fecha_lectura,valor_acumulado,estado FROM lecturas_vecino ORDER BY fecha_lectura"
            )],
        )
        self.assertEqual(
            "counter_reset_carry_forward",
            self.connection.execute(
                "SELECT metodo_estimacion FROM lecturas_vecino WHERE fecha_lectura='2026-07-31'"
            ).fetchone()[0],
        )
        self.assertEqual(
            [("observed",), ("carried_forward",)],
            [tuple(row) for row in self.connection.execute(
                "SELECT status FROM reading_observations ORDER BY fecha_lectura"
            )],
        )

    def test_zero_sequence_keeps_last_reliable_value_until_counter_recovers(self):
        """A received zero is evidence, not a new accumulated meter value."""
        self.connection.execute(
            "UPDATE regularization_cases SET fecha_inicio='2025-07-01',fecha_fin='2026-07-31' WHERE id_case=?",
            (self.case.id_case,),
        )
        self.connection.execute(
            """INSERT INTO propietarios
               (id_comunidad,codigo_vivienda,nombre_propietario)
               VALUES (?,'A','Vecino A')""",
            (self.community_id,),
        )
        self.connection.commit()
        owner_id = self.connection.execute(
            "SELECT id_propietario FROM propietarios WHERE id_comunidad=?",
            (self.community_id,),
        ).fetchone()[0]

        def add_interval(name, start, initial, end, final):
            path = self.database_path.parent / name
            path.write_text(name, encoding="utf-8")
            document = case_ingestion.add_document_to_case(
                self.connection,
                self.case.id_case,
                source_path=path,
                archive_root=self.archive_root,
                document_kind="reading",
                candidates={"vecinos": json.dumps([{
                    "vivienda": "A", "tipo": "ACS", "fecha_ant": start,
                    "val_ant": initial, "fecha_act": end, "val_act": final,
                }])},
                required_fields=(),
            ).document
            case_ingestion.apply_confirmed_source(
                self.connection, self.case.id_case, document.id_document,
            )

        add_interval("r1.txt", "2025-07-01", 144, "2025-09-30", 0)
        add_interval("r2.txt", "2025-09-30", 0, "2026-01-31", 0)
        add_interval("r3.txt", "2026-01-31", 0, "2026-07-31", 160)

        readings = self.connection.execute(
            """SELECT fecha_lectura,valor_acumulado,estado,metodo_estimacion
                 FROM lecturas_vecino WHERE id_propietario=? ORDER BY fecha_lectura""",
            (owner_id,),
        ).fetchall()
        self.assertEqual(
            [
                ("2025-07-01", 144, "real", None),
                ("2025-09-30", 144, "estimado", "carry_forward_zero"),
                ("2026-01-31", 144, "estimado", "carry_forward_zero"),
                ("2026-07-31", 160, "real", None),
            ],
            [tuple(row) for row in readings],
        )
        zeros = self.connection.execute(
            """SELECT observed_value,status FROM reading_observations
                 WHERE id_propietario=? AND observed_value=0 ORDER BY fecha_lectura,id_observation""",
            (owner_id,),
        ).fetchall()
        self.assertTrue(zeros)
        self.assertEqual({(0, "carried_forward")}, {tuple(row) for row in zeros})
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_positive_decrease_uses_last_reliable_value_without_manual_issue(self):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin='2026-07-31' WHERE id_case=?", (self.case.id_case,))  # lectura intermedia
        document = self.add_confirmed_reading(final=16)
        self.add_later_reading()

        case_ingestion.apply_confirmed_source(
            self.connection, self.case.id_case, document.id_document,
        )

        effective = self.connection.execute(
            """SELECT valor_acumulado,estado,metodo_estimacion
                 FROM lecturas_vecino WHERE fecha_lectura='2026-01-31'"""
        ).fetchone()
        observation = self.connection.execute(
            """SELECT observed_value,status FROM reading_observations
                 WHERE fecha_lectura='2026-01-31'"""
        ).fetchone()
        self.assertEqual((100, "estimado", "carry_forward_decrease"), tuple(effective))
        self.assertEqual((16, "carried_forward"), tuple(observation))
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_decrease_in_both_source_endpoints_uses_the_latest_reliable_history(self):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin='2026-07-31' WHERE id_case=?", (self.case.id_case,))  # lectura intermedia
        self.connection.execute(
            """INSERT INTO propietarios
               (id_comunidad,codigo_vivienda,nombre_propietario)
               VALUES (?,'A','Vecino A')""",
            (self.community_id,),
        )
        owner_id = self.connection.execute(
            "SELECT id_propietario FROM propietarios WHERE id_comunidad=? AND codigo_vivienda='A'",
            (self.community_id,),
        ).fetchone()[0]
        period_id = expedient_service.link_case_to_period(
            self.connection, self.case.id_case,
        )
        self.connection.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente)
               VALUES (?,?,'ACS','2025-12-31',599,'real','histórico')""",
            (owner_id, period_id),
        )
        self.add_later_reading(650)
        document = case_ingestion.add_document_to_case(
            self.connection,
            self.case.id_case,
            source_path=self.reading_file,
            archive_root=self.archive_root,
            document_kind="reading",
            candidates={"vecinos": json.dumps([{
                "vivienda": "A", "tipo": "ACS",
                "fecha_ant": "2026-01-01", "val_ant": 579,
                "fecha_act": "2026-01-31", "val_act": 16,
            }])},
            required_fields=(),
        ).document

        case_ingestion.apply_confirmed_source(
            self.connection, self.case.id_case, document.id_document,
        )

        readings = self.connection.execute(
            """SELECT fecha_lectura,valor_acumulado,estado,metodo_estimacion
               FROM lecturas_vecino WHERE id_propietario=? ORDER BY fecha_lectura""",
            (owner_id,),
        ).fetchall()
        self.assertEqual(
            [
                ("2025-12-31", 599, "real", None),
                ("2026-01-01", 599, "estimado", "carry_forward_decrease"),
                ("2026-01-31", 599, "estimado", "carry_forward_decrease"),
                ("2026-07-31", 650, "real", None),
            ],
            [tuple(row) for row in readings],
        )
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_resolving_reading_conflict_updates_source_and_canonical_reading(self):
        self.connection.execute(
            """INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario)
               VALUES (?,'B','Vecino B')""",
            (self.community_id,),
        )
        owner_id = self.connection.execute(
            "SELECT id_propietario FROM propietarios WHERE id_comunidad=? AND codigo_vivienda='B'",
            (self.community_id,),
        ).fetchone()[0]
        period_id = expedient_service.link_case_to_period(self.connection, self.case.id_case)
        self.connection.executemany(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente)
               VALUES (?,?,'ACS',? ,?,'real','histórico')""",
            [
                (owner_id, period_id, '2026-01-01', 100),
                (owner_id, period_id, '2026-01-31', 110),
            ],
        )
        self.connection.commit()
        document = case_ingestion.add_document_to_case(
            self.connection, self.case.id_case, source_path=self.reading_file,
            archive_root=self.archive_root, document_kind="reading",
            candidates={"vecinos": json.dumps([{
                "vivienda": "B", "tipo": "ACS", "fecha_ant": "2026-01-01",
                "val_ant": 100, "fecha_act": "2026-01-31", "val_act": 120,
            }])}, required_fields=(),
        ).document
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        issue = document_review.list_open_issues(self.connection, self.case.id_case)[0]

        document_review.resolve_issue(
            self.connection, issue.id_issue, value="123", reason="Lectura comprobada en el informe",
        )

        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))
        self.assertEqual(
            (123.0, "real"),
            tuple(self.connection.execute(
                """SELECT valor_acumulado,estado FROM lecturas_vecino
                   WHERE id_propietario=? AND tipo='ACS' AND fecha_lectura='2026-01-31'""",
                (owner_id,),
            ).fetchone()),
        )
        rows = json.loads(self.connection.execute(
            "SELECT value FROM extraction_candidates WHERE id_document=? AND field_name='vecinos'",
            (document.id_document,),
        ).fetchone()[0])
        self.assertEqual(123.0, rows[0]["val_act"])

    def test_two_decreases_in_one_source_are_each_carried_forward(self):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin='2026-07-31' WHERE id_case=?", (self.case.id_case,))
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Vecino')", (self.community_id,))
        self.add_later_reading(250)
        rows = [
            {"vivienda": "A", "tipo": "ACS", "fecha_ant": "2026-01-01", "val_ant": 100,
             "fecha_act": "2026-01-31", "val_act": 5},
            {"vivienda": "A", "tipo": "ACS", "fecha_ant": "2026-02-01", "val_ant": 200,
             "fecha_act": "2026-02-28", "val_act": 8},
        ]
        document = self.ingest(SourceAnalysis.reading({"vecinos": json.dumps(rows)}))
        self.confirm(document)
        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual(0, len(issues))
        self.assertEqual([100, 100, 200, 200, 250], [row[0] for row in self.connection.execute(
            "SELECT valor_acumulado FROM lecturas_vecino ORDER BY fecha_lectura")])
        self.assertEqual([5, 8], [row[0] for row in self.connection.execute(
            "SELECT observed_value FROM reading_observations WHERE status='carried_forward' ORDER BY fecha_lectura")])
        self.assertFalse(document_review.case_has_unapplied_sources(self.connection, self.case.id_case))

    def test_automatic_decrease_does_not_create_counter_reset_targets(self):
        self.connection.execute("UPDATE regularization_cases SET fecha_fin='2026-07-31' WHERE id_case=?", (self.case.id_case,))  # lectura intermedia
        document = self.add_confirmed_reading(final=5)
        self.add_later_reading()
        case_ingestion.apply_confirmed_source(self.connection, self.case.id_case, document.id_document)
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))
        self.assertEqual(0, self.connection.execute("SELECT COUNT(*) FROM counter_reset_targets").fetchone()[0])
        self.assertEqual(0, self.connection.execute("SELECT COUNT(*) FROM manual_corrections").fetchone()[0])

    def test_reading_correction_cannot_silently_keep_the_old_canonical_values(self):
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Vecino')", (self.community_id,))
        rows = [{"vivienda": "A", "tipo": "ACS", "fecha_ant": "2026-01-01", "val_ant": 100,
                 "fecha_act": "2026-01-31", "val_act": 120}]
        document = self.ingest(SourceAnalysis.reading({"vecinos": json.dumps(rows)}))
        self.confirm(document)
        issue = document_review.create_review_issue(self.connection, self.case.id_case, document.id_document,
            code="SOURCE_VALUE_REVIEW", field_name="vecinos", message="Comprobar lectura final")
        rows[0]["val_act"] = 125
        document_review.resolve_issue(self.connection, issue.id_issue, value=json.dumps(rows), reason="Original")
        final = self.connection.execute("SELECT valor_acumulado FROM lecturas_vecino WHERE fecha_lectura='2026-01-31'").fetchone()[0]
        self.assertTrue(final == 125 or document_review.list_open_issues(self.connection, self.case.id_case),
                        "A reviewed correction must apply or raise an explicit canonical conflict")

    def test_duplicate_reading_headers_require_review_instead_of_picking_one(self):
        self.reading_file.write_text("vivienda;tipo;fecha_ant;val_ant;fecha_act;val_act;lectura final\nA;ACS;2026-01-01;100;2026-01-31;120;130\n", encoding="utf-8")
        analysis = source_analysis.analyse_tabular(self.reading_file)
        self.assertEqual("unknown", analysis.kind)
        self.assertIn("ambig", analysis.review_message.lower())

    def test_xlsx_readings_with_date_cells_are_applied(self):
        from openpyxl import Workbook
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Vecino')", (self.community_id,))
        path = self.reading_file.with_suffix(".xlsx")
        workbook = Workbook()
        workbook.active.title = "Lecturas"
        workbook.active.append(["Vivienda", "Servicio", "Fecha anterior", "Lectura anterior", "Fecha actual", "Lectura actual"])
        workbook.active.append(["A", "ACS", date(2026, 1, 1), 100, date(2026, 1, 31), 120])
        workbook.save(path)
        workbook.close()
        analysis = source_analysis.analyse_tabular(path)
        self.assertEqual("Lecturas", analysis.locator.sheet)
        self.confirm(self.ingest(analysis, path))
        self.assertEqual(2, self.connection.execute("SELECT COUNT(*) FROM lecturas_vecino").fetchone()[0])

    def test_legacy_xls_rows_are_extracted_and_request_only_missing_service(self):
        import xlwt
        self.connection.execute("INSERT INTO propietarios (id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Vecino')", (self.community_id,))
        path = self.reading_file.with_suffix(".xls")
        workbook = xlwt.Workbook()
        sheet = workbook.add_sheet("Lecturas")
        for row_index, row in enumerate([["Cod.", "Propiedad", "12/25", "1/26"], [1, "A", 100, 120]]):
            for column, value in enumerate(row):
                sheet.write(row_index, column, value)
        workbook.save(str(path))
        analysis = source_analysis.analyse_tabular(path)
        self.assertEqual("reading", analysis.kind)
        self.assertIn("vecinos", analysis.candidates)
        document = self.ingest(analysis, path)
        issues = document_review.list_open_issues(self.connection, self.case.id_case)
        self.assertEqual({"tipo"}, {issue.field_name for issue in issues})
        self.assertEqual("2025-12-01", analysis.candidates["fecha_inicio"])
        self.assertEqual("2026-01-31", analysis.candidates["fecha_fin"])
        values = {"tipo": "ACS"}
        for issue in issues:
            document_review.resolve_issue(self.connection, issue.id_issue, value=values[issue.field_name], reason="Cabecera verificada")
        self.confirm(document)
        self.assertEqual([100, 120], [row[0] for row in self.connection.execute(
            "SELECT valor_acumulado FROM lecturas_vecino ORDER BY fecha_lectura")])

    def test_unknown_document_context_is_visible_without_candidate_rows(self):
        self.ingest(SourceAnalysis.unknown(locator=SourceLocator(page=2, fragment="Ambiguous fragment")))
        issue = document_review.list_open_issues(self.connection, self.case.id_case)[0]
        app = SimpleNamespace(ruta_bd_expedientes=self.database_path)
        with patch.object(expedient_ui.messagebox, "showinfo") as shown:
            expedient_ui.show_issue_context(app, issue)
        self.assertIn("Página 2", shown.call_args.args[1])
        self.assertIn("Ambiguous fragment", shown.call_args.args[1])

    def test_database_reset_rejects_noop_and_incomplete_schema_initializers(self):
        self.connection.close()
        for initializer in (lambda path: None, lambda path: sqlite3.connect(path).execute("CREATE TABLE marker(value TEXT)").connection.close()):
            with self.subTest(initializer=initializer):
                with self.assertRaisesRegex(database_reset.DatabaseResetError, "esquema"):
                    database_reset.reset_database(self.database_path,
                        backup_root=self.database_path.parent / "backups", initialise=initializer)
                with closing(sqlite3.connect(self.database_path)) as check:
                    self.assertEqual(1, check.execute("SELECT COUNT(*) FROM comunidades").fetchone()[0])


if __name__ == "__main__":
    unittest.main()
