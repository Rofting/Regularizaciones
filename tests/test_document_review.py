import sqlite3
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import date
from io import StringIO
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
CORE_DIR = PROJECT_ROOT / "core"
if str(CORE_DIR) not in sys.path:
    sys.path.insert(0, str(CORE_DIR))

import document_review
import expedient_ui
import expedient_service
import gestor_bd


class DocumentReviewTest(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.database_path = Path(self.directory.name) / "gestion.db"
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))
        self.connection = sqlite3.connect(self.database_path)
        self.connection.row_factory = sqlite3.Row
        self.connection.execute("PRAGMA foreign_keys = ON")
        self.community_id = gestor_bd.obtener_o_crear_comunidad(
            self.connection, "SINTETICA", "Comunidad sintética"
        )
        self.case = expedient_service.create_case(
            self.connection, self.community_id, name="Revisión sintética",
            start_date=date(2026, 1, 1), end_date=date(2026, 1, 31),
        )
        source_path = Path(self.directory.name) / "origen.pdf"
        source_path.write_bytes(b"%PDF-1.4 prueba")
        self.document, _ = expedient_service.register_source_document(
            self.connection, self.case.id_case, source_path=source_path,
            archive_root=Path(self.directory.name) / "expedientes",
            document_kind="invoice",
        )

    def tearDown(self):
        self.connection.close()
        self.directory.cleanup()

    def _create_missing_date_issue(self):
        document_review.record_candidates(
            self.connection, self.document.id_document,
            {"importe_total": "123.45", "fecha_inicio": None}, source="pdf",
        )
        return document_review.create_missing_field_issues(
            self.connection, self.case.id_case, self.document.id_document,
            required_fields=("importe_total", "fecha_inicio"),
        )[0]

    def _create_counter_reset_issue(self, *, property_code="A", initial=100, final=5):
        period_id = self.connection.execute(
            """INSERT INTO periodos
               (id_comunidad,nombre,fecha_inicio,fecha_fin,estado)
               VALUES (?,'enero','2026-01-01','2026-01-31','abierto')""",
            (self.community_id,),
        ).lastrowid
        self.connection.execute(
            "UPDATE regularization_cases SET id_periodo=? WHERE id_case=?",
            (period_id, self.case.id_case),
        )
        owner_id = self.connection.execute(
            """INSERT INTO propietarios
               (id_comunidad,codigo_vivienda,nombre_propietario,coeficiente)
               VALUES (?,?,?,1)""",
            (self.community_id, property_code, f"Propietario {property_code}"),
        ).lastrowid
        self.connection.executemany(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente)
               VALUES (?,?,'ACS',?,?,?, 'origen')""",
            (
                (owner_id, period_id, "2026-01-01", initial, "real"),
                (owner_id, period_id, "2026-01-31", final, "contador_averiado"),
            ),
        )
        self.connection.execute(
            "UPDATE propietarios SET estado_contador_acs='averiado' WHERE id_propietario=?",
            (owner_id,),
        )
        self.connection.commit()
        return document_review.create_review_issue(
            self.connection,
            self.case.id_case,
            self.document.id_document,
            code="COUNTER_RESET",
            field_name=f"reading.{property_code}.ACS",
            message="El contador disminuye y requiere una estimación aprobada",
            detected_value=f"{initial} -> {final}",
        ), owner_id, period_id

    def test_missing_required_candidate_creates_open_issue(self):
        document_review.record_candidates(
            self.connection, self.document.id_document,
            {"importe_total": "123.45", "fecha_inicio": None}, source="pdf",
        )

        issues = document_review.create_missing_field_issues(
            self.connection, self.case.id_case, self.document.id_document,
            required_fields=("importe_total", "fecha_inicio"),
        )

        self.assertEqual([(item.field_name, item.status) for item in issues],
                         [("fecha_inicio", "open")])
        self.assertEqual(issues[0].archived_path, self.document.archived_path)

    def test_resolving_archived_source_issue_closes_only_the_path_incident(self):
        duplicate = document_review.create_archived_source_issue(
            self.connection,
            self.case.id_case,
            self.document.id_document,
            duplicate_count=2,
        )
        other = document_review.create_review_issue(
            self.connection,
            self.case.id_case,
            self.document.id_document,
            code="SOURCE_VALUE_REVIEW",
            field_name="importe_total",
            message="Comprueba el importe total.",
        )

        closed = document_review.resolve_archived_source_issue(
            self.connection,
            self.case.id_case,
            self.document.id_document,
        )

        self.assertEqual(1, closed)
        self.assertEqual([other.id_issue], [
            issue.id_issue
            for issue in document_review.list_open_issues(self.connection, self.case.id_case)
        ])
        self.assertEqual("resolved", self.connection.execute(
            "SELECT status FROM review_issues WHERE id_issue=?", (duplicate.id_issue,)
        ).fetchone()[0])

    def test_candidate_context_is_persisted_without_changing_existing_callers(self):
        document_review.record_candidates(
            self.connection,
            self.document.id_document,
            {"importe_total": "123.45"},
            source="analysis",
            source_context='{"page":2}',
            validation_status="candidate",
        )

        candidate = self.connection.execute(
            """SELECT value, source, validation_status, source_context
               FROM extraction_candidates
               WHERE id_document = ? AND field_name = 'importe_total'""",
            (self.document.id_document,),
        ).fetchone()
        self.assertEqual(
            ("123.45", "analysis", "candidate", '{"page":2}'), tuple(candidate)
        )

    def test_reanalysis_replaces_an_automatic_validated_candidate_but_not_manual_data(self):
        document_review.record_candidates(
            self.connection,
            self.document.id_document,
            {"consumo_total": "0"},
            source="analysis",
            validation_status="validated",
        )

        document_review.record_candidates(
            self.connection,
            self.document.id_document,
            {"consumo_total": "44"},
            source="analysis",
            validation_status="candidate",
            preserve_validated=True,
        )

        candidate = self.connection.execute(
            """SELECT value,source,validation_status FROM extraction_candidates
               WHERE id_document=? AND field_name='consumo_total'""",
            (self.document.id_document,),
        ).fetchone()
        self.assertEqual(("44", "analysis", "candidate"), tuple(candidate))

    def test_resolving_issue_persists_manual_correction_and_validates_candidate(self):
        issue = self._create_missing_date_issue()

        resolved = document_review.resolve_issue(
            self.connection, issue.id_issue, value="2026-01-01",
            reason="Confirmado en la primera página",
        )

        correction = self.connection.execute(
            """SELECT original_value, corrected_value, reason, resolved_by
               FROM manual_corrections WHERE id_issue = ?""",
            (issue.id_issue,),
        ).fetchone()
        candidate = self.connection.execute(
            """SELECT value, source, validation_status FROM extraction_candidates
               WHERE id_document = ? AND field_name = 'fecha_inicio'""",
            (self.document.id_document,),
        ).fetchone()
        issue_row = self.connection.execute(
            "SELECT status, resolved_at FROM review_issues WHERE id_issue = ?",
            (issue.id_issue,),
        ).fetchone()

        self.assertEqual((None, "2026-01-01", "Confirmado en la primera página", "usuario_local"),
                         tuple(correction))
        self.assertEqual(("2026-01-01", "manual", "validated"), tuple(candidate))
        self.assertEqual("resolved", resolved.status)
        self.assertEqual("resolved", issue_row["status"])
        self.assertIsNotNone(issue_row["resolved_at"])

    def test_resolving_issue_normalizes_responsible_person_before_auditing(self):
        issue = self._create_missing_date_issue()

        document_review.resolve_issue(
            self.connection,
            issue.id_issue,
            value="2026-01-01",
            reason="Confirmado en documento",
            resolved_by="  gestora principal  ",
        )

        responsible = self.connection.execute(
            "SELECT resolved_by FROM manual_corrections WHERE id_issue = ?",
            (issue.id_issue,),
        ).fetchone()[0]
        self.assertEqual("gestora principal", responsible)

    def test_resolving_issue_rejects_blank_responsible_before_auditing(self):
        issue = self._create_missing_date_issue()

        with self.assertRaisesRegex(ValueError, "responsable"):
            document_review.resolve_issue(
                self.connection,
                issue.id_issue,
                value="2026-01-01",
                reason="Confirmado en documento",
                resolved_by="   ",
            )

        correction_count = self.connection.execute(
            "SELECT COUNT(*) FROM manual_corrections WHERE id_issue = ?",
            (issue.id_issue,),
        ).fetchone()[0]
        issue_status = self.connection.execute(
            "SELECT status FROM review_issues WHERE id_issue = ?",
            (issue.id_issue,),
        ).fetchone()[0]
        self.assertEqual(0, correction_count)
        self.assertEqual("open", issue_status)

    def test_readiness_requires_resolving_issues_then_validates_documents(self):
        issue = self._create_missing_date_issue()

        with self.assertRaisesRegex(ValueError, "1 incidencia abierta"):
            document_review.validate_case_ready(self.connection, self.case.id_case)

        document_review.resolve_issue(
            self.connection, issue.id_issue, value="2026-01-01",
            reason="Confirmado en la primera página",
        )
        ready = document_review.validate_case_ready(self.connection, self.case.id_case)
        document_status = self.connection.execute(
            "SELECT status FROM source_documents WHERE id_document = ?",
            (self.document.id_document,),
        ).fetchone()["status"]

        self.assertEqual("under_review", ready.status)
        self.assertEqual("validated", document_status)

    def test_repeating_missing_review_reuses_the_open_issue(self):
        first = self._create_missing_date_issue()

        repeated = document_review.create_missing_field_issues(
            self.connection, self.case.id_case, self.document.id_document,
            required_fields=("fecha_inicio",),
        )

        self.assertEqual([first.id_issue], [item.id_issue for item in repeated])
        self.assertEqual(1, self.connection.execute(
            """SELECT COUNT(*) FROM review_issues
               WHERE id_document = ? AND field_name = 'fecha_inicio' AND status = 'open'""",
            (self.document.id_document,),
        ).fetchone()[0])

    def test_a_replaced_meter_without_use_can_be_approved_with_zero_consumption(self):
        issue, owner_id, _period = self._create_counter_reset_issue(initial=100, final=5)
        with self.assertRaisesRegex(ValueError, "cero o mayor"):
            document_review.approve_counter_reset_estimate(
                self.connection, issue.id_issue, consumption="-1", reason="Error", approved_by="gestora")

        resolved = document_review.approve_counter_reset_estimate(
            self.connection, issue.id_issue, consumption="0",
            reason="Contador sustituido, vivienda vacía", approved_by="gestora")

        self.assertEqual("resolved", resolved.status)
        self.assertEqual(100.0, self.connection.execute(
            "SELECT valor_acumulado FROM lecturas_vecino WHERE id_propietario=? AND fecha_lectura='2026-01-31'",
            (owner_id,)).fetchone()[0])

    def test_approving_counter_reset_estimate_replaces_only_canonical_final_reading(self):
        issue, owner_id, period_id = self._create_counter_reset_issue()
        other_owner = self.connection.execute(
            """INSERT INTO propietarios
               (id_comunidad,codigo_vivienda,nombre_propietario,coeficiente)
               VALUES (?,'B','Propietario B',1)""",
            (self.community_id,),
        ).lastrowid
        self.connection.executemany(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado)
               VALUES (?,?,'ACS',?,?, 'real')""",
            (
                (other_owner, period_id, "2026-01-01", 20),
                (other_owner, period_id, "2026-01-31", 30),
            ),
        )
        self.connection.commit()

        resolved = document_review.approve_counter_reset_estimate(
            self.connection,
            issue.id_issue,
            consumption="12.5",
            reason="Sustitución documentada por mantenimiento",
            approved_by="gestora",
        )

        reading = self.connection.execute(
            """SELECT valor_acumulado,estado,metodo_estimacion,approved_by,
                      approved_at,notas,fuente
               FROM lecturas_vecino
               WHERE id_propietario=? AND fecha_lectura='2026-01-31'""",
            (owner_id,),
        ).fetchone()
        correction = self.connection.execute(
            """SELECT original_value,corrected_value,reason,resolved_by
               FROM manual_corrections WHERE id_issue=?""",
            (issue.id_issue,),
        ).fetchone()
        candidate = self.connection.execute(
            """SELECT value,source,validation_status FROM extraction_candidates
               WHERE id_document=? AND field_name=?""",
            (self.document.id_document, issue.field_name),
        ).fetchone()
        other_final = self.connection.execute(
            """SELECT valor_acumulado,estado FROM lecturas_vecino
               WHERE id_propietario=? AND fecha_lectura='2026-01-31'""",
            (other_owner,),
        ).fetchone()

        self.assertEqual("resolved", resolved.status)
        self.assertEqual((112.5, "estimado", "counter_reset_manual", "gestora"), tuple(reading)[:4])
        self.assertIsNotNone(reading["approved_at"])
        self.assertIn("valor original=5", reading["notas"])
        self.assertEqual("origen", reading["fuente"])
        self.assertEqual(("5", "112.5", "Sustitución documentada por mantenimiento", "gestora"), tuple(correction))
        self.assertEqual(("112.5", "manual_counter_reset", "validated"), tuple(candidate))
        self.assertEqual((30.0, "real"), tuple(other_final))
        self.assertEqual("ok", self.connection.execute(
            "SELECT estado_contador_acs FROM propietarios WHERE id_propietario=?", (owner_id,)
        ).fetchone()[0])

    def test_carrying_forward_reset_source_resolves_all_its_resets_with_zero_consumption(self):
        issue, owner_id, _period_id = self._create_counter_reset_issue(initial=100, final=5)

        resolved = document_review.carry_forward_counter_resets_for_source(
            self.connection,
            case_id=self.case.id_case,
            document_id=self.document.id_document,
            reason="Lectura posterior todavía no disponible",
            approved_by="gestora",
        )

        self.assertEqual(1, resolved)
        reading = self.connection.execute(
            """SELECT valor_acumulado,estado,metodo_estimacion,approved_by
               FROM lecturas_vecino WHERE id_propietario=? AND fecha_lectura='2026-01-31'""",
            (owner_id,),
        ).fetchone()
        self.assertEqual((100.0, "estimado", "counter_reset_carry_forward", "gestora"), tuple(reading))
        self.assertFalse(document_review.list_open_issues(self.connection, self.case.id_case))

    def test_review_groups_counter_resets_by_source(self):
        first, _owner_id, _period_id = self._create_counter_reset_issue()
        second = document_review.create_review_issue(
            self.connection, self.case.id_case, self.document.id_document,
            code="COUNTER_RESET", field_name="reading.B.ACS",
            message="El contador disminuye y requiere una estimación aprobada",
        )

        groups = expedient_ui.group_review_issues(
            document_review.list_open_issues(self.connection, self.case.id_case)
        )

        self.assertEqual(1, len(groups))
        self.assertEqual((first.id_document, 2, first.id_issue), (
            groups[0]["document_id"], groups[0]["count"], groups[0]["representative"].id_issue,
        ))

    def test_counter_reset_estimate_rejects_negative_or_non_numeric_consumption(self):
        issue, owner_id, _period_id = self._create_counter_reset_issue()

        for consumption in ("", "-1", "no es un número"):
            with self.subTest(consumption=consumption):
                with self.assertRaisesRegex(ValueError, "cero o mayor"):
                    document_review.approve_counter_reset_estimate(
                        self.connection, issue.id_issue, consumption=consumption,
                        reason="Soporte comprobado", approved_by="gestora",
                    )

        reading = self.connection.execute(
            """SELECT valor_acumulado,estado,approved_by FROM lecturas_vecino
               WHERE id_propietario=? AND fecha_lectura='2026-01-31'""",
            (owner_id,),
        ).fetchone()
        self.assertEqual((5.0, "contador_averiado", None), tuple(reading))
        self.assertEqual(0, self.connection.execute(
            "SELECT COUNT(*) FROM manual_corrections WHERE id_issue=?", (issue.id_issue,)
        ).fetchone()[0])

    def test_generic_correction_cannot_resolve_counter_reset(self):
        issue, owner_id, _period_id = self._create_counter_reset_issue()

        with self.assertRaisesRegex(ValueError, "estimación aprobada"):
            document_review.resolve_issue(
                self.connection, issue.id_issue, value="112",
                reason="No debe permitirlo", resolved_by="gestora",
            )

        self.assertEqual("open", self.connection.execute(
            "SELECT status FROM review_issues WHERE id_issue=?", (issue.id_issue,)
        ).fetchone()[0])
        self.assertEqual(0, self.connection.execute(
            "SELECT COUNT(*) FROM manual_corrections WHERE id_issue=?", (issue.id_issue,)
        ).fetchone()[0])
        self.assertEqual((5.0, "contador_averiado", None), tuple(self.connection.execute(
            """SELECT valor_acumulado,estado,approved_by FROM lecturas_vecino
               WHERE id_propietario=? AND fecha_lectura='2026-01-31'""", (owner_id,)
        ).fetchone()))

    def test_ready_validation_blocks_a_resolved_counter_reset_without_approved_reading(self):
        issue, _owner_id, _period_id = self._create_counter_reset_issue()
        self.connection.execute(
            "UPDATE review_issues SET status='resolved',resolved_at=datetime('now') WHERE id_issue=?",
            (issue.id_issue,),
        )
        self.connection.commit()

        with self.assertRaisesRegex(ValueError, "lectura final"):
            document_review.validate_case_ready(self.connection, self.case.id_case)

        self.assertEqual("under_review", expedient_service.get_case(
            self.connection, self.case.id_case
        ).status)

    def test_counter_reset_estimate_rejects_a_property_from_another_community(self):
        self._create_counter_reset_issue()
        other_community = gestor_bd.obtener_o_crear_comunidad(
            self.connection, "OTRA", "Otra comunidad"
        )
        self.connection.execute(
            """INSERT INTO propietarios
               (id_comunidad,codigo_vivienda,nombre_propietario,coeficiente)
               VALUES (?, 'Z', 'Propietario ajeno', 1)""",
            (other_community,),
        )
        self.connection.commit()
        issue = document_review.create_review_issue(
            self.connection, self.case.id_case, self.document.id_document,
            code="COUNTER_RESET", field_name="reading.Z.ACS",
            message="Contador reiniciado", detected_value="10 -> 5",
        )

        with self.assertRaisesRegex(LookupError, "propietario del expediente"):
            document_review.approve_counter_reset_estimate(
                self.connection, issue.id_issue, consumption="12",
                reason="Soporte comprobado", approved_by="gestora",
            )

        self.assertEqual("open", self.connection.execute(
            "SELECT status FROM review_issues WHERE id_issue=?", (issue.id_issue,)
        ).fetchone()[0])
        self.assertEqual(0, self.connection.execute(
            "SELECT COUNT(*) FROM manual_corrections WHERE id_issue=?", (issue.id_issue,)
        ).fetchone()[0])

    def test_counter_reset_estimate_rolls_back_audit_when_canonical_update_fails(self):
        issue, owner_id, _period_id = self._create_counter_reset_issue()
        self.connection.execute(
            """CREATE TRIGGER reject_estimated_reading BEFORE UPDATE ON lecturas_vecino
               WHEN NEW.estado = 'estimado'
               BEGIN SELECT RAISE(ABORT, 'fallo de lectura inyectado'); END"""
        )
        self.connection.commit()

        with self.assertRaisesRegex(sqlite3.IntegrityError, "fallo de lectura inyectado"):
            document_review.approve_counter_reset_estimate(
                self.connection, issue.id_issue, consumption="12",
                reason="Soporte comprobado", approved_by="gestora",
            )

        self.assertEqual(0, self.connection.execute(
            "SELECT COUNT(*) FROM manual_corrections WHERE id_issue=?", (issue.id_issue,)
        ).fetchone()[0])
        self.assertEqual("open", self.connection.execute(
            "SELECT status FROM review_issues WHERE id_issue=?", (issue.id_issue,)
        ).fetchone()[0])
        self.assertEqual((5.0, "contador_averiado"), tuple(self.connection.execute(
            """SELECT valor_acumulado,estado FROM lecturas_vecino
               WHERE id_propietario=? AND fecha_lectura='2026-01-31'""", (owner_id,)
        ).fetchone()))

    def test_dismisses_only_an_invoice_outside_period_without_creating_invoice(self):
        issue = document_review.create_review_issue(
            self.connection, self.case.id_case, self.document.id_document,
            code="INVOICE_OUTSIDE_PERIOD", field_name="GAS.B10.invoice_date",
            message="La fecha de la factura queda fuera del expediente",
            detected_value="2025-12-31",
        )

        dismissed = document_review.dismiss_invoice_outside_period(
            self.connection, issue.id_issue,
            reason="Corresponde al ejercicio anterior", dismissed_by="gestora",
        )

        self.assertEqual("dismissed", dismissed.status)
        self.assertEqual(0, self.connection.execute("SELECT COUNT(*) FROM facturas").fetchone()[0])
        correction = self.connection.execute(
            "SELECT original_value,corrected_value,reason,resolved_by FROM manual_corrections WHERE id_issue=?",
            (issue.id_issue,),
        ).fetchone()
        self.assertEqual(
            ("2025-12-31", "no_corresponde_al_periodo", "Corresponde al ejercicio anterior", "gestora"),
            tuple(correction),
        )

    def test_dismissing_an_old_applied_invoice_detaches_it_from_the_case_period(self):
        period_id = expedient_service.link_case_to_period(
            self.connection, self.case.id_case,
        )
        invoice_id = self.connection.execute(
            """INSERT INTO facturas
               (id_comunidad,id_periodo,tipo_suministro,fecha_inicio,fecha_fin,
                importe_total,archivo_origen)
               VALUES (?,?, 'GAS','2025-07-01','2025-07-31',31.77,?)""",
            (
                self.community_id,
                period_id,
                str(self.document.archived_path),
            ),
        ).lastrowid
        self.connection.execute(
            """INSERT INTO archivos_procesados(nombre_archivo,id_factura)
               VALUES (?,?)""",
            (f"source_document:{self.document.id_document}", invoice_id),
        )
        issue = document_review.create_review_issue(
            self.connection,
            self.case.id_case,
            self.document.id_document,
            code="INVOICE_OUTSIDE_PERIOD",
            field_name="document.eligibility",
            message="La factura pertenece a otro período",
            detected_value="period_outside_case",
        )

        document_review.dismiss_invoice_outside_period(
            self.connection,
            issue.id_issue,
            reason="Corresponde al ejercicio anterior",
            dismissed_by="gestora",
        )

        self.assertIsNone(self.connection.execute(
            "SELECT id_periodo FROM facturas WHERE id_factura=?", (invoice_id,),
        ).fetchone()[0])

    def test_issue_route_selects_specialized_flow_without_creating_a_window(self):
        counter, _owner_id, _period_id = self._create_counter_reset_issue()
        invoice = document_review.create_review_issue(
            self.connection, self.case.id_case, self.document.id_document,
            code="INVOICE_OUTSIDE_PERIOD", field_name="GAS.B10.invoice_date",
            message="Fuera de período", detected_value="2025-12-31",
        )
        generic = document_review.create_review_issue(
            self.connection, self.case.id_case, self.document.id_document,
            code="MISSING_REQUIRED_FIELD", field_name="importe_total",
            message="Falta el importe", detected_value=None,
        )

        self.assertEqual("counter_reset_estimate", expedient_ui.resolution_route_for_issue(counter))
        # Una fila del Excel maestro se corrige o se excluye sin descartar el libro.
        self.assertEqual("master_row", expedient_ui.resolution_route_for_issue(invoice))
        pdf_invoice = document_review.create_review_issue(
            self.connection, self.case.id_case, self.document.id_document,
            code="INVOICE_OUTSIDE_PERIOD", field_name="document.eligibility",
            message="Fuera de período", detected_value="period_outside_case",
        )
        self.assertEqual("dismiss_invoice_outside_period", expedient_ui.resolution_route_for_issue(pdf_invoice))
        self.assertEqual("generic_correction", expedient_ui.resolution_route_for_issue(generic))


class CounterResetIntervalTest(unittest.TestCase):
    """El reinicio se aprueba sobre las lecturas que la incidencia señala.

    Caso real de la 658: PA2-2ºC baja de 117 a 77 entre noviembre y enero. Al
    tomar el intervalo del expediente en vez del de la incidencia se miraban
    otras lecturas, que no bajaban, y la estimación se rechazaba con "la
    lectura ya no es un reinicio pendiente de aprobar".
    """

    def test_interval_comes_from_the_issue_field_name(self):
        self.assertEqual(
            ("2025-11-01", "2026-01-31"),
            document_review._issue_reading_dates(
                "reading.PA2-2ºC.ACS|2025-11-01/2026-01-31", "2025-09-01", "2026-08-31",
            ),
        )

    def test_issue_without_interval_falls_back_to_the_case(self):
        self.assertEqual(
            ("2025-09-01", "2026-08-31"),
            document_review._issue_reading_dates("reading.PA2-2ºC.ACS", "2025-09-01", "2026-08-31"),
        )

    def test_explicit_invalid_interval_requires_review(self):
        for field in ("reading.X.ACS|sin-barra", "reading.X.ACS|2025-13-45/2026-01-31"):
            with self.subTest(field=field), self.assertRaisesRegex(LookupError, "intervalo"):
                document_review._issue_reading_dates(field, "2025-09-01", "2026-08-31")


if __name__ == "__main__":
    unittest.main()
