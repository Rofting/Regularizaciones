import sqlite3
import sys
import tempfile
import unittest
from contextlib import closing, redirect_stdout
from io import StringIO
from pathlib import Path
from unittest.mock import patch


PROJECT_ROOT = Path(__file__).resolve().parents[1]
CORE_DIR = PROJECT_ROOT / "core"
if str(CORE_DIR) not in sys.path:
    sys.path.insert(0, str(CORE_DIR))

import gestor_bd
import db_migrations


EXPECTED_TABLES = {
    "schema_migrations",
    "import_batches",
    "case_import_batches",
    "source_values",
    "regularization_concepts",
    "owner_concept_results",
    "reconciliations",
    "community_letter_settings",
    "invoice_components",
    "period_parameters",
    "excel_template_profiles",
    "excel_export_runs",
    "letter_generation_runs",
    "generated_letters",
    "learned_supply_points",
}


class DatabaseMigrationTest(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.database_path = Path(self.directory.name) / "gestion.db"

    def tearDown(self):
        self.directory.cleanup()

    def _connect(self):
        connection = sqlite3.connect(self.database_path)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        return connection

    def test_public_schema_version_matches_the_latest_registered_migration(self):
        self.assertEqual(
            max(db_migrations.MIGRATIONS),
            db_migrations.CURRENT_SCHEMA_VERSION,
        )

    def test_upgrade_preserves_old_distribution_without_inventing_holder_identity(self):
        earlier = {version: migration for version, migration in db_migrations.MIGRATIONS.items() if version < 17}
        with patch.dict(db_migrations.MIGRATIONS, earlier, clear=True), redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))
        with closing(self._connect()) as con:
            community = con.execute("INSERT INTO comunidades(codigo,nombre) VALUES ('TEST','Prueba')").lastrowid
            period = con.execute("INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin) VALUES (?,'Anterior','2024-01-01','2024-12-31')", (community,)).lastrowid
            owner = con.execute("INSERT INTO propietarios(id_comunidad,codigo_vivienda,nombre_propietario) VALUES (?,'A','Titular actual')", (community,)).lastrowid
            case = con.execute("INSERT INTO regularization_cases(id_comunidad,id_periodo,nombre,fecha_inicio,fecha_fin,estado) VALUES (?,?,'Anterior','2024-01-01','2024-12-31','calculated')", (community, period)).lastrowid
            run = con.execute("INSERT INTO distribution_runs(id_case,id_periodo,input_sha256,status) VALUES (?,?,'previo','completed')", (case, period)).lastrowid
            con.execute("INSERT INTO owner_distribution_snapshots(id_distribution_run,id_propietario,concept_key,billed_cents,actual_cents,difference_cents) VALUES (?,?,'acs_variable',100,130,30)", (run, owner))
            con.commit()
            self.assertEqual(db_migrations.CURRENT_SCHEMA_VERSION, db_migrations.migrate(con))
            row = con.execute('SELECT owner_name,dwelling_code,billed_cents,actual_cents,difference_cents FROM owner_distribution_snapshots').fetchone()
            self.assertEqual((None, None, 100, 130, 30), tuple(row))
            self.assertEqual(db_migrations.CURRENT_SCHEMA_VERSION, db_migrations.migrate(con))

    def test_upgrade_adds_pdf_metadata_without_changing_existing_letter(self):
        earlier = {version: migration for version, migration in db_migrations.MIGRATIONS.items() if version < 18}
        with patch.dict(db_migrations.MIGRATIONS, earlier, clear=True), redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))
        with closing(self._connect()) as con:
            self.assertEqual(db_migrations.CURRENT_SCHEMA_VERSION, db_migrations.migrate(con))
            columns = {row[1] for row in con.execute("PRAGMA table_info(generated_letters)")}
            self.assertTrue({"pdf_path", "pdf_pages"}.issubset(columns))

    def test_output_hash_migration_does_not_certify_or_change_existing_documents(self):
        with closing(sqlite3.connect(':memory:')) as con:
            con.execute('CREATE TABLE generated_letters(id_generated_letter INTEGER PRIMARY KEY,output_path TEXT,pdf_path TEXT,pdf_pages INTEGER)')
            con.execute("INSERT INTO generated_letters VALUES(1,'carta.docx','carta.pdf',2)")
            db_migrations.MIGRATIONS[22](con)
            self.assertEqual((1, 'carta.docx', 'carta.pdf', 2, None, None), tuple(con.execute('SELECT * FROM generated_letters').fetchone()))
            con.execute("UPDATE generated_letters SET pdf_sha256='huella ya registrada'")
            db_migrations.MIGRATIONS[22](con)
            self.assertEqual('huella ya registrada', con.execute('SELECT pdf_sha256 FROM generated_letters').fetchone()[0])

    def test_upgrade_adds_mail_audit_tables(self):
        earlier = {version: migration for version, migration in db_migrations.MIGRATIONS.items() if version < 19}
        with patch.dict(db_migrations.MIGRATIONS, earlier, clear=True), redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))
        with closing(self._connect()) as con:
            self.assertEqual(db_migrations.CURRENT_SCHEMA_VERSION, db_migrations.migrate(con))
            tables = {row[0] for row in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            self.assertTrue({"mail_runs", "mail_deliveries"}.issubset(tables))

    def test_crear_bd_closes_connection_after_success(self):
        with closing(self._connect()) as connection:
            with patch.object(sqlite3, "connect", return_value=connection):
                gestor_bd.crear_bd(str(self.database_path))
            with self.assertRaises(sqlite3.ProgrammingError):
                connection.execute("SELECT 1")

    def test_crear_bd_closes_connection_after_migration_error(self):
        with closing(self._connect()) as connection:
            with patch.object(sqlite3, "connect", return_value=connection):
                with patch.object(gestor_bd, "aplicar_migraciones", side_effect=RuntimeError("migration failed")):
                    with self.assertRaisesRegex(RuntimeError, "migration failed"):
                        gestor_bd.crear_bd(str(self.database_path))
            with self.assertRaises(sqlite3.ProgrammingError):
                connection.execute("SELECT 1")

    def test_crear_bd_applies_version_one_to_empty_database(self):
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))

        with closing(self._connect()) as connection:
            tables = {
                row[0]
                for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                )
            }
            columns = {
                row[1]
                for row in connection.execute("PRAGMA table_info(propietarios)")
            }
            versions = connection.execute(
                "SELECT version FROM schema_migrations ORDER BY version"
            ).fetchall()
            concepts = connection.execute(
                "SELECT concept_key FROM regularization_concepts ORDER BY display_order"
            ).fetchall()

        self.assertTrue(EXPECTED_TABLES.issubset(tables))
        self.assertIn("email", columns)
        self.assertEqual(list(range(1, db_migrations.CURRENT_SCHEMA_VERSION + 1)), [row[0] for row in versions])
        self.assertEqual(
            [
                "acs_fixed",
                "acs_variable",
                "heating_fixed",
                "heating_variable",
                "extraordinary_expense",
                "adjustment",
                "credit",
                "other",
            ],
            [row[0] for row in concepts],
        )

    def test_migration_fourteen_adds_detection_cache_evidence_and_eligibility(self):
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))

        with closing(self._connect()) as connection:
            versions = [
                row[0]
                for row in connection.execute(
                    "SELECT version FROM schema_migrations ORDER BY version"
                )
            ]
            tables = {
                row[0]
                for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                )
            }
            document_columns = {
                row[1]
                for row in connection.execute(
                    "PRAGMA table_info(source_documents)"
                )
            }

        self.assertEqual(list(range(1, db_migrations.CURRENT_SCHEMA_VERSION + 1)), versions)
        self.assertTrue(
            {"document_text_cache", "source_field_evidence"}.issubset(tables)
        )
        self.assertTrue(
            {
                "provider_key",
                "analysis_version",
                "eligibility_status",
                "eligibility_reason",
            }.issubset(document_columns)
        )

    def test_migration_is_idempotent_for_current_database(self):
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))
            gestor_bd.crear_bd(str(self.database_path))

        with closing(self._connect()) as connection:
            versions = connection.execute(
                "SELECT version FROM schema_migrations ORDER BY version"
            ).fetchall()
            concept_count = connection.execute(
                "SELECT COUNT(*) FROM regularization_concepts"
            ).fetchone()[0]

        self.assertEqual(list(range(1, db_migrations.CURRENT_SCHEMA_VERSION + 1)), [row[0] for row in versions])
        self.assertEqual(8, concept_count)

    def test_migration_nine_creates_an_immutable_case_history(self):
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))

        with closing(self._connect()) as connection:
            tables = {
                row[0] for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                )
            }
            columns = {
                row[1] for row in connection.execute(
                    "PRAGMA table_info(case_history_events)"
                )
            }
            triggers = {
                row[0] for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='trigger'"
                )
            }

        self.assertIn("case_history_events", tables)
        self.assertTrue({"id_case", "id_document", "event_type", "details_json", "created_at"}.issubset(columns))
        self.assertTrue({
            "history_source_registered",
            "history_source_status_changed",
            "history_manual_correction",
            "history_case_status_changed",
        }.issubset(triggers))

    def test_migration_ten_keeps_closed_issue_history_but_rejects_duplicate_open_issue(self):
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))

        with closing(self._connect()) as connection:
            connection.execute("INSERT INTO comunidades(codigo,nombre) VALUES ('M10','Migración diez')")
            connection.execute(
                """INSERT INTO regularization_cases
                   (id_comunidad,nombre,fecha_inicio,fecha_fin,estado)
                   VALUES (1,'Caso','2026-01-01','2026-01-31','under_review')"""
            )
            connection.execute(
                """INSERT INTO source_documents
                   (id_case,original_name,archived_path,sha256,document_kind,status)
                   VALUES (1,'lecturas.xls','archivo/lecturas.xls','m10-source','reading','under_review')"""
            )
            values = (1, 1, "MISSING_REQUIRED_FIELD", "fecha_fin", "Falta fecha final")
            connection.execute(
                """INSERT INTO review_issues
                   (id_case,id_document,code,field_name,message,status,origin)
                   VALUES (?,?,?,?,?,'resolved','automatic')""",
                values,
            )
            connection.execute(
                """INSERT INTO review_issues
                   (id_case,id_document,code,field_name,message,status,origin)
                   VALUES (?,?,?,?,?,'resolved','automatic')""",
                values,
            )
            connection.execute(
                """INSERT INTO review_issues
                   (id_case,id_document,code,field_name,message,status,origin)
                   VALUES (?,?,?,?,?,'open','automatic')""",
                values,
            )
            with self.assertRaises(sqlite3.IntegrityError):
                connection.execute(
                    """INSERT INTO review_issues
                       (id_case,id_document,code,field_name,message,status,origin)
                       VALUES (?,?,?,?,?,'open','automatic')""",
                    values,
                )

    def test_migration_ten_creates_reading_observations_with_source_and_effective_links(self):
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))

        with closing(self._connect()) as connection:
            columns = {
                row[1] for row in connection.execute("PRAGMA table_info(reading_observations)")
            }
            self.assertTrue({
                "id_propietario", "tipo", "fecha_lectura", "observed_value",
                "source_path", "id_document", "status", "effective_reading_id",
            }.issubset(columns))

    def test_migration_nine_backfills_source_history_for_existing_periods(self):
        import db_migrations

        with closing(self._connect()) as connection:
            for statement in gestor_bd.TABLAS:
                connection.execute(statement)
            connection.execute(
                "CREATE TABLE schema_migrations(version INTEGER PRIMARY KEY, applied_at TEXT)"
            )
            connection.commit()
            for version in range(1, 9):
                db_migrations.MIGRATIONS[version](connection)
            connection.execute("INSERT INTO comunidades(codigo,nombre) VALUES ('HIS','Histórica')")
            connection.execute(
                "INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin) VALUES (1,'2024','2024-01-01','2024-12-31')"
            )
            connection.execute(
                """INSERT INTO regularization_cases(id_comunidad,id_periodo,nombre,fecha_inicio,fecha_fin,estado)
                   VALUES (1,1,'2024','2024-01-01','2024-12-31','ready_for_calculation')"""
            )
            connection.execute(
                """INSERT INTO source_documents(id_case,original_name,archived_path,sha256,document_kind,status)
                   VALUES (1,'factura.pdf','archivo/factura.pdf','hash-historico','invoice','validated')"""
            )
            connection.commit()

            db_migrations.MIGRATIONS[9](connection)
            events = connection.execute(
                "SELECT event_type, details_json FROM case_history_events WHERE id_case=1"
            ).fetchall()

        self.assertEqual(1, len(events))
        self.assertEqual("source_registered", events[0][0])
        self.assertIn("factura.pdf", events[0][1])

    def test_migration_two_creates_case_and_review_tables(self):
        with closing(self._connect()) as connection:
            for statement in gestor_bd.TABLAS:
                connection.execute(statement)
            connection.commit()
            version = gestor_bd.aplicar_migraciones(connection)
            tables = {
                row[0]
                for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                )
            }
            columns = {
                row[1]
                for row in connection.execute("PRAGMA table_info(review_issues)")
            }
            document_columns = {
                row[1]
                for row in connection.execute("PRAGMA table_info(source_documents)")
            }
            candidate_columns = {
                row[1]
                for row in connection.execute("PRAGMA table_info(extraction_candidates)")
            }
            issue_columns = {
                row[1]
                for row in connection.execute("PRAGMA table_info(review_issues)")
            }
            indexes = {
                row[0]
                for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='index'"
                )
            }

        self.assertEqual(version, db_migrations.CURRENT_SCHEMA_VERSION)
        self.assertTrue({
            "regularization_cases", "source_documents", "extraction_candidates",
            "review_issues", "manual_corrections",
        }.issubset(tables))
        self.assertTrue({"id_case", "id_document", "field_name", "status"}.issubset(columns))
        self.assertIn("classification_confidence", document_columns)
        self.assertIn("source_context", candidate_columns)
        self.assertIn("origin", issue_columns)
        self.assertTrue({
            "idx_cases_community",
            "idx_documents_case",
            "idx_issues_case_open",
        }.issubset(indexes))

    def test_migration_two_is_idempotent(self):
        with closing(self._connect()) as connection:
            for statement in gestor_bd.TABLAS:
                connection.execute(statement)
            connection.commit()
            self.assertEqual(db_migrations.CURRENT_SCHEMA_VERSION, gestor_bd.aplicar_migraciones(connection))
            self.assertEqual(db_migrations.CURRENT_SCHEMA_VERSION, gestor_bd.aplicar_migraciones(connection))
            versions = connection.execute(
                "SELECT version FROM schema_migrations ORDER BY version"
            ).fetchall()

        self.assertEqual(list(range(1, db_migrations.CURRENT_SCHEMA_VERSION + 1)), [row[0] for row in versions])

    def test_migration_three_links_cases_and_creates_export_audit_tables(self):
        with closing(self._connect()) as connection:
            for statement in gestor_bd.TABLAS:
                connection.execute(statement)
            connection.commit()

            version = gestor_bd.aplicar_migraciones(connection)
            tables = {
                row[0]
                for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                )
            }
            case_columns = {
                row[1]
                for row in connection.execute(
                    "PRAGMA table_info(regularization_cases)"
                )
            }
            indexes = {
                row[0]
                for row in connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='index'"
                )
            }

        self.assertEqual(db_migrations.CURRENT_SCHEMA_VERSION, version)
        self.assertTrue({
            "invoice_components",
            "period_parameters",
            "excel_template_profiles",
            "excel_export_runs",
            "letter_generation_runs",
            "generated_letters",
        }.issubset(tables))
        self.assertIn("id_periodo", case_columns)
        self.assertIn("idx_case_period", indexes)

    def test_migration_five_records_explicit_estimation_approval(self):
        with closing(self._connect()) as connection:
            for statement in gestor_bd.TABLAS:
                connection.execute(statement)
            connection.commit()
            gestor_bd.aplicar_migraciones(connection)
            columns = {
                row[1] for row in connection.execute("PRAGMA table_info(lecturas_vecino)")
            }

        self.assertTrue({"approved_by", "approved_at"}.issubset(columns))

    def test_failed_migration_rolls_back_every_statement(self):
        with closing(self._connect()) as connection:
            for statement in gestor_bd.TABLAS:
                connection.execute(statement)
            connection.commit()

            def broken_migration(target):
                target.execute("CREATE TABLE partial_change (id INTEGER)")
                target.execute("THIS IS NOT VALID SQL")

            with patch("db_migrations.MIGRATIONS", {1: broken_migration}):
                with self.assertRaises(sqlite3.OperationalError):
                    gestor_bd.aplicar_migraciones(connection)

            partial = connection.execute(
                "SELECT name FROM sqlite_master WHERE name='partial_change'"
            ).fetchone()
            version_table = connection.execute(
                "SELECT name FROM sqlite_master WHERE name='schema_migrations'"
            ).fetchone()

        self.assertIsNone(partial)
        self.assertIsNone(version_table)


if __name__ == "__main__":
    unittest.main()
