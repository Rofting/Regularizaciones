import json
import hashlib
import sqlite3
import shutil
import sys
import tempfile
import unittest
from unittest import mock
from copy import copy
from contextlib import redirect_stdout
from datetime import date, timedelta
from io import StringIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import PatternFill


PROJECT_ROOT = Path(__file__).resolve().parents[1]
CORE_DIR = PROJECT_ROOT / "core"
if str(CORE_DIR) not in sys.path:
    sys.path.insert(0, str(CORE_DIR))

import excel_generator
import gestor_bd
import office_recalculation
import fixed_costs
import case_readiness
from excel_export_service import (
    ExportBlockedError, _case_context, _expected_totals, _input_hash, _profile_for_community,
    _is_winter, _season_boundary, _validate_normalized_inputs,
    generate_official_excel,
)
from excel_validation import WorkbookValidationError, validate_workbook, workbook_fingerprint
from office_recalculation import (
    DeterministicRecalculator,
    LibreOfficeRecalculator,
    RecalculationError,
)


PROFILE_DATA = {
    "key": "658_acs_v1",
    "version": "1",
    "community_code": "658",
    "template_relative_path": "plantillas/comunidades/658/658_acs_v1.xlsx",
    "active_modules": ["GAS", "ELECTRICIDAD", "AGUA", "OTROS_GASTOS", "ACS"],
    "required_sheets": [
        "DATOS", "GAS", "ELECTRICIDAD", "AGUA", "OTROS GASTOS",
        "LECTURAS ACS M3", "ANALISIS",
    ],
    "required_formula_cells": [["ANALISIS", "H23"]],
    "concepts": [
        {
            "key": "acs_fixed", "allocation_method": "equal",
            "actual_source": "period_parameters.acs_fixed_actual",
            "billed_source": "period_parameters.acs_fixed_billed", "required": True,
        },
        {
            "key": "acs_variable", "allocation_method": "consumption",
            "actual_source": "period_parameters.acs_variable_actual",
            "billed_source": "period_parameters.acs_variable_billed", "required": True,
        },
        {
            "key": "extraordinary_expense", "allocation_method": "coefficient",
            "actual_source": "period_parameters.extraordinary_expense_actual",
            "billed_source": None, "required": False,
        },
    ],
    "workbook_layout": {
        "metadata_cells": {
            "community_name": ["DATOS", "A1"],
            "period_label": ["DATOS", "A3"],
            "owner_count": ["DATOS", "D4"],
            "meter_period_label": ["LECTURAS ACS M3", "P6"],
            "meter_period_days": ["LECTURAS ACS M3", "P7"],
        },
        "tables": {
            "GAS": {
                "sheet": "GAS", "start_row": 10, "end_row": 30,
                "input_columns": {
                    "invoice_date": "B", "end_date": "D", "consumption": "J",
                    "fixed": "K", "variable": "L", "provider": "O",
                },
                "derived_columns": {"total": "M"},
            },
            "ELECTRICIDAD": {
                "sheet": "ELECTRICIDAD", "start_row": 10, "end_row": 21,
                "input_columns": {
                    "invoice_date": "B", "start_date": "C", "end_date": "D",
                    "consumption": "E", "fixed": "F", "variable": "G",
                    "provider": "J",
                },
                "derived_columns": {"total": "H"},
            },
            "AGUA": {
                "sheet": "AGUA", "start_row": 10, "end_row": 21,
                "input_columns": {
                    "invoice_date": "B", "end_date": "D", "start_date": "F", "consumption": "I",
                    "variable": "T", "fixed": "U",
                },
                "derived_columns": {"total": "R"},
                "period_span_days_cell": "D23",
            },
            "OTROS_GASTOS": {
                "sheet": "OTROS GASTOS", "start_row": 13, "end_row": 23,
                "columns": {"date": "D", "description": "E", "amount": "F"},
            },
            "ACS": {
                "sheet": "LECTURAS ACS M3", "start_row": 8, "end_row": 25,
                "input_columns": {
                    "charge_date": "B", "final_date": "C", "final": "D",
                    "initial_date": "E", "initial": "F", "variable_fee": "H",
                    "fixed_fee": "I",
                },
                "derived_columns": {
                    "consumption": "G", "total": "J", "variable_unit": "L",
                    "fixed_unit": "M",
                },
            },
        },
        "parameter_cells": {
            "acs_fixed_actual": ["ANALISIS", "H64"],
            "acs_variable_actual": ["ANALISIS", "J64"],
            "acs_fixed_billed": ["ANALISIS", "H66"],
            "acs_variable_billed": ["ANALISIS", "J66"],
        },
        "total_checks": {
            "invoice_total:GAS": ["GAS", "M10:M30"],
            "invoice_component:GAS:fixed": ["GAS", "K10:K30"],
            "invoice_component:GAS:variable": ["GAS", "L10:L30"],
            "invoice_total:ELECTRICIDAD": ["ELECTRICIDAD", "H10:H21"],
            "invoice_component:ELECTRICIDAD:fixed": ["ELECTRICIDAD", "F10:F21"],
            "invoice_component:ELECTRICIDAD:variable": ["ELECTRICIDAD", "G10:G21"],
            "invoice_total:AGUA": ["AGUA", "R10:R21"],
            "invoice_component:AGUA:fixed": ["AGUA", "U10:U21"],
            "invoice_component:AGUA:variable": ["AGUA", "T10:T21"],
            "parameter:extraordinary_expense_actual": ["OTROS GASTOS", "F13:F23"],
            "reading_total:ACS": ["LECTURAS ACS M3", "G8:G25"],
            "parameter:acs_fixed_actual": ["ANALISIS", "H64"],
            "parameter:acs_variable_actual": ["ANALISIS", "J64"],
            "parameter:acs_fixed_billed": ["ANALISIS", "H66"],
            "parameter:acs_variable_billed": ["ANALISIS", "J66"],
        },
    },
}


def _make_template(path: Path) -> Path:
    workbook = Workbook()
    workbook.active.title = "DATOS"
    for sheet_name in PROFILE_DATA["required_sheets"][1:]:
        workbook.create_sheet(sheet_name)
    for sheet in workbook.worksheets:
        sheet.print_area = "A1:X40"
        sheet.freeze_panes = "B8"
        sheet.row_dimensions[2].height = 27
        sheet.column_dimensions["A"].width = 19
    workbook["GAS"].merge_cells("A2:C2")
    workbook["GAS"]["A2"] = "Diseño saneado"
    workbook["ANALISIS"]["H23"] = "=SUM(H1:H22)"
    workbook["ANALISIS"]["B2"] = "NO TOCAR"
    workbook["ANALISIS"]["B2"].fill = PatternFill("solid", fgColor="D9EAF7")
    workbook["GAS"]["M10"] = "=K10+L10"
    workbook["GAS"]["M11"] = "=K11+L11"
    workbook["GAS"]["M31"] = "=SUM(M10:M30)"
    workbook["ELECTRICIDAD"]["H10"] = "=F10+G10"
    workbook["ELECTRICIDAD"]["H23"] = "=SUM(H10:H21)"
    workbook["AGUA"]["R10"] = "=T10+U10"
    workbook["AGUA"]["R23"] = "=SUM(R10:R21)"
    workbook["AGUA"]["D23"] = "=D21-F10"
    workbook["LECTURAS ACS M3"]["P6"] = "1-agosto-2025 a 31-Julio-2026"
    workbook["LECTURAS ACS M3"]["P7"] = "=C25-E10"
    workbook["LECTURAS ACS M3"]["G8"] = "=D8-F8"
    workbook["LECTURAS ACS M3"]["J8"] = "=SUM(H8:I8)"
    workbook["LECTURAS ACS M3"]["L8"] = "=H8/G8"
    workbook["LECTURAS ACS M3"]["J9"] = "=SUM(H9:I9)"
    workbook["LECTURAS ACS M3"]["M9"] = "=I9/'DATOS'!$D$4"
    workbook["LECTURAS ACS M3"]["G15"] = 999
    workbook["LECTURAS ACS M3"]["J15"] = "=SUM(H15:I15)"
    workbook["LECTURAS ACS M3"]["L15"] = 999
    workbook["LECTURAS ACS M3"]["M15"] = 999
    for column in ("G", "H", "I", "J"):
        workbook["LECTURAS ACS M3"][f"{column}27"] = f"=SUM({column}8:{column}25)"
    for sheet_name, columns, first, last in (
        ("GAS", ("B", "D"), 10, 30),
        ("ELECTRICIDAD", ("B", "C", "D"), 10, 21),
        ("AGUA", ("B", "D", "F"), 10, 21),
        ("OTROS GASTOS", ("D",), 13, 23),
        ("LECTURAS ACS M3", ("B", "C", "E"), 8, 25),
    ):
        for column in columns:
            for row in range(first, last + 1):
                workbook[sheet_name][f"{column}{row}"].number_format = "DD/MM/YYYY"
    chart = BarChart()
    chart.add_data(Reference(workbook["GAS"], min_col=11, min_row=10, max_row=11))
    workbook["GAS"].add_chart(chart, "P2")
    workbook["GAS"]["P5"] = "CELDA AJENA"
    workbook.save(path)
    with ZipFile(path, "a", ZIP_DEFLATED) as archive:
        archive.writestr("customXml/item1.xml", b"<audit>preservar</audit>")
    return path


class ExcelExportServiceTest(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.root = Path(self.directory.name).resolve()
        self.project_root = self.root / "proyecto"
        config_dir = self.project_root / "config" / "excel_profiles"
        template_dir = self.project_root / "plantillas" / "comunidades" / "658"
        config_dir.mkdir(parents=True)
        template_dir.mkdir(parents=True)
        (config_dir / "658_acs_v1.json").write_text(
            json.dumps(PROFILE_DATA), encoding="utf-8"
        )
        self.template = _make_template(template_dir / "658_acs_v1.xlsx")
        self.output_root = self.root / "salidas"
        self.database_path = self.root / "gestion.db"
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database_path))
        self.connection = sqlite3.connect(self.database_path)
        self.connection.row_factory = sqlite3.Row
        self.connection.execute("PRAGMA foreign_keys = ON")
        self.community_id = gestor_bd.obtener_o_crear_comunidad(
            self.connection, "658", "Comunidad sintética 658"
        )
        case_cursor = self.connection.execute(
            """INSERT INTO regularization_cases
               (id_comunidad,nombre,fecha_inicio,fecha_fin,estado)
               VALUES (?,?,?,?,?)""",
            (self.community_id, "2025-2026", "2025-09-01", "2026-08-31",
             "ready_for_calculation"),
        )
        self.case_id = int(case_cursor.lastrowid)
        period_cursor = self.connection.execute(
            """INSERT INTO periodos
               (id_comunidad,nombre,fecha_inicio,fecha_fin,estado)
               VALUES (?,?,?,?,?)""",
            (self.community_id, "2025-2026", "2025-09-01", "2026-08-31", "abierto"),
        )
        self.period_id = int(period_cursor.lastrowid)
        self.connection.execute(
            "UPDATE regularization_cases SET id_periodo=? WHERE id_case=?",
            (self.period_id, self.case_id),
        )
        self._insert_normalized_inputs()
        self.connection.commit()

    def tearDown(self):
        self.connection.close()
        self.directory.cleanup()

    @property
    def official_output(self) -> Path:
        return self.output_root / "Excels_Maestros" / "Comunidad_658.xlsx"

    def _insert_normalized_inputs(self):
        invoices = [
            ("GAS", "Gas sintético", "G-1", "2025-10-05", "2025-09-01",
             "2025-09-30", 30, 110.0, "kWh", 20.0, 80.0, 100.0),
            ("ELECTRICIDAD", "Luz sintética", "E-1", "2025-10-08", "2025-09-01",
             "2025-09-30", 30, 250.0, "kWh", 25.0, 75.0, 100.0),
            ("AGUA", "Agua sintética", "A-1", "2025-10-09", "2025-09-01",
             "2025-09-30", 30, 15.0, "m3", 20.0, 40.0, 60.0),
        ]
        for row in invoices:
            cursor = self.connection.execute(
                """INSERT INTO facturas
                   (id_comunidad,id_periodo,tipo_suministro,proveedor,
                    cups_o_referencia,num_factura,fecha_factura,fecha_inicio,
                    fecha_fin,dias_facturados,consumo_total,unidad_consumo,
                    termino_fijo,termino_variable,importe_total)
                   VALUES (?,?,?,?,'SINTETICO',?,?,?,?,?,?,?,?,?,?)""",
                (self.community_id, self.period_id, *row),
            )
            for key, amount in (("fixed", row[-3]), ("variable", row[-2]), ("total", row[-1])):
                self.connection.execute(
                    """INSERT INTO invoice_components
                       (id_factura,component_key,amount,unit,source_sheet,source_cell)
                       VALUES (?,?,?,?,?,?)""",
                    (cursor.lastrowid, key, amount, "EUR", row[0], "A1"),
                )
        parameters = {
            "acs_fixed_actual": 78.0,
            "acs_variable_actual": 182.0,
            "acs_fixed_billed": 112.0,
            "acs_variable_billed": 168.0,
            "extraordinary_expense_actual": 120.0,
        }
        for key, amount in parameters.items():
            self.connection.execute(
                """INSERT INTO period_parameters
                   (id_comunidad,id_periodo,parameter_key,numeric_value,unit,
                    source_sheet,source_cell) VALUES (?,?,?,?,?,?,?)""",
                (self.community_id, self.period_id, key, amount, "EUR", "ANALISIS", "A1"),
            )
        for code, name, coefficient, first, last in (
            ("P1-A", "Persona Uno", 50.0, 100.0, 125.0),
            ("P1-B", "Persona Dos", 50.0, 200.0, 215.0),
        ):
            owner = self.connection.execute(
                """INSERT INTO propietarios
                   (id_comunidad,codigo_vivienda,nombre_propietario,coeficiente,activo)
                   VALUES (?,?,?,?,1)""",
                (self.community_id, code, name, coefficient),
            )
            self.connection.executemany(
                """INSERT INTO lecturas_vecino
                   (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,
                    estado,fuente) VALUES (?,?, 'ACS', ?, ?, 'real', 'sintetico')""",
                [
                    (owner.lastrowid, self.period_id, "2025-09-01", first),
                    (owner.lastrowid, self.period_id, "2026-08-31", last),
                ],
            )

    def _expected_totals(self):
        return {
            "invoice_total:GAS": 10_000,
            "invoice_component:GAS:fixed": 2_000,
            "invoice_component:GAS:variable": 8_000,
            "invoice_total:ELECTRICIDAD": 10_000,
            "invoice_component:ELECTRICIDAD:fixed": 2_500,
            "invoice_component:ELECTRICIDAD:variable": 7_500,
            "invoice_total:AGUA": 6_000,
            "invoice_component:AGUA:fixed": 2_000,
            "invoice_component:AGUA:variable": 4_000,
            "parameter:extraordinary_expense_actual": 12_000,
            "reading_total:ACS": 4_000,
            "parameter:acs_fixed_actual": 7_800,
            "parameter:acs_variable_actual": 18_200,
            "parameter:acs_fixed_billed": 11_200,
            "parameter:acs_variable_billed": 16_800,
        }

    def test_actual_cost_parameters_are_outputs_not_stale_validation_inputs(self):
        from excel_profiles import load_profile

        case = _case_context(self.connection, self.case_id)
        expected = _expected_totals(
            self.connection,
            case,
            load_profile("658_acs_v1", self.project_root),
        )

        self.assertNotIn("parameter:acs_fixed_actual", expected)
        self.assertNotIn("parameter:acs_variable_actual", expected)
        self.assertEqual(11_200, expected["parameter:acs_fixed_billed"])
        self.assertEqual(16_800, expected["parameter:acs_variable_billed"])

    def test_export_writes_typed_data_preserves_template_and_reports_progress(self):
        stages = []
        result = generate_official_excel(
            self.connection,
            id_case=self.case_id,
            project_root=self.project_root,
            output_root=self.output_root,
            progress=lambda stage, payload: stages.append(stage),
            recalculator=DeterministicRecalculator(),
        )

        self.assertEqual(self.official_output, result.output_path)
        self.assertIsNone(result.backup_path)
        self.assertEqual("validated", result.stage)
        self.assertEqual(
            "validated",
            self.connection.execute(
                "SELECT status FROM excel_export_runs WHERE id_export_run=?",
                (result.id_export_run,),
            ).fetchone()[0],
        )
        self.assertEqual(
            ["validate_case", "coherence", "prepare_template", "write_gas",
             "write_electricidad", "write_agua", "write_otros_gastos",
             "write_acs", "recalculate", "reconcile", "parameters", "publish"],
            stages,
        )
        workbook = load_workbook(result.output_path, data_only=False)
        self.assertIsInstance(workbook["GAS"]["B10"].value, date)
        self.assertEqual(20, workbook["GAS"]["K10"].value)
        self.assertEqual(80, workbook["GAS"]["L10"].value)
        self.assertEqual("=K10+L10", workbook["GAS"]["M10"].value)
        self.assertEqual("=SUM(M10:M30)", workbook["GAS"]["M31"].value)
        self.assertIsNone(workbook["GAS"]["B32"].value)
        self.assertEqual("=SUM(H1:H22)", workbook["ANALISIS"]["H23"].value)
        self.assertIsInstance(workbook["LECTURAS ACS M3"]["B8"].value, date)
        self.assertIsNone(workbook["LECTURAS ACS M3"]["A8"].value)
        self.assertEqual("=D8-F8", workbook["LECTURAS ACS M3"]["G8"].value)
        # La hoja de lecturas es la de lo COBRADO (ANALISIS!H66/J66 la suman):
        # sin cuotas anotadas recibe los importes cobrados, no el coste real.
        self.assertEqual(168, workbook["LECTURAS ACS M3"]["H8"].value)
        self.assertEqual(112, workbook["LECTURAS ACS M3"]["I9"].value)
        self.assertEqual("=SUM(H8:I8)", workbook["LECTURAS ACS M3"]["J8"].value)
        self.assertEqual("=H8/G8", workbook["LECTURAS ACS M3"]["L8"].value)
        self.assertEqual("=I9/'DATOS'!$D$4", workbook["LECTURAS ACS M3"]["M9"].value)
        self.assertEqual("01/09/2025 a 31/08/2026", workbook["LECTURAS ACS M3"]["P6"].value)
        self.assertEqual(365, workbook["LECTURAS ACS M3"]["P7"].value)
        self.assertIn('COUNTIFS(F10:F21,">0",F10:F21', workbook["AGUA"]["D23"].value)
        self.assertIn('MAX(D10:D21)', workbook["AGUA"]["D23"].value)
        self.assertEqual("=SUM(G8:G25)", workbook["LECTURAS ACS M3"]["G27"].value)
        for column in ("G", "J", "L", "M"):
            self.assertIsNone(workbook["LECTURAS ACS M3"][f"{column}15"].value)
        self.assertEqual("NO TOCAR", workbook["ANALISIS"]["B2"].value)
        self.assertEqual("00D9EAF7", workbook["ANALISIS"]["B2"].fill.fgColor.rgb)
        self.assertEqual("'ANALISIS'!$A$1:$X$40", str(workbook["ANALISIS"].print_area))
        self.assertEqual("A2:C2", str(next(iter(workbook["GAS"].merged_cells.ranges))))
        self.assertEqual("B8", workbook["GAS"].freeze_panes)
        self.assertEqual(1, len(workbook["GAS"]._charts))
        workbook.close()
        with ZipFile(result.output_path) as archive:
            self.assertEqual(b"<audit>preservar</audit>", archive.read("customXml/item1.xml"))
            with ZipFile(self.template) as template_archive:
                self.assertEqual(
                    template_archive.read("xl/styles.xml"), archive.read("xl/styles.xml")
                )

    def test_legacy_electricity_days_include_overlapping_invoices(self):
        from openpyxl import Workbook
        from excel_writer import _escribir_fila_suma_elec

        book = Workbook()
        try:
            sheet = book.active
            sheet["D12"].number_format = "dd/mm/yyyy"
            _escribir_fila_suma_elec(sheet, 12, 10, 11)
            self.assertIn('COUNTIFS(C10:C11,">0",C10:C11', sheet["D12"].value)
            self.assertIn('MAX(D10:D11)', sheet["D12"].value)
            self.assertEqual("0", sheet["D12"].number_format)
        finally:
            book.close()

    def test_custom_period_cell_and_existing_date_formats_are_preserved(self):
        from types import SimpleNamespace
        from openpyxl import Workbook
        from excel_profiles import prepare_invoice_template

        book = Workbook()
        try:
            sheet = book.active
            sheet.title = "AGUA"
            sheet["D23"] = "=SUM(I10:I20)"
            sheet["D10"].number_format = "yyyy-mm-dd"
            table = {"sheet": "AGUA", "start_row": 10, "end_row": 20,
                     "input_columns": {"start_date": "F", "end_date": "D"}}
            profile = SimpleNamespace(key="comunidad", active_modules=("AGUA",), workbook_layout={
                "tables": {"AGUA": table}, "bootstrap_template": {"state": "fresh_onboarding"},
            })
            prepare_invoice_template(book, profile)
            self.assertEqual("=SUM(I10:I20)", sheet["D23"].value)
            self.assertEqual("yyyy-mm-dd", sheet["D10"].number_format)
            self.assertEqual("dd/mm/yyyy", sheet["F10"].number_format)
        finally:
            book.close()

    def test_derived_invoice_total_preserves_one_cent_difference(self):
        from openpyxl import Workbook
        from excel_export_service import _write_derived_formula

        book = Workbook()
        try:
            sheet = book.active
            sheet["A1"], sheet["B1"] = 5.00, 4.99
            columns = {"fixed": "A", "variable": "B", "total": "C"}
            _write_derived_formula(sheet, 1, columns, 10.00)
            self.assertEqual(10.00, sheet["C1"].value)
            sheet["B1"] = 5.00
            _write_derived_formula(sheet, 1, columns, 10.00)
            self.assertEqual("=A1+B1", sheet["C1"].value)
        finally:
            book.close()

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice no está instalado")
    def test_real_libreoffice_export_preserves_design_and_formula_results(self):
        from excel_profiles import load_profile

        workbook = load_workbook(self.template)
        workbook["OTROS GASTOS"]["A6"] = "LECTURAS CONTADORES ACS"
        workbook["OTROS GASTOS"]["B6"] = "121*2+125,24*6"
        workbook["OTROS GASTOS"]["C6"] = 993.44
        workbook.save(self.template)
        workbook.close()
        fixed_costs.save_fixed_costs(self.connection, self.community_id, self.period_id,
                                   {"fixed_cost_meter_reading_acs": ""})

        result = generate_official_excel(
            self.connection,
            id_case=self.case_id,
            project_root=self.project_root,
            output_root=self.output_root,
        )
        profile = load_profile("658_acs_v1", self.project_root)
        self.assertEqual(
            workbook_fingerprint(self.template, profile),
            workbook_fingerprint(result.output_path, profile),
        )
        workbook = load_workbook(result.output_path, data_only=True)
        try:
            self.assertEqual(100, workbook["GAS"]["M10"].value)
            self.assertEqual(100, workbook["GAS"]["M31"].value)
            self.assertEqual(0, workbook["OTROS GASTOS"]["C6"].value)
        finally:
            workbook.close()

    def test_restoring_formula_cache_closes_archives_before_replacing_workbook(self):
        original = self.root / "original.xlsx"
        calculated = self.root / "calculated.xlsx"
        workbook = Workbook()
        workbook.active["A1"] = "=1+1"
        workbook.save(original)
        workbook.close()
        with ZipFile(original) as source, ZipFile(calculated, "w") as target:
            for part in source.infolist():
                contents = source.read(part.filename)
                if part.filename == "xl/worksheets/sheet1.xml":
                    contents = contents.replace(b"<v></v>", b"<v>2</v>")
                target.writestr(part, contents)

        archives = []
        real_replace = office_recalculation.os.replace

        def tracked_archive(*args, **kwargs):
            archive = ZipFile(*args, **kwargs)
            archives.append(archive)
            return archive

        def replace_when_closed(source, destination):
            self.assertTrue(archives)
            self.assertTrue(all(archive.fp is None for archive in archives))
            return real_replace(source, destination)

        with mock.patch("office_recalculation.ZipFile", side_effect=tracked_archive), \
             mock.patch("office_recalculation.os.replace", side_effect=replace_when_closed):
            office_recalculation.restore_design_with_calculated_values(original, calculated)

        for data_only, expected in ((False, "=1+1"), (True, 2)):
            restored = load_workbook(calculated, data_only=data_only)
            try:
                self.assertEqual(expected, restored.active["A1"].value)
            finally:
                restored.close()
        self.assertFalse(original.with_name(original.name + ".cached").exists())

    def test_inherited_fixed_cost_blocks_export_until_explicitly_cleared(self):
        workbook = load_workbook(self.template)
        workbook["OTROS GASTOS"]["A6"] = "LECTURAS CONTADORES ACS"
        workbook["OTROS GASTOS"]["B6"] = 993.44
        workbook["OTROS GASTOS"]["C6"] = 993.44
        workbook.save(self.template)
        workbook.close()
        before = self.template.read_bytes()
        with self.assertRaisesRegex(ExportBlockedError, "OTROS GASTOS!B6"):
            generate_official_excel(
                self.connection, id_case=self.case_id, project_root=self.project_root,
                output_root=self.output_root, recalculator=DeterministicRecalculator(),
            )
        self.assertFalse(self.official_output.exists())
        self.assertEqual(0, self.connection.execute("SELECT COUNT(*) FROM excel_export_runs").fetchone()[0])
        fixed_costs.save_fixed_costs(self.connection, self.community_id, self.period_id,
                                   {"fixed_cost_meter_reading_acs": ""})
        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator(),
        )
        exported = load_workbook(result.output_path)
        try:
            self.assertEqual(0, exported["OTROS GASTOS"]["B6"].value)
            self.assertEqual("=B6*12", exported["OTROS GASTOS"]["C6"].value)
        finally:
            exported.close()
        self.assertEqual(before, self.template.read_bytes())

    def test_readiness_points_to_fixed_costs_for_an_old_template(self):
        workbook = load_workbook(self.template)
        workbook["OTROS GASTOS"]["A6"] = "LECTURAS CONTADORES ACS"
        workbook["OTROS GASTOS"]["B6"] = 993.44
        workbook.save(self.template)
        workbook.close()
        report = case_readiness.evaluate_case_readiness(self.connection, self.case_id, self.project_root)
        blockers = [b for b in report.blockers if b.code == "UNCONFIRMED_FIXED_COSTS"]
        self.assertEqual(1, len(blockers))
        self.assertEqual("review_fixed_costs", blockers[0].action)
        fixed_costs.save_fixed_costs(self.connection, self.community_id, self.period_id,
                                   {"fixed_cost_meter_reading_acs": "993,44"})
        report = case_readiness.evaluate_case_readiness(self.connection, self.case_id, self.project_root)
        self.assertNotIn("UNCONFIRMED_FIXED_COSTS", [b.code for b in report.blockers])

    def test_annual_cell_of_an_unrecognized_row_still_has_fingerprint_protection(self):
        from excel_profiles import load_profile
        profile = load_profile("658_acs_v1", self.project_root)
        before = workbook_fingerprint(self.template, profile)
        workbook = load_workbook(self.template)
        workbook["OTROS GASTOS"]["C6"] = 993.44
        workbook.save(self.template)
        workbook.close()
        self.assertNotEqual(before, workbook_fingerprint(self.template, profile))

    def test_unreadable_template_cannot_be_treated_as_free_of_inherited_costs(self):
        self.template.write_bytes(b"libro danado")
        report = case_readiness.evaluate_case_readiness(self.connection, self.case_id, self.project_root)
        self.assertIn("UNREADABLE_TEMPLATE", [b.code for b in report.blockers])
        with self.assertRaises(fixed_costs.TemplateCostReviewError):
            generate_official_excel(
                self.connection, id_case=self.case_id, project_root=self.project_root,
                output_root=self.output_root, recalculator=DeterministicRecalculator(),
            )

    def test_export_uses_latest_reliable_reading_for_an_outdated_carry_forward(self):
        owner_id = self.connection.execute(
            "SELECT id_propietario FROM propietarios WHERE codigo_vivienda='P1-A'"
        ).fetchone()[0]
        self.connection.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente)
               VALUES (?,?,'ACS','2026-03-31',130,'real','lectura intermedia')""",
            (owner_id, self.period_id),
        )
        self.connection.execute(
            """UPDATE lecturas_vecino
               SET valor_acumulado=100,estado='estimado',
                   metodo_estimacion='counter_reset_carry_forward'
               WHERE id_propietario=? AND id_periodo=? AND tipo='ACS'
                 AND fecha_lectura='2026-08-31'""",
            (owner_id, self.period_id),
        )
        self.connection.commit()

        result = generate_official_excel(
            self.connection,
            id_case=self.case_id,
            project_root=self.project_root,
            output_root=self.output_root,
            recalculator=DeterministicRecalculator(),
        )

        workbook = load_workbook(result.output_path, data_only=False)
        try:
            sheet = workbook["LECTURAS ACS M3"]
            self.assertEqual(345, sheet["D8"].value)
            self.assertEqual(300, sheet["F8"].value)
            self.assertEqual("=D8-F8", sheet["G8"].value)
        finally:
            workbook.close()

    def test_open_issue_blocks_export_without_replacing_predecessor(self):
        self.official_output.parent.mkdir(parents=True)
        self.official_output.write_bytes(b"SALIDA ANTERIOR")
        document = self.connection.execute(
            """INSERT INTO source_documents
               (id_case,original_name,archived_path,sha256,document_kind,status)
               VALUES (?,?,?,?,?,'under_review')""",
            (self.case_id, "dato.xlsx", "archivo/dato.xlsx", "a" * 64, "excel_master"),
        )
        self.connection.execute(
            """INSERT INTO review_issues
               (id_case,id_document,code,field_name,message,status)
               VALUES (?,?,?,?,?,'open')""",
            (self.case_id, document.lastrowid, "MISSING_DATA", "AGUA.total", "Falta dato"),
        )
        self.connection.commit()

        with self.assertRaisesRegex(ExportBlockedError, "incidencia"):
            generate_official_excel(
                self.connection, id_case=self.case_id,
                project_root=self.project_root, output_root=self.output_root,
                recalculator=DeterministicRecalculator(),
            )

        self.assertEqual(b"SALIDA ANTERIOR", self.official_output.read_bytes())

    def test_mismatched_invoice_components_block_official_output(self):
        self.connection.execute(
            """UPDATE invoice_components SET amount=10
               WHERE component_key='fixed' AND id_factura=(
                   SELECT id_factura FROM facturas WHERE tipo_suministro='AGUA'
               )"""
        )
        self.connection.commit()

        with self.assertRaisesRegex(ExportBlockedError, "componentes"):
            generate_official_excel(
                self.connection, id_case=self.case_id,
                project_root=self.project_root, output_root=self.output_root,
                recalculator=DeterministicRecalculator(),
            )

        self.assertFalse(self.official_output.exists())

    def test_supply_review_distinguishes_zero_from_unknown(self):
        from excel_export_service import supply_review
        def findings():
            return supply_review(self.connection, self.community_id, self.period_id)

        self.connection.execute("UPDATE facturas SET consumo_total=0,termino_variable=0,termino_fijo=importe_total")
        import case_coherence
        self.connection.commit()
        self.assertEqual(3, len(findings()))
        for item in case_coherence.supply_findings(self.connection, self.community_id, self.period_id):
            case_coherence.accept_supply(self.connection, self.community_id, item, "Cero comprobado en el original")
        self.assertEqual([], findings())
        self.connection.execute("UPDATE facturas SET consumo_total=NULL WHERE tipo_suministro='GAS'")
        self.connection.execute("UPDATE facturas SET termino_fijo=NULL WHERE tipo_suministro='AGUA'")
        self.assertIn("consumo válido", str(findings()))
        self.assertIn("término fijo", str(findings()))
        self.connection.execute("""INSERT INTO facturas
            (id_comunidad,id_periodo,tipo_suministro,consumo_total,unidad_consumo,importe_total)
            VALUES (?,?,'GAS',15,'m³',10)""", (self.community_id, self.period_id))
        self.assertIn("mezcla m³ y kWh", str(findings()))

    def test_invoice_without_optional_fixed_variable_breakdown_is_exportable(self):
        invoice_id = self.connection.execute(
            "SELECT id_factura FROM facturas WHERE tipo_suministro='GAS'"
        ).fetchone()[0]
        self.connection.execute(
            "DELETE FROM invoice_components WHERE id_factura=? AND component_key IN ('fixed','variable')",
            (invoice_id,),
        )
        self.connection.execute(
            "UPDATE facturas SET termino_fijo=NULL,termino_variable=NULL WHERE id_factura=?",
            (invoice_id,),
        )
        self.connection.commit()

        case = _case_context(self.connection, self.case_id)
        profile = _profile_for_community(
            self.connection, self.project_root, "658", self.community_id,
        )

        _validate_normalized_inputs(self.connection, case, profile)

    def test_formula_error_fails_auditable_run_without_replacing_predecessor(self):
        self.official_output.parent.mkdir(parents=True)
        self.official_output.write_bytes(b"SALIDA VALIDADA PREVIA")

        def corrupt_formula(path: Path):
            workbook = load_workbook(path)
            workbook["ANALISIS"]["H23"] = "#VALUE!"
            workbook.save(path)

        with self.assertRaisesRegex(WorkbookValidationError, "fórmula"):
            generate_official_excel(
                self.connection, id_case=self.case_id,
                project_root=self.project_root, output_root=self.output_root,
                recalculator=DeterministicRecalculator(after_recalculate=corrupt_formula),
            )

        self.assertEqual(b"SALIDA VALIDADA PREVIA", self.official_output.read_bytes())
        run = self.connection.execute(
            """SELECT status,error_message,diagnostic_path FROM excel_export_runs
               ORDER BY id_export_run DESC LIMIT 1"""
        ).fetchone()
        self.assertEqual("failed", run["status"])
        self.assertIn("fórmula", run["error_message"])
        self.assertTrue(Path(run["diagnostic_path"]).is_file())

    def test_second_success_backs_up_exact_preceding_workbook(self):
        first = generate_official_excel(
            self.connection, id_case=self.case_id,
            project_root=self.project_root, output_root=self.output_root,
            recalculator=DeterministicRecalculator(),
        )
        preceding = first.output_path.read_bytes()
        self.connection.execute(
            "UPDATE period_parameters SET numeric_value=79 WHERE parameter_key='acs_fixed_actual'"
        )
        self.connection.commit()

        second = generate_official_excel(
            self.connection, id_case=self.case_id,
            project_root=self.project_root, output_root=self.output_root,
            recalculator=DeterministicRecalculator(),
        )

        self.assertIsNotNone(second.backup_path)
        self.assertEqual(preceding, second.backup_path.read_bytes())
        self.assertNotEqual(preceding, second.output_path.read_bytes())

    def test_optional_extraordinary_expense_does_not_block_export(self):
        self.connection.execute(
            "DELETE FROM period_parameters WHERE parameter_key='extraordinary_expense_actual'"
        )
        self.connection.commit()

        result = generate_official_excel(
            self.connection,
            id_case=self.case_id,
            project_root=self.project_root,
            output_root=self.output_root,
            recalculator=DeterministicRecalculator(),
        )

        self.assertEqual("validated", result.stage)
        workbook = load_workbook(result.output_path, data_only=False)
        self.assertIsNone(workbook["OTROS GASTOS"]["F13"].value)
        workbook.close()

    def test_taxes_are_shared_between_fixed_and_variable_terms(self):
        from excel_export_service import invoice_components_with_taxes

        self.assertEqual((19.82, 194.22), invoice_components_with_taxes(15.42, 151.14, 214.04))
        self.assertEqual((-180.65, -1086.07), invoice_components_with_taxes(-180.65, -1086.07, -1266.72))
        self.assertEqual((0.0, 0.0), invoice_components_with_taxes(None, None, 99.0))
        self.connection.execute(
            """UPDATE facturas SET termino_fijo=15.42,termino_variable=151.14,importe_total=214.04
               WHERE tipo_suministro='ELECTRICIDAD'"""
        )
        for key, amount in (("fixed", 15.42), ("variable", 151.14), ("total", 214.04)):
            self.connection.execute(
                """UPDATE invoice_components SET amount=? WHERE component_key=? AND id_factura IN
                   (SELECT id_factura FROM facturas WHERE tipo_suministro='ELECTRICIDAD')""",
                (amount, key),
            )
        self.connection.commit()

        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator(),
        )

        self.assertEqual("validated", result.stage)
        workbook = load_workbook(result.output_path, data_only=False)
        try:
            sheet = workbook["ELECTRICIDAD"]
            self.assertEqual((19.82, 194.22), (sheet["F10"].value, sheet["G10"].value))
            self.assertEqual("=F10+G10", sheet["H10"].value)
        finally:
            workbook.close()

    def _register_fees(self, *consumptions):
        import cuotas_servicio

        cuotas_servicio.registrar_cuota(
            self.connection, community_id=self.community_id, period_id=self.period_id,
            servicio="ACS", concepto="fija", fecha="2025-10-01", importe="112",
        )
        for month, consumption in enumerate(consumptions, start=11):
            cuotas_servicio.registrar_cuota(
                self.connection, community_id=self.community_id, period_id=self.period_id,
                servicio="ACS", concepto="variable", fecha=f"2025-{month}-05", importe="84",
                consumo=consumption,
            )
        self.connection.commit()

    def test_liquidated_consumption_is_not_counted_twice(self):
        # Lecturas: (125-100) + (215-200) = 40 m³. La primera liquidación cobró 15.
        self._register_fees("15", None)

        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator(),
        )

        self.assertEqual("validated", result.stage)
        workbook = load_workbook(result.output_path, data_only=False)
        try:
            sheet = workbook["LECTURAS ACS M3"]
            consumos = [sheet[f"G{row}"].value for row in range(8, 26)
                        if isinstance(sheet[f"H{row}"].value, (int, float))]
            self.assertEqual([15.0, 25.0], consumos)
        finally:
            workbook.close()

    def test_liquidations_above_the_readings_show_both_different_figures(self):
        # La última va vacía: completarla saldría negativa (-10) y ocultaba el exceso.
        self._register_fees("50", None)

        with self.assertRaisesRegex(ExportBlockedError, "suman 50 m³ y las lecturas de los contadores 40 m³"):
            generate_official_excel(
                self.connection, id_case=self.case_id, project_root=self.project_root,
                output_root=self.output_root, recalculator=DeterministicRecalculator(),
            )

    def test_unit_price_covers_the_settlements_without_their_own_consumption(self):
        # 84 € + 84 € por 40 m³: el precio es 4,20 €/m³, no los 2,10 € de la última.
        self._register_fees(None, None)

        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator(),
        )

        workbook = load_workbook(result.output_path, data_only=False)
        try:
            sheet = workbook["LECTURAS ACS M3"]
            rows = [row for row in range(8, 26) if isinstance(sheet[f"H{row}"].value, (int, float))]
            self.assertIsNone(sheet[f"L{rows[0]}"].value)
            self.assertEqual(f"=(H{rows[0]}+H{rows[1]})/G{rows[1]}", sheet[f"L{rows[1]}"].value)
        finally:
            workbook.close()

    def test_liquidations_that_disagree_with_readings_block_with_a_clear_message(self):
        self._register_fees("15", "30")

        with self.assertRaisesRegex(ExportBlockedError, "suman 45 m³ y las lecturas de los contadores 40 m³"):
            generate_official_excel(
                self.connection, id_case=self.case_id, project_root=self.project_root,
                output_root=self.output_root, recalculator=DeterministicRecalculator(),
            )

    def _add_maintenance_invoice(self, provider, amount, start, file_name, number=None):
        self.connection.execute(
            """INSERT INTO facturas
               (id_comunidad,id_periodo,tipo_suministro,proveedor,num_factura,
                fecha_factura,fecha_inicio,fecha_fin,importe_total,archivo_origen)
               VALUES (?,?,'MANTENIMIENTO',?,?,?,?,?,?,?)""",
            (self.community_id, self.period_id, provider, number, start, start,
             (date.fromisoformat(start) + timedelta(days=3)).isoformat(),
             amount, f"C:/archivo/{file_name}"),
        )

    def test_maintenance_invoices_reach_fixed_costs_and_amortized_repairs(self):
        workbook = load_workbook(self.template)
        sheet = workbook["OTROS GASTOS"]
        sheet["A6"] = "LECTURAS CONTADORES ACS"
        sheet["A9"] = "MANTENIMIENTO SALA CALDERAS"
        for offset, year in enumerate(range(2025, 2031)):
            sheet.cell(row=11, column=7 + offset, value=year)
        workbook.save(self.template)
        workbook.close()
        self.connection.execute(
            "DELETE FROM period_parameters WHERE parameter_key='extraordinary_expense_actual'"
        )
        for start in ("2025-10-01", "2026-02-01"):
            self._add_maintenance_invoice("GOMEZ GROUP METERING", 120.0, start, "658_00577930.PDF")
        for start in ("2025-10-25", "2025-11-25", "2025-12-25"):
            self._add_maintenance_invoice("Instalaciones Zaragoza S.L. Mantenimiento y reparaciones", 50.0, start, f"F{start}.pdf")
        self._add_maintenance_invoice("Instalaciones Zaragoza S.L. Mantenimiento y reparaciones", 30.0, "2026-01-13",
                                      "MIZAR_Fra_F260009_Rep_Fuga.pdf", "F260009")
        self.connection.commit()

        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator(),
        )

        self.assertEqual("validated", result.stage)
        workbook = load_workbook(result.output_path, data_only=False)
        sheet = workbook["OTROS GASTOS"]
        try:
            self.assertAlmostEqual(240.0, sheet["B6"].value * 12)
            self.assertEqual("=B6*12", sheet["C6"].value)
            self.assertAlmostEqual(150.0, sheet["B9"].value * 12)
            self.assertEqual(30.0, sheet["F13"].value)
            self.assertIn("F260009", sheet["E13"].value)
            # «Debe» lleva el importe entero; la parte de cada año va desde el
            # ejercicio (2026, columna H) hasta 2030 (L).
            self.assertIsNone(sheet["G13"].value)
            self.assertEqual([6.0] * 5, [sheet[f"{c}13"].value for c in "HIJKL"])
            self.assertIsNone(sheet["F14"].value)
        finally:
            workbook.close()

    def test_repair_instalments_match_invoice_totals_to_the_cent(self):
        self._add_maintenance_invoice("Taller", 370.47, "2026-01-13", "Fuga.pdf", "F9")
        self._add_maintenance_invoice("Taller", 179.94, "2026-05-07", "Averia.pdf", "F10")
        self.connection.commit()
        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator(),
        )
        workbook = load_workbook(result.output_path)
        try:
            sheet = workbook["OTROS GASTOS"]
            for row, expected in ((13, [7409] * 4 + [7411]), (14, [3599] * 4 + [3598])):
                amounts = [round(sheet[f"{column}{row}"].value * 100) for column in "HIJKL"]
                self.assertEqual(expected, amounts)
                self.assertEqual(round(sheet[f"F{row}"].value * 100), sum(amounts))
        finally:
            workbook.close()

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice no está instalado")
    def test_historical_repair_formulas_balance_after_recalculation(self):
        import excel_writer

        path = self.root / "historico.xlsx"
        book = Workbook()
        expenses = [{"fecha": "2026-03-01", "importe_total": value, "años_amortizacion": 5}
                    for value in (370.47, 179.94, -370.47, 0.03)]
        block = excel_writer._escribir_bloque_reparaciones(book.active, "2026", expenses)
        book.save(path)
        book.close()
        LibreOfficeRecalculator().recalculate(path, self.root / "recalculo")
        book = load_workbook(path, data_only=True)
        try:
            for index, total in enumerate((37047, 17994, -37047, 3)):
                row = block["fila_total"] - len(expenses) + index
                amounts = [book.active[f"{col}{row}"].value for col in "GHIJK"]
                cents = [round(value * 100) for value in amounts]
                self.assertEqual(total, sum(cents))
                for amount, rounded in zip(amounts, cents):
                    self.assertAlmostEqual(amount * 100, rounded)
                print("Histórico en céntimos", total, cents)
        finally:
            book.close()

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice no está instalado")
    def test_official_and_historical_annual_cents_match(self):
        import excel_writer

        cases = [(3, [1, 0, 1, 0, 1]), (-3, [-1, 0, -1, 0, -1]),
                 (37047, [7409] * 4 + [7411]), (-17994, [-3599] * 4 + [-3598]),
                 (2, [0, 0, 0, 0, 2]), (4, [1, 1, 1, 1, 0])]
        expenses = []
        for i, (total, _) in enumerate(cases):
            day = f"2026-03-{5 * i + 1:02d}"
            self._add_maintenance_invoice("Taller", total / 100, day, f"Fuga_{i}.pdf", f"F{i}")
            expenses.append(dict(fecha=day, importe_total=total / 100, años_amortizacion=5))
        for sign, day in ((1, "2026-04-01"), (-1, "2026-04-10")):
            cases.append((2 * sign, [sign, 0, sign, 0]))
            expenses.append(dict(fecha=day, importe_total=sign * 0.02, años_amortizacion=4))
            self.connection.execute(
                """INSERT INTO gastos_extra
                   (id_comunidad, descripcion, fecha, importe_total, años_amortizacion)
                   VALUES (?, 'Reparación a cuatro años', ?, ?, 4)""",
                (self.community_id, day, sign * 0.02),
            )
        self.connection.commit()
        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator(),
        )
        path = self.root / "historico_cuotas.xlsx"
        book = Workbook()
        block = excel_writer._escribir_bloque_reparaciones(book.active, "2026", expenses)
        book.save(path)
        book.close()
        LibreOfficeRecalculator().recalculate(path, self.root / "recalculo_cuotas")
        historical = load_workbook(path, data_only=True)
        official = load_workbook(result.output_path, data_only=True)
        try:
            for i, (total, expected) in enumerate(cases):
                row = block["fila_total"] - len(cases) + i
                old = [round(historical.active[f"{c}{row}"].value * 100) for c in "GHIJK"[:len(expected)]]
                new = [round(official["OTROS GASTOS"][f"{c}{13 + i}"].value * 100) for c in "HIJKL"[:len(expected)]]
                self.assertEqual(expected, old)
                self.assertEqual(old, new)
                self.assertEqual(total, sum(new))
                print("Cuotas en céntimos", total, "histórico", old, "expediente", new)
        finally:
            historical.close()
            official.close()

    def test_ambiguous_maintenance_requires_review_before_writing(self):
        import excel_writer as writer
        book = Workbook()
        for notes in ("Caldera ACS", "Lectura ACS y calefacción"):
            invoice = dict(num_factura="M-1", notas=notes, importe_total=100)
            with self.assertRaisesRegex(writer.RevisionMantenimiento, "M-1"):
                writer._actualizar_otros_gastos(book.active, "2026", [invoice], [])
            self.assertIsNone(book.active["F5"].value)
        book.close()

    def test_ambiguous_maintenance_preserves_previous_historical_excel(self):
        self._add_maintenance_invoice("Taller", 100, "2025-11-01", "m.pdf", "M-1")
        self.connection.execute("UPDATE facturas SET notas='Caldera ACS' WHERE num_factura='M-1'")
        self.connection.commit()
        target = self.root / "Comunidad_658.xlsx"
        previous = Workbook()
        previous.save(target)
        previous.close()
        original = target.read_bytes()
        result = excel_generator.regenerar_excel_comunidad(
            "658", ruta_bd=str(self.database_path), ruta_excels=self.root,
            project_root=self.project_root,
        )
        self.assertFalse(result["ok"])
        self.assertIn(self.period_id, result.get("periodos_pendientes_revision", []), result)
        self.assertIn("Factura M-1", " ".join(result["errores"]))
        self.assertEqual(original, target.read_bytes())

    def test_repair_reference_matches_complete_series_only(self):
        import excel_writer as writer
        invoice = dict(num_factura="42", notas="Caldera", importe_total=500)
        for series in ("R-42", "R/42", "R.42", "42-A", "420"):
            repair = dict(descripcion=f"Factura {series}", importe_total=500)
            totals, _ = writer._clasificar_mantenimiento([invoice], [repair])
            self.assertEqual(500, totals[9], series)

    def test_one_repair_cannot_absorb_two_invoices(self):
        import excel_writer as writer
        invoice = dict(num_factura="R-42", notas="Caldera", importe_total=500)
        repair = dict(descripcion="Factura R-42", importe_total=500)
        with self.assertRaises(writer.RevisionMantenimiento):
            writer._clasificar_mantenimiento([invoice, invoice], [repair])
        with self.assertRaises(writer.RevisionMantenimiento):
            writer._clasificar_mantenimiento([invoice], [repair, repair])

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice no está instalado")
    def test_repair_is_not_charged_as_maintenance_too(self):
        import excel_writer as writer
        book = Workbook()
        invoice = dict(num_factura="R-42", notas="Reparación caldera ACS", importe_total=500)
        other = dict(invoice, num_factura="R-43", notas="Mantenimiento solar")
        repair = dict(descripcion="Factura R-42", fecha="2026-03-01", importe_total=500,
                      años_amortizacion=5)
        col = writer._actualizar_otros_gastos(book.active, "2026", [invoice, other], [repair])
        block = writer._escribir_bloque_reparaciones(book.active, "2026", [repair])
        path = self.root / "mantenimiento.xlsx"
        book.save(path)
        book.close()
        LibreOfficeRecalculator().recalculate(path, self.root / "recalculo")
        book = load_workbook(path, data_only=True)
        try:
            fixed = [book.active[f"{col}{i}"].value or 0 for i in range(6, 11)]
            annual = [book.active[f"{c}{block['fila_total']}"].value for c in "GHIJK"]
            self.assertEqual([0, 0, 500, 0, 0], fixed)
            self.assertEqual([100] * 5, annual)
            print("R-43 mantenimiento", fixed, "R-42 cuotas", annual)
        finally:
            book.close()

    def test_saved_fixed_cost_wins_over_maintenance_invoices(self):
        workbook = load_workbook(self.template)
        workbook["OTROS GASTOS"]["A6"] = "LECTURAS CONTADORES ACS"
        workbook.save(self.template)
        workbook.close()
        fixed_costs.save_fixed_costs(self.connection, self.community_id, self.period_id,
                                     {"fixed_cost_meter_reading_acs": "10"})
        self._add_maintenance_invoice("GOMEZ GROUP METERING", 120.0, "2025-10-01", "x.pdf")
        self.connection.commit()

        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator(),
        )

        workbook = load_workbook(result.output_path, data_only=False)
        try:
            self.assertEqual(10.0, workbook["OTROS GASTOS"]["B6"].value)
        finally:
            workbook.close()

    def test_validator_rejects_wrong_declared_total(self):
        result = generate_official_excel(
            self.connection, id_case=self.case_id,
            project_root=self.project_root, output_root=self.output_root,
            recalculator=DeterministicRecalculator(),
        )
        workbook = load_workbook(result.output_path)
        workbook["ANALISIS"]["H64"] = 999
        workbook.save(result.output_path)

        from excel_profiles import load_profile
        with self.assertRaisesRegex(WorkbookValidationError, "acs_fixed_actual"):
            validate_workbook(
                result.output_path,
                load_profile("658_acs_v1", self.project_root),
                self._expected_totals(),
            )

    def _manual_repair(self, day="2026-01-13", years=5):
        self.connection.execute(
            """INSERT INTO gastos_extra(id_comunidad,fecha,descripcion,importe_total,años_amortizacion)
               VALUES (?,?,'Factura R-42',500,?)""", (self.community_id, day, years))

    def test_linked_repair_only_once_in_official_excel(self):
        self._manual_repair()
        self._add_maintenance_invoice("Taller", 500, "2026-01-13", "Fuga.pdf", "R-42")
        self._add_maintenance_invoice("Taller", 500, "2026-02-13", "Averia.pdf", "R-43")
        self.connection.commit()
        result = generate_official_excel(
            self.connection, id_case=self.case_id, project_root=self.project_root,
            output_root=self.output_root, recalculator=DeterministicRecalculator())
        book = load_workbook(result.output_path)
        try:
            sheet = book["OTROS GASTOS"]
            self.assertEqual([500, 500, None], [sheet[f"F{i}"].value for i in (13, 14, 15)])
            for row in (13, 14):
                self.assertEqual([100] * 5, [sheet[f"{c}{row}"].value for c in "HIJKL"])
        finally:
            book.close()

    def test_ambiguous_official_repair_blocks_fixed_costs(self):
        import other_expenses
        self._manual_repair()
        self._add_maintenance_invoice("Taller", 500, "2026-01-13", "Cuota.pdf", "R-42")
        args = (self.connection, self.community_id, "2025-09-01", "2026-08-31")
        self.assertEqual({}, other_expenses.automatic_fixed_costs(*args))
        self._manual_repair()
        with self.assertRaisesRegex(ExportBlockedError, "R-42"):
            other_expenses.automatic_fixed_costs(*args)

    def test_expired_manual_repair_does_not_restart_or_hide_another_year(self):
        from excel_export_service import _other_expense_rows
        self._manual_repair("2023-10-10", 2)
        self._add_maintenance_invoice("Taller", 500, "2023-10-10", "Fuga.pdf", "R-42")
        case = _case_context(self.connection, self.case_id)
        self.assertEqual([], _other_expense_rows(self.connection, case))
        self._add_maintenance_invoice("Taller", 500, "2026-02-13", "Averia.pdf", "R-42")
        rows = _other_expense_rows(self.connection, case)
        self.assertEqual(["2026-02-13"], [row[0] for row in rows])

    def test_hash_changes_with_current_and_carried_repair_years(self):
        from excel_profiles import load_profile
        case = _case_context(self.connection, self.case_id)
        profile = load_profile("658_acs_v1", self.project_root)
        for day in ("2026-01-13", "2024-01-13"):
            self._manual_repair(day)
            before = _input_hash(self.connection, case, profile)
            self.connection.execute("UPDATE gastos_extra SET años_amortizacion=4 WHERE fecha=?", (day,))
            self.assertNotEqual(before, _input_hash(self.connection, case, profile), day)

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice no está instalado")
    def test_historical_gas_recalculates_tax_and_credit(self):
        import excel_writer
        book = Workbook()
        for row, sign in ((12, 1), (13, -1)):
            invoice = dict(termino_fijo=20 * sign, termino_variable=80 * sign, importe_total=121 * sign)
            excel_writer._escribir_fila_gas(book.active, row, invoice, True, None)
        path = self.root / "gas.xlsx"
        book.save(path)
        book.close()
        LibreOfficeRecalculator().recalculate(path, self.root / "recalculo_gas")
        book = load_workbook(path, data_only=True)
        try:
            for row, sign in ((12, 1), (13, -1)):
                values = [round(book.active[f"{c}{row}"].value * 100) for c in "JKL"]
                self.assertEqual([2420 * sign, 9680 * sign, 12100 * sign], values)
                print("Gas recalculado en céntimos", values)
        finally:
            book.close()

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice no está instalado")
    def test_historical_annual_costs_include_solar_and_taxed_electricity(self):
        import excel_writer
        self.connection.execute("""UPDATE facturas SET consumo_total=200, termino_fijo=20,
            termino_variable=80, importe_total=121 WHERE tipo_suministro='ELECTRICIDAD'""")
        for i, (note, amount) in enumerate((
            ("Placas solares", 500), ("Caldera", 120), ("Otros servicios", 30),
            ("Lecturas ACS", 25), ("Lecturas calefacción", 15),
        )):
            number = f"M-{i}"
            self._add_maintenance_invoice("Taller", amount, f"2026-03-{1+5*i:02d}", f"{number}.pdf", number)
            self.connection.execute("UPDATE facturas SET notas=? WHERE num_factura=?", (note, number))
        self._manual_repair()
        self.connection.commit()
        with mock.patch.object(excel_generator, "BASE_DIR", self.root / "sin_plantilla"):
            result = excel_generator.regenerar_excel_comunidad(
                "658", ruta_bd=str(self.database_path), ruta_excels=self.root,
                project_root=self.project_root)
        self.assertTrue(result["ok"], result)
        path = Path(result["archivo"])
        LibreOfficeRecalculator().recalculate(path, self.root / "recalculo_anual")
        book = load_workbook(path, data_only=True)
        try:
            sheet = book[excel_writer._nombre_hoja_analisis("2025-2026")]
            costs = [sheet[f"H{i}"].value for i in range(24, 32)]
            print("Análisis H24:H31", costs)
            self.assertEqual([100, 121, 650, 40], costs[:4])
            self.assertEqual([40, 20], costs[4:6])
            self.assertEqual([100, 1071], costs[6:])
            light = book["ELECTRICIDAD"]
            row = excel_writer.ELEC_FILA_CABECERA + 4
            values = [light[f"{c}{row}"].value for c in "EFGHL"]
            print("Luz kWh, fijo, variable, total y precio", values)
            self.assertEqual([200, 24.2, 96.8, 121], values[:4])
            self.assertAlmostEqual(0.484, values[4])
        finally:
            book.close()

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice no está instalado")
    def test_water_splits_are_per_receipt_including_credit_and_legacy(self):
        import excel_writer as writer
        path = self.root / "agua.xlsx"
        book = Workbook()
        sheet = book.active
        for row, receipt in enumerate((
            dict(importe_total=60, termino_fijo=20, termino_variable=40),
            dict(importe_total=-12.1, termino_fijo=-2, termino_variable=-8),
            dict(importe_total=0.01),
            dict(importe_total=5, c_fija=5, c_variable=0),
        ), 12):
            writer._escribir_fila_agua(sheet, row, receipt)
        writer._escribir_fila_suma_agua(sheet, 16, 12, 15)
        self.assertIn("Estimación", sheet["V14"].comment.text)
        book.save(path)
        book.close()
        LibreOfficeRecalculator().recalculate(path, self.root / "recalculo_agua")
        book = load_workbook(path, data_only=True)
        try:
            values = [[round(book.active[f"{c}{i}"].value * 100) for c in "TVW"] for i in range(12, 17)]
            self.assertEqual([[6000, 4000, 2000], [-1210, -968, -242], [1, 1, 0],
                              [500, 0, 500], [5291, 3033, 2258]], values)
            print("Agua total, variable y fijo en céntimos", values)
        finally:
            book.close()

    def test_electricity_credit_and_direct_import(self):
        import excel_writer
        path = self.root / "Comunidad_658.xlsx"
        book = Workbook()
        book.active.title = "ELECTRICIDAD"
        credit = dict(termino_fijo=-20, termino_variable=-80, importe_total=-121,
                      consumo_total=200, fecha_fin="2026-07-31")
        excel_writer._escribir_fila_elec(book.active, 12, credit, ((12, 1), (5, 31)))
        self.assertEqual([-24.2, -96.8, -121], [book.active[f"{c}12"].value for c in "FGH"])
        self.assertEqual(-80, credit["termino_variable"])
        book.save(path)
        book.close()
        result = excel_writer.volcar_facturas_a_excel(
            "658", "ELECTRICIDAD", [dict(credit, termino_fijo="20,00", termino_variable="80,00",
                                      importe_total="121,00")], ruta_base_excels=str(self.root))
        self.assertTrue(result["ok"], result)
        book = load_workbook(path)
        try:
            self.assertEqual([24.2, 96.8, 121, "=G11/E11"],
                             [book.active[f"{c}11"].value for c in "FGHL"])
        finally:
            book.close()

    def test_input_hash_covers_eligible_expenses_and_active_owner_identity(self):
        from excel_profiles import load_profile

        case = _case_context(self.connection, self.case_id)
        profile = load_profile("658_acs_v1", self.project_root)
        initial = _input_hash(self.connection, case, profile)
        self.connection.execute(
            """INSERT INTO gastos_extra(id_comunidad,fecha,descripcion,importe_total,activo)
               VALUES (?,?,?,?,1)""",
            (self.community_id, "2026-01-10", "Gasto saneado", 12.5),
        )
        self.connection.commit()
        self.assertNotEqual(initial, _input_hash(self.connection, case, profile))

        after_expense = _input_hash(self.connection, case, profile)
        self.connection.execute(
            """UPDATE propietarios SET nombre_propietario='Identidad modificada',activo=0
               WHERE id_comunidad=? AND codigo_vivienda='P1-A'""",
            (self.community_id,),
        )
        self.connection.commit()
        self.assertNotEqual(after_expense, _input_hash(self.connection, case, profile))

    def test_input_hash_changes_when_collected_fees_change(self):
        from excel_profiles import load_profile
        import cuotas_servicio

        case = _case_context(self.connection, self.case_id)
        profile = load_profile("658_acs_v1", self.project_root)
        initial = _input_hash(self.connection, case, profile)
        cuotas_servicio.registrar_cuota(
            self.connection, community_id=self.community_id, period_id=case["id_periodo"],
            servicio="ACS", concepto="fija", fecha=case["fecha_inicio"], importe="400",
        )
        with_fee = _input_hash(self.connection, case, profile)
        self.assertNotEqual(initial, with_fee)
        cuotas_servicio.registrar_cuota(
            self.connection, community_id=self.community_id, period_id=case["id_periodo"],
            servicio="ACS", concepto="fija", fecha=case["fecha_inicio"], importe="300",
        )
        self.assertNotEqual(with_fee, _input_hash(self.connection, case, profile))

    def test_registered_active_profile_selects_its_exact_version(self):
        v2 = dict(PROFILE_DATA)
        v2["key"] = "658_acs_v2"
        v2["version"] = "2"
        (self.project_root / "config" / "excel_profiles" / "658_acs_v2.json").write_text(
            json.dumps(v2), encoding="utf-8"
        )
        self.connection.execute(
            """INSERT INTO excel_template_profiles
               (id_comunidad,profile_key,profile_version,template_relative_path,
                template_sha256,profile_sha256,status)
               VALUES (?,?,?,?,?,?,'active')""",
            (
                self.community_id, "658_acs_v1", "1",
                PROFILE_DATA["template_relative_path"], "a" * 64,
                hashlib.sha256(
                    (self.project_root / "config" / "excel_profiles" / "658_acs_v1.json").read_bytes()
                ).hexdigest(),
            ),
        )
        self.connection.commit()
        self.assertEqual(
            "658_acs_v1",
            _profile_for_community(self.connection, self.project_root, "658", self.community_id).key,
        )
        self.connection.execute(
            """INSERT INTO excel_template_profiles
               (id_comunidad,profile_key,profile_version,template_relative_path,
                template_sha256,profile_sha256,status)
               VALUES (?,?,?,?,?,?,'active')""",
            (self.community_id, "658_acs_v2", "2",
             PROFILE_DATA["template_relative_path"], "c" * 64, "d" * 64),
        )
        self.connection.commit()
        with self.assertRaisesRegex(ExportBlockedError, "varios perfiles activos"):
            _profile_for_community(self.connection, self.project_root, "658", self.community_id)

    def test_active_profile_rejects_same_version_with_changed_bytes(self):
        self.connection.execute(
            """INSERT INTO excel_template_profiles
               (id_comunidad,profile_key,profile_version,template_relative_path,
                template_sha256,profile_sha256,status)
               VALUES (?,?,?,?,?,?,'active')""",
            (
                self.community_id, "658_acs_v1", "1",
                PROFILE_DATA["template_relative_path"], "a" * 64,
                hashlib.sha256(
                    (self.project_root / "config" / "excel_profiles" / "658_acs_v1.json").read_bytes()
                ).hexdigest(),
            ),
        )
        profile_path = self.project_root / "config" / "excel_profiles" / "658_acs_v1.json"
        profile_path.write_bytes(profile_path.read_bytes() + b"\n")
        self.connection.commit()

        with self.assertRaisesRegex(ExportBlockedError, "huella"):
            _profile_for_community(self.connection, self.project_root, "658", self.community_id)

    def test_validator_rejects_layout_or_chart_design_change(self):
        result = generate_official_excel(
            self.connection, id_case=self.case_id,
            project_root=self.project_root, output_root=self.output_root,
            recalculator=DeterministicRecalculator(),
        )
        expected = workbook_fingerprint(self.template, _profile_for_community(
            self.connection, self.project_root, "658", self.community_id
        ))
        workbook = load_workbook(result.output_path)
        workbook["GAS"].unmerge_cells("A2:C2")
        workbook.save(result.output_path)
        workbook.close()
        from excel_profiles import load_profile
        with self.assertRaisesRegex(WorkbookValidationError, "combinadas"):
            validate_workbook(
                result.output_path, load_profile("658_acs_v1", self.project_root),
                self._expected_totals(), expected_fingerprint=expected,
            )

    def test_validator_rejects_style_definition_change_without_changing_style_ids(self):
        result = generate_official_excel(
            self.connection, id_case=self.case_id,
            project_root=self.project_root, output_root=self.output_root,
            recalculator=DeterministicRecalculator(),
        )
        expected = workbook_fingerprint(self.template, _profile_for_community(
            self.connection, self.project_root, "658", self.community_id
        ))
        with ZipFile(result.output_path, "r") as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        parts["xl/styles.xml"] = parts["xl/styles.xml"].replace(
            b"00D9EAF7", b"00FFFFFF", 1
        )
        altered = result.output_path.with_name("estilo-alterado.xlsx")
        with ZipFile(altered, "w", ZIP_DEFLATED) as archive:
            for name, content in parts.items():
                archive.writestr(name, content)
        altered.replace(result.output_path)
        from excel_profiles import load_profile
        with self.assertRaisesRegex(WorkbookValidationError, "OOXML de diseño"):
            validate_workbook(
                result.output_path, load_profile("658_acs_v1", self.project_root),
                self._expected_totals(), expected_fingerprint=expected,
            )

    def test_validator_rejects_style_change_inside_mutable_input_cell(self):
        result = generate_official_excel(
            self.connection, id_case=self.case_id,
            project_root=self.project_root, output_root=self.output_root,
            recalculator=DeterministicRecalculator(),
        )
        expected = workbook_fingerprint(self.template, _profile_for_community(
            self.connection, self.project_root, "658", self.community_id
        ))
        workbook = load_workbook(result.output_path)
        workbook["LECTURAS ACS M3"]["B8"]._style = copy(workbook["ANALISIS"]["B2"]._style)
        workbook.save(result.output_path)
        workbook.close()
        from excel_profiles import load_profile
        with self.assertRaisesRegex(WorkbookValidationError, "estilo de una entrada"):
            validate_workbook(
                result.output_path, load_profile("658_acs_v1", self.project_root),
                self._expected_totals(), expected_fingerprint=expected,
            )

    def test_validator_accepts_libreoffice_normalization_of_implicit_default_style(self):
        def normalize_implicit_formula_style(path):
            workbook = load_workbook(path)
            cell = workbook["ANALISIS"]["H23"]
            normalized_font = copy(cell.font)
            normalized_font.name = "Arial"
            cell.font = normalized_font
            cell.number_format = "#,##0.00"
            workbook.save(path)
            workbook.close()

        result = generate_official_excel(
            self.connection, id_case=self.case_id,
            project_root=self.project_root, output_root=self.output_root,
            recalculator=DeterministicRecalculator(normalize_implicit_formula_style),
        )

        self.assertEqual("validated", result.stage)
        workbook = load_workbook(result.output_path)
        self.assertEqual("Arial", workbook["ANALISIS"]["H23"].font.name)
        self.assertEqual("#,##0.00", workbook["ANALISIS"]["H23"].number_format)
        workbook.close()

    def test_missing_libreoffice_has_an_understandable_error(self):
        recalculator = LibreOfficeRecalculator(
            executable=self.root / "programa-inexistente" / "soffice.exe"
        )
        with self.assertRaisesRegex(RecalculationError, "LibreOffice"):
            recalculator.recalculate(self.template, self.root / "recalculo")

    def test_windows_prefers_soffice_console_launcher_that_waits_for_conversion(self):
        program = self.root / "LibreOffice" / "program"
        program.mkdir(parents=True)
        (program / "soffice.exe").write_bytes(b"gui-launcher")
        (program / "soffice.com").write_bytes(b"console-launcher")
        recalculator = LibreOfficeRecalculator()

        with (
            mock.patch("office_recalculation.shutil.which", return_value=None),
            mock.patch.dict(
                "office_recalculation.os.environ",
                {"ProgramFiles": str(self.root), "ProgramFiles(x86)": ""},
                clear=False,
            ),
        ):
            executable = recalculator._find_executable()

        self.assertEqual(program / "soffice.com", executable)

    def test_libreoffice_retries_once_when_first_launch_returns_before_output_exists(self):
        executable = self.root / "soffice.com"
        executable.write_bytes(b"launcher")
        workbook = self.root / "entrada.xlsx"
        workbook.write_bytes(b"original")
        calls = []

        def launch(command, **_kwargs):
            calls.append(command)
            if len(calls) == 2:
                output_directory = Path(command[command.index("--outdir") + 1])
                (output_directory / workbook.name).write_bytes(b"recalculado")
            return mock.Mock(returncode=0, stdout="", stderr="")

        with mock.patch("office_recalculation.subprocess.run", side_effect=launch):
            LibreOfficeRecalculator(executable=executable).recalculate(
                workbook, self.root / "trabajo",
            )

        self.assertEqual(2, len(calls))
        profile_argument = next(
            value for value in calls[0] if value.startswith("-env:UserInstallation=")
        )
        self.assertNotIn("trabajo", profile_argument)
        self.assertEqual(b"recalculado", workbook.read_bytes())

    def test_legacy_entry_point_accepts_an_eligible_case(self):
        self.connection.close()
        result = excel_generator.regenerar_excel_comunidad(
            "658", ruta_bd=str(self.database_path),
            ruta_excels=str(self.output_root / "Excels_Maestros"),
            id_case=self.case_id, project_root=self.project_root,
            recalculator=DeterministicRecalculator(),
        )
        self.connection = sqlite3.connect(self.database_path)
        self.connection.row_factory = sqlite3.Row

        self.assertTrue(result["ok"])
        self.assertEqual(str(self.official_output), result["archivo"])
        self.assertEqual([], result["errores"])


class HeatingSeasonTest(unittest.TestCase):
    """La temporada decide si un consumo es de ACS o de calefacción.

    Las fechas son las del estudio real de la 658: cada factura cayó de un lado
    y el reparto de la fila de sumas depende de ello, así que la regla se fija
    aquí con esas mismas fechas.
    """

    GAS_INICIO, GAS_FIN = (12, 1), (5, 31)
    LUZ_INICIO, LUZ_FIN = (11, 1), (4, 30)

    def test_historical_calendar_without_registered_profiles(self):
        from excel_export_service import historical_heating_seasons

        with tempfile.TemporaryDirectory() as directory:
            connection = sqlite3.connect(":memory:")
            self.addCleanup(connection.close)
            connection.row_factory = sqlite3.Row
            connection.execute("CREATE TABLE comunidades (id_comunidad INTEGER, codigo TEXT)")
            connection.execute("INSERT INTO comunidades VALUES (7, 'ANTIGUA')")
            args = connection, Path(directory), 7, 3, {"ELECTRICIDAD"}
            self.assertEqual(((10, 1), (5, 31)), historical_heating_seasons(*args)["ELECTRICIDAD"])
            connection.execute("""CREATE TABLE period_parameters
                (id_comunidad INTEGER, id_periodo INTEGER, parameter_key TEXT, text_value TEXT)""")
            connection.executemany("INSERT INTO period_parameters VALUES (?, ?, ?, ?)", [
                (7, 3, "winter_season_end:ELECTRICIDAD", "04-30"),
                (8, 3, "winter_season_end:ELECTRICIDAD", "11-01"),
                (7, 4, "winter_season_end:ELECTRICIDAD", "12-31"),
            ])
            self.assertEqual(((10, 1), (4, 30)), historical_heating_seasons(*args)["ELECTRICIDAD"])

    def test_gas_invoices_follow_december_to_may_season(self):
        verano = [date(2025, 8, 27), date(2025, 9, 22), date(2025, 10, 1),
                  date(2025, 10, 27), date(2025, 11, 28), date(2026, 6, 24),
                  date(2026, 7, 23)]
        invierno = [date(2025, 12, 30), date(2026, 1, 22), date(2026, 2, 25),
                    date(2026, 3, 18), date(2026, 3, 30), date(2026, 4, 23),
                    date(2026, 4, 25), date(2026, 5, 29)]
        for dia in verano:
            self.assertFalse(_is_winter(dia, self.GAS_INICIO, self.GAS_FIN), dia)
        for dia in invierno:
            self.assertTrue(_is_winter(dia, self.GAS_INICIO, self.GAS_FIN), dia)

    def test_electricity_uses_its_own_november_to_april_season(self):
        # El mismo noviembre es verano para el gas e invierno para la luz.
        noviembre = date(2025, 11, 30)
        self.assertTrue(_is_winter(noviembre, self.LUZ_INICIO, self.LUZ_FIN))
        self.assertFalse(_is_winter(noviembre, self.GAS_INICIO, self.GAS_FIN))
        mayo = date(2026, 5, 31)
        self.assertFalse(_is_winter(mayo, self.LUZ_INICIO, self.LUZ_FIN))
        self.assertTrue(_is_winter(mayo, self.GAS_INICIO, self.GAS_FIN))

    def test_season_without_end_of_year_wrap_and_missing_date(self):
        self.assertTrue(_is_winter(date(2026, 3, 15), (1, 1), (6, 30)))
        self.assertFalse(_is_winter(date(2026, 8, 15), (1, 1), (6, 30)))
        self.assertFalse(_is_winter(None, self.GAS_INICIO, self.GAS_FIN))

    def test_boundaries_are_read_and_validated(self):
        self.assertEqual((12, 1), _season_boundary("12-01", "05-31"))
        self.assertEqual((5, 31), _season_boundary(None, "05-31"))
        for invalido in ("13-01", "12-45", "diciembre"):
            with self.assertRaises(Exception):
                _season_boundary(invalido, "05-31")



class SupplyIdentityTest(unittest.TestCase):
    def test_supply_address_and_cups_come_from_the_community_and_its_invoices(self):
        import sqlite3
        from openpyxl import Workbook
        from excel_export_service import _write_supply_identity

        connection = sqlite3.connect(":memory:")
        connection.row_factory = sqlite3.Row
        connection.executescript(
            """CREATE TABLE comunidades (id_comunidad INTEGER, direccion TEXT);
               CREATE TABLE source_documents (id_document INTEGER, id_case INTEGER,
                   document_kind TEXT, status TEXT);
               CREATE TABLE extraction_candidates (id_document INTEGER, field_name TEXT, value TEXT);
               INSERT INTO comunidades VALUES (1, 'Calle Mayor 5');
               INSERT INTO source_documents VALUES (10, 7, 'invoice', 'validated');
               INSERT INTO extraction_candidates VALUES (10, 'tipo_suministro', 'GAS');
               INSERT INTO extraction_candidates VALUES (10, 'cups', 'ES 0217 9000 0000 0001 AB');"""
        )
        workbook = Workbook()
        gas = workbook.active
        gas.title = "GAS"
        gas["C4"], gas["C5"] = "MONASTERIO DE POBLET 30", "ES0208330332121001LR"
        electricity = workbook.create_sheet("ELECTRICIDAD")
        electricity["C4"] = "Dirección escrita a mano"
        case = {"id_case": 7, "id_comunidad": 1, "comunidad_nombre": "CP Ejemplo"}

        _write_supply_identity(connection, workbook, case)

        self.assertEqual(("Calle Mayor 5", "ES0217900000000001AB"), (gas["C4"].value, gas["C5"].value))
        # Lo que la comunidad escribió en su propia plantilla se respeta.
        self.assertEqual("Dirección escrita a mano", electricity["C4"].value)
        self.assertIn(electricity["C5"].value, (None, ""))
        connection.close()

if __name__ == "__main__":
    unittest.main()
