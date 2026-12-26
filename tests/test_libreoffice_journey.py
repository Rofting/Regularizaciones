"""Aceptación de la mejora 12: recorrido completo con LibreOffice real.

Comunidad nueva creada desde el modelo común, dos propietarios, facturas y
lecturas confirmadas, cuotas cobradas, Excel recalculado por LibreOffice,
reparto que cuadra en céntimos y una carta por propietario. Se omite si
LibreOffice no está instalado; CI lo instala en Linux y Windows.
"""

import json
import shutil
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

import case_ingestion
import case_workflow_actions as workflow
import cuotas_servicio
import document_review
import expedient_service
import gestor_bd
import office_settings


def _soffice_available() -> bool:
    """Misma búsqueda que la aplicación (PATH y carpetas de programa en Windows)."""
    from office_recalculation import LibreOfficeRecalculator
    try:
        LibreOfficeRecalculator()._find_executable()
    except Exception:
        return False
    return True


@unittest.skipUnless(_soffice_available(), "LibreOffice no está instalado")
class LibreOfficeJourneyTest(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.root = Path(self.directory.name).resolve() / "proyecto"
        for name in ("config", "plantillas"):
            shutil.copytree(PROJECT_ROOT / name, self.root / name)
        # Proyecto de un despacho nuevo: sin perfiles ni plantillas de comunidades.
        shutil.rmtree(self.root / "config" / "excel_profiles", ignore_errors=True)
        shutil.rmtree(self.root / "plantillas" / "comunidades", ignore_errors=True)
        self.database = self.root / "data" / "gestion.db"
        with redirect_stdout(StringIO()):
            gestor_bd.crear_bd(str(self.database))

    def tearDown(self):
        self.directory.cleanup()

    def _prepare_case(self, *, invoice_fields=None, period_name="2026"):
        connection = gestor_bd.conectar(str(self.database))
        try:
            office_settings.save_office_settings(
                connection, office_settings.OfficeSettings(name="Despacho Ensayo", city="Valencia"))
            community = gestor_bd.obtener_o_crear_comunidad(connection, "901", "CP Ensayo")
            case = expedient_service.create_case(
                connection, community, name=period_name, start_date=date(2026, 1, 1), end_date=date(2026, 12, 31))
            for code in ("A-1", "B-2"):
                connection.execute(
                    """INSERT INTO propietarios(id_comunidad,codigo_vivienda,nombre_propietario,
                       coeficiente,activo,tipo_unidad) VALUES (?,?,?,50,1,'vivienda')""",
                    (community, code, f"Vecino {code}"))
            connection.commit()
            sources = self.root / "fuentes"
            sources.mkdir()
            documents = []
            for supply, amount, consumption in (("GAS", "500.00", "1000"), ("ELECTRICIDAD", "200.00", "300"),
                                                ("AGUA", "100.00", "40")):
                path = sources / f"{supply}.pdf"
                path.write_bytes(b"%PDF sintetico " + supply.encode())
                documents.append(case_ingestion.add_document_to_case(
                    connection, case.id_case, source_path=path,
                    archive_root=self.root / "data" / "expedientes", document_kind="invoice",
                    candidates={
                        "tipo_suministro": supply, "num_factura": f"F-{supply}",
                        "proveedor": f"Proveedor de ensayo {supply}",
                        "fecha_factura": "2026-12-31", "fecha_inicio": "2026-01-01",
                        "fecha_fin": "2026-12-31", "importe_total": amount,
                        "termino_fijo": str(float(amount) / 2), "termino_variable": str(float(amount) / 2),
                        ("consumo_m3" if supply == "AGUA" else "consumo_kwh"): consumption,
                        "cups": f"ES0000000000000000{supply[:2]}",
                        **(invoice_fields or {}).get(supply, {}),
                    }, required_fields=()).document)
            readings = sources / "lecturas.csv"
            readings.write_text("sintetico", encoding="utf-8")
            documents.append(case_ingestion.add_document_to_case(
                connection, case.id_case, source_path=readings,
                archive_root=self.root / "data" / "expedientes", document_kind="reading",
                candidates={"vecinos": json.dumps([
                    {"vivienda": "A-1", "tipo": "ACS", "fecha_ant": "2026-01-01", "val_ant": 10,
                     "fecha_act": "2026-12-31", "val_act": 40},
                    {"vivienda": "B-2", "tipo": "ACS", "fecha_ant": "2026-01-01", "val_ant": 5,
                     "fecha_act": "2026-12-31", "val_act": 15},
                ])}, required_fields=()).document)
            for document in documents:
                case_ingestion.confirm_source_candidates(
                    connection, case.id_case, document.id_document, confirmed_by="ensayo")
            period = expedient_service.get_case(connection, case.id_case).period_id
            cuotas_servicio.generar_cuotas_mensuales(
                connection, community_id=community, period_id=period, servicio="ACS",
                tramos=[("2026-01", "50")])
            cuotas_servicio.registrar_cuota(
                connection, community_id=community, period_id=period, servicio="ACS",
                concepto="variable", fecha="2026-12-31", importe="300")
            connection.commit()
            self.assertEqual("ready_for_calculation",
                             document_review.validate_case_ready(connection, case.id_case).status)
            return community, case.id_case
        finally:
            connection.close()

    def test_supply_period_days_in_the_recalculated_workbook(self):
        from openpyxl import load_workbook
        from office_recalculation import LibreOfficeRecalculator

        community, case_id = self._prepare_case()
        workflow.run_generate_excel(
            self.database, id_case=case_id, active_community_id=community,
            project_root=self.root, output_root=self.root / "salidas",
        )
        path = next((self.root / "salidas" / "Excels_Maestros").glob("*.xlsx"))
        cells = (("AGUA", "D23", "F"), ("ELECTRICIDAD", "D46", "C"))

        def check_values(expected):
            book = load_workbook(path, data_only=True)
            try:
                for name, address, _ in cells:
                    with self.subTest(sheet=name, expected=expected):
                        value = book[name][address].value
                        self.assertEqual(expected, value if value != "" else None)
                # Los días del período de ACS no dependen de qué filas ocupen las cuotas.
                self.assertEqual(365, book["ANALISIS"]["I9"].value)
            finally:
                book.close()

        check_values(365)
        # Una factura de marzo aparece antes en la tabla que la de enero.
        for dates, expected in (
            (((date(2026, 3, 1), date(2026, 3, 31)),
              (date(2026, 1, 1), date(2026, 1, 31))), 62),
            (((date(2026, 1, 1), date(2026, 3, 31)),
              (date(2026, 2, 1), date(2026, 2, 28))), 90),
            (((date(2026, 1, 1), date(2026, 1, 5)),
              (date(2026, 1, 16), date(2026, 1, 31))), 21),
            (((date(2026, 1, 1), date(2026, 1, 31)),
              (date(2026, 2, 21), date(2026, 2, 28))), 39),
            (((None, None), (None, None)), None),
        ):
            book = load_workbook(path)
            try:
                for name, _, start_column in cells:
                    for row, (start, end) in enumerate(dates, 10):
                        book[name][f"{start_column}{row}"].value = start
                        book[name][f"D{row}"].value = end
                book.save(path)
            finally:
                book.close()
            LibreOfficeRecalculator().recalculate(path, self.root / "recalculo")
            check_values(expected)

    def test_missing_active_water_invoices_blocks_export(self):
        from contextlib import closing
        import sqlite3
        from excel_export_service import ExportBlockedError

        community, case_id = self._prepare_case()
        with closing(sqlite3.connect(self.database)) as con:
            con.execute("DELETE FROM facturas WHERE tipo_suministro='AGUA'")
            con.commit()
        with self.assertRaisesRegex(ExportBlockedError, "Faltan facturas normalizadas de AGUA"):
            workflow.run_generate_excel(
                self.database, id_case=case_id, active_community_id=community,
                project_root=self.root, output_root=self.root / "salidas",
            )
        self.assertFalse(list((self.root / "salidas").rglob("*.xlsx")))

    def _old_supplier_invoice(self, con, community, *, number="F-ELECTRICIDAD", period=None, provider=None):
        if period is None:
            period = con.execute("INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin) "
                                 "VALUES (?, '2025', '2025-01-01', '2025-12-31')", (community,)).lastrowid
        invoice = con.execute("""INSERT INTO facturas(id_comunidad,id_periodo,num_factura,cups_o_referencia,
            tipo_suministro,proveedor,fecha_factura,fecha_inicio,fecha_fin,unidad_consumo,consumo_total,
            termino_fijo,termino_variable,importe_total) VALUES (?, ?, ?, ?, 'ELECTRICIDAD', ?,
            '2025-05-07','2025-04-25','2025-05-05','kWh',100,80,120,200)""",
            (community, period, number, 'ANTIGUO-' + number, provider)).lastrowid
        con.commit()
        return period, invoice

    def test_historical_review_scopes_supplier_and_regenerates_only_master(self):
        from contextlib import closing
        import excel_generator as historical
        from office_recalculation import LibreOfficeRecalculator
        from openpyxl import load_workbook

        community, case = self._prepare_case()
        workflow.run_generate_excel(self.database, id_case=case, active_community_id=community,
                                    project_root=self.root, output_root=self.root)
        official = self.root / 'Excels_Maestros' / 'Comunidad_901.xlsx'
        official_bytes = official.read_bytes()
        with closing(gestor_bd.conectar(str(self.database))) as con:
            period, invoice = self._old_supplier_invoice(con, community, provider=' \t')
            other = gestor_bd.obtener_o_crear_comunidad(con, '902', 'Otra comunidad')
            _, duplicate = self._old_supplier_invoice(con, other)
            linked = con.execute("SELECT id_factura,id_periodo FROM facturas WHERE id_comunidad=? "
                                 "AND id_periodo<>? AND tipo_suministro='ELECTRICIDAD'", (community, period)).fetchone()
            con.execute('UPDATE facturas SET proveedor=NULL WHERE id_factura=?', (linked[0],))
            con.commit()
            self.assertEqual([invoice], [r['id_factura'] for r in historical.proveedores_historicos_pendientes(con, community)])
            for args in ((community, linked[1], linked[0], 'OTRO'), (other, period, invoice, 'OTRO'),
                         (community, linked[1], invoice, 'OTRO'), (community, period, invoice, '   ')):
                with self.subTest(args=args), self.assertRaises(ValueError):
                    historical.corregir_proveedor_historico(con, *args)
            con.execute("UPDATE facturas SET proveedor='ORIGINAL' WHERE id_factura=?", (linked[0],))
            con.commit()
            historical.corregir_proveedor_historico(con, community, period, invoice, ' IBERDROLA ')
            with self.assertRaises(ValueError):
                historical.corregir_proveedor_historico(con, community, period, invoice, 'OTRO')
            self.assertIsNone(con.execute('SELECT proveedor FROM facturas WHERE id_factura=?', (duplicate,)).fetchone()[0])
            self.assertFalse(historical.proveedores_historicos_pendientes(con, community))
        result = historical.regenerar_historico_revisado(self.database, community, self.root)
        self.assertTrue(result['ok'], result)
        path = Path(result['archivo'])
        self.assertEqual(official.parent / 'Historico' / official.name, path)
        self.assertEqual(official_bytes, official.read_bytes())
        LibreOfficeRecalculator().recalculate(path, self.root / 'recalculo')
        with closing(load_workbook(path, data_only=True)) as book:
            sheet = book['ELECTRICIDAD']
            row, = [c.row for c in sheet['J'] if c.value == 'IBERDROLA']
            self.assertEqual((100, 200, None, 100), tuple(sheet[f'{col}{row}'].value for col in 'EHNO'))

    def test_historical_review_without_case_preserves_correction_and_retries(self):
        from contextlib import closing
        import excel_generator as historical

        with closing(gestor_bd.conectar(str(self.database))) as con:
            community = gestor_bd.obtener_o_crear_comunidad(con, '901', 'Sólo histórico')
            period, first = self._old_supplier_invoice(con, community, provider='ENDESA')
            _, second = self._old_supplier_invoice(con, community, number='F-2', period=period, provider='ENDESA')
            import case_coherence
            blocked = historical.regenerar_historico_revisado(self.database, community, self.root)
            self.assertFalse(blocked['ok'])
            self.assertIn('CUPS ANTIGUO-F-2', str(blocked['errores']))
            def review_gaps(expected):
                gaps = [item for item in case_coherence.supply_findings(con, community, period) if not item.accepted]
                self.assertEqual(expected, len(gaps))
                for gap in gaps:
                    self.assertIn(':gap:', gap.key)
                    case_coherence.accept_supply(con, community, gap, 'Suministro temporal documentado')
            review_gaps(2)
            master = Path(historical.regenerar_historico_revisado(self.database, community, self.root)['archivo'])
            self.assertEqual(self.root / 'Excels_Maestros' / 'Comunidad_901.xlsx', master)
            before = master.read_bytes()
            con.execute('UPDATE facturas SET proveedor=NULL WHERE id_periodo=?', (period,))
            con.commit()
            historical.corregir_proveedor_historico(con, community, period, first, 'IBERDROLA')
            result = historical.regenerar_historico_revisado(self.database, community, self.root)
            self.assertFalse(result['ok'])
            self.assertIn('F-2', ' '.join(result['errores']))
            self.assertEqual(before, master.read_bytes())
            self.assertEqual([second], [r['id_factura'] for r in historical.proveedores_historicos_pendientes(con, community)])
            historical.corregir_proveedor_historico(con, community, period, second, 'ENDESA')
            review_gaps(1)  # Solo cambió el proveedor de la primera factura.
            result = historical.regenerar_historico_revisado(self.database, community, self.root)
            self.assertTrue(result['ok'], result)
            self.assertEqual(str(master), result['archivo'])

    def _historical_export(self, folder="historico"):
        from excel_generator import regenerar_excel_comunidad

        return regenerar_excel_comunidad(
            "901", ruta_bd=str(self.database), ruta_excels=self.root / folder,
            project_root=self.root,
        )

    def test_historical_single_year_workbook(self):
        from office_recalculation import LibreOfficeRecalculator
        from openpyxl import load_workbook

        community, case_id = self._prepare_case(invoice_fields={"ELECTRICIDAD": {
            "proveedor": "ENDESA", "fecha_inicio": "2026-04-25", "fecha_fin": "2026-05-05",
            "fecha_factura": "2026-05-07", "consumo_kwh": "100",
        }})
        workflow.run_generate_excel(
            self.database, id_case=case_id, active_community_id=community,
            project_root=self.root, output_root=self.root / "guiado",
        )
        result = self._historical_export()
        self.assertTrue(result["ok"], result)
        self.assertEqual(["2026"], result["periodos_volcados"])
        path = Path(result["archivo"])
        LibreOfficeRecalculator().recalculate(path, self.root / "recalculo")
        row = self._assert_invoice_season(path, (0, 100))
        book = load_workbook(path, data_only=True)
        try:
            self.assertEqual("ENDESA", book["ELECTRICIDAD"][f"J{row}"].value)
            self.assertEqual(200, book["ELECTRICIDAD"][f"H{row}"].value)
            self.assertIn("2026", [c.value for c in book["ELECTRICIDAD"]["A"]])
            self.assertIn("2026", [c.value for c in book["RESUMEN"][8]])
            self.assertEqual("PERIODO: EJERCICIO 2026 (01/01/2026 - 31/12/2026)",
                             book["ANALISIS 2026"]["G4"].value)
        finally:
            book.close()

    def test_historical_missing_supplier_preserves_master_until_corrected(self):
        from contextlib import closing
        from openpyxl import load_workbook

        community, case_id = self._prepare_case(period_name="2026-2026")
        result = self._historical_export()
        self.assertTrue(result["ok"], result)
        master = Path(result["archivo"])
        before = master.read_bytes()
        with closing(gestor_bd.conectar(str(self.database))) as con:
            period = expedient_service.get_case(con, case_id).period_id
            for supply, blank in (("ELECTRICIDAD", None), ("GAS", ""), ("AGUA", " \t ")):
                with self.subTest(supply=supply):
                    con.execute("UPDATE facturas SET proveedor=? WHERE tipo_suministro=?", (blank, supply))
                    con.commit()
                    for folder in ("historico", "nuevo"):
                        result = self._historical_export(folder)
                        self.assertFalse(result["ok"], result)
                        self.assertIsNone(result["archivo"])
                        self.assertEqual([period], result["periodos_pendientes_revision"])
                        message = " ".join(result["errores"])
                        for fragment in ("2026-2026", "falta el proveedor", f"F-{supply}", "2026-12-31"):
                            self.assertIn(fragment, message)
                    self.assertEqual(before, master.read_bytes())
                    self.assertFalse(list((self.root / "nuevo").glob("*.xlsx")))
                    self.assertFalse((master.parent / "backups").exists())
                    con.execute("UPDATE facturas SET proveedor='IBERDROLA' WHERE tipo_suministro=?", (supply,))
                    con.commit()
        result = self._historical_export()
        self.assertTrue(result["ok"], result)
        book = load_workbook(master)
        try:
            self.assertIn("IBERDROLA", [c.value for c in book["ELECTRICIDAD"]["J"]])
        finally:
            book.close()

    def test_historical_keeps_single_year_and_range_in_separate_columns(self):
        from contextlib import closing
        from openpyxl import load_workbook

        community, _ = self._prepare_case()
        with closing(gestor_bd.conectar(str(self.database))) as con:
            con.execute("INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin) "
                        "VALUES (?, '2027-2028', '2027-09-01', '2028-08-31')", (community,))
            con.commit()
        result = self._historical_export()
        self.assertTrue(result["ok"], result)
        book = load_workbook(result["archivo"])
        try:
            headers = {c.value: c.column for c in book["RESUMEN"][8] if c.value}
            self.assertEqual(headers["2026"] + 1, headers["2027-2028"])
            for period, name in (("2026", "ANALISIS 2026"), ("2027-2028", "ANALISIS 27-28")):
                refs = [row[0].value for row in book["RESUMEN"].iter_rows(
                    min_col=headers[period], max_col=headers[period])]
                self.assertTrue(any(f"'{name}'!" in str(value) for value in refs))
                self.assertIn(name, book.sheetnames)
        finally:
            book.close()

    def test_historical_pipeline_skips_letters_for_pending_period_only(self):
        from contextlib import closing
        from unittest.mock import patch
        import pipeline

        community, _ = self._prepare_case(period_name="2026-2026")
        with closing(gestor_bd.conectar(str(self.database))) as con:
            con.execute("UPDATE facturas SET proveedor=NULL WHERE tipo_suministro='ELECTRICIDAD'")
            con.execute("INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin) "
                        "VALUES (?, '2027-2028', '2027-09-01', '2028-08-31')", (community,))
            con.commit()
        routes = {key: self.root / key for key in ("logs", "entrada", "excels", "cartas")}
        for path in routes.values():
            path.mkdir()
        routes.update(bd=self.database, plantilla_cartas=self.root / "plantilla.docx")
        routes["plantilla_cartas"].touch()
        with patch.object(pipeline, "cargar_rutas", return_value=routes), patch.object(
            pipeline.carta_writer, "generar_todas_las_cartas", return_value={"ok": True}
        ) as letters:
            result = pipeline.procesar_todo("901", hacer_reparto=False)
        self.assertFalse(result["ok"])
        self.assertIn("falta el proveedor", " ".join(result["errores"]))
        self.assertEqual(["2027-2028"], [call.kwargs["nombre_periodo"] for call in letters.call_args_list])

    def _export_season_pair(self, winter_end=None):
        from excel_generator import regenerar_excel_comunidad
        from office_recalculation import LibreOfficeRecalculator

        community, case_id = self._prepare_case(period_name="2026-2026", invoice_fields={
            "ELECTRICIDAD": {"fecha_inicio": "2026-04-25", "fecha_fin": "2026-05-05",
                             "fecha_factura": "2026-05-07", "consumo_kwh": "100"},
            "GAS": {"fecha_inicio": "2026-05-25", "fecha_fin": "2026-06-05",
                    "fecha_factura": "2026-06-07"},
        })
        if winter_end:
            connection = gestor_bd.conectar(str(self.database))
            try:
                period = expedient_service.get_case(connection, case_id).period_id
                connection.execute(
                    """INSERT INTO period_parameters
                       (id_comunidad,id_periodo,parameter_key,text_value)
                       VALUES (?,?,'winter_season_end:ELECTRICIDAD',?)""",
                    (community, period, winter_end),
                )
                connection.commit()
            finally:
                connection.close()
        workflow.run_generate_excel(
            self.database, id_case=case_id, active_community_id=community,
            project_root=self.root, output_root=self.root / "guiado",
        )
        guided = next((self.root / "guiado" / "Excels_Maestros").glob("*.xlsx"))
        result = regenerar_excel_comunidad(
            "901", ruta_bd=str(self.database), ruta_excels=str(self.root / "historico"),
            project_root=self.root,
        )
        self.assertTrue(result["ok"], result)
        self.assertFalse(result["errores"], result)
        historical = Path(result["archivo"])
        LibreOfficeRecalculator().recalculate(historical, self.root / "recalculo-historico")
        return guided, historical

    def _assert_invoice_season(self, path, expected):
        from openpyxl import load_workbook

        book = load_workbook(path, data_only=True)
        try:
            sheet = book["ELECTRICIDAD"]
            rows = [row for row in range(1, sheet.max_row + 1)
                    if sheet[f"E{row}"].value == 100
                    and str(sheet[f"C{row}"].value)[:10] == "2026-04-25"
                    and str(sheet[f"D{row}"].value)[:10] == "2026-05-05"]
            self.assertEqual(1, len(rows), path)
            row = rows[0]
            self.assertEqual(expected, tuple(sheet[f"{col}{row}"].value or 0 for col in "NO"), path)
            return row
        finally:
            book.close()

    def test_both_exports_use_period_end_for_electricity(self):
        from openpyxl import load_workbook

        guided, historical = self._export_season_pair()
        for path, winter, summer, consumption in ((guided, "U", "V", "J"), (historical, "T", "U", "I")):
            with self.subTest(path=path):
                self._assert_invoice_season(path, (0, 100))
                book = load_workbook(path, data_only=True)
                try:
                    sheet = book["GAS"]
                    # En los dos diseños la entrada de gas precede a la fila de sumas.
                    row = next(c.row for c in sheet[consumption] if c.value == 1000)
                    self.assertEqual((0, 1000), (sheet[f"{winter}{row}"].value or 0,
                                                 sheet[f"{summer}{row}"].value))
                finally:
                    book.close()

    def test_both_exports_honor_community_period_override(self):
        for path in self._export_season_pair(winter_end="05-31"):
            with self.subTest(path=path):
                self._assert_invoice_season(path, (100, 0))

    def test_both_exports_honor_community_profile_calendar(self):
        profile_path = self.root / "config" / "modelo_excel" / "perfil_base.json"
        profile = json.loads(profile_path.read_text(encoding="utf-8"))
        profile["workbook_layout"]["tables"]["ELECTRICIDAD"]["season_columns"]["winter_end"] = "05-15"
        profile_path.write_text(json.dumps(profile, ensure_ascii=False), encoding="utf-8")
        for path in self._export_season_pair():
            with self.subTest(path=path):
                self._assert_invoice_season(path, (100, 0))

    def test_new_community_from_the_common_model_reaches_letters(self):
        community, case_id = self._prepare_case()
        common = dict(id_case=case_id, active_community_id=community, project_root=self.root)

        workflow.run_generate_excel(self.database, output_root=self.root / "salidas", **common)
        distribution = workflow.run_calculate_distribution(self.database, **common)
        concepts = workflow.available_case_letter_concepts(self.database, **common)
        letters = workflow.run_generate_letters(
            self.database, selected_concepts=tuple(key for key, _label in concepts), **common)

        from openpyxl import load_workbook
        book = load_workbook(next((self.root / "salidas" / "Excels_Maestros").glob("*.xlsx")))
        try:
            self.assertEqual("'ANALISIS'!$A$1:$L$88", book["ANALISIS"].print_area)
            self.assertEqual("ES0000000000000000GA", book["GAS"]["C5"].value)
        finally:
            book.close()

        connection = gestor_bd.conectar(str(self.database))
        try:
            results = connection.execute(
                """SELECT r.concept_key,p.codigo_vivienda,r.actual_cents,r.difference_cents
                   FROM owner_concept_results r JOIN propietarios p USING(id_propietario)
                   ORDER BY 1,2""").fetchall()
        finally:
            connection.close()
        for concept, total in distribution.concept_totals_cents.items():
            with self.subTest(concept=concept):
                self.assertEqual(total, sum(row[2] for row in results if row[0] == concept))
        variable = {row[1]: row[2] for row in results if row[0] == "acs_variable"}
        self.assertEqual(3 * variable["B-2"], variable["A-1"])  # 30 m³ frente a 10 m³

        self.assertEqual((2, ()), (letters.generated_count, letters.failures))
        from docx import Document
        files = sorted(Path(letters.output_path).glob("*.docx"))
        self.assertEqual(2, len(files))
        for path in files:
            document = Document(str(path))
            self.assertEqual(2, len(document.inline_shapes))
            from docx.table import Table
            paragraphs = "\n".join(document.element.body.xpath(".//w:t/text()"))
            expected, reading = ("Alto", "30 m³") if "A-1" in path.name else ("Bajo", "10 m³")
            self.assertIn(f"Su vivienda: {expected} ({reading})", paragraphs)
            [bands] = document.element.body.xpath(".//w:tbl[w:tr/w:tc/w:p/w:r/w:t='Bajo']")
            for row, name, pct in zip(Table(bands, document).rows, ("Bajo", "Medio", "Alto"), ("50 %", "0 %", "50 %")):
                self.assertEqual((row.cells[1].text, row.cells[2].text), (name, pct))
                selected = bool(row.cells[1]._tc.xpath("w:tcPr/w:shd[@w:fill='FDEDEF']"))
                self.assertEqual(name == expected, selected)
            self.assertIn("Coste real", document.inline_shapes[0]._inline.docPr.get("descr", ""))
            text = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
            self.assertIn("€", text)


if __name__ == "__main__":
    unittest.main()
