import json
import sys
import unittest
from pathlib import Path
from unittest.mock import Mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'core'))
import case_coherence
import case_readiness
import excel_export_service
from excel_profiles import load_profile
import tests.test_excel_export_service as fixtures


class CaseCoherenceTest(unittest.TestCase):
    _insert_normalized_inputs = fixtures.ExcelExportServiceTest._insert_normalized_inputs
    tearDown = fixtures.ExcelExportServiceTest.tearDown

    def setUp(self):
        fixtures.ExcelExportServiceTest.setUp(self)
        self.profile = load_profile('658_acs_v1', self.project_root)

    def report(self):
        return case_coherence.evaluate(self.connection, self.case_id, self.profile)

    def settings(self, **changes):
        settings = case_coherence.load_settings(self.connection, self.case_id)
        settings.update(changes)
        case_coherence.save_settings(self.connection, self.case_id, settings)

    def test_inventory_active_only_and_no_duplicate_contract(self):
        import supply_inventory as inv
        db, cid = self.connection, self.community_id
        item = dict(kind='AGUA', point='A 2', cadence='Irregular', provider='Proveedor',
                    starts='01/01/2025', ends='31/08/2025')
        inv.save(db, cid, **item)
        self.assertFalse(any(':inventory:' in f.key for f in self.report().findings))
        item.update(starts='01/09/2025', ends='01/05/2026')
        inv.save(db, cid, **item)
        findings = [f for f in self.report().findings if ':inventory:' in f.key]
        self.assertEqual(len(findings), 1)
        self.assertIn('A2', findings[0].message)
        self.assertIn('01/05/2026', findings[0].message)
        with self.assertRaises(ValueError):
            inv.save(db, cid, **item)
        db.execute("UPDATE facturas SET cups_o_referencia='A2' WHERE tipo_suministro='AGUA'")
        db.commit()
        self.assertTrue(any('Otro proveedor' in f.message for f in self.report().findings))
        db.execute("UPDATE facturas SET proveedor='PROVEEDOR' WHERE tipo_suministro='AGUA'")
        db.commit()
        self.assertFalse(any(':inventory:' in f.key for f in self.report().findings))

        db.execute("""UPDATE facturas SET fecha_inicio='2026-06-01',fecha_fin='2026-06-30'
                      WHERE tipo_suministro='AGUA'""")
        db.commit()
        self.assertTrue(any('fuera de vigencia' in f.message for f in self.report().findings))

    def test_inventory_rejects_stale_edit_and_cross_community(self):
        import supply_inventory as inv
        db, cid = self.connection, self.community_id
        item = dict(kind='GAS', point='ES' + '1'*16 + 'ZZ', cadence='Mensual',
                    provider='Original', starts='01/09/2025')
        inv.save(db, cid, **item)
        original = inv.entries(db, cid)[0]
        item['provider'] = 'Actual'
        inv.save(db, cid, original=original, **item)
        with self.assertRaises(ValueError):
            inv.save(db, cid, original=original, **item)
        with self.assertRaises(ValueError):
            inv.save(db, cid + 100, **item)

    def test_pdf_gas_wrong_invoice_ambiguity_and_changed_pdf(self):
        import gas_recovery as gas
        from unittest.mock import patch
        db, cid = self.connection, self.community_id
        db.execute("UPDATE facturas SET num_factura='GN20260101' WHERE tipo_suministro='GAS'")
        db.commit()
        row = gas.pending(db, cid)[0]
        pdf = self.root / 'gas.pdf'
        pdf.write_bytes(b'prueba')
        body = ('Número de factura: GN20260101\nPeriodo de facturación: del 01/09/2025 al 30/09/2025\n'
                'Consumo del periodo 110 kWh\nVolumen facturado 15 m³')
        with patch.object(gas, 'get_document_text') as read:
            for bad in (body.replace('GN20260101', 'GN20260102'), body.replace('110', '112'),
                        body.replace('30/09', '29/09'), body + '\nVolumen facturado 17 m³'):
                read.return_value.text = bad
                with self.assertRaises(ValueError):
                    gas.propose(db, row, pdf)
            read.return_value.text = body
            proposal = gas.propose(db, row, pdf)
            pdf.write_bytes(b'otro')
            with self.assertRaises(ValueError):
                gas.confirm(db, cid, proposal)
            pdf.write_bytes(b'prueba')
            db.execute("UPDATE facturas SET consumo_total=112 WHERE tipo_suministro='GAS'")
            db.commit()
            with self.assertRaises(ValueError):
                gas.confirm(db, cid, proposal)
        self.assertEqual(db.execute("SELECT COUNT(*) FROM invoice_components WHERE component_key='consumo_m3'").fetchone()[0], 0)

    def comparable(self, consumption=40):
        self.connection.execute("UPDATE facturas SET fecha_inicio='2025-09-01',fecha_fin='2026-08-31',consumo_total=? WHERE tipo_suministro='AGUA'", (consumption,))
        self.connection.commit()
        self.settings(comparisons=[dict(invoice_type='AGUA', reading_type='ACS',
                                       invoice_unit='m³', reading_unit='m3', cups='SINTETICO')])

    def duplicate(self, cups='SINTETICO', amount=100):
        cursor = self.connection.execute('''INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,
            cups_o_referencia,num_factura,fecha_inicio,fecha_fin,importe_total)
            VALUES (?,?, 'GAS',?,'G-2','2025-09-15','2025-10-15',?)''',
                                (self.community_id, self.period_id, cups, amount))
        self.connection.execute("UPDATE facturas SET fecha_factura='2025-10-15',dias_facturados=30,consumo_total=50,unidad_consumo='kWh',termino_variable=? WHERE id_factura=?", (amount, cursor.lastrowid))
        self.connection.executemany('INSERT INTO invoice_components(id_factura,component_key,amount,unit) VALUES (?,?,?,?)',
                                   [(cursor.lastrowid, key, value, 'EUR') for key, value in [('fixed', 0), ('variable', amount), ('total', amount)]])
        self.connection.commit()

    def test_overlapping_same_point_invoices_need_review(self):
        self.duplicate()
        self.assertTrue(any(f.key.startswith('overlap:') for f in self.report().pending))

    def test_invoice_and_its_full_credit_note_cancel_out_and_leave_the_rectified_one(self):
        # Factura, abono íntegro y factura rectificada del mismo tramo: las dos
        # primeras se anulan y la tercera queda sola, sin solape que revisar.
        for number, amount in (('F-1', 500), ('AB-1', -500), ('FR-1', 320)):
            cursor = self.connection.execute('''INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,
                cups_o_referencia,num_factura,fecha_inicio,fecha_fin,importe_total,termino_variable)
                VALUES (?,?, 'ELECTRICIDAD','PUNTO-X',?,'2026-03-31','2026-04-23',?,?)''',
                                    (self.community_id, self.period_id, number, amount, amount))
        self.connection.execute("""UPDATE facturas SET proveedor='Luz QA',unidad_consumo='kWh',
            consumo_total=importe_total WHERE cups_o_referencia='PUNTO-X'""")
        doc = self.connection.execute("""INSERT INTO source_documents(id_case,original_name,archived_path,
            sha256,document_kind,status) VALUES (?,'abono.pdf','abono.pdf','qa','invoice','validated')""",
            (self.case_id,)).lastrowid
        self.connection.execute("""INSERT INTO archivos_procesados(nombre_archivo,hash_md5,id_factura)
             SELECT ?, 'qa',id_factura FROM facturas WHERE num_factura='AB-1'""", (f"source_document:{doc}",))
        self.connection.executemany("""INSERT INTO extraction_candidates(id_document,field_name,value,source,validation_status)
            VALUES (?,?,?,'analysis','validated')""", [(doc,'ajuste_tipo','abono'),(doc,'ajuste_original','F-1')])
        replacement = self.connection.execute("""INSERT INTO source_documents(id_case,original_name,archived_path,
            sha256,document_kind,status) VALUES (?,'nueva.pdf','nueva.pdf','qa2','invoice','validated')""",
            (self.case_id,)).lastrowid
        self.connection.execute("""INSERT INTO archivos_procesados(nombre_archivo,hash_md5,id_factura)
             SELECT ?, 'qa2',id_factura FROM facturas WHERE num_factura='FR-1'""", (f"source_document:{replacement}",))
        self.connection.executemany("""INSERT INTO extraction_candidates(id_document,field_name,value,source,validation_status)
            VALUES (?,?,?,'analysis','validated')""", [(replacement,'ajuste_tipo','rectificativa'),
                                                      (replacement,'ajuste_original','F-1')])
        self.connection.commit()
        report = self.report()
        self.assertFalse([f.key for f in report.pending if f.key.startswith(('overlap:', 'adjustment:'))])
        self.assertTrue(any('se anulan entre sí' in note for note in report.notes))

        def errors():
            return excel_export_service.supply_review(self.connection, self.community_id, self.period_id)
        self.assertFalse(any('Solape' in item for item in errors()))
        self.assertFalse(any("Sin factura de sustitución" in msg for msg in errors()))
        self.connection.execute("UPDATE facturas SET cups_o_referencia='OTRO' WHERE num_factura='FR-1'")
        self.assertTrue(any("Sin factura de sustitución del 31/03/2026 al 23/04/2026" in msg for msg in errors()))
        self.connection.execute("""UPDATE facturas SET cups_o_referencia='PUNTO-X',fecha_inicio='2026-04-04'
                                   WHERE num_factura='FR-1'""")
        self.assertTrue(any("Sin factura de sustitución del 31/03/2026 al 03/04/2026" in msg for msg in errors()))
        self.connection.execute("UPDATE facturas SET fecha_inicio='2026-03-31' WHERE num_factura='FR-1'")
        self.connection.execute("UPDATE facturas SET consumo_total=500 WHERE num_factura='AB-1'")
        self.assertTrue(any('mismo signo' in item for item in errors()))
        self.connection.execute("UPDATE facturas SET proveedor='Otro',consumo_total=-500 WHERE num_factura='AB-1'")
        self.assertTrue(any('proveedor no coincide' in item for item in errors()))

    def test_water_bill_missing_one_block_is_flagged(self):
        """Recibo real: 150,23 € de desglose y 201,64 € de total; faltaba una cuota."""
        def flagged(total):
            self.connection.execute("""UPDATE facturas SET termino_fijo=46.94,termino_variable=103.29,
                importe_total=? WHERE tipo_suministro='AGUA'""", (total,))
            self.connection.commit()
            return any(f.key.startswith('invoice_components:') and 'AGUA' in f.message
                       for f in self.report().findings)
        self.assertTrue(flagged(201.64))
        self.assertFalse(flagged(165.25))  # sólo el 10 % de IVA

    def test_adjustment_chain_across_periods(self):
        def row(i, number, amount, period=1):
            return dict(id_factura=i, num_factura=number, importe_total=amount, ejercicio=str(period),
                        id_periodo=period, tipo_suministro='GAS', proveedor='Gas QA', cups_o_referencia='P1',
                        fecha_inicio='2025-01-01', fecha_fin='2025-01-31', consumo_total=amount,
                        termino_fijo=0, termino_variable=amount, unidad_consumo='kWh')
        rows = [row(1,'F1',121),row(2,'A1',-70),row(3,'A2',-51,2),row(4,'R1',100,2),row(5,'A3',-100,2)]
        links = {i: {'ajuste_original':{n}} for i,n in [(2,'F1'),(3,'F1'),(4,'F1'),(5,'R1')]}
        issues = []
        def check():
            issues.clear()
            return case_coherence._check_groups(rows, links, 2, lambda *args: issues.append(args), [])
        _, cancelled, _, _ = check()
        self.assertTrue({1,2,3}.issubset(cancelled))
        self.assertTrue(any("entre ejercicios" in item[1] for item in issues))
        rows[2]['importe_total'] = -60
        check()
        self.assertTrue(any("Exceso de 9,00" in item[1] and not item[-1] for item in issues))
        links[4]['ajuste_original'] = {'A3'}
        check()
        self.assertTrue(any("circular" in item[1] and not item[-1] for item in issues))

    def test_credit_signs_and_breakdown(self):
        import invoice_extractors as reader
        from lector_pdf import extraer_datos_factura
        for sign in ('-', '−', '- '):
            text = f"Potencia {sign}20,00 €\nEnergía {sign}80,00 €\nTOTAL FACTURA: {sign}121,00 EUR"
            self.assertEqual(float(reader._money_in(text.splitlines()[-1])[0][1]), -121)
            result = extraer_datos_factura(text, {"regex": {}})
            self.assertEqual((result["termino_fijo"], result["termino_variable"]), (-20, -80))

    def test_partial_credit_note_still_needs_review(self):
        for number, amount in (('F-1', 500), ('AB-1', -200)):
            self.connection.execute('''INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,
                cups_o_referencia,num_factura,fecha_inicio,fecha_fin,importe_total,termino_variable)
                VALUES (?,?, 'ELECTRICIDAD','PUNTO-X',?,'2026-03-31','2026-04-23',?,?)''',
                                    (self.community_id, self.period_id, number, amount, amount))
        self.connection.commit()
        self.assertTrue(any(f.key.startswith('overlap:') for f in self.report().pending))

    def test_distinct_supply_points_are_not_duplicates(self):
        self.duplicate(cups='OTRO PUNTO')
        self.assertFalse(any(f.key.startswith('overlap:') for f in self.report().pending))

    def test_unknown_supply_point_marks_possible_overlap(self):
        self.duplicate(cups=None)
        self.assertIn('Posible solape', self.report().pending[0].message)

    def test_shared_boundary_is_not_a_duplicate_day(self):
        self.duplicate()
        self.connection.execute("UPDATE facturas SET fecha_inicio='2025-09-30' WHERE num_factura='G-2'")
        self.assertEqual((), self.report().pending)

    def test_single_day_service_can_be_accepted_but_inverted_dates_cannot(self):
        self.duplicate(cups='OTRO PUNTO')
        self.connection.execute("UPDATE facturas SET fecha_inicio='2025-10-15' WHERE num_factura='G-2'")
        single = next(f for f in self.report().pending if f.key.startswith('invoice_single_day:'))
        self.assertTrue(single.can_accept)
        self.connection.execute("UPDATE facturas SET fecha_inicio='2025-10-20' WHERE num_factura='G-2'")
        inverted = next(f for f in self.report().pending if f.key.startswith('invoice_dates:'))
        self.assertFalse(inverted.can_accept)

    def test_services_do_not_need_confirmation_for_one_day_or_another_provider(self):
        for number, provider, start, end in (
            ('M-1', 'Contadores SA', '2025-09-01', '2025-09-30'),
            ('M-2', 'Calderas SL', '2025-09-15', '2025-10-15'),
            ('M-3', 'Calderas SL', '2025-12-25', '2025-12-25'),
        ):
            self.connection.execute('''INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,
                proveedor,num_factura,fecha_inicio,fecha_fin,importe_total)
                VALUES (?,?,'MANTENIMIENTO',?,?,?,?,20)''',
                                    (self.community_id, self.period_id, provider, number, start, end))
        self.connection.commit()
        self.assertEqual((), self.report().pending)
        self.connection.execute("UPDATE facturas SET proveedor='Calderas SL' WHERE num_factura='M-1'")
        self.assertTrue(any(f.key.startswith('overlap:') for f in self.report().pending))

    def test_previous_cups_missing_then_restored_by_new_supplier(self):
        old = self.connection.execute("""INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin)
            VALUES (?,'Anterior','2024-09-01','2025-08-31')""", (self.community_id,)).lastrowid
        self.connection.execute("""INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,proveedor,
            cups_o_referencia,importe_total) VALUES (?,?,'GAS','Antes','ES 0217 9000 0000 0001 AB',100)""",
            (self.community_id,old))
        def alerts():
            return [item for item in self.report().pending if ':missing:' in item.key]
        self.assertEqual(1, len(alerts()))
        self.assertIn('ES0217900000000001AB', alerts()[0].message)
        self.connection.execute("""UPDATE facturas SET proveedor='Ahora',cups_o_referencia='ES0217900000000001AB'
            WHERE id_periodo=? AND tipo_suministro='GAS'""", (self.period_id,))
        self.assertEqual([], alerts())
        self.connection.execute("UPDATE periodos SET fecha_inicio='2025-06-01' WHERE id_periodo=?", (old,))
        self.connection.execute("UPDATE facturas SET cups_o_referencia='OTRO' WHERE id_periodo=?", (self.period_id,))
        self.assertEqual([], alerts())

    def test_monthly_gap_including_february_and_short_boundary(self):
        self.duplicate()
        self.connection.execute("UPDATE facturas SET fecha_inicio='2025-09-01',fecha_fin='2026-01-31' WHERE num_factura='G-1'")
        self.connection.execute("UPDATE facturas SET fecha_inicio='2026-03-01',fecha_fin='2026-08-31' WHERE num_factura='G-2'")
        gaps = [item for item in self.report().pending if ':gap:' in item.key]
        self.assertEqual(1, len(gaps))
        self.assertIn('01/02/2026 al 28/02/2026', gaps[0].message)
        self.connection.execute("UPDATE facturas SET fecha_inicio='2026-02-02' WHERE num_factura='G-2'")
        self.assertTrue(any('01/02/2026 al 01/02/2026' in item.message for item in self.report().pending))
        self.connection.execute("UPDATE facturas SET fecha_inicio='2026-02-01' WHERE num_factura='G-2'")
        self.assertFalse(any(':gap:' in item.key for item in self.report().pending))

    def test_overlap_with_previous_exercise_needs_review_and_tracks_changes(self):
        db = self.connection
        old = db.execute("""INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin)
            VALUES (?,'Anterior','2024-09-01','2025-08-31')""",(self.community_id,)).lastrowid
        db.execute("""INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,num_factura,
                    cups_o_referencia,fecha_inicio,fecha_fin,importe_total)
                    VALUES (?,?,'GAS','ANTES','SINTETICO','2025-08-01','2025-08-31',100)""",
                    (self.community_id,old))
        db.execute("UPDATE facturas SET fecha_inicio='2025-08-15' WHERE num_factura='G-1'")
        db.commit()
        item, = [f for f in self.report().pending if ':cross:' in f.key]
        case_coherence.accept_supply(db, self.community_id, item, "Lecturas distintas verificadas")
        self.assertFalse(any(':cross:' in f.key for f in self.report().pending))
        db.execute("UPDATE facturas SET importe_total=108 WHERE num_factura='ANTES'")
        self.assertTrue(any(':cross:' in f.key for f in self.report().pending))
        db.execute("UPDATE facturas SET cups_o_referencia='OTRO' WHERE num_factura='ANTES'")
        self.assertFalse(any(':cross:' in f.key for f in self.report().pending))
        db.execute("UPDATE facturas SET cups_o_referencia='SINTETICO',fecha_fin='2025-08-15' WHERE num_factura='ANTES'")
        self.assertFalse(any(':cross:' in f.key for f in self.report().pending))

    def test_alias_provider_gap_and_partial_validity(self):
        from datetime import date
        import supply_inventory as inv
        self.assertNotEqual(inv._provider("Endesa"), inv._provider("Energía XXI"))
        self.assertNotEqual(inv._provider("Endesa"), inv._provider("Taller Endesa"))
        point = 'ES' + '1'*16 + 'ZZ'
        contract = dict(supply_id=1,kind='ELECTRICIDAD', point=point, provider='Endesa',
                        starts='2026-01-01', ends='2026-01-31', cadence='Mensual')
        row = dict(id_factura=1, num_factura='F1', tipo_suministro='ELECTRICIDAD', cups_o_referencia=point,
                   proveedor='Endesa Energía — Electricidad (formato general)', fecha_inicio='2026-01-01',
                   fecha_fin='2026-01-31')
        def check():
            return [msg for _, msg, _ in inv.checks([contract], [row], date(2026,1,1), date(2026,12,31))]
        self.assertEqual([],check())
        row['fecha_fin']='2026-01-11'
        self.assertIn('12/01/2026 al 31/01/2026',check()[0])
        contract['ends']='2026-01-10'
        self.assertIn('fuera de vigencia',check()[0])

    def test_complete_second_cups_cannot_cover_first(self):
        self.duplicate(cups='OTRO')
        self.connection.execute("UPDATE facturas SET fecha_inicio='2025-09-01',fecha_fin='2026-08-31' WHERE num_factura='G-2'")
        self.connection.commit()
        gaps = [item for item in self.report().pending if ':gap:' in item.key]
        self.assertEqual(1, len(gaps))
        self.assertIn('CUPS SINTETICO', gaps[0].message)
        self.assertIn('01/10/2025', gaps[0].message)
        self.connection.execute("UPDATE facturas SET fecha_fin='2026-08-31' WHERE num_factura='G-1'")
        self.assertFalse(any(':gap:' in item.key for item in self.report().pending))

    def test_missing_months_and_implausible_balance_are_warned(self):
        self.connection.execute("UPDATE facturas SET id_periodo=NULL WHERE tipo_suministro='GAS'")
        self.connection.execute(
            "UPDATE regularization_cases SET fecha_inicio='2025-09-01',fecha_fin='2026-08-31' WHERE id_case=?",
            (self.case_id,))
        self.connection.execute('''INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,
            num_factura,fecha_inicio,fecha_fin,importe_total)
            VALUES (?,?,'GAS','G-9','2025-09-01','2025-10-31',100)''', (self.community_id, self.period_id))
        self.connection.commit()

        warnings = case_coherence.plausibility_warnings(self.connection, self.case_id)

        self.assertIn('No hay facturas de GAS del 01/11/2025 al 31/08/2026.', warnings)

    def test_credit_without_document_needs_verified_link(self):
        self.duplicate(amount=-100)
        db = self.connection
        db.execute("""UPDATE facturas SET proveedor='Gas sintético',importe_total=-40,
            consumo_total=-44,termino_fijo=-8,termino_variable=-32,fecha_inicio='2025-09-01',
            fecha_fin='2025-09-30' WHERE num_factura='G-2'""")
        db.commit()
        item, = [f for f in self.report().pending if f.key.startswith("reference:")]
        self.assertFalse(item.can_accept)
        ident = int(item.key.split(':')[1])
        choice, = case_coherence.original_choices(db, self.community_id, ident).values()
        with self.assertRaises(ValueError):
            case_coherence.accept_supply(db, self.community_id, item, "Sin comprobar")
        case_coherence.bind_original(db, self.community_id, item, choice, "Verificado en papel")
        self.assertFalse(any(f.key.startswith("reference:") for f in self.report().pending))
        db.execute("UPDATE facturas SET importe_total=120 WHERE num_factura='G-1'")
        self.assertTrue(any("Cambió el abono" in f.message for f in self.report().pending))

    def test_overlap_can_be_accepted_with_an_audited_reason(self):
        self.duplicate()
        finding = self.report().pending[0]
        case_coherence.accept_finding(self.connection, self.case_id, self.profile, finding.key, 'Abono de la factura original')
        self.assertEqual((), self.report().pending)
        row = self.connection.execute("SELECT text_value FROM period_parameters WHERE parameter_key=?",
                                      (f'coherence_reviews:{self.case_id}',)).fetchone()
        record = json.loads(row[0])[0]
        self.assertEqual('Abono de la factura original', record['reason'])
        self.assertTrue(record['reviewed_at'])
        self.assertEqual('usuario_local', record['actor'])

    def test_changed_invoice_invalidates_acceptance(self):
        self.duplicate()
        case_coherence.accept_finding(self.connection, self.case_id, self.profile, self.report().pending[0].key, 'Rectificación verificada')
        self.connection.execute("UPDATE facturas SET importe_total=110 WHERE num_factura='G-2'")
        self.connection.commit()
        self.assertTrue(self.report().pending)

    def test_unrelated_changes_keep_the_acceptance(self):
        self.duplicate()
        case_coherence.accept_finding(self.connection, self.case_id, self.profile,
                                      self.report().pending[0].key, 'Rectificación verificada')
        signature = self.report().signature
        self.connection.execute('''INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,
            num_factura,fecha_inicio,fecha_fin,importe_total)
            VALUES (?,?,'MANTENIMIENTO','M-1','2025-11-01','2025-11-30',20)''',
                                (self.community_id, self.period_id))
        self.connection.execute("UPDATE propietarios SET coeficiente=coeficiente+0.5")
        self.connection.commit()
        self.assertNotEqual(signature, self.report().signature)
        self.assertFalse(any(f.key.startswith('overlap:') for f in self.report().pending))

    def test_stale_panel_cannot_accept_new_data_with_an_old_reason(self):
        self.duplicate()
        report = self.report()
        self.connection.execute("UPDATE facturas SET importe_total=110 WHERE num_factura='G-2'")
        self.connection.commit()
        with self.assertRaisesRegex(ValueError, 'datos cambiaron'):
            case_coherence.accept_finding(self.connection, self.case_id, self.profile,
                report.pending[0].key, 'Motivo referido al importe anterior', expected_signature=report.signature)
        self.assertTrue(self.report().pending)

    def test_relative_weights_are_normalised_without_requiring_100(self):
        self.connection.execute('UPDATE propietarios SET coeficiente=3')
        report = self.report()
        self.assertEqual((), report.pending)
        self.assertTrue(any('pesos relativos normalizados' in n for n in report.notes))

    def test_percentages_must_sum_100_and_cannot_be_waived(self):
        self.connection.execute('UPDATE propietarios SET coeficiente=49')
        self.connection.commit()
        self.settings(coefficient_mode='percent')
        finding = self.report().pending[0]
        self.assertEqual('coefficients_total', finding.key)
        with self.assertRaises(ValueError):
            case_coherence.accept_finding(self.connection, self.case_id, self.profile, finding.key, 'Aceptar igualmente')

    def test_correcting_coefficients_clears_percentage_blocker(self):
        owners = [r[0] for r in self.connection.execute('SELECT id_propietario FROM propietarios')]
        case_coherence.save_settings(self.connection, self.case_id, dict(coefficient_mode='percent'),
                                     {owners[0]: '30,0', owners[1]: '70%'})
        self.assertEqual((), self.report().pending)

    def test_same_unit_interval_and_point_are_compared(self):
        self.comparable()
        report = self.report()
        self.assertEqual((), report.pending)
        self.assertTrue(any('Dentro de la tolerancia' in n for n in report.notes))

    def test_large_consumption_difference_needs_review_and_changes_reopen_it(self):
        self.comparable(100)
        finding = self.report().pending[0]
        self.assertIn('viviendas 40', finding.message)
        case_coherence.accept_finding(self.connection, self.case_id, self.profile, finding.key, 'Consumo de zonas comunes revisado')
        self.assertEqual((), self.report().pending)
        self.connection.execute("UPDATE lecturas_vecino SET valor_acumulado=valor_acumulado+1 WHERE fecha_lectura='2026-08-31'")
        self.connection.commit()
        self.assertTrue(self.report().pending)

    def test_different_units_are_not_compared(self):
        self.comparable(100)
        self.settings(comparisons=[dict(invoice_type='AGUA', reading_type='ACS', invoice_unit='m3', reading_unit='kWh')])
        self.assertEqual((), self.report().pending)
        self.assertTrue(any('no comparable' in n for n in self.report().notes))

    def test_invalid_invoice_consumption_requires_correction(self):
        self.comparable()
        self.connection.execute("UPDATE facturas SET consumo_total='ilegible' WHERE tipo_suministro='AGUA'")
        finding = self.report().pending[0]
        self.assertTrue(finding.key.startswith('consumption_invalid:'))
        self.assertFalse(finding.can_accept)

    def test_partial_invoice_period_is_not_prorated(self):
        self.comparable(100)
        self.connection.execute("UPDATE facturas SET fecha_fin='2026-05-31' WHERE tipo_suministro='AGUA'")
        self.assertEqual((), self.report().pending)
        self.assertTrue(any('No se prorratea' in n for n in self.report().notes))

    def test_carry_forward_uses_the_same_consumption_as_distribution(self):
        self.comparable(15)
        self.connection.execute("UPDATE lecturas_vecino SET valor_acumulado=0,estado='estimado',metodo_estimacion='carry_forward_zero' WHERE id_propietario=(SELECT MIN(id_propietario) FROM propietarios) AND fecha_lectura='2026-08-31'")
        report = self.report()
        self.assertEqual((), report.pending)
        self.assertTrue(any('viviendas 15' in n for n in report.notes))

    def test_unapproved_estimation_blocks_comparison(self):
        self.comparable()
        self.connection.execute("UPDATE lecturas_vecino SET estado='estimado',metodo_estimacion='manual' WHERE fecha_lectura='2026-08-31'")
        finding = self.report().pending[0]
        self.assertIn('sin aprobación', finding.message)
        self.assertFalse(finding.can_accept)

    def test_review_does_not_modify_database_and_readiness_routes_to_it(self):
        self.duplicate()
        before = self.connection.total_changes
        self.report()
        report = case_readiness.evaluate_case_readiness(self.connection, self.case_id, self.project_root)
        self.assertTrue(any(b.action == 'review_coherence' for b in report.blockers))
        self.assertEqual(before, self.connection.total_changes)

    def test_direct_export_cannot_bypass_overlap_review(self):
        self.duplicate()
        recalculator = Mock()
        with self.assertRaisesRegex(excel_export_service.ExportBlockedError, 'coherencia'):
            excel_export_service.generate_official_excel(self.connection, id_case=self.case_id,
                project_root=self.project_root, output_root=self.output_root, recalculator=recalculator)
        recalculator.recalculate.assert_not_called()
        self.assertEqual(0, self.connection.execute('SELECT COUNT(*) FROM excel_export_runs').fetchone()[0])

    def test_invalid_configuration_does_not_change_coefficients(self):
        owner = self.connection.execute('SELECT id_propietario FROM propietarios LIMIT 1').fetchone()[0]
        for tolerance in ('NaN', '-1', '101', 'mal'):
            with self.subTest(tolerance=tolerance), self.assertRaises(ValueError):
                case_coherence.save_settings(self.connection, self.case_id,
                    dict(consumption_tolerance_percent=tolerance), {owner: '30'})
        self.assertEqual(50, self.connection.execute('SELECT coeficiente FROM propietarios WHERE id_propietario=?', (owner,)).fetchone()[0])

    def test_empty_reason_cannot_accept_an_overlap(self):
        self.duplicate()
        with self.assertRaises(ValueError):
            case_coherence.accept_finding(self.connection, self.case_id, self.profile, self.report().pending[0].key, ' ')
        self.assertTrue(self.report().pending)
