"""Comprueba los borradores mediante el ejecutable construido y un buzón simulado."""
import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path

import pdfplumber

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests"))
from test_mail_service import MailServiceTest, generate_case_letters


def pdf_digest(letters, amount):
    pdf = letters.output_path / "CARTA_A-1_ANA_VECINA.pdf"
    with pdfplumber.open(pdf) as document:
        assert len(document.pages) == 1
        assert amount in " ".join(document.pages[0].extract_text().split())
    return hashlib.sha256(pdf.read_bytes()).hexdigest()


def simulate(exe, fixture, run, label, expected=None, reason=""):
    report = fixture.root / (label + ".json")
    subprocess.run([str(exe), "--self-test-mail-draft", fixture.database_path,
                    str(run.id_mail_run), str(report)], check=True, timeout=90,
                   cwd=fixture.root, env={**os.environ, "REGULARIZACIONES_HOME": str(fixture.root)})
    data = json.loads(report.read_text(encoding="utf-8"))
    assert data["blocked"] == (expected is None), data
    assert data["sent"] == ([] if expected is None else [expected]), data
    assert reason in data["reason"].lower(), data
    print(label, json.dumps(data, ensure_ascii=False), flush=True)


def check(exe, change):
    suite = MailServiceTest("test_eml_records_missing_email_and_attaches_corresponding_pdf")
    try:
        suite.setUp()
        f = suite.fixture
        con = f.connection
        old = suite._prepare()
        digest = pdf_digest(suite.letters, "109,00 €")
        address = "ana@example.org"
        simulate(exe, f, old, change + "-control", {"to": address, "sha256": digest})
        if change == "saldo":
            con.executemany("""UPDATE owner_concept_results SET actual_cents=actual_cents+?,
                difference_cents=difference_cents+? WHERE id_propietario=? AND id_periodo=?
                AND concept_key='acs_variable'""",
                [(-1000, -1000, f.owner_one, f.period_id), (1000, 1000, f.owner_two, f.period_id)])
            con.commit()
            simulate(exe, f, old, "saldo-corregido-antes-de-regenerar", reason="saldo")
            con.execute("UPDATE regularization_cases SET estado='reconciled' WHERE id_case=?", (f.case_id,))
            f._refresh_validated_export()
            con.commit()
            current = generate_case_letters(f.database_path, id_case=f.case_id, project_root=f.root)
            assert not current.failures, current.failures
            assert current.id_letter_run != suite.letters.id_letter_run
            new_digest = pdf_digest(current, "99,00 €")
            assert new_digest != digest
            digest = new_digest
            con.execute("UPDATE regularization_cases SET estado='deliveries_generated' WHERE id_case=?", (f.case_id,))
            con.commit()
            simulate(exe, f, old, "saldo-regenerado-borrador-antiguo", reason="vigente")
            print("PDF de Ana comprobado: 109,00 € en la carta anterior y 99,00 € en la nueva.", flush=True)
        else:
            address = "ana.corregida@example.org"
            con.execute("UPDATE propietarios SET email=? WHERE id_propietario=?", (address, f.owner_one))
            con.commit()
            simulate(exe, f, old, "correo-corregido-borrador-antiguo", reason="correo")
        fresh = suite._prepare()
        assert old.id_mail_run != fresh.id_mail_run
        simulate(exe, f, fresh, change + "-borrador-nuevo", {"to": address, "sha256": digest})
        assert con.execute("SELECT COUNT(*) FROM mail_deliveries WHERE status='sent'").fetchone()[0] == 0
    finally:
        suite.doCleanups()


def check_water(exe, partial=False):
    import shutil
    import sqlite3
    from contextlib import closing
    from openpyxl import load_workbook
    from test_excel_export_service import ExcelExportServiceTest

    fixture = ExcelExportServiceTest()
    fixture.setUp()
    try:
        con = fixture.connection
        for code, old in (("1 11", "P1-A"), ("11 1", "P1-B")):
            con.execute("UPDATE propietarios SET codigo_vivienda=? WHERE codigo_vivienda=?", (code, old))
        con.execute("""UPDATE lecturas_vecino SET estado='estimado',metodo_estimacion='counter_reset_manual',
            approved_by='Prueba Windows',approved_at='2026-09-01T10:00:00'
            WHERE fecha_lectura='2026-08-31' AND id_propietario IN
            (SELECT id_propietario FROM propietarios WHERE codigo_vivienda='1 11')""")
        con.execute("DELETE FROM period_parameters WHERE parameter_key='extraordinary_expense_actual'")
        for key, amount in (("acs_fixed_billed", 105), ("acs_variable_billed", 159)):
            con.execute("UPDATE period_parameters SET numeric_value=? WHERE parameter_key=?", (amount, key))
        con.commit()
        shutil.copy2(ROOT / "plantillas/Plantilla_Cartas.docx", fixture.project_root / "plantillas")
        with closing(load_workbook(fixture.template)) as book:
            book["ANALISIS"]["H64"] = "=GAS!K10+SUM(ELECTRICIDAD!F10:F21)+AGUA!U10"
            book["ANALISIS"]["J64"] = "=GAS!L10+SUM(ELECTRICIDAD!G10:G21)+AGUA!T10"
            book.save(fixture.template)
        from test_source_preview import write_pdf
        write_pdf(fixture.root / "gas-qa.pdf", [["FACTURA DE GAS", "Número de factura: GN20260101",
            "CUPS: ES" + "0" * 16 + "ZZ", "Periodo de facturación: del 01/09/2025 al 30/09/2025",
            "Consumo del periodo 159 kWh", "Volumen facturado 15 m³", "TOTAL FACTURA: 100,00 EUR"]])
        shutil.copy2(ROOT / "config/proveedores.json", fixture.project_root / "config")
        for file, title, number, sign, ref in (
            ("cargo", "FACTURA DE ELECTRICIDAD", "EN20250901", "", ""),
            ("abono", "FACTURA DE ABONO", "AB20250902", "−", "Anula EN20250901"),
        ):
            lines = [title, "Emisor: Endesa Energía SA Unipersonal",
                "CIF A81948077", "DATOS DE LA FACTURA", f"Número de factura: {number}",
                "Fecha de factura: 09/10/2025", "Periodo de facturación: del 01/09/2025 al 30/09/2025",
                "CUPS: ES" + "1" * 16 + "ZZ", f"Consumo total {sign}120 kWh", f"Potencia {sign}20,00 €",
                f"Energía {sign}80,00 €", f"Base imponible: {sign}100,00 EUR", f"IVA: {sign}21,00 EUR",
                f"TOTAL FACTURA: {sign}121,00 EUR", ref]
            if partial and sign:
                second = lines[:8] + ["Consumo total −36 kWh", "Potencia −6,00 €", "Energía −24,00 €",
                             "Base imponible: −30,00 EUR", "IVA: −6,30 EUR", "TOTAL FACTURA: −36,30 EUR", ref]
                second[4] = "Número de factura: AB20250903"
                second[5] = "Fecha de factura: 10/10/2025"
                write_pdf(fixture.root / "abono2.pdf", [second])
                lines[8:] = ["Consumo total −24 kWh", "Potencia −4,00 €", "Energía −16,00 €",
                             "Base imponible: −20,00 EUR", "IVA: −4,20 EUR",
                             "TOTAL FACTURA: −24,20 EUR", ref]
            print("PDF ENSAYO", lines, flush=True)
            write_pdf(fixture.root / (file + ".pdf"), [lines])
        root = fixture.root / "ensayo-agua"
        run = subprocess.run([str(exe), "--self-test-water", str(fixture.case_id)] + (["--partial-credit"] if partial else []),
                             cwd=fixture.root, timeout=240,
                             env={**os.environ, "REGULARIZACIONES_HOME": str(fixture.root / "aislado")})
        if (root / "error.txt").exists():
            raise RuntimeError((root / "error.txt").read_text(encoding="utf-8"))
        run.check_returncode()
        report = json.loads((root / "control.json").read_text(encoding="utf-8"))
        print("INVENTARIO", report["inventory"], flush=True)
        assert report["inventory"]["gas"] == [15, 159, 100] and not report["inventory"]["irregular"]
        print("BLOQUEOS FACTURAS", report["invoice_checks"], flush=True)
        assert len(report["invoice_checks"]) == 7
        assert 'ES' + '0' * 16 + 'ZZ sin facturas' in report['invoice_checks'][1]
        assert report['invoice_checks'][2].endswith('del 01/10/2025 al 31/10/2025.')
        assert ' ni ' not in report['invoice_checks'][2]
        assert all(t in report["invoice_checks"][0] for t in ("ANT-23", "consumo", "término variable"))
        meters = report["meters"]
        print("INTERVALOS", meters["intervalos"], flush=True)
        assert meters["intervalos"] == [
            [["resolved", "open", "resolved"], [107, 8], "averiado"],
            [["resolved", "resolved", "resolved"], [107, 213], "ok"],
        ]
        print("CONTADORES", meters, flush=True)
        first, last = meters["grupo"]
        assert first[0] == {"1 11": 100, "11 1": 213}
        assert len(first[1]) == 1 and first[1][0].startswith("reading.1 11.ACS|")
        assert last == [{"1 11": 107, "11 1": 213}, []]
        assert meters["consumos_grupo"] == [7, 13]
        for preview in meters["previas"]:
            print("VISTA PREVIA", preview, flush=True)
        assert len(meters["previas"]) == 4
        assert meters["interfaz"] == [107.5, "counter_reset_manual", "usuario_local", 0]
        for day in ("2026-08-29", "2026-08-30", "2026-08-31"):
            assert meters["rectificada_" + day] == [True, False, False, 0, 150, "real", 50]
            assert meters["tercera_" + day] == [True, ["READING_CONFLICT"], 150, "real"]
        early = meters["2026-08-29"]
        assert early["reparto"] == early["excel"]
        assert "Revisa el cierre de ACS de la vivienda 1 11 del 2026-08-29" in early["excel"]
        for day, value, method in (("2026-08-15", 100, "carry_forward_zero"),
                                   ("2026-08-29", 100, "carry_forward_decrease"),
                                   ("2026-08-30", 5, None), ("2026-08-31", 0, None)):
            result = meters[day]
            assert result["revision"] and result["incidencia"] == "COUNTER_RESET"
            assert result["abiertas"] == 1 and not result["reaplicar"]
            assert result["guardado"] == [value, method]
            assert "incidencias abiertas" in result["bloqueo"]
            assert result["aprobado"] == 107
            if day in {"2026-08-29", "2026-08-30"}:
                assert result["recuperacion"] == [True, False, 0, 50]
        assert len(report["blocks"]) == 6 and report["blocks"][-2:] == [["metodo", "reparto"], ["metodo", "cartas"]], report
        assert meters["consumo_cero"] == [0, 0] and "positiva" in meters["todos_cero"]
        assert meters["bajada_100_95"] == [False, 100, "carry_forward_decrease"]
        assert meters["reinicio_100_5"] and "incidencias abiertas" in meters["bloqueo"]
        assert meters["cambio_aprobado"] == [112, "counter_reset_manual", 12]
        with closing(load_workbook(report["excel"], data_only=True)) as book:
            energy = [[book["ELECTRICIDAD"][f"{col}{row}"].value for col in "EFGH"] for row in range(10, 13 if partial else 15)]
            print("ABONO EXCEL kWh fijo variable total", energy, flush=True)
            if partial:
                assert [[round(v,2) for v in r] for r in energy] == [
                    [120,24.2,96.8,121],[-24,-4.84,-19.36,-24.2],[-36,-7.26,-29.04,-36.3]], energy
                for name, result in report["inventory"]["casos31"].items():
                    print("CONTROL 31", name, result, flush=True)
            else:
                assert sorted(energy) == sorted([[120,24.2,96.8,121],[-120,-24.2,-96.8,-121]]*2 +
                                                [[250,25,75,100]]), energy
            water = [book["AGUA"][cell].value for cell in ("U10", "T10", "R10")]
            totals = [book["ANALISIS"][cell].value for cell in ("H64", "J64", "H66", "J66")]
            print("AGUA fijo/variable/total", water, "ANALISIS", totals, "BLOQUEOS", report["blocks"])
            assert water == [20, 40, 60]
            assert [round(v, 2) for v in totals] == ([52.1, 168.4, 105, 159] if partial else [65, 195, 105, 159])
        with closing(sqlite3.connect(root / "prueba.db")) as db:
            amounts = db.execute("""SELECT p.codigo_vivienda, SUM(r.billed_cents), SUM(r.actual_cents),
                SUM(r.difference_cents) FROM owner_concept_results r JOIN propietarios p USING(id_propietario)
                GROUP BY p.id_propietario ORDER BY p.id_propietario""").fetchall()
        print("REPARTO vivienda, cobrado, real, saldo en céntimos", amounts)
        expected = ([("1 11", 15188, 13130, -2058), ("11 1", 11212, 8920, -2292)] if partial else
                    [("1 11", 15188, 15438, 250), ("11 1", 11212, 10562, -650)])
        assert amounts == expected, amounts
        folder = Path(report["pdf"])
        assert len(list(folder.glob("*.pdf"))) == 2
        for home, _, _, balance in expected:
            code = home.replace(" ", "_")
            label = "a pagar" if balance > 0 else "a su favor"
            value = f"{abs(balance)/100:.2f}".replace(".", ",")
            path = next(folder.glob(f"CARTA_{code}_*.pdf"))
            with pdfplumber.open(path) as pdf:
                text = " ".join(pdf.pages[0].extract_text().lower().split())
                assert len(pdf.pages) == 1 and label in text and value + " €" in text, (len(pdf.pages), text)
                print("PDF", code, value, label, len(pdf.pages), "página")
    finally:
        fixture.tearDown()


if __name__ == "__main__":
    exe = Path(sys.argv[1]).resolve(strict=True)
    check_water(exe)
    check_water(exe, partial=True)
    for change in ("saldo", "correo"):
        check(exe, change)
