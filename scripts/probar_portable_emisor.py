"""Ensayo del ejecutable por su interfaz en un escritorio Windows de GitHub."""
import json
import os
import shutil
import sqlite3
import subprocess
import sys
import time
from contextlib import closing
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "soporte-gui" / "scripts"), str(ROOT / "tests"), str(ROOT / "core")]
import ensayo_portable_incoherencias as gui
import pdfplumber
import win32clipboard
from app_paths import ApplicationPaths
import expedient_service
import gestor_bd
import office_settings
from test_source_preview import write_pdf
from test_scan_workflow import write_boiler_invoice, write_lift_invoice


def click_step(root, number, label):
    left = gui.bounds(root)[0]

    def in_sidebar(rows):
        for row in rows:
            nav = [(text, x, y) for text, x, y in row if x < left + 210]
            if any(word in {"paso", "siguiente", "reevaluar", "anadir"} for word, x, y in nav):
                continue
            for word, x, y in nav:
                if word in {gui.norm(label), number + gui.norm(label)}:
                    return x, y
    gui.click(gui.find(root, label, in_sidebar), label)


def primary_button(dialog):
    """Ubica el único botón relleno del diálogo, incluso si el escritorio escala su texto."""
    import numpy as np
    from PIL import ImageColor
    from ui_moderna import C

    left, top, width, height = gui.bounds(dialog)
    pixels = np.asarray(gui.ImageGrab.grab(bbox=(left, top, left + width, top + height)).convert("RGB"))
    mask = np.zeros((height, width), dtype=bool)
    for color in (*C["primario"], *C["primario_hover"]):
        mask |= (pixels == ImageColor.getrgb(color)).all(axis=2)
    # El botón contiguo sólo tiene un borde y texto.
    rows = np.flatnonzero(mask[:, :width // 2].sum(axis=1) > 65)
    if len(rows) < 10:
        return None
    y = rows[len(rows) // 2]
    xs = np.flatnonzero(mask[y, :width // 2])
    return left + int(np.median(xs)), top + int(y)


def scan(process, root, path):
    click_step(root, "1", "Fuentes")
    dialog = gui.wait(lambda: gui.window(process.pid, "Añadir fuentes"), "diálogo de fuentes")
    gui.click(gui.wait(lambda: primary_button(dialog), "botón principal de Añadir fuentes"), "Añadir archivos")
    picker = gui.wait(lambda: gui.window(process.pid, "Seleccionar fuentes"), "selector de PDF")
    time.sleep(.5)
    gui.mouse.hotkey("alt", "n")
    gui.mouse.hotkey("ctrl", "a")
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardText(str(path), gui.win32con.CF_UNICODETEXT)
    finally:
        win32clipboard.CloseClipboard()
    gui.mouse.hotkey("ctrl", "v")
    gui.mouse.press("enter")
    result = gui.wait(lambda: gui.window(process.pid, "Fuentes analizadas"), "lectura de " + path.name, 150)
    gui.win32gui.PostMessage(result, gui.win32con.WM_CLOSE, 0, 0)
    gui.wait(lambda: not gui.win32gui.IsWindow(result), "cierre del resumen")


def verify(database, case_id, filename, expected):
    with closing(sqlite3.connect(database.as_uri() + "?mode=ro", uri=True)) as con:
        con.row_factory = sqlite3.Row
        doc = con.execute("""SELECT id_document,provider_key,eligibility_status,eligibility_reason
                             FROM source_documents WHERE id_case=? AND original_name=?""",
                          (case_id, filename)).fetchone()
        assert doc is not None, filename
        issues = [dict(row) for row in con.execute("""SELECT code,detected_value,message FROM review_issues
                    WHERE id_document=? AND status='open' ORDER BY id_issue""", (doc["id_document"],))]
        learned = [tuple(row) for row in con.execute(
            "SELECT tax_id,provider_key FROM provider_learned_tax_ids ORDER BY tax_id")]
        count = con.execute("SELECT COUNT(*) FROM facturas").fetchone()[0]
    result = dict(archivo=filename, documento=dict(doc), incidencias=issues, cifs_aprendidos=learned, facturas=count)
    print(json.dumps(result, ensure_ascii=False), flush=True)
    assert all(cif != "B00000018" for cif, _ in learned), result
    assert doc["provider_key"] == expected, result
    provider_issues = [issue for issue in issues if issue["code"] == "PROVIDER_UNKNOWN"]
    if expected is None:
        assert (doc["eligibility_status"], doc["eligibility_reason"]) == ("review_required", "provider_unknown"), result
        assert len(provider_issues) == 1 and count == 0, result
        suggestion = "Tiersan" if filename == "Tiersan marzo.pdf" else None
        assert provider_issues[0]["detected_value"] == suggestion, result
    else:
        assert not provider_issues, result
    return result


def create_fixture(scenario):
    paths = ApplicationPaths.resolve()
    temp = Path(os.environ["RUNNER_TEMP"]).resolve()
    assert paths.home == gui.HOME and temp in paths.home.parents and not paths.home.exists()
    paths.prepare()
    gestor_bd.crear_bd(str(paths.database))
    with closing(gestor_bd.conectar(str(paths.database))) as con:
        community = gestor_bd.obtener_o_crear_comunidad(con, "QA01", "Comunidad de prueba")
        case = expedient_service.create_case(con, community, name="2026", start_date=date(2026, 1, 1),
                                             end_date=date(2026, 12, 31))
        expedient_service.link_case_to_period(con, case.id_case)
        office_settings.save_office_settings(con, office_settings.OfficeSettings(name="Despacho de prueba"))
        if scenario == "dos-cif":
            from source_analysis import learn_custom_issuer
            from provider_registry import load_provider_registry
            registry = load_provider_registry(paths.home / "config" / "proveedores.json")
            learned = learn_custom_issuer(con, "Taller Uno SL\nCIF B00000018", "Taller Uno SL", registry)
            assert learned == "B00000018"
        con.commit()
    folder = gui.OUT / "facturas-sinteticas"
    folder.mkdir(exist_ok=True)
    if scenario == "dos-cif":
        pdf = folder / "Dos CIF.pdf"
        write_pdf(pdf, [["Taller Dos SL", "CIF B00000026", "FACTURA", "Número de factura: FX2026003",
                         "Fecha de factura: 25/03/2026", "Periodo de facturación: del 01/03/2026 al 25/03/2026",
                         "Subcontratista CIF B00000018", "Base imponible: 100,00 EUR",
                         "IVA: 21,00 EUR", "TOTAL FACTURA: 121,00 EUR"]])
        with pdfplumber.open(pdf) as original:
            printed = original.pages[0].extract_text()
            assert "B00000026" in printed and "B00000018" in printed
        return paths.database, case.id_case, [(pdf, None)]

    if scenario == "schindler":
        samples = [
            ("Repuesto.pdf", "Taller de Prueba SL", "B00000018", 3, "repuesto para ascensor Schindler", None),
            ("Revision.pdf", "Taller de Prueba SL", "B00000018", 4, "ajuste de puertas", None),
            ("Control.pdf", "Schindler, S.A.", "A50001726", 5, "repuesto para ascensor Schindler", "SCHINDLER"),
        ]
        inputs = []
        for name, issuer, tax_id, month, description, expected in samples:
            pdf = folder / name
            write_lift_invoice(pdf, issuer, tax_id, month, description)
            with pdfplumber.open(pdf) as original:
                printed = original.pages[0].extract_text()
                assert issuer in printed and tax_id in printed and description in printed
                assert "Emisor:" not in printed
            inputs.append((pdf, expected))
        return paths.database, case.id_case, inputs

    if scenario == "calderas":
        inputs = [(folder / "Marzo.pdf", None), (folder / "Mayo.pdf", "MANTENIMIENTOS_ZARAGOZA")]
        for pdf, expected in inputs:
            write_boiler_invoice(pdf, known_issuer=bool(expected))
            with pdfplumber.open(pdf) as original:
                printed = original.pages[0].extract_text()
                assert "MANTENIMIENTO DE SALAS DE CALDERAS" in printed and "Emisor:" not in printed
                assert ("Instalaciones Zaragoza" in printed) == bool(expected)
                assert ("B99091316" if expected else "B00000018") in printed
        return paths.database, case.id_case, inputs

    fixtures = [("Tiersan marzo.pdf", "Taller de Prueba SL", "B00000018", 3, None),
                ("Abril.pdf", "Taller de Prueba SL", "B00000018", 4, None),
                ("Control.pdf", "Emisor: Tiersan", "B00000026", 5, "TIERSAN")]
    inputs = []
    for name, issuer, cif, month, expected in fixtures:
        pdf = folder / name
        write_pdf(pdf, [[issuer, "CIF " + cif, "FACTURA", f"Número de factura: QA202600{month}",
                         f"Fecha de factura: 25/0{month}/2026",
                         f"Periodo de facturación: del 01/0{month}/2026 al 25/0{month}/2026",
                         "Servicio contratado", "Base imponible: 100,00 EUR",
                         "IVA: 21,00 EUR", "TOTAL FACTURA: 121,00 EUR"]])
        with pdfplumber.open(pdf) as original:
            printed = original.pages[0].extract_text()
            assert issuer in printed and cif in printed and ("Tiersan" in printed) == bool(expected)
        inputs.append((pdf, expected))
    return paths.database, case.id_case, inputs


def reanalyse_workshop(process, root, database, case_id, filename, original):
    right = gui.bounds(root)[0] + 210

    def action(rows):
        sidebar = [[word for word in row if word[1] < right] for row in rows]
        button = gui.phrase(sidebar, "Reevaluar fuentes")
        if button:
            return button
        # En Herramientas, este botón está entre Coherencia e Historial.
        above = gui.phrase(sidebar, "Coherencia")
        below = gui.phrase(sidebar, "Historial")
        if above and below and below[1] > above[1]:
            return (above[0] + below[0]) / 2, (above[1] + below[1]) / 2

    folder = database.parent / "backups"
    before = set(folder.glob("*.db.json"))
    gui.click(gui.find(root, "herramienta Reevaluar fuentes", action), "Reevaluar fuentes")
    done = gui.wait(lambda: gui.window(process.pid, "Fuentes reevaluadas"), "reanálisis terminado", 120)
    messages = []
    gui.win32gui.EnumChildWindows(done, lambda hwnd, _: messages.append(gui.win32gui.GetWindowText(hwnd)) or True, None)
    if not any("1 factura detectada" in message for message in messages):
        gui.find(done, "factura detectada", lambda rows: gui.phrase(rows, "factura detectada"))
    gui.capture(done, "reanalisis-factura-taller")
    gui.win32gui.PostMessage(done, gui.win32con.WM_CLOSE, 0, 0)
    gui.wait(lambda: not gui.win32gui.IsWindow(done), "cierre del resultado del reanálisis")
    manifests = [json.loads(p.read_text(encoding="utf-8")) for p in set(folder.glob("*.db.json")) - before]
    assert any(m["reason"] == "before_reanalysis" for m in manifests), manifests
    after = verify(database, case_id, filename, None)
    assert after["documento"]["id_document"] == original["documento"]["id_document"]
    after["resumen_portable"] = "1 factura detectada"
    print("TRAS REANALIZAR", json.dumps(after, ensure_ascii=False), flush=True)
    return after


def historical_export_button(rows):
    direct = gui.phrase(rows, "Regenerar Excel") or gui.phrase(rows, "Regenerar")
    if direct:
        return direct
    # El perfil limpio muestra dos etiquetas consecutivas encima del botón. Su
    # distancia da la escala real de Tk en ese escritorio, incluso con zoom.
    intro = next((row for row in rows if "lasfacturas" in gui.join(row) and "ejercicios" in gui.join(row)), None)
    note = next((row for row in rows if "nohayunperfil" in gui.join(row) and "comunidad" in gui.join(row)), None)
    if not intro or not note:
        return None
    gap = note[0][2] - intro[0][2]
    if gap < 12:
        return None
    # Las etiquetas usan 6 px de margen y el botón 4 px por lado.
    x = note[0][1] + gap
    y = note[0][2] + gap * 38 / 40
    print("Etiquetas del histórico:", intro[0], note[0], "punto del botón:", x, y, flush=True)
    return x, y


def check_historical_workbook(process, root, *, positive):
    from openpyxl import load_workbook

    book = gui.HOME / "Excels_Maestros" / "Historico" / "Comunidad_QA01.xlsx"
    assert book.is_file() == positive, "El primer Excel debe crearse en el perfil limpio"
    before = book.stat().st_mtime_ns if positive else None
    gui.click(gui.find(root, "herramienta Coherencia", lambda rows: gui.phrase(rows, "Coherencia")), "Coherencia")
    dialog = gui.wait(lambda: gui.window(process.pid, "Coherencia y facturas históricas"), "diálogo del histórico")
    gui.win32gui.SetWindowPos(dialog, 0, 4, 6, 0, 0,
                              gui.win32con.SWP_NOSIZE | gui.win32con.SWP_NOZORDER | gui.win32con.SWP_NOACTIVATE)
    gui.click(gui.find(dialog, "botón de regenerar el histórico", historical_export_button),
              "Regenerar Excel histórico")
    gui.wait(lambda: book.is_file() and book.stat().st_mtime_ns != before, "Excel histórico nuevo", 90)
    snapshot = gui.OUT / ("historico-con-control.xlsx" if positive else "historico-factura-pendiente.xlsx")
    shutil.copyfile(book, snapshot)
    with closing(load_workbook(snapshot)) as wb:
        sheet = wb["OTROS GASTOS"]
        values = []
        for tab in wb:
            for row in tab.iter_rows():
                for cell in row:
                    if cell.value is not None or cell.comment:
                        values.append(str(cell.value or "") + " " + (cell.comment.text if cell.comment else ""))
        assert not any("A260301" in value or "Taller de Prueba" in value for value in values)
        assert not any(value.strip() in {"317.02", "317,02"} for value in values)
        result = dict(archivo=snapshot.name, factura_ajena_en_excel=False)
        if positive:
            header = next(cell for cell in sheet[5] if str(cell.value).strip() == "2026")
            cell = sheet.cell(10, header.column)
            assert cell.value == 217.80 and cell.comment, (cell.value, cell.coordinate)
            comment = cell.comment.text
            assert len(comment.splitlines()) == 1 and "Instalaciones Zaragoza" in comment and "F260009" in comment, comment
            result.update(celda=f"{sheet.title}!{cell.coordinate}", importe=cell.value, comentario=comment)
        else:
            assert not any("instalaciones zaragoza" in value.casefold() for value in values)
    print("EXCEL HISTÓRICO", json.dumps(result, ensure_ascii=False), flush=True)
    gui.win32gui.PostMessage(dialog, gui.win32con.WM_CLOSE, 0, 0)
    gui.wait(lambda: not gui.win32gui.IsWindow(dialog), "cierre del histórico")
    return result


def check_electricity_scans(process, root, database):
    from openpyxl import load_workbook

    cases = [(1, ["Consumo periodo anterior 800 kWh", "Consumo total 120 kWh"], 120),
             (2, ["Consumo del periodo 1 234 kWh"], 1234),
             (3, ["Consumo del periodo −80 kWh"], -80)]
    for month, lines, expected in cases:
        pdf = gui.OUT / "facturas-sinteticas" / f"Consumo{month}.pdf"
        number = f"EN2026010{month}"
        write_pdf(pdf, [["FACTURA DE ELECTRICIDAD", "Emisor: Endesa Energía SA Unipersonal",
                         "CIF A81948077", "DATOS DE LA FACTURA", f"Número de factura: {number}",
                         f"Fecha de factura: 28/0{month}/2026",
                         f"Periodo de facturación: del 01/0{month}/2026 al 28/0{month}/2026",
                         *lines, "Potencia 20,00 €", "Energía 80,00 €", "Base imponible: 100,00 EUR",
                         "IVA: 21,00 EUR", "TOTAL FACTURA: 121,00 EUR"]])
        with pdfplumber.open(pdf) as original:
            printed = original.pages[0].extract_text()
            assert all(line in printed for line in lines), printed
        scan(process, root, pdf)
        with closing(sqlite3.connect(database.as_uri() + "?mode=ro", uri=True)) as con:
            rows = con.execute("SELECT consumo_total, unidad_consumo FROM facturas WHERE num_factura=?",
                               (number,)).fetchall()
            print("LECTURA PDF", number, lines, rows, flush=True)
            if rows != [(expected, "kWh")]:
                raise AssertionError((number, rows, con.execute(
                    "SELECT code,message FROM review_issues WHERE status='open'").fetchall()))
    import case_coherence
    with closing(gestor_bd.conectar(str(database))) as con:
        community, period = con.execute("""
            SELECT c.id_comunidad, p.id_periodo FROM comunidades c
            JOIN periodos p USING(id_comunidad)
            WHERE c.codigo='QA01' AND p.fecha_inicio='2026-01-01'
        """).fetchone()
        gap, = case_coherence.supply_findings(con, community, period)
        print("HUECO DE CONTROL", gap.message, flush=True)
        assert ':gap:ELECTRICIDAD:' in gap.key and not gap.accepted
        assert '29/03/2026 al 31/12/2026' in gap.message
        case_coherence.accept_supply(con, community, gap, "Fin del suministro de prueba el 28/03/2026")
    check_historical_workbook(process, root, positive=True)
    with closing(load_workbook(gui.OUT / "historico-con-control.xlsx", data_only=True)) as wb:
        sheet = wb["ELECTRICIDAD"]
        for month, lines, expected in cases:
            cells = [row[4] for row in sheet.iter_rows(min_col=1, max_col=5)
                     if isinstance(row[1].value, date) and row[1].value.date() == date(2026, month, 28)]
            print("EXCEL kWh", lines, [(cell.coordinate, cell.value) for cell in cells], flush=True)
            assert [cell.value for cell in cells] == [expected], lines

    for suffix, number, usage, variable, field in (
        ("Rectificada", "EN20260101", "Consumo total 150 kWh", True, "consumo_total"),
        ("Ilegible", "EN20260902", "Consumo del periodo ilegible", True, "consumo_kwh"),
        ("Parcial", "EN20260903", "Consumo total 90 kWh", False, "termino_variable"),
    ):
        pdf = gui.OUT / "facturas-sinteticas" / f"{suffix}.pdf"
        write_pdf(pdf, [["FACTURA DE ELECTRICIDAD", "Emisor: Endesa Energía SA Unipersonal",
                         "CIF A81948077", "DATOS DE LA FACTURA", f"Número de factura: {number}",
                         "Fecha de factura: 28/01/2026",
                         "Periodo de facturación: del 01/01/2026 al 28/01/2026",
                         usage, "Potencia 20,00 €" if variable else "Potencia 100,00 €",
                         "Energía 80,00 €" if variable else "Detalle no disponible",
                         "Base imponible: 100,00 EUR", "IVA: 21,00 EUR", "TOTAL FACTURA: 121,00 EUR"]])
        scan(process, root, pdf)
        with closing(sqlite3.connect(database.as_uri() + "?mode=ro", uri=True)) as con:
            issues = con.execute("""SELECT r.code,r.field_name FROM review_issues r
                JOIN source_documents d ON d.id_document=r.id_document
                WHERE d.original_name=? AND r.status='open'""", (pdf.name,)).fetchall()
            saved = con.execute("SELECT consumo_total FROM facturas WHERE num_factura=?", (number,)).fetchall()
            print("REVISION PDF", pdf.name, issues, saved, flush=True)
            assert field in [key for code, key in issues], issues
            assert saved == ([(120,)] if suffix == "Rectificada" else []), saved


def check_repairs():
    from openpyxl import load_workbook

    subprocess.run([str(gui.EXE), "--self-test-repairs"], cwd=gui.OUT, check=True, timeout=90)
    rows = []
    with closing(load_workbook(gui.OUT / "amortizaciones.xlsx", data_only=True)) as book:
        sheet = book["OTROS GASTOS"]
        for row, total, last in ((13, 37047, 7411), (14, 17994, 3598), (15, 3, 1), (16, -3, -1)):
            amounts = [round(sheet[f"{col}{row}"].value * 100) for col in "HIJKL"]
            assert round(sheet[f"F{row}"].value * 100) == total == sum(amounts), amounts
            assert amounts[-1] == last
            if abs(total) == 3:
                assert amounts == [last, 0, last, 0, last], amounts
            rows.append(dict(fila=row, cuotas_centimos=amounts, suma_centimos=sum(amounts)))
    with closing(load_workbook(gui.OUT / "amortizaciones.xlsx")) as book:
        official = book["OTROS GASTOS"]
        assert [official[f"F{i}"].value for i in range(17, 24)] == [500] + [None] * 6
        annual = [official[f"{col}17"].value for col in "HIJKL"]
        assert annual == [100] * 5, annual
        gas = book["GAS"]
        terms = [gas["J12"].value, gas["K12"].value, gas["L12"].value]
        assert terms == [24.2, 96.8, "=SUM(J12:K12)"], terms
        print("CONTROL R-42", annual, "GAS", terms, "plazo 5 a 2 detectado", flush=True)
        sheet = book["HISTÓRICO"]
        assert "Factura M-1" in sheet["A1"].value
        assert [sheet[f"F{i}"].value for i in range(6, 11)] == [None, None, 500, None, None]
        assert sheet["F15"].value == 500 and sheet["G15"].data_type == "f"
        assert sheet["F16"].data_type == "f"
        solar = book["ANALISIS"]["H26"].value
        assert solar == "=SUM('HISTÓRICO'!F8:F10)", solar
        light = book["ELECTRICIDAD"]
        amounts = [light[f"{col}12"].value for col in ("E", "F", "G", "H", "L", "O")]
        assert amounts == [200, 24.2, 96.8, 121, "=G12/E12", "=E12"], amounts
        print("SOLAR", sheet["F8"].value, solar, "ELECTRICIDAD", amounts, flush=True)
        print("HISTÓRICO", sheet["A1"].value, "R-43 solar", sheet["F8"].value,
              "R-42 caldera", sheet["F9"].value, "reparación", sheet["F15"].value, flush=True)
    print("AMORTIZACIONES", rows, flush=True)
    return rows


def run():
    gui.OUT.mkdir(parents=True, exist_ok=True)
    gui.pytesseract.pytesseract.tesseract_cmd = os.environ["TESSERACT_CMD"]
    scenario = os.environ.get("QA_CASO", "tiersan")
    boilers = scenario == "calderas"
    database, case_id, inputs = create_fixture(scenario)
    gui.screen_mode()
    process = subprocess.Popen([str(gui.EXE)], cwd=gui.EXE.parent)
    root = None
    try:
        root = gui.wait(lambda: gui.window(process.pid, "Regularizaci", prefix=True), "ventana del portable", 90)
        gui.win32gui.ShowWindow(root, gui.win32con.SW_MAXIMIZE)
        time.sleep(1)
        results = []
        for pdf, expected in inputs:
            scan(process, root, pdf)
            results.append(verify(database, case_id, pdf.name, expected))
            if pdf.name in {"Tiersan marzo.pdf", "Marzo.pdf", "Repuesto.pdf", "Dos CIF.pdf"}:
                click_step(root, "2", "Validar")
                detail = gui.wait(lambda: gui.window(process.pid, "Resolver incidencia"), "revisión del proveedor")
                label = "Tiersan" if scenario == "tiersan" else "Proveedor sin identificar"
                gui.find(detail, "revisión abierta", lambda rows: gui.phrase(rows, label)
                         or gui.phrase(rows, "Revisa el dato pendiente"))
                gui.capture(detail, "revision-" + scenario)
                gui.win32gui.PostMessage(detail, gui.win32con.WM_CLOSE, 0, 0)
                gui.wait(lambda: not gui.win32gui.IsWindow(detail), "cierre sin confirmar al proveedor")
            if scenario == "schindler" and pdf.name == "Repuesto.pdf":
                results[-1]["tras_reanalizar"] = reanalyse_workshop(process, root, database, case_id, pdf.name, results[-1])
            if boilers:
                results[-1]["excel"] = check_historical_workbook(process, root, positive=expected is not None)
        if scenario == "dos-cif":
            with closing(sqlite3.connect(database.as_uri() + "?mode=ro", uri=True)) as con:
                known = con.execute("SELECT tax_id,provider_name FROM provider_custom_issuers").fetchall()
                assert known == [("B00000018", "Taller Uno SL")], known
                print("CIF propios tras escanear", known, flush=True)
            results[-1]["amortizaciones"] = check_repairs()
        if scenario == "schindler":
            assert results[-1]["documento"]["eligibility_status"] == "eligible" and results[-1]["facturas"] == 1
        if boilers:
            with closing(sqlite3.connect(database.as_uri() + "?mode=ro", uri=True)) as con:
                rows = con.execute("SELECT num_factura, importe_total FROM facturas").fetchall()
                assert rows == [("F260009", 217.80)], rows
                pending = con.execute("""SELECT COUNT(*) FROM review_issues r JOIN source_documents d
                    ON d.id_document=r.id_document WHERE d.original_name='Marzo.pdf'
                    AND r.code='PROVIDER_UNKNOWN' AND r.status='open'""").fetchone()[0]
                assert pending == 1
            check_electricity_scans(process, root, database)
        (gui.OUT / "resultado.json").write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        gui.ImageGrab.grab().save(gui.OUT / "fallo.png")
        last = gui.OUT / "ultima-lectura.txt"
        if last.is_file():
            print(last.read_text(encoding="utf-8"), flush=True)
        print("Ventana activa:", gui.win32gui.GetWindowText(gui.win32gui.GetForegroundWindow()), flush=True)
        raise
    finally:
        if root and gui.win32gui.IsWindow(root):
            gui.win32gui.PostMessage(root, gui.win32con.WM_CLOSE, 0, 0)
        try:
            process.wait(timeout=12)
        except subprocess.TimeoutExpired:
            process.terminate()
            process.wait(timeout=10)


def inspeccionar_abonos():
    from types import SimpleNamespace
    import case_coherence
    from excel_export_service import supply_review
    import hashlib

    gui.OUT.mkdir(parents=True, exist_ok=True)
    gui.pytesseract.pytesseract.tesseract_cmd = os.environ["TESSERACT_CMD"]
    db, case_id, _ = create_fixture("calderas")
    folder = gui.OUT / "facturas-sinteticas"
    scenario = os.environ["QA_CASO"]
    inputs, results = [], []
    def invoice(name, number, title="FACTURA DE ELECTRICIDAD", kwh=120, sign="", month=1, ref=""):
        path = folder / (name + ".pdf")
        lines = [title, "Emisor: Endesa Energía SA Unipersonal", "CIF A81948077",
                 "DATOS DE LA FACTURA", f"Número de factura: {number}",
                 f"Fecha de factura: 28/0{month}/2026",
                 f"Periodo de facturación: del 01/0{month}/2026 al 28/0{month}/2026",
                 f"Consumo total {kwh} kWh", f"Potencia {sign}20,00 €", f"Energía {sign}80,00 €",
                 f"Base imponible: {sign}100,00 EUR", f"IVA: {sign}21,00 EUR", f"TOTAL FACTURA: {sign}121,00 EUR"]
        write_pdf(path, [lines + ([ref] if ref else [])])
        with pdfplumber.open(path) as original:
            printed = original.pages[0].extract_text()
            print("ORIGINAL", name, printed.replace("\n"," | "), flush=True)
            assert lines[-1] in printed
        inputs.append(path)

    if scenario == "tiersan":
        for i, sign in enumerate(("-", "−", "- "), 1):
            invoice(f"Signo{i}", f"AB2026010{i}", "FACTURA DE ABONO", -120, sign, i)
    elif scenario == "schindler":
        with closing(gestor_bd.conectar(str(db))) as con:
            con.execute("""INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,proveedor,
                num_factura,fecha_factura,fecha_inicio,fecha_fin,dias_facturados,consumo_total,
                unidad_consumo,termino_fijo,termino_variable,importe_total)
                SELECT id_comunidad,id_periodo,'ELECTRICIDAD','Proveedor distinto QA','OT20260010',
                '2026-01-28','2026-01-01','2026-01-28',28,120,'kWh',20,80,121
                FROM regularization_cases WHERE id_case=?""", (case_id,))
            con.commit()
        invoice("Ajeno","AB20260019","NOTA DE ABONO",-120,"-",ref="Anula EN20260099")
    elif scenario == "dos-cif":
        invoice("Original","EN20260101")
        invoice("Abono","AB20260020","FACTURA DE ABONO",120,"-",ref="Anula EN20260101")
    else:
        invoice("Original","EN20260101")
        inputs.append(Path(shutil.copyfile(inputs[0], folder / "Otro nombre.pdf")))
        invoice("Reimpresion","EN20260101",ref="Copia para el cliente")
        invoice("Nueva serie","RE20260022","FACTURA RECTIFICATIVA",150,ref="Sustituye a EN20260101")

    gui.screen_mode()
    process = subprocess.Popen([str(gui.EXE)], cwd=gui.EXE.parent)
    root = None
    try:
        root = gui.wait(lambda: gui.window(process.pid, "Regularizaci", prefix=True), "ventana del portable", 90)
        gui.win32gui.ShowWindow(root, gui.win32con.SW_MAXIMIZE)
        time.sleep(1)
        for pdf in inputs:
            scan(process, root, pdf)
            with closing(gestor_bd.conectar(str(db))) as con:
                rows = [tuple(r) for r in con.execute("""SELECT num_factura,proveedor,consumo_total,
                    termino_fijo,termino_variable,importe_total FROM facturas ORDER BY id_factura""")]
                issues = [tuple(r) for r in con.execute("""SELECT d.original_name,r.code,r.field_name
                    FROM review_issues r JOIN source_documents d USING(id_document) WHERE r.status='open'""")]
                docs = [tuple(r) for r in con.execute("SELECT original_name,status,document_kind FROM source_documents")]
                result = dict(file=pdf.name, sha=hashlib.sha256(pdf.read_bytes()).hexdigest()[:12],
                              invoices=rows, issues=issues, documents=docs)
                print("AUDITORIA", result, flush=True)
                results.append(result)
            if scenario == "calderas" and pdf.name == "Reimpresion.pdf":
                exportar(process, root, "copias", results)
        with closing(gestor_bd.conectar(str(db))) as con:
            community, period = con.execute("SELECT id_comunidad,id_periodo FROM regularization_cases").fetchone()
            profile = SimpleNamespace(key="QA", version=1, source_sha256="QA", concepts=())
            report = case_coherence.evaluate(con, case_id, profile)
            print("COHERENCIA", [f.message for f in report.pending], report.notes, flush=True)
            if scenario == "tiersan":
                assert [r[5] for r in rows] == [-121] * 3 and all(r[3:5] == (-20, -80) for r in rows), rows
            for item in case_coherence.supply_findings(con, community, period):
                if scenario == "tiersan" and item.key.startswith("adjustment:") and item.can_accept:
                    case_coherence.accept_supply(con, community, item, "Abono aislado verificado con el PDF de prueba")
                if ':gap:ELECTRICIDAD:' in item.key and '29/03/2026' in item.message:
                    case_coherence.accept_supply(con, community, item, "Fin del ensayo en marzo")
            errors = supply_review(con, community, period)
            print("CONTROL HISTORICO", errors, flush=True)
        if scenario == 'tiersan':
            assert not errors, errors
        else:
            assert errors and any(item.key.startswith("overlap:") for item in report.pending), (errors, report)
        exportar(process, root, scenario, results)
        assert bool(results[-1].get("excel")) == (scenario == "tiersan"), results
        if scenario == "tiersan":
            assert [r[2:6] for r in results[-1]["rows"]] == [(-120,-24.2,-96.8,-121)] * 3
        if scenario == "calderas":
            copies = next(item for item in results if item.get('excel') == 'copias')
            assert [r[2:6] for r in copies['rows']] == [(120,24.2,96.8,121)]
        (gui.OUT / "abonos.json").write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        gui.ImageGrab.grab().save(gui.OUT / "fallo.png")
        raise
    finally:
        if root and gui.win32gui.IsWindow(root):
            gui.win32gui.PostMessage(root, gui.win32con.WM_CLOSE, 0, 0)
        try:
            process.wait(timeout=12)
        except subprocess.TimeoutExpired:
            process.terminate()


def exportar(process, root, label, results):
    from openpyxl import load_workbook
    book = gui.HOME / "Excels_Maestros" / "Historico" / "Comunidad_QA01.xlsx"
    before = book.stat().st_mtime_ns if book.exists() else None
    gui.click(gui.find(root, "herramienta Coherencia", lambda rows: gui.phrase(rows, "Coherencia")), "Coherencia")
    dialog = gui.wait(lambda: gui.window(process.pid, "Coherencia y facturas históricas"), "diálogo del histórico")
    gui.win32gui.SetWindowPos(dialog, 0, 4, 6, 0, 0,
                              gui.win32con.SWP_NOSIZE | gui.win32con.SWP_NOZORDER | gui.win32con.SWP_NOACTIVATE)
    gui.click(gui.find(dialog, "botón de regenerar el histórico", historical_export_button),
              "Regenerar Excel histórico")
    for _ in range(90):
        time.sleep(1)
        if book.is_file() and book.stat().st_mtime_ns != before:
            snapshot = gui.OUT / (label + ".xlsx")
            shutil.copyfile(book, snapshot)
            with closing(load_workbook(snapshot, data_only=True)) as wb:
                cells = [(r[1].row, str(r[1].value), r[4].value, r[5].value, r[6].value, r[7].value, r[9].value)
                         for r in wb["ELECTRICIDAD"].iter_rows(max_col=10) if isinstance(r[1].value, date)]
            print("AUDITORIA EXCEL", label, cells, flush=True)
            results.append(dict(excel=label, rows=cells))
            break
    else:
        gui.capture(dialog, "sin-excel-" + label)
        print("SIN EXCEL NUEVO", label, flush=True)
    gui.win32gui.PostMessage(dialog, gui.win32con.WM_CLOSE, 0, 0)
    gui.wait(lambda: not gui.win32gui.IsWindow(dialog), "cierre del histórico")


def inspeccionar_periodos():
    from types import SimpleNamespace
    import case_coherence
    import supply_inventory
    from excel_export_service import supply_review
    gui.OUT.mkdir(parents=True, exist_ok=True)
    gui.pytesseract.pytesseract.tesseract_cmd = os.environ["TESSERACT_CMD"]
    db, case_id, _ = create_fixture("calderas")
    folder = gui.OUT / "facturas-sinteticas"
    scenario = os.environ["QA_CASO"]
    inputs, results = [], []
    point = 'ES' + '1' * 16 + 'ZZ'
    provider = 'Endesa Energía — Electricidad (formato general)'
    def invoice(num, start, end, issued, usage):
        path = folder / (num + ".pdf")
        lines = ["FACTURA DE ELECTRICIDAD", "Emisor: Endesa Energía SA Unipersonal", "CIF A81948077",
                 "DATOS DE LA FACTURA", f"Número de factura: {num}", "Fecha de factura: " + issued,
                 "CUPS: " + point, f"Periodo de facturación: del {start} al {end}",
                 f"Consumo total {usage} kWh", "Potencia 20,00 €", "Energía 80,00 €",
                 "Base imponible: 100,00 EUR", "IVA: 21,00 EUR", "TOTAL FACTURA: 121,00 EUR"]
        write_pdf(path, [lines])
        print("ORIGINAL", lines, flush=True)
        inputs.append(path)

    with closing(gestor_bd.conectar(str(db))) as con:
        community, period = con.execute("SELECT id_comunidad,id_periodo FROM regularization_cases").fetchone()
        def contract(start,end,name=provider):
            supply_inventory.save(con,community,kind="ELECTRICIDAD",point=point,provider=name,
                                  cadence="Mensual",starts=start,ends=end)
        def seed(pid, start, end, name):
            con.execute("""INSERT INTO facturas(id_comunidad,id_periodo,tipo_suministro,proveedor,
                cups_o_referencia,num_factura,fecha_factura,fecha_inicio,fecha_fin,dias_facturados,consumo_total,
                unidad_consumo,termino_fijo,termino_variable,importe_total)
                VALUES (?,?,'ELECTRICIDAD',?,?,'OT20250001',?,?,?, ?,90,'kWh',10,40,60.5)""",
                (community,pid,name,point,end,start,end,(date.fromisoformat(end)-date.fromisoformat(start)).days))
            con.commit()
        if scenario=="tiersan":
            old=con.execute("""INSERT INTO periodos(id_comunidad,nombre,fecha_inicio,fecha_fin)
                            VALUES (?,'2025','2025-01-01','2025-12-31')""",(community,)).lastrowid
            seed(old,"2025-12-01","2025-12-31",provider)
            invoice("EN20260001","15/12/2025","15/01/2026","20/01/2026",310)
        elif scenario=="schindler":
            contract("01/01/2026","15/01/2026","Anterior QA")
            contract("16/01/2026","31/01/2026")
            seed(period,"2026-01-01","2026-01-05","Anterior QA")
            invoice("EN20260002","16/01/2026","31/01/2026","02/02/2026",160)
        elif scenario=="dos-cif":
            contract("01/01/2026","15/01/2026")
            invoice("EN20260003","01/01/2026","31/01/2026","02/02/2026",310)
        else:
            contract("01/01/2026","31/01/2026","Endesa")
            invoice("EN20260004","01/01/2026","31/01/2026","02/02/2026",310)
    gui.screen_mode()
    process = subprocess.Popen([str(gui.EXE)], cwd=gui.EXE.parent)
    root = None
    try:
        root = gui.wait(lambda: gui.window(process.pid, "Regularizaci", prefix=True), "ventana del portable", 90)
        gui.win32gui.ShowWindow(root, gui.win32con.SW_MAXIMIZE)
        time.sleep(1)
        for pdf in inputs:
            scan(process, root, pdf)
        with closing(gestor_bd.conectar(str(db))) as con:
            rows = [tuple(r) for r in con.execute("""SELECT id_periodo,num_factura,proveedor,fecha_inicio,fecha_fin,
                    consumo_total,importe_total FROM facturas ORDER BY id_factura""")]
            issues = [tuple(r) for r in con.execute("SELECT code,field_name FROM review_issues WHERE status='open'")]
            print("AUDITORIA",scenario,rows,issues,flush=True)
            profile=SimpleNamespace(key="QA", version=1, source_sha256="QA", concepts=())
            report=case_coherence.evaluate(con,case_id,profile)
            print("COHERENCIA", [f.message for f in report.pending],report.notes,flush=True)
            print("CONTROL HISTORICO",supply_review(con,community,period),flush=True)
            expected = {"tiersan":"solape entre ejercicios", "dos-cif":"fuera de vigencia",
                        "schindler":"06/01/2026 al 15/01/2026"}.get(scenario)
            problems = supply_review(con, community, period)
            assert not issues and len(rows) == (2 if scenario in ("tiersan", "schindler") else 1), rows
            if expected:
                assert any(expected in msg for msg in problems), problems
                assert any(expected in f.message for f in report.pending)
            else:
                assert not problems, problems
            results.append(dict(rows=rows,issues=issues))
        exportar_periodos(process,root,scenario,results)
        def change_end(end, name=provider):
            with closing(gestor_bd.conectar(str(db))) as con:
                original = supply_inventory.entries(con, community)[0]
                supply_inventory.save(con, community, kind="ELECTRICIDAD", point=point, provider=name,
                                      cadence="Mensual", starts=original["starts"], ends=end, original=original)
                problems = supply_review(con, community, period)
                print("CAMBIO",name,end,problems,flush=True)
                return problems

        if scenario=="calderas":
            change_end("31/01/2026")
            exportar_periodos(process, root, "nombre_completo", results)
        if scenario=="dos-cif":
            change_end("28/02/2026")
            invoice("EN20260005","21/02/2026","28/02/2026","02/03/2026",80)
            scan(process, root, inputs[-1])
            with closing(gestor_bd.conectar(str(db))) as con:
                problems = supply_review(con,community,period)
                print("HUECO 20",problems,flush=True)
                assert any("01/02/2026 al 20/02/2026" in msg for msg in problems)
            exportar_periodos(process, root, "hueco20", results)
            problems = change_end("21/03/2026")
            assert any("01/03/2026 al 21/03/2026" in msg and "01/02/2026 al 20/02/2026" in msg for msg in problems)
            exportar_periodos(process, root, "hueco21", results)
        if scenario=="schindler":
            problems = change_end("05/01/2026","Anterior QA")
            assert any("Sin contrato del 06/01/2026 al 15/01/2026" in msg for msg in problems)
            exportar_periodos(process, root, "sin_contrato", results)
            with closing(gestor_bd.conectar(str(db))) as con:
                item, = case_coherence.supply_findings(con, community, period)
                case_coherence.accept_supply(con, community, item, "Interrupción documentada en el ensayo")
                con.commit()
                assert not supply_review(con, community, period)
            exportar_periodos(process, root, "justificado", results)
        (gui.OUT / "periodos.json").write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding="utf-8")
    finally:
        if root and gui.win32gui.IsWindow(root):
            gui.win32gui.PostMessage(root, gui.win32con.WM_CLOSE, 0, 0)
        try:
            process.wait(timeout=12)
        except subprocess.TimeoutExpired:
            process.terminate()


def exportar_periodos(process, root, label, results):
    from openpyxl import load_workbook
    book = gui.HOME / "Excels_Maestros" / "Historico" / "Comunidad_QA01.xlsx"
    before = book.stat().st_mtime_ns if book.exists() else None
    gui.click(gui.find(root, "herramienta Coherencia", lambda rows: gui.phrase(rows, "Coherencia")), "Coherencia")
    dialog = gui.wait(lambda: gui.window(process.pid, "Coherencia y facturas históricas"), "diálogo del histórico")
    gui.win32gui.SetWindowPos(dialog, 0, 4, 6, 0, 0,
                              gui.win32con.SWP_NOSIZE | gui.win32con.SWP_NOZORDER | gui.win32con.SWP_NOACTIVATE)
    gui.click(gui.find(dialog, "botón de regenerar el histórico", historical_export_button),
              "Regenerar Excel histórico")
    valid = {"calderas": (310,121), "nombre_completo": (310,121), "justificado": (250,181.5)}
    for _ in range(30):
        time.sleep(1)
        if book.is_file() and book.stat().st_mtime_ns != before:
            snapshot = gui.OUT / ("periodos-" + label + ".xlsx")
            shutil.copyfile(book, snapshot)
            with closing(load_workbook(snapshot, data_only=True)) as wb:
                cells = [(r[1].row, str(r[1].value), str(r[2].value), str(r[3].value), r[4].value, r[5].value, r[6].value, r[7].value, r[9].value)
                         for r in wb["ELECTRICIDAD"].iter_rows(max_col=10) if isinstance(r[1].value, date)]
            with closing(load_workbook(snapshot, data_only=False)) as formulas:
                tab = formulas["ELECTRICIDAD"]
                for row in tab.iter_rows(max_col=10):
                    if str(row[1].value).startswith("Suma"):
                        print("FORMULA",label,row[3].coordinate,row[3].value,row[4].value,row[7].value,flush=True)
                    if str(row[0].value) in ("2025","2026"):
                        print("EJERCICIO",label,row[0].coordinate,row[0].value,flush=True)
            assert cells, "Sin filas eléctricas"
            print("AUDITORIA EXCEL", label, cells, flush=True)
            assert label in valid and (sum(c[4] for c in cells), sum(c[7] for c in cells)) == valid[label], cells
            results.append(dict(excel=label, rows=cells))
            break
    else:
        gui.capture(dialog, "sin-excel-" + label)
        print("SIN CAMBIOS", label, book.is_file(), before, flush=True)
        print("SIN EXCEL NUEVO", label, flush=True)
        assert label not in valid, label
    gui.win32gui.PostMessage(dialog, gui.win32con.WM_CLOSE, 0, 0)
    gui.wait(lambda: not gui.win32gui.IsWindow(dialog), "cierre del histórico")


if __name__ == "__main__":
    if os.environ.get("QA_PERIODOS"):
        inspeccionar_periodos()
    elif os.environ.get("QA_ABONOS"):
        inspeccionar_abonos()
    else:
        run()
        env = dict(os.environ, QA_ABONOS="1", REGULARIZACIONES_HOME=str(gui.HOME.with_name("perfil-abonos")))
        subprocess.run([sys.executable, __file__], env=env, check=True)
        env = dict(os.environ, QA_PERIODOS="1", REGULARIZACIONES_HOME=str(gui.HOME.with_name("perfil-periodos")))
        subprocess.run([sys.executable, __file__], env=env, check=True)
