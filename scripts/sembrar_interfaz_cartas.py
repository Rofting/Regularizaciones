from contextlib import closing
from datetime import date
import json,shutil,sqlite3,sys
from pathlib import Path
repo=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(repo));sys.path.insert(0,str(repo/'core'))
import case_ingestion,cuotas_servicio,document_review,expedient_service,gestor_bd,office_settings
import case_workflow_actions as workflow

def prepare_case(self, *, invoice_fields=None, period_name="2026"):
    connection = gestor_bd.conectar(str(self.database))
    try:
        from zipfile import ZipFile
        with ZipFile(repo/'plantillas/Plantilla_Cartas.docx') as source:
            logo = self.root/'logotipo.png'
            logo.write_bytes(source.read('word/media/image1.png'))
        office_settings.save_office_settings(
            connection, office_settings.OfficeSettings(name="Meditrade", city="Zaragoza", signature="La Administración", footer="Muestra con datos de prueba", logo_path=office_settings.install_logo(self.root,logo)))
        community = gestor_bd.obtener_o_crear_comunidad(connection, "901", "CP Ensayo")
        case = expedient_service.create_case(
            connection, community, name=period_name, start_date=date(2026, 1, 1), end_date=date(2026, 12, 31))
        for code in ("1 11", "11 1"):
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
                {"vivienda": "1 11", "tipo": "ACS", "fecha_ant": "2026-01-01", "val_ant": 10,
                 "fecha_act": "2026-12-31", "val_act": 40},
                {"vivienda": "11 1", "tipo": "ACS", "fecha_ant": "2026-01-01", "val_ant": 5,
                 "fecha_act": "2026-12-31", "val_act": 15},
            ])}, required_fields=()).document)
        for document in documents:
            case_ingestion.confirm_source_candidates(
                connection, case.id_case, document.id_document, confirmed_by="ensayo")
        period = expedient_service.get_case(connection, case.id_case).period_id
        cuotas_servicio.generar_cuotas_mensuales(
            connection, community_id=community, period_id=period, servicio="ACS",
            tramos=[("2026-01", "6")])
        cuotas_servicio.registrar_cuota(
            connection, community_id=community, period_id=period, servicio="ACS",
            concepto="variable", fecha="2026-12-31", importe="32")
        connection.commit()
        assert document_review.validate_case_ready(connection,case.id_case).status=='ready_for_calculation'
        return community, case.id_case
    finally:
        connection.close()


def base(home):
    home.mkdir(parents=True,exist_ok=False)
    for key in ('plantillas','config'):
        shutil.copytree(repo/key,home/key)
    obj=type('Ensayo',(),{})()
    obj.root=home;obj.database=home/'data'/'gestion.db'
    gestor_bd.crear_bd(str(obj.database))
    return obj

def seed_letters(home):
    obj=base(home); community,case_id=prepare_case(obj)
    common=dict(id_case=case_id,active_community_id=community,project_root=home)
    workflow.run_generate_excel(obj.database,output_root=home,**common)
    workflow.run_calculate_distribution(obj.database,**common)
    with closing(gestor_bd.conectar(str(obj.database))) as con:
        balances=[tuple(r) for r in con.execute('SELECT p.codigo_vivienda,SUM(r.billed_cents),SUM(r.actual_cents),SUM(r.difference_cents) FROM owner_concept_results r JOIN propietarios p USING(id_propietario) GROUP BY p.id_propietario ORDER BY p.codigo_vivienda')]
        print('REPARTO',balances, flush=True)
        assert balances==[('1 11',6000,6250,250),('11 1',4400,3750,-650)],balances
        assert con.execute('SELECT count(*) FROM generated_letters').fetchone()[0]==0
    assert not list((home/'salidas').rglob('*.pdf'))

def seed_issues(home):
    obj=base(home)
    with closing(gestor_bd.conectar(str(obj.database))) as con:
        office_settings.save_office_settings(con,office_settings.OfficeSettings(name='Despacho Ensayo',city='Valencia'))
        cid=gestor_bd.obtener_o_crear_comunidad(con,'ALBA','Prado Verde');con.commit()
        case=expedient_service.create_case(con,cid,name='Revisión',start_date=date(2026,1,1),end_date=date(2026,12,31))
        for name,kind,code,field in [('Factura-Origen.pdf','invoice','PROVIDER_UNKNOWN','document.provider'),('Contador-Lecturas.xlsx','reading','READING_ZERO_REVIEW','reading.11 1.ACS')]:
            path=home/name
            if kind=='invoice':
                from PIL import Image,ImageDraw
                page=Image.new('RGB',(800,1120),'white');ImageDraw.Draw(page).text((40,60),'Factura de prueba sin proveedor',fill='black');page.save(path,'PDF')
            else:
                from openpyxl import Workbook
                w=Workbook();w.active.append(['Vivienda','Lectura']);w.active.append(['11 1',0]);w.save(path);w.close()
            doc,_=expedient_service.register_source_document(con,case.id_case,source_path=path,archive_root=home/'data'/'expedientes',document_kind=kind)
            document_review.create_review_issue(con,case.id_case,doc.id_document,code=code,field_name=field,message='Revisar el documento original',detected_value='0' if kind=='reading' else None);con.commit()
        print('INCIDENCIAS', [(i.code,i.archived_path.name) for i in document_review.list_open_issues(con,case.id_case)],flush=True)

if __name__=='__main__':
    dst=Path(sys.argv[1]).resolve(); seed_letters(dst/'cartas')
