"""
importar_lecturas_metrigest.py
==============================
Importa lecturas de contadores desde PDFs de Metrigest directamente a la BD.
Detecta automáticamente la comunidad por CIF o nombre en el PDF.
Actualiza también la pestaña de LECTURAS en el Excel Maestro.

USO:
    python importar_lecturas_metrigest.py --pdf "../entrada/644_METRIGEST_ACS.pdf"
    python importar_lecturas_metrigest.py --carpeta "../entrada/"  # procesa todos los Metrigest

RESULTADO:
    - Inserta lecturas en tabla lecturas_vecino (fecha_anterior + fecha_actual)
    - Marca el archivo como procesado en archivos_procesados
    - Mueve el archivo a ../procesados/
    - Opcional: actualiza pestaña LECTURAS en Excel Maestro
"""

import os
import sys
import re
import sqlite3
import shutil
import argparse
import math
from pathlib import Path
from datetime import datetime

sys.path.insert(0, str(Path(__file__).parent))
from gestor_bd import conectar, crear_bd, marcar_archivo_procesado, archivo_ya_procesado
from lector_pdf import procesar_archivo
from dwelling_matching import match_dwelling
import document_review

BASE_DIR        = Path(__file__).parent.parent
RUTA_BD         = BASE_DIR / "data" / "gestion.db"
RUTA_ENTRADA    = BASE_DIR / "entrada"
RUTA_PROCESADOS = BASE_DIR / "procesados"
RUTA_PROVEEDORES= BASE_DIR / "config" / "proveedores.json"


# ---------------------------------------------------------------------------
# IMPORTAR LECTURAS DE UN RESUMEN METRIGEST
# ---------------------------------------------------------------------------

def importar_lecturas_pdf(ruta_pdf: str, ruta_bd: str,
                           mover_procesado: bool = True,
                           ruta_proveedores: str = None,
                           verbose: bool = True) -> dict:
    """
    Procesa un PDF Metrigest e importa todas las lecturas a la BD.

    Args:
        ruta_pdf:        Ruta al PDF de Metrigest
        ruta_bd:         Ruta a gestion.db
        mover_procesado: Si True, mueve el PDF a ../procesados/ al terminar
        verbose:         Imprimir progreso

    Returns:
        {ok, tipo, lecturas_insertadas, lecturas_duplicadas, errores, vecinos_no_encontrados}
    """
    nombre = os.path.basename(ruta_pdf)
    ruta_prov = ruta_proveedores or str(BASE_DIR / "config" / "proveedores.json")

    if not os.path.exists(ruta_bd):
        return {"ok": False, "error": "BD no encontrada. Ejecuta importar_comunidad.py primero"}

    con = conectar(ruta_bd)

    # ¿Ya procesado?
    if archivo_ya_procesado(con, nombre):
        if verbose:
            print(f"  ⏭️  Ya procesado: {nombre}")
        con.close()
        return {"ok": True, "ya_procesado": True, "lecturas_insertadas": 0}

    # Detectar código de comunidad desde el nombre del archivo
    # Convención: '644_METRIGEST_...' o 'METRIGEST_644_...'
    import re as _re
    codigo_desde_nombre = None
    m_cod = _re.match(r'^(\d{3,4})[_\-\s]', nombre, _re.IGNORECASE)
    if m_cod:
        codigo_desde_nombre = m_cod.group(1)

    # Procesar el PDF
    resultado = procesar_archivo(ruta_pdf, codigo_desde_nombre, con_bd=con,
                                  ruta_proveedores=ruta_prov)

    if not resultado.get("ok") or resultado.get("tipo") != "LECTURA_METRIGEST":
        con.close()
        return {
            "ok": False,
            "error": resultado.get("motivo", "No es un archivo Metrigest"),
            "detalle": resultado.get("detalle", "")
        }

    datos    = resultado["datos"]
    tipo     = datos["tipo"]             # 'ACS' o 'CALEFACCION'
    vecinos  = datos["vecinos"]          # lista de dicts
    cabecera = datos.get("cabecera", {})
    codigo_comunidad = resultado.get("codigo_comunidad")

    if verbose:
        print(f"\n  Comunidad: {codigo_comunidad}")
        print(f"  Tipo:      {tipo}")
        print(f"  Periodo:   {cabecera.get('fecha_inicio')} → {cabecera.get('fecha_fin')}")
        print(f"  Vecinos:   {len(vecinos)}")

    # Buscar la comunidad en BD
    if codigo_comunidad:
        com = con.execute(
            "SELECT id_comunidad, nombre FROM comunidades WHERE codigo=?",
            (codigo_comunidad,)
        ).fetchone()
    else:
        # Buscar por CIF
        cif = resultado.get("cif_pdf")
        com = con.execute(
            "SELECT id_comunidad, nombre FROM comunidades WHERE cif=?",
            (cif,)
        ).fetchone() if cif else None

    if not com:
        con.close()
        return {"ok": False, "error": f"Comunidad no encontrada en BD (código={codigo_comunidad})"}

    id_comunidad = com["id_comunidad"]

    # Obtener o crear periodo — usar las fechas del PDF
    fecha_ini = cabecera.get("fecha_inicio", "")
    fecha_fin = cabecera.get("fecha_fin", "")

    # Buscar periodo existente que incluya estas fechas
    # O el periodo abierto más reciente
    periodo = con.execute("""
        SELECT id_periodo, nombre FROM periodos
        WHERE id_comunidad=? AND estado='abierto'
        ORDER BY fecha_inicio DESC LIMIT 1
    """, (id_comunidad,)).fetchone()

    if not periodo:
        # Crear periodo automáticamente
        nombre_per = _inferir_nombre_periodo(fecha_ini)
        con.execute("""
            INSERT OR IGNORE INTO periodos
                (id_comunidad, nombre, fecha_inicio, fecha_fin, estado)
            VALUES (?,?,?,?,?)
        """, (id_comunidad, nombre_per, fecha_ini, fecha_fin, "abierto"))
        con.commit()
        periodo = con.execute(
            "SELECT id_periodo, nombre FROM periodos WHERE id_comunidad=? AND nombre=?",
            (id_comunidad, nombre_per)
        ).fetchone()

    id_periodo = periodo["id_periodo"]
    if verbose:
        print(f"  Periodo BD: {periodo['nombre']} (id={id_periodo})")

    # Construir mapa vivienda→id_propietario
    propietarios = con.execute(
        "SELECT id_propietario, codigo_vivienda, nombre_propietario FROM propietarios WHERE id_comunidad=?",
        (id_comunidad,)
    ).fetchall()

    # Mapa con variantes de búsqueda: exacto, normalizado y por nombre
    mapa_vivienda = {}
    mapa_nombre   = {}
    for p in propietarios:
        cod_norm = _normalizar_vivienda(p["codigo_vivienda"])
        mapa_vivienda[cod_norm] = p["id_propietario"]
        # También por nombre (primeras palabras)
        nom_clave = p["nombre_propietario"].upper()[:20]
        mapa_nombre[nom_clave] = p["id_propietario"]

    insertadas    = 0
    duplicadas    = 0
    no_encontrados = []
    conflictos     = []

    for vecino in vecinos:
        vivienda_pdf = vecino["vivienda"]
        nombre_pdf   = vecino["nombre"]
        tipo_lec     = vecino["tipo"]     # 'ACS' o 'CALEFACCION'

        # Buscar propietario: primero por vivienda, luego por nombre
        cod_norm = _normalizar_vivienda(vivienda_pdf)
        id_prop  = mapa_vivienda.get(cod_norm)

        if not id_prop:
            # Intentar por nombre
            nom_key = nombre_pdf.upper()[:20]
            id_prop = mapa_nombre.get(nom_key)

        if not id_prop:
            no_encontrados.append(vivienda_pdf)
            continue

        # Insertar lectura ANTERIOR (val_ant en fecha_ant)
        if vecino.get("fecha_ant") and vecino.get("val_ant") is not None:
            ok, conflicto = _insertar_o_detectar_conflicto(
                con, id_prop, id_periodo, tipo_lec,
                vecino["fecha_ant"], vecino["val_ant"], vivienda_pdf)
            if ok:
                insertadas += 1
            elif conflicto:
                conflictos.append(conflicto)
            else:
                duplicadas += 1

        # Insertar lectura ACTUAL (val_act en fecha_act)
        if vecino.get("fecha_act") and vecino.get("val_act") is not None:
            ok, conflicto = _insertar_o_detectar_conflicto(
                con, id_prop, id_periodo, tipo_lec,
                vecino["fecha_act"], vecino["val_act"], vivienda_pdf)
            if ok:
                insertadas += 1
            elif conflicto:
                conflictos.append(conflicto)
            else:
                duplicadas += 1

    con.commit()

    # Marcar archivo como procesado
    marcar_archivo_procesado(con, nombre, resultado.get("hash_md5"),
                              resultado="ok",
                              notas=f"METRIGEST {tipo} {fecha_ini}→{fecha_fin} {len(vecinos)}vec")
    con.close()

    # Mover a procesados
    if mover_procesado and os.path.exists(ruta_pdf):
        dest_dir = Path(ruta_pdf).parent.parent / "procesados"
        dest_dir.mkdir(exist_ok=True)
        shutil.move(ruta_pdf, str(dest_dir / nombre))

    if verbose:
        print(f"  ✅ Insertadas: {insertadas}  |  Duplicadas: {duplicadas}  |  No encontrados: {len(no_encontrados)}")
        if no_encontrados[:5]:
            print(f"  ⚠️  Sin match: {no_encontrados[:5]}")
        if conflictos:
            print(f"  🔶 CONFLICTOS: {len(conflictos)} lectura(s) donde este informe no coincide con "
                  f"lo que ya había en la BD para la misma fecha — revisar a mano, no se sobrescribió nada:")
            for c in conflictos[:10]:
                print(f"       {c['vivienda']} {c['tipo']} {c['fecha']}: "
                      f"BD={c['valor_en_bd']} vs este informe={c['valor_en_este_informe']}")

    return {
        "ok": True,
        "tipo": tipo,
        "periodo": periodo["nombre"],
        "vecinos_total": len(vecinos),
        "lecturas_insertadas": insertadas,
        "lecturas_duplicadas": duplicadas,
        "vecinos_no_encontrados": no_encontrados,
        "conflictos": conflictos,
    }


# ---------------------------------------------------------------------------
# UTILIDADES
# ---------------------------------------------------------------------------

def apply_confirmed_readings(
    con: sqlite3.Connection,
    *,
    case_id: int,
    document_id: int,
    community_id: int,
    period_id: int,
    source_path: str,
    readings: list[dict],
) -> bool:
    """Aplica lecturas ya confirmadas sin confirmar ni reemplazar datos dudosos.

    Devuelve ``True`` cuando la fuente sigue pendiente de revisión (por ejemplo,
    por un reinicio de contador). El llamador conserva la transacción completa.
    """
    owner_rows = con.execute(
        "SELECT id_propietario,codigo_vivienda,tipo_unidad FROM propietarios WHERE id_comunidad=?",
        (community_id,),
    ).fetchall()
    owners_by_code = {str(row["codigo_vivienda"]): row for row in owner_rows}
    case_row = con.execute(
        "SELECT fecha_inicio,fecha_fin,date(fecha_fin,'-1 day') AS eve FROM regularization_cases WHERE id_case=?", (case_id,),
    ).fetchone()
    case_end = str(case_row["fecha_fin"]) if case_row is not None and case_row["fecha_fin"] else None
    pending_review = False
    unmatched: list[str] = []
    touched: set[tuple[int, str]] = set()
    rectified_sources = set()
    provisional = []
    closing_pairs = set()
    for item in readings:
        if not isinstance(item, dict) or str(item.get("fecha_act") or "").strip() != case_end:
            continue
        dwelling = match_dwelling(str(item.get("vivienda") or "").strip(), owners_by_code)
        if dwelling is not None:
            closing_pairs.add((dwelling["id_propietario"], str(item.get("tipo") or "").strip().upper()))

    for reading in readings:
        if not isinstance(reading, dict):
            raise ValueError("Cada lectura confirmada debe ser un objeto")
        property_code = str(reading.get("vivienda") or "").strip()
        service = str(reading.get("tipo") or "").strip().upper()
        if not property_code or service not in {"ACS", "CALEFACCION"}:
            raise ValueError("La lectura confirmada debe incluir vivienda y tipo válidos")
        owner = match_dwelling(property_code, owners_by_code)
        if owner is None:
            # Una incidencia por vivienda convertía un listado desparejado en
            # cientos de avisos idénticos. Se acumulan y se resumen en una sola
            # al terminar el fichero.
            unmatched.append(f"{property_code} ({service})")
            pending_review = True
            continue
        owner_id = owner["id_propietario"]
        touched.add((owner_id, service))

        initial_date = _confirmed_date(reading.get("fecha_ant"))
        final_date = _confirmed_date(reading.get("fecha_act"))
        if final_date <= initial_date:
            raise ValueError("Las fechas de lectura no forman un intervalo válido")
        initial_value = _confirmed_number(reading.get("val_ant"))
        final_value = _confirmed_number(reading.get("val_act"))
        if (
            initial_value == 0 and final_value == 0
            and (owner["tipo_unidad"] or "vivienda") != "vivienda"
        ):
            # Locales y garajes figuran en el informe con 0 → 0 porque no tienen
            # contador: no participan en el reparto por consumo ni son una
            # lectura dudosa que revisar.
            continue
        field_name = f"reading.{owner['codigo_vivienda']}.{service}"
        reset_status = _counter_reset_status(con, document_id, field_name, initial_date, final_date)

        initial_observation = record_reading_observation(
            con, owner_id=owner_id, service=service, reading_date=initial_date,
            observed_value=initial_value, source_path=source_path, document_id=document_id,
        )
        if initial_value == 0:
            if not apply_zero_carry_forward(
                con, owner_id=owner_id, service=service, reading_date=initial_date,
                period_id=period_id, observation_id=initial_observation, source_path=source_path,
            ):
                if _zero_review_status(con, document_id, field_name) not in {"resolved", "dismissed"}:
                    _create_reading_issue(
                        con, case_id, document_id, "READING_ZERO_REVIEW", field_name,
                        "La lectura cero no tiene una lectura anterior fiable para conservar",
                        "0",
                    )
                    pending_review = True
                if final_value == 0:
                    # Informe entero a cero: se anota también el final para que,
                    # cuando llegue la lectura anterior, ambos conserven su valor.
                    pending_final = record_reading_observation(
                        con, owner_id=owner_id, service=service, reading_date=final_date,
                        observed_value=final_value, source_path=source_path, document_id=document_id,
                    )
                    apply_zero_carry_forward(
                        con, owner_id=owner_id, service=service, reading_date=final_date,
                        period_id=period_id, observation_id=pending_final, source_path=source_path,
                    )
                continue
        else:
            previous_initial = con.execute(
                """SELECT valor_acumulado FROM lecturas_vecino
                   WHERE id_propietario=? AND tipo=? AND fecha_lectura<?
                     AND valor_acumulado>0
                     AND (estado='real' OR (estado='estimado' AND metodo_estimacion IN
                          ('carry_forward_zero','carry_forward_decrease',
                           'counter_reset_carry_forward')))
                   ORDER BY fecha_lectura DESC,id_lectura DESC LIMIT 1""",
                (owner_id, service, initial_date),
            ).fetchone()
            if (
                previous_initial is not None
                and initial_value < float(previous_initial["valor_acumulado"])
            ):
                initial_ok = apply_decrease_carry_forward(
                    con, owner_id=owner_id, service=service,
                    reading_date=initial_date, period_id=period_id,
                    observation_id=initial_observation, source_path=source_path,
                )
            else:
                initial_ok = _insert_confirmed_reading(
                    con, owner_id, period_id, service, initial_date, initial_value,
                    "real", source_path,
                )
            _link_observation_to_effective_reading(
                con, observation_id=initial_observation, owner_id=owner_id,
                service=service, reading_date=initial_date,
                status=(
                    "carried_forward"
                    if initial_ok and previous_initial is not None
                    and initial_value < float(previous_initial["valor_acumulado"])
                    else "observed" if initial_ok else "conflict"
                ),
            )
            if not initial_ok:
                _create_reading_issue(
                    con, case_id, document_id, "READING_CONFLICT", field_name,
                    "La lectura confirmada contradice una lectura canónica existente",
                )
                pending_review = True
                continue

        effective_initial = con.execute(
            """SELECT valor_acumulado FROM lecturas_vecino
               WHERE id_propietario=? AND tipo=? AND fecha_lectura=?""",
            (owner_id, service, initial_date),
        ).fetchone()
        if effective_initial is None:
            pending_review = True
            continue
        effective_initial_value = float(effective_initial["valor_acumulado"])

        final_observation = record_reading_observation(
            con, owner_id=owner_id, service=service, reading_date=final_date,
            observed_value=final_value, source_path=source_path, document_id=document_id,
        )
        if reset_status == "resolved" and final_value < effective_initial_value and con.execute(
            """SELECT 1 FROM period_readings WHERE id_periodo=? AND id_propietario=? AND tipo=?
               AND fecha_lectura=? AND estado='real' AND valor_acumulado>=?""",
            (period_id, owner_id, service, final_date, effective_initial_value),
        ).fetchone():
            # Reaplicar la fuente sustituida no debe deshacer la rectificación.
            continue
        if (reset_status not in {"resolved", "dismissed"} and 0 < final_value < effective_initial_value
                and con.execute(
                    """SELECT 1 FROM period_readings r WHERE r.id_periodo=? AND r.id_propietario=?
                       AND r.tipo=? AND r.fecha_lectura=? AND (
                         (trim(coalesce(r.approved_by,''))<>'' AND trim(coalesce(r.approved_at,''))<>'')
                         OR (r.estado='real' AND EXISTS (
                             SELECT 1 FROM reading_observations o WHERE o.effective_reading_id=r.id_lectura
                               AND o.status='observed' AND o.observed_value=r.valor_acumulado
                               AND o.id_document<>?
                         )))""", (period_id, owner_id, service, final_date, document_id),
                ).fetchone()):
            _link_observation_to_effective_reading(
                con, observation_id=final_observation, owner_id=owner_id,
                service=service, reading_date=final_date, status="conflict",
            )
            _create_reading_issue(
                con, case_id, document_id, "READING_CONFLICT", field_name,
                f"La bajada del {final_date} contradice una lectura confirmada para esa misma fecha",
                _number_text(final_value),
            )
            pending_review = True
            continue
        closing_drop = False
        if initial_value > 0 and final_value < effective_initial_value and case_end:
            closing_drop = final_date >= case_end
            if final_date == case_row["eve"]:
                # La víspera solo cierra si falta el cierre posterior en el período y en el lote.
                closing_drop = not con.execute(
                    """SELECT 1 FROM period_readings WHERE id_periodo=? AND id_propietario=?
                       AND tipo=? AND fecha_lectura=? LIMIT 1""",
                    (period_id, owner_id, service, case_end),
                ).fetchone() and (owner_id, service) not in closing_pairs
            if closing_drop and reset_status in {"resolved", "dismissed"}:
                continue
            if closing_drop and final_value == 0:
                closing_drop = not con.execute(
                    """SELECT 1 FROM lecturas_vecino WHERE id_propietario=? AND tipo=?
                       AND fecha_lectura=? AND (estado='real' OR
                           (TRIM(COALESCE(approved_by,''))<>'' AND approved_at IS NOT NULL))""",
                    (owner_id, service, final_date),
                ).fetchone()
        if case_end and final_date < case_end and final_value < effective_initial_value:
            if reset_status in {"resolved", "dismissed"} and con.execute(
                """SELECT 1 FROM lecturas_vecino WHERE id_propietario=? AND tipo=? AND fecha_lectura=?
                   AND metodo_estimacion IN ('counter_reset_manual','counter_reset_carry_forward')
                   AND trim(coalesce(approved_by,''))<>'' AND approved_at IS NOT NULL""",
                (owner_id, service, final_date),
            ).fetchone():
                continue
            if not closing_drop:
                provisional.append((final_observation, field_name, initial_date, final_date))
        if final_value == 0 and not closing_drop:
            if not apply_zero_carry_forward(
                con, owner_id=owner_id, service=service, reading_date=final_date,
                period_id=period_id, observation_id=final_observation, source_path=source_path,
            ):
                if _zero_review_status(con, document_id, field_name) not in {"resolved", "dismissed"}:
                    _create_reading_issue(
                        con, case_id, document_id, "READING_ZERO_REVIEW", field_name,
                        "La lectura cero no tiene una lectura anterior fiable para conservar",
                        "0",
                    )
                    pending_review = True
            continue

        if closing_drop:
            # La lectura que cierra el período no tiene una lectura posterior
            # que recupere la continuidad: arrastrar la anterior dejaba el
            # consumo de todo el ejercicio en cero sin que nadie lo decidiera.
            # Como en el alta guiada, es un reinicio de contador que el gestor
            # resuelve con una estimación o con el arrastre aprobado.
            if (initial_date, final_date) != (case_row["fecha_inicio"], case_end):
                field_name = f"{field_name}|{initial_date}/{final_date}"
            _record_closing_reset(
                con, owner_id=owner_id, period_id=period_id, service=service,
                reading_date=final_date, value=final_value, source_path=source_path,
                observation_id=final_observation,
            )
            _create_reading_issue(
                con, case_id, document_id, "COUNTER_RESET", field_name,
                "El contador disminuye en la lectura de cierre y requiere una estimación aprobada",
                f"{_number_text(effective_initial_value)} -> {_number_text(final_value)}",
            )
            pending_review = True
            continue

        if final_value < effective_initial_value:
            # Un contador que baja suele ser una lectura provisional rota. La
            # cifra recibida permanece en reading_observations, pero para el
            # cálculo se conserva la última lectura fiable hasta que una lectura
            # posterior recupere la continuidad. Una sustitución real se
            # confirmará por el flujo explícito de cambio de contador.
            carried = apply_decrease_carry_forward(
                con, owner_id=owner_id, service=service, reading_date=final_date,
                period_id=period_id, observation_id=final_observation,
                source_path=source_path,
            )
            if not carried:
                _create_reading_issue(
                    con, case_id, document_id, "READING_INITIAL_REQUIRED", field_name,
                    "La lectura disminuye y no existe una lectura anterior fiable; "
                    "introduce la lectura inicial del contador",
                    str(final_value),
                )
                pending_review = True
            continue
        rectified = _rectify_same_day(
            con, case_id, period_id, document_id, owner_id, service, field_name,
            final_date, final_value, source_path, case_end,
        )
        if rectified is None:
            final_ok = _insert_confirmed_reading(
                con, owner_id, period_id, service, final_date, final_value, "real", source_path,
            )
        else:
            rectified_sources.update(rectified)
            final_ok = bool(rectified)
        _link_observation_to_effective_reading(
            con, observation_id=final_observation, owner_id=owner_id,
            service=service, reading_date=final_date,
            status="observed" if final_ok else "conflict",
        )
        if not final_ok:
            _create_reading_issue(
                con, case_id, document_id, "READING_CONFLICT", field_name,
                "La lectura confirmada contradice una lectura canónica existente",
            )
            pending_review = True

    for owner_id, service in sorted(touched):
        retry_pending_zero_readings(con, case_id=case_id, owner_id=owner_id, service=service, period_id=period_id)
        refresh_carry_forward_readings(con, owner_id, service)

    _reapply_resolved_sources(con, case_id, document_id, rectified_sources)
    if case_end:
        _retire_intermediate_drops(con, case_id, period_id, case_end, document_id)
        for observation, field, start, end in provisional:
            row = con.execute(
                """SELECT r.valor_acumulado,o.observed_value FROM reading_observations o
                   JOIN period_readings r ON r.id_lectura=o.effective_reading_id
                   WHERE o.id_observation=? AND r.id_periodo=? AND o.status='carried_forward'
                     AND r.estado='estimado' AND o.observed_value<r.valor_acumulado
                     AND r.metodo_estimacion IN ('carry_forward_zero','carry_forward_decrease')
                     AND NOT EXISTS (
                         SELECT 1 FROM period_readings n WHERE n.id_propietario=r.id_propietario
                           AND n.tipo=r.tipo AND n.id_periodo=r.id_periodo
                           AND n.fecha_lectura>r.fecha_lectura AND n.fecha_lectura<=?
                     )""", (observation, period_id, case_end),
            ).fetchone()
            if row is not None:
                _create_reading_issue(
                    con, case_id, document_id, "COUNTER_RESET", f"{field}|{start}/{end}",
                    f"Cierre anticipado del {end}. Revisa la bajada o incorpora una lectura posterior válida.",
                    f"{_number_text(row[0])} -> {_number_text(row[1])}",
                )
                pending_review = True

    if unmatched:
        muestra = ", ".join(unmatched[:5])
        resto = f" y {len(unmatched) - 5} más" if len(unmatched) > 5 else ""
        _create_reading_issue(
            con, case_id, document_id, "UNMATCHED_OWNER",
            f"reading.sin_propietario.{document_id}",
            f"No se pudieron asignar {len(unmatched)} lectura(s) a una única vivienda: "
            f"{muestra}{resto}. Revisa el código de vivienda del fichero y el listado "
            f"de propietarios.",
            detected_value="; ".join(unmatched),
        )

    return pending_review


def _rectify_same_day(con, case_id, period_id, document_id, owner_id, service,
                      field, day, value, source_path, case_end):
    """None sigue el alta normal. Un conjunto vacío indica una rectificación insegura."""
    rows = con.execute(
        """SELECT DISTINCT i.id_issue,i.id_document,r.id_lectura,r.estado,r.valor_acumulado
           FROM review_issues i JOIN reading_observations o ON o.id_document=i.id_document
           JOIN period_readings r ON r.id_lectura=o.effective_reading_id
           WHERE i.id_case=? AND i.code='COUNTER_RESET' AND i.status='open'
             AND r.id_periodo=? AND r.id_propietario=? AND r.tipo=? AND r.fecha_lectura=?
             AND o.fecha_lectura=r.fecha_lectura AND o.status IN ('carried_forward','review_required')
             AND ((i.field_name=? AND r.fecha_lectura=?) OR
                  (substr(i.field_name,1,instr(i.field_name,'|')-1)=?
                   AND substr(i.field_name,-11)='/' || r.fecha_lectura))
             AND (r.estado='contador_averiado' OR (r.estado='estimado'
                  AND r.metodo_estimacion IN ('carry_forward_zero','carry_forward_decrease')))
             AND trim(coalesce(r.approved_by,''))='' AND trim(coalesce(r.approved_at,''))=''""",
        (case_id, period_id, owner_id, service, day, field, case_end, field),
    ).fetchall()
    if not rows:
        return None
    prior = con.execute(
        """SELECT MAX(valor_acumulado) FROM period_readings
           WHERE id_periodo=? AND id_propietario=? AND tipo=? AND fecha_lectura<?
             AND estado IN ('real','estimado')""", (period_id, owner_id, service, day),
    ).fetchone()[0]
    if (prior is None or value < max(prior, rows[0]["valor_acumulado"])
            or any(row["id_document"] == document_id for row in rows)):
        return set()
    reading_id = rows[0]["id_lectura"]
    con.execute("""UPDATE lecturas_vecino SET valor_acumulado=?,estado='real',metodo_estimacion=NULL,
                   fuente=?,notas='Rectificación confirmada para la misma fecha' WHERE id_lectura=?""",
                (value, source_path, reading_id))
    for row in rows:
        con.execute("UPDATE review_issues SET status='resolved',resolved_at=datetime('now') WHERE id_issue=?",
                    (row["id_issue"],))
        con.execute("""UPDATE reading_observations SET status='observed'
                       WHERE effective_reading_id=? AND id_document=? AND status='review_required'""",
                    (reading_id, row["id_document"]))
    if rows[0]["estado"] == "contador_averiado":
        column = "estado_contador_acs" if service == "ACS" else "estado_contador_cal"
        con.execute(f"""UPDATE propietarios SET {column}='ok' WHERE id_propietario=?
                        AND NOT EXISTS (SELECT 1 FROM period_readings WHERE id_propietario=?
                            AND id_periodo=? AND tipo=? AND estado='contador_averiado')""",
                    (owner_id, owner_id, period_id, service))
    return {row["id_document"] for row in rows}


def _retire_intermediate_drops(con, case_id, period_id, case_end, current_document):
    """Una lectura real que recupera el acumulado deja el arrastre como intermedio."""
    rows = con.execute(
        """SELECT DISTINCT i.id_issue,i.id_document,r.estado,r.id_propietario,r.tipo,
                  r.fecha_lectura,o.id_observation,o.source_path,o.observed_value,r.id_lectura
           FROM review_issues i
           JOIN reading_observations o ON o.id_document=i.id_document
           JOIN period_readings r ON r.id_lectura=o.effective_reading_id
           JOIN propietarios p ON p.id_propietario=r.id_propietario
           WHERE i.id_case=? AND i.code='COUNTER_RESET' AND i.status='open'
             AND r.id_periodo=? AND r.fecha_lectura<? AND trim(coalesce(r.approved_by,''))=''
             AND ((o.status='carried_forward' AND r.estado='estimado'
                   AND r.metodo_estimacion IN ('carry_forward_zero','carry_forward_decrease'))
                  OR (r.estado='contador_averiado' AND o.status='review_required'
                      AND r.fecha_lectura=date(?,'-1 day')))
             AND substr(i.field_name,1,instr(i.field_name,'|')-1)='reading.' || p.codigo_vivienda || '.' || r.tipo
             AND substr(i.field_name,-11)='/' || r.fecha_lectura
             AND EXISTS (
                 SELECT 1 FROM period_readings n WHERE n.id_periodo=r.id_periodo
                   AND n.id_propietario=r.id_propietario AND n.tipo=r.tipo AND n.estado='real'
                   AND n.fecha_lectura>r.fecha_lectura AND n.fecha_lectura<=?
                   AND n.valor_acumulado>=r.valor_acumulado
                   AND n.valor_acumulado>=(
                       SELECT MAX(prior.valor_acumulado) FROM period_readings prior
                       WHERE prior.id_periodo=r.id_periodo AND prior.tipo=r.tipo
                         AND prior.id_propietario=r.id_propietario AND prior.fecha_lectura<r.fecha_lectura
                         AND prior.estado IN ('real','estimado')
                   )
             )""", (case_id, period_id, case_end, case_end, case_end),
    ).fetchall()
    resolved = set()
    for row in rows:
        if row["estado"] == "contador_averiado":
            if not apply_decrease_carry_forward(
                con, owner_id=row["id_propietario"], service=row["tipo"], period_id=period_id,
                reading_date=row["fecha_lectura"], observation_id=row["id_observation"],
                source_path=row["source_path"] or "",
            ):
                continue
            if row["observed_value"] == 0:
                con.execute("UPDATE lecturas_vecino SET metodo_estimacion='carry_forward_zero' WHERE id_lectura=?",
                            (row["id_lectura"],))
        con.execute("UPDATE review_issues SET status='resolved',resolved_at=datetime('now') WHERE id_issue=?",
                    (row["id_issue"],))
        resolved.add(row["id_document"])
    _reapply_resolved_sources(con, case_id, current_document, resolved)


def _reapply_resolved_sources(con, case_id, current_document, resolved):
    for source in resolved - {current_document}:
        if con.execute("""SELECT 1 FROM source_documents WHERE id_document=? AND document_kind='reading'
                          AND NOT EXISTS (SELECT 1 FROM review_issues WHERE id_document=? AND status='open')""",
                       (source, source)).fetchone():
            from case_ingestion import apply_confirmed_source
            apply_confirmed_source(con, case_id, source)


def _number_text(value: float) -> str:
    return f"{value:g}"


def _record_closing_reset(
    con: sqlite3.Connection,
    *,
    owner_id: int,
    period_id: int,
    service: str,
    reading_date: str,
    value: float,
    source_path: str,
    observation_id: int,
) -> None:
    """Guarda la lectura de cierre que baja tal cual, marcada como averiada.

    No entra en el reparto hasta que se apruebe una estimación: el motor
    rechaza un consumo negativo y la incidencia COUNTER_RESET queda abierta.
    """
    current = con.execute(
        """SELECT id_lectura,estado,metodo_estimacion,approved_by FROM lecturas_vecino
           WHERE id_propietario=? AND tipo=? AND fecha_lectura=?""",
        (owner_id, service, reading_date),
    ).fetchone()
    notes = "lectura inferior a la anterior; pendiente de estimación aprobada"
    if current is None:
        cursor = con.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente,notas)
               VALUES (?,?,?,?,?,'contador_averiado',?,?)""",
            (owner_id, period_id, service, reading_date, value, source_path, notes),
        )
        reading_id = int(cursor.lastrowid)
    else:
        reading_id = int(current["id_lectura"])
        if not str(current["approved_by"] or "").strip():
            con.execute(
                """UPDATE lecturas_vecino
                   SET valor_acumulado=?,estado='contador_averiado',metodo_estimacion=NULL,
                       fuente=?,notas=?,approved_by=NULL,approved_at=NULL
                   WHERE id_lectura=?""",
                (value, source_path, notes, reading_id),
            )
    con.execute(
        "INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
        (reading_id, period_id),
    )
    con.execute(
        "UPDATE reading_observations SET status='review_required',effective_reading_id=? WHERE id_observation=?",
        (reading_id, observation_id),
    )
    counter_field = "estado_contador_acs" if service == "ACS" else "estado_contador_cal"
    con.execute(f"UPDATE propietarios SET {counter_field}='averiado' WHERE id_propietario=?", (owner_id,))


def retry_pending_zero_readings(
    con: sqlite3.Connection, *, case_id: int, owner_id: int, service: str, period_id: int,
) -> int:
    """Reintenta los ceros que no tenían lectura anterior cuando ya la hay.

    Los informes no se confirman en orden: un cero de marzo puede haberse
    analizado antes de confirmar la lectura de enero. Al llegar esa lectura,
    el cero conserva la anterior y su incidencia se cierra sola.
    """
    owner = con.execute(
        "SELECT codigo_vivienda FROM propietarios WHERE id_propietario=?", (owner_id,),
    ).fetchone()
    if owner is None:
        return 0
    field_name = f"reading.{owner['codigo_vivienda']}.{service}"
    pending = con.execute(
        """SELECT id_observation,id_document,fecha_lectura,source_path FROM reading_observations
           WHERE id_propietario=? AND tipo=? AND observed_value=0 AND status='review_required'
             AND NOT EXISTS (
                 SELECT 1 FROM lecturas_vecino l
                 WHERE l.id_lectura=reading_observations.effective_reading_id
                   AND l.estado='contador_averiado'
             )
           ORDER BY fecha_lectura,id_observation""",
        (owner_id, service),
    ).fetchall()
    resolved = 0
    for observation in pending:
        if not apply_zero_carry_forward(
            con, owner_id=owner_id, service=service, reading_date=observation["fecha_lectura"],
            period_id=period_id, observation_id=observation["id_observation"],
            source_path=observation["source_path"] or "",
        ):
            continue
        resolved += 1
        con.execute(
            """UPDATE review_issues SET status='resolved',resolved_at=datetime('now')
               WHERE id_case=? AND id_document=? AND code='READING_ZERO_REVIEW'
                 AND field_name=? AND status='open'""",
            (case_id, observation["id_document"], field_name),
        )
    return resolved


def refresh_carry_forward_readings(con: sqlite3.Connection, owner_id: int, service: str) -> int:
    """Pone cada lectura «conservada» al día con la última lectura fiable anterior.

    Una lectura a cero o que baja no se adivina: se conserva la anterior. Pero
    esa anterior se fijó cuando se importó el informe, y los informes no llegan
    en orden. Si después se confirma una lectura real intermedia, la conservada
    se quedaba con el valor viejo y el consumo entre ambas se perdía. Aquí se
    recalculan, en orden de fecha, las conservadas que nadie ha aprobado.
    """
    carried = ("carry_forward_zero", "carry_forward_decrease")
    rows = con.execute(
        """SELECT id_lectura,valor_acumulado,estado,metodo_estimacion,approved_by,approved_at
           FROM lecturas_vecino WHERE id_propietario=? AND tipo=?
           ORDER BY fecha_lectura,id_lectura""",
        (owner_id, service),
    ).fetchall()
    last: float | None = None
    changed = 0
    for row in rows:
        value = float(row["valor_acumulado"])
        approved = bool(str(row["approved_by"] or "").strip() and str(row["approved_at"] or "").strip())
        if row["estado"] == "estimado" and row["metodo_estimacion"] in carried and not approved:
            if last is not None and abs(value - last) > 0.005:
                con.execute(
                    "UPDATE lecturas_vecino SET valor_acumulado=? WHERE id_lectura=?",
                    (last, row["id_lectura"]),
                )
                changed += 1
            continue
        if value > 0 and (row["estado"] == "real" or (row["estado"] == "estimado" and approved)):
            last = value
    return changed


def record_reading_observation(
    con: sqlite3.Connection,
    *,
    owner_id: int,
    service: str,
    reading_date: str,
    observed_value: float,
    source_path: str,
    document_id: int,
) -> int:
    """Registra el valor de origen antes de decidir su proyección canónica."""
    existing = con.execute(
        """SELECT id_observation FROM reading_observations
           WHERE id_propietario=? AND tipo=? AND fecha_lectura=?
             AND observed_value=? AND id_document=?
           ORDER BY id_observation DESC LIMIT 1""",
        (owner_id, service, reading_date, observed_value, document_id),
    ).fetchone()
    if existing is not None:
        return int(existing["id_observation"])
    cursor = con.execute(
        """INSERT INTO reading_observations
           (id_propietario,tipo,fecha_lectura,observed_value,source_path,id_document,status)
           VALUES (?,?,?,?,?,?,'observed')""",
        (owner_id, service, reading_date, observed_value, source_path, document_id),
    )
    return int(cursor.lastrowid)


def _link_observation_to_effective_reading(
    con: sqlite3.Connection,
    *,
    observation_id: int,
    owner_id: int,
    service: str,
    reading_date: str,
    status: str,
) -> None:
    effective = con.execute(
        """SELECT id_lectura FROM lecturas_vecino
           WHERE id_propietario=? AND tipo=? AND fecha_lectura=?""",
        (owner_id, service, reading_date),
    ).fetchone()
    con.execute(
        """UPDATE reading_observations
           SET status=?, effective_reading_id=? WHERE id_observation=?""",
        (status, effective["id_lectura"] if effective is not None else None, observation_id),
    )


def apply_zero_carry_forward(
    con: sqlite3.Connection,
    *,
    owner_id: int,
    service: str,
    reading_date: str,
    period_id: int,
    observation_id: int,
    source_path: str,
) -> bool:
    """Conserva la última lectura válida al recibir un cero, sin ocultarlo."""
    current_reference = con.execute(
        """SELECT id_lectura FROM lecturas_vecino
           WHERE id_propietario=? AND tipo=? AND fecha_lectura=?
             AND valor_acumulado<>0
             AND (
                 estado='real'
                 OR (
                     estado='estimado'
                     AND metodo_estimacion='counter_reset_carry_forward'
                     AND trim(COALESCE(approved_by,''))<>''
                     AND trim(COALESCE(approved_at,''))<>''
                 )
             )""",
        (owner_id, service, reading_date),
    ).fetchone()
    if current_reference is not None:
        con.execute(
            "INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
            (current_reference["id_lectura"], period_id),
        )
        con.execute(
            """UPDATE reading_observations
               SET status='carried_forward',effective_reading_id=?
               WHERE id_observation=?""",
            (current_reference["id_lectura"], observation_id),
        )
        return True
    confirmed_zero = con.execute(
        """SELECT id_lectura FROM lecturas_vecino
           WHERE id_propietario=? AND tipo=? AND fecha_lectura=?
             AND valor_acumulado=0 AND estado='real'""",
        (owner_id, service, reading_date),
    ).fetchone()
    if confirmed_zero is not None:
        con.execute(
            "INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
            (confirmed_zero["id_lectura"], period_id),
        )
        con.execute(
            """UPDATE reading_observations
               SET status='observed',effective_reading_id=?,previous_reading_id=NULL
               WHERE id_observation=?""",
            (confirmed_zero["id_lectura"], observation_id),
        )
        return True
    previous = con.execute(
        """SELECT id_lectura,valor_acumulado FROM lecturas_vecino
           WHERE id_propietario=? AND tipo=? AND fecha_lectura < ?
             AND (estado='real' OR (estado='estimado' AND (
                  metodo_estimacion IN ('carry_forward_zero','carry_forward_decrease')
                  OR (trim(COALESCE(approved_by,''))<>''
                      AND trim(COALESCE(approved_at,''))<>''))))
           ORDER BY fecha_lectura DESC,id_lectura DESC LIMIT 1""",
        (owner_id, service, reading_date),
    ).fetchone()
    if previous is None:
        con.execute(
            "UPDATE reading_observations SET status='review_required' WHERE id_observation=?",
            (observation_id,),
        )
        return False
    current = con.execute(
        """SELECT id_lectura,valor_acumulado,estado,metodo_estimacion
           FROM lecturas_vecino WHERE id_propietario=? AND tipo=? AND fecha_lectura=?""",
        (owner_id, service, reading_date),
    ).fetchone()
    if current is not None and (
        abs(float(current["valor_acumulado"]) - float(previous["valor_acumulado"])) > 0.01
        or current["estado"] == "real"
    ):
        con.execute(
            "UPDATE reading_observations SET status='conflict' WHERE id_observation=?",
            (observation_id,),
        )
        return False
    if current is None:
        cursor = con.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,
                metodo_estimacion,fuente,notas)
               VALUES (?,?,?,?,?,'estimado','carry_forward_zero',?,?)""",
            (
                owner_id, period_id, service, reading_date, previous["valor_acumulado"],
                source_path, f"Lectura 0 recibida; se conserva la lectura válida de {reading_date}.",
            ),
        )
        effective_id = int(cursor.lastrowid)
    else:
        effective_id = int(current["id_lectura"])
    con.execute(
        "INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
        (effective_id, period_id),
    )
    con.execute(
        """UPDATE reading_observations
           SET status='carried_forward',effective_reading_id=?,previous_reading_id=?
           WHERE id_observation=?""",
        (effective_id, previous["id_lectura"], observation_id),
    )
    return True


def apply_decrease_carry_forward(
    con: sqlite3.Connection,
    *,
    owner_id: int,
    service: str,
    reading_date: str,
    period_id: int,
    observation_id: int,
    source_path: str,
) -> bool:
    """Publica la última lectura fiable cuando la observación disminuye.

    El valor observado nunca se modifica. La proyección canónica temporal
    evita consumos negativos y se reemplaza naturalmente cuando llega una
    lectura real igual o superior a la última fiable.
    """
    previous = con.execute(
        """SELECT id_lectura,valor_acumulado FROM lecturas_vecino
           WHERE id_propietario=? AND tipo=? AND fecha_lectura < ?
             AND valor_acumulado>0
             AND (estado='real' OR (estado='estimado' AND (
                  metodo_estimacion IN ('carry_forward_zero','carry_forward_decrease')
                  OR (metodo_estimacion='counter_reset_carry_forward'
                      AND trim(COALESCE(approved_by,''))<>''
                      AND trim(COALESCE(approved_at,''))<>''))))
           ORDER BY fecha_lectura DESC,id_lectura DESC LIMIT 1""",
        (owner_id, service, reading_date),
    ).fetchone()
    if previous is None:
        con.execute(
            "UPDATE reading_observations SET status='review_required' WHERE id_observation=?",
            (observation_id,),
        )
        return False

    current = con.execute(
        """SELECT id_lectura,estado,metodo_estimacion,approved_by FROM lecturas_vecino
           WHERE id_propietario=? AND tipo=? AND fecha_lectura=?""",
        (owner_id, service, reading_date),
    ).fetchone()
    notes = (
        "Lectura acumulada inferior a la última fiable; se conserva "
        f"temporalmente la lectura {previous['valor_acumulado']}."
    )
    if current is None:
        cursor = con.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,
                metodo_estimacion,fuente,notas)
               VALUES (?,?,?,?,?,'estimado','carry_forward_decrease',?,?)""",
            (
                owner_id, period_id, service, reading_date,
                previous["valor_acumulado"], source_path, notes,
            ),
        )
        effective_id = int(cursor.lastrowid)
    elif current["estado"] == "contador_averiado" or (
        current["estado"] == "estimado"
        # Un cero conservado en la misma fecha vale lo mismo que esta bajada:
        # ambos publican la última lectura fiable, así que no hay conflicto.
        and current["metodo_estimacion"] in (None, "carry_forward_decrease", "carry_forward_zero")
        and not str(current["approved_by"] or "").strip()
    ):
        con.execute(
            """UPDATE lecturas_vecino
               SET valor_acumulado=?,estado='estimado',
                   metodo_estimacion='carry_forward_decrease',fuente=?,notas=?,
                   approved_by=NULL,approved_at=NULL
               WHERE id_lectura=?""",
            (previous["valor_acumulado"], source_path, notes, current["id_lectura"]),
        )
        effective_id = int(current["id_lectura"])
    else:
        con.execute(
            "UPDATE reading_observations SET status='conflict' WHERE id_observation=?",
            (observation_id,),
        )
        return False

    con.execute(
        "INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
        (effective_id, period_id),
    )
    con.execute(
        """UPDATE reading_observations
           SET status='carried_forward',effective_reading_id=?,previous_reading_id=?
           WHERE id_observation=?""",
        (effective_id, previous["id_lectura"], observation_id),
    )
    counter_field = "estado_contador_acs" if service == "ACS" else "estado_contador_cal"
    con.execute(
        f"UPDATE propietarios SET {counter_field}='ok' WHERE id_propietario=?",
        (owner_id,),
    )
    return True


def _confirmed_date(value: object) -> str:
    if not isinstance(value, str):
        raise ValueError("La fecha de una lectura confirmada es obligatoria")
    normalized = value.strip()
    try:
        return datetime.strptime(normalized, "%Y-%m-%d").date().isoformat()
    except ValueError:
        raise ValueError("La fecha de una lectura confirmada no es válida") from None


def _confirmed_number(value: object) -> float:
    if isinstance(value, bool) or value is None:
        raise ValueError("El valor de una lectura confirmada es obligatorio")
    try:
        number = float(str(value).strip().replace(",", "."))
    except ValueError:
        raise ValueError("El valor de una lectura confirmada debe ser numérico") from None
    if not math.isfinite(number):
        raise ValueError("El valor de una lectura confirmada debe ser finito")
    return number


def _insert_confirmed_reading(
    con: sqlite3.Connection,
    owner_id: int,
    period_id: int,
    service: str,
    reading_date: str,
    value: float,
    state: str,
    source_path: str,
    notes: str | None = None,
) -> bool:
    existing = con.execute(
        """SELECT id_lectura,valor_acumulado,estado,metodo_estimacion,approved_by,approved_at
           FROM lecturas_vecino WHERE id_propietario=? AND tipo=? AND fecha_lectura=?""",
        (owner_id, service, reading_date),
    ).fetchone()
    if existing is not None:
        if (
            state == "real" and value > 0 and existing["estado"] == "estimado"
            and existing["metodo_estimacion"] in ("carry_forward_zero", "carry_forward_decrease")
            and not (existing["approved_by"] and existing["approved_at"])
        ):
            # La lectura conservada era un sustituto temporal: la real la reemplaza.
            con.execute(
                """UPDATE lecturas_vecino
                   SET valor_acumulado=?,estado='real',metodo_estimacion=NULL,fuente=?,notas=?,
                       approved_by=NULL,approved_at=NULL
                   WHERE id_lectura=?""",
                (value, source_path, notes, existing["id_lectura"]),
            )
            con.execute("INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
                        (existing["id_lectura"], period_id))
            return True
        if abs(existing["valor_acumulado"] - value) > 0.01:
            return False
        if state == "real" and (existing['estado'] == 'contador_averiado' or
                (existing['estado'] == 'estimado' and not (existing['approved_by'] and existing['approved_at']))):
            return False
        con.execute("INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
                    (existing['id_lectura'], period_id))
        return True
    cursor = con.execute(
        """INSERT INTO lecturas_vecino
           (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,fuente,notas)
           VALUES (?,?,?,?,?,?,?,?)""",
        (owner_id, period_id, service, reading_date, value, state, source_path, notes),
    )
    con.execute("INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
                (cursor.lastrowid, period_id))
    return True


def _counter_reset_status(
    con: sqlite3.Connection, document_id: int, field_name: str,
    initial_date: str, final_date: str,
) -> str | None:
    row = con.execute(
        """SELECT i.status FROM review_issues i
           JOIN regularization_cases c ON c.id_case=i.id_case
           LEFT JOIN counter_reset_targets t ON t.id_issue=i.id_issue
           LEFT JOIN lecturas_vecino a ON a.id_lectura=t.initial_reading_id
           LEFT JOIN lecturas_vecino b ON b.id_lectura=t.final_reading_id
           WHERE i.id_document=? AND i.code='COUNTER_RESET'
             AND (i.field_name=? OR substr(i.field_name,1,instr(i.field_name,'|')-1)=?)
             AND ((t.id_issue IS NOT NULL AND a.fecha_lectura=? AND b.fecha_lectura=?)
                  OR (t.id_issue IS NULL AND (i.field_name=?
                      OR (i.field_name=? AND c.fecha_inicio=? AND c.fecha_fin=?))))
           ORDER BY i.id_issue DESC LIMIT 1""",
        (document_id, field_name, field_name, initial_date, final_date,
         f"{field_name}|{initial_date}/{final_date}", field_name, initial_date, final_date),
    ).fetchone()
    return row["status"] if row is not None else None


def _zero_review_status(
    con: sqlite3.Connection, document_id: int, field_name: str,
) -> str | None:
    """Estado de la última revisión de este cero en esta misma fuente.

    Sin esta comprobación, cada reaplicación de la fuente volvía a abrir la
    incidencia que la persona acababa de cerrar: resolvías, se reaplicaba el
    fichero, se detectaba el mismo cero y nacía una incidencia nueva. En la
    658 llegaron a encadenarse seis para la misma vivienda.
    """
    row = con.execute(
        """SELECT status FROM review_issues
           WHERE id_document=? AND code='READING_ZERO_REVIEW' AND field_name=?
           ORDER BY id_issue DESC LIMIT 1""",
        (document_id, field_name),
    ).fetchone()
    return row["status"] if row is not None else None



def _create_reading_issue(
    con: sqlite3.Connection,
    case_id: int,
    document_id: int,
    code: str,
    field_name: str,
    message: str,
    detected_value: str | None = None,
):
    return document_review.create_review_issue(
        con, case_id, document_id, code=code, field_name=field_name,
        message=message, detected_value=detected_value,
    )

def _normalizar_vivienda(codigo: str) -> str:
    """
    Normaliza el código de vivienda para comparación robusta.
    'BL1 BAJO IZDA' → 'BL1BAJOIZDA'
    'BL1 1 IZDA' → 'BL11IZDA'
    """
    # Quitar espacios, puntos, º
    return re.sub(r'[\s\.º°]', '', codigo.upper())


def _insertar_o_detectar_conflicto(con, id_prop, id_periodo, tipo, fecha, valor, vivienda):
    """
    Inserta una lectura. Si ya existe una para (propietario, tipo, fecha) —
    algo habitual porque el periodo final de un informe Metrigest coincide
    con el periodo inicial del siguiente — comprueba que el valor coincida.
    Si coincide (o casi: contadores no dan decimales exactos), es un
    duplicado normal y se ignora. Si NO coincide, son dos informes oficiales
    de Metrigest contradiciéndose sobre la misma lectura del mismo contador
    el mismo día — no se puede saber automáticamente cuál es la buena, así
    que se reporta como conflicto en vez de quedarse callado con el primero
    que llegó (que es justo el bug que causó el -40.433 de la 644).

    Devuelve (insertada: bool, conflicto: dict|None).
    """
    try:
        con.execute("""
            INSERT INTO lecturas_vecino
                (id_propietario, id_periodo, tipo, fecha_lectura,
                 valor_acumulado, estado, fuente)
            VALUES (?,?,?,?,?,?,?)
        """, (id_prop, id_periodo, tipo, fecha, valor, "real", "metrigest_pdf"))
        return True, None
    except sqlite3.IntegrityError:
        existente = con.execute("""
            SELECT valor_acumulado FROM lecturas_vecino
            WHERE id_propietario=? AND tipo=? AND fecha_lectura=?
        """, (id_prop, tipo, fecha)).fetchone()
        valor_existente = existente["valor_acumulado"] if existente else None
        if valor_existente is not None and abs(valor_existente - valor) > 0.01:
            return False, {
                "vivienda": vivienda, "tipo": tipo, "fecha": fecha,
                "valor_en_bd": valor_existente, "valor_en_este_informe": valor,
            }
        return False, None


def _inferir_nombre_periodo(fecha_inicio: str) -> str:
    """
    Infiere el nombre del periodo a partir de la fecha de inicio.
    '2025-08-25' → '2024-2025'
    '2026-01-30' → '2025-2026'
    """
    try:
        año = int(fecha_inicio[:4])
        mes = int(fecha_inicio[5:7])
        # Si la lectura es en la primera mitad del año, pertenece al ejercicio anterior
        if mes <= 8:
            return f"{año-1}-{año}"
        else:
            return f"{año}-{año+1}"
    except (ValueError, IndexError):
        return "2024-2025"


# ---------------------------------------------------------------------------
# PROCESAR CARPETA COMPLETA
# ---------------------------------------------------------------------------

def procesar_carpeta(carpeta: str, ruta_bd: str,
                     ruta_proveedores: str = None) -> dict:
    """
    Procesa todos los PDFs Metrigest en una carpeta.
    Sólo procesa archivos que contengan 'METRIGEST' o 'Resumen' en el nombre.
    """
    archivos = [
        f for f in os.listdir(carpeta)
        if f.lower().endswith(".pdf")
        and ("metrigest" in f.lower() or "resumen" in f.lower())
    ]

    if not archivos:
        print(f"No se encontraron PDFs Metrigest en {carpeta}")
        return {"ok": True, "procesados": 0}

    print(f"\n📂 {len(archivos)} PDF(s) Metrigest en {carpeta}\n")

    total_insertadas = 0
    total_errores = 0

    for nombre in sorted(archivos):
        ruta = os.path.join(carpeta, nombre)
        print(f"  → {nombre}")
        resultado = importar_lecturas_pdf(ruta, ruta_bd,
                                           ruta_proveedores=ruta_proveedores)
        if resultado.get("ok"):
            total_insertadas += resultado.get("lecturas_insertadas", 0)
        else:
            print(f"     ❌ {resultado.get('error', '')}")
            total_errores += 1

    print(f"\n  Total lecturas insertadas: {total_insertadas}")
    print(f"  Total errores: {total_errores}")
    return {"ok": total_errores == 0, "lecturas_insertadas": total_insertadas}


# ---------------------------------------------------------------------------
# EJECUCIÓN DIRECTA
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Importa lecturas Metrigest a la BD"
    )
    parser.add_argument("--pdf",      help="Ruta a un PDF Metrigest específico")
    parser.add_argument("--carpeta",  help="Carpeta con PDFs Metrigest")
    parser.add_argument("--bd",       default=str(RUTA_BD), help="Ruta a gestion.db")
    parser.add_argument("--no-mover", action="store_true",
                        help="No mover el PDF a procesados/")
    args = parser.parse_args()

    if args.pdf:
        print(f"\n=== IMPORTANDO LECTURAS METRIGEST ===")
        resultado = importar_lecturas_pdf(
            ruta_pdf=args.pdf,
            ruta_bd=args.bd,
            mover_procesado=not args.no_mover,
        )
        if resultado.get("ok"):
            print(f"\n✅ OK — {resultado.get('lecturas_insertadas', 0)} lecturas insertadas")
        else:
            print(f"\n❌ Error: {resultado.get('error', '')}")

    elif args.carpeta:
        procesar_carpeta(args.carpeta, args.bd)

    else:
        # Por defecto: procesar la carpeta entrada/
        procesar_carpeta(str(RUTA_ENTRADA), args.bd)
