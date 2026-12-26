"""Generación reproducible y atómica del Excel oficial de un expediente."""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import sqlite3
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Callable, Mapping
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import document_review
import cuotas_servicio
from fixed_costs import load_fixed_costs, write_fixed_costs, unconfirmed_template_costs, inherited_cost_message
import other_expenses
import case_coherence
from excel_profiles import (
    ExcelProfile,
    calculate_profile_sha256,
    configured_profile_paths,
    load_profile,
    prepare_invoice_template,
)
from excel_validation import SUPPLY_IDENTITY_CELLS, other_expense_year_columns, validate_workbook, workbook_fingerprint
from office_recalculation import (
    LibreOfficeRecalculator, WorkbookRecalculator,
    restore_design_with_calculated_values,
)


class ExportBlockedError(ValueError):
    """El expediente no reúne las condiciones para una salida oficial."""


@dataclass(frozen=True)
class ExportResult:
    id_export_run: int
    output_path: Path
    backup_path: Path | None
    stage: str
    input_hash: str


ProgressCallback = Callable[[str, dict[str, Any]], None]


def _emit(progress: ProgressCallback | None, stage: str, **payload: Any) -> None:
    if progress is not None:
        progress(stage, payload)


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        while chunk := handle.read(64 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


def _cents(value: Any) -> int:
    amount = Decimal(str(value or 0)).quantize(Decimal("0.01"), ROUND_HALF_UP)
    return int(amount * 100)


def _safe_date(value: str | None) -> date | None:
    if not value:
        return None
    try:
        return date.fromisoformat(value[:10])
    except ValueError as error:
        raise ExportBlockedError(f"Fecha normalizada no válida: {value!r}") from error


def _has_table(connection: sqlite3.Connection, name: str) -> bool:
    return connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,),
    ).fetchone() is not None


def _profile_for_community(
    connection: sqlite3.Connection,
    project_root: Path,
    community_code: str,
    community_id: int,
    *, allow_missing: bool = False,
) -> ExcelProfile | None:
    """Resuelve primero el perfil que ya está activo en la base.

    Un JSON nuevo para la misma comunidad no puede cambiar silenciosamente el
    formato de un expediente histórico. Sólo el primer uso, sin registro,
    puede escoger el único perfil compatible disponible.
    """
    active = []
    if not allow_missing or _has_table(connection, "excel_template_profiles"):
        active = connection.execute(
            """SELECT profile_key,profile_version,profile_sha256 FROM excel_template_profiles
               WHERE id_comunidad=? AND status='active'
               ORDER BY id_template_profile""",
            (community_id,),
        ).fetchall()
    if len(active) > 1:
        raise ExportBlockedError(
            f"Hay varios perfiles activos para la comunidad {community_code}"
        )
    if active:
        row = active[0]
        try:
            profile = load_profile(row["profile_key"], project_root)
        except (LookupError, ValueError) as error:
            raise ExportBlockedError(
                f"No se puede cargar el perfil activo {row['profile_key']}: {error}"
            ) from error
        if profile.version != row["profile_version"]:
            raise ExportBlockedError("La versión del perfil activo no coincide con su registro")
        if calculate_profile_sha256(profile, project_root) != row["profile_sha256"]:
            raise ExportBlockedError(
                "La huella del perfil activo no coincide con su registro; reimporte y revalide"
            )
        if profile.community_code != str(community_code):
            raise ExportBlockedError("El perfil activo no corresponde a la comunidad")
        return profile

    matches: list[ExcelProfile] = []
    for path in configured_profile_paths(project_root):
        try:
            profile = load_profile(path.stem, project_root)
        except (LookupError, ValueError):
            continue
        if profile.community_code == str(community_code):
            matches.append(profile)
    if not matches:
        if allow_missing:
            return None
        raise ExportBlockedError(
            f"No hay un perfil Excel configurado para la comunidad {community_code}"
        )
    if len(matches) != 1:
        keys = ", ".join(profile.key for profile in matches)
        raise ExportBlockedError(
            f"Hay varios perfiles activos posibles para la comunidad {community_code}: {keys}"
        )
    profile = matches[0]
    if not profile.workbook_layout:
        raise ExportBlockedError(f"El perfil {profile.key} no declara rangos de escritura")
    return profile


def _input_case_context(connection: sqlite3.Connection, id_case: int) -> sqlite3.Row:
    """Contexto canónico de un expediente para calcular su huella de entrada."""
    row = connection.execute(
        """SELECT c.id_case,c.id_comunidad,c.nombre,c.fecha_inicio,c.fecha_fin,
                  c.estado,c.id_periodo,co.codigo,co.nombre AS comunidad_nombre
           FROM regularization_cases c
           JOIN comunidades co ON co.id_comunidad=c.id_comunidad
           WHERE c.id_case=?""",
        (id_case,),
    ).fetchone()
    if row is None:
        raise ExportBlockedError("El expediente no existe")
    return row


def _case_context(connection: sqlite3.Connection, id_case: int) -> sqlite3.Row:
    row = _input_case_context(connection, id_case)
    if row["estado"] != "ready_for_calculation":
        raise ExportBlockedError(
            "El expediente debe estar listo para cálculo antes de generar el Excel"
        )
    if row["id_periodo"] is None:
        raise ExportBlockedError("El expediente no tiene un período ligado")
    period = connection.execute(
        """SELECT id_comunidad,fecha_inicio,fecha_fin FROM periodos WHERE id_periodo=?""",
        (row["id_periodo"],),
    ).fetchone()
    if period is None or int(period["id_comunidad"]) != int(row["id_comunidad"]):
        raise ExportBlockedError("El período ligado no pertenece a la comunidad")
    if period["fecha_inicio"] != row["fecha_inicio"] or period["fecha_fin"] != row["fecha_fin"]:
        raise ExportBlockedError("Las fechas del período no coinciden con el expediente")
    issue_count = connection.execute(
        "SELECT COUNT(*) FROM review_issues WHERE id_case=? AND status='open'",
        (id_case,),
    ).fetchone()[0]
    if issue_count:
        raise ExportBlockedError(
            f"Hay {issue_count} incidencia(s) abierta(s); revísalas antes de exportar"
        )
    invalid_documents = connection.execute(
        """SELECT COUNT(*) FROM source_documents
           WHERE id_case=? AND status NOT IN ('validated','not_applicable')""",
        (id_case,),
    ).fetchone()[0]
    if invalid_documents:
        raise ExportBlockedError("Hay fuentes del expediente pendientes de validación")
    if document_review.case_has_unapplied_sources(connection, id_case):
        raise ExportBlockedError("Hay fuentes pendientes de confirmar y aplicar antes de exportar")
    return row


def calculate_case_input_hash(
    connection: sqlite3.Connection,
    *,
    id_case: int,
    project_root: Path,
    profile: ExcelProfile | None = None,
) -> str:
    """Devuelve la huella canónica de las entradas actuales de un expediente.

    Esta es la única puerta pública para comparar las entradas usadas por el
    Excel oficial con las que pretende usar un reparto posterior. Si el
    llamante conoce el perfil que empleó una salida histórica debe pasarlo para
    impedir que un perfil activo más nuevo cambie la huella silenciosamente.
    """
    case = _input_case_context(connection, id_case)
    root = Path(project_root).resolve()
    selected_profile = profile or _profile_for_community(
        connection, root, case["codigo"], int(case["id_comunidad"])
    )
    if selected_profile.community_code != str(case["codigo"]):
        raise ExportBlockedError("El perfil no corresponde a la comunidad del expediente")
    profile_hash = calculate_profile_sha256(selected_profile, root)
    return _input_hash(connection, case, selected_profile, profile_hash)


def _required_parameter_keys(profile: ExcelProfile) -> set[str]:
    result: set[str] = set()
    for concept in profile.concepts:
        if not concept.required:
            continue
        for source in (concept.actual_source, concept.billed_source):
            if source and source.startswith("period_parameters."):
                result.add(source.split(".", 1)[1])
    return result


def supply_review(connection, community_id, period_id, modules=("GAS", "AGUA", "ELECTRICIDAD")):
    """Misma comprobación en el histórico y en el libro de reparto."""
    errors = [item.message for item in case_coherence.supply_findings(connection, community_id, period_id)
              if not item.accepted]
    units = set()
    for row in connection.execute(
        """SELECT tipo_suministro, num_factura, id_factura, consumo_total, unidad_consumo,
                  termino_fijo, termino_variable, importe_total FROM facturas
           WHERE id_comunidad=? AND id_periodo=?""", (community_id, period_id)
    ):
        kind, number, key, usage, unit, fixed, variable, total = row
        if kind not in modules or kind not in ("GAS", "ELECTRICIDAD", "AGUA"):
            continue
        label = f"{kind} {number or key}"
        try:
            valid = usage is not None and Decimal(str(usage)).is_finite()
        except ArithmeticError:
            valid = False
        if not valid:
            errors.append(f"{label}: falta un consumo válido. Confirma el consumo, incluso si es cero.")
        if kind == "GAS":
            normalized = str(unit or "").strip().lower().replace("³", "3")
            if normalized not in ("m3", "kwh"):
                errors.append(f"{label}: confirma la unidad del gas (kWh o m³).")
            else:
                units.add(normalized)
        if (fixed is None) != (variable is None) and total:
            missing = "fijo" if fixed is None else "variable"
            errors.append(f"{label}: falta el término {missing}. Confirma su importe, incluso si es cero.")
    if len(units) > 1:
        errors.append("GAS: el ejercicio mezcla m³ y kWh. Confirma todos los consumos en la misma unidad.")
    if connection.execute("SELECT 1 FROM sqlite_master WHERE name='review_issues'").fetchone():
        for name, field in connection.execute(
            """SELECT d.original_name,r.field_name FROM review_issues r
               JOIN source_documents d ON d.id_document=r.id_document
               JOIN regularization_cases c ON c.id_case=r.id_case
               WHERE c.id_comunidad=? AND c.id_periodo=? AND r.status='open'
                 AND d.document_kind='invoice' AND d.status<>'not_applicable'
                 AND (r.code='INVOICE_CONFLICT' OR (r.code='MISSING_REQUIRED_FIELD'
                      AND r.field_name IN ('termino_fijo','termino_variable','consumo_total','consumo_kwh','consumo_m3')))""",
            (community_id, period_id),
        ):
            errors.append(f"{name}: revisión pendiente de {field}.")
    return errors


def _validate_normalized_inputs(
    connection: sqlite3.Connection,
    case: sqlite3.Row,
    profile: ExcelProfile,
) -> None:
    period_id = int(case["id_periodo"])
    for module in ("GAS", "ELECTRICIDAD", "AGUA"):
        if module not in profile.active_modules:
            continue
        count = connection.execute(
            """SELECT COUNT(*) FROM facturas
               WHERE id_comunidad=? AND id_periodo=? AND tipo_suministro=?""",
            (case["id_comunidad"], period_id, module),
        ).fetchone()[0]
        if not count:
            raise ExportBlockedError(f"Faltan facturas normalizadas de {module}")
        incomplete = connection.execute(
            """SELECT COUNT(*) FROM facturas f
               WHERE f.id_comunidad=? AND f.id_periodo=? AND f.tipo_suministro=?
                 AND (f.fecha_factura IS NULL OR f.fecha_inicio IS NULL OR f.fecha_fin IS NULL
                      OR f.importe_total IS NULL
                      OR NOT EXISTS (
                          SELECT 1 FROM invoice_components c
                          WHERE c.id_factura=f.id_factura AND c.component_key='total'
                      ))""",
            (case["id_comunidad"], period_id, module),
        ).fetchone()[0]
        if incomplete:
            raise ExportBlockedError(f"Hay facturas de {module} con datos obligatorios incompletos")
        invoices = connection.execute(
            """SELECT f.id_factura,f.termino_fijo,f.termino_variable,f.importe_total,
                      MAX(CASE WHEN c.component_key='fixed' THEN c.amount END) AS fixed_component,
                      MAX(CASE WHEN c.component_key='variable' THEN c.amount END) AS variable_component,
                      MAX(CASE WHEN c.component_key='total' THEN c.amount END) AS total_component
               FROM facturas f JOIN invoice_components c ON c.id_factura=f.id_factura
               WHERE f.id_comunidad=? AND f.id_periodo=? AND f.tipo_suministro=?
               GROUP BY f.id_factura""",
            (case["id_comunidad"], period_id, module),
        ).fetchall()
        for invoice in invoices:
            fixed = _cents(invoice["termino_fijo"])
            variable = _cents(invoice["termino_variable"])
            total = _cents(invoice["importe_total"])
            if (
                fixed != _cents(invoice["fixed_component"])
                or variable != _cents(invoice["variable_component"])
                or total != _cents(invoice["total_component"])
            ):
                raise ExportBlockedError(
                    f"Los componentes de la factura {invoice['id_factura']} de {module} "
                    "no coinciden con los guardados en la factura"
                )
            # El desglose de término fijo y variable se extrae del PDF y no es
            # fiable: unas facturas no lo traen, en otras deja fuera impuestos
            # o alquiler de equipos, y en las de varias páginas mezcla cifras.
            # El importe total sí es de fiar y es el que usa el reparto, así
            # que un desglose que no cuadre no detiene el expediente: se
            # escribe sólo el total (ver _write_derived_formula).

    parameters = {
        row[0]
        for row in connection.execute(
            """SELECT parameter_key FROM period_parameters
               WHERE id_comunidad=? AND id_periodo=? AND numeric_value IS NOT NULL""",
            (case["id_comunidad"], period_id),
        )
    }
    # Los importes de ACS y calefacción no son entradas: el libro los calcula
    # en su hoja de análisis a partir de las facturas (coste real) y de la hoja
    # de cobros (importe cobrado). Exigirlos aquí pedía a mano justo lo que el
    # modelo deduce, y escribirlos habría machacado sus fórmulas. Sólo se
    # reclaman cuando la comunidad no tiene cuotas anotadas de las que partir.
    calculados = {
        clave
        for servicio, prefijo in (("ACS", "acs"), ("CALEFACCION", "heating"))
        if servicio in profile.active_modules
        and cuotas_servicio.resumen(
            connection, community_id=case["id_comunidad"],
            period_id=period_id, servicio=servicio,
        ).apuntes
        for clave in (
            f"{prefijo}_fixed_actual", f"{prefijo}_variable_actual",
            f"{prefijo}_fixed_billed", f"{prefijo}_variable_billed",
        )
    }
    missing_parameters = sorted(
        _required_parameter_keys(profile).difference(parameters).difference(calculados)
    )
    if missing_parameters:
        servicios = sorted({
            "ACS" if clave.startswith("acs_") else "calefacción"
            for clave in missing_parameters
            if clave.startswith(("acs_", "heating_"))
        })
        if servicios:
            raise ExportBlockedError(
                "Faltan las cuotas cobradas de " + " y ".join(servicios)
                + ". Anótalas en «Cuotas cobradas» y vuelve a generar: de ellas "
                "sale el importe cobrado del análisis."
            )
        raise ExportBlockedError(
            "Faltan parámetros normalizados: " + ", ".join(missing_parameters)
        )
    for reading_type in _profile_reading_types(profile):
        # Garajes y locales no tienen contador de ACS ni de calefacción: pedirles
        # lecturas de apertura y cierre hacía fallar a toda la comunidad.
        owners = connection.execute(
            """SELECT id_propietario FROM propietarios
               WHERE id_comunidad=? AND activo=1 AND tipo_unidad='vivienda'""",
            (case["id_comunidad"],),
        ).fetchall()
        if not owners:
            raise ExportBlockedError(
                f"No hay viviendas activas para las lecturas {reading_type}"
            )
        # Mismas fechas que usará la hoja: la última lectura antes de que
        # arranque el período y la última que cabe dentro, no el día exacto
        # de inicio y fin del ejercicio.
        fecha_inicial, fecha_final = _boundary_reading_dates(
            connection, case, reading_type,
        )
        for owner in owners:
            readings = connection.execute(
                """SELECT fecha_lectura,valor_acumulado,estado FROM period_readings
                   WHERE id_propietario=? AND id_periodo=? AND tipo=?
                   ORDER BY fecha_lectura""",
                (owner[0], period_id, reading_type),
            ).fetchall()
            dates = {reading["fecha_lectura"] for reading in readings}
            if fecha_inicial not in dates or fecha_final not in dates:
                raise ExportBlockedError(
                    f"Faltan lecturas {reading_type} de {fecha_inicial} o {fecha_final}"
                )
            if any(reading["estado"] in ("sin_lectura", "contador_averiado") for reading in readings):
                raise ExportBlockedError(f"Hay una lectura {reading_type} sin validar")


def _template_registration(
    connection: sqlite3.Connection,
    case: sqlite3.Row,
    profile: ExcelProfile,
    project_root: Path,
) -> tuple[int, Path, str]:
    root = project_root.resolve()
    template = (root / profile.template_relative_path).resolve()
    try:
        template.relative_to(root)
    except ValueError:
        raise ExportBlockedError("La plantilla queda fuera del proyecto") from None
    if not template.is_file():
        raise ExportBlockedError(f"No existe la plantilla registrada: {template}")
    template_hash = _sha256(template)
    active = connection.execute(
        """SELECT id_template_profile,profile_key,profile_version,
                  template_relative_path,template_sha256,profile_sha256
           FROM excel_template_profiles
           WHERE id_comunidad=? AND status='active'
           ORDER BY id_template_profile DESC""",
        (case["id_comunidad"],),
    ).fetchall()
    if active:
        matching = [
            row for row in active
            if row["profile_key"] == profile.key and row["profile_version"] == profile.version
        ]
        if len(active) != 1 or not matching:
            raise ExportBlockedError("El perfil activo registrado no coincide con el expediente")
        row = matching[0]
        if (
            row["template_relative_path"] != profile.template_relative_path
            or row["template_sha256"] != template_hash
        ):
            raise ExportBlockedError(
                "La plantilla cambió respecto del hash registrado; registra una nueva versión"
            )
        if row["profile_sha256"] != calculate_profile_sha256(profile, project_root):
            raise ExportBlockedError(
                "La huella del perfil cambió respecto del registro; reimporte y revalide"
            )
        return int(row["id_template_profile"]), template, template_hash
    profile_hash = calculate_profile_sha256(profile, project_root)
    cursor = connection.execute(
        """INSERT INTO excel_template_profiles
           (id_comunidad,profile_key,profile_version,template_relative_path,
            template_sha256,profile_sha256,status)
           VALUES (?,?,?,?,?,?,'active')""",
        (
            case["id_comunidad"], profile.key, profile.version,
            profile.template_relative_path, template_hash, profile_hash,
        ),
    )
    connection.commit()
    return int(cursor.lastrowid), template, template_hash


def _query_dicts(connection: sqlite3.Connection, query: str, parameters: tuple) -> list[dict]:
    cursor = connection.execute(query, parameters)
    names = [description[0] for description in cursor.description]
    return [dict(zip(names, row)) for row in cursor.fetchall()]


def _profile_reading_types(profile: ExcelProfile) -> tuple[str, ...]:
    """Tipos de contador que forman parte de las entradas del perfil.

    Los libros de ACS no deben invalidarse por una lectura de calefacción que
    no utilizan, mientras que un perfil de calefacción sí debe fijar esa
    lectura en su huella de entrada. Se reconocen tanto módulos declarados
    como conceptos que usan la convención de nombre de cada servicio.
    """
    if profile.onboarding_configuration:
        return tuple(
            binding["module"]
            for binding in profile.onboarding_configuration["reading_bindings"]
        )
    types: set[str] = set()
    concept_keys = {concept.key for concept in profile.concepts}
    if "ACS" in profile.active_modules or any(key.startswith("acs_") for key in concept_keys):
        types.add("ACS")
    if "CALEFACCION" in profile.active_modules or any(
        key.startswith("heating_") for key in concept_keys
    ):
        types.add("CALEFACCION")
    return tuple(sorted(types))


def _expense_inputs(connection, case):
    start = _safe_date(case["fecha_inicio"])
    window = other_expenses.exercise_start_before(start, other_expenses.REPAIR_YEARS - 1)
    rows = _query_dicts(connection, """SELECT id_gasto,fecha,descripcion,importe_total,activo,
            COALESCE(años_amortizacion,1) AS years,tipo_gasto
        FROM gastos_extra WHERE id_comunidad=? AND activo=1 AND fecha BETWEEN ? AND ?
        ORDER BY id_gasto""", (case["id_comunidad"], window.isoformat(), case["fecha_fin"]))
    return [row for row in rows if _safe_date(row["fecha"]) >= other_expenses.exercise_start_before(
        start, min(max(int(row["years"]), 1), other_expenses.REPAIR_YEARS) - 1)]


def _input_hash(
    connection: sqlite3.Connection,
    case: sqlite3.Row,
    profile: ExcelProfile,
    profile_hash: str | None = None,
) -> str:
    profile_hash = profile_hash or profile.source_sha256
    if not profile_hash:
        raise ExportBlockedError("No se puede determinar la huella del perfil")
    period_id = int(case["id_periodo"])
    reading_types = _profile_reading_types(profile)
    reading_rows = []
    if reading_types:
        placeholders = ",".join("?" for _ in reading_types)
        reading_rows = _query_dicts(
            connection,
            f"""SELECT p.codigo_vivienda,l.tipo,l.fecha_lectura,l.valor_acumulado,l.estado,
                       l.metodo_estimacion,l.approved_by,l.approved_at
                FROM period_readings l JOIN propietarios p ON p.id_propietario=l.id_propietario
                WHERE p.id_comunidad=? AND l.id_periodo=? AND l.tipo IN ({placeholders})
                ORDER BY p.codigo_vivienda,l.tipo,l.fecha_lectura""",
            (case["id_comunidad"], period_id, *reading_types),
        )
        # Conservar la huella previa cuando no se ha usado ningún método.
        for reading in reading_rows:
            if reading["metodo_estimacion"] is None:
                del reading["metodo_estimacion"]
    payload = {
        "case": {key: case[key] for key in (
            "id_case", "id_comunidad", "codigo", "comunidad_nombre", "nombre",
            "fecha_inicio", "fecha_fin", "id_periodo"
        )},
        "profile": [profile.key, profile.version, profile_hash],
        "invoices": _query_dicts(
            connection,
            """SELECT id_factura,tipo_suministro,proveedor,num_factura,fecha_factura,cups_o_referencia,
                      fecha_inicio,fecha_fin,dias_facturados,consumo_total,unidad_consumo,
                      termino_fijo,termino_variable,importe_total
               FROM facturas WHERE id_comunidad=? AND id_periodo=? ORDER BY id_factura""",
            (case["id_comunidad"], period_id),
        ),
        "components": _query_dicts(
            connection,
            """SELECT c.id_factura,c.component_key,c.amount,c.unit
               FROM invoice_components c JOIN facturas f ON f.id_factura=c.id_factura
               WHERE f.id_comunidad=? AND f.id_periodo=?
               ORDER BY c.id_factura,c.component_key""",
            (case["id_comunidad"], period_id),
        ),
        "parameters": _query_dicts(
            connection,
            """SELECT parameter_key,numeric_value,text_value,unit
               FROM period_parameters WHERE id_comunidad=? AND id_periodo=?
               ORDER BY parameter_key""",
            (case["id_comunidad"], period_id),
        ),
        "readings": reading_rows,
        "eligible_expenses": _expense_inputs(connection, case),
        "owners": _query_dicts(
            connection,
            """SELECT id_propietario,codigo_vivienda,nombre_propietario,coeficiente,activo,tipo_unidad
               FROM propietarios WHERE id_comunidad=? ORDER BY id_propietario""",
            (case["id_comunidad"],),
        ),
    }
    # Una corrección del punto o del vínculo de abono invalida el Excel previo.
    adjustments = _query_dicts(connection, """SELECT DISTINCT f.id_factura,e.field_name,e.value
            FROM facturas f JOIN archivos_procesados a ON a.id_factura=f.id_factura
            JOIN extraction_candidates e ON a.nombre_archivo='source_document:' || e.id_document
            WHERE f.id_comunidad=? AND f.id_periodo=? AND e.validation_status='validated'
              AND e.field_name IN ('ajuste_original','ajuste_tipo')
            ORDER BY f.id_factura,e.field_name,e.value""", (case["id_comunidad"], period_id))
    if adjustments:
        payload['adjustments'] = adjustments
    related = case_coherence.adjustment_history(connection, case["id_comunidad"], period_id)
    if related:
        payload["adjustment_history"] = related
    cross_period = case_coherence.previous_overlaps(connection, case["id_comunidad"], period_id)
    if cross_period:
        payload["cross_period"] = cross_period
    from supply_inventory import entries
    inventory = entries(connection, case["id_comunidad"])
    if inventory:
        payload["supply_inventory"] = inventory
    from case_year_comparison import reference_snapshot
    history = reference_snapshot(connection, case)
    if history:
        payload['historical_reference'] = history
    # Lo deducido de las facturas (mantenimiento, lecturas y reparaciones a 5
    # años) también entra en el Excel; si cambia, el libro deja de estar al día.
    derived = {
        key: str(value) for key, value in other_expenses.automatic_fixed_costs(
            connection, case["id_comunidad"], case["fecha_inicio"], case["fecha_fin"],
        ).items()
    }
    if derived:
        payload['derived_fixed_costs'] = derived
    shares = [
        (item.invoice_id, item.invoice_date, str(item.share), str(item.total), item.years)
        for item in other_expenses.repair_shares(
            connection, case["id_comunidad"], case["fecha_inicio"], case["fecha_fin"],
        )
    ]
    if shares:
        payload['derived_repair_shares'] = shares
    # Lo cobrado a los vecinos alimenta el «importe cobrado» del análisis: si
    # cambia una cuota, el Excel y el reparto dejan de estar al día. Sólo se
    # incluye cuando existe, para no invalidar huellas de comunidades sin cuotas.
    fees = _query_dicts(
        connection,
        """SELECT servicio,concepto,fecha,importe,consumo,fecha_inicio,fecha_fin
           FROM cuotas_servicio WHERE id_comunidad=? AND id_periodo=?
           ORDER BY servicio,concepto,fecha""",
        (case["id_comunidad"], period_id),
    )
    if fees:
        payload["fees"] = fees
    encoded = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(encoded.encode("utf-8")).hexdigest()


def _input_columns(table: Mapping[str, Any]) -> Mapping[str, str]:
    """Columnas cuyo valor pertenece a la base de datos.

    Los perfiles nuevos separan explícitamente las columnas derivadas. La
    compatibilidad con el formato inicial se mantiene para perfiles ya
    registrados, pero nunca se toma una celda con fórmula como fila inválida.
    """
    return table.get("input_columns", table.get("columns", {}))


def _derived_columns(table: Mapping[str, Any]) -> Mapping[str, str]:
    return table.get("derived_columns", {})


def _set_cell_value(cell, value: Any) -> None:
    """Cambia contenido sin alterar el estilo efectivo de la plantilla."""
    style = copy(cell._style)
    cell.value = value
    cell._style = style


def _clear_table(sheet, table: Mapping[str, Any]) -> None:
    season = table.get("season_columns") or {}
    seasonal = [
        str(season[key]) for key in ("winter", "summer") if season.get(key)
    ]
    for row in range(int(table["start_row"]), int(table["end_row"]) + 1):
        for column in (*_input_columns(table).values(),
                       *_derived_columns(table).values(), *seasonal):
            cell = sheet[f"{column}{row}"]
            cell.value = None


def _available_table_rows(sheet, table: Mapping[str, Any]) -> list[int]:
    """Todas las filas declaradas son entradas; las fórmulas no las invalidan."""
    return list(range(int(table["start_row"]), int(table["end_row"]) + 1))


def _decimal_label(value: Decimal) -> str:
    return f"{value.normalize():f}".replace(".", ",")


def _write_derived_formula(
    sheet, row: int, columns: Mapping[str, str], total_value: float | None = None,
) -> None:
    """Escribe únicamente fórmulas que se derivan de insumos normalizados.

    Con desglose, el total es la suma de sus términos y se escribe como
    fórmula viva. Sin desglose —facturas que sólo traen el importe— se escribe
    el total tal cual: la fórmula daría cero y borraría el importe real.
    """
    total = columns.get("total")
    fixed = columns.get("fixed")
    variable = columns.get("variable")
    if not total:
        return
    celda = sheet[f"{total}{row}"]
    if isinstance(celda.value, str) and celda.value.startswith("="):
        return
    if fixed and variable:
        terminos = [sheet[f"{columna}{row}"].value for columna in (fixed, variable)]
        numericos = [valor for valor in terminos if isinstance(valor, (int, float))]
        suma = sum(Decimal(str(valor)) for valor in numericos)
        if numericos and (
            total_value is None or _cents(suma) == _cents(total_value)
        ):
            _set_cell_value(celda, f"={fixed}{row}+{variable}{row}")
            return
        # Si el desglose no cuadra con el total se conserva —es lo que dice la
        # factura y con ello concilia la base—, pero el total deja de ser su
        # suma y se escribe el importe real cobrado.
    if total_value is not None:
        _set_cell_value(celda, total_value)


def invoice_components_with_taxes(fixed: Any, variable: Any, total: Any) -> tuple[float, float]:
    """Término fijo y variable con su parte de impuestos, de modo que sumen el total.

    Las facturas suelen dar el desglose antes de impuestos (impuesto eléctrico,
    alquiler de equipos, IVA) y el total con todo incluido. El estudio calcula
    los % de término fijo y variable como fijo/total y variable/total: con el
    desglose sin impuestos esos % no suman 100 y una parte del coste no se
    reparte a nadie. Como en el estudio manual, los impuestos se reparten entre
    ambos términos en proporción a su importe. Sin desglose se devuelve tal cual.
    """
    fixed_value = Decimal(str(fixed or 0))
    variable_value = Decimal(str(variable or 0))
    total_cents = _cents(total)
    components = fixed_value + variable_value
    if not components:
        return float(fixed_value), float(variable_value)
    # Todo en céntimos: fijo + variable = total exacto, también cuando el
    # libro maestro trae importes con más de dos decimales.
    if abs(components - Decimal(total_cents) / 100) <= Decimal("0.01"):
        fixed_cents = _cents(fixed_value)
    else:
        fixed_cents = _cents(Decimal(total_cents) * fixed_value / components / 100)
    return fixed_cents / 100, (total_cents - fixed_cents) / 100


_TEMPORADA_POR_DEFECTO = ("12-01", "05-31")


def _season_boundary(value: Any, fallback: str) -> tuple[int, int]:
    """Lee un 'MM-DD' de configuración y lo deja como (mes, día)."""
    texto = str(value or fallback).strip()
    try:
        month, _, day = texto.partition("-")
        boundary = (int(month), int(day))
    except ValueError:
        raise ExportBlockedError(f"Límite de temporada no válido: {texto!r}") from None
    if not (1 <= boundary[0] <= 12 and 1 <= boundary[1] <= 31):
        raise ExportBlockedError(f"Límite de temporada fuera de rango: {texto!r}")
    return boundary


def _season_parameters(connection, community_id, period_id):
    return dict(connection.execute(
        """SELECT parameter_key, text_value FROM period_parameters
           WHERE id_comunidad=? AND id_periodo=?""", (community_id, period_id),
    ))


def _season_dates(module, columns, parameters, defaults=_TEMPORADA_POR_DEFECTO):
    start = parameters.get(f"winter_season_start:{module}") or columns.get("winter_start")
    end = parameters.get(f"winter_season_end:{module}") or columns.get("winter_end")
    return _season_boundary(start, defaults[0]), _season_boundary(end, defaults[1])


def historical_heating_seasons(connection, project_root, community_id, period_id, modules):
    """Calendarios del ejercicio para los bloques históricos de gas y electricidad."""
    if not modules:
        return {}
    code = connection.execute(
        "SELECT codigo FROM comunidades WHERE id_comunidad=?", (community_id,),
    ).fetchone()[0]
    profile = _profile_for_community(connection, project_root, code, community_id, allow_missing=True)
    tables = profile.workbook_layout.get("tables", {}) if profile else {}
    parameters = (_season_parameters(connection, community_id, period_id)
                  if _has_table(connection, "period_parameters") else {})
    seasons = {}
    for module in modules:
        columns = tables.get(module, {}).get("season_columns") or {}
        # En libros antiguos sin calendario, junio a septiembre eran verano.
        defaults = _TEMPORADA_POR_DEFECTO if columns else ("10-01", "05-31")
        seasons[module] = _season_dates(module, columns, parameters, defaults)
    return seasons


def _season_columns(
    connection: sqlite3.Connection,
    case: sqlite3.Row,
    module: str,
    table: Mapping[str, Any],
) -> tuple[str, str, tuple[int, int], tuple[int, int]] | None:
    """Columnas y fechas de la temporada de calefacción de un suministro.

    Cada suministro tiene la suya: en el modelo del despacho el gas cuenta como
    invierno lo que cierra entre el 1 de diciembre y el 31 de mayo, y la
    electricidad entre el 1 de noviembre y el 30 de abril. El período puede
    redefinirlas sin tocar el perfil.
    """
    # El perfil congela sus mapas (MappingProxyType), así que no basta con
    # comprobar dict: sin esto el reparto verano/invierno se saltaba entero.
    columnas = table.get("season_columns")
    if not isinstance(columnas, Mapping):
        return None
    invierno, verano = columnas.get("winter"), columnas.get("summer")
    if not invierno or not verano:
        return None
    parameters = _season_parameters(connection, case["id_comunidad"], case["id_periodo"])
    start, end = _season_dates(module, columnas, parameters)
    return str(invierno), str(verano), start, end


def _is_winter(day: date | None, start: tuple[int, int], end: tuple[int, int]) -> bool:
    """La temporada cruza el cambio de año, así que se comprueba en dos tramos."""
    if day is None:
        return False
    moment = (day.month, day.day)
    if start <= end:
        return start <= moment <= end
    return moment >= start or moment <= end


def _write_invoice_table(
    connection: sqlite3.Connection,
    workbook,
    case: sqlite3.Row,
    module: str,
    table: Mapping[str, Any],
) -> None:
    sheet = workbook[table["sheet"]]
    available_rows = _available_table_rows(sheet, table)
    _clear_table(sheet, table)
    invoices = connection.execute(
        """SELECT fecha_factura,fecha_inicio,fecha_fin,dias_facturados,
                  consumo_total,termino_fijo,termino_variable,importe_total,proveedor
           FROM facturas
           WHERE id_comunidad=? AND id_periodo=? AND tipo_suministro=?
           ORDER BY fecha_factura,id_factura""",
        (case["id_comunidad"], case["id_periodo"], module),
    ).fetchall()
    if len(invoices) > len(available_rows):
        raise ExportBlockedError(f"La plantilla no tiene filas suficientes para {module}")
    columns = _input_columns(table)
    derived = _derived_columns(table)
    season = _season_columns(connection, case, module, table)
    for row_number, invoice in zip(available_rows, invoices):
        fixed, variable = invoice_components_with_taxes(
            invoice["termino_fijo"], invoice["termino_variable"], invoice["importe_total"],
        )
        values = {
            "invoice_date": _safe_date(invoice["fecha_factura"]),
            "days": int(invoice["dias_facturados"] or 0),
            "start_date": _safe_date(invoice["fecha_inicio"]),
            "end_date": _safe_date(invoice["fecha_fin"]),
            "consumption": float(invoice["consumo_total"] or 0),
            "fixed": fixed,
            "variable": variable,
            "total": _cents(invoice["importe_total"]) / 100,
            "provider": invoice["proveedor"] or "",
        }
        for key, column in columns.items():
            if key in values:
                _set_cell_value(sheet[f"{column}{row_number}"], values[key])
        _write_derived_formula(
            sheet, row_number, {**columns, **derived}, total_value=values["total"],
        )
        if season is not None and columns.get("consumption"):
            winter_column, summer_column, start, end = season
            # El consumo entero va a una de las dos columnas, nunca a las dos:
            # de ahí salen los % de ACS y calefacción de la fila de sumas.
            destino = winter_column if _is_winter(values["end_date"], start, end) else summer_column
            otra = summer_column if destino == winter_column else winter_column
            _set_cell_value(
                sheet[f"{destino}{row_number}"],
                f"={columns['consumption']}{row_number}",
            )
            _set_cell_value(sheet[f"{otra}{row_number}"], None)


_RATIO_FORMULA = re.compile(r"^=\s*\$?([A-Z]{1,3})\$?(\d+)\s*/\s*\$?([A-Z]{1,3})\$?(\d+)\s*$")


def _guard_informative_ratios(sheet, table: Mapping[str, Any]) -> None:
    """Evita #DIV/0! en los precios medios de la fila de sumas.

    El modelo calcula, por ejemplo, el precio medio por m³ del gas aunque la
    comunidad lo facture sólo en kWh: la columna de m³ queda a cero y la
    celda mostraba #DIV/0! en el Excel entregado. Si el divisor es cero, la
    celda queda vacía; con datos el resultado es el mismo de siempre.
    """
    summary_row = int(table["end_row"]) + 1
    for cell in sheet[summary_row]:
        value = cell.value
        if not isinstance(value, str):
            continue
        match = _RATIO_FORMULA.match(value)
        if match is None:
            continue
        numerator = f"{match[1]}{match[2]}"
        divisor = f"{match[3]}{match[4]}"
        cell.value = f'=IF({divisor}=0,"",{numerator}/{divisor})'


def _effective_fixed_costs(connection, case) -> dict:
    """Gastos fijos del ejercicio: lo deducido de las facturas, y encima lo anotado a mano."""
    values = other_expenses.automatic_fixed_costs(
        connection, case["id_comunidad"], case["fecha_inicio"], case["fecha_fin"],
    )
    values.update(load_fixed_costs(connection, case["id_comunidad"], case["id_periodo"]))
    return values


def _other_expense_rows(connection, case) -> list[tuple[str, str, float, float, int]]:
    """Filas de «OTROS GASTOS».

    Cada fila es (fecha, descripción, parte que cuenta en este ejercicio,
    importe completo, años en que se reparte).
    """
    rows: list[tuple[str, str, float, float, int]] = []
    for share in other_expenses.repair_shares(
        connection, case["id_comunidad"], case["fecha_inicio"], case["fecha_fin"],
    ):
        rows.append((
            share.invoice_date,
            f"{share.description} (a {share.years} años)",
            float(share.share), float(share.total), share.years,
        ))
    start = _safe_date(case["fecha_inicio"])
    window = other_expenses.exercise_start_before(start, other_expenses.REPAIR_YEARS - 1)
    for expense in connection.execute(
        """SELECT fecha,descripcion,importe_total,COALESCE(años_amortizacion,1) AS years
           FROM gastos_extra
           WHERE id_comunidad=? AND activo=1 AND fecha BETWEEN ? AND ?
           ORDER BY fecha,id_gasto""",
        (case["id_comunidad"], window.isoformat(), case["fecha_fin"]),
    ).fetchall():
        years = max(int(expense["years"] or 1), 1)
        spent = _safe_date(expense["fecha"])
        if years > 1 and spent < other_expenses.exercise_start_before(start, years - 1):
            continue  # ya terminó de amortizarse
        if years == 1 and expense["fecha"] < case["fecha_inicio"]:
            continue
        total = float(expense["importe_total"])
        description = expense["descripcion"] if years == 1 else f"{expense['descripcion']} (a {years} años)"
        annual = (Decimal(str(total)) / years).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        rows.append((expense["fecha"], description, float(annual), round(total, 2), years))
    rows.sort(key=lambda row: row[0])
    return rows


def _exercise_year_column(sheet, table, case) -> tuple[list[str], int]:
    """Columnas de año de la tabla y posición de la del ejercicio en curso.

    La cabecera de la plantilla numera los años (2025, 2026…): el ejercicio es
    el del año en que termina. Si la cabecera no lo trae, se usa «AÑO 2», que
    es la columna que lee el análisis.
    """
    columns = other_expense_year_columns(table)
    target = _safe_date(case["fecha_fin"]).year
    header_row = int(table["start_row"]) - 2
    if header_row >= 1:
        for index, column in enumerate(columns):
            value = sheet[f"{column}{header_row}"].value
            try:
                if int(float(str(value).strip())) == target:
                    return columns, index
            except (TypeError, ValueError):
                continue
    return columns, min(1, len(columns) - 1)


def _annual_amount(total, share, years, offset):
    """El último ejercicio absorbe el redondeo, incluso al exportar años posteriores."""
    cents = _cents(total)
    regular = _cents(share)
    last = cents - regular * (years - 1)
    if last * cents < 0:
        # Igual que el histórico, resta los acumulados redondeados de cada ejercicio.
        def accumulated(n):
            return (Decimal(cents * n) / years).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
        return float((accumulated(offset + 1) - accumulated(offset)) / 100)
    return (last if offset == years - 1 else regular) / 100


def _write_other_expenses(connection, workbook, case, table) -> None:
    sheet = workbook[table["sheet"]]
    available_rows = _available_table_rows(sheet, table)
    _clear_table(sheet, table)
    year_columns, current = _exercise_year_column(sheet, table, case)
    for row_number in available_rows:
        for column in year_columns:
            sheet[f"{column}{row_number}"].value = None
    expenses = _other_expense_rows(connection, case)
    if not expenses:
        parameter = connection.execute(
            """SELECT numeric_value FROM period_parameters
               WHERE id_comunidad=? AND id_periodo=?
                 AND parameter_key='extraordinary_expense_actual'""",
            (case["id_comunidad"], case["id_periodo"]),
        ).fetchone()
        if parameter is not None:
            amount = float(parameter[0] or 0)
            expenses = [(case["fecha_fin"], "Total de otros gastos", amount, amount, 1)]
    if len(expenses) > len(available_rows):
        raise ExportBlockedError("La plantilla no tiene filas suficientes para otros gastos")
    columns = _input_columns(table)
    exercise_start = _safe_date(case["fecha_inicio"])
    for row_number, (when, description, share, total, years) in zip(available_rows, expenses):
        _set_cell_value(sheet[f"{columns['date']}{row_number}"], _safe_date(when))
        _set_cell_value(sheet[f"{columns['description']}{row_number}"], description)
        # «Debe» lleva el importe completo; el análisis lee la parte del año.
        _set_cell_value(sheet[f"{columns['amount']}{row_number}"], float(total))
        if not year_columns:
            continue
        # Ejercicios transcurridos desde el de la factura hasta el actual.
        spent = _safe_date(when)
        elapsed = 0
        while elapsed < years - 1 and spent < other_expenses.exercise_start_before(exercise_start, elapsed):
            elapsed += 1
        first = current - elapsed
        for offset in range(years):
            index = first + offset
            if 0 <= index < len(year_columns):
                amount = _annual_amount(total, share, years, offset)
                _set_cell_value(sheet[f"{year_columns[index]}{row_number}"], amount)


def _boundary_reading_dates(
    connection: sqlite3.Connection, case: sqlite3.Row, reading_type: str,
) -> tuple[str, str]:
    """Fechas de lectura que abren y cierran el período.

    Los contadores no se leen el día que empieza el ejercicio: la lectura
    inicial es la última tomada antes de que arranque —normalmente el cierre
    del período anterior— y la final, la última que cabe dentro. Exigir que
    coincidieran exactamente con las fechas del expediente hacía fallar a
    cualquier comunidad por un día de diferencia.
    """
    from reading_boundaries import boundary_dates, closing_review
    inicial, final = boundary_dates(
        connection, community_id=case["id_comunidad"], period_id=case["id_periodo"],
        reading_type=reading_type, start=case["fecha_inicio"], end=case["fecha_fin"],
    )
    if inicial is None or final is None or inicial >= final:
        raise ExportBlockedError(
            f"Faltan lecturas {reading_type} que abran y cierren el período"
        )
    review = closing_review(connection, case, reading_type, final)
    if review:
        raise ExportBlockedError(review)
    return inicial, final


_CARRY_FORWARD_METHODS = {
    "carry_forward_zero", "carry_forward_decrease", "counter_reset_carry_forward",
}


def _effective_meter_value(values: Mapping[str, sqlite3.Row], reading_date: str) -> float:
    """Devuelve el acumulado utilizable de una lectura estimada por arrastre.

    Expedientes antiguos podían guardar el valor inicial del propio fichero
    como arrastre, aunque existiera una lectura fiable posterior. Para un cero
    o reinicio debe prevalecer siempre la última lectura canónica anterior.
    """
    reading = values[reading_date]
    value = float(reading["valor_acumulado"])
    if reading["metodo_estimacion"] not in _CARRY_FORWARD_METHODS:
        return value
    previous_values = [
        float(item["valor_acumulado"])
        for day, item in values.items()
        if day < reading_date
    ]
    if not previous_values:
        return value
    return max([value, *previous_values])



def _write_meter_readings(
    connection,
    workbook,
    case,
    module,
    table,
    *,
    materialize_consumption: bool = False,
) -> None:
    sheet = workbook[table["sheet"]]
    available_rows = _available_table_rows(sheet, table)
    _clear_table(sheet, table)
    readings = connection.execute(
        """SELECT p.codigo_vivienda,l.fecha_lectura,l.valor_acumulado,
                  l.estado,l.metodo_estimacion
           FROM period_readings l JOIN propietarios p ON p.id_propietario=l.id_propietario
           WHERE p.id_comunidad=? AND p.activo=1 AND p.tipo_unidad='vivienda'
             AND l.id_periodo=? AND l.tipo=?
           ORDER BY p.codigo_vivienda,l.fecha_lectura""",
        (case["id_comunidad"], case["id_periodo"], module),
    ).fetchall()
    by_owner: dict[str, dict[str, sqlite3.Row]] = {}
    for reading in readings:
        by_owner.setdefault(reading["codigo_vivienda"], {})[
            reading["fecha_lectura"]
        ] = reading
    fecha_inicial, fecha_final = _boundary_reading_dates(connection, case, module)
    sin_lectura = sorted(
        vivienda for vivienda, values in by_owner.items()
        if fecha_inicial not in values or fecha_final not in values
    )
    if sin_lectura:
        muestra = ", ".join(sin_lectura[:5])
        resto = f" y {len(sin_lectura) - 5} más" if len(sin_lectura) > 5 else ""
        raise ExportBlockedError(
            f"Faltan lecturas {module} de {fecha_inicial} o {fecha_final} en: {muestra}{resto}"
        )
    if len(available_rows) < 2:
        raise ExportBlockedError(f"La plantilla no tiene filas suficientes para {module}")
    columns = _input_columns(table)
    derived = _derived_columns(table)
    parameters = {
        row["parameter_key"]: row["numeric_value"]
        for row in connection.execute(
            """SELECT parameter_key,numeric_value FROM period_parameters
               WHERE id_comunidad=? AND id_periodo=?""",
            (case["id_comunidad"], case["id_periodo"]),
        )
    }
    prefix = "acs" if module == "ACS" else "heating"
    tiene_cuotas = cuotas_servicio.resumen(
        connection, community_id=case["id_comunidad"],
        period_id=case["id_periodo"], servicio=module,
    ).apuntes > 0
    required = (f"{prefix}_variable_actual", f"{prefix}_fixed_actual")
    missing = [key for key in required if parameters.get(key) is None]
    if missing and not tiene_cuotas:
        raise ExportBlockedError(
            f"Faltan las cuotas cobradas de {module}, o los parámetros "
            + ", ".join(missing)
        )

    initial = sum(_effective_meter_value(values, fecha_inicial) for values in by_owner.values())
    final = sum(_effective_meter_value(values, fecha_final) for values in by_owner.values())

    # La hoja de cobros lleva dos clases de apunte, como en el libro del
    # despacho: una fila por cada cuota fija mensual y una fila por cada
    # liquidación de consumo. De su suma sale el 'importe cobrado' del
    # análisis. Si la comunidad aún no tiene cuotas anotadas se conserva el
    # resumen de dos filas de siempre, para no dejar la hoja vacía.
    apuntes = cuotas_servicio.listar(
        connection, community_id=case["id_comunidad"],
        period_id=case["id_periodo"], servicio=module,
    )
    filas: list[dict] = []
    if apuntes:
        for apunte in apuntes:
            if apunte["concepto"] == "fija":
                filas.append({
                    "charge_date": _safe_date(apunte["fecha"]),
                    "fixed_fee": float(apunte["importe"]),
                })
            else:
                fila = {
                    "charge_date": _safe_date(apunte["fecha"]),
                    "variable_fee": float(apunte["importe"]),
                }
                if apunte["consumo"] is not None:
                    fila["consumption"] = float(apunte["consumo"])
                if apunte["fecha_inicio"]:
                    fila["initial_date"] = _safe_date(apunte["fecha_inicio"])
                if apunte["fecha_fin"]:
                    fila["final_date"] = _safe_date(apunte["fecha_fin"])
                filas.append(fila)
        # El consumo leído del período se apunta en la última liquidación, que
        # es la que cierra las lecturas de los contadores. Si la comunidad sólo
        # gira cuota fija y no tiene liquidaciones, se añade igualmente la fila
        # de cierre: sin ella el consumo del período no llegaría a la hoja.
        cierre = next((fila for fila in reversed(filas) if "variable_fee" in fila), None)
        if cierre is None:
            cierre = {
                "charge_date": _safe_date(fecha_final),
                "variable_fee": float(parameters.get(f"{prefix}_variable_actual") or 0),
            }
            filas.append(cierre)
        cierre.setdefault("final_date", _safe_date(fecha_final))
        cierre.setdefault("initial_date", _safe_date(fecha_inicial))
        cierre["final"], cierre["initial"] = final, initial
        # Como en el libro del despacho, cada liquidación anota los m³ que
        # cobró y su suma es el consumo del período. Si además se escribía el
        # consumo leído en la fila de cierre, se contaba dos veces.
        liquidados = [
            fila["consumption"] for fila in filas
            if "variable_fee" in fila and fila is not cierre and fila.get("consumption") is not None
        ]
        if liquidados or cierre.get("consumption") is not None:
            leido = Decimal(str(final)) - Decimal(str(initial))
            anotado = sum(Decimal(str(valor)) for valor in liquidados)
            if cierre.get("consumption") is not None:
                anotado += Decimal(str(cierre["consumption"]))
            elif anotado <= leido:
                cierre["consumption"] = float(leido - anotado)
                anotado = leido
            if abs(anotado - leido) > Decimal("0.001"):
                raise ExportBlockedError(
                    f"Las liquidaciones de {module} de «Cuotas cobradas» suman "
                    f"{_decimal_label(anotado)} m³ y las lecturas de los contadores "
                    f"{_decimal_label(leido)} m³. Corrige el consumo de las liquidaciones "
                    "o déjalo vacío en la última para que se complete con las lecturas."
                )
    else:
        # Esta hoja es la de lo COBRADO a los vecinos: si el período tiene los
        # importes cobrados (por ejemplo, importados del maestro), van ellos.
        # Escribir aquí el coste real hacía que lo cobrado coincidiera siempre
        # con el coste y la regularización saliera a cero.
        def cobrado(kind: str) -> float:
            billed = parameters.get(f"{prefix}_{kind}_billed")
            return float(billed if billed is not None else parameters[f"{prefix}_{kind}_actual"])

        filas = [
            {
                "charge_date": _safe_date(fecha_final),
                "final_date": _safe_date(fecha_final), "final": final,
                "initial_date": _safe_date(fecha_inicial), "initial": initial,
                "variable_fee": cobrado("variable"),
            },
            {
                "charge_date": _safe_date(case["fecha_fin"]),
                "fixed_fee": cobrado("fixed"),
            },
        ]
    if len(filas) > len(available_rows):
        raise ExportBlockedError(
            f"La plantilla no tiene filas suficientes para las cuotas de {module}"
        )
    escritas = list(zip(available_rows, filas))
    for row, values in escritas:
        for key, column in columns.items():
            if key in values:
                _set_cell_value(sheet[f"{column}{row}"], values[key])

    consumption = derived.get("consumption")
    total = derived.get("total")
    variable_unit = derived.get("variable_unit")
    fixed_unit = derived.get("fixed_unit")
    # Cada apunte lleva sus propias fórmulas, según sea cuota fija mensual o
    # liquidación por consumo, igual que en el libro del despacho.
    for row, values in escritas:
        if total and columns.get("variable_fee") and columns.get("fixed_fee"):
            _set_cell_value(
                sheet[f"{total}{row}"],
                f"=SUM({columns['variable_fee']}{row}:{columns['fixed_fee']}{row})",
            )
        es_variable = "variable_fee" in values
        if es_variable and consumption:
            otras = sum(
                float(other.get("consumption") or 0)
                for _row, other in escritas
                if other is not values and "variable_fee" in other
            )
            if "final" in values and "initial" in values and otras:
                # Las liquidaciones anteriores ya llevan su consumo: la fila de
                # cierre aporta sólo lo que falta hasta las lecturas del
                # período. Con D-F se sumaba dos veces y el m³ total (y el
                # precio por m³ del análisis) salía mal.
                resto = (final - initial) - otras
                if resto < 0:
                    raise ExportBlockedError(
                        f"Las liquidaciones de {module} suman {otras:g} m³ y los contadores "
                        f"sólo {final - initial:g} m³ en el período. Revisa los consumos de "
                        "las cuotas cobradas."
                    )
                _set_cell_value(sheet[f"{consumption}{row}"], resto)
            elif "final" in values and "initial" in values:
                _set_cell_value(
                    sheet[f"{consumption}{row}"],
                    final - initial
                    if materialize_consumption
                    else f"={columns['final']}{row}-{columns['initial']}{row}",
                )
            elif values.get("consumption") is not None:
                # El consumo liquidado es una columna derivada de la hoja, no
                # una entrada, así que no lo escribe el bucle de columnas.
                _set_cell_value(sheet[f"{consumption}{row}"], values["consumption"])
        if es_variable and variable_unit and consumption and sheet[f"{consumption}{row}"].value:
            importe = f"{columns['variable_fee']}{row}"
            if "final" in values:
                # El consumo de cierre incluye el de las liquidaciones sin m³
                # propios: el precio se calcula con los importes de todas ellas.
                sin_consumo = [
                    f"{columns['variable_fee']}{other_row}" for other_row, other in escritas
                    if other is not values and "variable_fee" in other
                    and other.get("consumption") is None
                ]
                if sin_consumo:
                    importe = f"({'+'.join([*sin_consumo, importe])})"
            _set_cell_value(
                sheet[f"{variable_unit}{row}"], f"={importe}/{consumption}{row}",
            )
        if "fixed_fee" in values and fixed_unit:
            _set_cell_value(
                sheet[f"{fixed_unit}{row}"],
                f"={columns['fixed_fee']}{row}/'DATOS'!$D$4",
            )


# Textos del modelo antiguo que eran datos de una comunidad concreta. Las
# copias creadas antes de limpiar el modelo los llevan; se sustituyen siempre.
# Se guardan como huella para no distribuir esos datos con el producto.
_LEGACY_SUPPLY_FINGERPRINTS = frozenset({
    "f0c1b7ad6b141a38",
    "ea17d87c0bacea47",
    "79d659a9b5d551df",
    "98b4787da673ab76",
    "2989b432647b624d",
    "8e41a81d8553f7af",
    "15f8f0f7a9462154",
})


def _is_legacy_placeholder(value: str) -> bool:
    digest = hashlib.sha256(value.strip().upper().encode("utf-8")).hexdigest()[:16]
    return digest in _LEGACY_SUPPLY_FINGERPRINTS


_SUPPLY_SHEETS = {"GAS": ("GAS", "GASOLEO", "COMBUSTIBLE"), "ELECTRICIDAD": ("ELECTRICIDAD",)}


def _case_supply_points(connection: sqlite3.Connection, case, services) -> str | None:
    """CUPS confirmados en las facturas del expediente para esos servicios."""
    placeholders = ",".join("?" for _ in services)
    rows = connection.execute(
        f"""SELECT DISTINCT upper(replace(cups.value,' ','')) AS cups
              FROM source_documents d
              JOIN extraction_candidates tipo ON tipo.id_document=d.id_document
                   AND tipo.field_name='tipo_suministro'
              JOIN extraction_candidates cups ON cups.id_document=d.id_document
                   AND cups.field_name IN ('cups','cups_o_referencia')
             WHERE d.id_case=? AND d.document_kind='invoice'
               AND d.status NOT IN ('not_applicable','skipped')
               AND upper(tipo.value) IN ({placeholders})
               AND cups.value IS NOT NULL AND trim(cups.value)<>''
             ORDER BY 1""",
        (case["id_case"], *services),
    ).fetchall()
    values = [row["cups"] for row in rows if str(row["cups"]).startswith("ES")]
    return " / ".join(values) or None


def _sheets_with_print_area(path: Path) -> tuple[str, ...]:
    book = load_workbook(path, read_only=False)
    try:
        return tuple(sheet.title for sheet in book.worksheets if sheet.print_area)
    finally:
        book.close()


def _write_supply_identity(connection: sqlite3.Connection, workbook, case) -> None:
    """Dirección y CUPS de las hojas de suministro (C4/C5) con datos de la comunidad.

    El modelo común no puede traer los de ninguna comunidad: la dirección sale
    de la ficha de la comunidad y el CUPS de sus facturas confirmadas. Un valor
    ya escrito a mano en la plantilla propia de la comunidad se respeta salvo
    que tengamos uno confirmado o sea un resto del modelo antiguo.
    """
    try:
        row = connection.execute(
            "SELECT direccion FROM comunidades WHERE id_comunidad=?", (case["id_comunidad"],),
        ).fetchone()
        address = (row["direccion"] if row and row["direccion"] else "") or case["comunidad_nombre"]
    except sqlite3.Error:
        address = case["comunidad_nombre"]
    for sheet_name, services in _SUPPLY_SHEETS.items():
        if sheet_name not in workbook.sheetnames:
            continue
        sheet = workbook[sheet_name]
        cups = _case_supply_points(connection, case, services)
        address_cell, cups_cell = SUPPLY_IDENTITY_CELLS[sheet_name][:2]
        for cell_name, value in ((address_cell, address), (cups_cell, cups)):
            current = str(sheet[cell_name].value or "").strip()
            if isinstance(sheet[cell_name].value, str) and current.startswith("="):
                continue
            if cell_name == cups_cell and value:
                _set_cell_value(sheet[cell_name], value)
            elif not current or _is_legacy_placeholder(current):
                _set_cell_value(sheet[cell_name], value or "")


def _write_workbook(
    connection: sqlite3.Connection,
    path: Path,
    case: sqlite3.Row,
    profile: ExcelProfile,
    progress: ProgressCallback | None,
) -> None:
    workbook = load_workbook(path)
    try:
        prepare_invoice_template(workbook, profile)
        metadata = dict(profile.workbook_layout["metadata_cells"])
        # Compatibilidad del perfil 658 ya registrado en instalaciones reales.
        # Estas celdas eran textos/formulas fijos de la plantilla v1 y no
        # estaban declaradas en el JSON cuya huella conserva la base. Las
        # tratamos como enlaces históricos sin alterar ese perfil ni obligar
        # al despacho a reimportar su Excel perfecto.
        if profile.key == "658_acs_v1":
            metadata.setdefault("meter_period_label", ("LECTURAS ACS M3", "P6"))
            metadata.setdefault("meter_period_days", ("LECTURAS ACS M3", "P7"))
        metadata_values = {
            "community_name": case["comunidad_nombre"],
            "period_label": (
                f"PERIODO: EJERCICIO "
                f"{_safe_date(case['fecha_inicio']):%d/%m/%Y} - "
                f"{_safe_date(case['fecha_fin']):%d/%m/%Y}"
            ),
            # Garajes y locales no entran en la regularización: el modelo
            # divide cuotas fijas entre viviendas, así que contarlos desviaría
            # todos los €/vivienda de la hoja de análisis.
            "owner_count": connection.execute(
                """SELECT COUNT(*) FROM propietarios
                   WHERE id_comunidad=? AND activo=1 AND tipo_unidad='vivienda'""",
                (case["id_comunidad"],),
            ).fetchone()[0],
            "meter_period_label": (
                f"{_safe_date(case['fecha_inicio']):%d/%m/%Y} a "
                f"{_safe_date(case['fecha_fin']):%d/%m/%Y}"
            ),
            "meter_period_days": (
                _safe_date(case["fecha_fin"]) - _safe_date(case["fecha_inicio"])
            ).days + 1,
        }
        for key, value in metadata_values.items():
            if key in metadata:
                sheet_name, address = metadata[key]
                _set_cell_value(workbook[sheet_name][address], value)
        _write_supply_identity(connection, workbook, case)
        # Rótulo de período de la hoja de lecturas (P6). El perfil 658 ya lo
        # declara por compatibilidad; en el resto se escribe si la fila es la
        # del modelo común («PERIODO:» en O6), para no dejar el de otro año.
        if "meter_period_label" not in metadata and "LECTURAS ACS M3" in workbook.sheetnames:
            lecturas = workbook["LECTURAS ACS M3"]
            label = lecturas["P6"].value
            if (str(lecturas["O6"].value or "").strip().upper().startswith("PERIODO")
                    and not (isinstance(label, str) and label.startswith("="))):
                _set_cell_value(lecturas["P6"], metadata_values["meter_period_label"])
        # Sus días (P7) restaban dos filas fijas de la plantilla (C25-E10), que
        # casi nunca son las liquidaciones: salían 0 días o el número de una fecha.
        if "meter_period_days" not in metadata and "LECTURAS ACS M3" in workbook.sheetnames:
            lecturas = workbook["LECTURAS ACS M3"]
            heading = str(lecturas["O7"].value or "").strip().upper().replace("Í", "I")
            if heading.startswith("DIAS"):
                _set_cell_value(lecturas["P7"], metadata_values["meter_period_days"])
        write_fixed_costs(workbook, _effective_fixed_costs(connection, case), _set_cell_value)

        tables = profile.workbook_layout["tables"]
        for module in profile.active_modules:
            _emit(progress, f"write_{module.lower()}", module=module)
            table = tables.get(module)
            if table is None:
                raise ExportBlockedError(f"El perfil no declara la tabla de {module}")
            if module in ("GAS", "ELECTRICIDAD", "AGUA"):
                _write_invoice_table(connection, workbook, case, module, table)
                _guard_informative_ratios(workbook[table["sheet"]], table)
            elif module == "OTROS_GASTOS":
                _write_other_expenses(connection, workbook, case, table)
            elif module in ("ACS", "CALEFACCION"):
                _write_meter_readings(
                    connection,
                    workbook,
                    case,
                    module,
                    table,
                    materialize_consumption=bool(profile.onboarding_configuration),
                )

        parameters = {
            row["parameter_key"]: row["numeric_value"]
            for row in connection.execute(
                """SELECT parameter_key,numeric_value FROM period_parameters
                   WHERE id_comunidad=? AND id_periodo=?""",
                (case["id_comunidad"], case["id_periodo"]),
            )
        }
        for key, binding in profile.workbook_layout["parameter_cells"].items():
            if key in parameters and parameters[key] is not None:
                sheet_name, address = binding
                celda = workbook[sheet_name][address]
                # El modelo calcula estos importes con sus propias fórmulas.
                # Escribir encima las borraría y congelaría el análisis.
                if isinstance(celda.value, str) and celda.value.startswith("="):
                    continue
                _set_cell_value(celda, float(parameters[key]))
        for check, binding in profile.workbook_layout["total_checks"].items():
            if not check.startswith("parameter:"):
                continue
            key = check.split(":", 1)[1]
            if key in profile.workbook_layout["parameter_cells"]:
                continue
            if key in parameters and parameters[key] is not None:
                sheet_name, address = binding
                if ":" not in address:
                    _set_cell_value(workbook[sheet_name][address], float(parameters[key]))
        workbook.save(path)
    finally:
        workbook.close()


def _restore_missing_ooxml_parts(template: Path, generated: Path) -> None:
    """Restaura el diseño OOXML ajeno a las celdas mutables.

    Esta exportación nunca añade hojas, gráficos ni relaciones: sólo escribe
    entradas ya declaradas. Por ello es seguro restaurar desde la plantilla
    las partes visuales y sus relaciones, aunque openpyxl las haya recreado.
    """
    with ZipFile(template, "r") as source:
        source_parts = {name: source.read(name) for name in source.namelist()}
    with ZipFile(generated, "r") as current:
        generated_parts = {name: current.read(name) for name in current.namelist()}
    design_prefixes = (
        "xl/charts/", "xl/drawings/", "xl/media/", "customXml/",
        "xl/theme/", "xl/printerSettings/",
    )
    # styles.xml tampoco: las celdas apuntan a sus formatos por índice, así
    # que traer la tabla de la plantilla desplazaba todos los formatos y los
    # importes aparecían como fechas. LibreOffice ya conserva el formato.
    design_exact = {"_rels/.rels"}
    # Nunca se restauran las partes que llevan el contenido: las hojas, el
    # libro y, sobre todo, la tabla de cadenas compartidas. Las celdas apuntan
    # a ella por índice, así que traer la de la plantilla sobre un libro ya
    # reescrito descoloca todos los textos y el fichero deja de poder leerse
    # ("shared_strings: list index out of range").
    content_prefixes = ("xl/worksheets/",)
    content_exact = {
        "xl/sharedStrings.xml", "xl/workbook.xml", "xl/calcChain.xml",
        # El mapa de relaciones del libro empareja cada hoja con su XML. La
        # plantilla numera rId1..rId7 y el libro recalculado rId3..rId9, así
        # que traer el de la plantilla descolocaba todas las hojas: 'ANALISIS'
        # apuntaba a una que no existía y aparecía vacía, sin sus fórmulas.
        "xl/_rels/workbook.xml.rels",
    }
    restore = {
        name: data
        for name, data in source_parts.items()
        if not name.startswith(content_prefixes)
        and name not in content_exact
        and (
            name not in generated_parts
            or name.startswith(design_prefixes)
            or name in design_exact
            or name.endswith(".rels")
        )
    }
    if not restore:
        return
    rebuilt = generated.with_name(generated.stem + ".ooxml" + generated.suffix)
    tipos = _merged_content_types(
        source_parts.get("[Content_Types].xml"),
        generated_parts.get("[Content_Types].xml"),
    )
    with ZipFile(rebuilt, "w", ZIP_DEFLATED) as target:
        for name, data in generated_parts.items():
            if name == "[Content_Types].xml" and tipos is not None:
                target.writestr(name, tipos)
            elif name not in restore:
                target.writestr(name, data)
        for name, data in restore.items():
            target.writestr(name, data)
    os.replace(rebuilt, generated)


def _merged_content_types(plantilla: bytes | None, generado: bytes | None) -> bytes | None:
    """Declaraciones de la plantilla sin perder las del libro generado.

    La plantilla guarda sus textos dentro de cada celda y no declara
    'xl/sharedStrings.xml'; el libro que sale del recálculo sí lo usa. Copiar
    tal cual el catálogo de la plantilla dejaba esa tabla sin declarar, con lo
    que las celdas de texto apuntaban a una lista vacía y el fichero ya no se
    podía abrir. Se parte del catálogo del generado y se le añade lo que sólo
    traiga la plantilla.
    """
    if plantilla is None or generado is None:
        return generado or plantilla
    import xml.etree.ElementTree as ET

    espacio = "http://schemas.openxmlformats.org/package/2006/content-types"
    ET.register_namespace("", espacio)
    raiz = ET.fromstring(generado)
    presentes = {
        (hijo.tag, hijo.get("PartName") or hijo.get("Extension"))
        for hijo in raiz
    }
    for hijo in ET.fromstring(plantilla):
        clave = (hijo.tag, hijo.get("PartName") or hijo.get("Extension"))
        if clave not in presentes:
            raiz.append(hijo)
    return ET.tostring(raiz, encoding="UTF-8", xml_declaration=True)


def _expected_totals(connection, case, profile) -> dict[str, int]:
    calculados_por_el_libro: set[str] = set()
    for servicio, prefijo in (("ACS", "acs"), ("CALEFACCION", "heating")):
        if servicio not in profile.active_modules:
            continue
        # El coste real siempre es una salida del análisis: nace de las
        # facturas vigentes. Un valor guardado por una exportación anterior no
        # puede bloquear la siguiente cuando se corrige una factura.
        calculados_por_el_libro.update({
            f"{prefijo}_fixed_actual", f"{prefijo}_variable_actual",
        })
        # Lo cobrado sólo lo calcula el libro cuando existen apuntes canónicos;
        # en modelos antiguos puede seguir siendo un dato manual del período.
        if cuotas_servicio.resumen(
            connection, community_id=case["id_comunidad"],
            period_id=case["id_periodo"], servicio=servicio,
        ).apuntes:
            calculados_por_el_libro.update({
                f"{prefijo}_fixed_billed", f"{prefijo}_variable_billed",
            })
    result: dict[str, int] = {}
    required_parameters = _required_parameter_keys(profile)
    for key in profile.workbook_layout["total_checks"]:
        if key.startswith("invoice_total:"):
            module = key.split(":", 1)[1]
            # Céntimo a céntimo por factura, como se escribe y se valida la hoja.
            value = Decimal(sum(
                _cents(row[0]) for row in connection.execute(
                    """SELECT importe_total FROM facturas
                       WHERE id_comunidad=? AND id_periodo=? AND tipo_suministro=?""",
                    (case["id_comunidad"], case["id_periodo"], module),
                ).fetchall()
            )) / 100
        elif key.startswith("invoice_component:"):
            _, module, component = key.split(":", 2)
            # Lo mismo que escribe la hoja: el desglose con su parte de impuestos.
            index = {"fixed": 0, "variable": 1}.get(component)
            if index is None:
                value = connection.execute(
                    """SELECT COALESCE(SUM(c.amount),0)
                       FROM invoice_components c
                       JOIN facturas f ON f.id_factura=c.id_factura
                       WHERE f.id_comunidad=? AND f.id_periodo=?
                         AND f.tipo_suministro=? AND c.component_key=?""",
                    (case["id_comunidad"], case["id_periodo"], module, component),
                ).fetchone()[0]
            else:
                # Céntimo a céntimo por fila, igual que suma la validación las celdas.
                value = Decimal(sum(
                    _cents(invoice_components_with_taxes(*row)[index])
                    for row in connection.execute(
                        """SELECT termino_fijo,termino_variable,importe_total FROM facturas
                           WHERE id_comunidad=? AND id_periodo=? AND tipo_suministro=?""",
                        (case["id_comunidad"], case["id_periodo"], module),
                    ).fetchall()
                )) / 100
        elif key.startswith("parameter:"):
            parameter_key = key.split(":", 1)[1]
            if parameter_key in calculados_por_el_libro:
                continue
            row = connection.execute(
                """SELECT numeric_value FROM period_parameters
                   WHERE id_comunidad=? AND id_periodo=? AND parameter_key=?""",
                (case["id_comunidad"], case["id_periodo"], parameter_key),
            ).fetchone()
            derived_rows = (
                _other_expense_rows(connection, case)
                if parameter_key == "extraordinary_expense_actual" else []
            )
            if derived_rows:
                # Las reparaciones repartidas a cinco años salen de las facturas:
                # la hoja lleva esas filas y contra ellas se concilia.
                value = Decimal(sum(_cents(row[3]) for row in derived_rows)) / 100
            elif row is None or row[0] is None:
                # Los importes que el libro calcula en su análisis no se
                # concilian contra la base: no hay nada con lo que compararlos,
                # son su resultado. Se comprueban las entradas que los
                # alimentan (facturas, lecturas y cuotas cobradas).
                if parameter_key in required_parameters:
                    raise ExportBlockedError(
                        f"Falta el parámetro de conciliación {parameter_key}"
                    )
                # Un concepto opcional inactivo deja intacta su sección de la
                # plantilla y concilia contra cero, no contra un dato inventado.
                value = 0
            else:
                value = row[0]
        elif key.startswith("reading_total:"):
            reading_type = key.split(":", 1)[1]
            if reading_type not in {"ACS", "CALEFACCION"}:
                raise ExportBlockedError(
                    f"Tipo de lectura no soportado en la conciliación: {reading_type}"
                )
            # Las mismas fechas de lectura que usa la hoja, no las del
            # ejercicio: si no, el total esperado no cuadraría con lo escrito.
            fecha_inicial, fecha_final = _boundary_reading_dates(
                connection, case, reading_type,
            )
            rows = connection.execute(
                """SELECT p.id_propietario,l.fecha_lectura,l.valor_acumulado,
                          l.estado,l.metodo_estimacion
                   FROM propietarios p JOIN period_readings l
                     ON l.id_propietario=p.id_propietario
                   WHERE p.id_comunidad=? AND p.activo=1 AND p.tipo_unidad='vivienda'
                     AND l.id_periodo=? AND l.tipo=?
                     AND l.fecha_lectura<=?
                   ORDER BY p.id_propietario,l.fecha_lectura""",
                (
                    case["id_comunidad"], case["id_periodo"], reading_type,
                    fecha_final,
                ),
            ).fetchall()
            values_by_owner: dict[int, dict[str, sqlite3.Row]] = {}
            for row in rows:
                values_by_owner.setdefault(int(row["id_propietario"]), {})[
                    row["fecha_lectura"]
                ] = row
            value = sum(
                _effective_meter_value(readings, fecha_final)
                - _effective_meter_value(readings, fecha_inicial)
                for readings in values_by_owner.values()
                if fecha_inicial in readings and fecha_final in readings
            )
        else:
            raise ExportBlockedError(f"Comprobación de total no soportada: {key}")
        result[key] = _cents(value)
    return result


def _set_run(
    connection: sqlite3.Connection,
    run_id: int,
    status: str,
    *,
    output_path: Path | None = None,
    diagnostic_path: Path | None = None,
    error_message: str | None = None,
    published: bool = False,
) -> None:
    connection.execute(
        """UPDATE excel_export_runs
           SET status=?,output_path=COALESCE(?,output_path),
               diagnostic_path=COALESCE(?,diagnostic_path),error_message=?,
               updated_at=datetime('now'),
               published_at=CASE WHEN ? THEN datetime('now') ELSE published_at END
           WHERE id_export_run=?""",
        (
            status,
            str(output_path) if output_path else None,
            str(diagnostic_path) if diagnostic_path else None,
            error_message,
            1 if published else 0,
            run_id,
        ),
    )
    connection.commit()


def _store_computed_parameters(
    connection: sqlite3.Connection,
    case: sqlite3.Row,
    profile: ExcelProfile,
    workbook_path: Path,
) -> dict[str, float]:
    """Devuelve a la base los importes que el libro acaba de calcular.

    El análisis del Excel es quien reparte el coste entre ACS y calefacción y
    quien suma lo cobrado, siguiendo las fórmulas del despacho. El reparto por
    propietario y las cartas necesitan esas mismas cifras, así que se leen del
    libro ya recalculado y se guardan como parámetros del período. Así el Excel
    sigue siendo el motor de cálculo y la base, su registro.
    """
    workbook = load_workbook(workbook_path, data_only=True)
    try:
        guardados: dict[str, float] = {}
        for clave, (hoja, direccion) in profile.workbook_layout["parameter_cells"].items():
            if hoja not in workbook.sheetnames:
                continue
            valor = workbook[hoja][direccion].value
            if not isinstance(valor, (int, float)):
                continue
            connection.execute(
                """INSERT INTO period_parameters
                   (id_comunidad,id_periodo,parameter_key,numeric_value,unit,source_sheet,source_cell)
                   VALUES (?,?,?,?,'EUR',?,?)
                   ON CONFLICT(id_comunidad,id_periodo,parameter_key) DO UPDATE SET
                       numeric_value=excluded.numeric_value,
                       source_sheet=excluded.source_sheet,
                       source_cell=excluded.source_cell""",
                (
                    case["id_comunidad"], case["id_periodo"], clave,
                    float(valor), hoja, direccion,
                ),
            )
            guardados[clave] = float(valor)
        connection.commit()
        return guardados
    finally:
        workbook.close()



def generate_official_excel(
    connection: sqlite3.Connection,
    *,
    id_case: int,
    project_root: Path,
    output_root: Path,
    progress: ProgressCallback | None = None,
    recalculator: WorkbookRecalculator | None = None,
) -> ExportResult:
    """Genera, recalcula, valida y publica el libro de un expediente listo."""
    _emit(progress, "validate_case", id_case=id_case)
    case = _case_context(connection, id_case)
    project_root = Path(project_root).resolve()
    output_root = Path(output_root).resolve()
    profile = _profile_for_community(
        connection, project_root, case["codigo"], int(case["id_comunidad"])
    )
    if profile.community_code != str(case["codigo"]):
        raise ExportBlockedError("El perfil no corresponde a la comunidad del expediente")
    pending = supply_review(connection, case["id_comunidad"], case["id_periodo"], profile.active_modules)
    if pending:
        raise ExportBlockedError("Revisa las facturas: " + "; ".join(pending))
    _validate_normalized_inputs(connection, case, profile)
    coherence = case_coherence.evaluate(connection, id_case, profile)
    if coherence.pending:
        raise ExportBlockedError('Revisa la coherencia antes del Excel: ' + '; '.join(f.message for f in coherence.pending))
    _emit(progress, 'coherence', notes=coherence.notes)
    if "OTROS_GASTOS" in profile.active_modules and (project_root / profile.template_relative_path).is_file():
        findings = unconfirmed_template_costs(
            project_root / profile.template_relative_path,
            _effective_fixed_costs(connection, case),
        )
        if findings:
            raise ExportBlockedError(inherited_cost_message(findings))
    profile_id, template, template_hash = _template_registration(
        connection, case, profile, project_root
    )
    input_hash = calculate_case_input_hash(
        connection, id_case=id_case, project_root=project_root, profile=profile,
    )
    cursor = connection.execute(
        """INSERT INTO excel_export_runs
           (id_case,id_periodo,id_template_profile,input_sha256,template_sha256,status)
           VALUES (?,?,?,?,?,'validating')""",
        (id_case, case["id_periodo"], profile_id, input_hash, template_hash),
    )
    run_id = int(cursor.lastrowid)
    connection.commit()

    official_directory = output_root / "Excels_Maestros"
    output_path = official_directory / f"Comunidad_{case['codigo']}.xlsx"
    work_directory = output_root / ".excel_exports" / f"run_{run_id}"
    temporary_path = work_directory / f"Comunidad_{case['codigo']}.xlsx"
    backup_path: Path | None = None
    predecessor_existed = output_path.is_file()
    published = False
    try:
        _emit(progress, "prepare_template", template=str(template))
        work_directory.mkdir(parents=True, exist_ok=False)
        shutil.copy2(template, temporary_path)
        template_fingerprint = workbook_fingerprint(template, profile, template=True)
        _set_run(connection, run_id, "generating", diagnostic_path=temporary_path)
        _write_workbook(connection, temporary_path, case, profile, progress)
        _restore_missing_ooxml_parts(template, temporary_path)

        _emit(progress, "recalculate", id_export_run=run_id)
        _set_run(connection, run_id, "recalculating")
        engine = recalculator or LibreOfficeRecalculator()
        before_recalculation = work_directory / "before_recalculation.xlsx"
        if isinstance(engine, LibreOfficeRecalculator):
            shutil.copy2(temporary_path, before_recalculation)
        engine.recalculate(temporary_path, work_directory)
        if isinstance(engine, LibreOfficeRecalculator):
            # LibreOffice reescribe el diseño (se restaura justo después), así que
            # aquí aún no se compara la huella. Sólo deben conservar área de
            # impresión las hojas que ya la tenían en la plantilla.
            validate_workbook(
                temporary_path, profile, _expected_totals(connection, case, profile),
                print_area_sheets=_sheets_with_print_area(template),
            )
            restore_design_with_calculated_values(before_recalculation, temporary_path)
        else:
            _restore_missing_ooxml_parts(template, temporary_path)

        _emit(progress, "reconcile", id_export_run=run_id)
        validate_workbook(
            temporary_path,
            profile,
            _expected_totals(connection, case, profile),
            expected_fingerprint=template_fingerprint,
        )

        calculados = _store_computed_parameters(
            connection, case, profile, temporary_path,
        )
        if calculados:
            _emit(progress, "parameters", stored=len(calculados))
            # Guardar lo que el propio libro acaba de calcular cambia la huella
            # de entradas del expediente. Sin actualizarla, el reparto creería
            # que los datos se tocaron después de validar el Excel y exigiría
            # regenerarlo una y otra vez.
            input_hash = calculate_case_input_hash(
                connection, id_case=id_case, project_root=project_root, profile=profile,
            )
            connection.execute(
                "UPDATE excel_export_runs SET input_sha256=? WHERE id_export_run=?",
                (input_hash, run_id),
            )
            connection.commit()

        _emit(progress, "publish", output=str(output_path))
        official_directory.mkdir(parents=True, exist_ok=True)
        if predecessor_existed:
            backup_directory = official_directory / "backups"
            backup_directory.mkdir(parents=True, exist_ok=True)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            backup_path = backup_directory / f"Comunidad_{case['codigo']}_{timestamp}.xlsx"
            shutil.copy2(output_path, backup_path)
        os.replace(temporary_path, output_path)
        published = True
        _set_run(
            connection, run_id, "validated", output_path=output_path,
            diagnostic_path=output_path, published=True,
        )
        try:
            work_directory.rmdir()
        except OSError:
            pass
        return ExportResult(run_id, output_path, backup_path, "validated", input_hash)
    except Exception as error:
        diagnostic = temporary_path if temporary_path.is_file() else None
        if published:
            if diagnostic is None and output_path.is_file():
                diagnostic = work_directory / "failed_after_publish.xlsx"
                diagnostic.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(output_path, diagnostic)
            if backup_path is not None and backup_path.is_file():
                shutil.copy2(backup_path, output_path)
            elif not predecessor_existed and output_path.is_file():
                output_path.unlink()
        _set_run(
            connection, run_id, "failed", diagnostic_path=diagnostic,
            error_message=f"{type(error).__name__}: {error}",
        )
        raise
