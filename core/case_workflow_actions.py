"""Controladores sin interfaz para el flujo guiado por expediente.

Cada entrada verifica la comunidad seleccionada antes de delegar en los
servicios de importación, Excel, reparto o cartas.  La interfaz sólo traduce
los eventos recibidos; no contiene reglas de negocio ni rutas implícitas.
"""

from __future__ import annotations

import hashlib
import sqlite3
from pathlib import Path
from typing import Any, Callable

import case_distribution
import case_ingestion
import case_letter_service
import case_readiness
import document_review
import database_backup
import excel_bootstrap_importer
import excel_export_service
import expedient_service
import plantilla_comunidad
from excel_profiles import (
    ExcelProfile,
    calculate_profile_sha256,
    configured_profile_paths,
    load_profile,
)
from excel_validation import workbook_fingerprint


class WorkflowBlockedError(ValueError):
    """La acción no puede ejecutarse desde el expediente seleccionado."""


ProgressCallback = Callable[[str, dict[str, Any]], None]


def _emit(progress: ProgressCallback | None, stage: str, **payload: Any) -> None:
    if progress is not None:
        progress(stage, payload)


def _connection(database_path: str | Path) -> sqlite3.Connection:
    connection = sqlite3.connect(str(database_path))
    connection.row_factory = sqlite3.Row
    return connection


def _require_stage(
    connection: sqlite3.Connection,
    *,
    id_case: int,
    stage: str,
    project_root: Path,
) -> case_readiness.CaseReadinessReport:
    """Traduce el informe común al error público del flujo guiado."""
    try:
        return case_readiness.require_stage(
            connection, id_case, stage, Path(project_root)
        )
    except case_readiness.CaseNotReadyError as error:
        raise WorkflowBlockedError(str(error)) from error


def resolve_case_profile(
    connection: sqlite3.Connection,
    *,
    id_case: int,
    active_community_id: int,
    project_root: Path,
) -> ExcelProfile:
    """Confirma pertenencia y resuelve el perfil registrado o de bootstrap."""
    try:
        case = case_ingestion.assert_case_belongs_to_community(
            connection, id_case, active_community_id
        )
    except LookupError as error:
        raise WorkflowBlockedError(str(error)) from error
    rows = connection.execute(
        """SELECT co.codigo,profiles.profile_key,profiles.profile_version,
                  profiles.profile_sha256
           FROM comunidades co
           LEFT JOIN excel_template_profiles profiles
             ON profiles.id_comunidad=co.id_comunidad AND profiles.status='active'
           WHERE co.id_comunidad=?
           ORDER BY profiles.id_template_profile""",
        (case.community_id,),
    ).fetchall()
    if not rows:
        raise WorkflowBlockedError("La comunidad no existe")
    row = rows[0]
    if not row["profile_key"]:
        root = Path(project_root)
        candidates: list[ExcelProfile] = []
        for path in configured_profile_paths(root):
            try:
                configured = load_profile(path.stem, root)
            except (LookupError, ValueError):
                continue
            if (
                configured.community_code == str(row["codigo"])
                and configured.workbook_layout
            ):
                candidates.append(configured)
        if not candidates:
            raise WorkflowBlockedError(
                "No hay un perfil Excel de configuración compatible para esta comunidad"
            )
        if len(candidates) != 1:
            raise WorkflowBlockedError(
                "La comunidad tiene varios perfiles Excel de configuración compatibles"
            )
        return candidates[0]
    if len(rows) != 1:
        raise WorkflowBlockedError("La comunidad tiene varios perfiles Excel activos")
    try:
        profile = load_profile(str(row["profile_key"]), Path(project_root))
    except (LookupError, ValueError) as error:
        raise WorkflowBlockedError(f"No se puede cargar el perfil Excel activo: {error}") from error
    if profile.community_code != str(row["codigo"]):
        raise WorkflowBlockedError("El perfil Excel activo no corresponde a la comunidad")
    if profile.version != str(row["profile_version"]):
        raise WorkflowBlockedError("La versión del perfil Excel activo no coincide con su registro")
    if calculate_profile_sha256(profile, Path(project_root)) != str(row["profile_sha256"]):
        raise WorkflowBlockedError(
            "La huella del perfil Excel activo no coincide con su registro; reimporte y revalide"
        )
    return profile


def revalidate_case_profile_registration(
    connection: sqlite3.Connection,
    *,
    id_case: int,
    active_community_id: int,
    project_root: Path,
) -> ExcelProfile:
    """Acepta un JSON actualizado sólo si la plantilla registrada no cambió."""
    case = case_ingestion.assert_case_belongs_to_community(
        connection, id_case, active_community_id,
    )
    community = connection.execute(
        "SELECT codigo FROM comunidades WHERE id_comunidad=?", (case.community_id,)
    ).fetchone()
    rows = connection.execute(
        """SELECT id_template_profile,profile_key,profile_version,
                  template_relative_path,template_sha256,profile_sha256
             FROM excel_template_profiles
            WHERE id_comunidad=? AND status='active'
            ORDER BY id_template_profile""",
        (case.community_id,),
    ).fetchall()
    if len(rows) != 1:
        raise WorkflowBlockedError(
            "La comunidad debe tener exactamente un perfil Excel activo para revalidarlo"
        )
    row = rows[0]
    root = Path(project_root).resolve()
    try:
        profile = load_profile(str(row["profile_key"]), root)
    except (LookupError, ValueError) as error:
        raise WorkflowBlockedError(f"No se puede cargar el perfil Excel activo: {error}") from error
    if community is None or profile.community_code != str(community[0]):
        raise WorkflowBlockedError("El perfil Excel activo no corresponde a la comunidad")
    if profile.version != str(row["profile_version"]):
        raise WorkflowBlockedError(
            "La versión del perfil cambió; debe registrarse como una versión nueva"
        )
    if profile.template_relative_path != str(row["template_relative_path"]):
        raise WorkflowBlockedError("La ruta de la plantilla cambió respecto del registro")

    template = (root / profile.template_relative_path).resolve()
    try:
        template.relative_to(root)
    except ValueError:
        raise WorkflowBlockedError("La plantilla queda fuera del proyecto") from None
    if not template.is_file():
        raise WorkflowBlockedError("No existe la plantilla Excel registrada")
    template_hash = hashlib.sha256(template.read_bytes()).hexdigest()
    if template_hash != str(row["template_sha256"]):
        raise WorkflowBlockedError(
            "La plantilla Excel cambió y no puede revalidarse como si fuera la misma"
        )
    try:
        workbook_fingerprint(template, profile)
    except Exception as error:
        raise WorkflowBlockedError(
            f"La plantilla no es compatible con el perfil actualizado: {error}"
        ) from error

    current_profile_hash = calculate_profile_sha256(profile, root)
    cursor = connection.execute(
        """UPDATE excel_template_profiles
              SET profile_sha256=?
            WHERE id_template_profile=? AND profile_sha256=?""",
        (current_profile_hash, row["id_template_profile"], row["profile_sha256"]),
    )
    if cursor.rowcount != 1:
        connection.rollback()
        raise WorkflowBlockedError("El perfil cambió mientras se estaba revalidando")
    connection.commit()

    current = expedient_service.get_case(connection, id_case)
    if current.status not in {"draft", "gathering_sources", "under_review"}:
        expedient_service.set_case_status(connection, id_case, "under_review")
    document_review.validate_case_ready(
        connection, id_case, project_root=project_root
    )
    return profile


def _with_case_profile(
    database_path: str | Path,
    *,
    id_case: int,
    active_community_id: int,
    project_root: Path,
) -> tuple[sqlite3.Connection, ExcelProfile]:
    connection = _connection(database_path)
    try:
        profile = resolve_case_profile(
            connection,
            id_case=id_case,
            active_community_id=active_community_id,
            project_root=project_root,
        )
    except Exception:
        connection.close()
        raise
    return connection, profile


def _forward_progress(
    progress: ProgressCallback | None,
    human_stage: str,
) -> Callable[[str, dict[str, Any]], None]:
    def forward(technical_stage: str, payload: dict[str, Any]) -> None:
        _emit(progress, human_stage, technical_stage=technical_stage, **payload)
    return forward


def _prepare_explicit_rerun(
    connection: sqlite3.Connection, id_case: int, target_status: str,
) -> str | None:
    """Retrocede sólo la proyección de estado; nunca borra ejecuciones previas."""
    row = connection.execute(
        "SELECT estado FROM regularization_cases WHERE id_case=?", (id_case,)
    ).fetchone()
    if row is None:
        raise WorkflowBlockedError("El expediente no existe")
    original = str(row["estado"])
    if original in {"deliveries_generated", "closed"}:
        connection.execute(
            """UPDATE regularization_cases
               SET estado=?,updated_at=datetime('now') WHERE id_case=?""",
            (target_status, id_case),
        )
        connection.commit()
        return original
    return None


def _backup_action(connection, progress, reason):
    result = database_backup.backup_connection(connection, reason=reason)
    if result is not None:
        _emit(progress, "backup_database", path=str(result.backup_path),
              warnings=result.cleanup_warnings)


def _restore_failed_rerun(
    connection: sqlite3.Connection, id_case: int, original_status: str | None,
) -> None:
    if original_status is None:
        return
    connection.execute(
        """UPDATE regularization_cases
           SET estado=?,updated_at=datetime('now') WHERE id_case=?""",
        (original_status, id_case),
    )
    connection.commit()


_EXPORT_INVOICE_FIELD_LABELS = {
    "fecha_factura": "fecha de factura",
    "fecha_inicio": "inicio del período facturado",
    "fecha_fin": "fin del período facturado",
    "importe_total": "importe total",
}
_BREAKDOWN_LABELS = {"termino_fijo": "término fijo", "termino_variable": "término variable"}
_BREAKDOWN_HELP = (
    "La factura tiene total, pero no su parte fija y variable, y sin ellas su coste no se repartiría. "
    "Escríbelas con impuestos; si no hay parte fija, pon 0 en ella y el total en la variable."
)


def _invoice_source_document_id(
    connection: sqlite3.Connection, *, id_case: int, invoice: sqlite3.Row,
) -> int | None:
    row = connection.execute(
        """SELECT documents.id_document
             FROM archivos_procesados processed
             JOIN source_documents documents
               ON processed.nombre_archivo='source_document:' || documents.id_document
            WHERE processed.id_factura=? AND documents.id_case=?
            ORDER BY documents.id_document DESC LIMIT 1""",
        (invoice["id_factura"], id_case),
    ).fetchone()
    if row is None and invoice["archivo_origen"]:
        row = connection.execute(
            """SELECT id_document FROM source_documents
               WHERE id_case=? AND archived_path=?
               ORDER BY id_document DESC LIMIT 1""",
            (id_case, str(invoice["archivo_origen"])),
        ).fetchone()
    return int(row[0]) if row is not None else None


def _ensure_actionable_invoice_inputs(
    connection: sqlite3.Connection, *, id_case: int, profile: ExcelProfile,
) -> None:
    """Convierte bloqueos tardíos del Excel en incidencias corregibles.

    La revisión y el exportador deben exigir los mismos datos. Si una factura
    antigua ya quedó validada sin alguno de ellos, se devuelve el expediente a
    revisión y se señala el PDF exacto en vez de repetir indefinidamente el
    paso «Generar Excel oficial».
    """
    case = connection.execute(
        """SELECT id_comunidad,id_periodo,estado FROM regularization_cases
           WHERE id_case=?""",
        (id_case,),
    ).fetchone()
    if case is None:
        raise WorkflowBlockedError("El expediente no existe")
    if case["id_periodo"] is None:
        return
    modules = tuple(
        module for module in ("GAS", "ELECTRICIDAD", "AGUA")
        if module in profile.active_modules
    )
    if not modules:
        return
    placeholders = ",".join("?" for _ in modules)
    invoices = connection.execute(
        f"""SELECT id_factura,archivo_origen,fecha_factura,fecha_inicio,fecha_fin,
                   importe_total,termino_fijo,termino_variable
              FROM facturas
             WHERE id_comunidad=? AND id_periodo=?
               AND tipo_suministro IN ({placeholders})
             ORDER BY id_factura""",
        (case["id_comunidad"], case["id_periodo"], *modules),
    ).fetchall()
    missing_labels: set[str] = set()
    affected_invoices = 0
    unlinked_invoices: list[int] = []
    for invoice in invoices:
        missing = [
            field for field in _EXPORT_INVOICE_FIELD_LABELS
            if invoice[field] is None or str(invoice[field]).strip() == ""
        ]
        total_component = connection.execute(
            """SELECT 1 FROM invoice_components
               WHERE id_factura=? AND component_key='total'""",
            (invoice["id_factura"],),
        ).fetchone()
        if total_component is None and "importe_total" not in missing:
            missing.append("importe_total")
        labels = dict(_EXPORT_INVOICE_FIELD_LABELS)
        if abs(invoice["importe_total"] or 0) >= 0.01 and all(
            abs(invoice[field] or 0) < 0.01 for field in _BREAKDOWN_LABELS
        ):
            labels.update(_BREAKDOWN_LABELS)
            missing.extend(_BREAKDOWN_LABELS)
        if not missing:
            continue
        affected_invoices += 1
        document_id = _invoice_source_document_id(
            connection, id_case=id_case, invoice=invoice,
        )
        if document_id is None:
            unlinked_invoices.append(int(invoice["id_factura"]))
            missing_labels.update(labels[field] for field in missing)
            continue
        for field in missing:
            missing_labels.add(labels[field])
            candidate = connection.execute(
                """SELECT value FROM extraction_candidates
                   WHERE id_document=? AND field_name=?""",
                (document_id, field),
            ).fetchone()
            if candidate is None or candidate[0] is None or not str(candidate[0]).strip():
                document_review.create_missing_field_issues(
                    connection, id_case, document_id, (field,),
                    messages={field: _BREAKDOWN_HELP} if field in _BREAKDOWN_LABELS else None,
                )
            else:
                document_review.create_invalid_field_issue(
                    connection, id_case, document_id,
                    field_name=field,
                    detected_value=str(candidate[0]),
                    message=_BREAKDOWN_HELP if field in _BREAKDOWN_LABELS else (
                        f"La {labels[field]} extraída no llegó "
                        "a la factura normalizada; confírmala para volver a aplicarla."
                    ),
                )
    if not affected_invoices:
        return
    if unlinked_invoices:
        ids = ", ".join(str(item) for item in unlinked_invoices)
        raise WorkflowBlockedError(
            "Hay facturas sin una fuente documental vinculada "
            f"(identificadores {ids}). Vuelve a Fuentes y reanalízalas."
        )
    current = expedient_service.get_case(connection, id_case)
    if current.status != "under_review":
        expedient_service.set_case_status(connection, id_case, "under_review")
    raise WorkflowBlockedError(
        f"Faltan datos ({', '.join(sorted(missing_labels))}) en {affected_invoices} factura(s). "
        "Se han creado incidencias sobre los archivos exactos para corregirlas."
    )


def request_missing_invoice_data(
    connection: sqlite3.Connection, id_case: int, project_root: str | Path,
) -> bool:
    """Abre incidencias por los datos que el Excel exige y ninguna fuente pide."""
    case = expedient_service.get_case(connection, id_case)
    try:
        profile = resolve_case_profile(
            connection, id_case=id_case, active_community_id=case.community_id,
            project_root=Path(project_root),
        )
    except WorkflowBlockedError:
        return False  # Sin perfil todavía no se sabe qué exigirá el Excel.
    try:
        _ensure_actionable_invoice_inputs(connection, id_case=id_case, profile=profile)
    except WorkflowBlockedError:
        return bool(document_review.list_open_issues(connection, id_case))
    return False


def run_bootstrap_import(
    database_path: str | Path,
    *,
    id_case: int,
    active_community_id: int,
    project_root: Path,
    master_path: str | Path,
    owner_list_path: str | Path | None = None,
    readings_path: str | Path | None = None,
    actor: str = "usuario_local",
    progress: ProgressCallback | None = None,
):
    """Carga sólo el modelo histórico inicial y sus complementos opcionales."""
    if bool(owner_list_path) != bool(readings_path):
        raise WorkflowBlockedError(
            "Selecciona ambas fuentes complementarias o deja ambas vacías"
        )
    _emit(progress, "validate_case", id_case=id_case)
    if owner_list_path:
        # El listado puede venir en Excel o en CSV de otro programa: se
        # convierte al CSV canónico sin tocar el original, como en el alta.
        import owner_lists
        try:
            owner_list_path = owner_lists.normalise_owner_list(
                Path(owner_list_path), Path(database_path).parent / "importaciones",
            )
        except ValueError as error:
            raise WorkflowBlockedError(f"Listado de propietarios: {error}") from error
    connection, profile = _with_case_profile(
        database_path, id_case=id_case, active_community_id=active_community_id,
        project_root=project_root,
    )
    try:
        _emit(progress, "importar_modelo", id_case=id_case)
        result = excel_bootstrap_importer.import_master_excel(
            connection, id_case=id_case, workbook_path=Path(master_path),
            profile=profile, actor=actor, project_root=Path(project_root),
        )
        if owner_list_path and readings_path:
            _emit(progress, "importar_complementarias", id_case=id_case)
            companions = excel_bootstrap_importer.import_companion_sources(
                connection, id_case=id_case, owner_list_path=owner_list_path,
                readings_path=readings_path, profile=profile, actor=actor,
            )
            open_issues = companions.open_issue_count
        else:
            companions = None
            open_issues = result.open_issue_count
        if not open_issues:
            document_review.validate_case_ready(
                connection, id_case, project_root=project_root
            )
        return result, companions
    finally:
        connection.close()


def run_generate_excel(
    database_path: str | Path,
    *,
    id_case: int,
    active_community_id: int,
    project_root: Path,
    output_root: Path,
    progress: ProgressCallback | None = None,
):
    _emit(progress, "validate_case", id_case=id_case)
    connection = _connection(database_path)
    try:
        try:
            case_ingestion.assert_case_belongs_to_community(
                connection, id_case, active_community_id,
            )
        except LookupError as error:
            raise WorkflowBlockedError(str(error)) from error

        _backup_action(connection, progress, "before_excel")

        # La primera exportación de una comunidad es precisamente la que debe
        # crear su perfil común. Resolver el perfil antes de prepararlo dejaba
        # a las comunidades nuevas atrapadas en una falsa "revalidación".
        try:
            creada = plantilla_comunidad.asegurar_plantilla(
                connection,
                community_id=active_community_id,
                project_root=Path(project_root),
            )
        except plantilla_comunidad.PlantillaNoDisponible as error:
            raise WorkflowBlockedError(
                f"{error}. Restaura el modelo canónico o usa «Importar modelo inicial» "
                "para instalar el Excel maestro de esta comunidad."
            ) from error
        profile = resolve_case_profile(
            connection,
            id_case=id_case,
            active_community_id=active_community_id,
            project_root=project_root,
        )
    except Exception:
        connection.close()
        raise
    original_status = None
    try:
        if creada is not None and not creada.reutilizada:
            _emit(progress, "prepare_template", template=str(creada.plantilla))
        _ensure_actionable_invoice_inputs(
            connection, id_case=id_case, profile=profile,
        )
        _require_stage(
            connection,
            id_case=id_case,
            stage="excel",
            project_root=Path(project_root),
        )
        # Sin nada pendiente, la revisión se da por terminada aquí: no hay que
        # abrir «Confirmar fuentes» con la lista vacía sólo para cambiar el estado.
        if expedient_service.get_case(connection, id_case).status == "under_review":
            reviewed = document_review.validate_case_ready(connection, id_case, project_root)
            if reviewed.status != "ready_for_calculation":
                report = case_readiness.evaluate_case_readiness(connection, id_case, Path(project_root))
                raise WorkflowBlockedError("; ".join(
                    blocker.message for blocker in report.for_stage("distribution")
                    if blocker.code != "MISSING_VALIDATED_EXCEL"
                ) or "El expediente sigue en revisión: abre «Confirmar fuentes».")
        original_status = _prepare_explicit_rerun(
            connection, id_case, "ready_for_calculation"
        )
        _emit(progress, "generar_excel", id_case=id_case)
        result = generate_official_excel(
            connection, id_case=id_case, project_root=Path(project_root),
            output_root=Path(output_root),
            progress=_forward_progress(progress, "generar_excel"),
        )
        case = expedient_service.get_case(connection, id_case)
        if case.status == "ready_for_calculation":
            expedient_service.set_case_status(connection, id_case, "calculated")
        return result
    except Exception:
        _restore_failed_rerun(connection, id_case, original_status)
        raise
    finally:
        connection.close()


def run_calculate_distribution(
    database_path: str | Path,
    *,
    id_case: int,
    active_community_id: int,
    project_root: Path,
    progress: ProgressCallback | None = None,
):
    _emit(progress, "validate_case", id_case=id_case)
    connection, _profile = _with_case_profile(
        database_path, id_case=id_case, active_community_id=active_community_id,
        project_root=project_root,
    )
    try:
        _require_stage(
            connection,
            id_case=id_case,
            stage="distribution",
            project_root=Path(project_root),
        )
    except Exception:
        connection.close()
        raise
    original_status = None
    try:
        _backup_action(connection, progress, "before_distribution")
        original_status = _prepare_explicit_rerun(connection, id_case, "calculated")
        _emit(progress, "calcular_reparto", id_case=id_case)
        result = calculate_case_distribution(
            connection, id_case=id_case,
            project_root=Path(project_root),
            progress=_forward_progress(progress, "calcular_reparto"),
        )
        case = expedient_service.get_case(connection, id_case)
        if case.status == "ready_for_calculation":
            case = expedient_service.set_case_status(connection, id_case, "calculated")
        if case.status == "calculated":
            expedient_service.set_case_status(connection, id_case, "reconciled")
        return result
    except Exception:
        _restore_failed_rerun(connection, id_case, original_status)
        raise
    finally:
        connection.close()


def run_generate_letters(
    database_path: str | Path,
    *,
    id_case: int,
    active_community_id: int,
    project_root: Path,
    selected_concepts: tuple[str, ...],
    progress: ProgressCallback | None = None,
):
    _emit(progress, "validate_case", id_case=id_case)
    connection, _profile = _with_case_profile(
        database_path, id_case=id_case, active_community_id=active_community_id,
        project_root=project_root,
    )
    try:
        _require_stage(
            connection,
            id_case=id_case,
            stage="letters",
            project_root=Path(project_root),
        )
    except Exception:
        connection.close()
        raise
    try:
        _backup_action(connection, progress, "before_letters")
        original_status = _prepare_explicit_rerun(connection, id_case, "reconciled")
    except Exception:
        connection.close()
        raise
    connection.close()
    _emit(progress, "generar_cartas", id_case=id_case)
    try:
        result = generate_case_letters(
            database_path, id_case=id_case, project_root=Path(project_root),
            selected_concepts=selected_concepts,
            progress=_forward_progress(progress, "generar_cartas"),
        )
    except Exception:
        connection = _connection(database_path)
        try:
            _restore_failed_rerun(connection, id_case, original_status)
        finally:
            connection.close()
        raise
    if not result.failures:
        connection = _connection(database_path)
        try:
            case_ingestion.assert_case_belongs_to_community(
                connection, id_case, active_community_id
            )
            case = expedient_service.get_case(connection, id_case)
            if case.status == "reconciled":
                expedient_service.set_case_status(
                    connection, id_case, "deliveries_generated"
                )
        finally:
            connection.close()
    return result


def available_case_letter_concepts(
    database_path: str | Path,
    *,
    id_case: int,
    active_community_id: int,
    project_root: Path,
) -> tuple[tuple[str, str], ...]:
    """Devuelve únicamente partidas calculadas que el perfil mantiene activas."""
    connection, profile = _with_case_profile(
        database_path, id_case=id_case, active_community_id=active_community_id,
        project_root=project_root,
    )
    try:
        case = case_ingestion.assert_case_belongs_to_community(
            connection, id_case, active_community_id
        )
        if case.period_id is None:
            raise WorkflowBlockedError("El expediente no tiene un período ligado")
        keys = tuple(concept.key for concept in profile.concepts)
        if not keys:
            return ()
        rows = connection.execute(
            f"""SELECT rc.concept_key,rc.label
                FROM regularization_concepts rc
                WHERE rc.active=1 AND rc.concept_key IN ({','.join('?' for _ in keys)})
                  AND EXISTS (
                    SELECT 1 FROM owner_concept_results results
                    JOIN propietarios owners ON owners.id_propietario=results.id_propietario
                    WHERE results.id_periodo=? AND results.concept_key=rc.concept_key
                      AND owners.id_comunidad=? AND owners.activo=1
                  )""",
            (*keys, case.period_id, case.community_id),
        ).fetchall()
        by_key = {row["concept_key"]: row["label"] for row in rows}
        return tuple((key, by_key[key]) for key in keys if key in by_key)
    finally:
        connection.close()


# Alias explícitos: permiten a la UI y a las pruebas sustituir sólo el borde
# de integración sin falsificar el resto del controlador.
generate_official_excel = excel_export_service.generate_official_excel
calculate_case_distribution = case_distribution.calculate_case_distribution
generate_case_letters = case_letter_service.generate_case_letters
