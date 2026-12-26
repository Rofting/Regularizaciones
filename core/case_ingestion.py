import sqlite3
import functools
import json
from datetime import date
from decimal import Decimal, InvalidOperation
from contextlib import contextmanager
from dataclasses import dataclass
from itertools import count
from pathlib import Path
from typing import Callable, Collection, Iterator, Mapping

import document_review
from community_cups import assert_supply_point_compatible, learn_supply_point
from app_paths import ApplicationPaths
import expedient_service
import gestor_bd
from excel_profiles import configured_profile_paths, load_profile
from importar_lecturas_metrigest import apply_confirmed_readings
from expedient_models import RegularizationCase, SourceDocument, document_from_row
from source_analysis import SourceAnalysis, analyse_source
from source_eligibility import evaluate_invoice_eligibility


_savepoint_counter = count()


def _active_modules_for_case(
    connection: sqlite3.Connection,
    case_id: int,
) -> tuple[str, ...] | None:
    """Return configured modules, or None when no unique profile exists."""
    rows = connection.execute(
        """SELECT cases.id_comunidad,communities.codigo,profiles.profile_key
             FROM regularization_cases cases
             JOIN comunidades communities
               ON communities.id_comunidad=cases.id_comunidad
             LEFT JOIN excel_template_profiles profiles
               ON profiles.id_comunidad=cases.id_comunidad
              AND profiles.status='active'
            WHERE cases.id_case=?
            ORDER BY profiles.id_template_profile""",
        (case_id,),
    ).fetchall()
    if not rows:
        return None
    project_root = ApplicationPaths.resolve().home
    profile_keys = tuple(
        str(item["profile_key"]) for item in rows if item["profile_key"]
    )
    try:
        if len(profile_keys) == 1:
            return tuple(load_profile(profile_keys[0], project_root).active_modules)
        if profile_keys:
            return None
        matching = []
        for path in configured_profile_paths(project_root):
            profile = load_profile(path.stem, project_root)
            if profile.community_code == str(rows[0]["codigo"]):
                matching.append(profile)
    except (LookupError, ValueError, OSError):
        return None
    if len(matching) > 1:
        return None
    if matching:
        return tuple(matching[0].active_modules)
    # Comunidad nueva sin perfil todavía: al generar el Excel se creará desde
    # el modelo común, así que sus módulos son los que rigen. Sin esto, una
    # factura de otro ejercicio se aplicaba sin comprobar su período.
    try:
        import json
        base = project_root / "config" / "modelo_excel" / "perfil_base.json"
        modules = json.loads(base.read_text(encoding="utf-8")).get("active_modules")
    except (OSError, ValueError):
        return None
    return tuple(modules) if modules else None


def _default_modules() -> tuple[str, ...]:
    """Sin perfil aún no se sabe qué servicios usará: se admiten todos."""
    from source_eligibility import SERVICE_MODULES
    return tuple(sorted({module for values in SERVICE_MODULES.values() for module in values}))


def _invoice_eligibility_for_case(
    connection: sqlite3.Connection,
    case_id: int,
    candidates: Mapping[str, str | None],
) -> tuple[str, str | None] | None:
    modules = _active_modules_for_case(connection, case_id)
    if modules is None:
        # Sin perfil propio (p. ej. Registro rápido antes del primer Excel)
        # el servicio no se puede filtrar, pero el período sí: una factura de
        # otro ejercicio no debe aplicarse en silencio.
        modules = _default_modules()
    service = str(candidates.get("tipo_suministro") or "").strip()
    start_value = str(candidates.get("fecha_inicio") or "").strip()
    end_value = str(candidates.get("fecha_fin") or "").strip()
    issue_value = str(candidates.get("fecha_factura") or "").strip()
    try:
        issue_date = date.fromisoformat(issue_value) if issue_value else None
    except ValueError:
        issue_date = None
    if not service:
        return None
    if issue_date is None and (not start_value or not end_value):
        return None
    try:
        period_start = date.fromisoformat(start_value) if start_value else None
        period_end = date.fromisoformat(end_value) if end_value else None
    except ValueError:
        if issue_date is None:
            return "review_required", "period_unknown"
        period_start = period_end = None
    case = connection.execute(
        """SELECT communities.codigo,cases.fecha_inicio,cases.fecha_fin
             FROM regularization_cases cases
             JOIN comunidades communities
               ON communities.id_comunidad=cases.id_comunidad
            WHERE cases.id_case=?""",
        (case_id,),
    ).fetchone()
    if case is None:
        return None
    decision = evaluate_invoice_eligibility(
        community_code=str(case["codigo"]),
        case_start=date.fromisoformat(str(case["fecha_inicio"])),
        case_end=date.fromisoformat(str(case["fecha_fin"])),
        active_modules=modules,
        document_kind="invoice",
        service_family=service,
        period_start=period_start,
        period_end=period_end,
        community_confidence="high",
        issue_date=issue_date,
    )
    return decision.status, decision.reason


@contextmanager
def _transaction(connection: sqlite3.Connection) -> Iterator[None]:
    """Agrupa persistencia, candidatos e incidencias en una sola operación."""
    if connection.in_transaction:
        savepoint = f"case_ingestion_{next(_savepoint_counter)}"
        connection.execute(f"SAVEPOINT {savepoint}")
        try:
            yield
        except Exception:
            connection.execute(f"ROLLBACK TO SAVEPOINT {savepoint}")
            connection.execute(f"RELEASE SAVEPOINT {savepoint}")
            raise
        else:
            connection.execute(f"RELEASE SAVEPOINT {savepoint}")
        return

    connection.execute("BEGIN IMMEDIATE")
    try:
        yield
    except Exception:
        connection.rollback()
        raise
    else:
        connection.commit()


@dataclass(frozen=True)
class IngestionResult:
    document: SourceDocument
    created: bool
    open_issue_count: int


def _compact_context(analysis: SourceAnalysis) -> str | None:
    locator = analysis.locator
    if locator is None:
        return None
    values = {
        key: value for key, value in (
            ("page", locator.page),
            ("fragment", locator.fragment),
            ("sheet", locator.sheet),
            ("cell", locator.cell),
        ) if value is not None
    }
    return json.dumps(values, ensure_ascii=False, separators=(",", ":")) or None


def _normalised_analysis(analysis: SourceAnalysis) -> SourceAnalysis:
    if not isinstance(analysis, SourceAnalysis):
        raise TypeError("El análisis de la fuente debe ser SourceAnalysis")
    if not analysis.kind.strip() or not analysis.confidence.strip():
        raise ValueError("El análisis debe incluir tipo y confianza")
    if any(not field.strip() for field in analysis.candidates):
        raise ValueError("Los nombres de campos extraídos no pueden estar vacíos")
    if any(not field.strip() for field in analysis.required_fields):
        raise ValueError("Los campos requeridos no pueden estar vacíos")
    return analysis


def _required_invoice_values(connection: sqlite3.Connection, document_id: int) -> tuple[str, ...]:
    row = connection.execute(
        "SELECT provider_key FROM source_documents WHERE id_document=?", (document_id,),
    ).fetchone()
    return ("tipo_suministro", *SourceAnalysis.invoice_required_fields(row[0]))


def _required_fields_for_kind(analysis: SourceAnalysis, document_kind: str) -> tuple[str, ...]:
    """Uses the effective classification, not a conflicting automatic guess."""
    if document_kind == analysis.kind:
        return tuple(field.strip() for field in analysis.required_fields)
    required_by_kind = {
        "invoice": SourceAnalysis.invoice().required_fields,
        "reading": ("tipo", "fecha_inicio", "fecha_fin", "vecinos"),
        "owners": ("propietarios",),
    }
    return tuple(required_by_kind.get(document_kind, ()))


def _is_unmistakable_invoice(analysis: SourceAnalysis, candidates: Mapping[str, str | None]) -> bool:
    """Exige evidencia completa antes de corregir una clasificación manual."""
    if analysis.kind != "invoice" or analysis.confidence.strip().lower() != "high":
        return False
    if not candidates.get("proveedor") or candidates.get("vecinos") or candidates.get("propietarios"):
        return False
    for field_name in ("tipo_suministro", "fecha_inicio", "fecha_fin", "importe_total"):
        value = candidates.get(field_name)
        if value is None or not str(value).strip():
            return False
        try:
            document_review.validate_candidate_value(field_name, str(value))
        except ValueError:
            return False
    return True


def _recover_invalid_confirmed_candidates(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
    analysis: SourceAnalysis,
    candidates: Mapping[str, str | None],
) -> None:
    """Recupera sólo valores manuales inválidos con una extracción fiable."""
    if analysis.confidence.strip().lower() != "high":
        return
    rows = connection.execute(
        """SELECT field_name,value FROM extraction_candidates
           WHERE id_document=? AND source='manual' AND validation_status='validated'""",
        (document_id,),
    ).fetchall()
    for row in rows:
        field_name = row["field_name"]
        replacement = candidates.get(field_name)
        if replacement is None or not str(replacement).strip():
            continue
        recovery_reason = None
        try:
            document_review.validate_candidate_value(field_name, str(row["value"] or ""))
        except ValueError:
            recovery_reason = (
                "El valor confirmado no supera la validación semántica y "
                "se recupera desde un análisis de confianza alta."
            )
        if field_name == "fecha_factura" and recovery_reason is None:
            try:
                confirmed_date = date.fromisoformat(str(row["value"]))
                service_start = date.fromisoformat(str(candidates.get("fecha_inicio")))
                service_end = date.fromisoformat(str(candidates.get("fecha_fin")))
            except (TypeError, ValueError):
                pass
            else:
                if (
                    (confirmed_date < service_start and (service_start - confirmed_date).days > 366)
                    or (confirmed_date > service_end and (confirmed_date - service_end).days > 366)
                ):
                    recovery_reason = (
                        "La fecha confirmada queda a más de un año del período de suministro; "
                        "se recupera la fecha de factura del análisis de confianza alta."
                    )
        if recovery_reason is None:
            continue
        try:
            document_review.validate_candidate_value(field_name, str(replacement))
        except ValueError:
            continue
        document_review.record_automatic_candidate_recovery(
            connection,
            case_id,
            document_id,
            field_name=field_name,
            original_value=row["value"],
            corrected_value=str(replacement),
            reason=recovery_reason,
        )


def _manual_provider(connection: sqlite3.Connection, document_id: int) -> str | None:
    """Proveedor confirmado a mano para un documento, si existe."""
    row = connection.execute(
        """SELECT value FROM extraction_candidates
           WHERE id_document=? AND field_name='document.provider'
             AND source='manual' AND validation_status='validated'""",
        (document_id,),
    ).fetchone()
    return str(row["value"]).strip() if row and row["value"] else None


def _persist_analysis(
    connection: sqlite3.Connection,
    case_id: int,
    document: SourceDocument,
    analysis: SourceAnalysis,
    *,
    reanalysis: bool,
    recover_omitted: bool = False,
) -> None:
    analysis = _normalised_analysis(analysis)
    candidates = {
        field.strip(): value
        for field, value in analysis.candidates.items()
        if field not in analysis.field_evidence
        or analysis.field_evidence[field].confidence.lower() != "low"
    }
    # Una segunda lectura puede invalidar un dato automático anterior. record_candidates conserva los manuales.
    for name in analysis.required_fields:
        if name not in candidates:
            candidates[name] = None
    for name, item in analysis.field_evidence.items():
        if item.confidence.lower() == 'low':
            candidates[name] = None
    if analysis.disposition == 'provider_uncertain':
        eligibility_status, eligibility_reason = 'review_required', 'provider_unknown'
    elif analysis.disposition == 'multiple_invoices':
        eligibility_status, eligibility_reason = 'review_required', 'multiple_invoices'
    elif analysis.disposition == 'mixed_energy_supply':
        eligibility_status, eligibility_reason = 'review_required', 'mixed_energy_supply'
    elif analysis.disposition == "non_operational":
        eligibility_status, eligibility_reason = "not_applicable", "non_operational"
    elif analysis.kind == "unknown":
        eligibility_status, eligibility_reason = "review_required", "document_unknown"
    elif (
        analysis.kind == "invoice" and analysis.field_evidence and not analysis.provider_key
        and analysis.disposition != "provider_learned"
        and not _manual_provider(connection, document.id_document)
    ):
        eligibility_status, eligibility_reason = "review_required", "provider_unknown"
    elif analysis.kind == "invoice":
        eligibility = _invoice_eligibility_for_case(connection, case_id, candidates)
        if eligibility is None:
            eligibility_status, eligibility_reason = "eligible", None
        else:
            eligibility_status, eligibility_reason = eligibility
    else:
        # Legacy analyses already validated by their provider-specific parser
        # remain compatible while the new orchestrator is rolled out.
        eligibility_status, eligibility_reason = "eligible", None
    with _transaction(connection):
        stored = connection.execute(
            """SELECT document_kind,classification_confidence,source_context,eligibility_reason
               FROM source_documents WHERE id_document=? AND id_case=?""",
            (document.id_document, case_id),
        ).fetchone()
        if stored is None:
            raise LookupError("El documento no pertenece al expediente")
        if stored['eligibility_reason'] == document_review.OMITTED_BY_USER and not recover_omitted:
            # Volver a añadir la carpeta no recupera lo que el gestor omitió;
            # «Reevaluar fuentes» sí, porque es una petición expresa.
            return
        if stored['eligibility_reason'] == 'mixed_energy_split':
            if analysis.disposition == 'mixed_energy_supply':
                from mixed_energy_review import recover_missing_consumption
                recover_missing_consumption(connection, document.id_document, candidates)
            return
        confirmed_kind = document_review.resolved_classification_kind(
            connection, document.id_document,
        )
        if (
            confirmed_kind
            and analysis.kind == "other"
            and analysis.confidence.strip().lower() == "high"
            and analysis.disposition == "non_operational"
        ):
            document_review.record_automatic_candidate_recovery(
                connection,
                case_id,
                document.id_document,
                field_name="document_kind",
                original_value=confirmed_kind,
                corrected_value="other",
                reason=(
                    analysis.review_message
                    or "Documento informativo reconocido con confianza alta; no interviene en el cálculo."
                ),
            )
            confirmed_kind = None
        if (
            confirmed_kind in {"reading", "owners"}
            and _is_unmistakable_invoice(analysis, candidates)
        ):
            document_review.record_automatic_candidate_recovery(
                connection,
                case_id,
                document.id_document,
                field_name="document_kind",
                original_value=confirmed_kind,
                corrected_value="invoice",
                reason=(
                    "Proveedor y campos completos de factura detectados con confianza alta; "
                    "la clasificación anterior no contiene lecturas ni propietarios."
                ),
            )
            confirmed_kind = None
        uninformative = analysis.kind == "unknown" and not any(
            value is not None and str(value).strip() for value in candidates.values()
        )
        effective_kind = confirmed_kind or (
            stored["document_kind"] if uninformative else analysis.kind.strip()
        )
        effective_confidence = (
            stored["classification_confidence"]
            if uninformative and stored["classification_confidence"]
            else analysis.confidence.strip()
        )
        effective_context = (
            stored["source_context"]
            if uninformative and stored["source_context"]
            else _compact_context(analysis)
        )
        required_fields = _required_fields_for_kind(analysis, effective_kind)
        connection.execute(
            """UPDATE source_documents
               SET document_kind = ?, classification_confidence = ?, source_context = ?,
                   provider_key = ?, analysis_version = ?, eligibility_status = ?,
                   eligibility_reason = ?,
                   status = CASE
                       WHEN ? = 'not_applicable' THEN 'not_applicable'
                       WHEN status = 'not_applicable' THEN 'registered'
                       ELSE status
                   END
               WHERE id_document = ? AND id_case = ?""",
            (
                effective_kind, effective_confidence, effective_context,
                analysis.provider_key, analysis.analysis_version,
                eligibility_status, eligibility_reason,
                eligibility_status,
                document.id_document, case_id,
            ),
        )
        if reanalysis:
            connection.executemany(
                "DELETE FROM source_field_evidence WHERE id_document=? AND field_name=?",
                [(document.id_document, name) for name in analysis.field_evidence],
            )
        for field_name, evidence in analysis.field_evidence.items():
            connection.execute(
                """INSERT INTO source_field_evidence (
                       id_document,field_name,value,confidence,source,locator_json,
                       rule_id,extractor_version
                   ) VALUES (?,?,?,?,?,?,?,?)
                   ON CONFLICT(id_document,field_name,rule_id,extractor_version)
                   DO UPDATE SET value=excluded.value,confidence=excluded.confidence,
                                 source=excluded.source,locator_json=excluded.locator_json,
                                 created_at=datetime('now')""",
                (
                    document.id_document, field_name, evidence.value,
                    evidence.confidence, evidence.source,
                    json.dumps(dict(evidence.locator), ensure_ascii=False),
                    evidence.rule_id, evidence.extractor_version,
                ),
            )
        _recover_invalid_confirmed_candidates(
            connection, case_id, document.id_document, analysis, candidates,
        )
        document_review.record_candidates(
            connection,
            document.id_document,
            candidates,
            source="analysis",
            source_context=_compact_context(analysis),
            validation_status="candidate",
            preserve_validated=True,
        )
        if reanalysis:
            document_review.clear_open_automatic_issues(
                connection, case_id, document.id_document,
            )
            # Las primeras versiones registraban las decisiones de
            # aplicabilidad con ``origin='manual'`` aunque las hubiera creado
            # el analizador. Al reanalizar debemos reemplazar ese diagnóstico
            # abierto (por ejemplo, migrar una factura fuera de período al
            # flujo específico) o la incidencia antigua seguirá bloqueando el
            # expediente y además impedirá crear la nueva por la unicidad de
            # documento/campo abierto.
            connection.execute(
                """DELETE FROM review_issues
                   WHERE id_case=? AND id_document=? AND status='open'
                     AND field_name='document.eligibility'
                     AND code IN ('ELIGIBILITY_REVIEW_REQUIRED',
                                  'INVOICE_OUTSIDE_PERIOD')""",
                (case_id, document.id_document),
            )
        if eligibility_reason == 'multiple_invoices':
            document_review.create_review_issue(connection, case_id, document.id_document,
                code='MULTIPLE_INVOICES', field_name='document_kind', detected_value=None,
                message=analysis.review_message)
            return
        if eligibility_reason == "provider_unknown":
            document_review.create_review_issue(
                connection,
                case_id,
                document.id_document,
                code="PROVIDER_UNKNOWN",
                field_name="document.provider",
                detected_value=candidates.get('proveedor') if analysis.disposition == 'provider_uncertain' else None,
                message=analysis.review_message or (
                    "No se ha identificado con seguridad el emisor. Confirma el proveedor "
                    "una sola vez; después se reanalizarán sus fechas e importes."
                ),
            )
            return
        if eligibility_status == "not_applicable":
            return
        if (
            eligibility_status == "review_required"
            and eligibility_reason not in {"document_unknown", "provider_unknown"}
            and effective_kind == "invoice"
        ):
            messages = {
                'mixed_energy_supply': analysis.review_message,
                "period_outside_case": (
                    "La factura pertenece a otro período. Confirma el expediente correcto "
                    "antes de incorporarla al reparto."
                ),
                "service_unknown": (
                    "El servicio de la factura no coincide con los conceptos configurados "
                    "para esta comunidad."
                ),
            }
            document_review.create_review_issue(
                connection,
                case_id,
                document.id_document,
                code=(
                    "INVOICE_OUTSIDE_PERIOD"
                    if eligibility_reason == "period_outside_case"
                    else "ELIGIBILITY_REVIEW_REQUIRED"
                ),
                field_name="document.eligibility",
                detected_value=eligibility_reason,
                message=messages.get(
                    eligibility_reason,
                    "La factura necesita una decisión de aplicabilidad antes del reparto.",
                ),
            )
            return
        classification_conflict = bool(
            confirmed_kind
            and effective_kind != analysis.kind
            and analysis.kind == "invoice"
            and _looks_like_invoice(candidates)
        )
        if classification_conflict:
            document_review.create_classification_required_issue(
                connection,
                case_id,
                document.id_document,
                message=(
                    "La clasificación guardada no coincide con el nuevo análisis, que parece una factura. "
                    "Confirma el tipo correcto antes de aplicar la fuente."
                ),
            )
        elif (
            effective_kind == "unknown"
            and not document_review.has_closed_classification_outcome(
                connection, document.id_document,
            )
        ):
            document_review.create_classification_required_issue(
                connection,
                case_id,
                document.id_document,
                message=analysis.review_message
                or "No se ha podido identificar el tipo de documento; revise la clasificación.",
            )
        else:
            document_review.create_missing_field_issues(
                connection, case_id, document.id_document, required_fields,
                messages={"tipo_suministro": analysis.review_message}
                if analysis.disposition == "supply_mismatch" else None,
            )
        if effective_kind == "reading" and candidates.get("reading.diagnostics"):
            document_review.create_reading_format_issue(
                connection, case_id, document.id_document,
                detected_value=analysis.review_message,
                message=analysis.review_message or "Comprueba el formato y el cuadre de las lecturas.",
            )


def _source_document(connection: sqlite3.Connection, document_id: int) -> SourceDocument:
    row = connection.execute(
        """SELECT id_document, id_case, original_name, archived_path, sha256,
                  document_kind, status
           FROM source_documents WHERE id_document = ?""",
        (document_id,),
    ).fetchone()
    if row is None:
        raise LookupError("El documento no existe")
    return document_from_row(row)


def _community_has_owners(connection: sqlite3.Connection, case_id: int) -> bool:
    """¿Hay ya propietarios contra los que emparejar las lecturas?"""
    return connection.execute(
        """SELECT 1 FROM propietarios AS owners
           JOIN regularization_cases AS cases ON cases.id_comunidad = owners.id_comunidad
           WHERE cases.id_case = ? AND owners.activo = 1 LIMIT 1""",
        (case_id,),
    ).fetchone() is not None



def _is_zero_amount(value: str | None) -> bool:
    try:
        return float(str(value).replace(",", ".")) == 0
    except (TypeError, ValueError):
        return False


def _auto_apply_clean_analysis(
    connection: sqlite3.Connection,
    case_id: int,
    document: SourceDocument,
    analysis: SourceAnalysis,
) -> SourceDocument:
    """Aplica fuentes inequívocas; las dudas siguen llegando a incidencias.

    La confirmación por pantalla era útil como salvaguarda inicial, pero no
    debe convertir un lote limpio de facturas en cientos de clics. Sólo se
    publica automáticamente un análisis de confianza alta, sin incidencias y
    de un tipo operativo conocido. Las extracciones incompletas permanecen
    pendientes para la revisión humana normal.
    """
    if analysis.confidence.strip().lower() != "high":
        return document
    eligibility = connection.execute(
        "SELECT eligibility_status FROM source_documents WHERE id_document=?",
        (document.id_document,),
    ).fetchone()
    if eligibility is not None and eligibility[0] != "eligible":
        return document
    if document.document_kind not in {"invoice", "owners", "reading"}:
        return document
    if document.document_kind == "reading" and not _community_has_owners(connection, case_id):
        # Sin el listado de propietarios, cada vivienda de cada fichero de
        # lecturas abriría su propia incidencia de "vivienda desconocida".
        # La fuente espera: auto_apply_case_sources la aplicará después, ya
        # en su orden (propietarios, facturas y luego lecturas).
        return document
    if _has_open_document_issues(connection, document.id_document):
        return document
    required_by_kind = {
        "invoice": _required_invoice_values(connection, document.id_document) if document.document_kind == "invoice" else (),
        "owners": ("propietarios",),
        "reading": ("tipo", "fecha_inicio", "fecha_fin", "vecinos"),
    }
    values = {
        row["field_name"]: row["value"]
        for row in connection.execute(
            """SELECT field_name,value FROM extraction_candidates
               WHERE id_document=? AND value IS NOT NULL AND trim(value)<>''""",
            (document.id_document,),
        ).fetchall()
    }
    if any(not values.get(field) for field in required_by_kind[document.document_kind]):
        return document
    if document.document_kind == "invoice" and _is_zero_amount(values.get("importe_total")):
        # Un total 0,00 suele ser un importe que no se ha podido leer (copia
        # escaneada, sello encima). Aplicarla en silencio dejaba la factura
        # fuera del reparto sin que nadie lo viera.
        document_review.create_invalid_field_issue(
            connection, case_id, document.id_document, field_name="importe_total",
            detected_value="0.00",
            message="El importe total leído es 0,00 €. Compruébalo en la factura e indica el importe.",
        )
        return _source_document(connection, document.id_document)
    try:
        return confirm_source_candidates(
            connection, case_id, document.id_document,
            confirmed_by="deteccion_automatica",
        )
    except (ValueError, LookupError):
        # ``confirm_source_candidates`` contiene las comprobaciones canónicas
        # adicionales (por ejemplo, tipo de suministro). Materializamos sólo
        # los campos que falten para que la interfaz los muestre como una
        # incidencia concreta, no como una confirmación masiva.
        document_review.create_missing_field_issues(
            connection, case_id, document.id_document,
            required_by_kind[document.document_kind],
        )
        return _source_document(connection, document.id_document)


def auto_apply_case_sources(connection: sqlite3.Connection, case_id: int) -> tuple[int, int]:
    """Aplica de una vez las fuentes seguras ya presentes en un expediente.

    También sanea expedientes creados antes de la validación automática. El
    resultado es ``(aplicadas, pendientes)`` y nunca cierra incidencias ni
    inventa valores para una fuente incompleta.
    """
    rows = connection.execute(
        """SELECT id_document FROM source_documents
           WHERE id_case=? AND classification_confidence='high' AND status<>'not_applicable'
             AND document_kind IN ('invoice','reading','owners')""",
        (case_id,),
    ).fetchall()
    order = {"owners": 0, "invoice": 1, "reading": 2}
    rows = sorted(
        rows,
        key=lambda row: order[_source_document(connection, int(row["id_document"])).document_kind],
    )
    applied = 0
    for row in rows:
        document = _source_document(connection, int(row["id_document"]))
        before = document.status
        result = _auto_apply_clean_analysis(
            connection, case_id, document,
            SourceAnalysis(document.document_kind, "high"),
        )
        if before != "validated" and result.status == "validated":
            applied += 1
    pending = _open_issue_count(connection, case_id)
    return applied, pending


def finalize_case_source_intake(
    connection: sqlite3.Connection, case_id: int,
) -> tuple[int, bool]:
    """Aplica un lote limpio y avanza sin exigir abrir un diálogo vacío."""
    automatic, _pending = auto_apply_case_sources(connection, case_id)
    operational_count = connection.execute(
        """SELECT COUNT(*) FROM source_documents
            WHERE id_case=? AND document_kind<>'other' AND status<>'not_applicable'""",
        (case_id,),
    ).fetchone()[0]
    if not operational_count:
        return automatic, False
    ensure_pending_source_issues(connection, case_id)
    issues = document_review.list_open_issues(connection, case_id)
    issue_document_ids = {issue.id_document for issue in issues}
    pending_sources = tuple(
        source for source in list_pending_sources(connection, case_id)
        if source.id_document not in issue_document_ids
    )
    if issues or pending_sources:
        return automatic, False
    reviewed = document_review.validate_case_ready(connection, case_id)
    return automatic, reviewed.status == "ready_for_calculation"


def list_pending_sources(
    connection: sqlite3.Connection, case_id: int,
) -> tuple[SourceDocument, ...]:
    """Devuelve fuentes operativas que aún necesitan revisión o aplicación."""
    rows = connection.execute(
        """SELECT d.id_document
           FROM source_documents AS d
           WHERE d.id_case=? AND d.classification_confidence IS NOT NULL
             AND d.document_kind<>'other' AND d.status<>'not_applicable' AND (
               d.status<>'validated' OR d.document_kind='unknown'
               OR NOT EXISTS (
                   SELECT 1 FROM archivos_procesados AS a
                   WHERE a.nombre_archivo='source_document:' || d.id_document
               )
               OR EXISTS (
                   SELECT 1 FROM extraction_candidates AS c
                   WHERE c.id_document=d.id_document
                     AND c.validation_status='candidate'
                     AND c.value IS NOT NULL AND trim(c.value)<>''
               )
             )
           ORDER BY d.id_document""",
        (case_id,),
    ).fetchall()
    return tuple(_source_document(connection, int(row["id_document"])) for row in rows)


def _candidate_values(connection: sqlite3.Connection, document_id: int) -> dict[str, str]:
    rows = connection.execute(
        """SELECT field_name,value FROM extraction_candidates
           WHERE id_document=? AND value IS NOT NULL AND trim(value)<>''
             AND validation_status<>'rejected'""",
        (document_id,),
    ).fetchall()
    return {row["field_name"]: row["value"] for row in rows}


def _reading_required_fields(values: Mapping[str, str]) -> tuple[str, ...]:
    """Obtiene los datos de cabecera que faltan en filas de lectura heredadas."""
    raw_rows = values.get("vecinos")
    if not raw_rows:
        return ("tipo", "fecha_inicio", "fecha_fin", "vecinos")
    try:
        rows = json.loads(raw_rows)
    except (json.JSONDecodeError, TypeError):
        return ("vecinos",)
    if not isinstance(rows, list) or not rows or any(not isinstance(row, dict) for row in rows):
        return ("vecinos",)
    required = []
    for row_field, candidate_field in (
        ("tipo", "tipo"), ("fecha_ant", "fecha_inicio"), ("fecha_act", "fecha_fin"),
    ):
        if any(not row.get(row_field) for row in rows):
            required.append(candidate_field)
    return tuple(required)


def _structured_candidate_error(field_name: str, value: str) -> str | None:
    if field_name not in {"vecinos", "propietarios"}:
        return None
    try:
        rows = json.loads(value)
    except (json.JSONDecodeError, TypeError):
        return f"El campo {field_name} no tiene un formato de lista válido."
    if not isinstance(rows, list) or not rows or any(not isinstance(row, dict) for row in rows):
        return f"El campo {field_name} debe contener una lista no vacía de registros."
    if field_name == "propietarios" and any(
        not row.get("codigo_vivienda") or not row.get("nombre_propietario") for row in rows
    ):
        return "Cada propietario necesita una vivienda y un nombre."
    return None


def _invalid_candidate_message(field_name: str, value: str) -> str | None:
    structured_error = _structured_candidate_error(field_name, value)
    if structured_error:
        return structured_error
    try:
        document_review.validate_candidate_value(field_name, value)
    except ValueError as exc:
        return str(exc)
    return None


def _looks_like_invoice(values: Mapping[str, str]) -> bool:
    return bool(values.get("tipo_suministro") and values.get("importe_total"))


def ensure_pending_source_issues(connection: sqlite3.Connection, case_id: int) -> int:
    """Convierte toda fuente bloqueante en una decisión visible y resoluble."""
    created_before = _open_issue_count(connection, case_id)
    for document in list_pending_sources(connection, case_id):
        if _has_open_document_issues(connection, document.id_document):
            continue
        values = _candidate_values(connection, document.id_document)
        if (
            document.document_kind in {"reading", "owners"}
            and _looks_like_invoice(values)
            and not values.get("vecinos")
            and not values.get("propietarios")
        ):
            document_review.create_classification_required_issue(
                connection, case_id, document.id_document,
                message=(
                    "La clasificación guardada no coincide con el contenido extraído, que parece una factura. "
                    "Confirma el tipo correcto antes de aplicar la fuente."
                ),
            )
            continue
        if document.document_kind == "invoice":
            required = _required_invoice_values(connection, document.id_document)
        elif document.document_kind == "owners":
            required = ("propietarios",)
        elif document.document_kind == "reading":
            required = _reading_required_fields(values)
        elif document.document_kind == "unknown":
            if not document_review.has_closed_classification_outcome(
                connection, document.id_document,
            ):
                document_review.create_classification_required_issue(
                    connection, case_id, document.id_document,
                    message="Confirma si la fuente es una factura, lectura, propietarios u otro documento.",
                )
            continue
        else:
            continue

        document_review.create_missing_field_issues(
            connection, case_id, document.id_document, required,
        )
        fields_to_validate = set(required)
        if document.document_kind == "owners":
            fields_to_validate.add("propietarios")
        elif document.document_kind == "reading":
            fields_to_validate.add("vecinos")
        for field_name in fields_to_validate:
            value = values.get(field_name)
            if not value:
                continue
            message = _invalid_candidate_message(field_name, value)
            if message:
                document_review.create_invalid_field_issue(
                    connection, case_id, document.id_document,
                    field_name=field_name, detected_value=value,
                    message=message,
                )
    return _open_issue_count(connection, case_id) - created_before


def _open_issue_count(connection: sqlite3.Connection, case_id: int) -> int:
    return connection.execute(
        """SELECT COUNT(*) FROM review_issues
           WHERE id_case = ? AND status = 'open'""",
        (case_id,),
    ).fetchone()[0]


def count_case_documents(connection: sqlite3.Connection, case_id: int) -> int:
    return connection.execute(
        "SELECT COUNT(*) FROM source_documents WHERE id_case = ?",
        (case_id,),
    ).fetchone()[0]


def assert_case_belongs_to_community(
    connection: sqlite3.Connection,
    case_id: int,
    community_id: int,
) -> RegularizationCase:
    case = expedient_service.get_case(connection, case_id)
    if case.community_id != community_id:
        raise LookupError("El expediente seleccionado pertenece a otra comunidad")
    return case


def apply_confirmed_source(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
) -> SourceDocument:
    """Copia exclusivamente las extracciones confirmadas a las tablas canónicas.

    La fuente sólo pasa a ``validated`` después de insertar sus datos canónicos
    y de registrar su identidad para que los reintentos sean idempotentes.
    """
    with _transaction(connection):
        document = _source_document(connection, document_id)
        if document.id_case != case_id:
            raise LookupError("El documento no pertenece al expediente")

        row = connection.execute(
            'SELECT eligibility_reason FROM source_documents WHERE id_document=?', (document_id,),
        ).fetchone()
        if row and row[0] == 'mixed_energy_split':
            return document
        if row and row[0] == 'mixed_energy_supply':
            from document_classifier import MIXED_ENERGY_MESSAGE
            raise ValueError(MIXED_ENERGY_MESSAGE)

        case = expedient_service.get_case(connection, case_id)
        period_id = expedient_service.link_case_to_period(connection, case_id)
        values = _confirmed_candidate_values(connection, document_id)
        marker_name = f"source_document:{document_id}"
        already_applied = connection.execute(
            "SELECT id_factura FROM archivos_procesados WHERE nombre_archivo=?",
            (marker_name,),
        ).fetchone()

        canonical_invoice_id = None
        if document.document_kind == "invoice":
            canonical_invoice_id = _apply_confirmed_invoice(
                connection, case, period_id, document, values, already_applied,
            )
        elif document.document_kind == "reading":
            _apply_confirmed_readings(
                connection, case, period_id, document, values, already_applied,
            )
        elif document.document_kind == "owners":
            _apply_confirmed_owners(connection, case, document, values)
        else:
            raise ValueError("Sólo se pueden aplicar facturas, lecturas o propietarios confirmados")

        has_open_issues = _has_open_document_issues(connection, document_id)
        if already_applied is None and (
            (document.document_kind == "invoice" and canonical_invoice_id is not None)
            or (document.document_kind in ("reading", "owners") and not has_open_issues)
        ):
            gestor_bd.marcar_archivo_procesado(
                connection,
                marker_name,
                hash_md5=document.sha256,
                id_factura=canonical_invoice_id,
                notas=f"Fuente confirmada del expediente {case_id}",
                commit=False,
            )
        if has_open_issues:
            return _source_document(connection, document_id)

        connection.execute(
            "UPDATE source_documents SET status='validated' WHERE id_document=?",
            (document_id,),
        )
        return _source_document(connection, document_id)


def confirm_source_candidates(connection: sqlite3.Connection, case_id: int,
                              document_id: int, *, confirmed_by: str) -> SourceDocument:
    """Explicit user confirmation of the displayed candidates and canonical application."""
    if not confirmed_by.strip():
        raise ValueError("La persona que confirma la fuente es obligatoria")
    with _transaction(connection):
        document = _source_document(connection, document_id)
        if document.id_case != case_id:
            raise LookupError("El documento no pertenece al expediente")
        eligibility = connection.execute('SELECT eligibility_reason FROM source_documents WHERE id_document=?', (document_id,)).fetchone()
        if eligibility[0] == 'mixed_energy_split':
            return document
        if _has_open_document_issues(connection, document_id):
            raise ValueError("Resuelve las incidencias de la fuente antes de confirmarla")
        connection.execute("""UPDATE extraction_candidates SET validation_status='validated'
            WHERE id_document=? AND validation_status='candidate'
              AND value IS NOT NULL AND trim(value)<>''""", (document_id,))
        if document.document_kind == "invoice":
            _required_confirmed(_confirmed_candidate_values(connection, document_id),
                                *_required_invoice_values(connection, document_id))
        result = apply_confirmed_source(connection, case_id, document_id)
        if (document.document_kind == "reading" and result.status == "validated"
                and confirmed_by.strip() != "deteccion_automatica"):
            from reading_formats import learn_document_format
            learn_document_format(connection, document_id, confirmed_by.strip())
        if document.document_kind == "invoice" and result.status == "validated":
            case = expedient_service.get_case(connection, case_id)
            values = _with_invoice_aliases(
                connection, document, _confirmed_candidate_values(connection, document_id),
            )
            marker = connection.execute(
                "SELECT id_factura FROM archivos_procesados WHERE nombre_archivo=?",
                (f"source_document:{document_id}",),
            ).fetchone()
            if marker is not None and marker["id_factura"] is not None:
                learn_supply_point(
                    connection, values.get("cups_o_referencia", ""), case.community_id,
                    values["tipo_suministro"], document_id=document_id,
                    invoice_id=marker["id_factura"], current_source=document.original_name,
                )
        connection.execute("""UPDATE source_documents SET confirmed_by=?,confirmed_at=datetime('now')
            WHERE id_document=?""", (confirmed_by.strip(), document_id))
        return result


def _apply_confirmed_owners(
    connection: sqlite3.Connection,
    case: RegularizationCase,
    document: SourceDocument,
    values: Mapping[str, str],
) -> None:
    _required_confirmed(values, "propietarios")
    rows = json.loads(values["propietarios"])
    if not isinstance(rows, list) or not rows:
        raise ValueError("La fuente debe contener propietarios confirmados")
    coefficient_conflicts: list[dict[str, object]] = []
    for row in rows:
        if not isinstance(row, dict) or not row.get("codigo_vivienda") or not row.get("nombre_propietario"):
            raise ValueError("Cada propietario necesita vivienda y nombre")
        fields = {key: row[key] for key in ("nombre_propietario", "coeficiente", "email") if key in row}
        if "coeficiente" in fields:
            coefficient = _confirmed_number({"coeficiente": str(fields["coeficiente"])}, "coeficiente")
            if coefficient is None or coefficient < 0:
                raise ValueError("El coeficiente debe ser un número no negativo")
            fields["coeficiente"] = coefficient
        # El mismo piso llega de fuentes distintas ('MP-1ºA' y 'MP-1ºA    ');
        # sin normalizar, la búsqueda falla y se inserta una segunda fila que
        # duplica el coeficiente y parte las lecturas en dos.
        codigo = gestor_bd.normalizar_codigo_vivienda(row["codigo_vivienda"])
        owner = connection.execute(
            """SELECT id_propietario,coeficiente FROM propietarios
               WHERE id_comunidad=? AND codigo_vivienda=?""",
            (case.community_id, codigo),
        ).fetchone()
        if owner:
            incoming = fields.get("coeficiente")
            current = owner["coeficiente"]
            if (
                incoming is not None and current is not None
                and abs(float(incoming) - float(current)) > 0.0001
            ):
                coefficient_conflicts.append({
                    "vivienda": codigo,
                    "guardado": float(current),
                    "detectado": float(incoming),
                })
                # La participación registral sólo cambia mediante una
                # corrección explícita. El resto de datos de la fuente sí se
                # puede actualizar sin perder la discrepancia.
                fields.pop("coeficiente", None)
            assignments = ','.join(f'{key}=?' for key in fields)
            connection.execute(f"UPDATE propietarios SET {assignments} WHERE id_propietario=?",
                               (*fields.values(), owner[0]))
        else:
            fields["tipo_unidad"] = gestor_bd.clasificar_tipo_unidad(codigo)
            columns = ','.join(fields)
            placeholders = ','.join('?' for _ in fields)
            connection.execute(f"INSERT INTO propietarios(id_comunidad,codigo_vivienda,{columns}) VALUES (?,?,{placeholders})",
                               (case.community_id, codigo, *fields.values()))
    if coefficient_conflicts:
        document_review.create_review_issue(
            connection, case.id_case, document.id_document,
            code="OWNER_COEFFICIENT_CONFLICT", field_name="coeficientes",
            detected_value=json.dumps(coefficient_conflicts, ensure_ascii=False),
            message=(
                f"{len(coefficient_conflicts)} participación(es) difieren de los valores "
                "registrales guardados. Se han conservado los valores existentes; "
                "revise el listado y confirme sólo si realmente han cambiado."
            ),
        )


def _confirmed_candidate_values(
    connection: sqlite3.Connection, document_id: int,
) -> dict[str, str]:
    rows = connection.execute(
        """SELECT field_name,value FROM extraction_candidates
           WHERE id_document=? AND validation_status='validated'
             AND value IS NOT NULL AND trim(value)<>''""",
        (document_id,),
    ).fetchall()
    return {row["field_name"]: row["value"] for row in rows}


def _required_confirmed(values: Mapping[str, str], *fields: str) -> None:
    missing = [field for field in fields if field not in values]
    if missing:
        raise ValueError(
            "Faltan valores confirmados requeridos: " + ", ".join(missing)
        )


def _confirmed_number(values: Mapping[str, str], field: str) -> float | None:
    value = values.get(field)
    if value is None:
        return None
    try:
        number = Decimal(value.replace(",", "."))
    except (AttributeError, InvalidOperation):
        raise ValueError(f"El valor confirmado de {field} debe ser numérico") from None
    if not number.is_finite():
        raise ValueError(f"El valor confirmado de {field} debe ser finito")
    return float(number)


@functools.lru_cache(maxsize=4)
def _provider_names(catalog_path: str) -> dict[str, str]:
    from provider_registry import load_provider_registry
    try:
        return {key: profile.display_name for key, profile in load_provider_registry(catalog_path).items()}
    except (OSError, ValueError):
        return {}


def _with_invoice_aliases(
    connection: sqlite3.Connection, document: SourceDocument, values: Mapping[str, str],
) -> dict[str, str]:
    """Traduce los nombres de los extractores a las columnas de ``facturas``.

    Los extractores entregan ``cups``, ``consumo_kwh`` y ``consumo_m3``; la
    factura canónica guarda ``cups_o_referencia``, ``consumo_total`` y
    ``unidad_consumo``. Sin esta traducción el punto de suministro y el
    consumo nunca llegaban a la factura, y la coherencia y la comparación con
    el ejercicio anterior no podían identificar ni comparar suministros. Un
    valor confirmado con el nombre canónico siempre prevalece.
    """
    result = dict(values)
    if not result.get("cups_o_referencia") and result.get("cups"):
        result["cups_o_referencia"] = "".join(str(result["cups"]).upper().split())
    if not result.get("consumo_total"):
        water = str(result.get("tipo_suministro") or "").upper() == "AGUA"
        order = (("consumo_m3", "m3"), ("consumo_kwh", "kWh")) if water else (
            ("consumo_kwh", "kWh"), ("consumo_m3", "m3"))
        for field, unit in order:
            if result.get(field):
                result["consumo_total"] = result[field]
                result.setdefault("unidad_consumo", unit)
                break
    if not result.get("proveedor"):
        row = connection.execute(
            "SELECT provider_key FROM source_documents WHERE id_document=?",
            (document.id_document,),
        ).fetchone()
        key = row["provider_key"] if row is not None else None
        if key:
            catalog = ApplicationPaths.resolve().home / "config" / "proveedores.json"
            result["proveedor"] = _provider_names(str(catalog)).get(key, key)
        elif manual := _manual_provider(connection, document.id_document):
            result["proveedor"] = manual
    return result


def _apply_confirmed_invoice(
    connection: sqlite3.Connection,
    case: RegularizationCase,
    period_id: int,
    document: SourceDocument,
    values: Mapping[str, str],
    already_applied: sqlite3.Row | None,
) -> int | None:
    _required_confirmed(values, *_required_invoice_values(connection, document.id_document))
    values = _with_invoice_aliases(connection, document, values)
    assert_supply_point_compatible(
        connection, values.get("cups_o_referencia", ""), case.community_id,
        values["tipo_suministro"], current_source=document.original_name,
        document_id=document.id_document,
    )
    numeric_fields = (
        "consumo_total", "termino_fijo", "termino_variable", "impuestos", "iva",
    )
    invoice = {
        "id_comunidad": case.community_id,
        "id_periodo": period_id,
        "tipo_suministro": values["tipo_suministro"].strip().upper(),
        "importe_total": _confirmed_number(values, "importe_total"),
        "archivo_origen": str(document.archived_path),
    }
    for field in (
        "proveedor", "cups_o_referencia", "num_factura", "fecha_factura",
        "fecha_inicio", "fecha_fin", "unidad_consumo",
    ):
        if field in values:
            invoice[field] = values[field]
    for field in numeric_fields:
        if field in values:
            invoice[field] = _confirmed_number(values, field)

    volume = (_confirmed_number(values, "consumo_m3")
              if invoice["tipo_suministro"] == "GAS" and str(invoice.get("unidad_consumo")).lower() == "kwh"
              else None)
    invoice_id = already_applied["id_factura"] if already_applied is not None else None
    existing = None
    if invoice_id is None and invoice.get("num_factura") and invoice.get("proveedor") and not invoice.get("cups_o_referencia"):
        # SQLite permite varias filas con NULL en una clave única.
        existing = connection.execute(
            """SELECT * FROM facturas WHERE id_comunidad=? AND num_factura=?
               AND proveedor=? COLLATE NOCASE AND tipo_suministro=?
               AND COALESCE(cups_o_referencia,'')='' ORDER BY id_factura LIMIT 1""",
            (case.community_id, invoice["num_factura"], invoice["proveedor"], invoice["tipo_suministro"]),
        ).fetchone()
    if invoice_id is not None:
        if volume is None:
            old = connection.execute("""SELECT f.consumo_total FROM facturas f JOIN invoice_components c
                ON c.id_factura=f.id_factura WHERE f.id_factura=? AND c.component_key='consumo_m3'""",
                (invoice_id,)).fetchone()
            if old and (invoice["tipo_suministro"] != "GAS" or old[0] != invoice.get("consumo_total")
                        or str(invoice.get("unidad_consumo")).lower() != "kwh"):
                document_review.create_review_issue(
                    connection, case.id_case, document.id_document, code="INVOICE_CONFLICT",
                    field_name="consumo_m3", message="El consumo ha cambiado. Confirma los m³ de gas asociados.")
                return None
        _update_confirmed_invoice(connection, invoice_id, invoice)
    elif existing is None:
        invoice_id = gestor_bd.insertar_factura(
            connection, invoice, commit=False, preserve_missing_as_null=True,
        )
    if invoice_id is None:
        existing = existing or connection.execute(
            """SELECT * FROM facturas
               WHERE id_comunidad=? AND num_factura IS ? AND cups_o_referencia IS ?""",
            (case.community_id, invoice.get("num_factura"), invoice.get("cups_o_referencia")),
        ).fetchone()
        if existing is None:
            raise ValueError("No se ha podido identificar la factura canónica")
        if existing["id_periodo"] not in (None, period_id):
            document_review.create_review_issue(
                connection, case.id_case, document.id_document,
                code="INVOICE_PERIOD_CONFLICT", field_name="id_periodo",
                message="La factura canónica ya pertenece a otro período",
                detected_value=str(existing["id_periodo"]),
            )
            return None
        # No mezclar los componentes del segundo PDF con la lectura del primero.
        for field in ("tipo_suministro", "importe_total", "consumo_total", "unidad_consumo",
                      "fecha_inicio", "fecha_fin", "fecha_factura", "proveedor",
                      "termino_fijo", "termino_variable", "impuestos", "iva"):
            old, new = existing[field], invoice.get(field)
            if old == new or (existing["id_periodo"] is None and old in (None, "", 0) and field != "importe_total"):
                continue
            if field in ("proveedor", "unidad_consumo") and str(old or "").strip().casefold() == str(new or "").strip().casefold():
                continue
            document_review.create_review_issue(
                connection, case.id_case, document.id_document,
                code="INVOICE_CONFLICT", field_name=field,
                message=f"Factura {invoice['num_factura']}: {field} guardado {old}, nuevo {new}. "
                        "Revisa las dos versiones antes de exportar.",
                detected_value=str(new) if new is not None else None,
            )
            return None
        prior_volume = connection.execute(
            "SELECT amount FROM invoice_components WHERE id_factura=? AND component_key='consumo_m3'",
            (existing["id_factura"],)).fetchone()
        if volume is not None and prior_volume and prior_volume[0] != volume:
            document_review.create_review_issue(
                connection, case.id_case, document.id_document, code="INVOICE_CONFLICT",
                field_name="consumo_m3", detected_value=str(volume),
                message=f"Volumen de gas guardado {prior_volume[0]} m³, nuevo {volume} m³. Revisa las versiones.")
            return None
        if existing["id_periodo"] is None:
            _update_confirmed_invoice(connection, existing["id_factura"], invoice)
        invoice_id = existing["id_factura"]

    for component_key, candidate_name in (
        ("fixed", "termino_fijo"),
        ("variable", "termino_variable"),
        ("total", "importe_total"),
    ):
        amount = _confirmed_number(values, candidate_name)
        if amount is None:
            continue
        connection.execute(
            """INSERT INTO invoice_components
               (id_factura,component_key,amount,unit)
               VALUES (?, ?, ?, 'EUR')
               ON CONFLICT(id_factura,component_key) DO UPDATE SET
                   amount=excluded.amount,unit=excluded.unit""",
            (invoice_id, component_key, amount),
        )
    if volume is not None:
        connection.execute("""INSERT INTO invoice_components(id_factura,component_key,amount,unit)
            VALUES (?,'consumo_m3',?,'m3') ON CONFLICT(id_factura,component_key)
            DO UPDATE SET amount=excluded.amount,unit=excluded.unit""", (invoice_id, volume))
    return invoice_id


def _update_confirmed_invoice(
    connection: sqlite3.Connection, invoice_id: int, values: Mapping[str, object],
) -> None:
    """Actualiza sólo los campos confirmados de la misma factura canónica."""
    updates = {
        "id_periodo": values["id_periodo"],
        "tipo_suministro": values["tipo_suministro"],
        "importe_total": values["importe_total"],
        "archivo_origen": values["archivo_origen"],
    }
    for field in (
        "proveedor", "cups_o_referencia", "num_factura", "fecha_factura",
        "fecha_inicio", "fecha_fin", "unidad_consumo", "consumo_total",
        "termino_fijo", "termino_variable", "impuestos", "iva",
    ):
        if field in values:
            updates[field] = values[field]
    assignments = ", ".join(f"{field}=?" for field in updates)
    connection.execute(
        f"UPDATE facturas SET {assignments} WHERE id_factura=?",
        (*updates.values(), invoice_id),
    )


def _apply_confirmed_readings(
    connection: sqlite3.Connection,
    case: RegularizationCase,
    period_id: int,
    document: SourceDocument,
    values: Mapping[str, str],
    already_applied: sqlite3.Row | None,
) -> None:
    _required_confirmed(values, "vecinos")
    try:
        readings = json.loads(values["vecinos"])
    except json.JSONDecodeError:
        raise ValueError("Las lecturas confirmadas no tienen un formato válido") from None
    if not isinstance(readings, list) or not readings:
        raise ValueError("Las lecturas confirmadas deben ser una lista no vacía")
    # Older spreadsheets carry month labels but no exact dates or service.
    # Only explicitly reviewed source fields may fill these missing row values.
    for reading in readings:
        if isinstance(reading, dict):
            for key, field in (("tipo", "tipo"), ("fecha_ant", "fecha_inicio"), ("fecha_act", "fecha_fin")):
                if not reading.get(key) and field in values:
                    reading[key] = values[field]
    apply_confirmed_readings(
        connection,
        case_id=case.id_case,
        document_id=document.id_document,
        community_id=case.community_id,
        period_id=period_id,
        source_path=str(document.archived_path),
        readings=readings,
    )


def _has_open_document_issues(connection: sqlite3.Connection, document_id: int) -> bool:
    return connection.execute(
        "SELECT 1 FROM review_issues WHERE id_document=? AND status='open'",
        (document_id,),
    ).fetchone() is not None


def add_document_to_case(
    connection: sqlite3.Connection,
    case_id: int,
    *,
    source_path: str | Path,
    archive_root: str | Path,
    document_kind: str,
    candidates: Mapping[str, str | None],
    required_fields: Collection[str],
) -> IngestionResult:
    normalized_kind = document_kind.strip()
    if not normalized_kind:
        raise ValueError("El tipo de documento es obligatorio")

    normalized_candidates = {key.strip(): value for key, value in candidates.items()}
    normalized_required = tuple(field.strip() for field in required_fields)
    if any(not field for field in normalized_required):
        raise ValueError("Los nombres de campos requeridos no pueden estar vacíos")

    document, created = expedient_service.register_source_document(
        connection,
        case_id,
        source_path=source_path,
        archive_root=archive_root,
        document_kind=normalized_kind,
    )
    if created:
        document_review.record_candidates(
            connection,
            document.id_document,
            normalized_candidates,
            source="ingestion",
        )
    else:
        document_review.record_candidates_if_missing(
            connection,
            document.id_document,
            normalized_candidates,
            source="ingestion",
        )
    document_review.create_missing_field_issues(
        connection,
        case_id,
        document.id_document,
        normalized_required,
    )
    return IngestionResult(document, created, _open_issue_count(connection, case_id))


def add_analysed_document_to_case(
    connection: sqlite3.Connection,
    case_id: int,
    *,
    source_path: str | Path,
    archive_root: str | Path,
    analysis: SourceAnalysis,
    manual_routing=None,
) -> IngestionResult:
    """Registra una fuente y conserva el resultado de su clasificación."""
    analysis = _normalised_analysis(analysis)
    document, created = expedient_service.register_source_document(
        connection,
        case_id,
        source_path=source_path,
        archive_root=archive_root,
        document_kind=analysis.kind.strip(),
    )
    _persist_analysis(
        connection, case_id, document, analysis, reanalysis=not created,
    )
    already_reviewed = connection.execute(
        """SELECT 1 FROM review_issues WHERE id_document=?
           AND code='manual_community_assignment' AND status='resolved' LIMIT 1""",
        (document.id_document,),
    ).fetchone() is not None
    if manual_routing is not None and not already_reviewed:
        explanation = manual_routing.justification.strip() or "Comunidad elegida manualmente por el usuario"
        document_review.create_review_issue(
            connection, case_id, document.id_document,
            code="manual_community_assignment", field_name="document.community",
            detected_value=manual_routing.code,
            message=(f"Asignación manual a la comunidad {manual_routing.code}. "
                     f"Evidencia inicial: {manual_routing.identity_reason}. "
                     f"Justificación: {explanation}. Revisa los datos antes de aplicarlos."),
        )
    document = _auto_apply_clean_analysis(connection, case_id, document, analysis)
    return IngestionResult(
        _source_document(connection, document.id_document),
        created,
        _open_issue_count(connection, case_id),
    )


def _case_analyser(
    connection: sqlite3.Connection,
    case_id: int,
) -> Callable[[Path], SourceAnalysis]:
    row = connection.execute(
        """SELECT comunidades.codigo FROM regularization_cases
           JOIN comunidades ON comunidades.id_comunidad = regularization_cases.id_comunidad
           WHERE regularization_cases.id_case = ?""",
        (case_id,),
    ).fetchone()
    if row is None:
        raise LookupError("El expediente no existe")
    manual_providers = {
        str(Path(item["archived_path"])): str(item["value"])
        for item in connection.execute(
            """SELECT d.archived_path, c.value
                 FROM extraction_candidates c
                 JOIN source_documents d ON d.id_document=c.id_document
                WHERE d.id_case=? AND c.field_name='document.provider'
                  AND c.source='manual' AND c.validation_status='validated'""",
            (case_id,),
        ).fetchall()
    }
    return lambda path: analyse_source(
        path, community_code=row["codigo"], connection=connection,
        forced_provider=manual_providers.get(str(Path(path))),
    )


def reanalyze_case_documents(
    connection: sqlite3.Connection,
    case_id: int,
    *,
    analyser: Callable[[Path], SourceAnalysis] | None = None,
    archive_root: str | Path | None = None,
) -> tuple[IngestionResult, ...]:
    """Actualiza los datos automáticos y recupera rutas archivadas verificables."""
    source_archive_root = (
        Path(archive_root)
        if archive_root is not None
        else ApplicationPaths.resolve().sources
    )
    expedient_service.repair_archived_source_paths(
        connection, archive_root=source_archive_root, case_id=case_id,
    )
    ambiguous_sources = {
        item.document_id: item
        for item in expedient_service.list_archived_path_candidates(
            connection, archive_root=source_archive_root, case_id=case_id,
        )
    }
    active_analyser = analyser or _case_analyser(connection, case_id)
    documents = connection.execute(
        """SELECT id_document, id_case, original_name, archived_path, sha256,
                  document_kind, status
           FROM source_documents WHERE id_case = ? ORDER BY id_document""",
        (case_id,),
    ).fetchall()
    results = []
    for row in documents:
        document = document_from_row(row)
        if not document.archived_path.is_file():
            candidate_set = ambiguous_sources.get(document.id_document)
            document_review.create_archived_source_issue(
                connection,
                case_id,
                document.id_document,
                duplicate_count=(len(candidate_set.candidate_paths) if candidate_set else 0),
            )
            results.append(IngestionResult(
                _source_document(connection, document.id_document),
                False,
                _open_issue_count(connection, case_id),
            ))
            continue
        if document.document_kind == "email":
            # El correo es la evidencia original; se analizan sus documentos
            # adjuntos, no el cuerpo ni las cabeceras como si fueran facturas.
            continue
        _persist_analysis(
            connection,
            case_id,
            document,
            active_analyser(document.archived_path),
            reanalysis=True,
            recover_omitted=True,
        )
        results.append(IngestionResult(
            _source_document(connection, document.id_document),
            False,
            _open_issue_count(connection, case_id),
        ))
    return tuple(results)


_ADVANCED_CASE_STATUSES = frozenset(
    {"ready_for_calculation", "calculated", "reconciled", "deliveries_generated", "closed"}
)


@dataclass(frozen=True)
class SourceReevaluation:
    """Resultado de reevaluar las fuentes de un expediente ya avanzado."""

    results: tuple[IngestionResult, ...]
    changed: bool
    reopened: bool
    previous_status: str


def _sources_fingerprint(connection: sqlite3.Connection, case_id: int) -> tuple:
    """Estado comparable de lo que el análisis puede cambiar (sin marcas de tiempo)."""
    documents = connection.execute(
        """SELECT id_document,document_kind,status,eligibility_status,provider_key
             FROM source_documents WHERE id_case=? ORDER BY id_document""",
        (case_id,),
    ).fetchall()
    candidates = connection.execute(
        """SELECT c.id_document,c.field_name,c.value,c.validation_status
             FROM extraction_candidates c
             JOIN source_documents d ON d.id_document=c.id_document
            WHERE d.id_case=? ORDER BY c.id_document,c.field_name""",
        (case_id,),
    ).fetchall()
    issues = connection.execute(
        """SELECT id_document,code,field_name,detected_value FROM review_issues
            WHERE id_case=? AND status='open' ORDER BY id_document,code,field_name""",
        (case_id,),
    ).fetchall()
    return tuple(tuple(row) for row in documents), tuple(
        tuple(row) for row in candidates
    ), tuple(tuple(row) for row in issues)


def reevaluate_case_sources(
    connection: sqlite3.Connection,
    case_id: int,
    *,
    force_review: bool = False,
    analyser: Callable[[Path], SourceAnalysis] | None = None,
    archive_root: str | Path | None = None,
) -> SourceReevaluation:
    """Reanaliza las fuentes y, si algo cambia, devuelve el expediente a revisión.

    Un Excel, reparto o lote de cartas ya generado deja de ser válido cuando
    sus fuentes cambian. Las ejecuciones anteriores se conservan en el
    historial; sólo la etapa actual retrocede a «En revisión» para que la
    interfaz vuelva a pedir confirmar fuentes y regenerar lo que dependa de
    ellas. Con ``force_review`` se reabre aunque no haya cambios, para que el
    usuario pueda revisar o corregir datos ya confirmados.
    """
    status_row = connection.execute(
        "SELECT estado FROM regularization_cases WHERE id_case=?", (case_id,)
    ).fetchone()
    if status_row is None:
        raise LookupError("El expediente no existe")
    previous_status = str(status_row["estado"])
    before = _sources_fingerprint(connection, case_id)
    results = reanalyze_case_documents(
        connection, case_id, analyser=analyser, archive_root=archive_root,
    )
    changed = before != _sources_fingerprint(connection, case_id)
    reopened = False
    if previous_status in _ADVANCED_CASE_STATUSES and (changed or force_review):
        expedient_service.set_case_status(connection, case_id, "under_review")
        reopened = True
    return SourceReevaluation(results, changed, reopened, previous_status)