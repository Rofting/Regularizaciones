import re
import json
import sqlite3
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from itertools import count
from pathlib import Path
from typing import Collection, Iterator, Mapping

from expedient_models import RegularizationCase, ReviewIssue, review_issue_from_row
from app_paths import ApplicationPaths
from expedient_service import get_case, link_case_to_period, set_case_status


_savepoint_counter = count()
_MISSING_FIELD_CODE = "MISSING_REQUIRED_FIELD"
_COUNTER_RESET_CODE = "COUNTER_RESET"
_READING_ZERO_CODE = "READING_ZERO_REVIEW"
_INVOICE_OUTSIDE_PERIOD_CODE = "INVOICE_OUTSIDE_PERIOD"
OMITTED_BY_USER = "omitted_by_user"
_BOOTSTRAP_MASTER_KIND = "excel_master_bootstrap"
_CLASSIFICATION_REQUIRED_CODE = "DOCUMENT_CLASSIFICATION_REQUIRED"
_ARCHIVED_SOURCE_DUPLICATE_CODE = "ARCHIVED_SOURCE_DUPLICATE"
_ARCHIVED_SOURCE_MISSING_CODE = "ARCHIVED_SOURCE_MISSING"
_AUTOMATIC_REVIEW_CODES = (
    _MISSING_FIELD_CODE,
    _CLASSIFICATION_REQUIRED_CODE,
    _ARCHIVED_SOURCE_DUPLICATE_CODE,
    _ARCHIVED_SOURCE_MISSING_CODE,
    "READING_FORMAT_REVIEW",
)
_VALIDATION_STATUSES = {"candidate", "validated", "rejected"}
_ISSUE_ORIGINS = {"automatic", "manual"}


@contextmanager
def _transaction(connection: sqlite3.Connection) -> Iterator[None]:
    """Aísla cada operación sin confirmar la transacción de quien llama."""
    if connection.in_transaction:
        savepoint = f"document_review_{next(_savepoint_counter)}"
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


def _normalise_value(value: str | None) -> str | None:
    if value is None:
        return None
    normalized = value.strip()
    return normalized or None


_NUMERIC_FIELDS = frozenset({
    "importe_total", "consumo_total", "consumo_kwh", "consumo_m3", "termino_fijo", "termino_variable",
})


def _typed_number(value: str) -> str:
    """Quita los puntos de millares que escribe una persona: «1.245,50» y «1.245»."""
    thousands = "," in value or re.fullmatch(r"[-+]?[1-9]\d{0,2}(?:\.\d{3})+", value)
    return value.replace(".", "") if thousands else value


def _validate_issue_value(field_name: str, value: str) -> str:
    """Reject placeholders before they can become a manual canonical value."""
    suffix = field_name.rsplit(".", 1)[-1] if field_name.count(".") >= 2 else None
    if suffix in {"invoice_date", "start_date", "end_date"}:
        # Celdas del Excel maestro: «GAS.B10.invoice_date».
        field_name = "fecha_factura"
    elif suffix in {"total", "fixed", "variable"}:
        field_name = "importe_total"
    if field_name in {"fecha_inicio", "fecha_fin", "fecha_factura"}:
        for pattern in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                return datetime.strptime(value, pattern).date().isoformat()
            except ValueError:
                continue
        raise ValueError("Introduce una fecha válida (dd/mm/aaaa).")
    if field_name in _NUMERIC_FIELDS:
        try:
            amount = Decimal(value.replace(".", "").replace(",", "."))
        except InvalidOperation:
            raise ValueError("Introduce un importe o consumo numérico válido.") from None
        if not amount.is_finite():
            raise ValueError("Introduce un importe o consumo numérico válido.")
    if field_name == "tipo_suministro" and (not re.search(r"[A-Za-zÁÉÍÓÚáéíóú]", value)):
        raise ValueError("Indica un tipo de suministro válido, por ejemplo GAS, ACS o MANTENIMIENTO.")
    if field_name == "tipo":
        reading_type = value.strip().upper()
        if reading_type not in {"ACS", "CALEFACCION"}:
            raise ValueError("El tipo de lectura debe ser ACS o CALEFACCION.")
        return reading_type
    if field_name == "document_kind" and value.casefold() not in {"invoice", "reading", "owners", "other"}:
        raise ValueError("El tipo de documento debe ser factura, lectura, propietarios u otro.")
    return value


def validate_candidate_value(field_name: str, value: str) -> str:
    """Aplica a una extracción las mismas reglas usadas al resolver incidencias."""
    return _validate_issue_value(field_name, value)


def _confirmed_consumption(value: object) -> Decimal:
    """Valida el consumo confirmado sin convertirlo en una lectura acumulada.

    Cero es válido: un contador sustituido en una vivienda vacía no gastó nada.
    """
    if isinstance(value, bool):
        raise ValueError("El consumo estimado debe ser un número igual a cero o mayor")
    try:
        parsed = Decimal(str(value).strip().replace(",", "."))
    except (InvalidOperation, ValueError):
        raise ValueError("El consumo estimado debe ser un número igual a cero o mayor") from None
    if not parsed.is_finite() or parsed < 0:
        raise ValueError("El consumo estimado debe ser un número igual a cero o mayor")
    return parsed


def _decimal_text(value: Decimal | float | int) -> str:
    rendered = format(Decimal(str(value)), "f")
    return rendered.rstrip("0").rstrip(".") if "." in rendered else rendered


def _issue_reading_dates(
    field_name: str, case_start: str, case_end: str,
) -> tuple[str, str]:
    """Intervalo de lecturas que una incidencia declara en su propio nombre.

    El formato es 'reading.<vivienda>.<servicio>|<inicio>/<fin>'. Sin sufijo se
    usa el intervalo del expediente, que es como se creaban antes.
    """
    _, separador, intervalo = field_name.partition("|")
    if not separador:
        return case_start, case_end
    inicio, barra, fin = intervalo.partition("/")
    if not barra:
        raise LookupError("Falta una fecha en el intervalo del reinicio")
    try:
        dates = [datetime.strptime(day, "%Y-%m-%d").date().isoformat() for day in (inicio, fin)]
    except ValueError:
        raise LookupError("Revisa las fechas del intervalo del reinicio") from None
    if dates != [inicio, fin] or inicio >= fin:
        raise LookupError("El intervalo del reinicio no es válido")
    return inicio, fin



def _counter_reset_target(
    connection: sqlite3.Connection, issue: sqlite3.Row
) -> tuple[sqlite3.Row, sqlite3.Row, sqlite3.Row, sqlite3.Row]:
    """Obtiene la pareja canónica de lecturas que una incidencia puede corregir."""
    if issue["code"] != _COUNTER_RESET_CODE:
        raise LookupError("La incidencia no corresponde a un reinicio de contador")
    field_name = str(issue["field_name"]).partition("|")[0]
    prefix, separator, remainder = field_name.partition("reading.")
    if prefix or not separator:
        raise LookupError("La incidencia no apunta a una lectura de propietario")
    property_code, separator, service = remainder.rpartition(".")
    if not separator or not property_code or service not in {"ACS", "CALEFACCION"}:
        raise LookupError("La incidencia no apunta a una lectura de propietario")
    case = connection.execute(
        """SELECT id_case,id_comunidad,id_periodo,fecha_inicio,fecha_fin
           FROM regularization_cases WHERE id_case=?""",
        (issue["id_case"],),
    ).fetchone()
    if case is None or case["id_periodo"] is None:
        raise LookupError("El expediente no tiene un período de lecturas válido")
    owner = connection.execute(
        """SELECT id_propietario FROM propietarios
           WHERE id_comunidad=? AND codigo_vivienda=?""",
        (case["id_comunidad"], property_code),
    ).fetchone()
    if owner is None:
        raise LookupError("La lectura no pertenece a un propietario del expediente")
    target = connection.execute("""SELECT a.fecha_lectura AS initial_date,b.fecha_lectura AS final_date
        FROM counter_reset_targets t
        JOIN lecturas_vecino a ON a.id_lectura=t.initial_reading_id
        JOIN lecturas_vecino b ON b.id_lectura=t.final_reading_id
        WHERE t.id_issue=? AND a.id_propietario=? AND b.id_propietario=?
          AND a.tipo=? AND b.tipo=?""",
        (issue['id_issue'], owner['id_propietario'], owner['id_propietario'], service, service)).fetchone()
    if target is None and connection.execute(
        "SELECT 1 FROM counter_reset_targets WHERE id_issue=?", (issue['id_issue'],)
    ).fetchone():
        raise LookupError("La pareja de lecturas de la incidencia no pertenece al propietario y servicio")
    if target:
        initial_date, final_date = target["initial_date"], target["final_date"]
        if "|" in issue["field_name"] and _issue_reading_dates(
            issue["field_name"], case["fecha_inicio"], case["fecha_fin"]
        ) != (initial_date, final_date):
            raise LookupError("El intervalo del aviso no coincide con las lecturas vinculadas")
    else:
        # La incidencia lleva su propio intervalo en el nombre del campo
        # ('reading.PA2-2ºC.ACS|2025-11-01/2026-01-31'). Usar en su lugar las
        # fechas del expediente apuntaba a otras lecturas, que no bajaban, y
        # la estimación se rechazaba como "ya no es un reinicio pendiente".
        initial_date, final_date = _issue_reading_dates(
            str(issue["field_name"]), case["fecha_inicio"], case["fecha_fin"],
        )
    readings = connection.execute(
        """SELECT id_lectura,fecha_lectura,valor_acumulado,estado,metodo_estimacion,
                  fuente,notas,approved_by,approved_at
           FROM period_readings
           WHERE id_propietario=? AND id_periodo=? AND tipo=?
             AND fecha_lectura IN (?,?)
           ORDER BY fecha_lectura""",
        (
            owner["id_propietario"], case["id_periodo"], service,
            initial_date, final_date,
        ),
    ).fetchall()
    by_date = {row["fecha_lectura"]: row for row in readings}
    initial = by_date.get(initial_date)
    final = by_date.get(final_date)
    if initial is None or final is None:
        raise LookupError("No se encuentran las lecturas inicial y final del período")
    # Lo que define un reinicio pendiente es que la lectura final siga siendo
    # menor que la inicial y que nadie haya aprobado aún una estimación. Exigir
    # además el estado 'contador_averiado' bloqueaba los casos en los que el
    # gestor ya había resuelto a mano un conflicto sobre esa misma lectura, que
    # la dejaba en 'real' sin dejar de ser un reinicio.
    if final["metodo_estimacion"] in {"carry_forward_zero", "carry_forward_decrease"}:
        # El valor provisional conserva el acumulado. La decisión y la auditoría
        # corresponden a la cifra recibida en este documento y en esta fecha.
        original = connection.execute(
            """SELECT DISTINCT observed_value FROM reading_observations
               WHERE id_document=? AND effective_reading_id=? AND fecha_lectura=?
                 AND status='carried_forward' AND observed_value<?""",
            (issue["id_document"], final["id_lectura"], final_date, initial["valor_acumulado"]),
        ).fetchall()
        if len(original) != 1 or final["approved_by"]:
            raise LookupError("No hay una lectura original inequívoca pendiente de aprobación")
        final = dict(final, valor_acumulado=original[0][0])
    if final["valor_acumulado"] >= initial["valor_acumulado"]:
        raise LookupError(
            "La lectura final ya no es menor que la inicial: no hay reinicio que aprobar"
        )
    if final["metodo_estimacion"] == "counter_reset_manual":
        raise LookupError("Este reinicio ya tiene una estimación aprobada")
    return case, owner, initial, final


def _issue_row(connection: sqlite3.Connection, issue_id: int):
    return connection.execute(
        """SELECT issues.id_issue, issues.id_case, issues.id_document,
                  documents.archived_path, issues.code, issues.field_name,
                  issues.detected_value, issues.message, issues.status
           FROM review_issues AS issues
           JOIN source_documents AS documents ON documents.id_document = issues.id_document
           WHERE issues.id_issue = ?""",
        (issue_id,),
    ).fetchone()


def record_candidates(
    connection: sqlite3.Connection,
    document_id: int,
    candidates: Mapping[str, str | None],
    *,
    source: str,
    source_context: str | None = None,
    validation_status: str | None = None,
    preserve_validated: bool = False,
) -> None:
    """Guarda extracciones, sin reemplazar correcciones cuando se solicita."""
    normalized_source = source.strip()
    if not normalized_source:
        raise ValueError("La fuente del candidato es obligatoria")
    if validation_status is not None and validation_status not in _VALIDATION_STATUSES:
        raise ValueError("El estado de validación del candidato no es válido")

    with _transaction(connection):
        for field_name, value in candidates.items():
            normalized_value = _normalise_value(value)
            candidate_status = validation_status or (
                "validated" if normalized_value is not None else "candidate"
            )
            connection.execute(
                """INSERT INTO extraction_candidates
                   (id_document, field_name, value, source, validation_status, source_context)
                   VALUES (?, ?, ?, ?, ?, ?)
                   ON CONFLICT(id_document, field_name) DO UPDATE SET
                       value = excluded.value,
                       source = excluded.source,
                       validation_status = excluded.validation_status,
                       source_context = excluded.source_context
                   WHERE ? = 0
                      OR (extraction_candidates.source <> 'analysis_recovery'
                          AND (extraction_candidates.validation_status NOT IN ('validated', 'rejected')
                               OR extraction_candidates.source NOT LIKE 'manual%'))""",
                (
                    document_id, field_name, normalized_value, normalized_source, candidate_status,
                    source_context, int(preserve_validated),
                ),
            )


def record_candidates_if_missing(
    connection: sqlite3.Connection,
    document_id: int,
    candidates: Mapping[str, str | None],
    *,
    source: str,
) -> None:
    """Completa una ingestión parcial sin alterar valores ya revisados."""
    normalized_source = source.strip()
    if not normalized_source:
        raise ValueError("La fuente del candidato es obligatoria")

    with _transaction(connection):
        for field_name, value in candidates.items():
            normalized_value = _normalise_value(value)
            connection.execute(
                """INSERT INTO extraction_candidates
                   (id_document, field_name, value, source, validation_status)
                   VALUES (?, ?, ?, ?, ?)
                   ON CONFLICT(id_document, field_name) DO NOTHING""",
                (
                    document_id, field_name, normalized_value, normalized_source,
                    "validated" if normalized_value is not None else "candidate",
                ),
            )


def create_missing_field_issues(connection: sqlite3.Connection, case_id: int,
                                document_id: int, required_fields: Collection[str], *,
                                messages: Mapping[str, str] | None = None) -> tuple[ReviewIssue, ...]:
    with _transaction(connection):
        document = connection.execute(
            "SELECT id_case FROM source_documents WHERE id_document = ?", (document_id,)
        ).fetchone()
        if document is None or document["id_case"] != case_id:
            raise LookupError("El documento no pertenece al expediente")

        for field_name in required_fields:
            candidate = connection.execute(
                """SELECT value FROM extraction_candidates
                   WHERE id_document = ? AND field_name = ?
                     AND value IS NOT NULL AND trim(value) <> ''""",
                (document_id, field_name),
            ).fetchone()
            if candidate is None:
                connection.execute(
                    """INSERT INTO review_issues
                       (id_case, id_document, code, field_name, detected_value, message, status, origin)
                       VALUES (?, ?, ?, ?, NULL, ?, 'open', 'automatic')
                       ON CONFLICT(id_document, code, field_name) WHERE status='open' DO NOTHING""",
                    (
                        case_id, document_id, _MISSING_FIELD_CODE, field_name,
                        (messages or {}).get(field_name, f"Falta el campo requerido: {field_name}"),
                    ),
                )

        open_count = connection.execute(
            "SELECT COUNT(*) FROM review_issues WHERE id_document = ? AND status = 'open'",
            (document_id,),
        ).fetchone()[0]
        if open_count:
            connection.execute(
                "UPDATE source_documents SET status = 'under_review' WHERE id_document = ?",
                (document_id,),
            )
            case = get_case(connection, case_id)
            if case.status == "gathering_sources":
                set_case_status(connection, case_id, "under_review")

        rows = connection.execute(
            """SELECT issues.id_issue, issues.id_case, issues.id_document,
                      documents.archived_path, issues.code, issues.field_name,
                      issues.detected_value, issues.message, issues.status
               FROM review_issues AS issues
               JOIN source_documents AS documents ON documents.id_document = issues.id_document
               WHERE issues.id_document = ? AND issues.status = 'open'
               ORDER BY issues.field_name""",
            (document_id,),
        ).fetchall()
    return tuple(review_issue_from_row(row) for row in rows)


def _create_review_issue(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
    *,
    code: str,
    field_name: str,
    message: str,
    detected_value: str | None = None,
    origin: str,
) -> ReviewIssue:
    """Registra de forma idempotente una incidencia con procedencia explícita."""
    normalized_code = code.strip()
    normalized_field = field_name.strip()
    normalized_message = message.strip()
    if not normalized_code or not normalized_field or not normalized_message:
        raise ValueError("Código, campo y mensaje de la incidencia son obligatorios")
    if origin not in _ISSUE_ORIGINS:
        raise ValueError("El origen de la incidencia no es válido")

    with _transaction(connection):
        document = connection.execute(
            "SELECT id_case FROM source_documents WHERE id_document = ?", (document_id,)
        ).fetchone()
        if document is None or document["id_case"] != case_id:
            raise LookupError("El documento no pertenece al expediente")
        connection.execute(
            """INSERT INTO review_issues
               (id_case,id_document,code,field_name,detected_value,message,status,origin)
               VALUES (?,?,?,?,?,?,'open',?)
               ON CONFLICT(id_document,code,field_name) WHERE status='open' DO NOTHING""",
            (
                case_id,
                document_id,
                normalized_code,
                normalized_field,
                _normalise_value(detected_value),
                normalized_message,
                origin,
            ),
        )
        connection.execute(
            "UPDATE source_documents SET status='under_review' WHERE id_document=?",
            (document_id,),
        )
        case = get_case(connection, case_id)
        if case.status == "draft":
            case = set_case_status(connection, case_id, "gathering_sources")
        if case.status == "gathering_sources":
            set_case_status(connection, case_id, "under_review")
        row = connection.execute(
            """SELECT issues.id_issue,issues.id_case,issues.id_document,
                      documents.archived_path,issues.code,issues.field_name,
                      issues.detected_value,issues.message,issues.status
               FROM review_issues AS issues
               JOIN source_documents AS documents
                 ON documents.id_document=issues.id_document
               WHERE issues.id_document=? AND issues.code=?
                 AND issues.field_name=? AND issues.status='open'""",
            (document_id, normalized_code, normalized_field),
        ).fetchone()
    return review_issue_from_row(row)


def create_review_issue(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
    *,
    code: str,
    field_name: str,
    message: str,
    detected_value: str | None = None,
) -> ReviewIssue:
    """Registra una incidencia manual; sólo el análisis crea incidencias automáticas."""
    return _create_review_issue(
        connection,
        case_id,
        document_id,
        code=code,
        field_name=field_name,
        message=message,
        detected_value=detected_value,
        origin="manual",
    )


def create_invalid_field_issue(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
    *,
    field_name: str,
    message: str,
    detected_value: str | None = None,
) -> ReviewIssue:
    """Materializa como automática una extracción presente pero no utilizable."""
    return _create_review_issue(
        connection,
        case_id,
        document_id,
        code=_MISSING_FIELD_CODE,
        field_name=field_name,
        message=message,
        detected_value=detected_value,
        origin="automatic",
    )


def create_reading_format_issue(connection, case_id, document_id, *, message, detected_value):
    """Conserva el motivo de un formato nuevo o unas lecturas incoherentes."""
    return _create_review_issue(
        connection, case_id, document_id, code="READING_FORMAT_REVIEW",
        field_name="reading.format_review", message=message,
        detected_value=detected_value, origin="automatic",
    )


def record_automatic_candidate_recovery(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
    *,
    field_name: str,
    original_value: str | None,
    corrected_value: str,
    reason: str,
) -> int:
    """Sustituye un valor confirmado pero inválido dejando trazabilidad completa.

    Se usa únicamente cuando un nuevo análisis de confianza alta ofrece un
    valor semánticamente válido. La incidencia nace ya resuelta porque no hay
    una decisión humana pendiente, pero la corrección queda en el mismo
    historial inmutable que las correcciones manuales.
    """
    normalized_field = field_name.strip()
    normalized_reason = reason.strip()
    normalized_value = _normalise_value(corrected_value)
    if not normalized_field or not normalized_reason or normalized_value is None:
        raise ValueError("Campo, valor y motivo de recuperación son obligatorios")
    normalized_value = _validate_issue_value(normalized_field, normalized_value)

    with _transaction(connection):
        document = connection.execute(
            "SELECT id_case FROM source_documents WHERE id_document=?",
            (document_id,),
        ).fetchone()
        if document is None or document["id_case"] != case_id:
            raise LookupError("El documento no pertenece al expediente")
        cursor = connection.execute(
            """INSERT INTO review_issues
               (id_case,id_document,code,field_name,detected_value,message,
                status,origin,resolved_at)
               VALUES (?,?,?,?,?,?,'resolved','automatic',datetime('now'))""",
            (
                case_id,
                document_id,
                "AUTOMATIC_ANALYSIS_RECOVERY",
                normalized_field,
                _normalise_value(original_value),
                normalized_reason,
            ),
        )
        issue_id = int(cursor.lastrowid)
        connection.execute(
            """INSERT INTO manual_corrections
               (id_issue,original_value,corrected_value,reason,resolved_by)
               VALUES (?,?,?,?,?)""",
            (
                issue_id,
                _normalise_value(original_value),
                normalized_value,
                normalized_reason,
                "deteccion_automatica",
            ),
        )
        connection.execute(
            """INSERT INTO extraction_candidates
               (id_document,field_name,value,source,validation_status)
               VALUES (?,?,?,'analysis_recovery','candidate')
               ON CONFLICT(id_document,field_name) DO UPDATE SET
                   value=excluded.value,
                   source=excluded.source,
                   validation_status=excluded.validation_status""",
            (document_id, normalized_field, normalized_value),
        )
    return issue_id


def create_classification_required_issue(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
    *,
    message: str,
) -> ReviewIssue:
    """Crea la única incidencia abierta necesaria para una fuente desconocida."""
    return _create_review_issue(
        connection,
        case_id,
        document_id,
        code=_CLASSIFICATION_REQUIRED_CODE,
        field_name="document_kind",
        message=message,
        origin="automatic",
    )


def create_archived_source_issue(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
    *,
    duplicate_count: int,
) -> ReviewIssue:
    """Registra una ruta archivada no disponible sin inventar una copia válida."""
    if duplicate_count > 1:
        code = _ARCHIVED_SOURCE_DUPLICATE_CODE
        message = (
            f"Hay {duplicate_count} copias verificadas con la misma huella. "
            "Elige la copia correcta antes de reanalizar esta fuente."
        )
    else:
        code = _ARCHIVED_SOURCE_MISSING_CODE
        message = (
            "No se localiza la copia archivada con la misma huella. "
            "Vuelve a añadir el archivo original para poder analizarlo."
        )
    return _create_review_issue(
        connection,
        case_id,
        document_id,
        code=code,
        field_name="archived_path",
        message=message,
        origin="automatic",
    )


def resolved_classification_kind(
    connection: sqlite3.Connection, document_id: int
) -> str | None:
    """Devuelve una clasificación confirmada manualmente, si existe."""
    row = connection.execute(
        """SELECT candidates.value FROM review_issues AS issues
           JOIN extraction_candidates AS candidates
             ON candidates.id_document = issues.id_document
            AND candidates.field_name = issues.field_name
           WHERE issues.id_document = ?
             AND issues.code = ? AND issues.field_name = 'document_kind'
             AND issues.status = 'resolved'
             AND candidates.source = 'manual'
             AND candidates.validation_status = 'validated'
             AND candidates.value IS NOT NULL AND trim(candidates.value) <> ''""",
        (document_id, _CLASSIFICATION_REQUIRED_CODE),
    ).fetchone()
    return row["value"] if row is not None else None


def has_closed_classification_outcome(
    connection: sqlite3.Connection, document_id: int
) -> bool:
    """Una decisión cerrada no debe convertirse de nuevo en un bloqueo automático."""
    return connection.execute(
        """SELECT 1 FROM review_issues
           WHERE id_document = ? AND code = ? AND field_name = 'document_kind'
             AND status IN ('resolved', 'dismissed')""",
        (document_id, _CLASSIFICATION_REQUIRED_CODE),
    ).fetchone() is not None


def clear_open_automatic_issues(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
) -> None:
    """Elimina sólo incidencias abiertas que el análisis puede regenerar."""
    with _transaction(connection):
        document = connection.execute(
            "SELECT id_case FROM source_documents WHERE id_document = ?", (document_id,)
        ).fetchone()
        if document is None or document["id_case"] != case_id:
            raise LookupError("El documento no pertenece al expediente")
        placeholders = ", ".join("?" for _ in _AUTOMATIC_REVIEW_CODES)
        connection.execute(
            f"""DELETE FROM review_issues
                WHERE id_case = ? AND id_document = ? AND status = 'open'
                  AND origin = 'automatic' AND code IN ({placeholders})""",
            (case_id, document_id, *_AUTOMATIC_REVIEW_CODES),
        )


def resolve_archived_source_issue(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
) -> int:
    """Cierra las incidencias de archivo al recuperar una ruta verificada."""
    with _transaction(connection):
        document = connection.execute(
            "SELECT id_case FROM source_documents WHERE id_document = ?", (document_id,)
        ).fetchone()
        if document is None or document["id_case"] != case_id:
            raise LookupError("El documento no pertenece al expediente")
        result = connection.execute(
            """UPDATE review_issues SET status='resolved',resolved_at=datetime('now')
               WHERE id_case=? AND id_document=? AND status='open' AND origin='automatic'
                 AND code IN (?, ?)""",
            (
                case_id,
                document_id,
                _ARCHIVED_SOURCE_DUPLICATE_CODE,
                _ARCHIVED_SOURCE_MISSING_CODE,
            ),
        )
    return result.rowcount


def list_open_issues(connection: sqlite3.Connection, case_id: int) -> tuple[ReviewIssue, ...]:
    rows = connection.execute(
        """SELECT issues.id_issue, issues.id_case, issues.id_document,
                  documents.archived_path, issues.code, issues.field_name,
                  issues.detected_value, issues.message, issues.status
           FROM review_issues AS issues
           JOIN source_documents AS documents ON documents.id_document = issues.id_document
           WHERE issues.id_case = ? AND issues.status = 'open'
           ORDER BY issues.id_issue""",
        (case_id,),
    ).fetchall()
    return tuple(review_issue_from_row(row) for row in rows)


def _normalise_reading_property(value: str) -> str:
    return re.sub(r"[\s\.º°]", "", value.upper())


def _resolve_reading_conflict(
    connection: sqlite3.Connection,
    issue: sqlite3.Row,
    value: str,
    *,
    reason: str,
    resolved_by: str,
) -> str:
    """Makes a reviewed reading authoritative before reapplying its source."""
    match = re.fullmatch(r"reading\.(.+)\.(ACS|CALEFACCION)", str(issue["field_name"]))
    if match is None:
        raise LookupError("La incidencia de lectura no identifica una vivienda válida")
    try:
        confirmed_value = Decimal(value.replace(",", "."))
    except InvalidOperation:
        raise ValueError("Introduce una lectura acumulada numérica válida.") from None
    if not confirmed_value.is_finite() or confirmed_value < 0:
        raise ValueError("Introduce una lectura acumulada numérica válida.")

    property_code, service = match.groups()
    case = get_case(connection, issue["id_case"])
    owners = connection.execute(
        """SELECT DISTINCT owner.id_propietario,owner.codigo_vivienda
           FROM reading_observations AS observation
           JOIN propietarios AS owner ON owner.id_propietario=observation.id_propietario
           WHERE observation.id_document=? AND observation.tipo=?
             AND owner.id_comunidad=?""",
        (issue["id_document"], service, case.community_id),
    ).fetchall()
    owner = next(
        (item for item in owners if _normalise_reading_property(item["codigo_vivienda"])
         == _normalise_reading_property(property_code)),
        None,
    )
    if owner is None:
        raise LookupError("La vivienda de la incidencia no pertenece al expediente")
    observation = connection.execute(
        """SELECT id_observation,fecha_lectura FROM reading_observations
           WHERE id_document=? AND id_propietario=? AND tipo=? AND status='conflict'
           ORDER BY id_observation DESC LIMIT 1""",
        (issue["id_document"], owner["id_propietario"], service),
    ).fetchone()
    if observation is None:
        raise LookupError("No se localiza la lectura en conflicto para corregirla")
    reading = connection.execute(
        """SELECT id_lectura FROM lecturas_vecino
           WHERE id_propietario=? AND tipo=? AND fecha_lectura=?""",
        (owner["id_propietario"], service, observation["fecha_lectura"]),
    ).fetchone()
    if reading is None:
        raise LookupError("No se localiza la lectura canónica en conflicto")

    rows_candidate = connection.execute(
        "SELECT value FROM extraction_candidates WHERE id_document=? AND field_name='vecinos'",
        (issue["id_document"],),
    ).fetchone()
    if rows_candidate is None:
        raise LookupError("La fuente no conserva las filas de lecturas para corregirla")
    try:
        source_rows = json.loads(rows_candidate["value"])
    except (TypeError, json.JSONDecodeError):
        raise LookupError("Las filas de lecturas de la fuente no tienen un formato válido") from None
    if not isinstance(source_rows, list):
        raise LookupError("Las filas de lecturas de la fuente no tienen un formato válido")

    defaults = {
        row["field_name"]: row["value"]
        for row in connection.execute(
            """SELECT field_name,value FROM extraction_candidates
               WHERE id_document=? AND field_name IN ('tipo','fecha_inicio','fecha_fin')""",
            (issue["id_document"],),
        )
    }
    updated = False
    for source_row in source_rows:
        if not isinstance(source_row, dict):
            continue
        if _normalise_reading_property(str(source_row.get("vivienda") or "")) != _normalise_reading_property(property_code):
            continue
        source_service = str(source_row.get("tipo") or defaults.get("tipo") or "").upper()
        if source_service != service:
            continue
        initial_date = str(source_row.get("fecha_ant") or defaults.get("fecha_inicio") or "")
        final_date = str(source_row.get("fecha_act") or defaults.get("fecha_fin") or "")
        if observation["fecha_lectura"] == initial_date:
            source_row["val_ant"] = float(confirmed_value)
        elif observation["fecha_lectura"] == final_date:
            source_row["val_act"] = float(confirmed_value)
        else:
            continue
        updated = True
        break
    if not updated:
        raise LookupError("No se localiza la fila de la lectura en la fuente")

    corrected_text = _decimal_text(confirmed_value)
    connection.execute(
        """UPDATE extraction_candidates
           SET value=?,source='manual',validation_status='validated'
           WHERE id_document=? AND field_name='vecinos'""",
        (json.dumps(source_rows, ensure_ascii=False), issue["id_document"]),
    )
    connection.execute(
        """UPDATE lecturas_vecino
           SET valor_acumulado=?,estado='real',metodo_estimacion='manual_conflict_resolution',
               notas=?,approved_by=?,approved_at=datetime('now')
           WHERE id_lectura=?""",
        (
            corrected_text,
            f"Lectura confirmada manualmente; motivo={reason}",
            resolved_by,
            reading["id_lectura"],
        ),
    )
    connection.execute(
        """UPDATE reading_observations
           SET status='observed',effective_reading_id=?,previous_reading_id=NULL
           WHERE id_observation=?""",
        (reading["id_lectura"], observation["id_observation"]),
    )
    return corrected_text


def resolve_issue(connection: sqlite3.Connection, issue_id: int, *, value: str,
                  reason: str, resolved_by: str = "usuario_local") -> ReviewIssue:
    normalized_value = _normalise_value(value)
    normalized_reason = reason.strip()
    normalized_resolved_by = resolved_by.strip()
    if normalized_value is None:
        raise ValueError("El valor confirmado es obligatorio")
    if not normalized_reason:
        raise ValueError("El motivo de la corrección es obligatorio")
    if not normalized_resolved_by:
        raise ValueError("El responsable de la corrección es obligatorio")

    with _transaction(connection):
        issue = _issue_row(connection, issue_id)
        if issue is None or issue["status"] != "open":
            raise LookupError("Incidencia no encontrada")
        if issue['code'] == 'MULTIPLE_INVOICES' and normalized_value.casefold() != 'other':
            raise ValueError('Separa las facturas y registra cada PDF. Puedes archivar el documento conjunto como Otro.')
        normalized_value = _validate_issue_value(str(issue["field_name"]), normalized_value)
        if issue["field_name"] in _NUMERIC_FIELDS:
            normalized_value = _typed_number(normalized_value)
        if issue['field_name'] == 'document.eligibility' and issue['detected_value'] == 'mixed_energy_supply':
            from document_classifier import MIXED_ENERGY_MESSAGE
            raise ValueError(MIXED_ENERGY_MESSAGE)
        if issue["code"] == "manual_community_assignment":
            destination = connection.execute(
                """SELECT c.codigo FROM regularization_cases r
                   JOIN comunidades c ON c.id_comunidad=r.id_comunidad
                   WHERE r.id_case=?""", (issue["id_case"],),
            ).fetchone()
            if destination is None or normalized_value != str(destination[0]):
                raise ValueError("Confirma el código de la comunidad de este expediente")
        if issue["code"] == _COUNTER_RESET_CODE:
            raise ValueError(
                "Un reinicio de contador sólo se puede cerrar con una estimación aprobada"
            )
        if issue["code"] == _READING_ZERO_CODE:
            # Esta corrección sólo guardaba un candidato de extracción, sin
            # tocar la lectura: el diálogo decía "guardado" y la incidencia
            # reaparecía al reaplicar la fuente. Se cierra por su propio camino.
            raise ValueError(
                "Una lectura a cero se confirma desde «Revisar ceros», que sí "
                "escribe la lectura canónica"
            )
        candidate = connection.execute(
            """SELECT value FROM extraction_candidates
               WHERE id_document = ? AND field_name = ?""",
            (issue["id_document"], issue["field_name"]),
        ).fetchone()
        original_value = candidate["value"] if candidate is not None else None
        if issue["code"] == "READING_CONFLICT":
            normalized_value = _resolve_reading_conflict(
                connection, issue, normalized_value,
                reason=normalized_reason, resolved_by=normalized_resolved_by,
            )
        connection.execute(
            """INSERT INTO manual_corrections
               (id_issue, original_value, corrected_value, reason, resolved_by)
               VALUES (?, ?, ?, ?, ?)""",
            (
                issue_id, original_value, normalized_value, normalized_reason,
                normalized_resolved_by,
            ),
        )
        connection.execute(
            """INSERT INTO extraction_candidates
               (id_document, field_name, value, source, validation_status)
               VALUES (?, ?, ?, 'manual', 'validated')
               ON CONFLICT(id_document, field_name) DO UPDATE SET
                   value = excluded.value,
                   source = excluded.source,
                   validation_status = excluded.validation_status""",
            (issue["id_document"], issue["field_name"], normalized_value),
        )
        if issue["code"] in {"MISSING_READING_RANGE", "MISSING_REQUIRED_FIELD"}:
            _apply_manual_boundary_readings(
                connection, issue, normalized_value,
                reason=normalized_reason, resolved_by=normalized_resolved_by,
            )
        if issue["code"] in {_CLASSIFICATION_REQUIRED_CODE, 'MULTIPLE_INVOICES'}:
            next_status = "not_applicable" if normalized_value == "other" else "under_review"
            connection.execute(
                """UPDATE source_documents
                   SET document_kind=?, status=?, confirmed_by=NULL, confirmed_at=NULL
                   WHERE id_document=?""",
                (normalized_value, next_status, issue["id_document"]),
            )
        connection.execute(
            """UPDATE review_issues SET status = 'resolved', resolved_at = datetime('now')
               WHERE id_issue = ?""",
            (issue_id,),
        )
        resolved = _issue_row(connection, issue_id)
        _reapply_reviewed_document(connection, issue['id_case'], issue['id_document'])
    return review_issue_from_row(resolved)


_MANUAL_READING_FIELD = re.compile(r"^reading\.(?P<code>.+)\.(?P<service>ACS|CALEFACCION)$")


def _apply_manual_boundary_readings(connection, issue, value: str, *, reason: str,
                                    resolved_by: str) -> None:
    """Una lectura que falta en el informe se completa con el valor confirmado.

    Antes la incidencia se cerraba pero no se guardaba ninguna lectura: el
    expediente pasaba a «listo» y el Excel se bloqueaba después con «Faltan
    lecturas». Se guarda como estimación manual aprobada por quien la confirma.
    Si faltan las dos lecturas del período se indican «inicial;final».
    """
    match = _MANUAL_READING_FIELD.match(str(issue["field_name"]))
    if match is None:
        return
    kind = connection.execute(
        "SELECT document_kind FROM source_documents WHERE id_document=?",
        (issue["id_document"],),
    ).fetchone()
    if kind is None or kind["document_kind"] != "meter_readings":
        return
    case = connection.execute(
        """SELECT id_comunidad,id_periodo,fecha_inicio,fecha_fin FROM regularization_cases
           WHERE id_case=?""",
        (issue["id_case"],),
    ).fetchone()
    owner = connection.execute(
        """SELECT id_propietario FROM propietarios
           WHERE id_comunidad=? AND codigo_vivienda=? AND activo=1""",
        (case["id_comunidad"], match["code"]),
    ).fetchone()
    if owner is None or case["id_periodo"] is None:
        return
    service = match["service"]
    missing = [
        boundary for boundary in (case["fecha_inicio"], case["fecha_fin"])
        if connection.execute(
            """SELECT 1 FROM period_readings WHERE id_propietario=? AND tipo=?
               AND fecha_lectura=?""",
            (owner["id_propietario"], service, boundary),
        ).fetchone() is None
    ]
    if not missing:
        return
    parts = [part.strip() for part in re.split(r"[;/]", value) if part.strip()]
    if len(parts) != len(missing):
        raise ValueError(
            "Indica la lectura que falta en m³"
            if len(missing) == 1
            else "Faltan las dos lecturas: indícalas como «inicial;final» en m³"
        )
    numbers = []
    for part in parts:
        try:
            number = Decimal(part.replace(",", "."))
        except InvalidOperation:
            raise ValueError("La lectura debe ser un número en m³") from None
        if not number.is_finite() or number < 0:
            raise ValueError("La lectura debe ser un número en m³")
        numbers.append(float(number))
    for boundary, number in zip(missing, numbers):
        connection.execute(
            """INSERT INTO lecturas_vecino
               (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,
                metodo_estimacion,fuente,notas,approved_by,approved_at)
               VALUES (?,?,?,?,?,'estimado','manual','manual',?,?,datetime('now'))""",
            (owner["id_propietario"], case["id_periodo"], service, boundary, number,
             reason, resolved_by),
        )
    # La otra incidencia de la misma lectura queda resuelta con este dato.
    connection.execute(
        """UPDATE review_issues SET status='resolved',resolved_at=datetime('now')
           WHERE id_document=? AND field_name=? AND status='open' AND id_issue<>?
             AND code IN ('MISSING_READING_RANGE','MISSING_REQUIRED_FIELD')""",
        (issue["id_document"], issue["field_name"], issue["id_issue"]),
    )


def _reapply_reviewed_document(connection, case_id, document_id):
    document = connection.execute(
        "SELECT confirmed_by,document_kind FROM source_documents WHERE id_document=?",
        (document_id,)).fetchone()
    if document["document_kind"] == _BOOTSTRAP_MASTER_KIND:
        _reapply_bootstrap_master(connection, case_id, document_id)
        return
    marker = connection.execute("SELECT 1 FROM archivos_procesados WHERE nombre_archivo=?",
                                (f'source_document:{document_id}',)).fetchone()
    if document['confirmed_by'] or marker:
        from case_ingestion import apply_confirmed_source
        apply_confirmed_source(connection, case_id, document_id)


def _reapply_bootstrap_master(connection, case_id, document_id):
    """Una corrección del maestro histórico se incorpora a sus facturas en el acto."""
    from case_workflow_actions import resolve_case_profile
    from excel_bootstrap_importer import reapply_master_corrections

    case = get_case(connection, case_id)
    profile = resolve_case_profile(
        connection, id_case=case_id, active_community_id=case.community_id,
        project_root=ApplicationPaths.resolve().home,
    )
    reapply_master_corrections(
        connection, id_case=case_id, id_document=document_id, profile=profile,
    )


@dataclass(frozen=True)
class ResetPreview:
    issue_id: int
    case_id: int
    document_id: int
    field: str
    initial_id: int
    final_id: int
    start: str
    end: str
    previous: Decimal
    observed: Decimal

    def estimated_end(self, consumption):
        return self.previous + _confirmed_consumption(consumption)


def _reset_preview(issue, initial, final):
    start, end = initial["fecha_lectura"], final["fecha_lectura"]
    if not start or not end or start >= end:
        raise LookupError("El intervalo del reinicio no es válido")
    return ResetPreview(
        issue["id_issue"], issue["id_case"], issue["id_document"], issue["field_name"],
        initial["id_lectura"], final["id_lectura"], start, end,
        Decimal(str(initial["valor_acumulado"])), Decimal(str(final["valor_acumulado"])),
    )


def counter_reset_preview(connection, issue_id):
    issue = _issue_row(connection, issue_id)
    if issue is None or issue["status"] != "open":
        raise LookupError("El reinicio ya no está pendiente")
    _, _, initial, final = _counter_reset_target(connection, issue)
    return _reset_preview(issue, initial, final)


def _check_reset_preview(expected, issue, initial, final):
    if expected is not None and expected != _reset_preview(issue, initial, final):
        raise LookupError("Las lecturas han cambiado. Vuelve a abrir la incidencia antes de aprobar.")


def _resolve_reset_interval(connection, case, owner, issue, initial, final):
    """Cierra solo avisos de la misma pareja de lecturas, incluso en otras fuentes."""
    field = issue["field_name"].partition("|")[0]
    start, end = initial["fecha_lectura"], final["fecha_lectura"]
    dated = f"{field}|{start}/{end}"
    plain = field if (start, end) == (case["fecha_inicio"], case["fecha_fin"]) else None
    rows = connection.execute(
        """SELECT i.id_issue,i.id_document FROM review_issues i
           LEFT JOIN counter_reset_targets t ON t.id_issue=i.id_issue
           WHERE i.id_case=? AND i.code='COUNTER_RESET' AND i.status='open'
             AND (i.field_name=? OR substr(i.field_name,1,instr(i.field_name,'|')-1)=?)
             AND ((t.initial_reading_id=? AND t.final_reading_id=?)
                  OR (t.id_issue IS NULL AND i.field_name IN (?,?)))""",
        (case["id_case"], field, field, initial["id_lectura"], final["id_lectura"],
         dated, plain),
    ).fetchall()
    if not any(row["id_issue"] == issue["id_issue"] for row in rows):
        raise LookupError("No se puede confirmar el intervalo de la incidencia")
    connection.executemany(
        "UPDATE review_issues SET status='resolved',resolved_at=datetime('now') WHERE id_issue=?",
        [(row["id_issue"],) for row in rows],
    )
    pending = connection.execute(
        """SELECT 1 FROM review_issues i JOIN regularization_cases c ON c.id_case=i.id_case
           WHERE c.id_comunidad=? AND i.code='COUNTER_RESET' AND i.status='open'
             AND (i.field_name=? OR substr(i.field_name,1,instr(i.field_name,'|')-1)=?)
           LIMIT 1""", (case["id_comunidad"], field, field),
    ).fetchone()
    column = "estado_contador_acs" if field.endswith(".ACS") else "estado_contador_cal"
    connection.execute(f"UPDATE propietarios SET {column}=? WHERE id_propietario=?",
                       ("averiado" if pending else "ok", owner["id_propietario"]))
    return {row["id_document"] for row in rows}


def approve_counter_reset_estimate(
    connection: sqlite3.Connection,
    issue_id: int,
    *,
    consumption: object,
    reason: str,
    approved_by: str,
    expected: ResetPreview | None = None,
) -> ReviewIssue:
    """Aprueba una estimación humana para un contador reiniciado.

    ``consumption`` es la variación del período confirmada por el gestor, no
    una lectura nueva. La lectura final guardada se transforma en un valor
    virtual continuo para que el motor de reparto conserve su contrato de
    lectura inicial/final sin utilizar el valor disminuido de origen.
    """
    confirmed_consumption = _confirmed_consumption(consumption)
    normalized_reason = reason.strip()
    normalized_approver = approved_by.strip()
    if not normalized_reason:
        raise ValueError("El motivo de la estimación es obligatorio")
    if not normalized_approver:
        raise ValueError("La persona que aprueba la estimación es obligatoria")

    with _transaction(connection):
        issue = _issue_row(connection, issue_id)
        if issue is None or issue["status"] != "open":
            raise LookupError("Incidencia no encontrada")
        case, owner, initial, final = _counter_reset_target(connection, issue)
        _check_reset_preview(expected, issue, initial, final)
        original_final = Decimal(str(final["valor_acumulado"]))
        corrected_final = Decimal(str(initial["valor_acumulado"])) + confirmed_consumption
        corrected_text = _decimal_text(corrected_final)
        original_text = _decimal_text(original_final)
        notes = (
            f"Estimación manual aprobada tras reinicio; valor original={original_text}; "
            f"consumo confirmado={_decimal_text(confirmed_consumption)}; "
            f"lectura virtual={corrected_text}; motivo={normalized_reason}; "
            f"aprobada por={normalized_approver}"
        )
        if final["notas"]:
            notes = f"{final['notas']} | {notes}"
        connection.execute(
            """INSERT INTO manual_corrections
               (id_issue,original_value,corrected_value,reason,resolved_by)
               VALUES (?,?,?,?,?)""",
            (issue_id, original_text, corrected_text, normalized_reason, normalized_approver),
        )
        connection.execute(
            """INSERT INTO extraction_candidates
               (id_document,field_name,value,source,validation_status)
               VALUES (?, ?, ?, 'manual_counter_reset', 'validated')
               ON CONFLICT(id_document,field_name) DO UPDATE SET
                   value=excluded.value,source=excluded.source,
                   validation_status=excluded.validation_status""",
            (issue["id_document"], issue["field_name"], corrected_text),
        )
        connection.execute(
            """UPDATE lecturas_vecino
               SET valor_acumulado=?,estado='estimado',metodo_estimacion='counter_reset_manual',
                   notas=?,approved_by=?,approved_at=datetime('now')
               WHERE id_lectura=?""",
            (corrected_text, notes, normalized_approver, final["id_lectura"]),
        )
        sources = _resolve_reset_interval(connection, case, owner, issue, initial, final)
        resolved = _issue_row(connection, issue_id)
        for source in sorted(sources):
            _reapply_reviewed_document(connection, issue["id_case"], source)
    return review_issue_from_row(resolved)


def carry_forward_counter_resets_for_source(
    connection: sqlite3.Connection,
    *,
    case_id: int,
    document_id: int,
    reason: str,
    approved_by: str,
    expected: Mapping[int, ResetPreview] | None = None,
) -> int:
    """Aprueba en bloque el criterio temporal para reinicios de una fuente.

    Conserva la última lectura acumulada conocida de cada contador afectado,
    por lo que el consumo provisional del intervalo es cero. Cada corrección
    queda auditada, pero el gestor toma una sola decisión para el documento.
    """
    normalized_reason = reason.strip()
    normalized_approver = approved_by.strip()
    if not normalized_reason:
        raise ValueError("El motivo del criterio temporal es obligatorio")
    if not normalized_approver:
        raise ValueError("La persona que aprueba el criterio temporal es obligatoria")

    with _transaction(connection):
        rows = connection.execute(
            """SELECT id_issue FROM review_issues
               WHERE id_case=? AND id_document=? AND code=? AND status='open'
               ORDER BY id_issue""",
            (case_id, document_id, _COUNTER_RESET_CODE),
        ).fetchall()
        if expected is not None and set(expected) != {row["id_issue"] for row in rows}:
            raise LookupError("El grupo ha cambiado. Vuelve a revisar las lecturas pendientes.")
        if not rows:
            return 0
        sources = set()
        for row in rows:
            issue = _issue_row(connection, row["id_issue"])
            if issue is None:
                raise LookupError("Incidencia de reinicio no encontrada")
            if issue["status"] != "open":
                continue
            case, owner, initial, final = _counter_reset_target(connection, issue)
            if expected is not None:
                _check_reset_preview(expected[issue["id_issue"]], issue, initial, final)
            original_text = _decimal_text(Decimal(str(final["valor_acumulado"])))
            corrected_text = _decimal_text(Decimal(str(initial["valor_acumulado"])))
            notes = (
                f"Lectura previa conservada tras reinicio masivo; valor original={original_text}; "
                f"consumo provisional=0; lectura virtual={corrected_text}; "
                f"motivo={normalized_reason}; aprobada por={normalized_approver}"
            )
            if final["notas"]:
                notes = f"{final['notas']} | {notes}"
            connection.execute(
                """INSERT INTO manual_corrections
                   (id_issue,original_value,corrected_value,reason,resolved_by)
                   VALUES (?,?,?,?,?)""",
                (issue["id_issue"], original_text, corrected_text, normalized_reason, normalized_approver),
            )
            connection.execute(
                """INSERT INTO extraction_candidates
                   (id_document,field_name,value,source,validation_status)
                   VALUES (?, ?, ?, 'manual_counter_reset_carry_forward', 'validated')
                   ON CONFLICT(id_document,field_name) DO UPDATE SET
                       value=excluded.value,source=excluded.source,
                       validation_status=excluded.validation_status""",
                (issue["id_document"], issue["field_name"], corrected_text),
            )
            connection.execute(
                """UPDATE lecturas_vecino
                   SET valor_acumulado=?,estado='estimado',metodo_estimacion='counter_reset_carry_forward',
                       notas=?,approved_by=?,approved_at=datetime('now')
                   WHERE id_lectura=?""",
                (corrected_text, notes, normalized_approver, final["id_lectura"]),
            )
            sources.update(_resolve_reset_interval(connection, case, owner, issue, initial, final))
        for source in sorted(sources):
            _reapply_reviewed_document(connection, case_id, source)
    return len(rows)


def confirm_initial_zero_readings_for_source(
    connection: sqlite3.Connection,
    *,
    case_id: int,
    document_id: int,
    reason: str,
    approved_by: str,
    issue_id: int | None = None,
) -> int:
    """Confirma uno o todos los ceros iniciales de la fuente."""
    normalized_reason = reason.strip()
    normalized_approver = approved_by.strip()
    if not normalized_reason:
        raise ValueError("El motivo para confirmar los ceros iniciales es obligatorio")
    if not normalized_approver:
        raise ValueError("La persona que confirma los ceros iniciales es obligatoria")

    with _transaction(connection):
        case = get_case(connection, case_id)
        period_id = link_case_to_period(connection, case_id)
        document = connection.execute(
            "SELECT id_case,archived_path FROM source_documents WHERE id_document=?",
            (document_id,),
        ).fetchone()
        if document is None or document["id_case"] != case_id:
            raise LookupError("El documento no pertenece al expediente")
        rows = connection.execute(
            """SELECT id_issue,field_name FROM review_issues
               WHERE id_case=? AND id_document=? AND code='READING_ZERO_REVIEW'
                 AND status='open' AND (? IS NULL OR id_issue=?) ORDER BY id_issue""",
            (case_id, document_id, issue_id, issue_id),
        ).fetchall()
        if not rows:
            if issue_id is not None:
                raise LookupError("El cero seleccionado ya no está pendiente en esta fuente")
            return 0

        for issue in rows:
            match = re.fullmatch(r"reading\.(.+)\.(ACS|CALEFACCION)", str(issue["field_name"]))
            if match is None:
                raise LookupError("La incidencia no apunta a una lectura inicial válida")
            property_code, service = match.groups()
            owner = connection.execute(
                "SELECT id_propietario FROM propietarios WHERE id_comunidad=? AND codigo_vivienda=?",
                (case.community_id, property_code),
            ).fetchone()
            if owner is None:
                raise LookupError("La vivienda de la lectura no pertenece al expediente")
            observation = connection.execute(
                """SELECT id_observation,fecha_lectura FROM reading_observations
                   WHERE id_document=? AND id_propietario=? AND tipo=?
                     AND observed_value=0
                   ORDER BY fecha_lectura,id_observation LIMIT 1""",
                (document_id, owner["id_propietario"], service),
            ).fetchone()
            if observation is None:
                raise LookupError("No existe una observación inicial a cero pendiente")
            current = connection.execute(
                """SELECT id_lectura,valor_acumulado,estado,metodo_estimacion,approved_by,approved_at
                   FROM lecturas_vecino
                   WHERE id_propietario=? AND tipo=? AND fecha_lectura=?""",
                (owner["id_propietario"], service, observation["fecha_lectura"]),
            ).fetchone()
            approved_counter_reset = current is not None and (
                current["estado"] == "estimado"
                and current["metodo_estimacion"] == "counter_reset_carry_forward"
                and str(current["approved_by"] or "").strip()
                and str(current["approved_at"] or "").strip()
            )
            # Un cero que el propio sistema ya resolvió arrastrando la lectura
            # anterior no es un valor ajeno con el que chocar: es la respuesta a
            # este mismo cero. Rechazarlo dejaba la incidencia sin ninguna vía
            # de cierre, porque la estimación nunca llega a estado 'real'.
            carried_forward_zero = current is not None and (
                current["estado"] == "estimado"
                and current["metodo_estimacion"] == "carry_forward_zero"
            )
            if (
                current is not None
                and float(current["valor_acumulado"]) != 0
                and current["estado"] != "real"
                and not approved_counter_reset
                and not carried_forward_zero
            ):
                raise ValueError("Ya existe una lectura canónica distinta de cero para esta fecha")
            if current is None:
                cursor = connection.execute(
                    """INSERT INTO lecturas_vecino
                       (id_propietario,id_periodo,tipo,fecha_lectura,valor_acumulado,estado,
                        metodo_estimacion,fuente,notas,approved_by,approved_at)
                       VALUES (?,?,?,?,0,'real','confirmed_initial_zero',?,?,?,datetime('now'))""",
                    (
                        owner["id_propietario"], period_id, service, observation["fecha_lectura"],
                        str(document["archived_path"]),
                        f"Lectura inicial a 0 confirmada en bloque; motivo={normalized_reason}",
                        normalized_approver,
                    ),
                )
                reading_id = int(cursor.lastrowid)
                observation_status = "observed"
                corrected_value = "0"
            else:
                reading_id = int(current["id_lectura"])
                observation_status = "observed" if float(current["valor_acumulado"]) == 0 else "carried_forward"
                corrected_value = _decimal_text(Decimal(str(current["valor_acumulado"])))
            connection.execute(
                "INSERT OR IGNORE INTO reading_periods(id_lectura,id_periodo) VALUES (?,?)",
                (reading_id, period_id),
            )
            connection.execute(
                """UPDATE reading_observations
                   SET status=?,effective_reading_id=?,previous_reading_id=NULL
                   WHERE id_observation=?""",
                (observation_status, reading_id, observation["id_observation"]),
            )
            connection.execute(
                """INSERT INTO manual_corrections
                   (id_issue,original_value,corrected_value,reason,resolved_by)
                   VALUES (?,?,?,?,?)""",
                (issue["id_issue"], "0", corrected_value, normalized_reason, normalized_approver),
            )
            connection.execute(
                """UPDATE review_issues SET status='resolved',resolved_at=datetime('now')
                   WHERE id_issue=?""",
                (issue["id_issue"],),
            )

        from case_ingestion import apply_confirmed_source
        apply_confirmed_source(connection, case_id, document_id)
    return len(rows)


def dismiss_invoice_outside_period(
    connection: sqlite3.Connection,
    issue_id: int,
    *,
    reason: str,
    dismissed_by: str,
) -> ReviewIssue:
    """Cierra con trazabilidad una factura que no debe entrar en el período.

    No corrige su fecha ni crea una factura: sólo documenta que la fuente
    identificada no corresponde a este expediente.
    """
    normalized_reason = reason.strip()
    normalized_actor = dismissed_by.strip()
    if not normalized_reason:
        raise ValueError("El motivo del cierre es obligatorio")
    if not normalized_actor:
        raise ValueError("La persona responsable del cierre es obligatoria")
    with _transaction(connection):
        issue = _issue_row(connection, issue_id)
        if issue is None or issue["status"] != "open":
            raise LookupError("Incidencia no encontrada")
        if issue["code"] != _INVOICE_OUTSIDE_PERIOD_CODE:
            raise LookupError("La incidencia no corresponde a una factura fuera del período")
        connection.execute(
            """INSERT INTO manual_corrections
               (id_issue,original_value,corrected_value,reason,resolved_by)
               VALUES (?,?,?,?,?)""",
            (
                issue_id, issue["detected_value"], "no_corresponde_al_periodo",
                normalized_reason, normalized_actor,
            ),
        )
        connection.execute(
            """UPDATE review_issues SET status='dismissed',resolved_at=datetime('now')
               WHERE id_issue=?""",
            (issue_id,),
        )
        kind = connection.execute(
            "SELECT document_kind FROM source_documents WHERE id_document=?",
            (issue["id_document"],),
        ).fetchone()
        if kind is not None and kind["document_kind"] == _BOOTSTRAP_MASTER_KIND:
            # En un maestro histórico la incidencia es una fila: se excluye
            # esa factura y el resto del libro sigue siendo válido.
            still_open = connection.execute(
                "SELECT 1 FROM review_issues WHERE id_document=? AND status='open' LIMIT 1",
                (issue["id_document"],),
            ).fetchone()
            if still_open is None:
                connection.execute(
                    "UPDATE source_documents SET status='validated' WHERE id_document=?",
                    (issue["id_document"],),
                )
            return review_issue_from_row(_issue_row(connection, issue_id))
        marker = connection.execute(
            """SELECT processed.id_factura,cases.id_periodo
               FROM archivos_procesados AS processed
               JOIN regularization_cases AS cases ON cases.id_case=?
               WHERE processed.nombre_archivo=?""",
            (issue["id_case"], f"source_document:{issue['id_document']}"),
        ).fetchone()
        if marker is not None and marker["id_factura"] is not None:
            # Conservamos la factura y su auditoría para poder asignarla al
            # ejercicio correcto más adelante, pero deja de alimentar el
            # período del que el gestor acaba de excluirla.
            connection.execute(
                """UPDATE facturas SET id_periodo=NULL
                   WHERE id_factura=? AND id_periodo=?""",
                (marker["id_factura"], marker["id_periodo"]),
            )
        _mark_omitted(connection, issue["id_document"])
        dismissed = _issue_row(connection, issue_id)
    return review_issue_from_row(dismissed)


def exclude_master_invoice_row(
    connection: sqlite3.Connection,
    issue_id: int,
    *,
    reason: str,
    excluded_by: str,
) -> ReviewIssue:
    """Excluye del ejercicio una fila de factura del maestro histórico.

    Sirve para previsiones («sin recibir aún»), filas de otro ejercicio o
    restos de plantilla. Se cierran todas las incidencias de esa fila y el
    resto del libro sigue siendo válido; la fila no se importa.
    """
    from excel_bootstrap_importer import master_invoice_row

    normalized_reason = reason.strip()
    normalized_actor = excluded_by.strip()
    if not normalized_reason:
        raise ValueError("El motivo de la exclusión es obligatorio")
    if not normalized_actor:
        raise ValueError("La persona responsable de la exclusión es obligatoria")
    with _transaction(connection):
        issue = _issue_row(connection, issue_id)
        if issue is None or issue["status"] != "open":
            raise LookupError("Incidencia no encontrada")
        kind = connection.execute(
            "SELECT document_kind FROM source_documents WHERE id_document=?",
            (issue["id_document"],),
        ).fetchone()
        location = master_invoice_row(str(issue["field_name"]))
        if kind is None or kind["document_kind"] != _BOOTSTRAP_MASTER_KIND or location is None:
            raise LookupError("La incidencia no corresponde a una fila de factura del maestro")
        same_row = [
            row for row in connection.execute(
                """SELECT id_issue,field_name,detected_value FROM review_issues
                   WHERE id_document=? AND status='open'""",
                (issue["id_document"],),
            ).fetchall()
            if master_invoice_row(str(row["field_name"])) == location
        ]
        for row in same_row:
            connection.execute(
                """INSERT INTO manual_corrections
                   (id_issue,original_value,corrected_value,reason,resolved_by)
                   VALUES (?,?,?,?,?)""",
                (row["id_issue"], row["detected_value"], "fila_excluida_del_ejercicio",
                 normalized_reason, normalized_actor),
            )
            connection.execute(
                """UPDATE review_issues SET status='dismissed',resolved_at=datetime('now')
                   WHERE id_issue=?""",
                (row["id_issue"],),
            )
        still_open = connection.execute(
            "SELECT 1 FROM review_issues WHERE id_document=? AND status='open' LIMIT 1",
            (issue["id_document"],),
        ).fetchone()
        if still_open is None:
            connection.execute(
                "UPDATE source_documents SET status='validated' WHERE id_document=?",
                (issue["id_document"],),
            )
        excluded = _issue_row(connection, issue_id)
    return review_issue_from_row(excluded)


def ignore_source_document(
    connection: sqlite3.Connection,
    case_id: int,
    document_id: int,
    *,
    reason: str,
    dismissed_by: str,
) -> int:
    """Deja una fuente fuera del expediente, con su motivo y sin borrarla.

    Un listado que el gestor no quiere incorporar, un PDF ilegible o un Excel
    que sólo sirve de consulta bloqueaban el expediente entero: sus incidencias
    eran obligatorias y no había forma de saltarlas. Omitir cierra todas sus
    incidencias abiertas y marca el documento como ignorado, de modo que deja
    de contar como fuente pendiente de aplicar. Si ya había aportado facturas
    al período, dejan de contar. El archivo, sus extracciones y la factura se
    conservan, así que la decisión es reversible reanalizando la fuente.

    Devuelve cuántas incidencias se han cerrado.
    """
    normalized_reason = reason.strip()
    normalized_actor = dismissed_by.strip()
    if not normalized_reason:
        raise ValueError("El motivo para omitir la fuente es obligatorio")
    if not normalized_actor:
        raise ValueError("La persona responsable de omitir la fuente es obligatoria")

    with _transaction(connection):
        document = connection.execute(
            "SELECT id_case FROM source_documents WHERE id_document=?", (document_id,)
        ).fetchone()
        if document is None or document["id_case"] != case_id:
            raise LookupError("El documento no pertenece al expediente")

        issues = connection.execute(
            "SELECT id_issue,detected_value FROM review_issues WHERE id_document=? AND status='open'",
            (document_id,),
        ).fetchall()
        for issue in issues:
            connection.execute(
                """INSERT INTO manual_corrections
                   (id_issue,original_value,corrected_value,reason,resolved_by)
                   VALUES (?,?,?,?,?)""",
                (
                    issue["id_issue"], issue["detected_value"], "fuente_omitida",
                    normalized_reason, normalized_actor,
                ),
            )
        connection.execute(
            """UPDATE review_issues SET status='dismissed',resolved_at=datetime('now')
               WHERE id_document=? AND status='open'""",
            (document_id,),
        )
        _detach_source_invoices(connection, case_id, document_id)
        _detach_source_readings(connection, document_id)
        _mark_omitted(connection, document_id)
    return len(issues)


def _detach_source_readings(connection: sqlite3.Connection, document_id: int) -> None:
    """Retira las lecturas que sólo respalda la fuente omitida.

    Un informe de lecturas omitido seguía alimentando el reparto con lo que
    ya había aplicado. Se quitan las lecturas que salieron únicamente de él y
    que nadie ha aprobado a mano; las que además respalda otro documento o
    llevan una aprobación del gestor se conservan. Las lecturas conservadas
    de después se recalculan con lo que queda.
    """
    observations = connection.execute(
        """SELECT id_observation,id_propietario,tipo,effective_reading_id
           FROM reading_observations WHERE id_document=?""",
        (document_id,),
    ).fetchall()
    if not observations:
        return
    connection.execute(
        """DELETE FROM counter_reset_targets WHERE id_issue IN
           (SELECT id_issue FROM review_issues WHERE id_document=?)""",
        (document_id,),
    )
    # Las lecturas cargadas al crear la comunidad no tienen observaciones: su
    # documento de origen sólo consta en «fuente».
    other_sources = {
        Path(row["archived_path"]).name for row in connection.execute(
            """SELECT archived_path FROM source_documents
               WHERE id_document<>? AND status<>'not_applicable'
                 AND id_case=(SELECT id_case FROM source_documents WHERE id_document=?)""",
            (document_id, document_id),
        )
    }
    touched: set[tuple[int, str]] = set()
    for observation in observations:
        reading_id = observation["effective_reading_id"]
        touched.add((int(observation["id_propietario"]), str(observation["tipo"])))
        if reading_id is None:
            continue
        supported_elsewhere = connection.execute(
            """SELECT 1 FROM reading_observations o
               LEFT JOIN source_documents d ON d.id_document=o.id_document
               WHERE o.effective_reading_id=? AND o.id_document IS NOT ?
                 AND (d.id_document IS NULL OR d.status<>'not_applicable')""",
            (reading_id, document_id),
        ).fetchone()
        reading = connection.execute(
            "SELECT approved_by,fuente FROM lecturas_vecino WHERE id_lectura=?", (reading_id,),
        ).fetchone()
        if supported_elsewhere or reading is None or str(reading["approved_by"] or "").strip():
            continue
        if Path(str(reading["fuente"] or "")).name in other_sources:
            continue
        connection.execute(
            "UPDATE reading_observations SET effective_reading_id=NULL WHERE effective_reading_id=?",
            (reading_id,),
        )
        connection.execute(
            "UPDATE reading_observations SET previous_reading_id=NULL WHERE previous_reading_id=?",
            (reading_id,),
        )
        connection.execute("DELETE FROM counter_reset_targets WHERE initial_reading_id=? OR final_reading_id=?",
                           (reading_id, reading_id))
        connection.execute("DELETE FROM lecturas_vecino WHERE id_lectura=?", (reading_id,))
    connection.execute("DELETE FROM reading_observations WHERE id_document=?", (document_id,))
    from importar_lecturas_metrigest import refresh_carry_forward_readings
    for owner_id, service in touched:
        refresh_carry_forward_readings(connection, owner_id, service)


def _mark_omitted(connection: sqlite3.Connection, document_id: int) -> None:
    """La decisión es del gestor: volver a añadir el archivo no la deshace."""
    connection.execute(
        """UPDATE source_documents SET status='not_applicable',
               eligibility_status='not_applicable',eligibility_reason=?
           WHERE id_document=?""",
        (OMITTED_BY_USER, document_id),
    )


def _detach_source_invoices(
    connection: sqlite3.Connection, case_id: int, document_id: int,
) -> None:
    """Saca del período las facturas que sólo respalda la fuente omitida."""
    base = f"source_document:{document_id}"
    rows = connection.execute(
        """SELECT DISTINCT processed.id_factura,cases.id_periodo
           FROM archivos_procesados AS processed
           JOIN regularization_cases AS cases ON cases.id_case=?
           WHERE processed.nombre_archivo IN (?,?,?) AND processed.id_factura IS NOT NULL""",
        (case_id, base, f"{base}:GAS", f"{base}:MANTENIMIENTO"),
    ).fetchall()
    for row in rows:
        # Otra copia vigente de la misma factura la sigue justificando.
        other = connection.execute(
            """SELECT 1 FROM archivos_procesados AS processed
               JOIN source_documents AS d ON processed.nombre_archivo IN (
                    'source_document:' || d.id_document,
                    'source_document:' || d.id_document || ':GAS',
                    'source_document:' || d.id_document || ':MANTENIMIENTO')
               WHERE processed.id_factura=? AND d.id_document<>? AND d.status<>'not_applicable'""",
            (row["id_factura"], document_id),
        ).fetchone()
        if other is None:
            connection.execute(
                "UPDATE facturas SET id_periodo=NULL WHERE id_factura=? AND id_periodo=?",
                (row["id_factura"], row["id_periodo"]),
            )


def restore_ignored_source(
    connection: sqlite3.Connection, case_id: int, document_id: int,
) -> None:
    """Devuelve al circuito una fuente omitida, para volver a analizarla."""
    with _transaction(connection):
        connection.execute(
            """UPDATE source_documents SET status='registered',
                   eligibility_status='pending',eligibility_reason=NULL
               WHERE id_document=? AND id_case=? AND status='not_applicable'""",
            (document_id, case_id),
        )


def list_ignored_sources(connection: sqlite3.Connection, case_id: int):
    """Fuentes que el gestor dejó fuera, para poder revisarlas o recuperarlas."""
    return connection.execute(
        """SELECT id_document,original_name FROM source_documents
           WHERE id_case=? AND status='not_applicable' ORDER BY original_name""",
        (case_id,),
    ).fetchall()



def assert_case_final_readings_approved(
    connection: sqlite3.Connection, case_id: int
) -> None:
    """Impide avanzar si una lectura final irregular sigue sin aprobación.

    Esta guarda se aplica aunque el perfil no reparta un concepto por consumo:
    así una incidencia cerrada indebidamente no puede convertir el expediente
    en calculable dejando una lectura canónica pendiente.
    """
    case = connection.execute(
        """SELECT id_comunidad,id_periodo,fecha_fin FROM regularization_cases
           WHERE id_case=?""",
        (case_id,),
    ).fetchone()
    if case is None:
        raise LookupError("Expediente no encontrado")
    if case["id_periodo"] is None:
        return
    # Sólo se exige aprobación a lo que de verdad pide una decisión humana: un
    # contador averiado o una estimación manual. Los carry-forward de cero o
    # disminución son criterios automáticos —conservan la última lectura
    # fiable— y no llevan aprobador. Garajes y locales quedan fuera.
    unresolved = connection.execute(
        """SELECT COUNT(*) FROM period_readings AS reading
           JOIN propietarios AS owner ON owner.id_propietario=reading.id_propietario
           WHERE owner.id_comunidad=? AND reading.id_periodo=?
             AND reading.fecha_lectura=?
             AND owner.tipo_unidad='vivienda'
             AND (
                 reading.estado='contador_averiado'
                 OR (
                     reading.estado='estimado'
                     AND COALESCE(reading.metodo_estimacion,'') NOT IN (
                         'carry_forward_zero','carry_forward_decrease'
                     )
                     AND (
                         trim(COALESCE(reading.approved_by,''))=''
                         OR trim(COALESCE(reading.approved_at,''))=''
                     )
                 )
             )""",
        (case["id_comunidad"], case["id_periodo"], case["fecha_fin"]),
    ).fetchone()[0]
    if unresolved:
        raise ValueError(
            "Hay una lectura final de contador pendiente de estimación aprobada"
        )


def validate_case_ready(
    connection: sqlite3.Connection,
    case_id: int,
    project_root: str | Path | None = None,
) -> RegularizationCase:
    structural_codes = {
        "NO_SOURCES",
        "OPEN_ISSUES",
        "PENDING_SOURCES",
        "UNAPPLIED_SOURCES",
        "MISSING_PERIOD",
        "MISSING_OWNERS",
        "INVALID_PROFILE",
        "MULTIPLE_ACTIVE_PROFILES",
        "STALE_PROFILE",
        "MISSING_CONCEPT_VALUES",
        "MISSING_COEFFICIENTS",
        "MISSING_READINGS",
    }
    with _transaction(connection):
        open_count = connection.execute(
            "SELECT COUNT(*) FROM review_issues WHERE id_case = ? AND status = 'open'",
            (case_id,),
        ).fetchone()[0]
        if open_count:
            raise ValueError(f"{open_count} incidencia abierta(s) por resolver")

        if case_has_unapplied_sources(connection, case_id):
            raise ValueError("Hay fuentes pendientes de confirmar y aplicar a los datos canónicos")

        assert_case_final_readings_approved(connection, case_id)
        connection.execute(
            """UPDATE source_documents SET status = 'validated' WHERE id_case = ?
               AND (classification_confidence IS NULL OR document_kind='other')""",
            (case_id,),
        )
        # Import local para no crear un ciclo entre el informe y esta capa de
        # revisión. El estado "listo" sólo se concede si los datos estructurales
        # que necesitará el cálculo existen de verdad.
        import case_readiness

        root = (
            Path(project_root).resolve()
            if project_root is not None
            else ApplicationPaths.resolve().home
        )
        report = case_readiness.evaluate_case_readiness(
            connection, case_id, root
        )
        structural = tuple(
            blocker for blocker in report.for_stage("distribution")
            if blocker.code in structural_codes
        )
        if structural:
            connection.execute(
                "UPDATE regularization_cases SET estado='under_review' WHERE id_case=?",
                (case_id,),
            )
            case = get_case(connection, case_id)
        else:
            case = get_case(connection, case_id)
            if case.status == "draft":
                case = set_case_status(connection, case_id, "gathering_sources")
            if case.status == "gathering_sources":
                case = set_case_status(connection, case_id, "under_review")
            if case.status == "under_review":
                case = set_case_status(connection, case_id, "ready_for_calculation")
            elif case.status != "ready_for_calculation":
                case = set_case_status(connection, case_id, "ready_for_calculation")
    return case


def case_has_unapplied_sources(connection: sqlite3.Connection, case_id: int) -> bool:
    """Analysed sources may only pass readiness after canonical application."""
    return connection.execute("""SELECT 1 FROM source_documents d
        WHERE d.id_case=? AND d.classification_confidence IS NOT NULL
          AND d.document_kind<>'other' AND d.status<>'not_applicable' AND (
            d.status<>'validated' OR d.document_kind='unknown'
            OR NOT EXISTS (SELECT 1 FROM archivos_procesados a
                           WHERE a.nombre_archivo='source_document:' || d.id_document)
            OR EXISTS (SELECT 1 FROM extraction_candidates c WHERE c.id_document=d.id_document
                       AND c.validation_status='candidate' AND c.value IS NOT NULL AND trim(c.value)<>'')
          ) LIMIT 1""", (case_id,)).fetchone() is not None