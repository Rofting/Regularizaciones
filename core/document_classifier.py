"""Deterministic document classification before provider detection.

The classifier deliberately favours explicit exclusion types over generic invoice
signals such as dates and totals.  This prevents quotes, delivery notes and bank
receipts from entering the accounting flow merely because they contain an amount.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass


@dataclass(frozen=True)
class DocumentClassification:
    kind: str
    confidence: str
    rule_id: str
    evidence: tuple[str, ...]


def normalize_detection_text(value: str) -> str:
    normalized = unicodedata.normalize("NFKD", value or "")
    ascii_text = "".join(char for char in normalized if not unicodedata.combining(char))
    return re.sub(r"\s+", " ", ascii_text.upper()).strip()


MIXED_ENERGY_MESSAGE = (
    'Factura conjunta de electricidad y gas. Revisa los periodos e importes de cada suministro antes del reparto.'
)


def is_totalenergies_dual_invoice(text: str) -> bool:
    value = normalize_detection_text(text)
    if not re.search(r'\bTOTAL\s*ENERGIES\b', value):
        return False
    electric = r'\bFACTURA\s+(?:DE\s+)?(?:ELECTRICIDAD|LUZ)(?:\s+Y\s+SERVICIOS)?\s+N[Oº°.]'
    gas = r'\bFACTURA\s+(?:DE\s+)?GAS(?:\s+NATURAL)?\s+N[Oº°.]'
    if re.search(electric,value) and re.search(gas,value):
        return True
    period = r'\bPERIODO\s+(?:DE\s+)?FACTURACION\s+(?:DE\s+)?'
    date = r'[.:\s-]*(?:DEL?\s+)?\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\b'
    return bool(re.search(period + r'(?:ELEC(?:TRICIDAD)?|LUZ)' + date, value)
                and re.search(period + r'GAS(?:\s+NATURAL)?' + date, value))


def _contains(text: str, *patterns: str) -> tuple[str, ...]:
    return tuple(pattern for pattern in patterns if re.search(pattern, text, re.IGNORECASE))


def _classification(
    kind: str,
    confidence: str,
    rule_suffix: str,
    evidence: tuple[str, ...],
) -> DocumentClassification:
    return DocumentClassification(kind, confidence, f"document:{rule_suffix}:v1", evidence)


def _looks_like_reading(text: str) -> tuple[bool, tuple[str, ...]]:
    table_markers = _contains(
        text,
        r"\bLECTURA(?:S)?\b",
        r"\bLECTURA ANTERIOR\b",
        r"\bLECTURA ACTUAL\b",
        r"\bCONTADOR(?:ES)?\b",
        r"\bCONSUMO\b",
    )
    context_markers = _contains(
        text,
        r"\bPROPIEDAD\b",
        r"\bVIVIENDA\b",
        r"\bACS\b",
        r"\bCALEFACCION\b",
        r"\bM3\b",
        r"\bKWH\b",
        r"\bPA\s*\d+[- ]",
    )
    strong_pair = bool(
        re.search(r"\bLECTURA ANTERIOR\b", text)
        and re.search(r"\bLECTURA ACTUAL\b", text)
    )
    return (strong_pair or (len(table_markers) >= 2 and bool(context_markers))), (
        table_markers + context_markers
    )


def _looks_like_invoice(text: str) -> tuple[bool, tuple[str, ...]]:
    invoice_markers = _contains(
        text,
        r"\bFACTURA\b",
        r"\bFACTURA\s*(?:N[OU]|NUMERO|N[º°])\b",
        r"\bN[º°]\s*FACTURA\b",
        r"\bNUMERO\s*DE\s*FACTURA\b",
        r"\bN[Oº°]\.?\s*FRA\b",
        r"\bFACTURA SIMPLIFICADA\b",
        r"\bINVOICE\b",
    )
    structure_markers = _contains(
        text,
        r"\bBASE IMPONIBLE\b",
        r"\bIVA\b",
        r"\bTOTAL(?:\s+A\s+PAGAR)?\b",
        r"\bIMPORTE TOTAL\b",
        r"\bFECHA(?:\s*DE)?\s*(?:EMISION\s+(?:DE\s+)?)?FACTURA\b",
        r"\bFECHA DE EMISION\b",
        r"\bPERIODO\s+(?:DE\s+)?FACTURACION\b",
        r"\bVENCIMIENTO\b",
        r"\bCUOTA IVA\b",
        r"\bNIF\b",
        r"\bCIF\b",
    )
    return bool(invoice_markers and len(structure_markers) >= 2), (
        invoice_markers + structure_markers
    )


# Words that usually head a non-invoice document but also appear in passing
# inside real invoices ("pago mediante adeudo SEPA", "según presupuesto 123").
# They only classify the document when no complete invoice structure exists or
# when they sit in the header, where a document states what it is.
_HEADER_CHARS = 500
_SOFT_RULES = frozenset({"quote", "delivery_note", "bank_receipt", "report", "other"})


def classify_document(text: str, filename: str) -> DocumentClassification:
    normalized = normalize_detection_text(f"{filename or ''}\n{text or ''}")
    if not normalize_detection_text(text):
        return _classification("unknown", "low", "unknown", ())
    header = normalized[:_HEADER_CHARS]
    is_invoice, invoice_evidence = _looks_like_invoice(normalized)

    explicit_rules = (
        (
            "credit_note",
            "credit-note",
            (
                r"\bFACTURA RECTIFICATIVA\b",
                r"\bNOTA DE CREDITO\b",
                r"\bNOTA DE ABONO\b",
                r"\bFACTURA DE ABONO\b",
                r"\bFACTURA ABONO\b",
            ),
        ),
        (
            "owners",
            "owners",
            (r"\bLISTADO DE PROPIETARIOS\b", r"\bRELACION DE PROPIETARIOS\b"),
        ),
        (
            "quote",
            "quote",
            (r"\bPRESUPUESTO\b", r"\bOFERTA (?:COMERCIAL|ECONOMICA)\b", r"\bPROFORMA\b"),
        ),
        (
            "delivery_note",
            "delivery-note",
            (r"\bALBARAN\b", r"\bNOTA DE ENTREGA\b"),
        ),
        (
            "bank_receipt",
            "bank-receipt",
            (
                r"\bJUSTIFICANTE DE (?:TRANSFERENCIA|PAGO)\b",
                r"\bORDEN DE TRANSFERENCIA\b",
                r"\bADEUDO SEPA\b",
                r"\bCOMPROBANTE DE (?:TRANSFERENCIA|PAGO)\b",
            ),
        ),
        (
            "report",
            "report",
            (r"\bINFORME TECNICO\b", r"\bACTA DE (?:INSPECCION|REVISION)\b"),
        ),
        # Relación de facturas pendientes: sumarla duplicaría las facturas.
        ("other", "account-statement", (r"\bESTADO DE CUENTA\b",)),
    )
    for kind, rule_suffix, patterns in explicit_rules:
        scope = header if kind in _SOFT_RULES and is_invoice else normalized
        evidence = _contains(scope, *patterns)
        if evidence:
            return _classification(kind, "high", rule_suffix, evidence)

    if is_invoice:
        return _classification("invoice", "high", "invoice", invoice_evidence)

    # Las facturas de suministros reproducen lecturas anterior/actual y datos
    # del contador. Esa tabla no convierte el documento fiscal en un fichero
    # de lecturas: la estructura inequívoca de factura debe prevalecer. Los
    # listados puros de contadores no contienen base imponible, IVA y total,
    # por lo que siguen llegando a esta regla.
    is_reading, reading_evidence = _looks_like_reading(normalized)
    if is_reading:
        return _classification("reading", "high", "reading", reading_evidence)

    probable_invoice = _contains(normalized, r"\bFACTURA\b", r"\bTOTAL\b")
    if len(probable_invoice) == 2:
        return _classification(
            "invoice", "medium", "invoice-probable", probable_invoice
        )

    other_evidence = _contains(
        normalized,
        r"\bPARTE DE TRABAJO\b",
        r"\bCERTIFICADO\b",
        r"\bCONTRATO\b",
        r"\bCOMUNICADO\b",
        r"\bA ?V ?I ?S ?O +I ?M ?P ?O ?R ?T ?A ?N ?T ?E\b",
        r"\bPARTE (?:DE )?MANTENIMIENTO\b",
        r"\bINFORME DE INSTALACION\b",
        r"\bTEMP\.?\s*-?\s*HUMOS\b",
    )
    if other_evidence:
        return _classification("other", "high", "other", other_evidence)

    return _classification("unknown", "low", "unknown", ())


__all__ = [
    "DocumentClassification",
    "classify_document",
    "normalize_detection_text",
]
