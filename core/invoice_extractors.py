"""Field-level invoice extraction shared by provider families.

Only labelled values are accepted.  Every value carries its rule, confidence
and local text fragment so low-confidence guesses never silently reach a case.

Amounts are collected as *candidates* and the combination that satisfies
``base + IVA = total`` wins; that arithmetic check is what lets the extractor
skip subtotals, percentages and unrelated figures that share a label.
"""

from __future__ import annotations

import itertools
import re
import unicodedata
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from types import MappingProxyType
from typing import Callable, Iterator, Mapping

from provider_registry import ProviderProfile


EXTRACTOR_VERSION = "invoice-fields-v3"

_MONTHS = {
    "enero": 1, "ene": 1, "febrero": 2, "feb": 2, "marzo": 3, "mar": 3,
    "abril": 4, "abr": 4, "mayo": 5, "may": 5, "junio": 6, "jun": 6,
    "julio": 7, "jul": 7, "agosto": 8, "ago": 8, "septiembre": 9,
    "setiembre": 9, "sept": 9, "sep": 9, "octubre": 10, "oct": 10,
    "noviembre": 11, "nov": 11, "diciembre": 12, "dic": 12,
}
_MONTH_NAMES = "|".join(sorted(_MONTHS, key=len, reverse=True))
_DATE_NUMERIC = r"\d{1,2}\s?[./-]\s?\d{1,2}\s?[./-]\s?(?:\d{4}|\d{2})(?!\d)"
_DATE_ISO = r"\d{4}-\d{2}-\d{2}"
_DATE_TEXT = (
    rf"\d{{1,2}}(?:\s+|\s?[-/]\s?)(?:de\s+)?(?:{_MONTH_NAMES})\.?(?:\s+|\s?[-/]\s?)(?:de\s+)?(?:\d{{4}}|\d{{2}})(?!\d)"
)
_DATE = rf"(?:{_DATE_ISO}|{_DATE_NUMERIC}|{_DATE_TEXT})"
_RANGE_SEPARATOR = r"\s*(?:a|al|hasta(?:\s+el)?|y(?:\s+el)?|-|–|—)\s*"

# 1.234,56 | 1234,56 | 1,234.56 | 1234.56, optionally with a trailing minus.
_MONEY_CORE = (
    r"(?:[-−][^\S\r\n]*)?(?:\d{1,3}(?:\.\d{3})+,\d{2}|\d+,\d{2}|\d{1,3}(?:,\d{3})+\.\d{2}|\d+\.\d{2})-?"
)
# Una cifra seguida de una unidad de consumo («980,00 kWh», «12,50 m³») no es
# un importe: sin esto «Consumo Total 980,00 kWh» pasaba por el total.
_MONEY_RE = re.compile(
    rf"(?<![\d.,])({_MONEY_CORE})(?![\d])(?!\s?%)"
    r"(?!\s?(?i:kwh|kw\b|mwh|m3|m³|m\^3|litros|l\b|d[ií]as|€/|eur/))"
)
_QUANTITY = r"(?P<value>(?:[-−][^\S\r\n]*)?(?:\d{1,3}(?:[. \u00a0\u202f]\d{3})+(?:,\d+)?|\d+(?:[.,]\d+)?))"
_TOKEN = r"(?=[A-Z0-9/._-]*\d)[A-Z0-9][A-Z0-9/._-]{1,30}"
_CUPS_RE = re.compile(
    r"\bES\s?\d{4}\s?\d{4}\s?\d{4}\s?\d{4}\s?[A-Z]{2}(?:\s?\d\s?[A-Z])?\b",
    re.IGNORECASE,
)
_FLAGS = re.IGNORECASE | re.MULTILINE


@dataclass(frozen=True)
class FieldEvidence:
    value: str
    confidence: str
    source: str
    locator: Mapping[str, object]
    rule_id: str
    extractor_version: str = EXTRACTOR_VERSION

    def __post_init__(self) -> None:
        object.__setattr__(self, "locator", MappingProxyType(dict(self.locator)))


@dataclass(frozen=True)
class ExtractionBundle:
    fields: Mapping[str, FieldEvidence]
    diagnostics: tuple[str, ...] = ()

    def __post_init__(self) -> None:
        object.__setattr__(self, "fields", MappingProxyType(dict(self.fields)))
        object.__setattr__(self, "diagnostics", tuple(self.diagnostics))


@dataclass(frozen=True)
class _Candidate:
    value: Decimal
    fragment: str
    confidence: str = "high"


def _strip_accents(value: str) -> str:
    decomposed = unicodedata.normalize("NFKD", value)
    return "".join(char for char in decomposed if not unicodedata.combining(char))


def _iso_date(value: str) -> str | None:
    """Parse numeric, ISO and "1 de marzo de 2026" dates; reject non-dates."""
    cleaned = _strip_accents(value).strip().lower().rstrip(".")
    parsed: date | None = None
    if re.fullmatch(_DATE_ISO, cleaned):
        try:
            parsed = date.fromisoformat(cleaned)
        except ValueError:
            return None
    else:
        textual = re.fullmatch(
            rf"(\d{{1,2}})(?:\s+|\s?[-/]\s?)(?:de\s+)?({_MONTH_NAMES})\.?(?:\s+|\s?[-/]\s?)(?:de\s+)?(\d{{4}}|\d{{2}})",
            cleaned,
        )
        if textual:
            day, month, year = int(textual[1]), _MONTHS[textual[2]], textual[3]
        else:
            numeric = re.fullmatch(
                r"(\d{1,2})\s?[./-]\s?(\d{1,2})\s?[./-]\s?(\d{4}|\d{2})", cleaned
            )
            if not numeric:
                return None
            day, month, year = int(numeric[1]), int(numeric[2]), numeric[3]
        year_number = int(year) + (2000 if len(year) == 2 else 0)
        try:
            parsed = date(year_number, month, day)
        except ValueError:
            return None
    if not 2000 <= parsed.year <= 2100:
        return None
    return parsed.isoformat()


def _decimal(value: str) -> Decimal | None:
    """Parse Spanish (1.234,56) and English (1,234.56) money, incl. ``12,00-``."""
    cleaned = "".join(value.split()).replace("−", "-")
    negative = cleaned.endswith("-") or cleaned.startswith("-")
    cleaned = cleaned.strip("-")
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        head, _, tail = cleaned.rpartition(",")
        cleaned = f"{head.replace(',', '')}.{tail}" if len(tail) <= 2 else cleaned.replace(",", "")
    try:
        number = Decimal(cleaned)
    except InvalidOperation:
        return None
    return -number if negative else number


def extract_totalenergies_joint_amounts(normalized_text: str) -> dict[str, str]:
    """Keep the joint bill amounts for review when both subtotals reconcile."""
    amount = r"(-?\d+(?:[.,]\d{3})*[.,]\d{2})\s*(?:€|EUROS?\b)"
    reference = r"\s+N[Oº°.][.:\s]*[A-Z0-9][A-Z0-9/.-]*\s+POR\s+VALOR\s+DE\s+"
    labels = {
        "importe_electricidad_y_servicios": r"\bFACTURA\s+(?:DE\s+)?(?:ELECTRICIDAD|LUZ)\s+Y\s+SERVICIOS" + reference,
        "importe_gas": r"\bFACTURA\s+(?:DE\s+)?GAS(?:\s+NATURAL)?" + reference,
        "total_documento_conjunto": r"\bCUANTO\s+TENGO\s+QUE\s+PAGAR[?\s:]+",
    }
    amounts = {}
    for key, label in labels.items():
        matches = {_decimal(value) for value in re.findall(label + amount, normalized_text)}
        if len(matches) != 1 or None in matches:
            return {}
        amounts[key] = matches.pop()
    if amounts["importe_electricidad_y_servicios"] + amounts["importe_gas"] != amounts["total_documento_conjunto"]:
        return {}
    return {key: format(value, ".2f") for key, value in amounts.items()}


def extract_totalenergies_period_kwh(text: str, supply: str, period: str) -> str | None:
    """Lee la cantidad de la fila de consumo del período, antes de descuentos e impuestos."""
    day = r'\d{1,2}[./-]\d{1,2}[./-]\d{4}'
    span = rf'({day})\s*(?:[-–—]|AL?)\s*({day})'
    heading = rf'\b{supply}\s+PERIODO\s+(?:DE\s+)?FACTURACI[OE]N\s*[:.]?\s*{span}\s+CONSUMO\b'
    headings = list(re.finditer(heading, text))
    if len(headings) != 1:
        return None
    header = headings[0]
    block = re.split(r'\b(?:POTENCIA|DISPONIBILIDAD|TOTAL\s+(?:ELECTRICIDAD|GAS)|TASAS|SERVICIOS)\b',
                     text[header.end():], maxsplit=1)[0]
    rows = list(re.finditer(span, block))
    from datetime import date

    def as_date(value):
        iso = _iso_date(value)
        return date.fromisoformat(iso) if iso else None

    expected = [as_date(value) for value in re.split(r'\s+[–—-]\s+', period)]
    if len(expected) != 2 or None in expected or [as_date(v) for v in header.groups()] != expected:
        return None
    segments = []
    for row in rows:
        start, end = (as_date(value) for value in row.groups())
        amount = re.match(rf'\s*\(?\s*{_QUANTITY}\s*KWH\b(?!\s*/)', block[row.end():])
        value = _quantity(amount.group('value')) if amount else None
        if start is None or end is None or end < start or value is None or Decimal(value) < 0:
            return None
        segments.append((start, end, Decimal(value)))
    segments.sort()
    if not segments or segments[0][0] != expected[0] or segments[-1][1] != expected[1]:
        return None
    if any((following[0] - previous[1]).days != 1 for previous, following in zip(segments, segments[1:])):
        return None
    total = sum((quantity for _, _, quantity in segments), Decimal(0))
    return _quantity(format(total, 'f'))


def extract_totalenergies_gas_m3(text: str, kwh: str) -> str | None:
    """Extrae el volumen del bloque de gas si la equivalencia concuerda con la fila facturada."""
    heading = re.search(r'\bGAS\s+PERIODO\s+(?:DE\s+)?FACTURACI[OE]N\b', text)
    if not heading:
        return None
    # La información del contador puede aparecer después del subtotal con impuestos.
    gas = re.split(r'\b(?:ELECTRICIDAD|SERVICIOS|GAS)\s+PERIODO\s+(?:DE\s+)?FACTURACI[OE]N\b',
                   text[heading.end():], maxsplit=1)[0]
    number = r'(\d{1,3}(?:[. \u00a0\u202f]\d{3})+(?:,\d+)?|\d+(?:[.,]\d+)?)'
    pattern = rf'\bEL\s+CONSUMO\s+HA\s+SIDO\s*:?\s*{number}\s*M\s*3\s*=\s*{number}\s*KWH\b(?!\s*/)'
    pairs = {(_quantity(volume), _quantity(energy)) for volume, energy in re.findall(pattern, gas)}
    if len(pairs) == 1:
        volume, energy = pairs.pop()
        if energy == kwh:
            return volume
    return None


def extract_totalenergies_split_amounts(text: str, combined: str) -> dict[str, str]:
    """Exige un subtotal y sus impuestos por bloque, y concilia con la portada."""
    money = rf'\s*[:=]?\s*({_MONEY_CORE})\s*(?:€|EUR(?:OS?)?\b)'
    endings = list(re.finditer(r'\bIMPORTE\s+TOTAL\s+(?:DE\s+)?ELECTRICIDAD\s+Y\s+SERVICIOS' + money, text))
    expected = _decimal(combined)
    if len(endings) != 1 or _decimal(endings[0].group(1)) != expected:
        return {}
    detail = text[:endings[0].start()]
    sections = list(re.finditer(r'\bSERVICIOS\s+PERIODO\s+(?:DE\s+)?FACTURACI[OÓE]N\b', detail))
    if len(sections) != 1:
        return {}
    boundary = sections[0]
    values = {}
    for key, label, section in (('importe_electricidad', 'ELECTRICIDAD', detail[:boundary.start()]),
                                ('importe_servicios', 'SERVICIOS', detail[boundary.end():])):
        bases = list(re.finditer(r'\bTOTAL\s*' + label + money, section))
        if len(bases) != 1:
            return {}
        taxes = re.findall(r'\bTOTAL\s*TASAS\s+E\s+IMPUESTOS' + money, section[bases[0].end():])
        if len(taxes) != 1:
            return {}
        values[key] = _decimal(bases[0].group(1)) + _decimal(taxes[0])
        printed = re.findall(r'\bIMPORTE\s+TOTAL\s+' + label + r'\s*\+\s*TASAS\s+E\s+IMPUESTOS' + money, section)
        if printed and (len(printed) != 1 or _decimal(printed[0]) != values[key]):
            return {}
    if sum(values.values()) != expected:
        return {}
    return {key: format(value, '.2f') for key, value in values.items()}


def _quantity(value: str) -> str | None:
    cleaned = "".join(value.split()).replace("−", "-")
    if "," in cleaned:
        if "." in cleaned:
            cleaned = cleaned.replace(".", "")
        cleaned = cleaned.replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(?:\.\d{3})+", cleaned):
        cleaned = cleaned.replace(".", "")
    try:
        number = Decimal(cleaned)
    except InvalidOperation:
        return None
    rendered = format(number, "f")
    return rendered.rstrip("0").rstrip(".") if "." in rendered else rendered


def _evidence(
    field_name: str,
    value: str,
    fragment: re.Match[str] | str | None,
    *,
    confidence: str = "high",
    family: str = "standard_spanish_invoice",
    source: str = "text",
    rule: str = "v1",
) -> FieldEvidence:
    if isinstance(fragment, re.Match):
        fragment = fragment.group(0)
    return FieldEvidence(
        value=value,
        confidence=confidence,
        source=source,
        locator={"fragment": " ".join((fragment or "").split())[:500]},
        rule_id=f"{family}:{field_name}:{rule}",
    )


def _iter_matches(patterns: tuple[str, ...], text: str) -> Iterator[re.Match[str]]:
    for pattern in patterns:
        yield from re.finditer(pattern, text, _FLAGS)


def _first_match(patterns: tuple[str, ...], text: str) -> re.Match[str] | None:
    return next(_iter_matches(patterns, text), None)


# ── Dates ────────────────────────────────────────────────────────────────

_PERIOD_LABEL = (
    r"(?:per[ií]odo(?:\s+de)?(?:\s+(?:facturaci[oó]n|facturado|consumo|lectura|liquidaci[oó]n))?"
    r"|facturaci[oó]n|consumo|servicio|fechas?\s+de\s+(?:consumo|facturaci[oó]n))"
)
_PERIOD_PATTERNS: tuple[tuple[str, str], ...] = (
    (
        rf"\b{_PERIOD_LABEL}\b[^\d\n]{{0,35}}(?P<start>{_DATE}){_RANGE_SEPARATOR}(?P<end>{_DATE})",
        "high",
    ),
    (
        rf"\bdesde(?:\s+el)?\s+(?P<start>{_DATE})\s+(?:hasta|a)(?:\s+el)?\s+(?P<end>{_DATE})",
        "high",
    ),
    (rf"\bentre\s+el\s+(?P<start>{_DATE})\s+y\s+el\s+(?P<end>{_DATE})", "high"),
    (
        rf"\bfecha\s+(?:de\s+)?inicio\b[^\d\n]{{0,15}}(?P<start>{_DATE})"
        rf"[\s\S]{{0,80}}?\bfecha\s+(?:de\s+)?(?:fin|final|t[eé]rmino)\b[^\d\n]{{0,15}}(?P<end>{_DATE})",
        "high",
    ),
    # Unlabelled "del 01/03/2026 al 31/03/2026" is common but could also be a
    # contract term, so it is proposed with lower confidence.
    (rf"\bdel\s+(?P<start>{_DATE})\s+al\s+(?P<end>{_DATE})", "medium"),
)

_INVOICE_DATE_PATTERNS: tuple[tuple[str, str], ...] = (
    (
        rf"\b(?:fecha(?:\s*de)?|emitida(?:\s+el)?)\s+(?:emisi[oó]n|expedici[oó]n|factura(?:ci[oó]n)?)"
        rf"(?:\s+(?:de\s+)?(?:la\s+)?factura)?\s*[:\-]?\s*(?P<value>{_DATE})",
        "high",
    ),
    (rf"\b(?:factura|fra)\b[^\n]{{0,60}}?\b(?:de\s+)?fecha[^\S\n]*[:\-]?[^\S\n]*(?P<value>{_DATE})", "high"),
    (rf"\bemitida\s+el\s+(?P<value>{_DATE})", "high"),
    (rf"^\s*factura\s+(?P<value>{_DATE})", "high"),
    (rf"^\s*fecha\s*[:\-]?\s*(?P<value>{_DATE})", "medium"),
    # «… 50014 Zaragoza FECHA 31/03/2026»; «en fecha …» habla de otra cosa.
    (rf"(?<!\ben )(?<!\bde )\bfecha[^\S\n]*[:=]?[^\S\n]*(?P<value>{_DATE})", "medium"),
)

_NUMBER_PATTERNS = (
    rf"\bn[uú]mero[^\S\r\n]*de[^\S\r\n]*factura\s*[:\-#]?\s*(?P<value>{_TOKEN})",
    rf"\bn[º°o.]{{1,2}}\s*(?:de\s*)?(?:factura|fra\.?)\s*[:\-#]?\s*(?P<value>{_TOKEN})",
    rf"\bfactura\s*(?:n[º°o.]{{1,2}}|n[uú]m(?:ero)?\.?)\s*[:\-#]?\s*(?P<value>{_TOKEN})",
    rf"\bfra\.?\s*(?:n[º°o.]{{1,2}})?\s*[:\-#]?\s*(?P<value>{_TOKEN})",
    rf"^[^\S\r\n]*factura\b[^\S\r\n]*[:\-#]?[^\S\r\n]*(?P<value>{_TOKEN})",
)


def _extract_period(text: str, family: str, fields: dict[str, FieldEvidence], diagnostics: list[str]) -> None:
    for pattern, confidence in _PERIOD_PATTERNS:
        for match in re.finditer(pattern, text, _FLAGS):
            start = _iso_date(match.group("start"))
            end = _iso_date(match.group("end"))
            if not start or not end:
                continue
            if end < start:
                diagnostics.append("period_inverted")
                continue
            fields["fecha_inicio"] = _evidence(
                "fecha_inicio", start, match, confidence=confidence, family=family
            )
            fields["fecha_fin"] = _evidence(
                "fecha_fin", end, match, confidence=confidence, family=family
            )
            return


def invoice_header_numbers(text: str) -> tuple[str, ...]:
    """Números de cabeceras explícitas, sin duplicados ni referencias a rectificadas."""
    lines = text.splitlines()
    numbers = {}
    for index, raw in enumerate(lines):
        line = raw.strip()
        if re.fullmatch(r'(?:n[uú]mero\s+(?:de\s+)?factura|factura\s+n[º°.o]{1,2})\s*[:#-]?', line, re.I) and index + 1 < len(lines):
            line += ' ' + lines[index + 1].strip()
        if not any(re.match(pattern, line, _FLAGS) for pattern in _NUMBER_PATTERNS):
            continue
        fields = {}
        _extract_number(line, 'header', fields)
        if 'num_factura' in fields:
            value = fields['num_factura'].value
            # El OCR confunde la O con el cero y la I con el uno en el mismo número.
            numbers.setdefault(value.casefold().translate(str.maketrans("oil", "011")), value)
    return tuple(numbers.values())


_WATER_CONCEPT_NUMBER = re.compile(r"^(?P<prefix>\d{6,})(?P<concept>AB|SC)(?P<suffix>\d{6,})$", re.IGNORECASE)


def _same_water_bill(numbers: tuple[str, ...]) -> bool:
    """El recibo del agua de Zaragoza numera cada concepto del mismo recibo.

    La portada lleva el número del Ayuntamiento (…AB…) y el detalle el de
    Ecociudad (…SC…), con las mismas cifras: es un único recibo de
    abastecimiento y saneamiento, no dos facturas que haya que separar.
    """
    parts = [_WATER_CONCEPT_NUMBER.match(number.strip()) for number in numbers]
    if len(parts) < 2 or not all(parts):
        return False
    return len({(m["prefix"], m["suffix"]) for m in parts}) == 1


def batched_invoice_numbers(text: str) -> tuple[str, ...]:
    """Distingue facturas independientes de los dos conceptos de una portada conjunta."""
    numbers = invoice_header_numbers(text)
    if not numbers:
        return ()
    if _same_water_bill(numbers):
        return ()
    from document_classifier import is_totalenergies_dual_invoice
    if not is_totalenergies_dual_invoice(text):
        return numbers if len(numbers) > 1 else ()
    declared = re.findall(r'(?im)^\s*factura\s+(?:electricidad(?:\s+y\s+servicios)?|gas(?:\s+natural)?)'
                          r'\s+n[úu]?(?:mero|[º°.o?])?\s*[:.]?\s*([\w./-]+)', text)
    declared = {value.casefold() for value in declared if any(c.isdigit() for c in value)}
    if declared and any(number.casefold() not in declared for number in numbers):
        return numbers
    return numbers if len(numbers) > 2 else ()


_HEADER_ROW = re.compile(
    r"\b(?:factura|fra|documento\s+n[uú]mero)\b.*\bfecha\b|\bfecha\b.*\bfactura\b"
    r"|\bf\.?\s*expedici[oó]n\b|\bn[uú]mero\s+fecha\b", re.IGNORECASE)


def _extract_header_row(text: str, family: str, fields: dict[str, FieldEvidence]) -> None:
    """Fecha y número de una cabecera en tabla: «Nº FACTURA  FECHA» y los datos debajo."""
    lines = text.splitlines()
    for index, header in enumerate(lines):
        label = _HEADER_ROW.search(header)
        if label is None or re.search(_DATE, header, re.IGNORECASE):
            continue
        # Con el vencimiento en una columna anterior no se sabe qué fecha es cuál.
        before = re.split(r"\bfecha\b", header, maxsplit=1, flags=re.IGNORECASE)[0]
        if re.search(r"\b(?:vencimiento|vto|cargo)\b", before, re.IGNORECASE):
            continue
        for row in lines[index + 1:index + 3]:
            match = re.search(_DATE, row, re.IGNORECASE)
            value = _iso_date(match.group(0)) if match else None
            if not value:
                continue
            fragment = f"{header.strip()} {row.strip()}"
            fields["fecha_factura"] = _evidence(
                "fecha_factura", value, fragment, family=family, rule="header-row:v1")
            number = None
            if re.search(r"(?:factura|n[uú]mero)\s+fecha", header, re.IGNORECASE):
                number = re.search(rf"(?<!\S)(?P<value>{_TOKEN})\s*$", row[:match.start()], re.IGNORECASE)
            elif re.search(r"documento\s+n[uú]mero", header, re.IGNORECASE):
                number = re.search(r"\bfactura\s+(?:\d\s+)?(?P<value>\d{4,})\b", row[:match.start()], re.IGNORECASE)
            if number:
                fields["num_factura"] = _evidence(
                    "num_factura", number.group("value"), fragment, family=family, rule="header-row:v1")
            return
        # En un escaneo cada celda es una línea: la fecha va sola más abajo.
        if re.fullmatch(r"\s*fecha\s+(?:de\s+)?factura\s*", header, re.IGNORECASE):
            for row in lines[index + 1:index + 12]:
                value = _iso_date(row) if re.fullmatch(_DATE, row.strip(), re.IGNORECASE) else None
                if value:
                    fields["fecha_factura"] = _evidence(
                        "fecha_factura", value, f"{header.strip()} {row.strip()}",
                        confidence="medium", family=family, rule="stacked-header:v1")
                    return


def _extract_invoice_date(text: str, family: str, fields: dict[str, FieldEvidence]) -> None:
    for pattern, confidence in _INVOICE_DATE_PATTERNS:
        if confidence == "medium":
            _extract_header_row(text, family, fields)
            if "fecha_factura" in fields:
                return
        for match in re.finditer(pattern, text, _FLAGS):
            value = _iso_date(match.group("value"))
            if value:
                fields["fecha_factura"] = _evidence(
                    "fecha_factura", value, match, confidence=confidence, family=family
                )
                return


def _extract_number(text: str, family: str, fields: dict[str, FieldEvidence]) -> None:
    if "num_factura" in fields:
        return
    for match in _iter_matches(_NUMBER_PATTERNS, text):
        value = match.group("value").strip(".,-/_")
        if len(value) < 2 or re.fullmatch(_DATE, value, re.IGNORECASE):
            continue
        # A monetary value or a truncated token cannot identify an invoice.
        suffix = text[match.end("value"):]
        if re.match(r"(?:[A-Z0-9/._-]|,\d|[^\S\r\n]*(?:€|EUR\b|euros?\b))", suffix, re.IGNORECASE):
            continue
        if re.fullmatch(r"\d+\.\d{2}", value):
            continue
        fields["num_factura"] = _evidence("num_factura", value, match, family=family)
        return


# ── Amounts ──────────────────────────────────────────────────────────────

_EXCLUDED_TOTAL = (
    r"(?!\s*(?:iva\b|base\b|impuesto|energ|potencia|consumo|t[eé]rmino|periodo|kwh|"
    r"l[ií]nea|cuota|descuento|dto))"
)
_BASE_LABELS = (
    r"base\s+imponible|base\s+imp\.?|importe\s+(?:sin|antes\s+de)\s+(?:iva|impuestos)|"
    r"total\s+(?:sin|antes\s+de)\s+(?:iva|impuestos)|total\s+base|subtotal"
)
_IVA_LABELS = (
    r"(?:cuota\s+(?:de\s+)?)?(?:iva|i\.v\.a\.?)|impuesto\s+sobre\s+el\s+valor\s+a[ñn]adido|"
    r"total\s+iva"
)
_TOTAL_STRONG = (
    r"\btotal\s+(?:a\s+pagar|a\s+abonar|factura|importe(?:\s+factura)?|general|"
    r"(?:\(?iva\s+incluido\)?))\b",
    r"\bimporte\s+(?:total|a\s+pagar|de\s+la\s+factura|factura)\b",
    r"\btotal\s+(?:eur|euros|€)",
    r"\ba\s+pagar\b",
)
_TOTAL_WEAK = rf"\btotal\b{_EXCLUDED_TOTAL}"


def _money_in(segment: str) -> list[tuple[str, Decimal]]:
    found = []
    for match in _MONEY_RE.finditer(segment):
        value = _decimal(match.group(1))
        if value is not None:
            found.append((match.group(1), value))
    return found


def _candidates_after_label(
    label_pattern: str,
    text: str,
    *,
    prefer: str = "first",
    confidence: str = "high",
) -> list[_Candidate]:
    """Money figures following a label on its line or, failing that, the next line."""
    lines = text.splitlines()
    result: list[_Candidate] = []
    for index, line in enumerate(lines):
        for label in re.finditer(label_pattern, line, re.IGNORECASE):
            tail = line[label.end():]
            amounts = _money_in(tail)
            fragment = line[label.start():]
            # Si la etiqueta ya lleva una cifra que no es un importe («Consumo
            # Total 980,00 kWh»), la línea siguiente no es su valor.
            if not amounts and index + 1 < len(lines) and not re.search(r"\d", tail):
                nxt = lines[index + 1]
                amounts = _money_in(nxt)
                fragment = f"{line.strip()} {nxt.strip()}"
            ordered = list(reversed(amounts)) if prefer == "last" else amounts
            for _, value in ordered:
                result.append(_Candidate(value, fragment.strip()[:500], confidence))
            break
    return result


def _summary_table_candidates(text: str) -> dict[str, _Candidate]:
    """Read ``Base imponible | Cuota IVA | Total`` header rows with values below."""
    lines = text.splitlines()
    token_re = re.compile(
        r"(?P<base>base\s+imponible|base)|(?P<iva>cuota(?:\s+de)?(?:\s+iva)?|(?<![%\w])iva)|"
        r"(?P<total>total(?:\s+factura)?|importe\s+total)",
        re.IGNORECASE,
    )
    for index, line in enumerate(lines[:-1]):
        if not re.search(r"base", line, re.IGNORECASE) or not re.search(r"\biva\b|cuota", line, re.IGNORECASE):
            continue
        if _money_in(line):
            continue
        labels = []
        for token in token_re.finditer(line):
            name = token.lastgroup
            before = line[max(0, token.start() - 2):token.start()]
            if name == "iva" and "%" in before:
                continue
            if not labels or labels[-1] != name:
                labels.append(name)
        for offset in (1, 2):
            if index + offset >= len(lines):
                break
            values = _money_in(lines[index + offset])
            if len(labels) >= 2 and len(values) == len(labels):
                fragment = f"{line.strip()} {lines[index + offset].strip()}"[:500]
                return {
                    name: _Candidate(values[position][1], fragment, "medium")
                    for position, name in enumerate(labels)
                }
    return {}


def _reconciles(base: Decimal, iva: Decimal, total: Decimal) -> bool:
    return abs(base + iva - total) <= Decimal("0.02")


def _select_amounts(
    base: list[_Candidate], iva: list[_Candidate], total: list[_Candidate]
) -> tuple[dict[str, _Candidate], bool | None]:
    """Choose one candidate per field; ``True`` means base+IVA=total was verified."""
    if base and iva and total:
        # Una línea de detalle («2 uds × 1,40 € = 2,80 €») también cuadra como
        # base + IVA = total. El total de la factura nunca es menor que el de
        # una de sus líneas: entre las ternas que cuadran gana la mayor.
        matches = [
            (b, i, t) for b, i, t in itertools.product(base[:6], iva[:6], total[:6])
            if _reconciles(b.value, i.value, t.value)
        ]
        if matches:
            b, i, t = max(matches, key=lambda item: abs(item[2].value))
            return {"base_imponible": b, "iva": i, "importe_total": t}, True
        return {
            "base_imponible": base[0],
            "iva": iva[0],
            "importe_total": total[0],
        }, False
    chosen = {}
    for name, items in (("base_imponible", base), ("iva", iva), ("importe_total", total)):
        if items:
            chosen[name] = items[0]
    return chosen, None


def _printed_vat_triple(text: str) -> tuple[Decimal, Decimal, Decimal] | None:
    """Base, IVA y total impresos que cuadran entre sí con un tipo legal; el mayor."""
    printed = {value for _raw, value in _money_in(text.replace("\n", " ")) if value > 0}
    matches = []
    for base in printed:
        for rate in ("0.21", "0.10", "0.04"):
            for cents in (-1, 0, 1):
                vat = (base * Decimal(rate)).quantize(Decimal("0.01")) + Decimal(cents) / 100
                if vat > 0 and vat in printed and base + vat in printed:
                    matches.append((base, vat, base + vat))
    return max(matches, key=lambda item: item[2], default=None)


def _extract_amounts(
    text: str, family: str, fields: dict[str, FieldEvidence], diagnostics: list[str]
) -> None:
    table = _summary_table_candidates(text)
    base = _candidates_after_label(_BASE_LABELS, text)
    iva = _candidates_after_label(rf"\b(?:{_IVA_LABELS})\b", text, prefer="last")
    total: list[_Candidate] = []
    for pattern in _TOTAL_STRONG:
        total.extend(_candidates_after_label(pattern, text, prefer="last"))
    weak = _candidates_after_label(_TOTAL_WEAK, text, prefer="last", confidence="medium")
    total.extend(item for item in weak if item not in total)
    # Table figures go first: a header row followed by its values is the most
    # positional evidence available.
    if table.get("base"):
        base.insert(0, table["base"])
    if table.get("iva"):
        iva.insert(0, table["iva"])
    if table.get("total"):
        total.insert(0, table["total"])

    # Un IVA idéntico a la base es la base leída dos veces («IVA 21 % de 9.769,38»).
    iva = [item for item in iva if not (base and item.value) or item.value != base[0].value]
    chosen, verified = _select_amounts(base, iva, total)
    if verified is not True:
        # «SUBTOTAL … TOTAL» de una línea de detalle da la base como total. Sólo
        # vale una terna impresa que cuadre con un tipo de IVA; si no, se pregunta.
        found = chosen.get("importe_total")
        suspicious = found is None or verified is False or bool(base and 0 < found.value <= base[0].value)
        triple = _printed_vat_triple(text) if suspicious else None
        if triple and (found is None or abs(triple[2]) >= abs(found.value)):
            fragment = " + ".join(format(value, ".2f") for value in triple[:2]) + f" = {triple[2]:.2f}"
            chosen = {name: _Candidate(value, fragment)
                      for name, value in zip(("base_imponible", "iva", "importe_total"), triple)}
            verified = True
        elif found and base and iva and iva[0].value and 0 < found.value <= base[0].value:
            del chosen["importe_total"]
            diagnostics.append("total_not_above_base")
    for name, candidate in chosen.items():
        confidence = candidate.confidence
        rule = "v1"
        if name == "importe_total":
            if verified is True:
                confidence, rule = "high", "reconciled:v1"
            elif verified is False:
                confidence, rule = "low", "not-reconciled:v1"
                diagnostics.append("total_not_reconciled")
            elif candidate.confidence == "high":
                confidence = "medium"
        elif verified is True:
            confidence = "high"
        elif verified is False:
            confidence = "medium"
        fields[name] = _evidence(
            name,
            format(candidate.value, ".2f"),
            candidate.fragment,
            confidence=confidence,
            family=family,
            rule=rule,
        )


# ── Service type, CUPS ───────────────────────────────────────────────────

_SERVICE_KEYWORDS: tuple[tuple[str, str], ...] = (
    ("ELECTRICIDAD", r"\b(?:electricidad|energ[ií]a\s+el[eé]ctrica|t[eé]rmino\s+de\s+potencia|kwh\s+el[eé]ctric)"),
    ("GASOLEO", r"\bgas[oó]leo\b"),
    ("GAS", r"\b(?:gas\s+natural|suministro\s+de\s+gas|tur\s+gas|t[eé]rmino\s+fijo\s+gas|hidrocarburos)\b"),
    ("AGUA", r"\b(?:suministro\s+de\s+agua|abastecimiento|alcantarillado|saneamiento|canon\s+del?\s+agua|consumo\s+de\s+agua)\b"),
    ("ASCENSORES", r"\b(?:ascensor(?:es)?|elevador(?:es)?)\b"),
    ("LIMPIEZA", r"\blimpieza\b"),
    ("MANTENIMIENTO", r"\bmantenimiento\b"),
)


_SUPPLY_LABELS = {
    "ELECTRICIDAD": "ELECTRICIDAD", "LUZ": "ELECTRICIDAD", "ENERGIA ELECTRICA": "ELECTRICIDAD",
    "GAS NATURAL": "GAS", "GAS": "GAS", "GASOLEO": "GASOLEO",
    "AGUA CALIENTE SANITARIA": "ACS", "ACS": "ACS", "AGUA": "AGUA",
    "CALEFACCION": "CALEFACCION", "MANTENIMIENTO": "MANTENIMIENTO", "LIMPIEZA": "LIMPIEZA",
}
_SUPPLY_LABEL = "|".join(sorted(_SUPPLY_LABELS, key=len, reverse=True))
_SUPPLY_HEADING = re.compile(
    r"^(?:FACTURA(?: RECTIFICATIVA)? *(?:DEL? +)?(?:LA +)?(?:SUMINISTRO DE +)?"
    r"|(?:TIPO DE SUMINISTRO|SUMINISTRO FACTURADO|SUMINISTRO) *[:\-] *)"
    rf"(?P<first>{_SUPPLY_LABEL})\b(?: *(?:Y|E|/|\+) *(?P<second>{_SUPPLY_LABEL})\b)?"
)


def invoice_supply_conflict(text: str, catalogue_supply: str) -> str | None:
    """Compare explicit invoice headings with the catalogue, ignoring incidental mentions."""
    expected = _strip_accents(catalogue_supply or "").upper().strip()
    if not expected:
        return None
    declared = set()
    for line in text.splitlines():
        match = _SUPPLY_HEADING.match(" ".join(_strip_accents(line).upper().split()))
        if match:
            declared.update(_SUPPLY_LABELS[label] for label in match.groups() if label)
    if declared and declared != {expected}:
        printed = " y ".join(sorted(declared))
        return (f"La factura indica {printed} y el catálogo del proveedor indica {expected}. "
                "Confirma el suministro antes de incorporar el importe al Excel.")
    return None


def infer_service_family(text: str) -> tuple[str, str] | None:
    """Guess the supply type from keywords when no provider profile applies."""
    folded = _strip_accents(text or "")
    found: dict[str, list[str]] = {}
    for family, pattern in _SERVICE_KEYWORDS:
        hits = re.findall(_strip_accents(pattern), folded, re.IGNORECASE)
        if hits:
            found.setdefault(family, []).extend(hits)
    # Palabras clave configurables (producto + despacho) en config/palabras_clave.json.
    import keywords
    padded = f" {keywords.fold(text)} "
    for family, words in keywords.section("servicios").items():
        for word in words:
            occurrences = padded.count(f" {word} ")
            if occurrences:
                found.setdefault(family, []).extend([word] * occurrences)
    counts = [(len(hits), family, hits[0]) for family, hits in found.items()]
    if not counts:
        return None
    counts.sort(key=lambda item: -item[0])
    # Two services with the same weight are ambiguous: better to ask.
    if len(counts) > 1 and counts[0][0] == counts[1][0]:
        return None
    return counts[0][1], counts[0][2]


def _extract_cups(text: str, family: str, fields: dict[str, FieldEvidence]) -> None:
    match = _CUPS_RE.search(text)
    if match:
        value = re.sub(r"\s", "", match.group(0)).upper()
        fields["cups"] = _evidence("cups", value, match, family=family)


def _extract_common(profile: ProviderProfile, text: str) -> ExtractionBundle:
    family = profile.extractor_family
    fields: dict[str, FieldEvidence] = {}
    diagnostics: list[str] = []

    _extract_period(text, family, fields, diagnostics)
    _extract_invoice_date(text, family, fields)
    _extract_number(text, family, fields)
    _extract_amounts(text, family, fields, diagnostics)

    if profile.service_family:
        fields["tipo_suministro"] = _evidence(
            "tipo_suministro",
            profile.service_family,
            None,
            family=family,
            source="provider_profile",
        )
    else:
        inferred = infer_service_family(text)
        if inferred:
            fields["tipo_suministro"] = _evidence(
                "tipo_suministro", inferred[0], inferred[1],
                confidence="medium", family=family, source="text_keywords",
            )
    return ExtractionBundle(fields, tuple(diagnostics))


_HISTORICAL = re.compile(r'\b(?:anual(?:es)?|historico|historial|grafico|interanual|acumulado|ultimos (?:12|doce) meses|ultimo ano|ultimos anos|(?:al|por) ano|ano (?:anterior|pasado)|medi[oa] (?:diari[oa]|mensual)|promedio|(?:mismo )?codigo postal)\b')
_CONSUMPTION = re.compile(r'\b(?:consumo|volumen|energia (?:activa|consumida|facturada))\b')
_CURRENT_PERIOD = re.compile(r'\b(?:periodo|facturad[oa]|este mes|actual)\b')


def _meter_volume_rows(text):
    """Volumen de una tabla cuando ambas lecturas confirman la diferencia impresa."""
    lines = text.splitlines()
    row = re.compile(r'^\s*' + _QUANTITY + r'\s*m(?:3|³|\*)\s*$', re.I)
    results = []
    for index in range(len(lines) - 2):
        headings = [_strip_accents(line).lower().strip(' :\t') for line in lines[index:index+3]]
        if headings != ['lectura actual', 'lectura anterior', 'consumo']:
            continue
        start = index + 3
        if start < len(lines) and lines[start].strip().lower().startswith('lectura facilitad'):
            start += 1
        data = lines[start:start+3]
        numbers = [row.fullmatch(line) for line in data]
        if len(data) != 3 or not all(numbers) or not re.search(r'm[3³]\s*$', data[-1], re.I):
            continue
        current, previous, used = (Decimal(_quantity(hit.group('value'))) for hit in numbers)
        if current >= previous and current - previous == used:
            results.append((2, _quantity(numbers[-1].group('value')), '\n'.join(lines[index:start+3])))
    return results


_METER_M3 = r'\s*\(m.{0,3}\)\s*(\d{1,3}(?:\.\d{3})+|\d+)(?![\d.,])'


def _meter_box_volume(text):
    """Recuadro del contador: el consumo impreso es última lectura menos anterior."""
    plain = _strip_accents(text).casefold()

    def values(label):
        return {int(hit.replace('.', '')) for hit in re.findall(label + _METER_M3, plain)}

    previous, last = values(r'\blectura anterior'), values(r'ltima lectura')
    if len(previous) != 1 or len(last) != 1:
        return []
    used = last.pop() - previous.pop()
    if used < 0 or used not in values(r'(?m:^)\s*consumo'):
        return []
    return [(4, str(used), f'Lecturas del contador: consumo {used} m³')]


def period_consumption(text: str, field_name: str):
    """Clasifica cantidades por unidad, concepto y periodo sin escoger un gráfico."""
    unit = {'consumo_kwh': r'kwh', 'consumo_m3': r'm(?:3|³)'}[field_name]
    # El 3 de «m3 152.312 kWh» es la unidad anterior, no el primer millar.
    pattern = re.compile(rf'(?<![\d.,])(?<!\bm){_QUANTITY}\s*{unit}(?![\w³])')
    candidates = _meter_volume_rows(text) + _meter_box_volume(text) if field_name == 'consumo_m3' else []
    if field_name == 'consumo_kwh':
        # «Total (kWh): 84.684,16» es el total del periodo con su etiqueta: gana
        # a cualquier cifra suelta (promedios, histórico, comparativas).
        labelled = re.compile(rf'^\s*total\s*\(kwh\)\s*:?\s*{_QUANTITY}(?![\w³])')
        for raw in text.splitlines():
            hit = labelled.match(_strip_accents(raw).casefold())
            if hit and _quantity(hit.group('value')) is not None:
                candidates.append((4, _quantity(hit.group('value')), raw.strip()))
    excluded = False
    previous = ''
    history_section = False
    for raw in text.splitlines():
        line = _strip_accents(raw).casefold().strip()
        numbers = list(pattern.finditer(line))
        if not numbers:
            if _HISTORICAL.search(line) and len(line) < 70:
                history_section = True
            elif _CURRENT_PERIOD.search(line) or 'detalle de facturacion' in line:
                history_section = False
            previous = raw.strip()
            continue
        for number in numbers:
            prefix = line[:number.start()].strip()
            fragment = raw.strip()
            if not prefix and previous:
                prefix = _strip_accents(previous).casefold().strip()
                fragment = previous + '\n' + fragment
            explicit = bool(_CURRENT_PERIOD.search(prefix))
            tariff_band = re.search(r'\bconsumo\s+(?:en\s+)?(?:p[1-6]|punta|llano|valle)\b', prefix)
            prior = re.search(r'\b(?:periodo|mes|bimestre|trimestre|consumo|factura|facturacion)\s+(?:anterior|pasad[oa]|previ[oa])\b', _strip_accents(fragment).casefold())
            forbidden = (prior or tariff_band or _HISTORICAL.search(_strip_accents(fragment).casefold()) or
                         (history_section and not explicit) or re.match(r'\s*/', line[number.end():]) or
                         re.search(r'\b(?:precio|coste unitario|potencia)\b', prefix) or
                         # «30 m³ x 11,567 kWh»: lo que multiplica es el factor.
                         (field_name == 'consumo_kwh' and re.search(r'm(?:3|³)\s*[x×]\s*$', prefix)))
            if forbidden:
                excluded = True
            elif _CONSUMPTION.search(prefix):
                value = _quantity(number.group('value'))
                if value is not None:
                    total = bool(re.search(r'\b(?:consumo|volumen)\s+total\b', prefix))
                    priority = 3 if explicit else (2 if total else 1)
                    candidates.append((priority, value, fragment))
        previous = raw.strip()
    if not candidates and field_name == 'consumo_kwh':
        # Naturgy: «111.760 kWh x …», «30.480 kWh x …» y el peaje sobre la suma.
        billed = {Decimal(_quantity(hit)) for hit in re.findall(
            _QUANTITY.replace('?P<value>', '') + r'\s*kwh\s?[x×]', _strip_accents(text).casefold())}
        whole = max(billed, default=None)
        if len(billed) > 1 and whole == sum(billed) - whole:
            return 'found', _quantity(str(whole)), f'{whole} kWh: suma de los tramos facturados'
    if not candidates:
        return ('excluded' if excluded else 'none'), None, None
    rank = max(priority for priority, _, _ in candidates)
    best = {value: fragment for priority, value, fragment in candidates if priority == rank}
    if len(best) != 1:
        return 'ambiguous', None, None
    value, fragment = next(iter(best.items()))
    return 'found', value, fragment


def _add_quantity(bundle: ExtractionBundle, text: str, profile: ProviderProfile, field_name: str) -> ExtractionBundle:
    status, value, fragment = period_consumption(text, field_name)
    if status != 'found':
        return bundle
    fields = dict(bundle.fields)
    fields[field_name] = _evidence(field_name, value, fragment, family=profile.extractor_family)
    return ExtractionBundle(fields, bundle.diagnostics)


def _with_cups(bundle: ExtractionBundle, text: str, profile: ProviderProfile) -> ExtractionBundle:
    fields = dict(bundle.fields)
    _extract_cups(text, profile.extractor_family, fields)
    return ExtractionBundle(fields, bundle.diagnostics)


def _extract_standard(profile: ProviderProfile, text: str) -> ExtractionBundle:
    bundle = _extract_common(profile, text)
    if not profile.service_family:
        supply = bundle.fields.get("tipo_suministro")
        if supply and supply.value in {"ELECTRICIDAD", "GAS"}:
            return _add_quantity(bundle, text, profile, "consumo_kwh")
        if supply and supply.value == "AGUA":
            return _add_quantity(bundle, text, profile, "consumo_m3")
    return bundle


def _fenie_details(text: str) -> dict[str, tuple[str, str]]:
    """Consumo por tramos y totales de energía y potencia de Feníe."""
    found = {}
    used = re.search(r"^\s*consumo:\s*(?P<bands>(?:\d[\d.]*,\d{2}\s*){1,6})$", text, _FLAGS)
    if used:
        total = sum((_decimal(band) for band in used.group("bands").split()), Decimal(0))
        found["consumo_kwh"] = (format(total, ".2f"), used.group(0))
    energy = re.search(rf"^P1:.*kwh\s*=.*?€\s+({_MONEY_CORE})\s*€\s*$", text, _FLAGS)
    power = re.search(
        rf"t[eé]rmino de potencia[\s\S]*?^(?:P1:.*€\s+)?({_MONEY_CORE})\s*€\s*$[\s\S]*?excesos de potencia",
        text, _FLAGS)
    if energy and power:
        for name, match in (("termino_variable", energy), ("termino_fijo", power)):
            found[name] = (format(_decimal(match.group(1)), ".2f"), match.group(0))
    return found


def _extract_electricity(profile: ProviderProfile, text: str) -> ExtractionBundle:
    bundle = _add_quantity(_extract_common(profile, text), text, profile, "consumo_kwh")
    if profile.key == "FENIE_ENERGIA":
        fields = dict(bundle.fields)
        for name, (value, fragment) in _fenie_details(text).items():
            fields[name] = _evidence(name, value, fragment, family=profile.extractor_family)
        bundle = ExtractionBundle(fields, bundle.diagnostics)
    return _with_cups(bundle, text, profile)


def _extract_gas_fuel(profile: ProviderProfile, text: str) -> ExtractionBundle:
    result = _add_quantity(_extract_common(profile, text), text, profile, "consumo_kwh")
    result = _add_quantity(result, text, profile, "consumo_m3")
    return _with_cups(result, text, profile)


def _extract_water(profile: ProviderProfile, text: str) -> ExtractionBundle:
    return _add_quantity(_extract_common(profile, text), text, profile, "consumo_m3")


_FAMILY_EXTRACTORS: Mapping[str, Callable[[ProviderProfile, str], ExtractionBundle]] = {
    "standard_spanish_invoice": _extract_standard,
    "electricity": _extract_electricity,
    "gas_fuel": _extract_gas_fuel,
    "periodic_maintenance": _extract_standard,
    "elevators": _extract_standard,
    "boilers_hvac": _extract_standard,
    "metering_management": _extract_standard,
    "water_public_fees": _extract_water,
}


def join_split_amounts(text: str) -> str:
    """«2 .070,20 €» y «11.820 ,95 €»: el PDF separa el importe antes del signo."""
    return re.sub(r"(?<=\d)[ \u00a0](?=\.\d{3},\d{2}(?!\d)|,\d{2}(?!\d))", "", text)


def extract_invoice_fields(profile: ProviderProfile, text: str) -> ExtractionBundle:
    extractor = _FAMILY_EXTRACTORS.get(profile.extractor_family, _extract_standard)
    return extractor(profile, join_split_amounts(text or ""))


__all__ = [
    "EXTRACTOR_VERSION",
    "ExtractionBundle",
    "FieldEvidence",
    "extract_invoice_fields",
    "infer_service_family",
]