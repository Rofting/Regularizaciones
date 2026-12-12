"""Global, community-independent provider identity registry."""

from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from types import MappingProxyType
from typing import Mapping


_TAX_ID_PATTERN = re.compile(
    r"(?:[ABCDEFGHJNPQRSUVW]\d{7}[0-9A-J]|\d{8}[A-Z]|[XYZ]\d{7}[A-Z])"
)


@dataclass(frozen=True)
class ProviderProfile:
    key: str
    display_name: str
    tax_ids: tuple[str, ...]
    aliases: tuple[str, ...]
    document_types: tuple[str, ...]
    service_family: str
    extractor_family: str
    required_signatures: tuple[str, ...]
    excluded_signatures: tuple[str, ...]
    legacy: Mapping[str, object]


@dataclass(frozen=True)
class ProviderMatch:
    provider_key: str
    confidence: str
    rule_id: str
    evidence: tuple[str, ...]


def _normalize_words(value: str) -> str:
    decomposed = unicodedata.normalize("NFKD", value or "")
    without_accents = "".join(
        char for char in decomposed if not unicodedata.combining(char)
    )
    return re.sub(r"\s+", " ", without_accents.upper()).strip()


def normalize_tax_id(value: object) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(value or "").upper())


def _valid_tax_id(value: str) -> bool:
    return bool(_TAX_ID_PATTERN.fullmatch(value))


_DNI_LETTERS = "TRWAGMYFPDXBNJZSQVHLCKE"


def valid_spanish_tax_id(value: str) -> bool:
    """Comprueba formato y dígito/letra de control de un CIF, NIF o NIE."""
    tax_id = normalize_tax_id(value)
    if not _TAX_ID_PATTERN.fullmatch(tax_id):
        return False
    if tax_id[0] in "XYZ":
        number = int(str("XYZ".index(tax_id[0])) + tax_id[1:8])
        return tax_id[8] == _DNI_LETTERS[number % 23]
    if tax_id[0].isdigit():
        return tax_id[8] == _DNI_LETTERS[int(tax_id[:8]) % 23]
    digits = tax_id[1:8]
    total = sum(int(digit) for digit in digits[1::2])
    for digit in digits[0::2]:
        doubled = int(digit) * 2
        total += doubled // 10 + doubled % 10
    control_digit = (10 - total % 10) % 10
    control_letter = "JABCDEFGHI"[control_digit]
    control = tax_id[8]
    if tax_id[0] in "PQRSNW":
        return control == control_letter
    if tax_id[0] in "ABEH":
        return control == str(control_digit)
    return control in (str(control_digit), control_letter)


_TAX_ID_IN_TEXT = re.compile(
    r"(?<![A-Z0-9])([ABCDEFGHJNPQRSUVWXYZ0-9])[\s.\-]?(\d{2})[\s.\-]?(\d{3})"
    r"[\s.\-]?(\d{2,3})[\s.\-]?([0-9A-Z])(?![A-Z0-9])"
)


def find_tax_ids(text: str) -> tuple[str, ...]:
    """CIF/NIF/NIE válidos (con control correcto) en orden de aparición."""
    found: list[str] = []
    for match in _TAX_ID_IN_TEXT.finditer(_normalize_words(text)):
        candidate = "".join(match.groups())
        if len(candidate) == 9 and valid_spanish_tax_id(candidate) and candidate not in found:
            found.append(candidate)
    return tuple(found)


def profile_for_name(
    registry: Mapping[str, "ProviderProfile"], value: str,
) -> "ProviderProfile | None":
    """Localiza un proveedor por clave, nombre visible o alias (sin acentos).

    Quien confirma a mano escribe la razón social como la lee en la factura:
    sin la descripción del servicio, o con la forma jurídica. Esas variantes
    sólo valen si apuntan a un único proveedor del catálogo.
    """
    wanted = _normalize_words(value)
    if not wanted:
        return None
    for profile in registry.values():
        names = (profile.key, profile.display_name, *profile.aliases)
        if any(_normalize_words(name) == wanted for name in names):
            return profile
    bare = _normalize_words(re.sub(
        r"[\s,]+S\.?\s*(?:L\.?\s*U|L|A\.?\s*U|A)\.?\s*$", "", value.strip(), flags=re.IGNORECASE,
    ))
    if not bare:
        return None

    def names_it(profile: "ProviderProfile") -> bool:
        if bare in (
            _normalize_words(profile.key.replace("_", " ")),
            _normalize_words(re.split(r"\s+[—–-]\s+", profile.display_name)[0]),
        ):
            return True
        for alias in profile.aliases:
            try:
                if "\\" in alias and any(
                    re.fullmatch(alias, text, re.IGNORECASE) for text in (bare, value.strip())
                ):
                    return True
            except re.error:
                continue
        return False

    matches = [profile for profile in registry.values() if names_it(profile)]
    return matches[0] if len(matches) == 1 else None


def _as_strings(value: object) -> tuple[str, ...]:
    if value is None:
        return ()
    if isinstance(value, str):
        return (value,) if value.strip() else ()
    if not isinstance(value, (list, tuple)):
        raise ValueError(f"Se esperaba una lista de textos, no {type(value).__name__}")
    return tuple(str(item).strip() for item in value if str(item).strip())


def _default_document_types(raw: Mapping[str, object]) -> tuple[str, ...]:
    supply = str(raw.get("tipo_suministro") or "").upper()
    if bool(raw.get("es_justificante")):
        return ("bank_receipt",)
    if supply.startswith("LECTURA") or supply in {"CONTADORES", "LECTURAS"}:
        return ("reading",)
    return ("invoice", "credit_note")


def _default_service_family(raw: Mapping[str, object]) -> str:
    supply = str(raw.get("tipo_suministro") or "OTROS").strip().upper()
    if bool(raw.get("es_justificante")):
        return "PAGO"
    if supply.startswith("LECTURA"):
        return "CONTADORES"
    return supply or "OTROS"


def _default_extractor_family(service_family: str) -> str:
    if service_family == "ELECTRICIDAD":
        return "electricity"
    if service_family in {"GAS", "GASOLEO", "COMBUSTIBLE"}:
        return "gas_fuel"
    if service_family in {"AGUA", "TASAS", "CANON"}:
        return "water_public_fees"
    if service_family in {"CONTADORES", "LECTURAS"}:
        return "metering_management"
    if service_family in {"MANTENIMIENTO", "LIMPIEZA"}:
        return "periodic_maintenance"
    return "standard_spanish_invoice"


def provider_registry_from_payload(
    payload: Mapping[str, object],
) -> Mapping[str, ProviderProfile]:
    raw_profiles = payload.get("proveedores", {})
    if not isinstance(raw_profiles, Mapping):
        raise ValueError("El catálogo debe contener un objeto 'proveedores'")

    registry: dict[str, ProviderProfile] = {}
    tax_id_owners: dict[str, str] = {}
    for raw_key, value in raw_profiles.items():
        key = str(raw_key).strip().upper()
        if not key or not isinstance(value, Mapping):
            raise ValueError("Cada proveedor necesita una clave y un objeto de configuración")

        tax_ids = tuple(normalize_tax_id(item) for item in _as_strings(value.get("tax_ids")))
        for tax_id in tax_ids:
            if not _valid_tax_id(tax_id):
                raise ValueError(f"Identificador fiscal no válido en {key}: {tax_id}")
            previous = tax_id_owners.get(tax_id)
            if previous and previous != key:
                raise ValueError(
                    f"Identificador fiscal duplicado {tax_id}: {previous} y {key}"
                )
            tax_id_owners[tax_id] = key

        aliases = _as_strings(value.get("aliases"))
        if not aliases:
            aliases = _as_strings(value.get("firmas_identificacion"))

        document_types = _as_strings(value.get("document_types"))
        if not document_types:
            document_types = _default_document_types(value)
        document_types = tuple(item.lower() for item in document_types)

        service_family = str(
            value.get("service_family") or _default_service_family(value)
        ).strip().upper()
        extractor_family = str(
            value.get("extractor_family") or _default_extractor_family(service_family)
        ).strip()

        required = _as_strings(value.get("required_signatures"))
        if not required:
            required = _as_strings(value.get("firmas_requeridas"))
        excluded = _as_strings(value.get("excluded_signatures"))
        if not excluded:
            excluded = _as_strings(value.get("firma_exclusion"))

        registry[key] = ProviderProfile(
            key=key,
            display_name=str(value.get("display_name") or value.get("nombre_display") or key),
            tax_ids=tax_ids,
            aliases=aliases,
            document_types=document_types,
            service_family=service_family,
            extractor_family=extractor_family,
            required_signatures=required,
            excluded_signatures=excluded,
            legacy=MappingProxyType(dict(value)),
        )
    return MappingProxyType(registry)


OFFICE_CATALOG_NAME = "proveedores_despacho.json"
# Datos que pertenecen a las comunidades de un despacho concreto y nunca deben
# vivir en el catálogo del producto.
OFFICE_ONLY_KEYS = ("cups_comunidades", "cups_multiples")


def office_catalog_path(base_path: str | Path) -> Path:
    """Capa del despacho que acompaña al catálogo del producto."""
    return Path(base_path).with_name(OFFICE_CATALOG_NAME)


def _deep_merge(base: Mapping[str, object], overlay: Mapping[str, object]) -> dict:
    merged = dict(base)
    for key, value in overlay.items():
        if isinstance(value, Mapping) and isinstance(merged.get(key), Mapping):
            merged[key] = _deep_merge(merged[key], value)
        else:
            merged[key] = value
    return merged


def merge_catalogs(base: Mapping[str, object], office: Mapping[str, object]) -> dict:
    """Aplica la capa del despacho sobre el catálogo del producto.

    La capa puede añadir proveedores propios, completar o corregir los del
    producto (sólo los campos que indique) y desactivar los que no use con
    ``"desactivados": ["CLAVE", ...]``. Así las actualizaciones del producto
    no pisan lo que cada despacho ha configurado.
    """
    providers = dict(base.get("proveedores", {}) or {})
    for key, value in (office.get("proveedores", {}) or {}).items():
        key = str(key).strip().upper()
        if isinstance(value, Mapping) and isinstance(providers.get(key), Mapping):
            providers[key] = _deep_merge(providers[key], value)
        else:
            providers[key] = value
    for key in office.get("desactivados", ()) or ():
        providers.pop(str(key).strip().upper(), None)
    merged = dict(base)
    merged["proveedores"] = providers
    return merged


def load_catalog_payload(path: str | Path) -> dict:
    """Catálogo del producto con la capa del despacho aplicada, si existe."""
    with Path(path).open("r", encoding="utf-8") as handle:
        payload = json.load(handle)
    overlay_path = office_catalog_path(path)
    if overlay_path.is_file():
        with overlay_path.open("r", encoding="utf-8") as handle:
            overlay = json.load(handle)
        if not isinstance(overlay, Mapping):
            raise ValueError(f"{overlay_path.name} debe contener un objeto JSON")
        payload = merge_catalogs(payload, overlay)
    return payload


def load_provider_registry(path: str | Path) -> Mapping[str, ProviderProfile]:
    return provider_registry_from_payload(load_catalog_payload(path))


def _compact(value: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", _normalize_words(value))


def _signature_matches(
    pattern: str,
    raw_text: str,
    normalized_text: str,
    compact_text: str = "",
) -> bool:
    # Plain-text signatures are matched on word boundaries below; only real
    # regular expressions need the raw search.
    if re.search(r"[\\\[\](){}?*+|^$.]", pattern):
        try:
            if re.search(pattern, raw_text, re.IGNORECASE):
                return True
        except re.error:
            pass
    normalized_pattern = _normalize_words(pattern)
    if normalized_pattern and re.search(
        rf"(?<![A-Z0-9]){re.escape(normalized_pattern)}(?![A-Z0-9])", normalized_text
    ):
        return True
    # PDF columns often glue words together ("ENDESAENERGIA") or break them
    # with stray spaces. Compare without separators, but only for signatures
    # long enough not to appear inside unrelated words.
    if re.search(r"[\\\[\](){}?*+|^$]", pattern):
        return False
    compact_pattern = re.sub(r"[^A-Z0-9]", "", normalized_pattern)
    return bool(
        compact_text and len(compact_pattern) >= 7 and compact_pattern in compact_text
    )


def _tax_id_in_text(tax_id: str, normalized_text: str) -> bool:
    """Find a tax id tolerating separators ("A-12.345.678") but not longer tokens."""
    separated = r"[\s.\-]?".join(re.escape(char) for char in tax_id)
    return bool(
        re.search(rf"(?<![A-Z0-9]){separated}(?![A-Z0-9])", normalized_text)
    )


def _issuer_name_without_tax(block: str) -> str:
    words = _TAX_ID_IN_TEXT.sub(" ", _normalize_words(block))
    return _compact(re.sub(r"\b(?:CIF|NIF|VAT)\b", " ", words))


_THIRD_PARTY = re.compile(
    r"(?<!\w)(?:(?:empresa[ \t]+)?distribuidora?|cliente|beneficiario|destinatario|"
    r"titular|banco)(?:[ \t]+(?:del?[ \t]+)?suministro)?[ \t]*:", re.IGNORECASE,
)
_PARTY_DETAIL = re.compile(
    r"^(?:(?:nombre(?:\s+(?:completo|comercial|fiscal|o\s+raz[oó]n\s+social))?|"
    r"raz[oó]n\s+social)\s*:|(?:CIF|NIF)\b(?!\s+(?:del?\s+)?emisor\b))", re.IGNORECASE,
)


def _without_third_parties(text: str) -> str:
    """Quita nombres y CIF de clientes, destinatarios y bancos del texto de identidad."""
    lines = text.splitlines()
    kept = []
    pos = 0
    while pos < len(lines):
        line = lines[pos]
        pos += 1
        role = _THIRD_PARTY.search(line)
        if role is None:
            kept.append(line)
            continue
        kept.append(line[:role.start()])
        needs_name = not line[role.end():].strip()
        while pos < len(lines):
            value = lines[pos].strip()
            if value:
                if not _PARTY_DETAIL.match(value) and not (needs_name and ":" not in value):
                    break
                needs_name = False
            pos += 1
    return "\n".join(kept)


def issuer_identity_text(text: str) -> tuple[str, bool]:
    identity_text = _without_third_parties(text or "")
    issuer_blocks = re.findall(
        r"^[ \t]*(?:emisor(?:a)?|emitid[ao][ \t]+por|proveedor|(?:CIF|NIF)[ \t]+del[ \t]+emisor)"
        r"[ \t]*:[ \t]*(?:\r?\n[ \t]*)?([^\n]+)"
        r"(?:\n[ \t]*((?:CIF|NIF)[ \t]*[:.\-]?[^\n]*))?",
        identity_text, re.IGNORECASE | re.MULTILINE,
    )
    if issuer_blocks:
        names = set()
        ids = set()
        blocks = []
        for name, tax_line in issuer_blocks:
            block = f"{name}\n{tax_line}".strip()
            ids.update(find_tax_ids(block))
            name_words = _issuer_name_without_tax(block)
            if name_words:
                names.add(name_words)
            blocks.append(block)
        if len(names) > 1 or len(ids) > 1:
            return "", True
        identity = "\n".join(blocks)
    else:
        identity = identity_text.strip()
    return identity, bool(issuer_blocks)


def _verified_header_matches(profile: ProviderProfile, identity: str, explicit: bool) -> bool:
    """Contrasta la razón social y el CIF de cabecera de una entidad verificada."""
    lines = [line.strip() for line in identity.splitlines() if line.strip()]
    if lines and not explicit and re.fullmatch(
        r"(?:FACTURA(?: RECTIFICATIVA)?|ABONO)(?:\s+(?:(?:N[º°.]|NÚMERO)\s*)?[A-Z]*[-/]?\d[\w/-]*)?",
        lines[0], re.IGNORECASE,
    ):
        lines = lines[1:]
    if not lines:
        return False

    first = lines[0]
    name = re.split(r"\b(?:CIF|NIF|VAT|FACTURA|ABONO)\b", first, maxsplit=1, flags=re.IGNORECASE)[0]
    name = _issuer_name_without_tax(name)
    registered_names = {_compact(alias) for alias in (profile.display_name, *profile.aliases)}
    named = name in registered_names
    if not named and (name or not explicit):
        return False

    header = first
    if len(lines) > 1 and (re.match(r"^(?:CIF|NIF|VAT)\b", lines[1], re.IGNORECASE)
                           or _TAX_ID_PATTERN.fullmatch(normalize_tax_id(lines[1]))):
        header += "\n" + lines[1]
    ids = find_tax_ids(header)
    if ids:
        return all(tax_id in profile.tax_ids for tax_id in ids)
    if not named or re.search(r"\b(?:CIF|NIF|VAT)\b", header, re.IGNORECASE):
        return False
    return explicit or all(tax_id in profile.tax_ids for tax_id in find_tax_ids(identity))


def resolve_provider(
    registry: Mapping[str, ProviderProfile],
    text: str,
    filename: str,
    document_kind: str,
    learned_tax_ids: Mapping[str, str] | None = None,
) -> ProviderMatch | None:
    """En facturas, el nombre del archivo sólo puede proponer un emisor para revisión."""
    if not filename or str(document_kind).lower() not in {"invoice", "credit_note"}:
        return _match_provider(registry, text, filename, document_kind, learned_tax_ids)
    printed = _match_provider(registry, text, "", document_kind, learned_tax_ids)
    if printed is not None:
        return printed
    hint = _match_provider(registry, text, filename, document_kind, learned_tax_ids)
    if hint is None:
        return None
    return ProviderMatch(hint.provider_key, "low", "provider:filename:v1", hint.evidence)


def _match_provider(
    registry: Mapping[str, ProviderProfile],
    text: str,
    filename: str,
    document_kind: str,
    learned_tax_ids: Mapping[str, str] | None = None,
) -> ProviderMatch | None:
    """Identifica el emisor: primero por CIF (catálogo o aprendido), luego por firmas.

    ``learned_tax_ids`` asocia CIF a claves de proveedor a partir de facturas
    ya confirmadas, para que el catálogo no tenga que mantenerlos a mano.
    """
    raw_document = f"{filename or ''}\n{text or ''}"
    normalized_document = _normalize_words(raw_document)
    compact_document = re.sub(r"[^A-Z0-9]", "", normalized_document)
    kind = str(document_kind or "").lower()

    def matches(pattern: str) -> bool:
        return _signature_matches(
            pattern, raw_document, normalized_document, compact_document
        )

    identity, explicit_issuer = issuer_identity_text(text)
    if explicit_issuer and not identity:
        return None
    compatible = [
        profile for profile in registry.values()
        if kind in profile.document_types
        and (not profile.legacy.get("verify_issuer_header")
             or _verified_header_matches(profile, identity, explicit_issuer))
    ]
    if not explicit_issuer:
        identity = f"{filename or ''}\n{identity}"
    identity_normalized = _normalize_words(identity)
    identity_compact = _compact(identity)

    def identity_matches(pattern: str) -> bool:
        return _signature_matches(pattern, identity, identity_normalized, identity_compact)

    learned_by_profile: dict[str, list[str]] = {}
    for tax_id, key in (learned_tax_ids or {}).items():
        profile = registry.get(key)
        if profile is not None and not profile.legacy.get("verify_issuer_header"):
            learned_by_profile.setdefault(key, []).append(tax_id)
    if explicit_issuer and _issuer_name_without_tax(identity):
        # A known tax ID and an explicitly different legal name require review,
        # even when the named company normally invoices a different service.
        for profile in registry.values():
            ids = (*profile.tax_ids, *profile.legacy.get("issuer_tax_ids", ()),
                   *learned_by_profile.get(profile.key, ()))
            if any(_tax_id_in_text(tax, identity_normalized) for tax in ids):
                names = (profile.display_name, *profile.aliases)
                if not any(identity_matches(name) for name in names if not find_tax_ids(name)):
                    return None
    fiscal_matches: list[tuple[ProviderProfile, str]] = []
    for profile in compatible:
        for tax_id in (*profile.tax_ids, *learned_by_profile.get(profile.key, ())):
            # Shared company IDs cannot by themselves select a supply-specific layout.
            if tax_id in profile.legacy.get("issuer_tax_ids", ()):
                continue
            if _tax_id_in_text(tax_id, identity_normalized):
                fiscal_matches.append((profile, tax_id))
    # An exclusion signature ("Energía XXI") vetoes the provider even when its
    # tax id is printed, e.g. by a reseller quoting the distributor.
    fiscal_matches = [
        (profile, tax_id)
        for profile, tax_id in fiscal_matches
        if not any(matches(pattern) for pattern in profile.excluded_signatures)
    ]
    fiscal_keys = {profile.key for profile, _ in fiscal_matches}
    if len(fiscal_keys) == 1:
        profile, tax_id = fiscal_matches[0]
        return ProviderMatch(
            profile.key,
            "high",
            "provider:tax-id:v1",
            (tax_id,),
        )
    # Several tax ids (issuer plus a distributor or bank named in the footer):
    # let the textual signatures choose among them instead of giving up.
    pool = (
        [profile for profile in compatible if profile.key in fiscal_keys]
        if fiscal_keys
        else compatible
    )

    candidates: list[tuple[int, ProviderProfile, tuple[str, ...], bool]] = []
    for profile in pool:
        if any(matches(pattern) for pattern in profile.excluded_signatures):
            continue

        aliases = tuple(alias for alias in profile.aliases if identity_matches(alias))
        heading = profile.legacy.get("issuer_invoice_heading")
        labelled_invoice = bool(
            explicit_issuer and heading and kind in {"invoice", "credit_note"}
            and re.search(str(heading), text, re.IGNORECASE | re.MULTILINE)
        )
        scoped_ids = _as_strings(profile.legacy.get("issuer_tax_ids"))
        issuer_id = next((tax for tax in scoped_ids if _tax_id_in_text(tax, identity_normalized)), None)
        if labelled_invoice and scoped_ids and find_tax_ids(identity) and not issuer_id:
            continue
        if labelled_invoice and issuer_id:
            aliases += (issuer_id,)
        if not aliases:
            continue

        required_ok = labelled_invoice or all(matches(pattern) for pattern in profile.required_signatures)
        if profile.required_signatures and not required_ok:
            continue

        score = 100 + (20 * len(aliases)) + (30 if required_ok and profile.required_signatures else 0)
        if profile.key in fiscal_keys:
            score += 50
        candidates.append((score, profile, aliases, required_ok))

    if not candidates:
        return None if explicit_issuer else _fuzzy_provider(pool, identity, matches)
    candidates.sort(key=lambda item: item[0], reverse=True)
    best_score = candidates[0][0]
    winners = [item for item in candidates if item[0] == best_score]
    if len(winners) != 1:
        return None

    _, profile, aliases, required_ok = winners[0]
    confidence = "high" if required_ok and profile.required_signatures else "medium"
    return ProviderMatch(
        profile.key,
        confidence,
        "provider:signature:v1",
        tuple(aliases),
    )


def provider_needs_confirmation(match, registry, text, kind, learned_tax_ids=None):
    if match is None or match.confidence == 'high':
        return False
    if match.rule_id in {'provider:fuzzy:v1', 'provider:filename:v1'}:
        return True
    identified = resolve_provider(registry, text, '', kind, learned_tax_ids=learned_tax_ids)
    return identified is None or identified.provider_key != match.provider_key


_FUZZY_THRESHOLD = 90.0
_FUZZY_MARGIN = 4.0


def _fuzzy_provider(pool, raw_document: str, matches) -> ProviderMatch | None:
    """Último recurso para nombres mal leídos por el OCR («ENDESA ENERG1A»).

    Sólo alias de texto largos, con un parecido alto y un ganador claro. El
    resultado queda con confianza media para que se revise y no enseñe CIF.
    """
    import keywords

    head = keywords.fold(raw_document[:4000])
    scored: list[tuple[float, ProviderProfile, str]] = []
    for profile in pool:
        if any(matches(pattern) for pattern in profile.excluded_signatures):
            continue
        if profile.required_signatures and not all(matches(p) for p in profile.required_signatures):
            continue
        best = None
        for alias in profile.aliases:
            if re.search(r"[\\\[\](){}?*+|^$.]", alias):
                continue
            folded = keywords.fold(alias)
            if len(folded) < 8:
                continue
            score = keywords.partial_similarity(folded, head)
            if best is None or score > best[0]:
                best = (score, alias)
        if best and best[0] >= _FUZZY_THRESHOLD:
            scored.append((best[0], profile, best[1]))
    if not scored:
        return None
    scored.sort(key=lambda item: item[0], reverse=True)
    if len(scored) > 1 and scored[0][0] - scored[1][0] < _FUZZY_MARGIN:
        return None
    score, profile, alias = scored[0]
    return ProviderMatch(profile.key, "medium", "provider:fuzzy:v1", (alias, f"{score:.0f}%"))


__all__ = [
    "OFFICE_CATALOG_NAME",
    "OFFICE_ONLY_KEYS",
    "ProviderMatch",
    "load_catalog_payload",
    "merge_catalogs",
    "office_catalog_path",
    "ProviderProfile",
    "find_tax_ids",
    "profile_for_name",
    "valid_spanish_tax_id",
    "load_provider_registry",
    "normalize_tax_id",
    "provider_registry_from_payload",
    "resolve_provider",
]