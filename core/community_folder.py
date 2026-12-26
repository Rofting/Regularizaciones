"""Proponer el alta de una comunidad a partir de una carpeta con sus archivos.

El usuario elige la carpeta donde guarda los documentos de una comunidad y
aquí se clasifica cada archivo (listado de propietarios, lecturas, facturas)
y se deducen código, nombre, CIF y período. No se escribe nada: el resultado
rellena el asistente de alta, que sigue pidiendo confirmación.
"""

from __future__ import annotations

import re
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path
from typing import Callable

from community_discovery import code_from_path
from provider_registry import find_tax_ids


SUPPORTED = frozenset({".pdf", ".xlsx", ".xls", ".csv"})
_NAME_PATTERNS = (
    re.compile(
        r"\b(?:comunidad\s+de\s+propietarios|cdad\.?\s*(?:de\s*)?prop(?:ietarios)?\.?|"
        r"com\.?\s*prop\.?|c\.\s?p\.)\s*[:\-]?\s*(?P<name>[A-ZÁÉÍÓÚÑ0-9][^\n]{3,90})",
        re.IGNORECASE,
    ),
)
_NAME_STOP = re.compile(
    r"\s{2,}|\b(?:cif|nif|n\.?i\.?f|domicilio|factura|c/|calle\s+\w+\s+n|fecha|tel)\b",
    re.IGNORECASE,
)


@dataclass
class FolderProposal:
    folder: Path
    code: str | None = None
    name: str | None = None
    cif: str | None = None
    owners: Path | None = None
    readings: list[Path] = field(default_factory=list)
    invoices: list[Path] = field(default_factory=list)
    ignored: list[tuple[Path, str]] = field(default_factory=list)
    start: str | None = None
    end: str | None = None
    name_warning: str | None = None
    period_note: str | None = None

    @property
    def summary(self) -> str:
        lines = [
            f"Código: {self.code or '— (indícalo)'}",
            f"Nombre: {self.name or '— (indícalo)'}",
            f"CIF: {self.cif or '—'}",
            f"Propietarios: {self.owners.name if self.owners else '— no encontrado'}",
            f"Lecturas: {len(self.readings)} archivo(s)",
            f"Facturas: {len(self.invoices)} archivo(s)",
        ]
        if self.start and self.end:
            lines.append(f"Período de las lecturas: {self.start} → {self.end}")
        if self.name_warning:
            lines.append(self.name_warning)
        if self.period_note:
            lines.append(self.period_note)
        if self.ignored:
            lines.append(f"Sin usar: {len(self.ignored)} archivo(s)")
        return "\n".join(lines)


def _files(folder: Path) -> list[Path]:
    return sorted(
        path for path in folder.rglob("*")
        if path.is_file() and path.suffix.lower() in SUPPORTED
        and not path.name.startswith((".", "~$"))
    )


def community_name_from_text(text: str) -> str | None:
    for pattern in _NAME_PATTERNS:
        for match in pattern.finditer(text or ""):
            candidate = _NAME_STOP.split(match.group("name"), maxsplit=1)[0]
            candidate = " ".join(candidate.split()).strip(" -:;,.")
            if len(candidate) >= 4 and not candidate.isdigit():
                return candidate.upper()
    return None


def _default_text(path: Path) -> str:
    from document_text_service import get_document_text
    return get_document_text(None, path, timeout_seconds=60).text


def propose_from_folder(
    folder: str | Path,
    *,
    text_reader: Callable[[Path], str] | None = None,
    progress: Callable[[str], None] | None = None,
) -> FolderProposal:
    from document_classifier import classify_document
    from owner_lists import read_owner_rows
    from source_analysis import analyse_tabular

    folder = Path(folder)
    if not folder.is_dir():
        raise ValueError(f"No existe la carpeta {folder}")
    read_text = text_reader or _default_text
    proposal = FolderProposal(folder)
    owner_candidates: list[tuple[int, Path]] = []
    names: list[str] = []
    tax_ids: list[str] = []
    codes: list[str] = []
    periods: list[tuple[str, str]] = []

    folder_code = folder.name.strip() if re_code(folder.name) else None
    for path in _files(folder):
        if progress:
            progress(path.name)
        code = code_from_path(path)
        if code:
            codes.append(code)
        suffix = path.suffix.lower()
        if suffix in {".csv", ".xlsx", ".xls"}:
            try:
                owners = read_owner_rows(path)
            except (ValueError, OSError, ImportError):
                owners = []
            analysis = analyse_tabular(path)
            if analysis.kind == "reading":
                proposal.readings.append(path)
                if analysis.candidates.get("fecha_inicio") and analysis.candidates.get("fecha_fin"):
                    periods.append((analysis.candidates["fecha_inicio"], analysis.candidates["fecha_fin"]))
            elif owners:
                owner_candidates.append((len(owners), path))
            elif analysis.kind == "other":
                proposal.ignored.append((path, "modelo Excel de referencia"))
            else:
                proposal.ignored.append((path, "tabla no reconocida"))
            continue
        try:
            text = read_text(path)
        except Exception as error:  # OCR/lectura fallida: se informa, no se adivina
            proposal.ignored.append((path, f"no se pudo leer ({error})"))
            continue
        kind = classify_document(text, path.name).kind
        name = community_name_from_text(text)
        if name:
            names.append(name)
        tax_ids.extend(tax_id for tax_id in find_tax_ids(text) if tax_id.startswith("H"))
        if kind in {"invoice", "credit_note"}:
            proposal.invoices.append(path)
        elif kind == "reading":
            proposal.readings.append(path)
        else:
            proposal.ignored.append((path, {
                "quote": "presupuesto", "delivery_note": "albarán",
                "bank_receipt": "justificante bancario", "report": "informe",
                "owners": "listado en PDF (usa Excel o CSV)",
            }.get(kind, "documento no reconocido")))

    if owner_candidates:
        owner_candidates.sort(key=lambda item: -item[0])
        proposal.owners = owner_candidates[0][1]
        for _, path in owner_candidates[1:]:
            proposal.ignored.append((path, "otro listado de propietarios"))
    proposal.code = folder_code or (Counter(codes).most_common(1)[0][0] if codes else None)
    proposal.name = Counter(names).most_common(1)[0][0] if names else None
    from community_batch import code_and_name_from_folder
    folder_name = code_and_name_from_folder(folder.name)[1]
    if folder_name and proposal.name and not _same_community(folder_name, proposal.name):
        proposal.name_warning = (
            f"Las facturas nombran otra comunidad («{proposal.name}»); se usa el nombre de la carpeta. "
            "Comprueba que los documentos son de esta comunidad.")
        proposal.name = folder_name
    proposal.cif = Counter(tax_ids).most_common(1)[0][0] if tax_ids else None
    if periods:
        first, proposal.end = Counter(periods).most_common(1)[0][0]
        proposal.start = start_after_opening_month(first, proposal.end)
        if proposal.start != first:
            proposal.period_note = (
                f"Las lecturas van de {first[5:7]}/{first[:4]} a {proposal.end[5:7]}/{proposal.end[:4]}: la primera "
                "cierra el ejercicio anterior, así que el período empieza el mes siguiente. Comprueba las fechas.")
    return proposal


def start_after_opening_month(start: str, end: str) -> str:
    """Un informe «7/2025 – 7/2026» abarca doce meses, no trece: abre en agosto."""
    try:
        first, last = date.fromisoformat(start), date.fromisoformat(end)
    except ValueError:
        return start
    whole_months = first.day == 1 and (last + timedelta(days=1)).day == 1
    if whole_months and (last.year, last.month) == (first.year + 1, first.month):
        return date(first.year + first.month // 12, first.month % 12 + 1, 1).isoformat()
    return start


_GENERIC_WORDS = frozenset(
    "cp c p cdad com comunidad prop propietarios de del la las los el y calle c avenida avda av plaza pl paseo numero n no".split())


def _same_community(one: str, other: str) -> bool:
    """El mismo nombre, o uno abreviado del otro («Poblet» y «Monasterio de Poblet 30»)."""
    def words(value):
        plain = "".join(char for char in unicodedata.normalize("NFKD", value.casefold())
                        if not unicodedata.combining(char))
        return set(re.findall(r"[a-z0-9]+", plain)) - _GENERIC_WORDS

    first, second = words(one), words(other)
    return first <= second or second <= first


def re_code(name: str) -> bool:
    return bool(re.fullmatch(r"\d{3,6}", name.strip()))


__all__ = ["FolderProposal", "community_name_from_text", "propose_from_folder"]
