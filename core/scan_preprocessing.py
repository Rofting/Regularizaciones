"""Preparación de páginas escaneadas antes del OCR.

Los escaneos de los despachos llegan torcidos, tenues o con puntos de polvo.
Aquí se mide cada problema y sólo se corrige el que existe:

* enderezado: se busca el giro (±5°) que deja las líneas de texto más nítidas;
* ruido: un filtro de mediana cuando hay muchos puntos sueltos;
* contraste: se estira el histograma cuando la página es gris o tenue.

La imagen original nunca se modifica. Quien llama compara el OCR del original
con el de la versión preparada y se queda con el mejor, de modo que una página
que ya se leía bien no empeora (ver ``ocr_score``).
"""

from __future__ import annotations

import re
from dataclasses import dataclass

import numpy as np
from PIL import Image, ImageFilter, ImageOps

_ANALYSIS_WIDTH = 900
_MAX_SKEW = 5.0
_SKEW_STEP = 0.25
_MIN_SKEW = 0.4          # por debajo no merece la pena girar
_LOW_CONTRAST = 110      # papel menos tinta, en escala de grises
_NOISE_RATIO = 0.04      # proporción de píxeles oscuros aislados


@dataclass(frozen=True)
class ScanQuality:
    skew_degrees: float
    contrast: float
    noise_ratio: float

    @property
    def problems(self) -> tuple[str, ...]:
        found = []
        if abs(self.skew_degrees) >= _MIN_SKEW:
            found.append("torcida")
        if self.noise_ratio > _NOISE_RATIO:
            found.append("ruido")
        if self.contrast < _LOW_CONTRAST:
            found.append("poco contraste")
        return tuple(found)


@dataclass(frozen=True)
class PreparedScan:
    image: Image.Image
    steps: tuple[str, ...]
    quality: ScanQuality

    @property
    def changed(self) -> bool:
        return bool(self.steps)


def _grey(image: Image.Image) -> Image.Image:
    return image.convert("L")


def _small(grey: Image.Image) -> Image.Image:
    if grey.width <= _ANALYSIS_WIDTH:
        return grey
    height = max(1, round(grey.height * _ANALYSIS_WIDTH / grey.width))
    return grey.resize((_ANALYSIS_WIDTH, height), Image.Resampling.BILINEAR)


def _otsu(values: np.ndarray) -> int:
    histogram = np.bincount(values.ravel(), minlength=256).astype(float)
    total = histogram.sum()
    if total == 0:
        return 128
    cumulative = np.cumsum(histogram)
    cumulative_mean = np.cumsum(histogram * np.arange(256))
    mean = cumulative_mean[-1] / total
    with np.errstate(divide="ignore", invalid="ignore"):
        between = (mean * cumulative - cumulative_mean) ** 2 / (cumulative * (total - cumulative))
    between = np.nan_to_num(between)
    return int(np.argmax(between))


def _dark_mask(grey: Image.Image) -> np.ndarray:
    values = np.asarray(grey, dtype=np.uint8)
    return values < _otsu(values)


def estimate_skew(grey: Image.Image) -> float:
    """Giro (grados, positivo antihorario) que maximiza la nitidez de las líneas."""
    small = _small(grey)
    mask = _dark_mask(small)
    if mask.mean() < 0.002:  # página casi en blanco
        return 0.0
    binary = Image.fromarray((mask * 255).astype(np.uint8))
    best_angle, best_score = 0.0, -1.0
    for angle in np.arange(-_MAX_SKEW, _MAX_SKEW + 1e-9, _SKEW_STEP):
        rotated = np.asarray(binary.rotate(float(angle), resample=Image.Resampling.NEAREST, fillcolor=0))
        rows = rotated.sum(axis=1, dtype=np.float64)
        score = float(np.var(rows))
        if score > best_score:
            best_angle, best_score = float(angle), score
    return round(best_angle, 2)


def _noise_ratio(grey: Image.Image) -> float:
    mask = _dark_mask(_small(grey))
    dark = int(mask.sum())
    if dark == 0:
        return 0.0
    padded = np.pad(mask.astype(np.uint8), 1)
    neighbours = sum(
        padded[1 + dy:padded.shape[0] - 1 + dy, 1 + dx:padded.shape[1] - 1 + dx]
        for dy in (-1, 0, 1) for dx in (-1, 0, 1) if dy or dx
    )
    isolated = int(np.logical_and(mask, neighbours <= 1).sum())
    return isolated / dark


def _ink_contrast(grey: Image.Image) -> float:
    """Diferencia entre la tinta y el papel (no entre percentiles de toda la página,
    que en una hoja casi blanca caen todos en el blanco)."""
    values = np.asarray(_small(grey), dtype=np.uint8)
    threshold = _otsu(values)
    ink, paper = values[values < threshold], values[values >= threshold]
    if ink.size == 0 or paper.size == 0:
        return 255.0
    return float(np.median(paper) - np.median(ink))


def assess(image: Image.Image) -> ScanQuality:
    grey = _grey(image)
    return ScanQuality(
        skew_degrees=estimate_skew(grey),
        contrast=_ink_contrast(grey),
        noise_ratio=round(_noise_ratio(grey), 4),
    )


def prepare(image: Image.Image) -> PreparedScan:
    """Devuelve una copia corregida sólo en lo que lo necesita."""
    quality = assess(image)
    grey = _grey(image)
    steps: list[str] = []
    if quality.noise_ratio > _NOISE_RATIO:
        grey = grey.filter(ImageFilter.MedianFilter(3))
        steps.append("reducción de ruido")
    if quality.contrast < _LOW_CONTRAST:
        grey = ImageOps.autocontrast(grey, cutoff=1)
        steps.append("contraste")
    if abs(quality.skew_degrees) >= _MIN_SKEW:
        grey = grey.rotate(quality.skew_degrees, resample=Image.Resampling.BICUBIC,
                           expand=True, fillcolor=255)
        steps.append(f"enderezado {quality.skew_degrees:+.1f}°")
    return PreparedScan(grey if steps else image, tuple(steps), quality)


_DATE = re.compile(r"\b\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}\b")
_AMOUNT = re.compile(r"\b\d{1,3}(?:[.\s]\d{3})*,\d{2}\b|\b\d+[.,]\d{2}\b")
_TAX_ID = re.compile(r"\b[A-HJ-NP-SUVW]\d{7}[0-9A-J]\b|\b\d{8}[A-Z]\b")
_WORD = re.compile(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]{3,}")


def ocr_score(text: str) -> float:
    """Cuánto dato útil trae un OCR: fechas, importes y CIF pesan más que letras."""
    text = text or ""
    return (5 * len(_DATE.findall(text)) + 4 * len(_AMOUNT.findall(text))
            + 4 * len(_TAX_ID.findall(text)) + 0.2 * len(_WORD.findall(text)))


@dataclass(frozen=True)
class OcrChoice:
    text: str
    steps: tuple[str, ...]
    original_score: float
    prepared_score: float | None

    @property
    def used_prepared(self) -> bool:
        return bool(self.steps)

    @property
    def summary(self) -> str:
        if self.prepared_score is None:
            return "Imagen sin tratamiento (no lo necesitaba)."
        if self.used_prepared:
            return (f"Imagen preparada ({', '.join(self.steps)}): lectura {self.prepared_score:.0f} "
                    f"frente a {self.original_score:.0f} del original.")
        return (f"Se probó la imagen preparada pero el original se leía igual o mejor "
                f"({self.original_score:.0f} frente a {self.prepared_score:.0f}).")


def best_ocr(image: Image.Image, read) -> OcrChoice:
    """Lee el original y, si la página tiene problemas, también la preparada.

    ``read`` recibe una imagen PIL y devuelve el texto del OCR. Sólo se usa la
    versión preparada si obtiene estrictamente más datos útiles.
    """
    original = read(image) or ""
    original_score = ocr_score(original)
    try:
        prepared = prepare(image)
    except Exception:  # la preparación nunca debe impedir la lectura del original
        return OcrChoice(original, (), original_score, None)
    if not prepared.changed:
        return OcrChoice(original, (), original_score, None)
    candidate = read(prepared.image) or ""
    candidate_score = ocr_score(candidate)
    if candidate_score > original_score:
        return OcrChoice(candidate, prepared.steps, original_score, candidate_score)
    return OcrChoice(original, (), original_score, candidate_score)


__all__ = ["OcrChoice", "PreparedScan", "ScanQuality", "assess", "best_ocr", "estimate_skew", "ocr_score", "prepare"]

_TOTAL_LINE = re.compile(r'\b(?:importe\s+total|total\s+(?:de\s+(?:la\s+)?)?factura|total\s+a\s+pagar|total\s+recibo)\b', re.I)
_CONSUMPTION_LINE = re.compile(r'\b(?:consumo|energ[ií]a\s+consumida|volumen\s+facturado)\b', re.I)
_OTHER_PERIOD = re.compile(r'\b(?:anual|[uú]ltimo a[ñn]o|hist[oó]rico|acumulado|promedio|media|precio|potencia|anterior)\b', re.I)
_REGION_UNIT = re.compile(r'\b(?:kwh|m[³3])\b', re.I)
_REGION_NUMBER = r'[-−]?(?:\d{1,3}(?:\.\d{3})+(?:,\d+)?|\d+(?:[.,]\d+)?)'


def _region_field(text):
    if _TOTAL_LINE.search(text):
        return 'importe_total'
    if _CONSUMPTION_LINE.search(text) and not _OTHER_PERIOD.search(text):
        unit = _REGION_UNIT.search(text)
        if unit:
            return 'consumo_kwh' if unit[0].lower() == 'kwh' else 'consumo_m3'
    return None


def _region_value(text, field):
    from decimal import Decimal
    suffix = {'importe_total': r'(?:€|EUR(?:OS?)?\b)', 'consumo_kwh': r'kwh\b(?!\s*/)', 'consumo_m3': r'm[³3]\b(?!\s*/)'}[field]
    numbers = re.findall(rf'(?<![\d.,])({_REGION_NUMBER})(?![\d.,])\s*{suffix}', text, re.I)
    if not numbers and field in {'consumo_kwh', 'consumo_m3'}:
        unit = 'kwh' if field == 'consumo_kwh' else 'm[³3]'
        numbers = re.findall(rf'(?:^|\s)\(\s*{unit}\s*\)\s*[:=]?\s*({_REGION_NUMBER})(?![\d.,])', text, re.I)
    if not numbers and field == 'importe_total':
        numbers = re.findall(r'(?<![\d.,])([-−]?(?:\d{1,3}(?:\.\d{3})+|\d+)[,.]\d{2})(?![\d.,])', text)
    values = set()
    for number in numbers:
        number = number.replace('−', '-')
        if ',' in number:
            number = number.replace('.', '').replace(',', '.')
        elif re.fullmatch(r'-?\d{1,3}(?:\.\d{3})+', number):
            number = number.replace('.', '')
        values.add(Decimal(number))
    return str(values.pop()) if len(values) == 1 else None


def _line_parts(recognition, width, height):
    texts = getattr(recognition, 'txts', None)
    boxes = getattr(recognition, 'boxes', None)
    scores = getattr(recognition, 'scores', None)
    if texts is None or boxes is None:
        return []
    parts = []
    for index, (caption, corners) in enumerate(zip(texts, boxes)):
        try:
            xs, ys = zip(*[(float(x), float(y)) for x, y in corners])
            box = (max(0., min(xs)), max(0., min(ys)), min(width, max(xs)), min(height, max(ys)))
            if box[0] >= box[2] or box[1] >= box[3]:
                continue
            score = float(scores[index]) if scores is not None and index < len(scores) else 0.
        except (ValueError, TypeError, IndexError):
            continue
        parts.append((str(caption), box, score))
    return parts


def inspect_invoice_regions(image, recognition, page, reread):
    """Contrasta hasta tres cifras dudosas sobre el mismo render usado para localizarlas."""
    if recognition is None or getattr(recognition, 'boxes', None) is None:
        return []
    width, height = image.size
    parts = _line_parts(recognition, width, height)
    regions = []
    attempts = 0
    for text, box, score in parts:
        if not (_TOTAL_LINE.search(text) or _CONSUMPTION_LINE.search(text)):
            continue
        left, top, right, bottom = box
        line_height = bottom - top
        value_box = box
        field = _region_field(text)
        if not field or _region_value(text, field) is None:
            neighbours = [(s, b, c) for s, b, c in parts if b[0] >= right and b[0]-right < 12*line_height
                          and min(bottom, b[3])-max(top, b[1]) >= .5*min(line_height, b[3]-b[1])]
            for adjacent, candidate, confidence in sorted(neighbours, key=lambda row: row[1][0])[:2]:
                if not re.fullmatch(r'[\s0-9.,€−+-]*(?:(?:kwh|m[³3]|EUR(?:OS?)?)\s*)?', adjacent, re.I):
                    break
                text += ' ' + adjacent
                right = candidate[2]
                value_box = (candidate[0] if value_box == box else value_box[0], min(top, candidate[1]), right, max(bottom, candidate[3]))
                score = min(score, confidence)
                field = _region_field(text)
                if field and _region_value(text, field) is not None:
                    break
        if not field:
            continue
        value = _region_value(text, field)
        other = None
        conflict = False
        if score < .88 or value is None:
            if attempts < 3:
                attempts += 1
                pad = max(3, round(line_height*.35))
                crop = image.crop((max(0, int(left)-pad), max(0, int(top)-pad), min(width, int(right)+pad+1), min(height, int(bottom)+pad+1)))
                crop = crop.resize((crop.width*2, crop.height*2), Image.Resampling.BICUBIC)
                other = _region_value(str(reread(crop) or ''), field)
            conflict = value is None or other != value
        x1, y1, x2, y2 = value_box
        regions.append({'field': field, 'value': value, 'recheck': other, 'conflict': conflict, 'page': page,
                        'text': text, 'bbox_norm': [x1/width, y1/height, x2/width, y2/height]})
    return regions


def apply_scan_evidence(evidence, regions):
    from dataclasses import replace
    from decimal import Decimal, InvalidOperation

    def equal(left, right):
        try:
            return left is not None and right is not None and Decimal(str(left)) == Decimal(str(right))
        except (InvalidOperation, ValueError):
            return False

    result = dict(evidence)
    for name, old in evidence.items():
        key = {'consumo_kwh_gas': 'consumo_kwh', 'consumo_kwh_electricidad': 'consumo_kwh', 'consumo_m3_gas': 'consumo_m3'}.get(name, name)
        related = [r for r in regions if r.get('field') == key]
        matched = [r for r in related if equal(old.value, r.get('value'))]
        if len(matched) > 1:
            fragment = ' '.join(str(old.locator.get('fragment', '')).lower().split())
            matched = [r for r in matched if len(fragment.split()) >= 3 and fragment == ' '.join(r['text'].lower().split())]
        if len(matched) == 1:
            region = matched[0]
        elif not matched and len(related) == 1 and related[0].get('conflict') and equal(old.value, related[0].get('recheck')):
            region = related[0]
        else:
            continue
        info = {**old.locator, 'page': region['page'], 'fragment': region['text'], 'bbox_norm': region['bbox_norm']}
        if region.get('conflict'):
            info['recheck'] = region.get('recheck')
        result[name] = replace(old, locator=info, confidence='low' if region.get('conflict') else old.confidence)
    return result
