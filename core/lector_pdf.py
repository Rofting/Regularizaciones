"""
lector_pdf.py
=============
Lee facturas PDF (en realidad ZIPs con .txt y .jpeg por página)
y extrae todos los campos relevantes usando proveedores.json.

FLUJO:
    1. Detecta si el archivo es un ZIP con páginas (formato actual) o un PDF clásico
    2. Junta el texto de todas las páginas
    3. Identifica el proveedor por sus firmas (texto único)
    4. Extrae los campos con los regex del proveedor
    5. Valida que el CUPS del PDF coincide con el CUPS registrado para esa comunidad
    6. Devuelve un dict limpio con todos los datos, listo para insertar_factura()

TIPOS DE RESULTADO:
    {'ok': True, 'tipo': 'FACTURA', 'datos': {...}}
    {'ok': True, 'tipo': 'LECTURA_METRIGEST', 'datos': [...]}   # lista de vecinos
    {'ok': False, 'motivo': 'PROVEEDOR_NO_IDENTIFICADO'}
    {'ok': False, 'motivo': 'CUPS_NO_COINCIDE', 'cups_pdf': ..., 'cups_esperado': ...}
    {'ok': False, 'motivo': 'CUARENTENA', 'detalle': ...}
"""

import os
import re
import json
import zipfile
import hashlib
import calendar
import shutil
import sys
import unicodedata
from dataclasses import dataclass
from functools import lru_cache
from datetime import datetime
from pathlib import Path


# ---------------------------------------------------------------------------
# CARGA DE CONFIGURACIÓN
# ---------------------------------------------------------------------------

@lru_cache(maxsize=None)
def cargar_proveedores(ruta_json: str | None = None) -> dict:
    """Carga proveedores.json desde la configuración del proyecto.

    Se conserva la antigua ubicación junto al lector como compatibilidad para
    instalaciones ya configuradas, pero las instalaciones actuales guardan el
    archivo en ``config/``.
    """
    if ruta_json is None:
        legacy_path = os.path.join(os.path.dirname(__file__), "proveedores.json")
        from app_paths import ApplicationPaths
        project_config = str(ApplicationPaths.resolve().home / "config" / "proveedores.json")
        ruta_json = legacy_path if os.path.exists(legacy_path) else project_config
    from provider_registry import load_catalog_payload
    return load_catalog_payload(ruta_json)


# ---------------------------------------------------------------------------
# UTILIDADES
# ---------------------------------------------------------------------------

def _limpiar_numero(texto: str, puntos_millares: bool = False) -> float:
    """Convierte un importe o consumo textual a ``float``.

    ``puntos_millares`` se activa sólo desde el perfil que confirma ese
    formato. Así ``4.011`` puede leerse como 4011 kWh en una factura española
    sin convertir los decimales con punto de otros proveedores.
    """
    if not texto:
        return 0.0
    t = "".join(texto.split()).replace("€", "").replace("−", "-")
    if puntos_millares and "," not in t and re.fullmatch(r"\d{1,3}(?:\.\d{3})+", t):
        t = t.replace(".", "")
    elif "." in t and "," in t:
        if t.index(".") < t.index(","):
            t = t.replace(".", "")
    t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return 0.0


def _limpiar_importe_decorativo(texto: str, patron: str) -> float:
    """
    Extrae importe de texto con puntos suspensivos intercalados entre los dígitos.
    Ej: 'TOTAL FACTURA .....1....4..0..3..,.7..9...€' → 1403.79

    Si el patrón define un grupo con nombre "resto", solo se leen los dígitos
    de ese grupo (útil cuando delante del importe hay otro número, como el
    "10" de "I.V.A. 10% ....127,62€", que no debe contarse como decorativo).
    """
    m = re.search(patron, texto, re.IGNORECASE)
    if not m:
        return 0.0
    try:
        raw = m.group("resto")
    except IndexError:
        raw = m.group(0)
    # Extraer solo dígitos y la última coma (separador decimal español)
    solo_digitos = re.findall(r'\d', raw)
    if not solo_digitos:
        return 0.0
    # Los últimos 2 dígitos son siempre los decimales
    if len(solo_digitos) >= 3:
        enteros  = ''.join(solo_digitos[:-2])
        decimales = ''.join(solo_digitos[-2:])
        try:
            return float(f"{enteros}.{decimales}")
        except ValueError:
            return 0.0
    return 0.0


def _normalizar_fecha(texto: str) -> str:
    """Convierte fechas en distintos formatos a YYYY-MM-DD."""
    texto = texto.strip()
    meses = {
        "enero": "01", "febrero": "02", "marzo": "03", "abril": "04",
        "mayo": "05", "junio": "06", "julio": "07", "agosto": "08",
        "septiembre": "09", "octubre": "10", "noviembre": "11", "diciembre": "12"
    }
    # DD.MM.YYYY, DD/MM/YYYY o DD-MM-YYYY, con año de 2 o 4 dígitos
    # (el año de 4 dígitos se prueba primero: si no, "2026" solo aportaría "20")
    m = re.match(r"^(\d{2})[./-](\d{2})[./-](\d{4}|\d{2})$", texto)
    if m:
        anio = m.group(3)
        if len(anio) == 2:
            anio = f"20{anio}"
        return f"{anio}-{m.group(2)}-{m.group(1)}"
    # DD de mes de YYYY (con espacios)
    m = re.match(r"(\d{1,2})\s+de\s+(\w+)\s+de\s+(\d{4})", texto, re.IGNORECASE)
    if m:
        mes = meses.get(m.group(2).lower(), "00")
        return f"{m.group(3)}-{mes}-{int(m.group(1)):02d}"
    # DDdeMESDEYYYY (texto fusionado sin espacios: "07demayode2026", "31demarzode2026")
    m = re.match(r"(\d{1,2})(de)(\w+?)(de)(\d{4})", texto, re.IGNORECASE)
    if m:
        mes = meses.get(m.group(3).lower(), "00")
        return f"{m.group(5)}-{mes}-{int(m.group(1)):02d}"
    return texto


def _md5_archivo(ruta: str) -> str:
    h = hashlib.md5()
    with open(ruta, 'rb') as f:
        for bloque in iter(lambda: f.read(65536), b''):
            h.update(bloque)
    return h.hexdigest()


def extraer_cif_pdf(texto: str) -> str | None:
    """
    Extrae el CIF/NIF de la comunidad del texto del PDF.
    El CIF aparece en todas las facturas, generalmente como:
      'NIF: H12345674', 'CIF / NIF: H12345674', 'H12345674'
    Formato CIF de comunidad: letra + 8 dígitos (ej: H12345674).
    """
    patrones = [
        r'NIF\s*/?\s*CIF[:\s]+([A-Z][0-9]{8})',
        r'CIF\s*/?\s*NIF[:\s]+([A-Z][0-9]{8})',
        r'NIF[:\s]+([A-Z][0-9]{8})',
        r'CIF[:\s]+([A-Z][0-9]{8})',
        r'\b([HEJG][0-9]{8})\b',  # H=cooperativa/comunidad, E=entidad, J/G=asociación
    ]
    for patron in patrones:
        m = re.search(patron, texto, re.IGNORECASE)
        if m:
            return m.group(1).upper()
    # CIF escrito con separadores («H-12.345.674»): se aceptan sólo los que
    # superan el dígito de control y son de entidades sin ánimo de lucro.
    from provider_registry import find_tax_ids
    for letras in ("H", "EJG"):
        for cif in find_tax_ids(texto):
            if cif[0] in letras:
                return cif
    return None


# ---------------------------------------------------------------------------
# EXTRACCIÓN LOCAL EN DOS FASES — resiliencia sin APIs ni dependencias externas
# ---------------------------------------------------------------------------

# ── Fase 1: anclas regex con keywords de alta especificidad ─────────────────
# Soportan separadores variados entre keyword y número (espacios, puntos, etc.)
_ANCLAS_REGEX_CAPA_B: dict[str, list[str]] = {
    "importe_total": [
        r"(?i)total\s+a\s+pagar[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)importe\s+total[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)total\s+factura[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)total\s+importe(?:\s+factura)?[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)(?:importe\s+a\s+)?(?:pagar|abonar)[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
    ],
    "consumo_kwh": [
        r"(?i)\bconsumo\s+(?:electricidad|gas(?:\s+natural)?)\s*:\s*(?P<valor>[\d.,]+)\s*kwh\b",
        r"(?i)\btotal\s+kwh\s*:\s*(?P<valor>[\d.,]+)",
        r"(?i)consumo\s+(?:total|activ[ao]|facturado)[\s:]*(?P<valor>[\d]{1,7}[.,]?[\d]{0,3})\s*kwh",
        r"(?i)energ[íi]a\s+(?:activa|consumida|total)[\s:]*(?P<valor>[\d]{1,7}[.,]?[\d]{0,3})\s*kwh",
        r"(?i)total\s+consumido[\s:]*(?P<valor>[\d]{1,7}[.,]?[\d]{0,3})\s*kwh",
    ],
    "consumo_m3": [
        r"(?i)\btotal\s+m[3³]\s*:\s*(?P<valor>[\d.,]+)",
        r"(?i)consumo\s+(?:real|total|gas|agua)[\s:]*(?P<valor>[\d]{1,7}[.,]?[\d]{0,3})\s*m[3³]",
        r"(?i)total\s+consumido[\s:]*(?P<valor>[\d]{1,7}[.,]?[\d]{0,3})\s*m[3³]",
        r"(?i)gas\s+natural[\s:]*(?P<valor>[\d]{1,7}[.,]?[\d]{0,3})\s*m[3³]",
    ],
    "iva": [
        r"(?i)iva\s*\(\s*\d{1,2}\s*%\s*\)[\s:\.•·]*(?:de\s+[\d.,]+[\s:\.•·]*)?(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)cuota\s+iva[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)total\s+iva[\s:\.•·]+(?:de\s+[\d.,]+[\s:\.•·]*)?(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
    ],
    "termino_fijo": [
        r"(?i)t[ée]rmino\s+fijo[\s:\.•·\"»)]*\)?[\s:\.•·]*(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)cuota\s+fija[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)potencia[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)disponibilidad[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
    ],
    "termino_variable": [
        r"(?i)t[ée]rmino\s+variable[\s:\.•·\"»)]*\)?[\s:\.•·]*(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)cuota\s+variable[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
        r"(?i)energ[íi]a[\s:\.•·]+(?P<valor>[\d]{1,7}(?:[.,][\d]{3})*[.,][\d]{2})",
    ],
}

# ── Fase 2: tesauro legal ────────────────────────────────────────────────────
# Solo keywords multi-palabra para evitar falsos positivos: "total" solo
# también aparece en "consumo total", "total kWh", etc.
_TESAURO_LEGAL: dict[str, list[str]] = {
    "importe_total": [
        "total a pagar",
        "importe total",
        "total factura",
        "total importe",
        "a pagar",
        "a abonar",
        "importe a pagar",
        "importe a abonar",
        "importe neto factura",
        "importe neto",
        "liquido a pagar",
        "total del periodo",
        "total periodo",
    ],
    "consumo_kwh": [
        "consumo total",
        "consumo activo",
        "consumo facturado",
        "energia activa",
        "energia consumida",
        "total kwh",
        "total consumido",
    ],
    "consumo_m3": [
        "consumo real",
        "consumo total",
        "consumo gas",
        "consumo agua",
        "total m3",
        "total consumido",
        "metros cubicos",
    ],
    "iva": [
        "cuota iva",
        "total iva",
        "iva normal",
        "iva repercutido",
    ],
    "termino_fijo": [
        "termino fijo",
        "cuota fija",
        "cuota de servicio",
        "disponibilidad",
        "potencia contratada",
    ],
    "termino_variable": [
        "termino variable",
        "cuota variable",
        "consumo facturado",
        "energia consumida",
    ],
}

# Patrón para extraer candidatos numéricos de una línea ya limpiada
_PAT_NUM_LINEA = re.compile(
    r"(?<!\d)"
    r"("
    r"\d{1,3}(?:\.\d{3})+,\d{2}"   # ES con miles: 1.234,56
    r"|"
    r"\d{1,7},\d{2,3}"              # ES sin miles: 145,20
    r"|"
    r"\d{1,3}(?:,\d{3})+\.\d{2}"   # US con miles: 1,234.56
    r"|"
    r"\d{1,7}\.\d{2,3}"             # US sin miles: 145.20
    r"|"
    r"\d{2,7}"                       # entero (min 2 digitos)
    r")"
    r"(?!\d)"
)


def _num_linea_a_float(s: str) -> float:
    """
    Convierte string numérico de línea a float para comparación heurística.
    Resuelve la ambigüedad del punto en '1.234' (miles ES = 1234 vs decimal = 1.234):
    si hay exactamente 3 dígitos tras el punto y no hay coma, se trata como miles.
    """
    t = s.strip()
    if "." in t and "," in t:
        if t.index(".") < t.index(","):
            t = t.replace(".", "")   # miles ES: "1.234,56" -> "1234,56"
        t = t.replace(",", ".")
    elif "," in t:
        t = t.replace(",", ".")      # decimal ES: "145,20" -> "145.20"
    elif "." in t:
        partes = t.split(".")
        if len(partes) == 2 and len(partes[1]) == 3:
            t = t.replace(".", "")   # miles sin decimal: "1.234" -> "1234"
    try:
        return float(t)
    except ValueError:
        return 0.0


def _extraer_numero_linea(linea: str) -> str | None:
    """
    Extrae el número más probable de una línea candidata (ya identificada por tesauro).

    Estrategia:
      1. Elimina secuencias de 3+ caracteres decorativos consecutivos iguales
         ('........', '--------', '=========') reemplazándolos por espacio.
         Resuelve formatos como:
           'Importe neto factura del periodo......... 145,20 Euros'
      2. Extrae todos los candidatos numéricos con _PAT_NUM_LINEA.
      3. Prioriza candidatos con exactamente 2 decimales (formato EUR estándar).
      4. Devuelve el de mayor valor (descarta precios unitarios, fechas
         fragmentadas como '01.01' = 1.01, porcentajes menores que el total).
    """
    limpia = re.sub(r'[.\-=_]{3,}', ' ', linea)
    numeros = _PAT_NUM_LINEA.findall(limpia)
    if not numeros:
        return None
    con_2dec = [n for n in numeros if re.search(r'[,.](\d{2})$', n)]
    candidatos = con_2dec if con_2dec else numeros
    return max(candidatos, key=_num_linea_a_float)


def _extraer_campo_capa_b(texto: str, campo: str) -> str | None:
    """
    Capa B local en dos fases — sin APIs ni dependencias externas.

    Fase 1 (anclas regex): patrones directos con keywords de alta especificidad.
      Ejemplo: 'TOTAL A PAGAR.....1.234,56 euros'
        -> el separador absorbe los puntos -> extrae '1.234,56'.

    Fase 2 (tesauro legal + segmentacion por lineas):
      Escanea el texto linea a linea. Cuando una linea contiene algun termino
      del tesauro del campo (keywords multi-palabra para evitar falsos positivos),
      limpia sus separadores decorativos y extrae el numero mayor con 2 decimales.
      Ejemplo: 'Importe neto factura del periodo......... 145,20 Euros'
        -> keyword 'importe neto factura' -> limpia '.........' -> extrae '145,20'.
    """
    # -- Fase 1: anclas regex --------------------------------------------------
    for patron in _ANCLAS_REGEX_CAPA_B.get(campo, []):
        m = re.search(patron, texto, re.IGNORECASE | re.MULTILINE)
        if m:
            try:
                return m.group("valor").strip()
            except IndexError:
                continue

    # -- Fase 2: tesauro + segmentacion por lineas ----------------------------
    # A nearby number alone gives no evidence of a physical unit.
    if campo in {"consumo_kwh", "consumo_m3"}:
        return None
    keywords = _TESAURO_LEGAL.get(campo, [])
    # Intentar primero las keywords mas largas (mas especificas)
    keywords_ord = sorted(keywords, key=len, reverse=True)

    for linea in texto.splitlines():
        linea_lower = linea.lower()
        for kw in keywords_ord:
            if kw in linea_lower:
                resultado = _extraer_numero_linea(linea)
                if resultado:
                    return resultado
                break  # keyword encontrada pero sin numero valido -> siguiente linea

    return None


# ---------------------------------------------------------------------------
# EXTRACCIÓN DE TEXTO
# ---------------------------------------------------------------------------

def _extraer_texto_pdf_con_columnas(ruta) -> str:
    """
    Extrae texto de un PDF reconstruyendo las líneas desde palabras individuales.
    Necesario para PDFs de doble columna (ej. facturas Endesa, Energía XXI) donde
    pdfplumber.extract_text() fusiona columnas adyacentes sin espacios.

    Estrategia:
      1. Extrae palabras con sus coordenadas x/y.
      2. Agrupa por y (misma línea) y ordena por x dentro de cada línea.
      3. Reconstruye el texto con espacios reales entre palabras.
    Si falla, cae al extract_text() clásico como respaldo.
    """
    import pdfplumber
    texto_total = []
    with pdfplumber.open(ruta) as pdf:
        for pag in pdf.pages:
            try:
                words = pag.extract_words(
                    x_tolerance=3, y_tolerance=3, keep_blank_chars=False
                )
                if not words:
                    # Página vacía o imagen — intentar extract_text
                    t = pag.extract_text()
                    if t:
                        texto_total.append(t)
                    continue

                # Agrupar palabras por línea (misma coordenada y)
                lineas: dict[float, list] = {}
                for w in words:
                    y = round(w["top"], 0)
                    lineas.setdefault(y, []).append((w["x0"], w["text"]))

                lineas_texto = []
                for y in sorted(lineas.keys()):
                    palabras_ord = sorted(lineas[y], key=lambda p: p[0])
                    lineas_texto.append("  ".join(p[1] for p in palabras_ord))
                texto_total.append("\n".join(lineas_texto))

            except Exception:
                # Fallback página a página
                t = pag.extract_text()
                if t:
                    texto_total.append(t)

    return "\n".join(texto_total)


def _colapsar_espacios(texto: str) -> str:
    """
    Colapsa espacios/tabs repetidos a uno solo, preservando saltos de línea.

    _extraer_texto_pdf_con_columnas reconstruye cada línea uniendo palabras
    con DOBLE espacio ("  ".join(...)) para separar visualmente columnas.
    Los regex de proveedores.json que usan "\\s+" toleran esto sin problema,
    pero los que tienen un espacio literal simple entre palabras clave
    (ej. "Fecha Factura[:\\s]+...") nunca matchean contra "Fecha  Factura:",
    y el campo queda silenciosamente en None. Se normaliza aquí, una vez,
    para que todo el texto que ve el resto del módulo tenga espaciado simple.
    """
    return re.sub(r"[ \t]{2,}", " ", texto)


def _normalizar_decimales_ocr(texto: str) -> str:
    """Recupera céntimos cuando OCR sustituye la coma por un espacio.

    Solo se toca una cifra seguida del símbolo de euro, por ejemplo
    ``6.279 49€``. No se alteran espacios normales ni escalas de gráficas.
    """
    return re.sub(
        r"(\d{1,3}(?:\.\d{3})*)[ \u00a0\u202f](\d{2}[ \u00a0\u202f]*(?:€|�))",
        r"\1,\2",
        texto,
    )


def _pdf_probablemente_escaneado(ruta: Path) -> bool:
    """Detecta rápidamente PDFs de imagen sin capa tipográfica utilizable.

    Pdfplumber puede tardar mucho intentando descomponer páginas escaneadas
    complejas. Un PDF que contiene imágenes pero no fuentes ni mapa Unicode se
    envía directamente a OCR; la comprobación es binaria y no interpreta el
    documento completo.
    """
    if ruta.suffix.lower() != ".pdf" or zipfile.is_zipfile(ruta):
        return False
    try:
        with ruta.open("rb") as archivo:
            contenido = archivo.read(2 * 1024 * 1024)
    except OSError:
        return False
    return b"/Image" in contenido and b"/Font" not in contenido and b"/ToUnicode" not in contenido


def extraer_texto(ruta_archivo: str) -> str:
    """
    Extrae todo el texto de un archivo.
    Soporta:
      - ZIP con páginas N.txt (formato Meditrade actual)
      - PDF clásico con columnas: usa extracción por palabras para preservar espacios
      - PDF clásico simple: fallback a extract_text()
    """
    ruta = Path(ruta_archivo)

    # — Formato ZIP con páginas .txt —
    if zipfile.is_zipfile(ruta):
        texto_total = []
        with zipfile.ZipFile(ruta) as z:
            nombres = sorted(
                [n for n in z.namelist() if n.endswith(".txt")],
                key=lambda x: int(x.replace(".txt", "")) if x.replace(".txt", "").isdigit() else 99
            )
            for nombre in nombres:
                with z.open(nombre) as f:
                    texto_total.append(f.read().decode("utf-8", errors="replace"))
        return _colapsar_espacios("\n".join(texto_total))

    # — PDF: primero intentar extracción por palabras (mejor para columnas) —
    try:
        import pdfplumber
        texto = _extraer_texto_pdf_con_columnas(ruta)
        if texto.strip():
            return _colapsar_espacios(texto)
    except Exception:
        pass

    # — Fallback: extract_text() clásico —
    try:
        import pdfplumber
        texto_total = []
        with pdfplumber.open(ruta) as pdf:
            for pag in pdf.pages:
                t = pag.extract_text()
                if t:
                    texto_total.append(t)
        return _colapsar_espacios("\n".join(texto_total))
    except Exception:
        pass

    return ""


# ---------------------------------------------------------------------------
# IDENTIFICACIÓN DE PROVEEDOR
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class OCRResult:
    """Resultado legible por la interfaz del intento de OCR de una fuente."""

    text: str
    status: str
    detail: str
    language: str | None = None
    preprocessing: tuple[str, ...] = ()
    field_regions: tuple[dict, ...] = ()


def _tesseract_executable() -> str | None:
    """Localiza un motor existente sin exigir instalaciones al usuario."""
    candidates = [
        shutil.which("tesseract"),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    ]
    return next((candidate for candidate in candidates if candidate and os.path.exists(candidate)), None)


# Sitios donde suele acabar Poppler en Windows. WinGet no lo añade al PATH y
# cada versión cambia el nombre de su carpeta, así que se buscan todos los
# repartos habituales (WinGet, Chocolatey, Scoop e instalaciones a mano) en vez
# de una sola ruta. POPPLER_PATH manda sobre todos ellos.
_PATRONES_POPPLER = (
    r"%LOCALAPPDATA%\Microsoft\WinGet\Packages\*Poppler*\**\bin",
    r"%LOCALAPPDATA%\Microsoft\WinGet\Links",
    r"%ProgramData%\chocolatey\lib\poppler\tools\**\bin",
    r"%USERPROFILE%\scoop\apps\poppler\current\bin",
    r"%USERPROFILE%\scoop\apps\poppler\current\Library\bin",
    r"%ProgramFiles%\poppler*\**\bin",
    r"%ProgramFiles(x86)%\poppler*\**\bin",
    r"C:\poppler*\**\bin",
)


def poppler_candidatos() -> list[str]:
    """Carpetas donde se ha buscado Poppler, en orden de preferencia."""
    if sys.platform != "win32":
        return []
    import glob

    encontrados = []
    for patron in _PATRONES_POPPLER:
        ruta = os.path.expandvars(patron)
        if "%" in ruta:      # una variable de entorno que no existe en este equipo
            continue
        for candidato in sorted(glob.glob(ruta, recursive=True), reverse=True):
            if candidato not in encontrados and os.path.isdir(candidato):
                encontrados.append(candidato)
    return encontrados


def _poppler_path() -> str | None:
    """Carpeta de Poppler, o None si ya está accesible desde el PATH."""
    from app_paths import ApplicationPaths
    bundled = ApplicationPaths.resolve().resources / "poppler" / "bin"
    if (bundled / "pdftoppm.exe").is_file():
        return str(bundled)
    manual = os.environ.get("POPPLER_PATH")
    if manual and os.path.isdir(manual):
        return manual
    if shutil.which("pdftoppm"):
        return None          # el PATH ya lo resuelve
    for candidato in poppler_candidatos():
        if os.path.isfile(os.path.join(candidato, "pdftoppm.exe")):
            return candidato
    return None


def diagnostico_poppler() -> str:
    """Texto para el usuario cuando no se encuentra Poppler."""
    if shutil.which("pdftoppm"):
        return "Poppler está en el PATH."
    candidatos = poppler_candidatos()
    if not candidatos:
        return (
            "No se ha encontrado Poppler. Instálalo con «winget install "
            "oschwartz10612.Poppler» y reinicia la aplicación, o indica su "
            "carpeta bin en la variable de entorno POPPLER_PATH."
        )
    return (
        "Se han encontrado estas carpetas pero ninguna contiene pdftoppm.exe: "
        + "; ".join(candidatos[:3])
        + ". Indica la carpeta bin correcta en la variable POPPLER_PATH."
    )


@lru_cache(maxsize=1)
def _rapidocr_engine():
    from rapidocr import RapidOCR
    # Varios lectores pueden coincidir al importar un lote. Cada uno comparte dos hilos de inferencia.
    return RapidOCR(params={"EngineConfig.onnxruntime.intra_op_num_threads": 2,
                            "EngineConfig.onnxruntime.inter_op_num_threads": 1})


class _RapidText(str):
    def __new__(cls, text, recognition):
        value = super().__new__(cls, text)
        value.recognition = recognition
        return value


def _read_scanned_page(path, image, page):
    from scan_preprocessing import best_ocr, inspect_invoice_regions
    originals = []

    def read(candidate):
        text = _rapidocr_text(path, candidate)
        if candidate is image:
            originals.append(getattr(text, 'recognition', None))
        return text

    choice = best_ocr(image, read)
    regions = inspect_invoice_regions(image, originals[0] if originals else None, page,
                                      lambda crop: _rapidocr_text(path, crop))
    return choice, tuple(regions)


def _rapidocr_text(ruta_archivo: str, source: object | None = None) -> str:
    """Lee una imagen de portada con RapidOCR sin exponer su API a la UI."""
    try:
        result = _rapidocr_engine()(source if source is not None else ruta_archivo)
        lines = getattr(result, "txts", ()) or ()
        return _RapidText("\n".join(str(line).strip() for line in lines if str(line).strip()), result)
    except Exception:
        return ""


def _detalle_render(error: object) -> str:
    """Traduce el fallo de pdf2image a algo accionable.

    "Unable to get page count. Is poppler installed and in PATH?" no le dice
    al gestor qué tiene que hacer, y es el fallo más común: Poppler instalado
    pero en una carpeta que la aplicación no mira.
    """
    texto = str(error)
    if "poppler" in texto.lower():
        return f"{texto} {diagnostico_poppler()}"
    return texto



def extraer_texto_ocr_con_diagnostico(ruta_archivo: str) -> OCRResult:
    """Intenta OCR de portada y conserva una causa concreta cuando no puede.

    La aplicación no pide al gestor que instale nada: el diagnóstico se usa
    para decidir si revisar el documento, corregir una imagen ilegible o
    comunicar una incidencia técnica al soporte del despacho.
    """
    # La imagen de la portada se comparte entre RapidOCR y Tesseract. Así el
    # segundo sólo es un respaldo y no duplica el renderizado del PDF.
    cover_images = None
    cover_render_error = None
    if Path(ruta_archivo).suffix.lower() == ".pdf":
        try:
            from pdf2image import convert_from_path
            cover_images = convert_from_path(
                ruta_archivo, dpi=200, poppler_path=_poppler_path(), first_page=1, last_page=1,
            )
        except Exception as exc:
            cover_render_error = exc

    choice = None
    regions = ()
    if cover_render_error:
        rapidocr_text = ""
    elif cover_images:
        # Se compara el original con la imagen enderezada/limpiada y se usa la
        # que da más fechas, importes y CIF: una portada legible no empeora.
        choice, regions = _read_scanned_page(ruta_archivo, cover_images[0], 1)
        rapidocr_text = str(choice.text)
    else:
        rapidocr_text = _rapidocr_text(ruta_archivo, None)
    if rapidocr_text.strip():
        return OCRResult(
            text=_normalizar_decimales_ocr(rapidocr_text), status="rapidocr",
            detail="OCR integrado aplicado a la portada." + (f" {choice.summary}" if choice else ""),
            preprocessing=choice.steps if choice else (), field_regions=regions,
        )

    try:
        from pdf2image import convert_from_path
        import pytesseract
    except ImportError:
        return OCRResult(
            text="", status="dependencies_unavailable",
            detail="El componente de lectura de documentos escaneados no está disponible en esta instalación.",
        )

    engine = _tesseract_executable()
    if not engine:
        return OCRResult(
            text="", status="engine_unavailable",
            detail="No se encontró el motor OCR local para leer esta imagen escaneada.",
        )
    pytesseract.pytesseract.tesseract_cmd = engine

    try:
        languages = set(pytesseract.get_languages(config=""))
    except Exception as exc:
        return OCRResult(
            text="", status="engine_unavailable",
            detail=f"No se pudo iniciar el motor OCR local: {exc}",
        )
    language = "spa" if "spa" in languages else "eng" if "eng" in languages else None
    if language is None:
        return OCRResult(
            text="", status="language_unavailable",
            detail="El motor OCR no dispone de un idioma de lectura compatible para este documento.",
        )

    if cover_render_error is not None:
        return OCRResult(
            text="", status="render_or_ocr_failed",
            detail=f"No se pudo leer la portada escaneada: {_detalle_render(cover_render_error)}", language=language,
        )

    try:
        # Los datos decisivos de una factura están en portada. Limitar el OCR
        # evita que un anexo de muchas páginas bloquee la interfaz durante
        # minutos; si la portada no basta, el documento queda para revisión.
        imagenes = cover_images
        if imagenes is None:
            imagenes = convert_from_path(
                ruta_archivo, dpi=200, poppler_path=_poppler_path(), first_page=1, last_page=1,
            )
        from scan_preprocessing import best_ocr
        partes = []
        pasos: tuple[str, ...] = ()
        for img in imagenes:
            # Los recibos municipales y de suministros suelen tener varias
            # cajas de importes. PSM 6 conserva etiqueta y cifra en la misma
            # línea, a diferencia del modo automático que separa columnas.
            ocr_config = "--psm 6"
            elegido = best_ocr(img, lambda image: pytesseract.image_to_string(
                image, lang=language, config=ocr_config))
            partes.append(elegido.text)
            pasos = pasos or elegido.steps
    except Exception as exc:
        return OCRResult(
            text="", status="render_or_ocr_failed",
            detail=f"No se pudo leer la portada escaneada: {_detalle_render(exc)}", language=language,
        )

    text = _normalizar_decimales_ocr("\n".join(partes))
    if not text.strip():
        return OCRResult(
            text="", status="no_text",
            detail="El OCR no obtuvo texto legible de la primera página.", language=language,
        )
    return OCRResult(
        text=text, status="ok", language=language, preprocessing=pasos,
        detail="OCR aplicado a la portada." + (f" Imagen preparada: {', '.join(pasos)}." if pasos else ""),
    )


def extraer_texto_ocr(ruta_archivo: str) -> str:
    """Compatibilidad: devuelve sólo el texto del OCR de portada."""
    return extraer_texto_ocr_con_diagnostico(ruta_archivo).text


def extraer_detalle_pagina_ocr(path, page, *, dpi=300):
    from pdf2image import convert_from_path
    try:
        images = convert_from_path(str(path), dpi=dpi, poppler_path=_poppler_path(), first_page=page, last_page=page)
    except Exception as error:
        return OCRResult('', 'render_or_ocr_failed', _detalle_render(error))
    if not images:
        return OCRResult('', 'no_text', 'Página sin imagen')
    choice, regions = _read_scanned_page(str(path), images[0], page)
    text = _normalizar_decimales_ocr(str(choice.text))
    return OCRResult(text, 'rapidocr' if text.strip() else 'no_text', choice.summary, preprocessing=choice.steps, field_regions=regions)


def extraer_texto_paginas_ocr(
    ruta_archivo: str, first_page: int, last_page: int, *, dpi: int = 300,
) -> str:
    """OCR dirigido para anexos con el detalle contable de una factura.

    La portada sigue siendo el camino rápido. Algunos proveedores reservan
    el consumo y el desglose fijo/variable para la segunda página. Este lector
    sólo se activa desde esos perfiles y su resultado se cachea después.
    """
    if Path(ruta_archivo).suffix.lower() != ".pdf":
        return ""
    try:
        from pdf2image import convert_from_path

        images = convert_from_path(
            ruta_archivo,
            dpi=dpi,
            poppler_path=_poppler_path(),
            first_page=first_page,
            last_page=last_page,
        )
    except Exception:
        return ""
    from scan_preprocessing import best_ocr
    parts = [best_ocr(image, lambda page: _rapidocr_text(ruta_archivo, page)).text for image in images]
    return _normalizar_decimales_ocr("\n".join(part for part in parts if part.strip()))


def _extraer_texto_contador_agua_ocr(ruta_archivo: str) -> str:
    """Relee a mayor resolución la franja del contador de un recibo de agua.

    La portada completa a 200 dpi basta para proveedor, factura e importe,
    pero la tabla de lecturas usa una tipografía mucho menor. Este segundo
    pase sólo se ejecuta para Agua Zaragoza cuando falta alguna de las dos
    fechas obligatorias.
    """
    if Path(ruta_archivo).suffix.lower() != ".pdf":
        return ""
    try:
        from pdf2image import convert_from_path
        from PIL import ImageOps

        images = convert_from_path(
            ruta_archivo,
            dpi=350,
            poppler_path=_poppler_path(),
            first_page=1,
            last_page=1,
        )
        if not images:
            return ""
        image = images[0]
        counter_region = image.crop((
            0,
            int(image.height * 0.40),
            image.width,
            int(image.height * 0.90),
        ))
        counter_region = ImageOps.autocontrast(counter_region.convert("L"))
    except Exception:
        return ""

    rapid_text = _rapidocr_text(ruta_archivo, counter_region)
    if re.search(r"(?i)lectura\s+anterior", rapid_text) and re.search(
        r"(?i)[uú�]?ltima\s+lectura", rapid_text,
    ):
        return _normalizar_decimales_ocr(rapid_text)

    try:
        import pytesseract

        engine = _tesseract_executable()
        if not engine:
            return rapid_text
        pytesseract.pytesseract.tesseract_cmd = engine
        languages = set(pytesseract.get_languages(config=""))
        language = "spa" if "spa" in languages else "eng" if "eng" in languages else None
        if language is None:
            return rapid_text
        text = pytesseract.image_to_string(
            counter_region, lang=language, config="--psm 6",
        )
        return _normalizar_decimales_ocr(text or rapid_text)
    except Exception:
        return rapid_text


def _normalizar_firma_proveedor(value: str) -> str:
    """Normaliza firmas para resistir tildes, huecos y la O leída como cero."""
    decomposed = unicodedata.normalize("NFKD", value.upper())
    ascii_text = "".join(char for char in decomposed if not unicodedata.combining(char))
    return re.sub(r"[^A-Z0-9]+", "", ascii_text.replace("0", "O"))


def _firma_literal_normalizada(firma: str) -> str | None:
    if re.search(r"[\\^$*+?{}\[\]|()]", firma):
        return None
    return _normalizar_firma_proveedor(firma)


def _firma_coincide(firma: str, texto: str, nombre_archivo: str) -> bool:
    if re.search(firma, texto, re.IGNORECASE):
        return True
    normalized_signature = _firma_literal_normalizada(firma)
    if normalized_signature is None:
        return False
    return normalized_signature in _normalizar_firma_proveedor(texto + " " + nombre_archivo)


def identificar_proveedor(texto: str, nombre_archivo: str, proveedores: dict) -> tuple[str, dict] | tuple[None, None]:
    """
    Devuelve (clave_proveedor, config_proveedor) o (None, None).

    Lógica especial por familia:
    - METRIGEST_ACS vs METRIGEST_CALEF: por tipo de lectura en el texto
    - ENDESA_LUZ_COMUNIDAD: acepta CUPS con sufijos RR0F o PS0F
    - ENERGIAXXI_BOMBA: solo CUPS con sufijo DY0F
    - Resto: selecciona la coincidencia más específica; si hay empate, pide revisión
    """
    texto_up = texto.upper()
    candidates: list[tuple[int, str, dict]] = []

    for clave, config in proveedores["proveedores"].items():
        # Firma de exclusión: si el texto contiene este patrón, saltar este proveedor
        exclusion = config.get("firma_exclusion")
        if exclusion and re.search(exclusion, texto, re.IGNORECASE):
            continue

        firmas = config.get("firmas_identificacion", [])
        matched = [firma for firma in firmas if _firma_coincide(firma, texto, nombre_archivo)]
        if not matched:
            continue
        firmas_requeridas = config.get("firmas_requeridas", [])
        if any(not _firma_coincide(requerida, texto, nombre_archivo)
               for requerida in firmas_requeridas):
            continue

        # — Metrigest: ACS vs Calefacción —
        if "METRIGEST" in clave:
            primera_pagina = unicodedata.normalize("NFKD", texto_up[:700]).encode("ascii", "ignore").decode()
            if "CALEF" in clave and "CALEFACCION" not in primera_pagina:
                continue
            if "ACS" in clave and ("ACS" not in primera_pagina or "CALEFACCION" in primera_pagina):
                continue

        # — Endesa luz (mercado libre): CUPS sufijo RR0F o PS0F —
        if "ENDESA_LUZ" in clave and config.get("cups_sufijos_validos"):
            m = re.search(r"CUPS[):\s]+(?P<cups>ES\w+)", texto, re.IGNORECASE)
            if not m:
                continue
            cups = m.group("cups").upper()
            sufijos = config.get("cups_sufijos_validos", ["RR0F", "PS0F"])
            if not any(s in cups for s in sufijos):
                continue

        # — Energía XXI (bomba incendios): CUPS sufijo DY0F —
        if "ENERGIAXXI" in clave:
            m = re.search(r"CUPS[):\s]+(?P<cups>ES\w+)", texto, re.IGNORECASE)
            if not m or "DY0F" not in m.group("cups").upper():
                continue

        candidates.append((len(matched) + len(firmas_requeridas), clave, config))

    if not candidates:
        return None, None
    best_score = max(candidate[0] for candidate in candidates)
    winners = [candidate for candidate in candidates if candidate[0] == best_score]
    if len(winners) != 1:
        return None, None
    _score, clave, config = winners[0]
    return clave, config


# ---------------------------------------------------------------------------
# EXTRACCIÓN DE CAMPOS — FACTURAS
# ---------------------------------------------------------------------------

def _extraer_campo(texto: str, patron: str) -> str | None:
    """Aplica un regex con grupo named 'valor' y devuelve el match o None."""
    try:
        m = re.search(patron, texto, re.IGNORECASE | re.MULTILINE)
        if m:
            return m.group("valor").strip()
    except Exception:
        pass
    return None


def _extraer_campo_preferido(texto: str, patron: str, alternativos: list[str]) -> str | None:
    """Extrae primero los patrones más fiables configurados por proveedor.

    Algunos PDF incluyen gráficas entre una etiqueta y el importe. Un patrón
    específico que exige un valor monetario completo evita interpretar la
    escala de esa gráfica como el total de la factura, sin alterar el rescate
    genérico que usan los formatos simples.
    """
    for alternativo in alternativos:
        valor = _extraer_campo(texto, alternativo)
        if valor:
            return valor
    return _extraer_campo(texto, patron)


_PAT_RANGO_FECHAS_CAPA_B = [
    # "del 1 al 30 de Abril de 2026" (Lebal y similares)
    re.compile(
        r"(?i)del\s+(?P<d1>\d{1,2})\s+al\s+(?P<d2>\d{1,2})\s+de\s+(?P<mes>\w+)\s+de\s+(?P<anio>\d{4})"
    ),
    # "Periodo facturado ... 25/07/2025 - 27/08/2025" (rango explicito con contexto)
    re.compile(
        r"(?i)(?:periodo|facturad[oa]|consumo|desde)[^\n]{0,40}?"
        r"(?P<f1>\d{2}[./]\d{2}[./]\d{2,4})\s*(?:-|a|al)\s*(?P<f2>\d{2}[./]\d{2}[./]\d{2,4})"
    ),
]


def _extraer_rango_fechas_capa_b(texto: str) -> tuple[str, str] | None:
    """
    Rescate genérico de fecha_inicio/fecha_fin cuando el proveedor no tiene
    regex propio o el regex propio no matcheó. Cubre el formato en prosa
    'del D al D2 de MES de AAAA' y rangos explícitos 'DD/MM/AAAA - DD/MM/AAAA'
    cerca de una palabra clave de periodo (evita falsos positivos con
    números de factura o cuentas bancarias que también tienen guiones).
    """
    m = _PAT_RANGO_FECHAS_CAPA_B[0].search(texto)
    if m:
        mes, anio = m.group("mes"), m.group("anio")
        ini = _normalizar_fecha(f"{m.group('d1')} de {mes} de {anio}")
        fin = _normalizar_fecha(f"{m.group('d2')} de {mes} de {anio}")
        return ini, fin

    m = _PAT_RANGO_FECHAS_CAPA_B[1].search(texto)
    if m:
        return _normalizar_fecha(m.group("f1")), _normalizar_fecha(m.group("f2"))

    return None


def _extraer_rango_mes_facturado(texto: str, patron: str) -> tuple[str, str] | None:
    """Convierte un mes facturado explícito en el rango completo del mes.

    El patrón pertenece al perfil del proveedor y debe aportar los grupos
    ``anio`` y ``mes``. Así sólo se infiere un período cuando el documento
    realmente declara el mes que se está facturando.
    """
    try:
        match = re.search(patron, texto, re.IGNORECASE)
    except re.error:
        return None
    if match is None:
        return None
    anio = match.group("anio")
    mes = match.group("mes").lower()
    mes_num = _MESES_NUM.get(mes)
    if not mes_num:
        return None
    ultimo_dia = calendar.monthrange(int(anio), mes_num)[1]
    return f"{anio}-{mes_num:02d}-01", f"{anio}-{mes_num:02d}-{ultimo_dia:02d}"


def _fecha_iso_valida(valor: object) -> bool:
    try:
        datetime.strptime(str(valor), "%Y-%m-%d")
    except (TypeError, ValueError):
        return False
    return True


def extraer_datos_factura(texto: str, config: dict) -> dict:
    """
    Extrae los campos de una factura con estrategia en tres capas:
      Capa A — regex del proveedor (proveedores.json)      → intento específico
      Capa B — anclas genéricas por palabras clave legales → si A falla en críticos
      Capa C — LLM Gemini API (GEMINI_API_KEY en entorno)  → último recurso
    """
    texto = re.sub(r"[-−][^\S\r\n]*(?=\d+[.,]\d{2}\b)", "-", texto)
    regex = config.get("regex", {})
    regex_preferidos = config.get("regex_preferidos", {})
    campos_con_puntos_millares = set(config.get("campos_con_puntos_millares", []))
    tiene_decorativos = config.get("importe_tiene_puntos_decorativos", False)
    datos: dict = {}

    # ── Capa A: regex del proveedor ──────────────────────────────────────────
    for campo, patron in regex.items():
        if campo.startswith("linea_"):
            continue  # campos especiales de Ríos, se tratan aparte
        datos[campo] = _extraer_campo_preferido(
            texto, patron, regex_preferidos.get(campo, [])
        )

    # ── Capas B y C: solo para campos críticos que Capa A no encontró ────────
    # Si el proveedor usa puntos decorativos, importe_total se maneja
    # con _limpiar_importe_decorativo más abajo — excluirlo aquí.
    _criticos = [c for c in ["importe_total", "consumo_kwh", "consumo_m3",
                              "iva", "termino_fijo", "termino_variable"]
                 if not (c == "importe_total" and tiene_decorativos)]

    _fallos_a = [c for c in _criticos if not datos.get(c)]
    if _fallos_a:
        for campo in _fallos_a:
            val_b = _extraer_campo_capa_b(texto, campo)
            if val_b:
                datos[campo] = val_b

    # Un abono puede conservar las mismas etiquetas con importes negativos.
    for key, label in (("termino_fijo", r"potencia|t[ée]rmino fijo|cuota fija"),
                       ("termino_variable", r"energ[íi]a|t[ée]rmino variable|cuota variable"),
                       ("importe_total", r"total(?: factura)?|importe total|total a pagar")):
        signed = set(re.findall(
            rf"(?im)^[ \t]*(?:{label})[ \t:.·]*(-\d[\d.,]*[.,]\d{{2}})[ \t]*(?:€|EUR\b|$)", texto))
        if len(signed) == 1 and not datos.get(key):
            datos[key] = signed.pop()

    # ── Normalizar fechas ─────────────────────────────────────────────────────
    for campo_fecha in ["fecha_factura", "fecha_inicio", "fecha_fin"]:
        if datos.get(campo_fecha):
            datos[campo_fecha] = _normalizar_fecha(datos[campo_fecha])

    # ── Rescate genérico de periodo si fecha_inicio/fecha_fin siguen vacías ──
    if not datos.get("fecha_inicio") or not datos.get("fecha_fin"):
        rango = _extraer_rango_fechas_capa_b(texto)
        if rango:
            if not datos.get("fecha_inicio"):
                datos["fecha_inicio"] = rango[0]
            if not datos.get("fecha_fin"):
                datos["fecha_fin"] = rango[1]

    # Algunos servicios de lectura sólo imprimen el mes facturado. El perfil
    # declara su ancla para no confundirlo con cualquier mes citado en el PDF.
    if not datos.get("fecha_inicio") or not datos.get("fecha_fin"):
        patron_mes = config.get("regex_periodo_mes_facturado")
        rango = _extraer_rango_mes_facturado(texto, patron_mes) if patron_mes else None
        if rango:
            datos["fecha_inicio"] = datos.get("fecha_inicio") or rango[0]
            datos["fecha_fin"] = datos.get("fecha_fin") or rango[1]

    # Los perfiles de gastos sin período de prestación se imputan por fecha de
    # factura, pero sólo cuando la configuración lo declara explícitamente.
    if (
        config.get("periodo_por_fecha_factura")
        and _fecha_iso_valida(datos.get("fecha_factura"))
    ):
        datos["fecha_inicio"] = datos.get("fecha_inicio") or datos["fecha_factura"]
        datos["fecha_fin"] = datos.get("fecha_fin") or datos["fecha_factura"]

    # ── Normalizar números ────────────────────────────────────────────────────
    # Los proveedores con puntos decorativos (ENVAC) también los intercalan en
    # el IVA, no solo en importe_total — mismo tratamiento para ambos campos.
    _campos_decorativos = ("importe_total", "iva") if tiene_decorativos else ()
    for campo_num in ["consumo_m3", "consumo_kwh", "termino_fijo", "termino_variable",
                      "impuestos", "iva", "importe_total"]:
        if campo_num in _campos_decorativos:
            patron_imp = config.get("regex", {}).get(campo_num, "")
            datos[campo_num] = _limpiar_importe_decorativo(texto, patron_imp) if patron_imp else 0.0
        elif datos.get(campo_num):
            datos[campo_num] = _limpiar_numero(
                datos[campo_num], campo_num in campos_con_puntos_millares
            )
        else:
            datos[campo_num] = None if campo_num in {"consumo_m3", "consumo_kwh", "termino_fijo", "termino_variable"} else 0.0

    # ── Días facturados como entero ───────────────────────────────────────────
    if datos.get("dias_facturados"):
        try:
            datos["dias_facturados"] = int(datos["dias_facturados"])
        except ValueError:
            datos["dias_facturados"] = None

    # ── Campos derivados ──────────────────────────────────────────────────────
    quantities = [("kWh", datos["consumo_kwh"]), ("m3", datos["consumo_m3"])]
    if str(config.get("unidad_consumo")).lower() in {"m3", "m³"}:
        quantities.reverse()
    unit, quantity = next(((u, q) for u, q in quantities if q is not None), (None, None))
    datos["consumo_total"] = quantity
    datos["unidad_consumo"] = unit or config.get("unidad_consumo")
    datos["tipo_suministro"] = config.get("tipo_suministro")
    datos["proveedor"] = config.get("nombre_display")

    return datos


# ---------------------------------------------------------------------------
# EXTRACCIÓN ESPECIAL — RÍOS RENOVABLES
# ---------------------------------------------------------------------------

_MESES_NUM = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12,
    "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
    "jul": 7, "ago": 8, "sep": 9, "sept": 9, "oct": 10, "nov": 11, "dic": 12,
}


def _rango_mes_texto(texto: str, anio: str) -> tuple[str, str] | None:
    """
    Ríos Renovables no imprime fechas de inicio/fin, solo 'mes <nombre>'
    (ej. 'Lectura contadores mes febrero ACS'). Se infiere el rango como
    el mes completo, usando el año de fecha_factura.
    """
    m = re.search(r"(?i)mes\s+(\w+)", texto)
    if not m or not anio or not anio.isdigit():
        return None
    mes_num = _MESES_NUM.get(m.group(1).lower())
    if not mes_num:
        return None
    ultimo_dia = calendar.monthrange(int(anio), mes_num)[1]
    return f"{anio}-{mes_num:02d}-01", f"{anio}-{mes_num:02d}-{ultimo_dia:02d}"


def extraer_datos_rios(texto: str, config: dict) -> dict:
    """Extrae datos de factura de Ríos Renovables (lectura de contadores)."""
    datos = extraer_datos_factura(texto, config)

    # Extraer líneas de ACS y Calef individualmente
    for campo in ["linea_acs", "linea_calef"]:
        patron = config["regex"].get(campo, "")
        if patron:
            m = re.search(patron, texto, re.IGNORECASE)
            if m:
                datos[campo] = {
                    "unidades": _limpiar_numero(m.group("unidades")),
                    "precio":   _limpiar_numero(m.group("precio")),
                    "importe":  _limpiar_numero(m.group("importe")),
                }

    # El periodo no viene como fecha explícita, solo "mes <nombre>" — se
    # infiere el mes completo usando el año de fecha_factura.
    if not datos.get("fecha_inicio") or not datos.get("fecha_fin"):
        anio = None
        if datos.get("fecha_factura"):
            m_anio = re.match(r"(\d{4})", datos["fecha_factura"])
            if m_anio:
                anio = m_anio.group(1)
        rango = _rango_mes_texto(texto, anio) if anio else None
        if rango:
            datos["fecha_inicio"] = datos.get("fecha_inicio") or rango[0]
            datos["fecha_fin"] = datos.get("fecha_fin") or rango[1]

    return datos


# ---------------------------------------------------------------------------
# EXTRACCIÓN ESPECIAL — OFICINA MUNICIPAL DEL AGUA (ZARAGOZA)
# ---------------------------------------------------------------------------

# La factura del Ayuntamiento factura abastecimiento y saneamiento (Ecociudad)
# como dos bloques independientes, cada uno con su propia cuota fija, cuota
# variable e IVA. Un regex de un solo match solo capturaba el primer bloque
# (abastecimiento) y perdía saneamiento por completo. Aquí se suman ambos.
_PAT_AGUA_ZGZ_CUOTA_FIJA = re.compile(
    r"(?is)cuota\s+fija(?:\s+ecociudad\s+zaragoza)?"
    r"(?:(?!cuota\s+variable).){0,350}?Importe\s*\([^)]*\)\s*"
    r"(?P<dias>\d+)\s+[\d.,]+\s+(?P<valor>[\d.,]+)",
    re.DOTALL,
)
# El OCR a veces lee «varíable»: la tilde no puede hacer perder el bloque.
_PAT_AGUA_ZGZ_CUOTA_VARIABLE = re.compile(r"(?i)Total\s+cuota\s+var[iíì]able\s+(?P<valor>[\d.,]+)")
_PAT_AGUA_ZGZ_TOTAL_BLOQUE = re.compile(
    r"(?i)Total\s+(?:abastecimiento|saneamiento)\s+(?P<valor>\d+,\d{2})\s+\(Cuota\s+fija"
)
_PAT_AGUA_ZGZ_IVA = re.compile(r"(?i)IVA\s*\(\d+%\)\s*de\s*[\d.,]+\s+(?P<valor>[\d.,]+)")


def extraer_datos_agua_zaragoza(texto: str, config: dict) -> dict:
    """Extrae datos de la factura de la Oficina Municipal del Agua, sumando
    los bloques de abastecimiento y saneamiento (Ecociudad Zaragoza)."""
    datos = extraer_datos_factura(texto, config)

    fijos = [_limpiar_numero(m.group("valor")) for m in _PAT_AGUA_ZGZ_CUOTA_FIJA.finditer(texto)]
    variables = [_limpiar_numero(m.group("valor")) for m in _PAT_AGUA_ZGZ_CUOTA_VARIABLE.finditer(texto)]
    ivas = [_limpiar_numero(m.group("valor")) for m in _PAT_AGUA_ZGZ_IVA.finditer(texto)]
    totales = [_limpiar_numero(m.group("valor")) for m in _PAT_AGUA_ZGZ_TOTAL_BLOQUE.finditer(texto)]
    if fijos and len(variables) < len(fijos) and len(totales) == len(fijos):
        # Cada bloque declara su total (cuota fija + cuota variable): si el OCR
        # pierde una cuota variable se recupera restando la fija de su total.
        variables = [round(total - fijo, 2) for total, fijo in zip(totales, fijos)]
    elif variables and len(fijos) < len(variables) and len(totales) == len(variables):
        # Lo mismo cuando la perdida es una cuota fija.
        fijos = [round(total - variable, 2) for total, variable in zip(totales, variables)]

    if fijos:
        datos["termino_fijo"] = sum(fijos)
    if variables:
        datos["termino_variable"] = sum(variables)
    if ivas:
        datos["iva"] = sum(ivas)

    # El libro reparte importes con IVA incluido. El recibo imprime las cuotas
    # de Ayuntamiento y Ecociudad antes de IVA, de modo que ambas se escalan
    # con el total realmente cobrado para que reconcilien hasta el céntimo.
    base = float(datos.get("termino_fijo") or 0) + float(
        datos.get("termino_variable") or 0
    )
    total = float(datos.get("importe_total") or 0)
    if base > 0 and total > 0 and fijos and len(variables) == len(fijos):
        factor = total / base
        datos["termino_fijo"] = round(float(datos["termino_fijo"]) * factor, 2)
        datos["termino_variable"] = round(total - float(datos["termino_fijo"]), 2)

    return datos


_PAT_NATURGY_TOTAL_GAS = re.compile(
    r"(?i)Total\s+gas\s+(?P<valor>[\d.]+,[\d]{2})\s*(?:€|�)"
)
_PAT_NATURGY_FIXED = re.compile(
    r"(?is)T[\xe9e]rmino\s+fijo.{0,160}?(?:€|�)\s*/\s*d[ií]a\s+"
    r"(?P<valor>[\d.]+,[\d]{2})\s*(?:€|�)"
)
_PAT_NATURGY_RENTAL = re.compile(
    r"(?is)Alquiler\s+de\s+contador.{0,160}?(?:€|�)\s*/\s*d[ií]a\s+"
    r"(?P<valor>[\d.]+,[\d]{2})\s*(?:€|�)"
)


def extraer_datos_naturgy(texto: str, config: dict) -> dict:
    """Extrae Naturgy incluyendo el detalle que aparece en la página 2."""
    datos = extraer_datos_factura(texto, config)
    total_match = _PAT_NATURGY_TOTAL_GAS.search(texto)
    fixed_match = _PAT_NATURGY_FIXED.search(texto)
    rental_match = _PAT_NATURGY_RENTAL.search(texto)
    if total_match and fixed_match:
        base_total = _limpiar_numero(total_match.group("valor"))
        fixed_base = _limpiar_numero(fixed_match.group("valor"))
        rental_base = (
            _limpiar_numero(rental_match.group("valor")) if rental_match else 0.0
        )
        charged_total = float(datos.get("importe_total") or 0)
        if base_total > 0 and charged_total > 0:
            factor = charged_total / base_total
            fixed_with_tax = round((fixed_base + rental_base) * factor, 2)
            datos["termino_fijo"] = fixed_with_tax
            datos["termino_variable"] = round(charged_total - fixed_with_tax, 2)
    return datos


_PAT_TOTALENERGIES_FIXED = re.compile(r"T[\xe9e]rmino\s+Fijo\s+(?P<valor>-?[\d.]+,\d{2})\s*(?:€|�)")
_PAT_TOTALENERGIES_TOLLS = re.compile(r"(?m)^\s*Otros\s+(?P<valor>-?[\d.]+,\d{2})\s*(?:€|�)")
_PAT_TOTALENERGIES_GTS = re.compile(r"Cuota\s+GTS\s+y\s+Tasa\s+CNMC\s+(?P<valor>-?[\d.]+,\d{2})\s*(?:€|�)")
_PAT_TOTALENERGIES_RENTAL = re.compile(r"Alquiler\s+(?P<valor>-?[\d.]+,\d{2})\s*(?:€|�)")
_PAT_TOTALENERGIES_TAX = re.compile(r"Impuesto\s+Aplicado\s+(?P<valor>-?[\d.]+,\d{2})\s*(?:€|�)")


def extraer_datos_totalenergies(texto: str, config: dict) -> dict:
    """Extrae TotalEnergies repartiendo el coste entre fijo y variable.

    El resumen de la factura trae el término fijo, los peajes («Otros»), la cuota
    GTS/CNMC y el alquiler del equipo, todos antes de IVA. Son costes que no
    dependen del consumo y forman el término fijo; el resto (energía, impuesto
    de hidrocarburos, intereses) es el variable. Igual que en Naturgy, ambos
    se escalan con el total realmente cobrado para que sumen hasta el céntimo.
    """
    datos = extraer_datos_factura(texto, config)
    total = float(datos.get("importe_total") or 0)
    iva = float(datos.get("iva") or 0)
    if not iva and (tax := _PAT_TOTALENERGIES_TAX.search(texto)):
        # Según el diseño del PDF, el IVA solo aparece como «Impuesto Aplicado».
        iva = _limpiar_numero(tax.group("valor"))
    fixed_parts = [
        _limpiar_numero(match.group("valor"))
        for pattern in (
            _PAT_TOTALENERGIES_FIXED, _PAT_TOTALENERGIES_TOLLS,
            _PAT_TOTALENERGIES_GTS, _PAT_TOTALENERGIES_RENTAL,
        )
        if (match := pattern.search(texto))
    ]
    base = total - iva
    if fixed_parts and total and iva and base:
        factor = total / base
        fixed_with_tax = round(sum(fixed_parts) * factor, 2)
        datos["termino_fijo"] = fixed_with_tax
        datos["termino_variable"] = round(total - fixed_with_tax, 2)
    return datos


# ---------------------------------------------------------------------------
# EXTRACCIÓN ESPECIAL — METRIGEST (lecturas por vecino)
# ---------------------------------------------------------------------------

def extraer_lecturas_metrigest(texto_paginas: list[str], config: dict) -> dict:
    """
    Extrae lecturas individuales de todos los vecinos de un resumen Metrigest.
    Formato real (dos líneas por vecino):
      Línea 1: 'BL1 BAJO IZDA - NOMBRE APELLIDOS 6,00 € 0,00 € 6,00 €'
      Línea 2: 'ACS 30/01/2026 1,00 02/03/2026 2,00 1,00 M3 6,00 € 6,00 €'
    """
    import re as _re
    texto_completo = "\n".join(texto_paginas)

    # Cabecera
    cabecera = {}
    for campo, patron in config.get("regex_cabecera", {}).items():
        m = _re.search(patron, texto_completo, _re.IGNORECASE)
        if m:
            if campo == "periodo":
                cabecera["fecha_inicio"] = _normalizar_fecha(m.group("inicio"))
                cabecera["fecha_fin"]    = _normalizar_fecha(m.group("fin"))
            else:
                cabecera[campo] = m.group("valor").strip()

    tipo = "ACS" if "ACS" in config.get("tipo_suministro", "") else "CALEFACCION"

    # Extraer vecinos línea a línea
    lineas = texto_completo.split("\n")
    vecinos = []
    i = 0
    while i < len(lineas) - 1:
        linea1 = lineas[i].strip()
        linea2 = lineas[i + 1].strip()

        # Línea 1: vivienda - nombre ... euros
        m1 = _re.match(
            r"^([A-Z]{2}\d{2}\s+[\w\s]+?)\s+-\s+([A-ZÁÉÍÓÚÑÜ][\w\s]+?)\s+[\d,\.]+\s+€",
            linea1, _re.IGNORECASE
        )
        if not m1:
            i += 1
            continue

        # Línea 2: ACS/CALEF fecha val fecha val consumo M3/kWh
        m2 = _re.match(
            r"^(ACS|CALEFACCION)\s+"
            r"(\d{2}/\d{2}/\d{4})\s+([\d,\.]+)\s+"
            r"(\d{2}/\d{2}/\d{4})\s+([\d,\.]+)\s+"
            r"([\d,\.]+)\s*(M3|kWh)",
            linea2, _re.IGNORECASE
        )
        if not m2:
            i += 1
            continue

        vecinos.append({
            "vivienda":  m1.group(1).strip(),
            "nombre":    m1.group(2).strip(),
            "tipo":      tipo,
            "fecha_ant": _normalizar_fecha(m2.group(2)),
            "val_ant":   _limpiar_numero(m2.group(3)),
            "fecha_act": _normalizar_fecha(m2.group(4)),
            "val_act":   _limpiar_numero(m2.group(5)),
            "consumo":   _limpiar_numero(m2.group(6)),
            "unidad":    m2.group(7).upper(),
        })
        i += 2  # saltar las dos líneas consumidas

    return {"cabecera": cabecera, "vecinos": vecinos, "tipo": tipo}


def procesar_archivo(ruta_archivo: str, codigo_comunidad: str = None,
                     con_bd=None, ruta_proveedores: str = None,
                     proveedores: dict | None = None,
                     extracted_text: str | None = None) -> dict:
    """
    Procesa un archivo de factura o resumen Metrigest.

    Validación en tres niveles (se detiene en el primero que falla):
      Nivel 1 — Nombre del archivo: extrae código de comunidad si viene en el nombre
      Nivel 2 — CIF en el PDF: busca en la BD para confirmar la comunidad
      Nivel 3 — CUPS en el PDF: confirma que coincide con el CUPS registrado

    Args:
        ruta_archivo:       Ruta completa al archivo
        codigo_comunidad:   Código conocido (ej: '644'). Si es None, se autodetecta por CIF.
        con_bd:             Conexión SQLite activa (opcional). Si se pasa, habilita autodetección por CIF.
        ruta_proveedores:   Ruta a proveedores.json (opcional)
        extracted_text:     Texto ya obtenido por el servicio documental. Si se
                            proporciona, el PDF no se vuelve a abrir ni a pasar
                            por OCR aunque el texto esté vacío.

    Returns:
        dict con: ok, tipo, datos, proveedor_clave, hash_md5, nombre_archivo,
                  codigo_comunidad, cif_pdf, validacion (dict con niveles)
    """
    nombre = os.path.basename(ruta_archivo)
    hash_md5 = _md5_archivo(ruta_archivo)
    validacion = {"nivel_1_archivo": None, "nivel_2_cif": None, "nivel_3_cups": None}

    # 1. Los PDFs de imagen se detectan sin recorrerlos con pdfplumber: así el
    # OCR de portada evita bloqueos en facturas escaneadas de varias páginas.
    ruta = Path(ruta_archivo)
    texto = (
        extracted_text
        if extracted_text is not None
        else ("" if _pdf_probablemente_escaneado(ruta) else extraer_texto(ruta_archivo))
    )

    # Si no hay texto, intentar OCR automáticamente
    ocr_result = None
    if extracted_text is None and not texto.strip():
        ocr_result = extraer_texto_ocr_con_diagnostico(ruta_archivo)
        texto = ocr_result.text

    if not texto.strip():
        diagnostic = ocr_result.detail if ocr_result is not None else "No se obtuvo texto legible."
        return {"ok": False, "motivo": "SIN_TEXTO",
                "detalle": (f"No se pudo extraer texto de {nombre}. {diagnostic} "
                            "Abre el archivo y revisa la clasificación o los datos necesarios."),
                "nombre_archivo": nombre, "hash_md5": hash_md5,
                "requiere_ocr": True}

    from document_classifier import MIXED_ENERGY_MESSAGE, classify_document, is_totalenergies_dual_invoice
    from invoice_extractors import batched_invoice_numbers, period_consumption
    kind = classify_document(texto, nombre).kind
    dual = is_totalenergies_dual_invoice(texto)
    if kind in {'invoice', 'credit_note'} or dual:
        numbers = batched_invoice_numbers(texto)
        if numbers:
            return {'ok': False, 'motivo': 'VARIAS_FACTURAS', 'detalle': 'Separa los documentos: ' + ', '.join(numbers[:6]),
                    'nombre_archivo': nombre, 'hash_md5': hash_md5}
    if dual and kind not in {'bank_receipt', 'quote', 'delivery_note', 'report', 'other', 'owners'}:
        return {'ok': False, 'motivo': 'FACTURA_VARIOS_SUMINISTROS',
                'detalle': MIXED_ENERGY_MESSAGE, 'fragment': texto, 'nombre_archivo': nombre, 'hash_md5': hash_md5}

    # 2. Cargar proveedores e identificar proveedor
    proveedores = proveedores if proveedores is not None else cargar_proveedores(ruta_proveedores)
    invoice = kind in {'invoice', 'credit_note'}
    clave_prov, config_prov = identificar_proveedor(texto, "" if invoice else nombre, proveedores)

    if (not invoice and config_prov and not config_prov.get("es_justificante")
            and config_prov.get("tipo_suministro") not in {"LECTURA_ACS", "LECTURA_CALEF"}):
        # El lector clásico entregaría una factura incluso si el OCR perdió el encabezado.
        invoice = True
        kind = "invoice"
        clave_prov, config_prov = identificar_proveedor(texto, "", proveedores)

    if invoice:
        from provider_registry import issuer_identity_text, provider_needs_confirmation, provider_registry_from_payload, resolve_provider
        registry = provider_registry_from_payload(proveedores)
        match = resolve_provider(registry, texto, nombre, kind)
        inconsistent = clave_prov and match is not None and match.provider_key != clave_prov
        if clave_prov and match is None:
            identity, explicit_issuer = issuer_identity_text(texto)
            corroborated, _ = identificar_proveedor(identity, "", proveedores)
            inconsistent = explicit_issuer or corroborated != clave_prov
        if inconsistent or provider_needs_confirmation(match, registry, texto, kind):
            suggested = registry[match.provider_key].display_name if match else config_prov.get("nombre_display", clave_prov)
            return {'ok': False, 'motivo': 'PROVEEDOR_DUDOSO', 'detalle': suggested,
                    'nombre_archivo': nombre, 'hash_md5': hash_md5}

    if not clave_prov:
        return {"ok": False, "motivo": "PROVEEDOR_NO_IDENTIFICADO",
                "detalle": f"Ningún proveedor reconocido en {nombre}",
                "fragment": re.sub(r"\s+", " ", texto).strip()[:1000],
                "nombre_archivo": nombre, "hash_md5": hash_md5}

    # Algunos proveedores colocan el consumo y el desglose económico en una
    # página posterior. La ruta histórica de procesamiento debe respetar la
    # misma configuración que el analizador conectado; de lo contrario una
    # factura podía verse bien en la bandeja global y perder sus datos al
    # procesarla desde el flujo clásico.
    detail_last_page = int(config_prov.get("ocr_detail_last_page") or 1)
    if detail_last_page > 1:
        detail_first_page = int(config_prov.get("ocr_detail_first_page") or 2)
        detail_text = extraer_texto_paginas_ocr(
            ruta_archivo, detail_first_page, detail_last_page,
        )
        if detail_text.strip():
            texto = f"{texto}\n{detail_text}"

    # Algunos proveedores declaran de forma inequívoca el código interno de
    # la comunidad. Es una regla del proveedor, no una suposición global sobre
    # cualquier número de cliente que pueda aparecer en una factura.
    patron_codigo = config_prov.get("regex_codigo_comunidad")
    codigo_del_documento = (
        _extraer_campo(texto, patron_codigo) if patron_codigo else None
    )
    if codigo_del_documento:
        codigo_del_documento = codigo_del_documento.strip()
        if codigo_comunidad and str(codigo_comunidad).strip() != codigo_del_documento:
            return {
                "ok": False,
                "motivo": "COMUNIDAD_NO_COINCIDE",
                "detalle": (
                    f"La fuente pertenece a la comunidad {codigo_del_documento}, "
                    f"no a la comunidad seleccionada {codigo_comunidad}."
                ),
                "codigo_comunidad_detectado": codigo_del_documento,
                "nombre_archivo": nombre,
                "hash_md5": hash_md5,
                "fragment": re.sub(r"\s+", " ", texto).strip()[:1000],
            }
        codigo_comunidad = codigo_del_documento

    # ----------------------------------------------------------------
    # NIVEL 1 — Comunidad por nombre de archivo
    # ----------------------------------------------------------------
    codigo_desde_archivo = codigo_comunidad  # puede venir del caller (que lo leyó del nombre)
    validacion["nivel_1_archivo"] = "ok" if codigo_desde_archivo else "no_disponible"

    # ----------------------------------------------------------------
    # NIVEL 2 — CIF en el PDF
    # ----------------------------------------------------------------
    cif_pdf = extraer_cif_pdf(texto)
    comunidad_desde_cif = None

    if cif_pdf and con_bd is not None:
        # Importar aquí para evitar dependencia circular si se usa el módulo solo
        try:
            from gestor_bd import buscar_comunidad_por_cif
            comunidad_desde_cif = buscar_comunidad_por_cif(con_bd, cif_pdf)
        except ImportError:
            pass

    if comunidad_desde_cif:
        codigo_por_cif = comunidad_desde_cif["codigo"]
        if codigo_desde_archivo and codigo_por_cif != codigo_desde_archivo:
            # Posible contradicción — pero primero comprobamos si el código extraído
            # del nombre del archivo es realmente un código de comunidad conocido,
            # o simplemente texto de nombre de archivo sin formato estándar.
            # Si el nombre del archivo NO empieza por "CODIGO_" (ej: "Endesa2v2-644.pdf"),
            # el código extraído es basura: confiamos en el CIF del PDF.
            nombre_sin_ext = os.path.splitext(nombre)[0]
            # Código de comunidad válido: solo dígitos (ej: "644"), o empieza por él
            codigo_parece_valido = (
                codigo_desde_archivo.isdigit() or
                re.match(r'^\d+[_\-]', nombre_sin_ext)
            )
            if codigo_parece_valido:
                # Contradicción real: el archivo dice una comunidad y el CIF dice otra
                validacion["nivel_2_cif"] = "contradiccion"
                return {
                    "ok": False,
                    "motivo": "COMUNIDAD_CONTRADICTORIA",
                    "detalle": (f"Nombre archivo sugiere comunidad '{codigo_desde_archivo}' "
                                f"pero CIF {cif_pdf} pertenece a '{codigo_por_cif}'"),
                    "nombre_archivo": nombre, "hash_md5": hash_md5,
                    "cif_pdf": cif_pdf, "validacion": validacion,
                }
            else:
                # El "código" del nombre del archivo no es un código real (ej: "Endesa2v2")
                # → confiamos en el CIF del PDF y continuamos
                validacion["nivel_2_cif"] = "cif_prevalece_sobre_nombre"
        codigo_comunidad = codigo_por_cif
        validacion["nivel_2_cif"] = validacion.get("nivel_2_cif") or "ok"

    elif cif_pdf:
        validacion["nivel_2_cif"] = "cif_no_en_bd"
    else:
        validacion["nivel_2_cif"] = "sin_cif_en_pdf"

    # Sin comunidad identificada por ningún medio → cuarentena
    if not codigo_comunidad:
        return {
            "ok": False,
            "motivo": "COMUNIDAD_NO_IDENTIFICADA",
            "detalle": "No se pudo determinar la comunidad ni por nombre de archivo ni por CIF",
            "cif_pdf": cif_pdf,
            "nombre_archivo": nombre, "hash_md5": hash_md5,
            "validacion": validacion,
        }

    # ----------------------------------------------------------------
    # NIVEL 3 — CUPS en el PDF vs. CUPS registrado para esta comunidad
    # ----------------------------------------------------------------
    cups_comunidades = config_prov.get("cups_comunidades", {})
    cups_esperado = cups_comunidades.get(codigo_comunidad)

    # Obtener lista de CUPS válidos para esta comunidad (puede haber más de uno)
    cups_multiples = config_prov.get("cups_multiples", {}).get(codigo_comunidad, [])
    if cups_esperado and cups_esperado not in cups_multiples:
        cups_multiples = [cups_esperado] + cups_multiples

    if cups_multiples:
        patron_cups = config_prov.get("regex", {}).get("cups", "")
        cups_en_pdf = None
        if patron_cups:
            m = re.search(patron_cups, texto, re.IGNORECASE)
            if m:
                cups_en_pdf = m.group("valor").strip().upper()

        if cups_en_pdf and cups_en_pdf not in [c.upper() for c in cups_multiples]:
            validacion["nivel_3_cups"] = "contradiccion"
            return {
                "ok": False,
                "motivo": "CUPS_NO_COINCIDE",
                "detalle": f"PDF: {cups_en_pdf} | Válidos: {cups_multiples}",
                "cups_pdf": cups_en_pdf, "cups_esperado": cups_multiples,
                "nombre_archivo": nombre, "hash_md5": hash_md5,
                "validacion": validacion,
            }
        validacion["nivel_3_cups"] = "ok" if cups_en_pdf else "sin_cups"
    elif cups_esperado:
        patron_cups = config_prov.get("regex", {}).get("cups", "")
        cups_en_pdf = None
        if patron_cups:
            m = re.search(patron_cups, texto, re.IGNORECASE)
            if m:
                cups_en_pdf = m.group("valor").strip().upper()
        if cups_en_pdf and cups_en_pdf != cups_esperado.upper():
            validacion["nivel_3_cups"] = "contradiccion"
            return {
                "ok": False,
                "motivo": "CUPS_NO_COINCIDE",
                "detalle": f"PDF: {cups_en_pdf} | Esperado: {cups_esperado}",
                "cups_pdf": cups_en_pdf, "cups_esperado": cups_esperado,
                "nombre_archivo": nombre, "hash_md5": hash_md5,
                "validacion": validacion,
            }
        validacion["nivel_3_cups"] = "ok" if cups_en_pdf else "sin_cups"
    else:
        validacion["nivel_3_cups"] = "no_aplica"  # Ríos, Metrigest no tienen CUPS

    # ----------------------------------------------------------------
    # Extracción de datos
    # ----------------------------------------------------------------
    tipo_suministro = config_prov.get("tipo_suministro", "")

    # Justificante de pago bancario — registrar como pago, no como factura
    if config_prov.get("es_justificante"):
        datos = extraer_datos_factura(texto, config_prov)
        datos["cups_o_referencia"] = None
        datos["archivo_origen"] = nombre
        return {
            "ok": True,
            "tipo": "JUSTIFICANTE_PAGO",
            "proveedor_clave": clave_prov,
            "datos": datos,
            "codigo_comunidad": codigo_comunidad,
            "cif_pdf": cif_pdf,
            "validacion": validacion,
            "nombre_archivo": nombre,
            "hash_md5": hash_md5,
        }

    if tipo_suministro in ("LECTURA_ACS", "LECTURA_CALEF"):
        paginas = []
        if zipfile.is_zipfile(ruta_archivo):
            with zipfile.ZipFile(ruta_archivo) as z:
                nombres_txt = sorted(
                    [n for n in z.namelist() if n.endswith(".txt")],
                    key=lambda x: int(x.replace(".txt", "")) if x.replace(".txt", "").isdigit() else 99
                )
                for n in nombres_txt:
                    with z.open(n) as f:
                        paginas.append(f.read().decode("utf-8", errors="replace"))
        else:
            paginas = [texto]

        datos = extraer_lecturas_metrigest(paginas, config_prov)
        return {
            "ok": True, "tipo": "LECTURA_METRIGEST",
            "proveedor_clave": clave_prov, "datos": datos,
            "codigo_comunidad": codigo_comunidad,
            "cif_pdf": cif_pdf, "validacion": validacion,
            "nombre_archivo": nombre, "hash_md5": hash_md5,
        }

    elif clave_prov == "RIOS_RENOVABLES":
        datos = extraer_datos_rios(texto, config_prov)
    elif clave_prov == "AGUA_ZARAGOZA":
        datos = extraer_datos_agua_zaragoza(texto, config_prov)
        if not datos.get("fecha_inicio") or not datos.get("fecha_fin"):
            counter_text = _extraer_texto_contador_agua_ocr(ruta_archivo)
            if counter_text:
                recovered = extraer_datos_factura(counter_text, config_prov)
                datos["fecha_inicio"] = (
                    datos.get("fecha_inicio") or recovered.get("fecha_inicio")
                )
                datos["fecha_fin"] = datos.get("fecha_fin") or recovered.get("fecha_fin")
                datos["lec_ini"] = datos.get("lec_ini") or recovered.get("lec_ini")
                datos["lec_fin"] = datos.get("lec_fin") or recovered.get("lec_fin")
    elif clave_prov == "NATURGY_CLIENTES_GAS":
        datos = extraer_datos_naturgy(texto, config_prov)
    elif clave_prov == "TOTALENERGIES_GAS":
        datos = extraer_datos_totalenergies(texto, config_prov)
    else:
        datos = extraer_datos_factura(texto, config_prov)

    datos["cups_o_referencia"] = cups_esperado or datos.get("cups")
    datos["archivo_origen"] = nombre

    needs_review = []
    for key in ('consumo_kwh', 'consumo_m3'):
        state, amount, _ = period_consumption(texto, key)
        if state == 'found':
            datos[key] = float(amount)
        elif state in {'ambiguous', 'excluded'}:
            datos[key] = None
            needs_review.append(key)
        if key == 'consumo_' + str(datos.get('unidad_consumo', '')).lower().replace('³', '3') and state != 'none':
            datos['consumo_total'] = datos.get(key)
    if needs_review:
        return {'ok': False, 'motivo': 'CONSUMO_DUDOSO', 'detalle': 'Confirma el consumo facturado del periodo.',
                'campos': needs_review, 'datos_parciales': datos, 'proveedor_clave': clave_prov,
                'nombre_archivo': nombre, 'hash_md5': hash_md5}

    from invoice_extractors import invoice_supply_conflict
    conflict = invoice_supply_conflict(texto, config_prov.get('service_family') or tipo_suministro)
    if conflict:
        return {"ok": False, "motivo": "SUMINISTRO_NO_COINCIDE", "detalle": conflict,
                "proveedor_clave": clave_prov, "datos_parciales": {**datos, "tipo_suministro": None},
                "nombre_archivo": nombre, "hash_md5": hash_md5}

    if datos.get("importe_total") is None or datos["importe_total"] == 0:
        return {
            "ok": False, "motivo": "IMPORTE_CERO",
            "detalle": f"No se extrajo importe_total en {nombre}",
            "nombre_archivo": nombre, "hash_md5": hash_md5,
            "datos_parciales": datos, "validacion": validacion,
        }

    return {
        "ok": True, "tipo": "FACTURA",
        "proveedor_clave": clave_prov, "datos": datos,
        "codigo_comunidad": codigo_comunidad,
        "cif_pdf": cif_pdf, "validacion": validacion,
        "nombre_archivo": nombre, "hash_md5": hash_md5,
    }


# ---------------------------------------------------------------------------
# EJECUCIÓN DIRECTA — test sobre los PDFs del proyecto
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import sys

    carpeta = sys.argv[1] if len(sys.argv) > 1 else "."
    comunidad = sys.argv[2] if len(sys.argv) > 2 else "644"

    archivos = [f for f in os.listdir(carpeta)
                if f.lower().endswith(".pdf") and not f.startswith("~")]

    if not archivos:
        print(f"No se encontraron archivos .pdf en {carpeta}")
        sys.exit(0)

    for nombre in sorted(archivos):
        ruta = os.path.join(carpeta, nombre)
        resultado = procesar_archivo(ruta, comunidad)
        print(f"\n{'='*60}")
        print(f"Archivo: {nombre}")
        if resultado["ok"]:
            tipo = resultado["tipo"]
            print(f"  Estado:    ✅ OK — {tipo}")
            print(f"  Proveedor: {resultado['proveedor_clave']}")
            if tipo == "FACTURA":
                d = resultado["datos"]
                print(f"  Factura:   {d.get('num_factura','?')}")
                print(f"  Periodo:   {d.get('fecha_inicio','?')} → {d.get('fecha_fin','?')}")
                if d.get("consumo_total") is not None:
                    print(f"  Consumo:   {d['consumo_total']:,.0f} {d.get('unidad_consumo','')}")
                print(f"  T.Fijo:    {d.get('termino_fijo',0):,.2f} €")
                print(f"  T.Variable:{d.get('termino_variable',0):,.2f} €")
                print(f"  IVA:       {d.get('iva',0):,.2f} €")
                print(f"  TOTAL:     {d.get('importe_total',0):,.2f} €")
            elif tipo == "LECTURA_METRIGEST":
                d = resultado["datos"]
                cab = d.get("cabecera", {})
                vecs = d.get("vecinos", [])
                print(f"  Comunidad: {cab.get('comunidad','?')}")
                print(f"  Periodo:   {cab.get('fecha_inicio','?')} → {cab.get('fecha_fin','?')}")
                print(f"  Vecinos:   {len(vecs)} registros")
                for v in vecs[:3]:
                    print(f"    {v['vivienda']:<20} {v['val_ant']} → {v['val_act']} ({v['consumo']} {v['unidad']})")
                if len(vecs) > 3:
                    print(f"    ... y {len(vecs)-3} más")
        else:
            print(f"  Estado:  ❌ {resultado['motivo']}")
            print(f"  Detalle: {resultado.get('detalle','')}")