"""Independent issuer examples for the shipped catalogue and OCR regressions."""
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "core"))
from document_classifier import classify_document
from invoice_extractors import extract_invoice_fields
from provider_registry import load_provider_registry, resolve_provider

# Input labels are taken from the example documents, independently of the rules.
SUPPLIERS = {
    "BASER_GAS": "Baser Comercializadora de Referencia",
    "ENDESA_LUZ_COMUNIDAD": "Tu Luz — endesaclientes.com",
    "ENDESA_LUZ_GENERAL": "Endesa Energía SA Unipersonal",
    "ENERGIAXXI_BOMBA": "Energía XXI Comercializadora de Referencia",
    "RIOS_RENOVABLES": "Ríos Renovables",
    "GOMEZ_GROUP_METERING": "GOMEZ GROUP METERING, S.L.U.",
    "METRIGEST_ACS": "Metrigest", "METRIGEST_CALEF": "Metrigest",
    "AGUA_ZARAGOZA": "Oficina Municipal del Agua. Ayuntamiento de Zaragoza",
    "BANKINTER_TRANSFERENCIA": "Bankinter", "ENVAC_RESIDUOS": "Envac Iberia SA",
    "LEBAL_LIMPIEZA": "Limpieza Lebal y Jardinería Lebal SLU",
    "IAA_AGUA_ARAGON": "Instituto Aragonés del Agua",
    "MANTENIMIENTOS_ZARAGOZA": "INSTALACIONES ZARAGOZA S.L.",
    "NATURGY_CLIENTES_GAS": "Naturgy Clientes S.A.U.",
    "TOTALENERGIES_GAS": "TotalEnergies Electricidad y Gas España, S.A.U.",
    "TOTALENERGIES_ELECTRICIDAD": "TotalEnergies Electricidad y Gas España, S.A.U.",
    "TIERSAN": "Tiersan", "ECHEMAN": "Echeman", "FENIE_ENERGIA": "Feníe Energía",
    "CERRAJERA_MONCASI": "Cerrajería Moncasi", "LIMPIEZAS_COTE": "Limpiezas Cote",
    "SCHINDLER": "Schindler SA", "JPG_REPARACIONES_ELECTRICAS": "JPG Reparaciones Eléctricas",
    "LIMPIEZAS_UTEBO": "Limpiezas Utebo", "ORONA": "Orona S Coop", "MOEVE": "Moeve",
    "TRITERMIA": "Tritermia", "TELESER": "Teleser", "ISS": "ISS Facility Services",
    "LABOIL": "Laboil", "ISTA": "ISTA Metering Services", "ASCENSORS_SALES": "Ascensores Sales",
    "GAS_INSTALACIONES_MANTENIMIENTOS": "Gas Instalaciones y Mantenimientos",
    "VILAHEXDOSS": "Vilahexdoss", "MARTINEZ_OTERO": "Martínez Otero",
    "LIMPIEZAS_MOREDA": "Limpiezas Moreda", "JARDINERIA_JESUS_GRACIA": "Jardinería Jesús Gracia",
    "LIMPIEZAS_MARCEN": "Limpiezas Marcén",
}
HEADINGS = {
    "ENDESA_LUZ_GENERAL": "FACTURA DE ELECTRICIDAD",
    "NATURGY_CLIENTES_GAS": "FACTURA DE GAS NATURAL",
    "TOTALENERGIES_GAS": "Factura gas", "TOTALENERGIES_ELECTRICIDAD": "Factura electricidad",
    "METRIGEST_ACS": "Lecturas ACS", "METRIGEST_CALEF": "Lecturas calefacción",
    "BANKINTER_TRANSFERENCIA": "Justificante de transferencia",
}


def sample(key, number, *, third_party=False):
    issuer = SUPPLIERS[key]
    identity = f"Emisor: {issuer}\nCliente: Comunidad Prado Verde"
    if third_party:
        identity = f"Emisor: Servicios de Prueba SL\nCliente: {issuer}"
    content = [HEADINGS.get(key, "FACTURA"), identity]
    if key.startswith("METRIGEST_"):
        content += ["Vivienda 1 A. Lectura anterior 10. Lectura actual 15."]
        kind = "reading"
    elif key == "BANKINTER_TRANSFERENCIA":
        content += ["Importe 121,00 EUR. Referencia de pago 20260101"]
        kind = "bank_receipt"
    else:
        if key == "GOMEZ_GROUP_METERING":
            content += ["F.FACTURA F. VCTO. Nº FACTURA LF26022852",
                        "SERVICIO DE LECTURA, FACTURACIÓN Y MANTENIMIENTO DE CONTADORES"]
        content += [f"Numero de factura: PR2026{number:04d}", "Fecha de factura: 03/04/2026",
                    "Periodo de facturacion: del 01/03/2026 al 31/03/2026",
                    "Base imponible: 100,00 EUR", "IVA (21%): 21,00 EUR", "TOTAL FACTURA: 121,00 EUR"]
        kind = "invoice"
    return kind, "\n".join(content)


class CatalogueAndNumbersTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.registry = load_provider_registry(ROOT / "config" / "proveedores.json")

    def test_every_shipped_profile_and_third_party(self):
        self.assertEqual(set(self.registry), set(SUPPLIERS))
        for index, key in enumerate(SUPPLIERS, start=1):
            for third_party in (False, True):
                with self.subTest(key=key, third_party=third_party):
                    kind, body = sample(key, index, third_party=third_party)
                    self.assertEqual(classify_document(body, "muestra.pdf").kind, kind)
                    result = resolve_provider(self.registry, body, "muestra.pdf", kind)
                    self.assertEqual(result.provider_key if result else None, None if third_party else key)

    def test_scoped_identity_and_supply(self):
        cases = [
            ("FACTURA DE ELECTRICIDAD\nEmisor: Endesa Energia\nCIF: A81948077", "ENDESA_LUZ_GENERAL"),
            ("FACTURA DE ELECTRICIDAD\nEmisor: Empresa de prueba\nCIF: A81948077", "ENDESA_LUZ_GENERAL"),
            ("FACTURA DE ELECTRICIDAD\nEmisor: Otro SL\nEmpresa distribuidora: Endesa Energia CIF A81948077", None),
            ("FACTURA DE ELECTRICIDAD\nEmisor: Endesa Energia\nCIF: A95758389", None),
            ("FACTURA DE ELECTRICIDAD\nEmisor: Otro SL Cliente: Endesa Energia CIF A81948077", None),
            ("FACTURA DE ELECTRICIDAD\nEmisor: Otro SL\nCliente: Endesa Energia\nCIF: A81948077", None),
            ("FACTURA DE GAS\nEmisor: Endesa Energia\nCIF: A81948077", None),
            ("FACTURA\nEmisor: TotalEnergies Electricidad y Gas España SAU", None),
            ("FACTURA DE GAS\nEmisor: Naturgy Clientes\nAVISO DE PAGO", None),
        ]
        for text, expected in cases:
            with self.subTest(text=text):
                match = resolve_provider(self.registry, text, "documento.pdf", "invoice")
                self.assertEqual(match.provider_key if match else None, expected)

    def test_number_never_comes_from_total(self):
        profile = self.registry["ENDESA_LUZ_GENERAL"]
        total = "TOTAL FACTURA: 121,00 EUR"
        for label in ("Número de factura", "Numero defactura", "Numerode factura"):
            line = f"{label}: EN20260042"
            for body in (f"{total}\n{line}", f"{line}\n{total}"):
                field = extract_invoice_fields(profile, body).fields["num_factura"]
                self.assertEqual(field.value, "EN20260042")
                self.assertEqual(field.locator["fragment"], line)
        for line in (total, "TOTAL FACTURA 121", "Factura: 121,00 EUR", "Factura: 121.00 EUR",
                     "Importe factura: 121", "Fecha de factura: 03/04/2026"):
            self.assertNotIn("num_factura", extract_invoice_fields(profile, line).fields, line)
        self.assertEqual(extract_invoice_fields(profile, "Nº factura: 121").fields["num_factura"].value, "121")
