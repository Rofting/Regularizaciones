"""Compara fichas manuales con la contabilización y el Excel de la aplicación.

Uso: python scripts/scan_benchmark.py referencias.json observaciones.json
Las rutas de los Excel son relativas al archivo de observaciones. Mantenga los
dos JSON y las facturas fuera del repositorio. Sólo se imprimen agregados.
Cada ficha da id, proveedor, origen (original, sintetico, modelo_con_datos, variante_de_original o modelo_vacio),
entrada (digital, imagen o mixto), decision (contabilizar o revisar), completa (booleano) y filas.
Una fila esperada contiene hoja y valores (campos de FIELDS); null significa
ausente. La observación de cada documento da id, revision, excel, filas_escritas
devuelto por el exportador y filas, con hoja y celdas (campo -> dirección).
Para datos que el modelo de Excel no publica se puede adjuntar registro, con
los valores persistidos por la aplicación para esa misma factura. El importe
siempre se coteja con el Excel. Los casos sin original se declaran con
origen=sin_original y no requieren una observación.
"""
import argparse
import json
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

FIELDS = ("proveedor", "num_factura", "fecha_inicio", "fecha_fin",
          "importe_total", "consumo_kwh", "consumo_m3")
NUMBERS = {"importe_total", "consumo_kwh", "consumo_m3"}


def normal(field, value):
    if value is None or value == "":
        return None
    if field in NUMBERS:
        raw = str(value).strip()
        if "," in raw:
            raw = raw.replace(".", "").replace(",", ".")
        number = Decimal(raw)
        if not number.is_finite():
            raise ValueError("Magnitud no finita")
        return number
    if field in {"fecha_inicio", "fecha_fin"}:
        if isinstance(value, datetime):
            return value.date().isoformat()
        if isinstance(value, date):
            return value.isoformat()
        raw = str(value).strip()
        if "/" in raw:
            return datetime.strptime(raw, "%d/%m/%Y").date().isoformat()
        return date.fromisoformat(raw).isoformat()
    raw = str(value).strip()
    return " ".join(raw.casefold().split()) if field == "proveedor" else raw


def unique(items):
    result = {}
    for item in items:
        key = item["id"]
        if not key or key in result:
            raise ValueError("Falta un identificador o está repetido")
        result[key] = item
    return result


def row_key(sheet, values):
    return (sheet,) + tuple(normal(field, values[field]) for field in FIELDS)


def read_rows(observation, root):
    rows = observation["filas"]
    count = observation["filas_escritas"]
    if isinstance(count, bool) or not isinstance(count, int) or count < 0:
        raise ValueError("El exportador debe indicar el número de filas escritas")
    if len(rows) != count:
        raise ValueError("Faltan posiciones para las filas del exportador")
    if not rows:
        return Counter(), set()
    found = Counter()
    checked_in_excel = set(FIELDS)
    book = load_workbook(root / observation["excel"], read_only=True, data_only=True)
    try:
        for row in rows:
            sheet, cells = row["hoja"], row["celdas"]
            if "importe_total" not in cells:
                raise ValueError("El importe debe cotejarse con una celda del Excel")
            saved = dict(row.get("registro", {}))
            if set(cells) | set(saved) != set(FIELDS):
                raise ValueError("Falta la procedencia de un campo crítico")
            checked_in_excel.intersection_update(cells)
            if sheet not in book.sheetnames:
                checked_in_excel.clear()
                found[("hoja_ausente",)] += 1
                continue
            for field, cell in cells.items():
                saved[field] = book[sheet][cell].value
            try:
                found[row_key(sheet, saved)] += 1
            except (InvalidOperation, ValueError):
                found[("valor_ilegible",)] += 1
    finally:
        book.close()
    return found, checked_in_excel


def compare_samples(references, observations, root):
    expected, actual = unique(references), unique(observations)
    pending = sorted({r["proveedor"] for r in references if r["origen"] == "sin_original"})
    required = {key for key, r in expected.items() if r["origen"] != "sin_original"}
    if set(actual) != required:
        raise ValueError("Las muestras observadas y las fichas deben coincidir")
    groups = defaultdict(Counter)
    for key in sorted(required):
        ref, obs = expected[key], actual[key]
        if ref["origen"] not in {"original", "sintetico", "modelo_con_datos", "variante_de_original", "modelo_vacio"} or ref["entrada"] not in {"digital", "imagen", "mixto"}:
            raise ValueError("Origen o tipo de entrada desconocido")
        automatic_expected = ref["decision"] == "contabilizar"
        valid = ref.get("completa")
        if type(valid) is not bool or (automatic_expected and not valid):
            raise ValueError("La ficha debe indicar si la factura está completa")
        if ref["decision"] not in {"contabilizar", "revisar"} or automatic_expected != bool(ref["filas"]):
            raise ValueError("Las filas esperadas deben concordar con la decisión")
        if type(obs["revision"]) is not bool:
            raise ValueError("Se necesita el estado de revisión automática")
        matched = Counter(row_key(row["hoja"], row["valores"]) for row in ref["filas"])
        found, checked_excel = read_rows(obs, Path(root))
        group = groups[(ref["proveedor"], ref["origen"], ref["entrada"])]
        for name in checked_excel:
            group["excel:" + name] += 1
        group["muestras"] += 1
        group["validas"] += int(valid)
        group["contabilizadas"] += bool(found)
        if found and automatic_expected and found != matched:
            differing = []
            for index, name in enumerate(("hoja", *FIELDS)):
                printed = Counter(row[index] if len(row) > index else None for row in found.elements())
                wanted = Counter(row[index] for row in matched.elements())
                if printed != wanted:
                    differing.append(name)
            for name in differing or ["asociacion_entre_filas"]:
                group["diferencia:" + name] += 1
        if found:
            label = "automaticas_correctas" if found == matched and not obs["revision"] else "erroneas_en_excel"
        elif not obs["revision"]:
            label = "omitidas_sin_aviso"
        else:
            label = "revision_innecesaria" if automatic_expected else "revision_correcta"
        group[label] += 1
    results = []
    for (provider, source, kind), group in sorted(groups.items()):
        results.append({
            "proveedor": provider, "origen": source, "entrada": kind,
            **{name: group[name] for name in (
                "muestras", "validas", "contabilizadas", "automaticas_correctas",
                "erroneas_en_excel", "revision_correcta", "revision_innecesaria", "omitidas_sin_aviso")},
            "discrepancias": {name: group["diferencia:" + name] for name in ("hoja", *FIELDS, "asociacion_entre_filas") if group["diferencia:" + name]},
            "facturas_cotejadas_en_excel_por_campo": {name: group["excel:" + name] for name in FIELDS},
            "tasa_error_en_excel": group["erroneas_en_excel"] / group["contabilizadas"] if group["contabilizadas"] else None,
            "cobertura_automatica": group["automaticas_correctas"] / group["validas"] if group["validas"] else None,
        })
    return {"grupos": results, "sin_original": pending}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("referencias", type=Path)
    parser.add_argument("observaciones", type=Path)
    args = parser.parse_args()
    refs = json.loads(args.referencias.read_text(encoding="utf-8-sig"))
    obs = json.loads(args.observaciones.read_text(encoding="utf-8-sig"))
    print(json.dumps(compare_samples(refs, obs, args.observaciones.parent), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
