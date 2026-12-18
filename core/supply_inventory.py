"""Contratos declarados por la comunidad, independientes de las facturas recibidas."""
from datetime import date, datetime, timedelta

from community_cups import normalize_cups, assert_supply_point_compatible
from database_backup import backup_connection

CADENCES = {"Mensual": 21, "Bimestral": 49, "Trimestral": 77,
            "Semestral": 165, "Anual": 335, "Irregular": None}
KINDS = ("GAS", "ELECTRICIDAD", "AGUA")


def entries(con, community):
    if not con.execute("SELECT 1 FROM sqlite_master WHERE name='supply_inventory'").fetchone():
        return []
    cursor = con.execute(
        """SELECT * FROM supply_inventory WHERE id_comunidad=?
           ORDER BY kind,point,starts""", (community,))
    names = [c[0] for c in cursor.description]
    return [dict(zip(names, row)) for row in cursor]


def _day(raw):
    for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw.strip(), fmt).date().isoformat()
        except ValueError:
            pass
    raise ValueError("Indica las fechas en formato dd/mm/aaaa.")


def save(con, community, *, kind, point, provider, cadence, starts, ends="", original=None):
    provider = provider.strip()
    point = normalize_cups(point) or "".join(point.upper().split())
    if not provider or not point or kind not in KINDS or cadence not in CADENCES:
        raise ValueError("Completa el suministro, el proveedor, la referencia y la periodicidad.")
    if kind != "AGUA" and not normalize_cups(point):
        raise ValueError("Indica el CUPS completo de gas o electricidad.")
    starts, ends = _day(starts), _day(ends) if ends.strip() else None
    if ends and ends < starts:
        raise ValueError("La baja no puede ser anterior al alta.")
    backup_connection(con, reason="before_supply_inventory")
    with con:
        con.execute("BEGIN IMMEDIATE")
        stored = entries(con, community)
        if original is not None and original not in stored:
            raise ValueError("El suministro cambió. Vuelve a abrir el inventario.")
        assert_supply_point_compatible(con, point, community, kind, current_source="Inventario")
        for item in stored:
            if item == original or (kind, point) != (item["kind"], item["point"]):
                continue
            if starts <= (item["ends"] or "9999-12-31") and item["starts"] <= (ends or "9999-12-31"):
                raise ValueError("Hay dos altas solapadas para el mismo punto. Revisa las fechas.")
        values = (kind, point, provider, cadence, starts, ends, community)
        if original is None:
            con.execute("""INSERT INTO supply_inventory(kind,point,provider,cadence,starts,ends,id_comunidad)
                           VALUES (?,?,?,?,?,?,?)""", values)
        else:
            con.execute("""UPDATE supply_inventory SET kind=?,point=?,provider=?,cadence=?,starts=?,ends=?
                WHERE id_comunidad=? AND supply_id=?""", (*values, original["supply_id"]))


def _provider(value):
    import unicodedata
    value = unicodedata.normalize("NFKD", str(value or "")).casefold()
    key = "".join(c for c in value if c.isalnum())
    # Solo equivalencias conocidas del emisor. Energía XXI es otra entidad.
    if key in {"endesa", "endesaenergia", "endesaenergiasa", "endesaenergiasaunipersonal",
               "endesaenergiaelectricidadformatogeneral", "endesaenergialuzcomunidadmercadolibre"}:
        return "endesaenergia"
    return key


def checks(contracts, rows, first, last):
    from case_coherence import _point
    previous = {}
    for c in sorted(contracts, key=lambda item: item['starts']):
        key = c['kind'], c['point']
        old = previous.get(key)
        previous[key] = c
        if not old or not old['ends']:
            continue
        left = date.fromisoformat(old['ends'])
        right = date.fromisoformat(c['starts'])
        if (right - left).days > 1 and first <= right <= last:
            yield (f"transition:{old['supply_id']}:{c['supply_id']}",
                   f"{key[0]} · {key[1]} · Sin contrato del {left + timedelta(days=1):%d/%m/%Y} "
                   f"al {right - timedelta(days=1):%d/%m/%Y} entre {old['provider']} y {c['provider']}. "
                   "Confirma la interrupción o revisa las fechas de alta y baja.", [])
    for row in rows:
        kind, point = row["tipo_suministro"], _point(row)
        known = [c for c in contracts if (c["kind"], c["point"]) == (kind, point)
                 and c["starts"] <= last.isoformat()]
        if not known:
            continue
        a, b = str(row["fecha_inicio"]), str(row["fecha_fin"])
        if not any(c["starts"] <= a and (not c["ends"] or c["ends"] >= b) for c in known):
            limits = ", ".join(f"{c['provider']} ({c['starts']} a {c['ends'] or 'en vigor'})" for c in known)
            yield (f"outside:{row['id_factura']}",
                   f"{kind} · {point} · {row['num_factura']} · {a} a {b} fuera de vigencia. "
                   f"Revisa si todo el período está cubierto por el contrato de {limits}.", [row])
    for contract in contracts:
        start = max(first, date.fromisoformat(contract["starts"]))
        end = min(last, date.fromisoformat(contract["ends"])) if contract["ends"] else last
        if start > end:
            continue
        kind, point, cadence = (contract[k] for k in ("kind", "point", "cadence"))
        periods = []
        basis = []
        others = set()
        for row in rows:
            if row["tipo_suministro"] != kind or _point(row) != point:
                continue
            try:
                a, b = (date.fromisoformat(str(row[k])) for k in ("fecha_inicio", "fecha_fin"))
            except ValueError:
                continue
            if a <= b and b >= start and a <= end:
                basis.append(row)
                if _provider(row["proveedor"]) != _provider(contract["provider"]):
                    others.add(str(row["proveedor"] or "sin proveedor"))
                    continue
                periods.append((max(start, a), min(end, b)))
        threshold = None if cadence == "Irregular" else 1
        gaps = []
        if not periods:
            gaps.append((start, end))
        elif threshold is not None:
            cursor = start
            for a, b in sorted(periods):
                if (a - cursor).days >= threshold:
                    gaps.append((cursor, a - timedelta(days=1)))
                cursor = max(cursor, b + timedelta(days=1))
            if (end - cursor).days + 1 >= threshold:
                gaps.append((cursor, end))
        if gaps or others:
            dates = " ni ".join(f"del {a:%d/%m/%Y} al {b:%d/%m/%Y}" for a, b in gaps)
            label = f"{kind} · {point} · {contract['provider']} · {cadence}"
            detail = f"Sin facturas del proveedor {dates}. " if gaps else ""
            if others:
                detail += "Otro proveedor en el mismo punto: " + ", ".join(sorted(others)) + ". "
            yield (f"inventory:{contract['supply_id']}:{contract['starts']}:{contract['ends']}",
                   f"{label} · {detail}Revisa la cobertura o justifica el motivo.", basis)
