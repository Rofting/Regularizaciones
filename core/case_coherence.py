"""Coherencia del expediente y decisiones ligadas a los datos revisados."""
from __future__ import annotations

import hashlib
import json
import sqlite3
from dataclasses import dataclass
from datetime import UTC, date, datetime, timedelta
from decimal import Decimal, InvalidOperation


@dataclass(frozen=True)
class Finding:
    key: str
    message: str
    can_accept: bool = True
    accepted: bool = False
    fingerprint: str = ''


# Lo que el usuario mira al justificar un aviso sobre una factura.
_REVIEWED_INVOICE_FIELDS = (
    'tipo_suministro', 'proveedor', 'num_factura', 'cups_o_referencia', 'fecha_factura',
    'fecha_inicio', 'fecha_fin', 'importe_total', 'termino_fijo', 'termino_variable',
    'consumo_total', 'unidad_consumo',
)


# Estos se facturan por un consumo a lo largo de unos días; el resto son
# servicios, que pueden ser de un solo día y de varios proveedores a la vez.
_METERED_SUPPLIES = {'GAS', 'GASOLEO', 'COMBUSTIBLE', 'ELECTRICIDAD', 'AGUA'}


def _is_metered(invoice):
    return str(invoice['tipo_suministro']).upper() in _METERED_SUPPLIES


def _fingerprint(key, message, invoices):
    """Identifica los datos de un aviso: otros cambios no anulan su aceptación."""
    data = [key, message, [[invoice[name] for name in _REVIEWED_INVOICE_FIELDS] for invoice in invoices]]
    return hashlib.sha256(json.dumps(data, default=str).encode()).hexdigest()


@dataclass(frozen=True)
class CoherenceReport:
    signature: str
    findings: tuple[Finding, ...]
    notes: tuple[str, ...]

    @property
    def pending(self):
        return tuple(item for item in self.findings if not item.accepted)


def _case(con, case_id):
    row = con.execute("SELECT * FROM regularization_cases WHERE id_case=?", (case_id,)).fetchone()
    if row is None or row['id_periodo'] is None:
        raise ValueError('El expediente debe tener un período enlazado')
    return row


def _read(con, case, key, default):
    row = con.execute('SELECT text_value FROM period_parameters WHERE id_comunidad=? AND id_periodo=? AND parameter_key=?',
                      (case['id_comunidad'], case['id_periodo'], key)).fetchone()
    if row is None:
        return default
    try:
        return json.loads(row[0])
    except (TypeError, ValueError) as error:
        raise ValueError('No se puede leer la configuración o las decisiones de coherencia') from error


def _write(con, case, key, value):
    con.execute('''INSERT INTO period_parameters(id_comunidad,id_periodo,parameter_key,text_value)
        VALUES (?,?,?,?) ON CONFLICT(id_comunidad,id_periodo,parameter_key)
        DO UPDATE SET text_value=excluded.text_value''',
                (case['id_comunidad'], case['id_periodo'], key, json.dumps(value, ensure_ascii=False)))


def normalise_unit(value):
    return str(value or '').strip().lower().replace('³', '3').replace(' ', '')


def normalise_cups(value):
    return ''.join(str(value or '').upper().split())


def _number(value):
    try:
        return Decimal(str(value).strip().replace('%', '').replace(',', '.'))
    except InvalidOperation as error:
        raise ValueError('Introduce un número válido') from error


def validate_settings(settings):
    if not isinstance(settings, dict):
        raise ValueError('La configuración de coherencia debe ser un objeto')
    mode = settings.get('coefficient_mode', 'weights')
    if mode not in {'weights', 'percent'}:
        raise ValueError('Selecciona pesos relativos o porcentajes')
    tolerance = _number(settings.get('consumption_tolerance_percent', 10))
    if not tolerance.is_finite() or not 0 <= tolerance <= 100:
        raise ValueError('La tolerancia de consumo debe estar entre 0 y 100 %')
    factor = _number(settings.get('historical_change_factor', 3))
    duration = _number(settings.get('historical_duration_tolerance_percent', 10))
    if not factor.is_finite() or factor <= 1:
        raise ValueError('El factor de cambio histórico debe ser mayor que 1')
    if not duration.is_finite() or not 0 <= duration <= 100:
        raise ValueError('La tolerancia de duración histórica debe estar entre 0 y 100 %')
    reading_units = settings.get('historical_reading_units', {'ACS': 'm3', 'CALEFACCION': ''})
    if not isinstance(reading_units, dict):
        raise ValueError('Indica las unidades de las lecturas históricas')
    reading_units = {kind: normalise_unit(reading_units.get(kind)) for kind in ('ACS', 'CALEFACCION')}
    if reading_units['ACS'] not in {'', 'm3'} or reading_units['CALEFACCION'] not in {'', 'kwh', 'unidades'}:
        raise ValueError('La unidad histórica debe ser m³ para ACS y kWh o unidades para calefacción')
    comparisons = settings.get('comparisons', [])
    if not isinstance(comparisons, list):
        raise ValueError('Las comparaciones deben ser una lista')
    cleaned = []
    for rule in comparisons:
        if not isinstance(rule, dict) or rule.get('reading_type') not in {'ACS', 'CALEFACCION'}:
            raise ValueError('La comparación debe indicar ACS o calefacción')
        supply = str(rule.get('invoice_type', '')).strip().upper()
        units = [normalise_unit(rule.get(key)) for key in ('invoice_unit', 'reading_unit')]
        if not supply or not all(units):
            raise ValueError('Indica el suministro y las unidades de facturas y lecturas')
        cleaned.append(dict(invoice_type=supply, reading_type=rule['reading_type'],
                            invoice_unit=units[0], reading_unit=units[1], cups=normalise_cups(rule.get('cups'))))
    return dict(coefficient_mode=mode, consumption_tolerance_percent=str(tolerance), comparisons=cleaned,
                historical_change_factor=str(factor), historical_duration_tolerance_percent=str(duration),
                historical_reading_units=reading_units)


def load_settings(con, case_id):
    return validate_settings(_read(con, _case(con, case_id), f'coherence_settings:{case_id}', {}))


def evaluate(con: sqlite3.Connection, case_id: int, profile) -> CoherenceReport:
    case = _case(con, case_id)
    settings = load_settings(con, case_id)
    invoices = con.execute('''SELECT * FROM facturas WHERE id_comunidad=? AND id_periodo=? ORDER BY id_factura''',
                           (case['id_comunidad'], case['id_periodo'])).fetchall()
    owners = con.execute('''SELECT id_propietario,codigo_vivienda,coeficiente,nombre_propietario FROM propietarios
        WHERE id_comunidad=? AND activo=1 AND tipo_unidad='vivienda' ORDER BY id_propietario''',
                         (case['id_comunidad'],)).fetchall()
    readings = con.execute('''SELECT r.* FROM period_readings r JOIN propietarios p USING(id_propietario)
        WHERE p.id_comunidad=? AND r.fecha_lectura<=? ORDER BY r.id_propietario,r.tipo,r.fecha_lectura,r.id_periodo''',
                           (case['id_comunidad'], case['fecha_fin'])).fetchall()
    import case_year_comparison
    reference = case_year_comparison.reference_snapshot(con, case)
    snapshot = dict(case=dict(case), invoices=[dict(r) for r in invoices], owners=[dict(r) for r in owners],
                    history=reference,
                    readings=[dict(r) for r in readings], settings=settings,
                    profile=[profile.key, profile.version, profile.source_sha256,
                             [(c.key, c.allocation_method, c.required) for c in profile.concepts]])
    # El estado cambia al generar salidas; no cambia lo que el usuario revisó.
    snapshot['case'] = {k: case[k] for k in ('id_case', 'id_comunidad', 'id_periodo', 'fecha_inicio', 'fecha_fin')}
    from supply_inventory import entries
    contracts = entries(con, case['id_comunidad'])
    if contracts:
        snapshot['inventory'] = contracts
    snapshot['adjustments'] = adjustment_history(con, case['id_comunidad'], case['id_periodo'])
    snapshot['cross_period'] = previous_overlaps(con, case['id_comunidad'], case['id_periodo'])
    signature = hashlib.sha256(json.dumps(snapshot, sort_keys=True, default=str).encode()).hexdigest()
    reviews = _read(con, case, f'coherence_reviews:{case_id}', [])
    if not isinstance(reviews, list):
        raise ValueError('El registro de decisiones de coherencia no es válido')
    reviews = [r for r in reviews if isinstance(r, dict) and r.get('reason')]
    findings = []
    notes = []

    def add(key, message, can_accept=True, basis=()):
        fingerprint = _fingerprint(key, message, basis)
        # Las decisiones antiguas sólo guardaban la firma de todo el expediente.
        accepted = can_accept and any(
            r.get('key') == key and (r.get('finding_signature') == fingerprint or r.get('signature') == signature)
            for r in reviews
        )
        findings.append(Finding(key, message, can_accept, accepted, fingerprint))

    def uses_coefficients(concept):
        if concept.allocation_method != 'coefficient':
            return False
        if concept.required:
            return True
        for source in (concept.actual_source, concept.billed_source):
            if source and source.startswith('period_parameters.'):
                row = con.execute('SELECT numeric_value FROM period_parameters WHERE id_comunidad=? AND id_periodo=? AND parameter_key=?',
                                  (case['id_comunidad'], case['id_periodo'], source.split('.', 1)[1])).fetchone()
                if row and row[0] is not None and _number(row[0]) != 0:
                    return True
        return False

    if any(uses_coefficients(c) for c in profile.concepts):
        try:
            weights = [_number(r['coeficiente']) for r in owners]
        except ValueError:
            weights = []
        if not weights or any(not v.is_finite() or v <= 0 for v in weights):
            add('coefficients_invalid', 'Hay coeficientes nulos, negativos o inválidos. Corrige el listado de viviendas.', False)
        else:
            total = sum(weights)
            if settings['coefficient_mode'] == 'percent' and abs(total - 100) > Decimal('0.01'):
                add('coefficients_total', f'Los porcentajes suman {total} %, deben sumar 100 % (tolerancia 0,01).', False)
            else:
                notes.append(f'Coeficientes: suma {total}; ' + ('porcentajes comprobados.' if settings['coefficient_mode'] == 'percent'
                             else 'pesos relativos normalizados por su suma para repartir.'))

    for invoice in invoices:
        try:
            start, end = (date.fromisoformat(str(invoice[k])) for k in ('fecha_inicio', 'fecha_fin'))
        except ValueError:
            continue  # El control de campos obligatorios ya señala las fechas ausentes.
        if start > end:
            add(f'invoice_dates:{invoice["id_factura"]}',
                f'Factura {invoice["num_factura"] or invoice["id_factura"]}: el inicio debe ser anterior al fin.', False)
            continue
        if start == end:
            # Un servicio puntual (reparación, revisión) dura un día y no hay
            # nada que confirmar; en un suministro suele ser un error de lectura.
            if _is_metered(invoice):
                add(f'invoice_single_day:{invoice["id_factura"]}',
                    f'Factura {invoice["num_factura"] or invoice["id_factura"]} de {invoice["tipo_suministro"]}: '
                    f'empieza y termina el {start}. Confirma que es un servicio puntual o corrige el período.',
                    basis=(invoice,))
            continue
    for invoice in invoices:
        try:
            fixed, variable, total = (_number(invoice[k] or 0) for k in ('termino_fijo', 'termino_variable', 'importe_total'))
        except ValueError:
            continue
        components = fixed + variable
        if not components or not total or abs(components - total) <= Decimal('0.01'):
            continue
        ratio = total / components
        # El agua lleva un 10 % de IVA: una diferencia mayor es un bloque sin leer.
        highest = Decimal('1.15') if str(invoice['tipo_suministro']).upper() == 'AGUA' else Decimal('1.40')
        if ratio < Decimal('0.98') or ratio > highest:
            add(f'invoice_components:{invoice["id_factura"]}',
                f'Factura {invoice["num_factura"] or invoice["id_factura"]} de {invoice["tipo_suministro"]}: '
                f'término fijo + variable = {components} € y total = {total} €. La diferencia es mayor que '
                'los impuestos habituales; revisa el desglose en la factura. El Excel reparte el total '
                'entre fijo y variable en proporción a ese desglose.')
    if not settings['comparisons']:
        notes.append('Consumos no comparados: declara qué suministro y contador son equivalentes y sus unidades. Agua general y ACS pueden medir consumos diferentes.')
    for index, rule in enumerate(settings['comparisons']):
        label = f'{rule["invoice_type"]} → {rule["reading_type"]}'
        selected = [r for r in invoices if str(r['tipo_suministro']).upper() == rule['invoice_type']
                    and (not rule['cups'] or normalise_cups(r['cups_o_referencia']) == rule['cups'])]
        units = {normalise_unit(r['unidad_consumo']) for r in selected}
        points = {normalise_cups(r['cups_o_referencia']) for r in selected}
        if not selected or units != {rule['invoice_unit']} or rule['invoice_unit'] != rule['reading_unit'] or len(points) != 1 or not all(points):
            notes.append(f'{label}: no comparable; faltan facturas, unidades equivalentes o un único punto de suministro identificado.')
            continue
        # Usar las mismas lecturas efectivas y aprobaciones que el reparto.
        from case_distribution import _boundary_reading_dates, _consumption_weights, DistributionBlockedError
        concept = next((c for c in profile.concepts if c.allocation_method == 'consumption'
                        and c.key.startswith('acs_' if rule['reading_type'] == 'ACS' else 'heating_')), None)
        if concept is None:
            notes.append(f'{label}: no hay un concepto de consumo compatible en el perfil.')
            continue
        try:
            initial, final = _boundary_reading_dates(con, case, rule['reading_type'])
            amounts = _consumption_weights(con, case, concept, [r['id_propietario'] for r in owners])
        except DistributionBlockedError as error:
            add(f'consumption_readings:{index}', f'{label}: {error}.', False)
            continue
        intervals = sorted((str(r['fecha_inicio']), str(r['fecha_fin'])) for r in selected)
        if (intervals[0][0], intervals[-1][1]) != (initial, final) or any(a[1] != b[0] for a, b in zip(intervals, intervals[1:])):
            notes.append(f'{label}: no comparable; las facturas no cubren sin huecos ni solapes el intervalo de lecturas {initial} a {final}. No se prorratea el consumo.')
            continue
        try:
            billed_values = [_number(r['consumo_total']) for r in selected if r['consumo_total'] is not None]
        except ValueError:
            billed_values = []
        if len(billed_values) != len(selected) or any(not v.is_finite() or v < 0 for v in billed_values):
            add(f'consumption_invalid:{index}', f'{label}: falta un consumo facturado válido.', False)
            continue
        billed, measured = sum(billed_values), sum(amounts.values())
        difference = abs(billed - measured)
        tolerance = abs(billed) * Decimal(settings['consumption_tolerance_percent']) / 100
        message = f'{label}, {initial} a {final}: facturas {billed} {rule["invoice_unit"]}; viviendas {measured} {rule["reading_unit"]}; diferencia {difference}.'
        if difference > tolerance:
            add(f'consumption_difference:{index}', message + f' Supera la tolerancia del {settings["consumption_tolerance_percent"]} %. Revisa lecturas, usos comunes o pérdidas.',
                basis=selected)
        else:
            notes.append(message + ' Dentro de la tolerancia.')
    historical_findings, historical_notes = case_year_comparison.evaluate(
        con, case, profile, settings, invoices, owners, reference)
    by_id = {str(invoice['id_factura']): invoice for invoice in invoices}
    for key, message in historical_findings:
        kind, identifier = key.split(':')[:2]
        basis = (by_id[identifier],) if kind == 'historical_invoice' and identifier in by_id else ()
        add(key, message, basis=basis)
    findings.extend(supply_findings(con, case['id_comunidad'], case['id_periodo'], notes=notes))
    notes.extend(historical_notes)
    return CoherenceReport(signature, tuple(findings), tuple(notes))


def _point(row):
    from community_cups import normalize_cups
    value = row['cups_o_referencia']
    return normalize_cups(value) or normalise_cups(value)


def previous_overlaps(con, community, period):
    """Asigna la revisión al ejercicio posterior y conserva ambas facturas."""
    pairs = con.execute("""
        SELECT f.id_factura,g.id_factura,p.nombre
        FROM facturas f JOIN periodos current ON current.id_periodo=f.id_periodo
        JOIN periodos p ON p.id_comunidad=f.id_comunidad AND p.fecha_inicio<current.fecha_inicio
        JOIN facturas g ON g.id_periodo=p.id_periodo AND g.id_comunidad=f.id_comunidad
             AND g.tipo_suministro=f.tipo_suministro
        WHERE f.id_comunidad=? AND f.id_periodo=? AND f.tipo_suministro IN ('GAS','ELECTRICIDAD','AGUA')
          AND g.fecha_inicio<f.fecha_fin AND f.fecha_inicio<g.fecha_fin
        ORDER BY f.id_factura,g.id_factura""", (community, period)).fetchall()
    result = []
    for current, other, name in pairs:
        a, b = [dict(con.execute("SELECT * FROM facturas WHERE id_factura=?", (ident,)).fetchone())
                for ident in (current, other)]
        if _point(a) and _point(b) and _point(a) != _point(b):
            continue
        result.append((name, a, b))
    return result


def _missing_points(con, community, period, first, last, rows):
    """Solo CUPS documentados y con actividad en un ejercicio anterior comparable."""
    from case_year_comparison import comparable_interval
    from community_cups import normalize_cups
    previous = con.execute("""SELECT id_periodo,nombre,fecha_inicio,fecha_fin FROM periodos
        WHERE id_comunidad=? AND id_periodo<>? AND fecha_fin<=?
        ORDER BY fecha_fin DESC,id_periodo DESC LIMIT 2""", (community, period, first.isoformat())).fetchall()
    if not previous or (len(previous) == 2 and previous[0][3] == previous[1][3]):
        return
    old_id, name, begin, end = previous[0]
    if not comparable_interval((first, last), (begin, end), Decimal(10)):
        return
    current = {(r['tipo_suministro'], _point(r)) for r in rows}
    previous_points = {}
    for row in con.execute("""SELECT * FROM facturas WHERE id_comunidad=? AND id_periodo=?
            AND tipo_suministro IN ('GAS','ELECTRICIDAD','AGUA') ORDER BY id_factura""",
            (community, old_id)):
        point = normalize_cups(row['cups_o_referencia'])
        key = row['tipo_suministro'], point
        if point and key not in current:
            previous_points.setdefault(key, []).append(row)
    for (kind, point), basis in previous_points.items():
        if sum(Decimal(str(r['importe_total'] or 0)) for r in basis) <= 0:
            continue
        suppliers = ', '.join(sorted({r['proveedor'] for r in basis if r['proveedor']}))
        yield kind, point, basis, (f'{kind} · CUPS {point} sin facturas en todo el ejercicio. '
                                   f'Figura en {name} ({suppliers or "proveedor sin identificar"}). '
                                   'Revisa las facturas o justifica la baja.')


def _coverage(rows, first, last):
    groups = {}
    for row in rows:
        supply = row['tipo_suministro']
        if supply not in ('GAS', 'ELECTRICIDAD', 'AGUA'):
            continue
        point = _point(row)
        groups.setdefault(supply, {}).setdefault(point, []).append(row)
    for supply, points in groups.items():
        for point, invoices in points.items():
            intervals = []
            for row in invoices:
                try:
                    start, end = (date.fromisoformat(str(row[k])) for k in ('fecha_inicio', 'fecha_fin'))
                except ValueError:
                    continue
                if start <= end and start <= last and end >= first:
                    intervals.append((start, end))
            if not intervals and len(points) == 1:
                continue
            lengths = [(end - start).days + 1 for start, end in set(intervals)]
            monthly_count = sum(21 <= days <= 40 for days in lengths)
            threshold = 21 if monthly_count > len(lengths) / 2 else 28
            established = (monthly_count >= 2 and
                           max(s for s, _ in intervals) > min(e for _, e in intervals))
            covered_until = first
            gaps = []
            requires_review = len(points) > 1
            for start, end in [*sorted(intervals), (last + timedelta(days=1), last)]:
                days = (start - covered_until).days
                internal = covered_until > first and start <= last
                if days > 0 and (internal or established or days >= threshold):
                    # Un único recibo en un alta parcial no demuestra por sí solo un año de actividad.
                    if internal or days <= 45 or established:
                        requires_review = True
                    gaps.append(f'del {covered_until:%d/%m/%Y} al {start - timedelta(days=1):%d/%m/%Y}')
                covered_until = max(covered_until, end + timedelta(days=1))
            if gaps:
                label = f' · CUPS {point or "sin identificar"}' if len(points) > 1 or point else ''
                yield supply, point, invoices, requires_review, (
                    f'No hay facturas de {supply}{label} ' + ' ni '.join(gaps) + '.')


def _ref(value):
    return ''.join(str(value or '').upper().split())


def _visual_ref(value):
    return _ref(value).translate(str.maketrans("OI", "01"))


def _compatible_original(credit, original):
    from supply_inventory import _provider
    return (original['importe_total'] > 0 and bool(_ref(original['num_factura']))
            and credit['tipo_suministro'] == original['tipo_suministro']
            and bool(_provider(credit['proveedor']))
            and _provider(credit['proveedor']) == _provider(original['proveedor'])
            and (not _point(credit) or not _point(original) or _point(credit) == _point(original)))


def _manual_signature(credit, original, raw):
    return _fingerprint(str(credit['id_factura']), str((original['id_factura'], sorted(raw))), [credit, original])


def original_choices(con, community, ident):
    credit = con.execute("SELECT * FROM facturas WHERE id_comunidad=? AND id_factura=?",
                         (community, ident)).fetchone()
    if not credit or credit['importe_total'] >= 0:
        return {}
    rows, links = adjustment_context(con, community, credit['id_periodo'])
    raw = links.get(ident, {}).get('ajuste_original', set())
    return {f"{r['num_factura']} · {r['proveedor']} · {r['ejercicio']} · {r['fecha_factura']} · {r['importe_total']:.2f} € · "
            f"{_point(r) or 'sin CUPS'} · ID {r['id_factura']}":
            (r['id_factura'], _manual_signature(credit, r, raw))
            for r in reversed(rows) if _compatible_original(credit, r)}


def bind_original(con, community, item, choice, reason):
    if not item.key.startswith('reference:') or not reason.strip():
        raise ValueError('Selecciona el original e indica el motivo de la corrección.')
    ident = int(item.key.split(':')[1])
    from database_backup import backup_connection
    backup_connection(con, reason='before_coherence_review')
    with con:
        con.execute('BEGIN IMMEDIATE')
        row = con.execute("SELECT id_periodo FROM facturas WHERE id_comunidad=? AND id_factura=?",
                          (community, ident)).fetchone()
        if (not row or item not in supply_findings(con, community, row[0])
                or choice not in original_choices(con, community, ident).values()):
            raise ValueError('La factura ha cambiado. Actualiza la revisión.')
        scope = dict(id_comunidad=community, id_periodo=row[0])
        history = _read(con, scope, 'credit_links', [])
        history.append(dict(credit=ident, original=choice[0], signature=choice[1],
                            actor='usuario_local', reason=reason.strip(), reviewed_at=datetime.now(UTC).isoformat()))
        _write(con, scope, 'credit_links', history)


def adjustment_context(con, community, period):
    """Movimientos emitidos hasta este ejercicio. No reabrir ejercicios cerrados por cargos futuros."""
    rows = con.execute("""SELECT f.*, p.nombre AS ejercicio FROM facturas f
        JOIN periodos p ON p.id_periodo=f.id_periodo AND p.id_comunidad=f.id_comunidad
        WHERE f.id_comunidad=? AND (p.id_periodo=? OR p.fecha_inicio <
            (SELECT fecha_inicio FROM periodos WHERE id_periodo=?))
        ORDER BY f.id_factura""", (community, period, period)).fetchall()
    links = {}
    for ident, field, value in con.execute("""
            SELECT a.id_factura,e.field_name,e.value FROM facturas f
            JOIN archivos_procesados a ON a.id_factura=f.id_factura
            JOIN extraction_candidates e ON a.nombre_archivo='source_document:' || e.id_document
            WHERE f.id_comunidad=? AND a.resultado='ok'
              AND e.validation_status='validated' AND e.field_name IN ('ajuste_original','ajuste_tipo')
            """, (community,)):
        links.setdefault(ident, {}).setdefault(field, set()).add(value)
    by_id = {r['id_factura']: r for r in rows}
    for pid in {r['id_periodo'] for r in rows if r['importe_total'] < 0}:
        history = _read(con, dict(id_comunidad=community,id_periodo=pid), 'credit_links', [])
        for ident, record in {e['credit']:e for e in history}.items():
            credit, old = by_id.get(ident), by_id.get(record['original'])
            if credit is None or credit['id_periodo'] != pid:
                continue
            info = links.setdefault(ident, {})
            raw = info.get('ajuste_original', set())
            if (old is not None and _compatible_original(credit, old)
                    and record['signature'] == _manual_signature(credit, old, raw)):
                info['ajuste_original'] = {old['num_factura']}
                info['confirmed_id'] = {old['id_factura']}
            else:
                info['stale'] = {ident}
    return rows, links


def adjustment_history(con, community, period):
    rows, links = adjustment_context(con, community, period)
    numbers = set()
    def related(r):
        refs = links.get(r['id_factura'], {}).get('ajuste_original', ())
        return {(r['tipo_suministro'], _ref(v)) for v in [r['num_factura'], *refs] if _ref(v)}
    for r in rows:
        if r['id_periodo'] == period and (r['id_factura'] in links or (r['importe_total'] or 0) < 0):
            numbers.update(related(r))
    result = [(r['id_factura'], {k:sorted(v) for k,v in links[r['id_factura']].items()})
              for r in rows if r['id_periodo'] == period and r['id_factura'] in links]
    remaining = [r for r in rows if r['id_periodo'] != period]
    while numbers:
        connected = [r for r in remaining if numbers & related(r)]
        if not connected:
            break
        for r in connected:
            numbers.update(related(r))
            remaining.remove(r)
            result.append((dict(r), {k: sorted(v) for k,v in links.get(r['id_factura'], {}).items()}))
    return result


def _check_groups(rows, links, period, add, notes):
    from supply_inventory import _provider
    def euros(amount):
        return f"{amount:.2f}".replace(".", ",") + " €"

    def references(r):
        return {_ref(v) for v in links.get(r['id_factura'], {}).get('ajuste_original', ()) if _ref(v)}

    def key(r, number):
        return r['tipo_suministro'], _provider(r['proveedor']), _ref(number)

    index, parents, groups = {}, {}, {}
    handled, cancelled, pairs = set(), set(), []
    for r in rows:
        if _ref(r['num_factura']):
            index.setdefault(key(r, r['num_factura']), []).append(r)
    for r in rows:
        ident = r['id_factura']
        refs = references(r)
        current = r['id_periodo'] == period
        copies = index.get(key(r, r['num_factura']), [])
        if current and len(copies) > 1 and (r['importe_total'] < 0 or ident in links):
            add(f"duplicate:{ident}", f"Documento duplicado {r['num_factura']} · {r['proveedor']}. "
                "Corrige el registro repetido antes de repartir.", copies, False)
        candidates = [old for ref in sorted(refs) for old in index.get(key(r, ref), ())]
        info = links.get(ident, {})
        if 'confirmed_id' in info:
            candidates = [old for old in candidates if old['id_factura'] in info['confirmed_id']]
        if r['importe_total'] < 0 and (_is_metered(r) or 'ajuste_tipo' in info):
            similar = [old for old in rows if refs and _compatible_original(r, old)
                       and any(_visual_ref(old['num_factura']) == _visual_ref(ref) for ref in refs)
                       and _ref(old['num_factura']) not in refs]
            problem = None
            if 'stale' in info:
                problem = 'Cambió el abono o su original. Vuelve a verificar el vínculo.'
            elif not refs:
                problem = 'Falta la referencia de la factura original.'
            elif len(refs) != 1 or len(candidates) > 1:
                problem = 'Referencia ambigua.'
            elif similar and 'confirmed_id' not in info:
                problem = 'Posible confusión OCR entre 0/O o 1/I. Comprueba el número en el documento.'
            elif not candidates:
                problem = 'No se encontró el original o el proveedor no coincide. Revisa la referencia.'
            elif candidates[0]['importe_total'] > 0 and not _compatible_original(r, candidates[0]):
                problem = 'El proveedor o el punto de suministro no coincide.'
            if problem:
                if current:
                    add(f"reference:{ident}", f"{r['tipo_suministro']} · {r['proveedor'] or 'sin proveedor'} · "
                        f"Abono {r['num_factura'] or ident} · Original {', '.join(sorted(refs)) or 'sin identificar'}. "
                        f"{problem} Vincula la factura original.", [r,*candidates,*similar], False)
                handled.add(ident)
                continue
        if not refs:
            continue
        if len(refs) != 1 or len(candidates) > 1:
            if current:
                add(f"ambiguous:{ident}", f"{r['num_factura']} · Referencia original ambigua.", [r,*candidates], False)
            continue
        if not candidates:
            conflicts = [old for old in rows if old['tipo_suministro'] == r['tipo_suministro']
                         and _ref(old['num_factura']) in refs]
            if current and conflicts:
                add(f"issuer:{ident}", f"{r['num_factura']} · El proveedor no coincide con la factura vinculada.",
                    [r, *conflicts], False)
            continue
        old = candidates[0]
        oid = old['id_factura']
        parents[ident] = old
        if current and (oid == ident or old['importe_total'] <= 0):
            add(f"chain:{ident}", f"{r['num_factura']} · Cadena inválida: la referencia debe ser una factura positiva.",
                [r,old], False)
        if r['importe_total'] < 0:
            groups.setdefault(oid, []).append(r)
    for row in rows:
        ident = row['id_factura']
        if row['id_periodo'] != period or ident not in parents:
            continue
        path, seen, node = [], set(), row
        while node['id_factura'] in parents:
            if node['id_factura'] in seen:
                add(f"cycle:{ident}", f"{row['num_factura']} · Referencia circular entre rectificaciones.", path, False)
                break
            seen.add(node['id_factura'])
            path.append(node)
            node = parents[node['id_factura']]

    for oid, credits in groups.items():
        original = parents[credits[0]['id_factura']]
        basis = [original, *credits]
        current = [r for r in credits if r['id_periodo'] == period]
        total = _number(original['importe_total'])
        amount = -sum(_number(r['importe_total']) for r in credits)
        cross = original['id_periodo'] != period
        label = f"{original['num_factura']} ({original['ejercicio']}) · " + ', '.join(str(r['num_factura']) for r in credits)
        if total <= 0 or (not current and not any(
                r['id_periodo'] == period and parents.get(r['id_factura']) is original for r in rows)):
            continue
        if amount > total:
            if current:
                add(f"excess:{current[0]['id_factura']}", f"{label} · Abonos acumulados {euros(amount)} sobre "
                    f"{euros(total)}. Exceso de {euros(amount-total)}. Corrige los abonos.", basis, False)
            continue
        if len(credits) == 1 and not cross:
            continue
        valid = all(_point(r) and _point(r) == _point(original) and
                    r['fecha_inicio'] and r['fecha_fin'] and
                    all(r[k] == original[k] for k in ('fecha_inicio','fecha_fin')) and
                    normalise_unit(r['unidad_consumo']) and
                    normalise_unit(r['unidad_consumo']) == normalise_unit(original['unidad_consumo'])
                    for r in credits)
        fields = ('consumo_total','termino_fijo','termino_variable')
        valid = valid and all(r[k] is not None for r in basis for k in fields)
        if valid:
            net = [sum(_number(r[k]) for r in basis) for k in fields]
            valid = all(_number(r['consumo_total']) <= 0 for r in credits) and net[0] >= 0
            if amount == total:
                valid = valid and not any(net)
        if not valid:
            if current:
                add(f"group:{current[0]['id_factura']}", f"{label} · Revisa punto, fechas, consumo y desglose acumulado.",
                    basis, False)
            continue
        handled.update(r['id_factura'] for r in current)
        if amount == total:
            cancelled.update(r['id_factura'] for r in basis)
            if current:
                pairs.append(tuple(basis))
                notes.append(f"{label} se anulan entre sí (abono íntegro).")
        if current and (cross or amount < total):
            prefix = "Ajuste entre ejercicios. " if cross else ""
            add(f"adjustment:{current[0]['id_factura']}", f"{label} · {prefix}Revisa el importe acumulado "
                f"{euros(amount)} de {euros(total)}. Restan {euros(total-amount)}.", basis)
    return handled, cancelled, pairs, parents


def _invoice_checks(con, community, period, rows, notes, approved):
    """Los dos libros deben revisar las mismas facturas y las mismas decisiones."""
    result = []
    case = con.execute("SELECT id_case FROM regularization_cases WHERE id_comunidad=? AND id_periodo=?",
                       (community, period)).fetchone()
    if case:
        scope = dict(id_comunidad=community, id_periodo=period)
        approved = approved | {r.get("finding_signature") for r in
                               _read(con, scope, f"coherence_reviews:{case[0]}", []) if r.get("reason")}

    def add(key, message, basis, can_accept=True):
        fingerprint = _fingerprint(key, message, basis)
        result.append(Finding(key, message, can_accept, can_accept and fingerprint in approved, fingerprint))

    history, adjustments = adjustment_context(con, community, period)
    handled, cancelled, pairs, parents = _check_groups(history, adjustments, period, add, notes)
    dated = []
    for row in rows:
        try:
            a, b = (date.fromisoformat(str(row[k])) for k in ('fecha_inicio', 'fecha_fin'))
        except ValueError:
            continue
        if a < b:
            dated.append((row, a, b))

    def opposite(a, b, field):
        if a[field] is None or b[field] is None:
            return False
        return _number(a[field]) + _number(b[field]) == 0

    dated_ids = {row['id_factura'] for row, _, _ in dated}
    # Resolver primero los abonos, aunque la factura sustitutiva se importara antes.
    credits_first = sorted(rows, key=lambda row: row['importe_total'] >= 0)
    for credit in credits_first:
        cid = credit['id_factura']
        if cid in handled:
            continue
        info = adjustments.get(cid, {})
        refs = info.get('ajuste_original', set())
        kind = info.get('ajuste_tipo', set())
        if not kind and _number(credit['importe_total'] or 0) >= 0:
            continue
        originals = [r for r in rows if r['num_factura'] in refs and r['id_factura'] != cid
                     and r['tipo_suministro'] == credit['tipo_suministro']]
        if cid in parents:
            originals = [parents[cid]]
        number = credit['num_factura'] or cid
        label = f"{credit['tipo_suministro']} · {number} · original {', '.join(sorted(refs)) or 'sin identificar'}"
        if 'rectificativa' in kind and credit['importe_total'] >= 0:
            if len(originals) == 1 and originals[0]['id_factura'] in cancelled:
                old = originals[0]
                if (old['proveedor'] == credit['proveedor'] and _point(old) == _point(credit)
                        and old['fecha_inicio'] == credit['fecha_inicio'] and old['fecha_fin'] == credit['fecha_fin']):
                    if old['id_periodo'] != period:
                        add(f"adjustment:{cid}", f"{label}. Sustituye una factura de {old['ejercicio']}. "
                            "Confirma la imputación entre ejercicios.", [credit, old])
                    continue
            add(f"adjustment:{cid}", f"{label}. Rectificativa pendiente. Comprueba qué factura sustituye "
                "antes de sumar los importes.", [credit, *originals], not originals)
            continue
        if not _is_metered(credit) and not kind:
            continue
        reason = "Confirma la factura original del abono"
        hard = False
        if len(originals) == 1 and len(refs) == 1:
            original = originals[0]
            oid = original['id_factura']
            if not credit['proveedor'] or cid not in parents:
                reason = "El proveedor no coincide"
            elif credit['consumo_total'] and original['consumo_total'] and credit['consumo_total'] * original['consumo_total'] > 0 and opposite(credit, original, 'importe_total'):
                reason, hard = "El consumo del abono tiene el mismo signo que el original", True
            elif not _point(credit) or _point(credit) != _point(original):
                reason = "El punto de suministro no coincide o falta"
            elif not credit['fecha_inicio'] or not credit['fecha_fin'] or any(
                    credit[k] != original[k] for k in ('fecha_inicio','fecha_fin')):
                reason = "El período no coincide"
            elif oid in cancelled or not credit['importe_total'] < 0 or not opposite(credit, original, 'importe_total'):
                reason = "Revisa el importe y los abonos ya aplicados"
            elif (not normalise_unit(credit['unidad_consumo']) or
                  normalise_unit(credit['unidad_consumo']) != normalise_unit(original['unidad_consumo'])
                  or not opposite(credit, original, 'consumo_total')):
                reason, hard = "El consumo del abono no compensa el original", True
            elif not all(opposite(credit, original, k) for k in ('termino_fijo','termino_variable')):
                reason = "El desglose fijo y variable no compensa el original"
            else:
                cancelled.update((oid, cid))
                pairs.append((original, credit))
                notes.append(f"{original['num_factura']} y {number} se anulan entre sí (abono íntegro).")
                continue
        if not refs and not kind and cid in dated_ids and any(
                other['tipo_suministro'] == credit['tipo_suministro']
                and (not _point(credit) or not _point(other) or _point(credit) == _point(other))
                and str(credit['fecha_inicio']) < str(other['fecha_fin'])
                and str(other['fecha_inicio']) < str(credit['fecha_fin'])
                and other['importe_total'] > 0 and credit['termino_fijo'] is not None
                and credit['termino_variable'] is not None for other, _, _ in dated if other['id_factura'] not in cancelled):
            # El solape sin referencia ya exige la revisión de ambas filas.
            continue
        if credit['importe_total'] >= 0:
            reason, hard = "El abono no tiene importe negativo", True
        if _is_metered(credit) and (credit['termino_fijo'] is None or credit['termino_variable'] is None):
            reason, hard = "Falta el desglose del abono", True
        add(f"adjustment:{cid}", f"{label}. {reason}. Revisa la factura y el abono.", [credit, *originals], not hard)
    dated = [item for item in dated if item[0]['id_factura'] not in cancelled]
    for index, (first, start, end) in enumerate(dated):
        for second, other_start, other_end in dated[index + 1:]:
            if first['tipo_suministro'] != second['tipo_suministro']:
                continue
            a, b = (normalise_cups(r['cups_o_referencia']) for r in (first, second))
            if a and b and a != b:
                continue
            if not _is_metered(first):
                # Dos proveedores distintos no se duplican entre sí.
                providers = {str(r['proveedor'] or '').strip().casefold() for r in (first, second)}
                if len(providers) == 2 and '' not in providers:
                    continue
            if max(start, other_start) < min(end, other_end):
                certainty = 'Solape' if a and b else 'Posible solape (falta identificar el punto de suministro)'
                add(f'overlap:{first["id_factura"]}:{second["id_factura"]}',
                    f'{certainty}: {first["num_factura"] or first["id_factura"]} y '
                    f'{second["num_factura"] or second["id_factura"]} de {first["tipo_suministro"]}, '
                    f'{max(start, other_start)} a {min(end, other_end)}. Revisa la coherencia de duplicados, abonos o rectificaciones.',
                    basis=(first, second))

    return result, pairs


def _coverage_rows(rows, pairs):
    """Un abono nunca acredita servicio. Un abono parcial conserva el cargo."""
    cancelled = {row['id_factura'] for pair in pairs for row in pair}
    return [r for r in rows if r['id_factura'] not in cancelled and (r['importe_total'] or 0) >= 0]


def _uncovered_cancellations(pairs, active):
    # Incluso sin inventario ni recibos vecinos, la anulación deja un tramo que revisar.
    for original, *credits in pairs:
        credit = credits[0]
        numbers = ', '.join(str(r['num_factura']) for r in credits)
        if not _is_metered(original):
            continue
        kind, point = original['tipo_suministro'], _point(original)
        try:
            cursor = date.fromisoformat(original['fecha_inicio'])
            end = date.fromisoformat(original['fecha_fin'])
        except (ValueError, TypeError):
            continue
        intervals = []
        basis = [original, *credits]
        for row in active:
            if (row['tipo_suministro'], _point(row)) != (kind, point) or not row['importe_total']:
                continue
            try:
                a, b = (date.fromisoformat(row[k]) for k in ('fecha_inicio', 'fecha_fin'))
            except (ValueError, TypeError):
                continue
            if a <= b and b >= cursor and a <= end:
                intervals.append((a, b))
                basis.append(row)
        gaps = []
        for a, b in sorted(intervals):
            if a > cursor:
                gaps.append((cursor, a - timedelta(days=1)))
            if b >= end:
                break
            cursor = max(cursor, b + timedelta(days=1))
        else:
            if cursor <= end:
                gaps.append((cursor, end))
        if gaps:
            dates = ' ni '.join(f'del {a:%d/%m/%Y} al {b:%d/%m/%Y}' for a, b in gaps)
            yield (f"cancelled:{original['id_factura']}:{credit['id_factura']}",
                   f"{kind} · {point} · {original['num_factura']} anulada por {numbers}. "
                   f"Sin factura de sustitución {dates}. Incorpórala o justifica la ausencia.", basis)


def supply_findings(con, community, period, *, notes=None):
    """Decisiones comunes a los dos Excel. Nunca rellenar ceros ni sumar CUPS distintos."""
    info = con.execute("SELECT nombre,fecha_inicio,fecha_fin FROM periodos WHERE id_comunidad=? AND id_periodo=?",
                       (community, period)).fetchone()
    if not info:
        return []
    rows = con.execute("SELECT * FROM facturas WHERE id_comunidad=? AND id_periodo=? ORDER BY id_factura",
                       (community, period)).fetchall()
    scope = dict(id_comunidad=community, id_periodo=period)
    history = _read(con, scope, 'supply_reviews', [])
    approved = {r['fingerprint'] for r in history if r.get('reason')}
    result, pairs = _invoice_checks(con, community, period, rows, notes if notes is not None else [], approved) if rows else ([], [])

    def add(key, message, basis):
        key = f'supply:{period}:{key}'
        message = f'{info[0]} · {message}'
        fingerprint = _fingerprint(key, message, basis)
        result.append(Finding(key, message, True, fingerprint in approved, fingerprint))

    for row in rows:
        kind = row['tipo_suministro']
        if kind not in ('GAS', 'ELECTRICIDAD', 'AGUA'):
            continue
        ident = row['id_factura']
        fields = []
        if row['consumo_total'] == 0:
            fields.append('consumo')
        if row['importe_total'] and 0 in (row['termino_fijo'], row['termino_variable']):
            components = dict(con.execute("SELECT component_key,amount FROM invoice_components WHERE id_factura=?",
                                          (ident,)))
            for key, name, label in (('fixed', 'termino_fijo', 'término fijo'),
                                     ('variable', 'termino_variable', 'término variable')):
                if row[name] == 0 and (components.get(key) != 0 or
                        (row['termino_fijo'] or 0) + (row['termino_variable'] or 0) != row['importe_total']):
                    fields.append(label)
        if not fields:
            continue
        # Un desglose conjunto confirmado conserva la decisión manual en el documento.
        if fields == ['consumo'] and con.execute("""
            SELECT 1 FROM archivos_procesados a JOIN extraction_candidates e
              ON a.nombre_archivo='source_document:' || e.id_document ||
                 CASE WHEN e.field_name='consumo_kwh_gas' THEN ':GAS' ELSE '' END
            WHERE a.id_factura=? AND e.validation_status='validated' AND e.source LIKE 'manual%'
              AND e.field_name IN ('consumo_total',?,?) AND trim(e.value) IN ('0','0.0','0,0','0.00','0,00')
            """, (ident, 'consumo_' + normalise_unit(row['unidad_consumo']),
                  'consumo_kwh_' + kind.lower())).fetchone():
            continue
        add(f'zero:{ident}', f"{kind} {row['num_factura'] or 'sin número'} · ID {ident} · "
            f"{row['proveedor'] or ''} · {row['fecha_factura'] or 'sin fecha'} · "
            f"Cero sin confirmar en {', '.join(fields)}. Comprueba el original antes de justificarlo.", [row])
    if info[1] and info[2]:
        first, last = date.fromisoformat(info[1]), date.fromisoformat(info[2])
        import supply_inventory
        contracts = supply_inventory.entries(con, community)
        managed = {(c['kind'], c['point']) for c in contracts if c['starts'] <= info[2]}
        active = _coverage_rows(rows, pairs)
        for key, message, basis in _uncovered_cancellations(pairs, active):
            add(key, message, basis)
        unmanaged = [r for r in active if (r['tipo_suministro'], _point(r)) not in managed]
        for name, a, b in previous_overlaps(con, community, period):
            start = max(a['fecha_inicio'], b['fecha_inicio'])
            end = min(a['fecha_fin'], b['fecha_fin'])
            add(f"cross:{a['id_factura']}:{b['id_factura']}",
                f"Posible solape entre ejercicios · {a['tipo_suministro']} · "
                f"{_point(a) or _point(b) or 'punto sin identificar'} · "
                f"{a['num_factura'] or a['id_factura']} y {b['num_factura'] or b['id_factura']} "
                f"del ejercicio {name} coinciden de {start} a {end}. Verifica ambos recibos.", [a, b])
        for key, message, basis in supply_inventory.checks(contracts, active, first, last):
            add(key, message, basis)
        for kind, point, basis, message in _missing_points(con, community, period, first, last, active):
            if (kind, point) not in managed:
                add(f'missing:{kind}:{point}', message, basis)
        for kind, point, basis, requires_review, message in _coverage(unmanaged, first, last):
            if requires_review:
                add(f'gap:{kind}:{point}', message, basis)
    return result


def accept_supply(con, community, item, reason, actor='usuario_local'):
    if not reason.strip() or not actor.strip():
        raise ValueError('Indica el motivo y quién confirma la revisión.')
    if not item.can_accept:
        raise ValueError('Corrige el dato antes de exportar.')
    period = int(item.key.split(':')[1])
    if not item.key.startswith('supply:'):
        current = con.execute("SELECT id_periodo FROM facturas WHERE id_comunidad=? AND id_factura=?",
                              (community, period)).fetchone()
        if not current:
            raise ValueError('La factura cambió. Actualiza la revisión.')
        period = current[0]
    scope = dict(id_comunidad=community, id_periodo=period)
    from database_backup import backup_connection
    backup_connection(con, reason='before_coherence_review')
    with con:
        con.execute('BEGIN IMMEDIATE')
        if item not in supply_findings(con, community, period) or item.accepted:
            raise ValueError('Los datos cambiaron. Actualiza la revisión.')
        history = _read(con, scope, 'supply_reviews', [])
        history.append(dict(key=item.key, fingerprint=item.fingerprint, reason=reason.strip(),
                            actor=actor.strip(), reviewed_at=datetime.now(UTC).isoformat()))
        _write(con, scope, 'supply_reviews', history)


def plausibility_warnings(con, case_id) -> tuple[str, ...]:
    """Señales de que faltan datos. No bloquean: se confirman antes de las cartas."""
    case = _case(con, case_id)
    first, last = (date.fromisoformat(str(case[key])) for key in ('fecha_inicio', 'fecha_fin'))
    rows = con.execute("SELECT * FROM facturas WHERE id_comunidad=? AND id_periodo=?",
                       (case['id_comunidad'], case['id_periodo'])).fetchall()
    from supply_inventory import entries
    managed = {(c['kind'], c['point']) for c in entries(con, case['id_comunidad'])
               if c['starts'] <= last.isoformat()}
    if rows:
        _, pairs = _invoice_checks(con, case['id_comunidad'], case['id_periodo'], rows, [], set())
        rows = _coverage_rows(rows, pairs)
    rows = [r for r in rows if (r['tipo_suministro'], _point(r)) not in managed]
    warnings = [message for _, _, _, blocking, message in _coverage(rows, first, last) if not blocking]
    billed, actual = con.execute(
        'SELECT SUM(billed_cents),SUM(actual_cents) FROM owner_concept_results WHERE id_periodo=?',
        (case['id_periodo'],),
    ).fetchone()
    if billed and actual is not None and billed > 0 and not billed / 2 <= actual <= billed * 2:
        def euros(cents):
            return f'{cents / 100:,.2f}'.translate(str.maketrans(',.', '.,')) + ' €'
        warnings.append(f'El coste real que se reparte ({euros(actual)}) y lo cobrado ({euros(billed)}) '
                        'difieren más del doble. Comprueba que no falten facturas o cuotas.')
    return tuple(warnings)


def save_settings(con, case_id, settings, coefficients=None):
    case = _case(con, case_id)
    cleaned = validate_settings(settings)
    owners = {r[0] for r in con.execute("SELECT id_propietario FROM propietarios WHERE id_comunidad=? AND activo=1 AND tipo_unidad='vivienda'", (case['id_comunidad'],))}
    values = {}
    for owner, raw in (coefficients or {}).items():
        amount = _number(raw)
        if owner not in owners or not amount.is_finite() or amount < 0:
            raise ValueError('El coeficiente o la vivienda no son válidos')
        values[owner] = amount
    from database_backup import backup_connection
    backup_connection(con, reason='before_coherence_settings')
    with con:
        for owner, amount in values.items():
            con.execute('UPDATE propietarios SET coeficiente=? WHERE id_propietario=?', (float(amount), owner))
        _write(con, case, f'coherence_settings:{case_id}', cleaned)


def accept_finding(con, case_id, profile, key, reason, actor='usuario_local', *, expected_signature=None):
    reason, actor = str(reason).strip(), str(actor).strip()
    if not reason or not actor:
        raise ValueError('Indica el motivo de la aceptación y quién la realiza')
    report = evaluate(con, case_id, profile)
    if expected_signature is not None and report.signature != expected_signature:
        raise ValueError('Los datos cambiaron desde que abriste la revisión. Actualiza el panel antes de aceptar.')
    finding = next((r for r in report.pending if r.key == key), None)
    if finding is None or not finding.can_accept:
        raise ValueError('Este aviso debe corregirse o ya no corresponde a los datos actuales')
    case = _case(con, case_id)
    if key.startswith('supply:'):
        return accept_supply(con, case['id_comunidad'], finding, reason, actor)
    history = _read(con, case, f'coherence_reviews:{case_id}', [])
    history.append(dict(key=key, signature=report.signature, finding_signature=finding.fingerprint,
                        reason=reason, actor=actor,
                        reviewed_at=datetime.now(UTC).isoformat()))
    from database_backup import backup_connection
    backup_connection(con, reason='before_coherence_review')
    with con:
        _write(con, case, f'coherence_reviews:{case_id}', history)
