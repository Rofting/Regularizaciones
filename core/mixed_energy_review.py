"""Revisión atómica de los conceptos de una factura conjunta de TotalEnergies."""
import json
import math
import re
from datetime import datetime
from decimal import Decimal

import document_review
import expedient_service
import gestor_bd
from case_ingestion import _transaction

KINDS = {'ELECTRICIDAD': 'electricidad', 'GAS': 'gas', 'MANTENIMIENTO': 'servicios'}


def _issue(con, issue_id):
    row = con.execute('''
        SELECT i.id_issue, i.id_case, i.id_document, i.status AS issue_status,
               d.archived_path, d.eligibility_reason, d.sha256, c.id_comunidad,
               c.fecha_inicio AS case_start, c.fecha_fin AS case_end
          FROM review_issues i
          JOIN source_documents d ON d.id_document=i.id_document AND d.id_case=i.id_case
          JOIN regularization_cases c ON c.id_case=i.id_case
         WHERE i.id_issue=? AND i.code='ELIGIBILITY_REVIEW_REQUIRED'
           AND i.field_name='document.eligibility' AND i.detected_value='mixed_energy_supply'
    ''', (issue_id,)).fetchone()
    if row is None:
        raise ValueError('No se encuentra la incidencia de factura conjunta.')
    return row


def details(con, issue_id):
    doc = _issue(con, issue_id)['id_document']
    return dict(con.execute("""SELECT field_name, value FROM extraction_candidates
                               WHERE id_document=? AND validation_status!='rejected'""", (doc,)).fetchall())


def _money(value):
    text = '' if value is None else str(value).strip()
    if ',' in text:
        if not re.fullmatch(r'[+-]?(?:\d+|\d{1,3}(?:\.\d{3})+),\d{1,2}', text):
            raise ValueError(f'Importe no válido: {text}')
        text = text.replace('.', '').replace(',', '.')
    if not re.fullmatch(r'[+-]?\d+(?:\.\d{1,2})?', text):
        raise ValueError('Introduce un importe en euros, con un máximo de dos decimales.')
    return Decimal(text).quantize(Decimal('0.01'))


def _date(value):
    text = str(value or '').strip()
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d.%m.%Y', '%d-%m-%Y'):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    raise ValueError(f'Fecha no válida: {text}')


def _quantity(value, unit):
    text = '' if value is None else str(value).strip()
    if not text:
        return None
    if ',' in text and re.fullmatch(r'\d{1,3}(?:\.\d{3})+,\d+', text):
        text = text.replace('.', '')
    text = text.replace(',', '.')
    if not re.fullmatch(r'\d+(?:\.\d+)?', text) or not math.isfinite(float(text)):
        raise ValueError(f'Introduce un consumo en {unit} mayor o igual que cero.')
    normalized = format(Decimal(text), 'f')
    return normalized.rstrip('0').rstrip('.') if '.' in normalized else normalized


def _part(raw, kind):
    start, end = _date(raw.get('fecha_inicio')), _date(raw.get('fecha_fin'))
    if start > end:
        raise ValueError('El inicio del periodo es posterior al final.')
    number = str(raw.get('num_factura') or '').strip()
    if number.startswith('='):
        raise ValueError('El número de factura no puede empezar por =.')
    part = dict(importe_total=str(_money(raw.get('importe_total'))), fecha_inicio=start, fecha_fin=end,
                fecha_factura=_date(raw['fecha_factura']) if raw.get('fecha_factura') else None,
                num_factura=number or None)
    quantity = _quantity(raw.get('consumo_kwh'), 'kWh')
    if quantity is not None:
        if kind == 'MANTENIMIENTO':
            raise ValueError('Los servicios no tienen consumo energético.')
        part['consumo_kwh'] = quantity
    volume = _quantity(raw.get('consumo_m3'), 'm³')
    if volume is not None:
        if kind != 'GAS':
            raise ValueError('El volumen de gas solo corresponde al suministro de gas.')
        part['consumo_m3'] = volume
    return part


def _recover_gas_volume(con, doc, marker, start, end, kwh, value):
    try:
        volume = _quantity(value, 'm³')
    except ValueError:
        return None
    if volume is None:
        return None
    # La equivalencia del PDF debe coincidir también con los kWh ya confirmados.
    inserted = con.execute('''INSERT INTO invoice_components(id_factura,component_key,amount,unit)
        SELECT f.id_factura, 'consumo_m3', ?, 'm3' FROM facturas f
          JOIN archivos_procesados a ON a.id_factura=f.id_factura
         WHERE a.nombre_archivo=? AND f.tipo_suministro='GAS' AND f.fecha_inicio=? AND f.fecha_fin=?
           AND upper(trim(f.unidad_consumo))='KWH' AND f.consumo_total=?
           AND NOT EXISTS (SELECT 1 FROM extraction_candidates WHERE id_document=? AND field_name='consumo_m3_gas'
               AND (validation_status IN ('validated','rejected') OR source LIKE 'manual%'))
        ON CONFLICT(id_factura,component_key) DO NOTHING''',
        (float(volume), marker, start, end, float(kwh), doc)).rowcount
    return volume if inserted else None


def recover_missing_consumption(con, doc, values):
    """Completa consumos ausentes solo para el mismo documento y el período confirmado."""
    recovered = {}
    for kind in ('ELECTRICIDAD', 'GAS'):
        suffix = KINDS[kind]
        field = 'consumo_kwh_' + suffix
        span = str(values.get('periodo_' + suffix, '')).split(' – ')
        if len(span) != 2 or not values.get(field):
            continue
        try:
            quantity = _quantity(values[field], 'kWh')
            if quantity is None:
                continue
            start, end = map(_date, span)
        except ValueError:
            continue
        marker = f'source_document:{doc}' + (':GAS' if kind == 'GAS' else '')
        changed = con.execute('''UPDATE facturas SET consumo_total=?, unidad_consumo='kWh'
            WHERE id_factura=(SELECT id_factura FROM archivos_procesados WHERE nombre_archivo=?)
              AND tipo_suministro=? AND fecha_inicio=? AND fecha_fin=? AND consumo_total IS NULL
              AND upper(trim(coalesce(unidad_consumo,''))) IN ('','KWH')
              AND NOT EXISTS (SELECT 1 FROM extraction_candidates WHERE id_document=? AND field_name=?
                  AND (validation_status IN ('validated','rejected') OR source LIKE 'manual%'))''',
            (float(quantity), marker, kind, start, end, doc, field)).rowcount
        if changed:
            recovered[field] = quantity
        if kind == 'GAS':
            volume = _recover_gas_volume(con, doc, marker, start, end, quantity, values.get('consumo_m3_gas'))
            if volume is not None:
                recovered['consumo_m3_gas'] = volume
    if recovered:
        document_review.record_candidates(con, doc, recovered, source='analysis_recovery', validation_status='validated')


def _check_amounts(current, parts, total, electric_services, gas):
    amounts = {kind: _money(part['importe_total']) for kind, part in parts.items()}
    evidence = {}
    for key, entered, expected, label in (
        ('total_documento_conjunto', total, sum(amounts.values()), 'total del documento'),
        ('importe_electricidad_y_servicios', electric_services, amounts['ELECTRICIDAD'] + amounts['MANTENIMIENTO'], 'subtotal de luz y servicios'),
        ('importe_gas', gas, amounts['GAS'], 'subtotal de gas'),
    ):
        controls = [v for v in (current.get(key), entered) if v is not None and str(v).strip()]
        if not controls and key == 'total_documento_conjunto':
            raise ValueError('Indica el total impreso de la factura.')
        if any(_money(value) != expected for value in controls):
            raise ValueError(f'El desglose no cuadra con el {label}. Revisa los importes con impuestos.')
        if controls:
            evidence[key] = str(expected)
    return evidence


class ReviewConfirmationRequired(ValueError):
    """El documento necesita que el usuario compruebe y justifique la diferencia."""


def _similar_documents(con, community, provider, parts):
    rows = con.execute('''SELECT d.id_document, d.original_name, f.tipo_suministro, f.fecha_inicio,
                                 f.fecha_fin, f.importe_total, f.num_factura, f.fecha_factura
        FROM source_documents d JOIN regularization_cases c USING(id_case)
        JOIN archivos_procesados a ON a.nombre_archivo IN ('source_document:' || d.id_document,
          'source_document:' || d.id_document || ':GAS', 'source_document:' || d.id_document || ':MANTENIMIENTO')
        JOIN facturas f ON f.id_factura=a.id_factura
        WHERE c.id_comunidad=? AND f.proveedor=? COLLATE NOCASE AND d.eligibility_reason='mixed_energy_split'
        ORDER BY d.id_document''', (community, provider))
    matches = {}
    for row in rows:
        kind = row['tipo_suministro']
        part = parts.get(kind)
        if part is None or any(part[k] != row[k] for k in ('fecha_inicio','fecha_fin')):
            continue
        if _money(row['importe_total']) != _money(part['importe_total']):
            continue
        if any(part[k] and row[k] and str(part[k]).casefold() != str(row[k]).casefold()
               for k in ('num_factura','fecha_factura')):
            continue
        matches.setdefault((row['id_document'], row['original_name']), set()).add(kind)
    return [name for (_, name), kinds in matches.items() if kinds == set(KINDS)]


def resolve(con, case_id, issue_id, *, parts, confirmed_by='usuario_local', total_documento=None,
            subtotal_electricidad_servicios=None, subtotal_gas=None, justification=None):
    if set(parts) != set(KINDS) or not confirmed_by.strip():
        raise ValueError('Se necesitan los tres conceptos y la persona que los confirma.')
    parts = {kind: _part(parts[kind], kind) for kind in KINDS}
    with _transaction(con):
        row = _issue(con, issue_id)
        if row['id_case'] != case_id:
            raise ValueError('La incidencia no pertenece al expediente.')
        doc = row['id_document']
        base = f'source_document:{doc}'
        markers = {kind: base if kind == 'ELECTRICIDAD' else f'{base}:{kind}' for kind in KINDS}
        links = dict(con.execute('SELECT nombre_archivo,id_factura FROM archivos_procesados WHERE nombre_archivo IN (?,?,?)', tuple(markers.values())).fetchall())
        current = details(con, issue_id)
        evidence = _check_amounts(current, parts, total_documento, subtotal_electricidad_servicios, subtotal_gas)
        audit_value = json.dumps(parts, sort_keys=True, ensure_ascii=False)
        if row['issue_status'] == 'resolved' and row['eligibility_reason'] == 'mixed_energy_split':
            audit = con.execute('SELECT corrected_value FROM manual_corrections WHERE id_issue=? ORDER BY rowid DESC LIMIT 1', (issue_id,)).fetchone()
            if audit and audit[0] == audit_value and set(links) == set(markers.values()) and all(links.values()):
                return {kind: links[marker] for kind, marker in markers.items()}
            raise ValueError('Esta factura ya se desglosó con otros datos. Actualiza la revisión.')
        if row['issue_status'] != 'open' or row['eligibility_reason'] != 'mixed_energy_supply' or links:
            raise ValueError('La incidencia ya no está disponible o ya tiene un asiento asociado.')
        if con.execute("SELECT 1 FROM review_issues WHERE id_document=? AND status='open' AND id_issue<>?", (doc, issue_id)).fetchone():
            raise ValueError('Resuelve primero las otras incidencias de la fuente.')
        if any(p['fecha_inicio'] > row['case_end'] or p['fecha_fin'] < row['case_start'] for p in parts.values()):
            raise ValueError('Algún concepto pertenece a otro periodo de regularización.')
        duplicate = con.execute('''SELECT 1 FROM source_documents d JOIN regularization_cases c USING(id_case)
            JOIN archivos_procesados a ON a.nombre_archivo='source_document:' || d.id_document
            WHERE c.id_comunidad=? AND d.sha256=? AND d.id_document<>? AND a.id_factura IS NOT NULL''',
            (row['id_comunidad'], row['sha256'], doc)).fetchone()
        if duplicate:
            raise ValueError('Esta factura ya está contabilizada en la comunidad.')
        provider = str(current.get('proveedor') or '').strip()
        if not provider:
            raise ValueError('La factura conjunta necesita un proveedor identificado.')
        warnings = []
        gas = parts['GAS']
        if 'consumo_m3' in gas and 'consumo_kwh' in gas and current.get('consumo_m3_gas') and current.get('consumo_kwh_gas'):
            if (gas['consumo_m3'], gas['consumo_kwh']) != (current['consumo_m3_gas'], current['consumo_kwh_gas']):
                warnings.append(f"La factura indica {current['consumo_m3_gas']} m³ = {current['consumo_kwh_gas']} kWh. Comprueba los dos consumos de gas.")
        for kind in ('ELECTRICIDAD', 'MANTENIMIENTO'):
            suggested = current.get('importe_' + KINDS[kind])
            if suggested and _money(suggested) != _money(parts[kind]['importe_total']):
                warnings.append(f"{KINDS[kind].capitalize()}: la factura indica {suggested} € y has escrito {parts[kind]['importe_total']} €.")
        similar = _similar_documents(con, row['id_comunidad'], provider, parts)
        if similar:
            warnings.append('Estos tres importes y periodos ya figuran en: ' + ', '.join(similar) + '. Comprueba que sea otra factura.')
        if warnings and not str(justification or '').strip():
            raise ReviewConfirmationRequired('\n'.join(warnings))
        period_id = expedient_service.link_case_to_period(con, case_id)
        ids = {}
        for kind, suffix in KINDS.items():
            part = parts[kind]
            if part['num_factura'] and con.execute('''SELECT 1 FROM facturas WHERE id_comunidad=?
                AND proveedor=? COLLATE NOCASE AND tipo_suministro=? AND num_factura=? COLLATE NOCASE''',
                (row['id_comunidad'], provider, kind, part['num_factura'])).fetchone():
                raise ValueError(f'Ya existe la factura de {suffix} con ese número.')
            invoice = dict(part, id_comunidad=row['id_comunidad'], id_periodo=period_id,
                           tipo_suministro=kind, proveedor=provider, archivo_origen=row['archived_path'],
                           notas=f'{suffix.capitalize()} de factura conjunta', importe_total=float(part['importe_total']))
            if 'consumo_kwh' in part:
                invoice.update(consumo_total=float(part['consumo_kwh']), unidad_consumo='kWh')
                evidence['consumo_kwh_' + suffix] = part['consumo_kwh']
            invoice_id = gestor_bd.insertar_factura(con, invoice, commit=False, preserve_missing_as_null=True)
            if invoice_id is None:
                raise ValueError(f'No se pudo registrar el concepto {suffix}.')
            if 'consumo_m3' in part:
                con.execute("""INSERT INTO invoice_components(id_factura,component_key,amount,unit)
                               VALUES (?,'consumo_m3',?,'m3')""", (invoice_id, float(part['consumo_m3'])))
                evidence['consumo_m3_gas'] = part['consumo_m3']
            ids[kind] = invoice_id
            con.execute("INSERT INTO invoice_components(id_factura,component_key,amount,unit) VALUES (?,'total',?,'EUR')", (invoice_id, invoice['importe_total']))
            gestor_bd.marcar_archivo_procesado(con, markers[kind], hash_md5=row['sha256'], id_factura=invoice_id, notas=invoice['notas'], commit=False)
            evidence['importe_' + suffix] = part['importe_total']
            evidence['periodo_' + suffix] = ' – '.join(datetime.fromisoformat(part[key]).strftime('%d/%m/%Y') for key in ('fecha_inicio','fecha_fin'))
            for key in ('num_factura','fecha_factura'):
                if part[key]:
                    evidence[key + '_' + suffix] = part[key]
        evidence['proveedor'] = provider
        reason = 'Desglose confirmado de luz, gas y servicios'
        if warnings:
            reason += '. ' + ' '.join(warnings) + ' Motivo: ' + justification.strip()
        con.execute('''INSERT INTO manual_corrections(id_issue,original_value,corrected_value,reason,resolved_by)
                       VALUES (?,?,?,?,?)''', (issue_id, json.dumps(current, sort_keys=True, ensure_ascii=False),
                       audit_value, reason, confirmed_by.strip()))
        con.execute("UPDATE extraction_candidates SET validation_status='rejected' WHERE id_document=? AND validation_status='candidate'", (doc,))
        document_review.record_candidates(con, doc, evidence, source='manual_mixed_energy', validation_status='validated')
        con.execute("UPDATE review_issues SET status='resolved',resolved_at=datetime('now') WHERE id_issue=?", (issue_id,))
        con.execute("""UPDATE source_documents SET status='validated',eligibility_status='eligible',
                    eligibility_reason='mixed_energy_split',confirmed_by=?,confirmed_at=datetime('now')
                    WHERE id_document=? AND id_case=?""", (confirmed_by.strip(), doc, case_id))
        return ids
