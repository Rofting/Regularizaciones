"""Recuperación explícita de volumen de gas sin recalcular el consumo facturado."""
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path
import re

import invoice_extractors as reader
from community_cups import cups_in_text, normalize_cups
from database_backup import backup_connection
from document_text_service import file_sha256, get_document_text


@dataclass(frozen=True)
class Proposal:
    invoice: dict
    source: tuple
    path: Path
    digest: str
    volume: float


def pending(con, community):
    return [dict(row) for row in con.execute("""
        SELECT f.* FROM facturas f WHERE f.id_comunidad=? AND f.tipo_suministro='GAS'
          AND lower(trim(f.unidad_consumo))='kwh' AND f.consumo_total>0
          AND NOT EXISTS (SELECT 1 FROM invoice_components c WHERE c.id_factura=f.id_factura
                           AND c.component_key='consumo_m3')
          AND NOT EXISTS (SELECT 1 FROM archivos_procesados a JOIN extraction_candidates e
             ON a.nombre_archivo IN ('source_document:'||e.id_document,'source_document:'||e.id_document||':GAS')
             WHERE a.id_factura=f.id_factura AND e.field_name IN ('consumo_m3','consumo_m3_gas')
               AND (e.validation_status IN ('validated','rejected') OR e.source LIKE 'manual%'))
        ORDER BY fecha_fin DESC,id_factura""", (community,))]


def source(con, invoice):
    docs = con.execute("""
        SELECT d.archived_path,d.sha256,d.id_document,a.nombre_archivo,a.hash_md5,a.resultado,
               d.status,d.document_kind,r.id_comunidad,r.id_periodo,
               EXISTS(SELECT 1 FROM review_issues i WHERE i.id_document=d.id_document AND i.status='open')
        FROM archivos_procesados a LEFT JOIN source_documents d
          ON a.nombre_archivo IN ('source_document:'||d.id_document,'source_document:'||d.id_document||':GAS')
        LEFT JOIN regularization_cases r ON r.id_case=d.id_case
        WHERE a.id_factura=? AND a.nombre_archivo LIKE 'source_document:%'""",
        (invoice['id_factura'],)).fetchall()
    if not docs:
        return ()
    doc = tuple(docs[0])
    if (len(docs) != 1 or not doc[1] or doc[1] != doc[4] or
            doc[5:] != ('ok', 'validated', 'invoice', invoice['id_comunidad'], invoice['id_periodo'], 0)):
        raise ValueError('Revisa el enlace y las incidencias del original antes de recuperar el volumen.')
    return doc


def _check(con, row):
    if row not in pending(con, row['id_comunidad']):
        raise ValueError('La factura cambió o ya tiene volumen. Actualiza la revisión.')
    return source(con, row)


def propose(con, row, path):
    doc = _check(con, row)
    path = Path(path)
    digest = file_sha256(path)
    if path.suffix.lower() != '.pdf' or (doc and digest != doc[1]):
        raise ValueError('El PDF no coincide con el original registrado.')
    text = get_document_text(None, path, max_pages=8).text
    point = normalize_cups(row['cups_o_referencia'])
    if point and point not in cups_in_text(text):
        raise ValueError('El CUPS de la factura no figura en el PDF.')
    if doc and doc[3].endswith(':GAS'):
        from source_analysis import _mixed_energy_analysis
        fields = _mixed_energy_analysis(None, text).candidates
        dates = tuple(datetime.strptime(d, '%d/%m/%Y').date().isoformat()
                      for d in fields.get('periodo_gas', '').split(' – ') if d)
        energy, volume = fields.get('consumo_kwh_gas'), fields.get('consumo_m3_gas')
    else:
        numbers = reader.invoice_header_numbers(text)
        if (len(numbers) != 1 or numbers[0].casefold() != str(row['num_factura']).strip().casefold()
                or len(cups_in_text(text)) > 1):
            raise ValueError('Comprueba el número de factura y el suministro del original.')
        spans = {(reader._iso_date(m['start']), reader._iso_date(m['end']))
                 for pattern, _ in reader._PERIOD_PATTERNS for m in re.finditer(pattern, text, reader._FLAGS)}
        dates = spans.pop() if len(spans) == 1 else ()
        energy, volume = (reader.period_consumption(text, k)[1] for k in ('consumo_kwh', 'consumo_m3'))
    if dates != (row['fecha_inicio'], row['fecha_fin']) or not energy or not volume:
        raise ValueError('No se pudo confirmar un periodo y un consumo únicos de gas.')
    if (Decimal(str(energy).replace(',', '.')) != Decimal(str(row['consumo_total']))
            or not 0 < float(str(volume).replace(',', '.')) < float('inf') or file_sha256(path) != digest):
        raise ValueError('Revisa las cantidades y el original. No se guardaron cambios.')
    return Proposal(row.copy(), doc, path, digest, float(str(volume).replace(',', '.')))


def confirm(con, community, proposal):
    row = proposal.invoice
    if row['id_comunidad'] != community or file_sha256(proposal.path) != proposal.digest:
        raise ValueError('La comunidad o el PDF ha cambiado.')
    backup_connection(con, reason='before_gas_volume')
    with con:
        con.execute('BEGIN IMMEDIATE')
        if _check(con, row) != proposal.source:
            raise ValueError('Cambió el enlace al documento.')
        con.execute("""INSERT INTO invoice_components(id_factura,component_key,amount,unit,source_sheet,source_cell)
                       VALUES (?,'consumo_m3',?,'m3','PDF confirmado',?)""",
                    (row['id_factura'], proposal.volume, proposal.digest))
