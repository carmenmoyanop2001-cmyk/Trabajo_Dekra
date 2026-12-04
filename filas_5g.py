"""Fila de modulación pendiente: presentación 5G sin añadir un registro RF."""
from copy import deepcopy
import pickle
import re
from lxml import etree as E


def insertar_cp_ofdm(plan, overview_values=None):
    from tecnologias_originales import _filas, _celda, _value, _norm, _poner, NS
    output = plan.spool.with_suffix('.cp_ofdm')
    changes, pending = {}, set()
    count = 0
    previous = None
    previous_key = None
    overview_values = overview_values or {}

    def signature(row):
        cells = {c.get('r').rstrip('0123456789'): c for c in row}
        def value(col):
            cell = cells.get(col)
            formula = cell.findtext('s:f', namespaces=NS) if cell is not None else ''
            ref = re.fullmatch(r"'?Overview'?!(\$?[A-Z]+\$?\d+)", formula or '')
            if ref and ref[1].replace('$', '') in overview_values:
                return _norm(overview_values[ref[1].replace('$', '')])
            return _norm(_value(cell, []))
        return tuple(value(col) for col in ('B','G','H','I','J','K','L','M','T','U','N'))

    def write_pending(row, dest):
        nonlocal count
        blank = deepcopy(row)
        count += 1
        blank.set('r', str(count))
        blank.attrib.pop('hidden', None)
        blank.attrib.pop('collapsed', None)
        for cell in blank:
            col = cell.get('r').rstrip('0123456789')
            cell.set('r', col + str(count))
            for child in list(cell):
                cell.remove(child)
            cell.attrib.pop('t', None)
        _poner(blank, 'N', 'CP-OFDM QPSK')
        pickle.dump((0, count, E.tostring(blank)), dest, protocol=4)
        pending.add(count)

    with output.open('wb') as dest:
        for old, new, raw in _filas(plan):
            row = E.fromstring(raw)
            current_key = signature(row) if old > 2 else None
            if previous is not None:
                if previous_key[-1] == 'qpsk' and current_key != previous_key:
                    write_pending(previous, dest)
            count += 1
            changes[new] = count
            if old > 2:
                row.attrib.pop('hidden', None)
                row.attrib.pop('collapsed', None)
                if row.get('ht') in ('0', '0.0'):
                    row.attrib.pop('ht', None)
                    row.attrib.pop('customHeight', None)
            pickle.dump((old, count, E.tostring(row)), dest, protocol=4)
            previous = row if old > 2 else None
            previous_key = current_key
        if previous is not None and previous_key[-1] == 'qpsk':
            write_pending(previous, dest)
    plan.spool = output
    plan.count = count
    plan.rows = {old: [changes[n] for n in numbers] for old, numbers in plan.rows.items()}
    plan.view_rows = {i: [changes[n] for n in numbers] for i, numbers in plan.view_rows.items()}
    plan.grupos = {changes[n]: group for n, group in plan.grupos.items()}
    plan.fallback_rows = {changes[n] for n in plan.fallback_rows}
    plan.nuevos_grupos = {changes[n] for n in plan.nuevos_grupos}
    plan.filas_cp_ofdm = pending
    plan._mapped_cache.clear()
    plan._group_cache.clear()
    plan.ranges_cache.clear()
