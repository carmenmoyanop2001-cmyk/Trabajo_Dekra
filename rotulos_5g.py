"""Reagrupar las etiquetas visuales de 5G sin combinar ni borrar datos RF."""
from copy import deepcopy
import re
from lxml import etree as E

M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS = {'s': M}
COLS = ('B', 'G', 'J', 'K', 'L', 'M', 'T', 'U')


def preparar(plan, estilos, overview_values=None):
    from tecnologias_originales import _filas, _col, _value, _norm
    overview_values = overview_values or {}
    blocks = {c: [] for c in COLS + ('N',)}
    base = modulation = None
    first = mod_first = previous = None
    first_styles = {}
    mod_style = 0
    pending = getattr(plan, 'filas_cp_ofdm', set())

    def center_of(start, end):
        middle = (start + end) // 2
        return min((n for n in range(start, end + 1) if n not in pending),
                   key=lambda n: abs(n - middle), default=middle)

    def key(cell):
        if cell is None:
            return None
        formula = cell.find('s:f', NS)
        if formula is not None:
            ref = re.fullmatch(r"'?Overview'?!(\$?[A-Z]+\$?\d+)", formula.text or '')
            if ref and ref[1].replace('$', '') in overview_values:
                return ('v', _norm(overview_values[ref[1].replace('$', '')]))
            if cell.findtext('s:v', namespaces=NS) not in (None, ''):
                return ('v', _norm(_value(cell, [])))
            return ('f', formula.text)
        value = _value(cell, [])
        return ('v', _norm(value)) if value is not None else None

    def finish(end):
        if first is not None:
            for col in COLS:
                blocks[col].append((first, end, center_of(first, end), first_styles[col]))
        if mod_first is not None:
            blocks['N'].append((mod_first, end, (mod_first + end) // 2, mod_style))

    for old, new, raw in _filas(plan):
        if new <= 2:
            continue
        row = E.fromstring(raw)
        cells = {_col(c): c for c in row}
        # Antena/configuración oculta también separa bloques de ensayo.
        current = tuple(key(cells.get(c)) for c in ('B', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'T', 'U'))
        if new in pending:
            current = base
        mod = key(cells.get('N'))
        if first is None or current != base or new != previous + 1:
            finish(previous)
            first = mod_first = new
            base, modulation = current, mod
            first_styles = {c: int(cells[c].get('s', '0')) if c in cells else 0 for c in COLS}
            mod_style = int(cells['N'].get('s', '0')) if 'N' in cells else 0
        elif mod != modulation or new in pending or previous in pending:
            blocks['N'].append((mod_first, previous, (mod_first + previous) // 2, mod_style))
            mod_first, modulation = new, mod
            mod_style = int(cells['N'].get('s', '0')) if 'N' in cells else 0
        previous = new
    finish(previous)
    plan.rotulos_5g = blocks
    plan.indices_rotulos_5g = {c: 0 for c in blocks}
    plan.estilos_rotulos_5g = Estilos(estilos)


class Estilos:
    def __init__(self, estilos):
        self.root = estilos.root
        self.groups = {tag: self.root.find('s:' + tag, NS) for tag in ('fonts', 'fills', 'borders', 'cellXfs')}
        self.known = {tag: {E.tostring(node, method='c14n', exclusive=True): i for i, node in enumerate(group)}
                      for tag, group in self.groups.items() if tag != 'fills'}
        self.cache = {}

    def append(self, tag, node):
        key = E.tostring(node, method='c14n', exclusive=True)
        if key not in self.known[tag]:
            group = self.groups[tag]
            self.known[tag][key] = len(group)
            group.append(node)
            group.set('count', str(len(group)))
        return self.known[tag][key]

    def estilo(self, current, base, visible, top, bottom):
        key = (current, base, visible, top, bottom)
        if key in self.cache:
            return self.cache[key]
        original = self.groups['cellXfs'][base]
        style = deepcopy(self.groups['cellXfs'][current])
        style.set('fillId', original.get('fillId', '0'))
        style.set('applyFill', '1')
        font = deepcopy(self.groups['fonts'][int(original.get('fontId', '0'))])
        for node in list(font.findall('s:color', NS)):
            font.remove(node)
        color = {'theme': '1'}
        if not visible:
            pattern = self.groups['fills'][int(original.get('fillId', '0'))].find('s:patternFill', NS)
            foreground = pattern.find('s:fgColor', NS) if pattern is not None and pattern.get('patternType') == 'solid' else None
            color = dict(foreground.attrib) if foreground is not None else {'rgb': 'FFFFFFFF'}
        # color precede sz en el orden de CT_Font del original.
        at = next((i for i, node in enumerate(font) if E.QName(node).localname in ('sz', 'u', 'vertAlign', 'scheme')), len(font))
        font.insert(at, E.Element('{' + M + '}color', **color))
        style.set('fontId', str(self.append('fonts', font)))
        style.set('applyFont', '1')
        border = deepcopy(self.groups['borders'][int(original.get('borderId', '0'))])
        edge = next((node for side in ('left', 'right', 'top', 'bottom')
                     if (node := border.find('s:' + side, NS)) is not None and node.get('style')), None)
        edge = deepcopy(edge)
        for side, boundary in (('top', top), ('bottom', bottom)):
            node = border.find('s:' + side, NS)
            if node is None:
                node = E.SubElement(border, '{' + M + '}' + side)
            node.clear()
            if boundary and edge is not None:
                node.attrib.update(edge.attrib)
                node.extend(deepcopy(child) for child in edge)
        style.set('borderId', str(self.append('borders', border)))
        style.set('applyBorder', '1')
        alignment = style.find('s:alignment', NS)
        if alignment is None:
            alignment = E.Element('{' + M + '}alignment')
            protection = style.find('s:protection', NS)
            style.insert(list(style).index(protection) if protection is not None else len(style), alignment)
        alignment.set('horizontal', 'center')
        alignment.set('vertical', 'center')
        style.set('applyAlignment', '1')
        result = self.append('cellXfs', style)
        self.cache[key] = result
        return result


def rotular(plan, cell, col, row):
    blocks = plan.rotulos_5g.get(col)
    if not blocks or row <= 2:
        return
    index = plan.indices_rotulos_5g[col]
    while index < len(blocks) and blocks[index][1] < row:
        index += 1
    plan.indices_rotulos_5g[col] = index
    if index == len(blocks):
        return
    first, last, center, source_style = blocks[index]
    if first <= row <= last:
        current = int(cell.get('s', '0'))
        base = source_style + plan.styles['cellXfs']
        cell.set('s', str(plan.estilos_rotulos_5g.estilo(current, base, row == center, row == first, row == last)))
