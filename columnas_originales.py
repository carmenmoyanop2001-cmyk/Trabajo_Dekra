"""Visibilidad original de columnas, guardada sin necesitar el datasheet externo."""
from copy import deepcopy
import json
import os
from pathlib import Path
import re
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as E

M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS = {'s': M}
MANIFIESTO = Path(__file__).parent / 'plantilla/columnas_originales.json'


VISIBLES = {
    'Conducted 2G-3G': 'A B G J K T U X Y Z AG AH AI AJ BE BF BH BI BK',
    'Conducted LTE': 'A B G J K M N O Q R S T U AH BE BF BH BI BM BS BT',
    'Conducted LTE CATM1': 'A B G J K M N O P Q R S T U AH BE BF BH BI BM BS BT',
    'Conducted LTE NB-IoT': 'A B G J K L N O Q R S T U AH BE BS',
    'Conducted 5G': 'A B G J K L M N O Q R S T U AH BE BF BH BI BK BM BS BT',
    'Conducted WiFi': 'A B G I K M S T U V W AH BE BF BH BI BK BM',
}
VISIBLES_CUSTOM = 'BS BT BU BV BW BX BY BZ CA CB CC CD CE CF CG CH CI CJ CK'


def visibilidad_exacta(raw, visibles):
    """Ocultar, sin eliminar, todas las columnas ajenas a la lista indicada."""
    from sarlib import col2n
    chosen={col2n(v) for v in visibles.split()}
    match=re.search(rb'<cols(?:\s[^>]*)?>.*?</cols>',raw,re.S)
    old=[]
    if match is not None:
        wrapper=E.fromstring(b'<worksheet xmlns="'+M.encode()+b'">'+match[0]+b'</worksheet>')
        old=list(wrapper[0])
    limits={1,16385}
    for node in old:limits.update((int(node.get('min')),int(node.get('max'))+1))
    for index in chosen:limits.update((index,index+1))
    cols=E.Element('{'+M+'}cols',nsmap={None:M})
    cuts=sorted(limits)
    for first,end in zip(cuts,cuts[1:]):
        if first>16384:break
        source=next((c for c in reversed(old) if int(c.get('min'))<=first<=int(c.get('max'))),None)
        attrs=dict(source.attrib) if source is not None else {}
        attrs.update(min=str(first),max=str(min(end-1,16384)))
        if first in chosen:attrs.pop('hidden',None)
        else:attrs['hidden']='1'
        E.SubElement(cols,'{'+M+'}col',**attrs)
    output=E.tostring(cols,encoding='UTF-8',with_tail=False)
    if match is not None:return raw[:match.start()]+output+raw[match.end():]
    before=re.search(rb'<sheetData\b',raw)
    if before is None:raise ValueError('La hoja no contiene sheetData.')
    return raw[:before.start()]+output+raw[before.start():]


def nombre_original(name):
    base=name.removeprefix('Conducted ')
    if base in ('2G','3G','2G-3G'):return 'Conducted 2G-3G'
    if base in ('LTE CAT M1','LTE CATM1'):return 'Conducted LTE CATM1'
    if base in ('LTE NB IoT','LTE NB-IoT'):return 'Conducted LTE NB-IoT'
    if base in ('WiFi','WLAN','Wifi'):return 'Conducted WiFi'
    if base in ('LTE','5G','BT-Custom'):return 'Conducted '+base
    return name


def restaurar_cols(raw, definitions):
    """Cambiar solo <cols>: las celdas, fórmulas y combinaciones quedan intactas."""
    match = re.search(rb'<cols(?:\s[^>]*)?>.*?</cols>', raw, re.S)
    if match is None:
        return raw
    root = E.fromstring(b'<worksheet xmlns="' + M.encode() + b'">' + match[0] + b'</worksheet>')
    cols = root[0]
    # Intervalos semiabiertos: hay que partir en max+1, no en max.
    limits = {int(v['min']) for v in definitions} | {int(v['max']) + 1 for v in definitions}
    last = max((int(v['max']) for v in definitions), default=0)
    result = []
    changed_visibility = False
    for col in cols:
        first, end = int(col.get('min')), int(col.get('max')) + 1
        cuts = [first] + sorted(v for v in limits if first < v < end) + [end]
        for a, b in zip(cuts, cuts[1:]):
            copied = deepcopy(col)
            copied.set('min', str(a)); copied.set('max', str(b - 1))
            if a <= last:
                hidden = next((v['hidden'] for v in definitions if int(v['min']) <= a <= int(v['max'])), False)
                changed_visibility |= hidden != (col.get('hidden') in ('1', 'true'))
                if hidden:
                    copied.set('hidden', '1')
                else:
                    copied.attrib.pop('hidden', None)
            result.append(copied)
    if not changed_visibility:
        return raw
    cols[:] = result
    changed = E.tostring(cols, encoding='UTF-8', with_tail=False)
    return raw[:match.start()] + changed + raw[match.end():]


def aplicar(path, customs=()):
    manifest = json.loads(MANIFIESTO.read_text(encoding='utf-8'))['pestanas']
    path = Path(path)
    changes = {}
    checked = []
    modified = []
    with ZipFile(path) as source:
        rels = {r.get('Id'): r.get('Target') for r in E.fromstring(source.read('xl/_rels/workbook.xml.rels'))}
        wb = E.fromstring(source.read('xl/workbook.xml'))
        for sheet in wb.find('s:sheets', NS):
            canonical = nombre_original(sheet.get('name'))
            name=sheet.get('name')
            visibles=VISIBLES_CUSTOM if name in customs else VISIBLES.get(canonical)
            if canonical not in manifest and visibles is None:
                continue
            target = rels[sheet.get('{' + R + '}id')]
            part = target.lstrip('/') if target.startswith('/') else 'xl/' + target
            raw = source.read(part)
            updated = visibilidad_exacta(raw, visibles) if visibles is not None else restaurar_cols(raw, manifest[canonical]['columnas'])
            if updated != raw:
                changes[part] = updated
                modified.append(sheet.get('name'))
            checked.append(sheet.get('name'))
        if changes:
            destination = path.with_name('visibilidad_original.xlsm')
            with ZipFile(destination, 'w', ZIP_DEFLATED) as out:
                for info in source.infolist():
                    out.writestr(deepcopy(info), changes.get(info.filename, source.read(info.filename)))
    if changes:
        os.replace(destination, path)
    return {'verificadas': checked, 'modificadas': modified}
