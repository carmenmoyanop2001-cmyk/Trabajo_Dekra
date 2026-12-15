"""Reorganiza las tecnologías y reubica los enlaces de apoyo de SAR.

Las coordenadas que usan las fórmulas SAR se mantienen ocultas. Si la hoja
2G-3G cambia de nombre, una copia de apoyo conserva el nombre anterior.
"""
from copy import deepcopy
from pathlib import Path
import os
import re
import zipfile
import tempfile
import json

from lxml import etree as E

from generador_excel import ARCHIVOS
from sarlib import _REF, _sheetname, col2n, n2col
from tablas_tecnologias import tabla, crear_hoja, nombre_visible, EstilosVisibles, NS, M, R

PROTEGIDAS = {'Overview', 'Tune-Up', 'Validations', 'SAR EN', 'SAR FCC-ISED',
              'Test Campaign', 'Pretesting-Others'}
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
C = 'http://schemas.openxmlformats.org/package/2006/content-types'


def _part(target):
    return target.lstrip('/') if target.startswith('/') else 'xl/' + target


def _col(cell):
    return col2n(re.sub(r'\d', '', cell.get('r')))


def columnas_necesarias(roots, technical):
    """Cierre de dependencias de las fórmulas protegidas, por columna."""
    needed = {name: set() for name in technical}
    formulas = {name: [(c.get('r'), c.findtext('s:f', namespaces=NS))
                       for c in root.findall('s:sheetData/s:row/s:c', NS) if c.find('s:f', NS) is not None]
                for name, root in roots.items()}

    def references(formula, owner):
        for match in _REF.finditer(formula or ''):
            sheet = _sheetname(match.group(1)) or owner
            if sheet not in needed:
                continue
            first = col2n(match.group(3))
            last = col2n(match.group(7)) if match.group(7) else first
            yield sheet, set(range(first, last + 1))

    for name in PROTEGIDAS & roots.keys():
        for _, formula in formulas[name]:
            for target, columns in references(formula, name):
                needed[target].update(columns)
    while True:
        changed = False
        for name in technical:
            for address, formula in formulas[name]:
                if col2n(re.sub(r'\d', '', address)) not in needed[name]:
                    continue
                for target, columns in references(formula, name):
                    if columns - needed[target]:
                        needed[target].update(columns)
                        changed = True
                if re.search(r'\b(?:INDIRECT|OFFSET)\(', formula or '', re.I):
                    # Las referencias calculadas se conservan de forma
                    # conservadora: ninguna columna de apoyo se sobrescribe.
                    for target in technical:
                        columns = {_col(c) for c in roots[target].findall('s:sheetData/s:row/s:c', NS)}
                        if columns - needed[target]:
                            needed[target].update(columns)
                            changed = True
        if not changed:
            break
    return needed


def _integrar_visible(original, visible, necessary, pictures):
    """La tabla ocupa columnas libres; los datos usados por SAR no se mueven."""
    visible_data = visible.find('s:sheetData', NS)
    count = len(visible_data[0])
    slots = []
    candidate = 1
    while len(slots) < count:
        if candidate not in necessary and not (pictures and 79 <= candidate <= 104):
            slots.append(candidate)
        candidate += 1
    assert slots[0] == 1, 'La columna A debe quedar disponible para Región.'
    original_columns = visible.find('s:cols', NS)
    widths = {int(c.get('min')): c.get('width') for c in original_columns
              if int(c.get('min')) == int(c.get('max')) and int(c.get('min')) <= count}
    for row in visible_data:
        for cell in row:
            rn = re.search(r'\d+$', cell.get('r'))[0]
            cell.set('r', n2col(slots[_col(cell) - 1]) + rn)
    last_row = len(visible_data)
    legacy_rows = original.findall('s:sheetData/s:row', NS)
    rows = {int(r.get('r')): r for r in visible_data}
    for old in legacy_rows:
        keep = [c for c in old if _col(c) in necessary]
        if not keep:
            continue
        rn = int(old.get('r'))
        if rn not in rows:
            rows[rn] = E.Element('{' + M + '}row', r=str(rn))
            if rn > last_row and not (pictures and rn <= 100):
                rows[rn].set('hidden', '1')
        for cell in keep:
            rows[rn].append(deepcopy(cell))
    for row in list(visible_data):
        visible_data.remove(row)
    for rn in sorted(rows):
        row = rows[rn]
        cells = sorted(list(row), key=_col)
        for cell in list(row):
            row.remove(cell)
        for cell in cells:
            row.append(cell)
        visible_data.append(row)
    cols = visible.find('s:cols', NS)
    for col in list(cols):
        cols.remove(col)
    max_col = max(slots + list(necessary) + ([104] if pictures else []))
    old_widths = {}
    old_cols = original.find('s:cols', NS)
    for col in old_cols if old_cols is not None else []:
        for cn in range(int(col.get('min')), int(col.get('max')) + 1):
            if cn <= max_col:
                old_widths[cn] = col.get('width', '9')
    for cn in range(1, max_col + 1):
        attributes = dict(min=str(cn), max=str(cn), customWidth='1')
        if cn in slots:
            attributes['width'] = widths[slots.index(cn) + 1]
        elif pictures and 79 <= cn <= 104:
            attributes['width'] = old_widths.get(cn, '9')
        else:
            attributes.update(width=old_widths.get(cn, '9'), hidden='1')
        E.SubElement(cols, '{' + M + '}col', **attributes)
    visible.find('s:dimension', NS).set('ref', f'A1:{n2col(max_col)}{max(rows)}')
    visible.find('s:autoFilter', NS).set('ref', f'A1:{n2col(slots[-1])}{last_row}')
    for old in legacy_rows:
        rn = int(old.get('r'))
        actual = {_col(c): c for c in rows.get(rn, [])}
        for cell in old:
            if _col(cell) in necessary:
                assert E.tostring(actual[_col(cell)], method='c14n', exclusive=True) == E.tostring(cell, method='c14n', exclusive=True)
    return visible


def _auxiliar(root, copiar=True):
    copy = deepcopy(root) if copiar else root
    properties = copy.find('s:sheetPr', NS)
    if properties is not None:
        properties.attrib.pop('codeName', None)
    for element in list(copy.iter()):
        if E.QName(element).localname in ('drawing', 'legacyDrawing', 'legacyDrawingHF',
                                         'oleObjects', 'controls', 'hyperlinks', 'picture'):
            element.getparent().remove(element)
            continue
        for key in list(element.attrib):
            if key.startswith('{' + R + '}'):
                del element.attrib[key]
    return copy


def aplicar_minima(path, datos, catalogo, resumen):
    records = catalogo.seleccionar(datos)
    destination = Path(path).with_name('tecnologias_ordenadas.xlsm')
    with zipfile.ZipFile(path) as source:
        workbook = E.fromstring(source.read('xl/workbook.xml'))
        rels = E.fromstring(source.read('xl/_rels/workbook.xml.rels'))
        ct = E.fromstring(source.read('[Content_Types].xml'))
        styles = EstilosVisibles(source.read('xl/styles.xml'))
        targets = {r.get('Id'): _part(r.get('Target')) for r in rels if r.get('Type', '').endswith('/worksheet')}
        sheets = workbook.find('s:sheets', NS)
        old_order = list(sheets)
        roots = {s.get('name'): E.fromstring(source.read(targets[s.get('{' + R + '}id')])) for s in sheets}
        technical = {}
        for original in ARCHIVOS:
            if original.startswith('SAR '):
                continue
            current = original if datos['conducida'] else original.removeprefix('Conducted ')
            if current in roots:
                technical[current] = original
        necessary = columnas_necesarias(roots, technical)
        last_part = max(int(re.search(r'sheet(\d+)\.xml$', name)[1]) for name in source.namelist()
                        if re.fullmatch(r'xl/worksheets/sheet\d+\.xml', name))
        last_sheet = max(int(s.get('sheetId')) for s in sheets)
        last_rid = max(int(r.get('Id')[3:]) for r in rels if re.fullmatch(r'rId\d+', r.get('Id', '')))
        changed, added, public_names, rows_count, support = {}, {}, {}, {}, {}
        for index, sheet in enumerate(old_order):
            current = sheet.get('name')
            if current not in technical:
                continue
            original = technical[current]
            fields, rows = tabla(catalogo, records, original)
            part = targets[sheet.get('{' + R + '}id')]
            name = nombre_visible(original, datos)
            public_names[current] = name
            rows_count[name] = len(rows)
            visible = E.fromstring(crear_hoja(source.read(part), fields, rows, original, styles))
            needed = necessary[current]
            if name != current:
                # El nombre anterior debe seguir resolviéndose en las fórmulas
                # protegidas. Su copia de apoyo queda fuera de la interfaz.
                last_part += 1
                last_sheet += 1
                last_rid += 1
                aux_part = f'xl/worksheets/sheet{last_part}.xml'
                aux_rid = f'rId{last_rid}'
                added[aux_part] = E.tostring(_auxiliar(roots[current]), encoding='UTF-8', xml_declaration=True, standalone=True)
                E.SubElement(sheets, '{' + M + '}sheet', name=current, sheetId=str(last_sheet), state='veryHidden',
                             **{'{' + R + '}id': aux_rid})
                E.SubElement(rels, '{' + P + '}Relationship', Id=aux_rid, Type=R + '/worksheet', Target='worksheets/' + Path(aux_part).name)
                E.SubElement(ct, '{' + C + '}Override', PartName='/' + aux_part,
                             ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
                support[current] = aux_part
                sheet.set('name', name)
                needed = set()
            visible = _integrar_visible(roots[current], visible, needed, original == 'Conducted 2G-3G')
            changed[part] = E.tostring(visible, encoding='UTF-8', xml_declaration=True, standalone=True)
        defined = workbook.find('s:definedNames', NS)
        if defined is not None:
            for item in list(defined):
                if item.get('name') != '_xlnm._FilterDatabase':
                    continue
                local = int(item.get('localSheetId', '-1'))
                if 0 <= local < len(old_order):
                    current = old_order[local].get('name')
                    # El elemento de hoja ya puede tener el título nuevo.
                    original_name = next((old for old, new in public_names.items() if new == current), current)
                    if original_name in technical:
                        root = E.fromstring(changed[targets[old_order[local].get('{' + R + '}id')]])
                        ref = root.find('s:autoFilter', NS).get('ref')
                        item.text = "'" + current.replace("'", "''") + "'!" + re.sub(r'([A-Z]+)(\d+)', lambda m: '$' + m[1] + '$' + m[2], ref)
        changed['xl/workbook.xml'] = E.tostring(workbook, encoding='UTF-8', xml_declaration=True, standalone=True)
        changed['xl/_rels/workbook.xml.rels'] = E.tostring(rels, encoding='UTF-8', xml_declaration=True, standalone=True)
        changed['[Content_Types].xml'] = E.tostring(ct, encoding='UTF-8', xml_declaration=True, standalone=True)
        props = E.fromstring(source.read('docProps/app.xml'))
        vt = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
        for element in props.iter():
            if E.QName(element).localname == 'TitlesOfParts':
                vector = element[0]
                for child in list(vector):
                    vector.remove(child)
                for s in sheets:
                    E.SubElement(vector, '{' + vt + '}lpstr').text = s.get('name')
                vector.set('size', str(len(sheets)))
            elif E.QName(element).localname == 'HeadingPairs':
                numbers = element.findall('.//{' + vt + '}i4')
                if numbers:
                    numbers[0].text = str(len(sheets))
        changed['docProps/app.xml'] = E.tostring(props, encoding='UTF-8', xml_declaration=True, standalone=True)
        changed['xl/styles.xml'] = styles.xml()
        with zipfile.ZipFile(destination, 'w', zipfile.ZIP_DEFLATED) as out:
            for info in source.infolist():
                out.writestr(deepcopy(info), changed.get(info.filename, source.read(info.filename)))
            for part, data in added.items():
                out.writestr(part, data)
        # Además de las hojas protegidas se preservan imágenes, relaciones,
        # macros y estilos. Solo se permiten las partes enumeradas arriba.
        with zipfile.ZipFile(destination) as result:
            for name in source.namelist():
                if name not in changed:
                    assert source.read(name) == result.read(name), name
            for name in PROTEGIDAS & roots.keys():
                part = targets[next(s.get('{' + R + '}id') for s in old_order if s.get('name') == name)]
                assert source.read(part) == result.read(part), name
    os.replace(destination, path)
    resumen['hojas'] = [public_names.get(name, name) for name in resumen['hojas']]
    resumen['filas'] = {public_names.get(name, name): rows_count.get(public_names.get(name, name), count)
                        for name, count in resumen['filas'].items()}
    resumen['soporte_interno'] = support
    resumen['pestanas_protegidas_identicas'] = sorted(PROTEGIDAS & roots.keys())
    resumen['avisos'] = [w for w in resumen.get('avisos', [])
                        if not w.startswith('La base no informa todos los campos de modo/ancho de banda')]


def aplicar(path, datos, catalogo, resumen, overview=None, log=None, dir_originales=None):
    """Mostrar el original filtrado y adaptar únicamente los enlaces RF de apoyo."""
    from apoyo_tecnologias import construir_apoyo, actualizar_xml, renombrar_referencias
    from tecnologias_originales import (EstilosOriginales, registros_vista, preparar,
        completar_cache, escribir, copiar_relacionados, copiar_estatica, verificar_apoyo, FAMILIAS)
    dir_originales = Path(dir_originales) if dir_originales is not None else Path(__file__).parent / 'plantilla/originales'
    registros = registros_vista(catalogo, datos)
    destination = Path(path).with_name('original_filtrado.xlsm')
    with tempfile.TemporaryDirectory(prefix='sar_tecnologias_') as tmp, zipfile.ZipFile(path) as source:
        folder = Path(tmp)
        workbook = E.fromstring(source.read('xl/workbook.xml'))
        rels = E.fromstring(source.read('xl/_rels/workbook.xml.rels'))
        ct = E.fromstring(source.read('[Content_Types].xml'))
        styles = EstilosOriginales(source.read('xl/styles.xml'))
        targets = {r.get('Id'): _part(r.get('Target')) for r in rels if r.get('Type', '').endswith('/worksheet')}
        sheets = workbook.find('s:sheets', NS)
        old_order = list(sheets)
        technical = {}
        for original, records in registros.items():
            current = original if datos['conducida'] else original.removeprefix('Conducted ')
            technical[current] = original
        last_part = max(int(re.search(r'sheet(\d+)\.xml$', name)[1]) for name in source.namelist()
                        if re.fullmatch(r'xl/worksheets/sheet\d+\.xml', name))
        last_sheet = max(int(s.get('sheetId')) for s in sheets)
        last_rid = max(int(r.get('Id')[3:]) for r in rels if re.fullmatch(r'rId\d+', r.get('Id', '')))
        changed, added, public_names, support, plans = {}, {}, {}, {}, []
        extra_visibles=[]
        nombres_apoyo = {}
        parts_by_name = {}
        avisos = resumen.setdefault('avisos', [])
        for sheet in old_order:
            current = sheet.get('name')
            if current not in technical:
                continue
            original = technical[current]
            part = targets[sheet.get('{' + R + '}id')]
            name = nombre_visible(original, datos)
            public_names[current] = name
            backend = source.read(part)
            last_part += 1
            last_sheet += 1
            last_rid += 1
            aux_part = f'xl/worksheets/sheet{last_part}.xml'
            aux_rid = f'rId{last_rid}'
            added[aux_part] = backend  # Se enlaza después; no duplicar aquí toda la matriz XML.
            aux_name = '__RF_Datos_' + str(len(plans) + 1)
            used = {s.get('name').casefold() for s in sheets}
            while aux_name.casefold() in used:
                aux_name += '_'
            nombres_apoyo[current] = aux_name
            E.SubElement(sheets, '{' + M + '}sheet', name=aux_name, sheetId=str(last_sheet), state='veryHidden', **{'{' + R + '}id': aux_rid})
            E.SubElement(rels, '{' + P + '}Relationship', Id=aux_rid, Type=R + '/worksheet', Target='worksheets/' + Path(aux_part).name)
            E.SubElement(ct, '{' + C + '}Override', PartName='/' + aux_part, ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
            support[current] = aux_part
            sheet.set('name', name)
            if log: log(f'Filtrando plantilla original de {name}: {len(registros[original])} registros…')
            plan = preparar(original, name, backend, registros[original], datos, folder, dir_originales, styles, avisos, log=log)
            plans.append(plan)
            parts_by_name[name] = part
        resumen['apoyo_rf'] = dict(nombres_apoyo)
        completar_cache(plans)
        plan_by_name = {p.familia: p for p in plans}
        defined=workbook.find('s:definedNames',NS)
        if defined is None:
            defined=E.Element('{' + M + '}definedNames')
            at=next((i for i,n in enumerate(workbook) if E.QName(n).localname in ('calcPr','oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst')),len(workbook))
            workbook.insert(at,defined)
        for plan in plans:
            part = parts_by_name[plan.nombre]
            current=next(old for old,new in public_names.items() if new==plan.nombre)
            if log: log('Enlazando entradas y resultados de ' + plan.nombre + '…')
            if current in support:
                added[support[current]]=construir_apoyo(plan, limpiar=lambda root: _auxiliar(root, copiar=False), log=log)
            rendered = folder / Path(part).name
            if log: log('Adaptando fórmulas y filas de ' + plan.nombre + '…')
            root = escribir(plan, rendered, plan_by_name, overview, log=log)
            verificar_apoyo(plan, rendered)
            if plan.referencias_rotas:
                avisos.append(f'{plan.nombre}: {plan.referencias_rotas} referencias rotas del original se han dirigido a una celda vacía; revisa esos cálculos antes de usar resultados.')
            changed[part] = rendered
            copiar_relacionados(plan, part, changed, added, ct)
        inventario=json.loads((dir_originales/'inventario.json').read_text(encoding='utf-8'))
        if log: log('Conservando las pestañas de referencia originales…')
        for nombre,info in inventario['pestanas'].items():
            if nombre in PROTEGIDAS or nombre in FAMILIAS:continue
            last_part+=1;last_sheet+=1;last_rid+=1
            part=f'xl/worksheets/sheet{last_part}.xml'
            rid=f'rId{last_rid}'
            plan,content,state=copiar_estatica(nombre,info,dir_originales,styles,plan_by_name,overview)
            added[part]=content
            attrs=dict(name=nombre,sheetId=str(last_sheet),**{'{' + R + '}id':rid})
            if state!='visible':attrs['state']=state
            else:extra_visibles.append(nombre)
            E.SubElement(sheets,'{' + M + '}sheet',**attrs)
            E.SubElement(rels,'{' + P + '}Relationship',Id=rid,Type=R+'/worksheet',Target='worksheets/'+Path(part).name)
            E.SubElement(ct,'{' + C + '}Override',PartName='/'+part,ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
            copiar_relacionados(plan,part,changed,added,ct)
        defined = workbook.find('s:definedNames', NS)
        if defined is not None:
            for item in list(defined):
                if item.get('name') != '_xlnm._FilterDatabase':
                    continue
                local = int(item.get('localSheetId', '-1'))
                if 0 <= local < len(old_order):
                    name = old_order[local].get('name')
                    plan = next((p for p in plans if p.nombre == name), None)
                    if plan:
                        source_filter = plan.root.find('s:autoFilter', NS)
                        if source_filter is not None:
                            match = re.match(r'([A-Z]+)\d+:([A-Z]+)\d+', source_filter.get('ref'))
                            end = max([match[2]] + list(plan.extras.values()), key=col2n)
                            item.text = "'" + name.replace("'", "''") + "'!" + f'${match[1]}${plan.offset+2}:${end}${plan.offset+plan.count}'
        props = E.fromstring(source.read('docProps/app.xml'))
        vt = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
        for element in props.iter():
            if E.QName(element).localname == 'TitlesOfParts':
                vector = element[0]
                for child in list(vector):
                    vector.remove(child)
                for s in sheets:
                    E.SubElement(vector, '{' + vt + '}lpstr').text = s.get('name')
                vector.set('size', str(len(sheets)))
            elif E.QName(element).localname == 'HeadingPairs':
                for number in element.findall('.//{' + vt + '}i4'):
                    number.text = str(len(sheets))
        changed.update({'xl/workbook.xml': E.tostring(workbook, encoding='UTF-8', xml_declaration=True, standalone=True),
                        'xl/_rels/workbook.xml.rels': E.tostring(rels, encoding='UTF-8', xml_declaration=True, standalone=True),
                        '[Content_Types].xml': E.tostring(ct, encoding='UTF-8', xml_declaration=True, standalone=True),
                        'docProps/app.xml': E.tostring(props, encoding='UTF-8', xml_declaration=True, standalone=True),
                        'xl/styles.xml': styles.xml()})
        for current, name in public_names.items():
            if technical[current].removeprefix('Conducted ').casefold() in ('wifi', 'wlan', 'wifi (wlan)'):
                part = parts_by_name[name]
                strings = source.read('xl/sharedStrings.xml') if 'xl/sharedStrings.xml' in source.namelist() else None
                changed[part], changed['xl/styles.xml'] = _formato_wlan(
                    Path(changed[part]).read_bytes(), changed['xl/styles.xml'], strings,
                    next(p.offset for p in plans if p.nombre == name))
        for part in targets.values():
            if part not in changed and part in source.namelist():
                updated = actualizar_xml(source.read(part), nombres_apoyo)
                if updated != source.read(part):
                    changed[part] = updated
        for node in workbook.findall('s:definedNames/s:definedName', NS):
            if node.get('name') not in ('_xlnm._FilterDatabase','_xlnm.Print_Area','_xlnm.Print_Titles') and node.text:
                node.text = renombrar_referencias(node.text, nombres_apoyo)
        changed['xl/workbook.xml'] = E.tostring(workbook, encoding='UTF-8', xml_declaration=True, standalone=True)
        from sar_en_canales import restaurar_normales, contenido_sin_canales
        from auxiliares_originales import asignar, construir as construir_auxiliares
        asignar(plan_by_name)
        resumen['auxiliares_originales_por_familia'] = {key: value.nombre_auxiliar_original for key,value in plan_by_name.items()}
        normales = {}
        for sheet in old_order:
            name = sheet.get('name')
            if name in ('SAR EN', 'SAR FCC-ISED'):
                part = targets[sheet.get('{' + R + '}id')]
                if name=='SAR EN':
                    from sar_en_original import restaurar as restaurar_en_original
                    changed[part],normales[name]=restaurar_en_original(changed.get(part,source.read(part)),plan_by_name,dir_originales.parent,overview)
                    if restaurar_en_original.avisos:
                        celdas=restaurar_en_original.avisos
                        resumen.setdefault('avisos',[]).append(
                            f'SAR EN, LTE CAT M1: se ha usado el procedimiento de LTE. {len(celdas)} celdas que dependían '
                            'de datos de LTE quedan vacías y hay que rellenarlas a mano: '+', '.join(celdas))
                else:
                    changed[part], normales[name] = restaurar_normales(changed.get(part, source.read(part)), name,
                        plan_by_name, dir_originales.parent)
        for plan in plans:
            if log: log('Adaptando auxiliares originales de ' + plan.nombre + '…')
            contenido = construir_auxiliares(plan, plan_by_name)
            if contenido is None:
                continue
            last_part += 1
            last_sheet += 1
            last_rid += 1
            aux_part = f'xl/worksheets/sheet{last_part}.xml'
            aux_rid = f'rId{last_rid}'
            added[aux_part] = contenido
            E.SubElement(sheets, '{' + M + '}sheet', name=plan.nombre_auxiliar_original,
                sheetId=str(last_sheet), state='veryHidden', **{'{' + R + '}id': aux_rid})
            E.SubElement(rels, '{' + P + '}Relationship', Id=aux_rid,
                Type=R + '/worksheet', Target='worksheets/' + Path(aux_part).name)
            E.SubElement(ct, '{' + C + '}Override', PartName='/' + aux_part,
                ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
        changed['xl/workbook.xml'] = E.tostring(workbook, encoding='UTF-8', xml_declaration=True, standalone=True)
        changed['xl/_rels/workbook.xml.rels'] = E.tostring(rels, encoding='UTF-8', xml_declaration=True, standalone=True)
        changed['[Content_Types].xml'] = E.tostring(ct, encoding='UTF-8', xml_declaration=True, standalone=True)
        for element in props.iter():
            if E.QName(element).localname == 'TitlesOfParts':
                vector = element[0]
                for child in list(vector):
                    vector.remove(child)
                for sheet in sheets:
                    E.SubElement(vector, '{' + vt + '}lpstr').text = sheet.get('name')
                vector.set('size', str(len(sheets)))
            elif E.QName(element).localname == 'HeadingPairs':
                for number in element.findall('.//{' + vt + '}i4'):
                    number.text = str(len(sheets))
        changed['docProps/app.xml'] = E.tostring(props, encoding='UTF-8', xml_declaration=True, standalone=True)
        with zipfile.ZipFile(destination, 'w', zipfile.ZIP_DEFLATED) as out:
            for info in source.infolist():
                value = changed.get(info.filename)
                if isinstance(value, Path):
                    out.write(value, info.filename)
                else:
                    out.writestr(deepcopy(info), value if value is not None else source.read(info.filename))
            for part, value in added.items():
                out.writestr(part, value)
        protected_unchanged=[]
        with zipfile.ZipFile(destination) as result:
            for name in source.namelist():
                if name not in changed:
                    assert source.read(name) == result.read(name), name
            for sheet in old_order:
                if sheet.get('name') in PROTEGIDAS:
                    part = targets[sheet.get('{' + R + '}id')]
                    if sheet.get('name') not in ('SAR EN', 'SAR FCC-ISED'):
                        assert actualizar_xml(source.read(part), nombres_apoyo) == result.read(part), sheet.get('name')
                        if source.read(part)==result.read(part):protected_unchanged.append(sheet.get('name'))
                    elif sheet.get('name')=='SAR EN':
                        from sar_en_original import estructura
                        if estructura(source.read(part))!=estructura(result.read(part)):
                            raise ValueError('Se ha cambiado el formato de SAR EN.')
                    elif contenido_sin_canales(actualizar_xml(source.read(part), nombres_apoyo)) != contenido_sin_canales(result.read(part)):
                        raise ValueError(sheet.get('name') + ': se ha modificado contenido fuera de los enlaces RF.')
    os.replace(destination, path)
    resumen['hojas'] = [public_names.get(name, name) for name in resumen['hojas']] + extra_visibles
    counts = {p.nombre: p.count - 2 for p in plans}
    resumen['filas'] = {public_names.get(name, name): counts.get(public_names.get(name, name), count)
                        for name, count in resumen['filas'].items()}
    resumen['soporte_interno'] = support
    resumen['pestanas_protegidas_identicas'] = sorted(protected_unchanged)
    resumen['enlaces_cc_cd_originales'] = normales
    resumen['presentacion_original'] = {p.nombre: dict(cabecera=p.offset+2, inicio=p.offset+3, ultima=p.offset+p.count,
                                                     registros_base=len(p.covered), filas_originales=p.count-2)
                                       for p in plans}
    resumen['pestanas_originales_guardadas']=len(inventario['pestanas'])
    resumen['avisos'] = [w for w in resumen['avisos'] if not w.startswith('La base no informa todos los campos de modo/ancho de banda')]


def _formato_wlan(xml, estilos, cadenas, offset=0):
    """Plantillas visuales de Libro2, sin registros ni fórmulas del ejemplo."""
    import base64
    import zlib
    ref = E.fromstring(zlib.decompress(base64.b64decode(_WLAN)))
    hoja, dst = E.fromstring(xml), E.fromstring(estilos)
    q = lambda t: '{' + M + '}' + t
    modelos = {int(x.get('n')): dict(x.attrib) for x in ref.findall('row')}
    # Añadir estilos sin renumerar los que usan las demás hojas.
    def agregar(tabla, nodo):
        indice = len(tabla)
        tabla.append(nodo)
        tabla.set('count', str(indice + 1))
        return str(indice)

    formatos = dst.find(q('numFmts'))
    if formatos is None:
        formatos = E.Element(q('numFmts'))
        dst.insert(0, formatos)
    numeros = {}
    for fmt in list(ref.find(q('numFmts'))):
        ident = str(1 + max([163] + [int(x.get('numFmtId')) for x in formatos]))
        numeros[fmt.get('numFmtId')] = ident
        fmt.set('numFmtId', ident)
        agregar(formatos, fmt)

    from functools import lru_cache

    @lru_cache(None)
    def componente(tipo, indice):
        return agregar(dst.find(q(tipo)), deepcopy(ref.find(q(tipo))[int(indice)]))

    @lru_cache(None)
    def estilo(indice, final=None):
        xf = deepcopy(ref.find(q('cellXfs'))[int(indice)])
        xf.set('xfId', '0')
        num = xf.get('numFmtId', '0')
        xf.set('numFmtId', numeros.get(num, num))
        for tipo in ('font', 'fill', 'border'):
            clave = tipo + 'Id'
            xf.set(clave, componente(tipo + 's', xf.get(clave, '0')))
        if final:
            # Una fila única puede abrir y cerrar un grupo.
            bordes = dst.find(q('borders'))
            borde = deepcopy(bordes[int(xf.get('borderId'))])
            otro = ref.find(q('cellXfs'))[int(final)]
            pie = ref.find(q('borders'))[int(otro.get('borderId', '0'))].find(q('bottom'))
            if pie is not None and pie.get('style'):
                borde.replace(borde.find(q('bottom')), deepcopy(pie))
                xf.set('borderId', agregar(bordes, borde))
        return agregar(dst.find(q('cellXfs')), xf)

    cols = hoja.find(q('cols'))
    if cols is not None:
        for c in cols:
            n = int(c.get('min'))
            if int(c.get('max')) > 120:
                continue
            modelo = next((x for x in ref.find(q('cols'))
                           if int(x.get('min')) <= n and int(x.get('max')) >= int(c.get('max'))), None)
            if modelo is not None:
                for k in ('width', 'hidden', 'customWidth'):
                    c.attrib.pop(k, None)
                    if k in modelo.attrib:
                        c.set(k, modelo.get(k))
    vista = hoja.find(q('sheetViews') + '/' + q('sheetView'))
    inicio = offset + 3
    if vista is not None:
        vista.attrib.pop('topLeftCell', None)
        for x in list(vista):
            if x.tag in (q('pane'), q('selection')):
                vista.remove(x)
        vista.insert(0, E.Element(q('pane'), ySplit=str(inicio-1), topLeftCell=f'A{inicio}',
                                 activePane='bottomLeft', state='frozen'))
        vista.insert(1, E.Element(q('selection'), pane='bottomLeft', activeCell=f'B{inicio}', sqref=f'B{inicio}'))

    textos = [''.join(t.text or '' for t in s.iter(q('t'))) for s in E.fromstring(cadenas)] if cadenas else []
    def valor(c):
        if c is None:
            return ''
        v = c.findtext(q('v'), '')
        if c.get('t') == 's' and v:
            return textos[int(v)]
        if c.get('t') == 'inlineStr':
            return ''.join(t.text or '' for t in c.iter(q('t')))
        return v

    filas = [r for r in hoja.find(q('sheetData')) if int(r.get('r')) > offset]
    def celdas(r):
        return {c.get('r').rstrip('0123456789'): c for c in r.findall(q('c'))}
    claves = []
    for r in filas:
        cells = celdas(r)
        claves.append(tuple(valor(cells.get(k)) for k in ('B','G','H','I','K','M','S','V')))
    for i, fila in enumerate(filas):
        n = int(fila.get('r')) - offset
        fin = None
        if n <= 2:
            modelo = n
            if n == 2:
                fila.set('ht', '62.85')
                fila.set('customHeight', '1')
        else:
            actual = claves[i]
            anterior = claves[i-1] if i else ()
            siguiente = claves[i+1] if i+1 < len(filas) else ()
            modelo = (3 if n == 3 or anterior[:4] != actual[:4] else
                      27 if anterior[:5] != actual[:5] else 6 if anterior != actual else 4)
            if siguiente != actual:
                fin = 26 if siguiente[:5] != actual[:5] else 5
                if modelo == 4:
                    modelo, fin = fin, None
        for col, cell in celdas(fila).items():
            if col in modelos[modelo]:
                cell.set('s', estilo(modelos[modelo][col], modelos.get(fin, {}).get(col)))

    dv = hoja.find(q('dataValidations'))
    if len(filas) > 2:
        if dv is None:
            dv = E.Element(q('dataValidations'))
            anteriores = ('sheetData','sheetCalcPr','sheetProtection','protectedRanges','scenarios',
                          'autoFilter','sortState','dataConsolidate','customSheetViews','mergeCells',
                          'phoneticPr','conditionalFormatting')
            hoja.insert(1 + max(i for i, x in enumerate(hoja)
                                if E.QName(x).localname in anteriores), dv)
        for regla in list(ref.find(q('dataValidations'))):
            if any(x.get('sqref','').startswith('AG' + str(inicio) + ':') for x in dv) and regla.get('sqref') == 'AG3:AG3194':
                continue
            rango = re.sub(r'\d+', lambda m: str(offset + min(int(m[0]), len(filas))), regla.get('sqref'))
            if not any(x.get('sqref') == rango for x in dv):
                regla.set('sqref', rango)
                dv.append(regla)
        dv.set('count', str(len(dv)))
    def serializar(root):
        return E.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
    return serializar(hoja), serializar(dst)

_WLAN = b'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'
