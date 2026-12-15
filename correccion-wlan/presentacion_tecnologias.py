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
    # La plantilla usa texto del color del fondo fuera del centro.
    # Calcular el centro real tras filtrar, incluso para grupos de 1 o 2.
    bandas = {'U-NII-1':27, 'U-NII-2A':53, 'U-NII-2C':79, 'U-NII-3':115,
              'U-NII-4':143, '5.2-5.3 GHz':27, '5.6 GHz':53, '5.8 GHz':115}
    agrupadas = ('B','G','I','K','M','S','V')
    centros = set()
    desde = 2
    for j in range(3, len(claves) + 1):
        if j == len(claves) or claves[j] != claves[desde]:
            centros.add((desde + j - 1) // 2)
            desde = j

    oculto = str(1 + max(int(x.get('numFmtId')) for x in formatos))
    agregar(formatos, E.Element(q('numFmt'), numFmtId=oculto, formatCode=';;;'))

    @lru_cache(None)
    def etiqueta(base, col, banda, mostrar):
        xf = deepcopy(dst.find(q('cellXfs'))[int(base)])
        referencias = ref.find(q('cellXfs'))
        legible = referencias[int(modelos[4][col])]
        xf.set('fontId', componente('fonts', legible.get('fontId')))
        fondo = referencias[int(modelos[banda][col])]
        xf.set('fillId', componente('fills', fondo.get('fillId')))
        xf.set('applyFont', '1')
        xf.set('applyFill', '1')
        xf.set('numFmtId', '0' if mostrar else oculto)
        xf.set('applyNumberFormat', '1')
        return agregar(dst.find(q('cellXfs')), xf)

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
            modelo = (3 if n == 3 or anterior[:5] != actual[:5] else
                      6 if anterior != actual else 4)
            if siguiente != actual:
                fin = 26 if siguiente[:5] != actual[:5] else 5
                if modelo == 4:
                    modelo, fin = fin, None
        for col, cell in celdas(fila).items():
            if col in modelos[modelo]:
                base = estilo(modelos[modelo][col], modelos.get(fin, {}).get(col))
                if n > 2 and col in agrupadas:
                    banda = bandas.get(actual[4], 3) if col in ('K', 'B') else 3
                    base = etiqueta(base, col, banda, i in centros)
                cell.set('s', base)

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

_WLAN = b'eNrtXf1z2jjz/1cYZr6/tbEky5Kcud4MkKTX61vSt7Sd+4USJ2GOlzxAn7bPX/+1tBKYBoPBBmzJvTmvgSB2V/vRalcr+Y9JdBtNolEv+vOP0RSdjr4PL4azaePncDCansbvPGvez2YPp5437d1Hw+70ZPwQjeJPb8eTYXcWv5zcedOHSdS9md5H0Ww48AhCzBt2+6Nmozf+Ppo9a5JmsvEGkBc3z5qY0WYDWuqMb6JnzV/xv3+eDof/PL25+adxf386HJ5Op00v9fvB8vfRCfo/+ddeQhb5XXx6Ox4lxMK5xIJWfmLa7T1qZ9jvTcbT8e3spDceeuPb234vetxS6IVet7dQkIgblc2d/jsa/xhdSF5j6ZoL1uFu+r/Gf7uD+BMEKsGno+4wgvdak353YN6+7Q77g1/wAdEKSTa0oklsvtsbD8aTxuTu27PmxUUsNEYrfq3THfS/Tfqpv6ealirRfz/sj8aTbIwUJ9s3L03GfQqS/qug2f7oJvoZxdYbbs/N1t04/zFRKtFFgaI/+tE9gAMtyzGTSnnWpMfBxRIPqNmY9eUY8pSehKEIfSwCgpnwKfLPn5Kj9PpqTkPDKToJwvifL0JGQoERFcGxB5hDKuWIxkIXXcDjHhCxnQgRUh9TWiZLoaWzlBxa3M/QszXsi3Khq9nhC5X4sUp4EIgAh4TG/+ND87JQDTrBVHYQ5RRxGhB2eGaCMihGz+U6+CIIzw5lofiIP3TwIYGXYEgIK8fD/h1MmDb/XGE0H7r342F3d5Xs57fmtyqOJae3/cFgEceSQsJz1ly0DXcP3dksmowu4jca+v7Dr4e4g0fjUaQ5TP59hm/eTbq/MAl2+/J0POjfGC7vOkujGju/6JzPm000UdQPZfcr5PSb/s689xk9CGtH/vmFZkisGc6x/MfjacmRGJtnL/gZfaScRx/umYsOkv9SuFh8uOdO2uyijtVLZ6H8L0U/iw/3rJ/N4emx4BWWr+cyz26PxRmvQm+WTGdBaXVGS6OYkgEwUxrgeL1WVrXR0lo6L+3owMqnsxV5jYPzMP8Zyo/OQS4Lmd+qQNM//Tae3ESTRajpFxFqYj9oJpuH+0F0O/PgdtK/uzf3s/GDZ/54NhsP9YubfvduPOoOQKDlln5vtTGd/RrEepvdx0zA270UzcAXElxs9V31jTnbW301/vsjSulVkekjdc1W34WvbK8XL4ucKYE3ZUFIGBIUc4RLbptbiVB6o80jTd3L1dBLMfzsOi7sZbx0UpNerZnqDdYWKqZss5iDanIY3fS/D/PPVjO2k9/FeeVgo9i5/lG0V4Ddu8X3QeKOI8djrmlmxWDrx4OtYIQxxhH3Ax4eVmVbcXQIR5r+67WSj6fkjApxQJv7HRi9Q3iuHFGOV+7EkOdKRsNzPnWzVZt1TsctFXu1yqqSBao1tvf0UPVVnDdv5JUi/+KVIy3hlSs7Uto12bJmAPK1WScGat2XPF/gqJLLE1BaUfLilcdhuB1Ul17FXhltxolkgBUldK6DplZMNSP4fWiy0ED94MNGVR2BV/Zp3JZJiTq833v0c6xh1KEovjIqrkCwXkZfdeBqe69sTLixVeqg41BdyVWruEJDvZtVXM6U7ex/KbEMVXbVj48zNnqACHnPnOwxRj6gDos23BIr/cjlAXZqpsL262qnljVncSxdOpUYqrKSy5caquG//5oYXCPfZf1Wp3ir3uNvc0KhLtqqz7CyomDcpvNCnCx+s9rCvOrJf8yl2yNWJVkNaK8et0q12FkngpzTZHlWh52c4Xu7Lpz/9lwaS7bmHEDQUtcHlFIxh9xnU1U5957/qJHhWKxxlAoPyxdrvXpV+rjz5HrxudblUaOOEinNvu3gXr0X+qCbLmzu/xLvU/bqXce2PhuoutvXK7h85lmUpar6UYO1zvaZwrL/IErP8rN2bUjjVS0GOchEo/t9Nk7+VFa5f/9eQaLVk4g9G4LnglEfJnhyOUDC9TMVixjV9l/TXZXxff+aqNrgvn9VeTVeyuY66t0fNg+qpcJSve5TByYWpLbKfyRDnT89zizBLYOsA7P9oNQ9S3H6oVz1g7dsNi7P2dT2hpDFK6F8iRdT+Zf0tBcNBp9vp42fw8Foehq/86x5P5s9nHretBdz152ejB+iUfzp7Xgy7M7il5M7b/owibo30/somg0HHkGIecNuzGKjN/4uDc3npAnN/7xtjL4PL4azFzfKEG/Ho/ltfzDQt8CRfvHzFm689S2QRQt+SguN7sPD4NfFWLKEzav4O4tXrUH/bjSM4A/g97rmrcb9eNL/X/zlbvyFXvxGNGk2/htNZv1e4h3QsGRzBbs47p7tGX7zffgtmlwofScYP6IYNghBbBBitf3Tstp/gl1/wW6QZBcbdrNot62+lsI+vHU5Gc+i3qw/Hu0sUuPHpPvwIfo5W4zMm+WjC/nYSvlQXvmK7x4a7sD/9pg4sFTbGN1xOiW7gZEdAFRwBx0BVmSlWXJrzDKzUCVif7UlCsstMdFpbCF1uFJqUr5Ow052GtnBAZRh+NjJLMnmQGqVLIczPL5gECOL+iBFRGy/iMR+EZfCQmKliNR+EZH9IgYWiZjwaiIh4p7C6cImJjpP+TBvqTEY9/6NTA4zk7xp6VD/d3EL7J/Z+GEX/jBfy2Cx5pQ5fUHSXLB/fExkVXKYkGFpjk4rkkNCKbPtrH2wLzm2sfTUTgjsHHkwyjw/t26oDQ44khVtjqzunUMN0XjvI5x3dMdQrjEJpwnMLRIYs2C1yGitxFnmL9Xp6uzztmw97a3PB6aqWVioZnLscSv3YO5tqqlI7c/Qwv7Ejg4XSz2eOVJeLfg+RN1rh2JktwPYx4Tv0P24WhxRVXEymSWu5yUHzcVsDBpJ3WupzgGT9Dyqt2OTfvFN0uKbDHZukqQVDLASZyOz8M8rx//yciQWVRcgrLgABFVDgKU8ytIyGsGuZY4IqWCfLUvgW9pnJHXJ3j0rpTUurZc4cC6J/Vhku9Kr6YIz2/Nx6aJzR1OwVhp7JsGFq4KHrg5voZv5JB8VnqnxcfFNkiKSP5vq/coeum8VUZQj2bCscb/a+Ta/4sken1ZdgKDqAlQk4yxcy7aFVU+2hc7l2pBrubbULva5awIL1zJtfuhYF1PkXGrRdzX2ptjZ1CIljiaafFfLWqnvquDU1eGNuplapEHheUDKim+SF9+kKCRbuZQ5oFWvNApQ1QXA1RAgzSqD4itHg+IrR/fAJC28cLTqiewgqDj/FS/cDXjFF0JoxfmvuP37Fbf/Ck5mRMXnMqKKU5n0fKiDhYeuhs+BcFVwy0uS0tFtVfI/Z1pjyzFXPrkjPz/iOPyklh0wVK9wltNDp67CM8cwzIqvemTFJ0NY8RkbRouvzWRBtYszGatccSareE6CVTymZ6Li/Fc8pudV2QmdeBAADp3YY5p4yAhx7FxPsf4IjB1PM1uKvNywIZJmQ8QxI3q84WdXI6KuqTR0ba976NpWd5T1ETR7z8eI9fmYgmYjW3GXWhnBccVLOzipugB+5WpTxPoajfzntO6IoB1/4PEO1SLmZi6ck75mGcC5M8Fdm0fwwLkudk9i58Ytzp2TWLj3NAPmaFkCD53drcVdPQjKSmPPIrhArva4q1VXVgqeIcUliq9fEMXXL/jF1y8Iv/D9IaLi9fGi4mvpglW9vlk4F0II90IIwR31scLdEEK4erKocDV2Cl0NIULs6PAWWv5sovRiGluLvtcczOXcRM13b6LmuzpRC4mzEzXf1Yma7+pEjTqb63X1mSZWCp4h5RkWn0UNi3/iIyv+ZK6w+IdIVn3fVFjxs0TCquu/Kjt9A+f2jLDKP4GROXcqPE+kJrBj+3yWN/QWtluMuAZ8UnXcE9dgX6O+8O19qb+wj60Uy79Q2G6QNavNtiaqE0foyNHKpb3Su7q/fe6Z42nd4cDAlPkJfvvsgHRAOOcayrGLNN1z7X8HXWDT0pU8RHWFUoP15ZIpCc59TVxn44f8UojSS5HJ+sLQuYXT0MZCrywmiytkscloERcwZfR2XI3BCDm72owRdrVKzPpa0LQpccYe34eoe+1RjIgzy6pi/Xi5d4++5470XXXfiFrhwBEtzoVnG9OyKq5UYMiCbUQrhO4sZ29gZNdDFLJNswJHp1mubuB2tb85dTiWctXYMeKuBlMMWRtNCUcn4Vm7tBRz8LR5I0PWBYWhm0XT654jepQlZGs32yVDFieWbLlrAuc/B3avNQOpBoixpZgjiR4hvrUmmC2AIMTR+MHKZ0xmEtx3NT1i+WSOOPekE4KrXr3OnXBFeyzA2H/gm636B2Ps6vohJlasH2Jy4BIg7Lubtsauzr7sHCeyrZdnHSiqlyfEgaNVQJjYlvLFzPIooXAHuH//TeqOg5DGrXPZ1kgsXJPYtgqmbDEVdzamEnbEVOLQMZW7py1jgpyNqbi7MZWwNaYi2NWYStgWUxHibEwlKh1TWd9x6fNta08Nw+kiW/pIVtmVGTexWX6YX5FR5JFO87P1ucFpZ2Y6d/BcICp+8FwQOjaMuncoalVsdI0EoWuHomL38qfI1Wd5YOLqMf/Wb1lJxbetW0RI9t1Wdk8Mw6qfSMwDS3uMpuW/AkvXaVMPmqjeAybc6LD0rBepyPOrQ3sF8CsCmsBp1DghcXJ2SZMCbzXZym+TjR+T7sOH6OdMV0PkY54e2S3llibYsHG2wtL4pILSrHnYDq36Y0No9XaOBRuOPi+pQWXLYjFnMzmBs7Vs1Nl6LsIqWM+VqaQ1q2SlPuJohRQlLs4irh6elyXVsWv+1Dvw7x32iQ7px8G4Vw7FXTtzytpTtlIzN06cjGGvxMTZk90zziaFtbNJYcVsUlTzoPV0r8lD9+YJ7omMuAMThdDaqVG2TTvubqrzrT1g23f2lCrfhhO2sW/dEds+cade0bfWo2SDoBVPaMW+Fc/LKrCashrlowWeknOclWmK7MzckBTXsNNxFnvup6X5Y6UYrwTb6qYXDQafb6eyseC0Nx5MGz+Hg9H0NH75rHk/mz2cet60dx8Nu9OT8UM0ij+9VTzGLyd33vRhEnVvpvdRNBsOPIIQ84bd/qg5b68x7CuDbwy7PxX90b+Z3cd6OaEk4ELtHZnOfg0iNfD3vk9n4+E1/Ile/Uk0Q3QzZN5MeMIxCn2+aEXuSdrQjK+b8efN+CeYIrbMy33/5iYC3je0R3V7dCEdzdVgoBsMEnISEeBg5xaZbpHNWxSPNLdVg1w3yBMsPurRDH0hdDsiwVge1YW6vTAnX/J5DGCyaN4SRicBRz7elTc8h8ECB5juxp6BAiZF9Sg2sMB+Qne/C5yFN4MHTJOqE0FAmdiZO4MJvADFrk0ZMGC2RtDtmjRwwAs84F3bMpDAIqm+VcPlFo0aXOAwr+kRgwyCEqa3g50QAweSgAPaqoW5Q0h4hK0aMDZP/IRa5i34TKYlo+nsoj/LomViLJ8kLB/v1mPEGDxZGDzPaQXEWD5hCdeXD5jEmD5JmH6YawwnBgFkgQAS5BvdiAEASQBA5NSnb6Dgo0Qf5dOnb1DhJ1Dh53T/vgGKT9Zgdrsm57OoBXRYziYNfHyaFP1RHylYbmrLwMdfwMcnuczSN+jxE+jBeU3IwMdfwIfkm476Bj5+Aj7hjm0Z2Phhkr181kgNbChKNpoL39TAhi7NrfK1aVBDSXETGWpwQxe4ITknlnQegdDk4JaTUYMgGhQ0N6cGQJQVFSlRAx+af+JFDW6oKAqK1MCHhskRLV/HBAY+AVo1admuLQObYMnb5ApeDWoCklRjLgMPDGiCBGhIzjYNaAKaBGLOvpmH7kFyNpSPUQObgCWHoVx9ZGAT8LWzIZ+jzW0Z2ARi5RyaZ2DHwCRIwITk9KzMwIThXflixpRZwgEEuTTPjCUzPynqCgPZ1JAxX5Y/1mDGalnCavkj55lJZfNMU8JYd5x8MGOlLJllyqV9Y6tM5HYXzBgtWwqp802NuDFann9s52Zs5zg1uN2iNYMFTpIT6l0yCNxggPtr5/myqS0YNIDgdG3eZMtWDTR4sDFxskWrBiWcrQvut2x0npPliUZXJWa2aNMAhos1Ud6WbRrg8PWj/XatCoMckUAOzt2qwZDAhckvDJJEIhjftS0DJbEpabtFmwZIghYns4GRSAYTeTvHoEiwlPTfFm0Z8ISoMKFDYzwhLgyQoTGesMhRLjTdExY5yoWmf8LiBqTQDEhhWKD8GC2We1CBgxJG8yUfhAvld77+g+j6RYwt0tdqE7ReVVo/iAYrFqTmkjJf0E1DMKxDw4qzbImd3nRn3U/dQT+m/fFosQzN8ixDN3rj72q1HJbLf/+VxuzXQ8zPoD+dNRvdwWD8oz3ojv5Vuprej3+cTybjyetoOu3eRfDmfybR7bNm67l/Gv+PYwxCs5KX74Mu/rN58eTFkzde68llUwqY+AReLv/+Gp5uol5/2B1sx9ZX/7TdoY23/uklbbRi0pL0XUzfPeIU/c5f4hX5Ey9/TA7C/vuY0fcxw69j+iamn2P6OaYvYvr3IwGexlDdIMMxhLiKmb16xCzZxOkxWD2PWT3f0jDIMThtn8WGfba1CR9Dp61Yp63YZl/G9OX2HOdkeeuR7JV/+urxIIaDJz7KOYBtP6hexCq7WMEMenr3BD+9OzQ/7cvY6C4f8/Mlmj55M5aD/M4cbaOVL0Q7y0cu8s8/JuMfDZgvtNS1ra4ddT1T13N1vVDX5+r6l7q+UNe/1fWlur5S19fq+kZd36rrpbpeqes7dX2vrh/U9aO6flLXa3X9rK5f1PUr8AbMtYC7FrDXAv5awGALOGwBiy3gsQVMtoDLFrDZAj5bwGgLOG0Bqy3gtQXMtoDbFrDbAn5bwHALOG4Byy3guQVMt4DrtlYpcN0GrtvAdftc1aC1ges2cN3+S1WUtV8AAa7bwHUbuG4D123gug1ct4HrNnDdBq7b71U5WfuDmsO1PwL5BOQayGcgX4B8VaTTAtIG0gFyBuQcyAWQ50D+AvICyN9AXgJ5BeQ1kDdA3gK5BHIF5B2Q90CA6w5w3QGuO8B1B3TdAV13QNdnoOsz0PWZNmDQ9RlYyBno+uy5nrhq0ycJ02fK9Lkyfa5MnyvT58r0mTJ9oUyfKdPnyvSZMn2uTJ8p0+fK9Lkyfa5MnyvT58r0mTJ9pkyfKdMPwfSRsn2ubJ8r2+dg+xxsn4Ptc7B9DrbPwfY52D7Sto+08RvrN+ZPtP0TDQCiEUA0BIjGANEgIBoFRMOAaBwQDQSikUA0FIjGAtFgIBoNRMOBaDwQDQiiEUEAErJwTGHC16DwARVYwwIbXFANDKqRQTU0Ao0NqsFBNTqohgfV+KAAEFm/JaEhC6UkNmSeWYJD0c+aftH0K1AJEBncSIQo2tH0TNNzTS+gLknCRNG/oMpIAkUWC0mkKPpS01eavtb0DVQBSbgoeqnplabvNH2v6QdNP2o+P2k+rvX7xeLGT+BGRmYdqAk6gzKecyAXUIHzHMoH/oIylxdQmfI3fPYSSkpeQRnIayjdeANVF2+hUuISyBWQd0DeQ8HDByhS+AjkEzR9DdUGn6GVL0C+ApF4kr8kAaVoR9MzTc81vdD0OVQZSFhR7VPkar6ElaIvdbtaAgkr9VrLIGGl6KWmV7BwL2GlXr/X9IN+/6N+/UnTa021NC0tTkvLI2GlaFvTjqZnmp7Dor6ElVyHl7CSq+cSVnLJW8JK0b9h2VrCSq41S1ip169hmVjCSr3/Vr9/qekVyC1hFWi/I9dtlcfxtcuh2udQ7XSo9jpUux2q/Y5xPFR7HqpdD9W+h2nnw7X3Edr9cO1/hHZAQnsgoV2Q0D5IaCcUAqzkAp+ElaJXmr7T9D2s+ylXFGpfRLUzMt4oLBxWNOmOyEZYyTXABazkQt4CVnIpbgErxrLCigGsGMCKAaxk09ewUlU4rDiqJqzkqpiElVzPSsKKa2/F/fWwkstM28CK64mcXPKRsEKAKgSgQoApBJBCgCi5kCMRpf2UdlPaS8kVGQknuYoi4STXPSSc5EqFhJNcXZBwUvSlpq80fa3pG1g5kHAS2ksJ7aWE9lJCeymhZ3bq7z8CG580j9f67WLRFCTQJNhGNMkU/gJNQiTRJEJAE1Jokjn+N/DqLZBLIFdA3gF5D5n7D5B1/whETvh8hSaZgf8Mf/kFyFcgCk1IowlpNCGNJqTRhDSa0DKaZAJeokm9/7emLzXVEig0IY0mpNGENJoQoElRLYdCEwI0KfpR00+aXmuqpWlpcVpanraWp63laWt52loeiSaZ65dokqn+JJpkvl6iSVEtTxJN6vVrSOcn0aTe1/K0tTxJNKk8vZr8ycS6mv3JnLia/qmbz+bmi7n5qm8kstQ5RRJa8E7H3JyZm3OdWi8CYSqvLiGGEQOMwc2VuXlnbt7r4z4kzuBbHw1DnwzT1+ajYsHG9gU2MyPcDLYsM8JCwWZmhFUDW9YZYRrYfp8RbgKbmRFiZCItZEItZGItZIItZKItpMMtjJHBWmiwFhqshRprMsaVWMMymFRgIwA2eGMbtGHt0DDWHg1urszNO3Mj0Ya1V4NvfTQsfTJsX5uPCs5bJOGmDjXagDd1GMUCcNIFLQCnThopzL2pY1dr/1YW/ybja4U5NaG8Njefzc0Xc/NV3yjMyVFXYU690zE3Z+ZGpWt0NhDL0KGjjIxr0MnBt6NSNiGgDm5emptX5ua1uVF5G6SRJwdWhTx1c2Vu3pkbKaCMExTy1Lc+GsY+GeavzUcFI48nkSeDixyeDsuRuHZ1Frq6opMfmJrUu7A2+xEsZRXRZqdG8JJTI3gpsUgwqcFVgysDuIiaodkNLhmEFgkuUoOrBlcmcJGCwaXopaYJcKnXxwGXCgOLRBfDNbosTYHU6cZCEEcLniya9TJAHJH9L5fgc2IOy8GvcNBhuaJfRdQRptMghP2WByFMJ0LgZg3yCNs2FUKCGnuFYM+bRLfRJBr1oj//HwxQHP4='
