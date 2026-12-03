# -*- coding: utf-8 -*-
"""Generador del Excel de toma de datos SAR (.xlsm) a partir de las respuestas del cuestionario.

No necesita el datasheet original: lleva dentro (carpeta `plantilla/`) las fórmulas, estilos, macros y
la estructura de filas extraídas del datasheet FAN22_09.
"""
import os, re, json, zipfile, sys
from pathlib import Path
import tempfile
import gc
import shutil
from xml.sax.saxutils import escape

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nucleo import Hoja, Contexto, iter_hoja, HEADER_ROWS
from sarlib import col2n, expand, _REF, _STR
from seleccion import (plan_conducted, plan_sar, referencias, hojas_conducted_necesarias)
from overview import editar_overview
from validacion_datos import validar_datos
from opciones_ensayo import seleccion_multiple
from nombres_hojas import renombrar_tecnologias, renombrar_resumen
from sar_en_formulas import aplicar_formulas_extras
from presentacion_sar_en import combinar_mode
from sarlib import remap_columns, remap_cells

DIR_PLANTILLA = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'plantilla')
ARCHIVOS = {
    'Conducted 2G-3G': 'cond_2g3g.xz', 'Conducted LTE': 'cond_lte.xz', 'Conducted LTE CATM1': 'cond_catm1.xz',
    'Conducted LTE NB-IoT': 'cond_nbiot.xz', 'Conducted 5G': 'cond_5g.xz', 'Conducted WiFi': 'cond_wifi.xz',
    'Conducted BT-Custom': 'cond_bt.xz', 'SAR EN': 'sar_en.xz', 'SAR FCC-ISED': 'sar_fcc.xz'}
NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def _numero_hoja(manifest, nombre):
    for d in ('full', 'grandes'):
        for n, nm in manifest[d].items():
            if nm == nombre:
                return int(n)
    raise KeyError(nombre)


def generar(datos, salida, dir_plantilla=None, log=print, catalogo=None):
    """Genera usando siempre la base XLSX elegida o la incluida en el programa."""
    from base_datos import cargar
    return _publicar(datos, salida, dir_plantilla, log, catalogo if catalogo is not None else cargar(datos))


def generar_heredado(datos, salida, dir_plantilla=None, log=print):
    """Solo para comprobar formatos históricos; la interfaz no usa esta ruta."""
    return _publicar(datos, salida, dir_plantilla, log)


def _publicar(datos, salida, dir_plantilla, log, catalogo=None):
    """Los customs se añaden después de generar las demás hojas sin cambios."""
    from customs import es_custom, agregar_pestanas, iniciar_libro_customs
    custom_names = [name for name in datos.get('tecnologias', {}) if es_custom(name)]
    if catalogo is None or not custom_names:
        return _publicar_principal(datos, salida, dir_plantilla, log, catalogo)
    validar_datos(datos, catalogo=catalogo)
    target = Path(salida)
    if target.suffix.lower() != '.xlsm':
        raise ValueError('La salida debe tener extensión .xlsm.')
    principal = dict(datos, tecnologias={name: value for name, value in datos['tecnologias'].items()
                                        if not es_custom(name)})
    with tempfile.TemporaryDirectory(prefix='customs_excel_') as tmp:
        candidate = Path(tmp) / 'datos.xlsm'
        if principal['tecnologias']:
            resumen = _publicar_principal(principal, str(candidate), dir_plantilla, log, catalogo)
        else:
            resumen = iniciar_libro_customs(candidate, dir_plantilla or DIR_PLANTILLA)
        log('Añadiendo únicamente las pestañas de customs…')
        agregar_pestanas(candidate, datos, catalogo, resumen)
        from herramientas.validar_paquete import validar
        errors = validar(str(candidate), verbose=False)
        if errors:
            raise ValueError('El Excel no supera la validación: ' + '; '.join(errors))
        _validar_hojas_sar(candidate, datos['region'] if principal['tecnologias'] else [])
        fd, stage = tempfile.mkstemp(prefix='.' + target.name + '.', suffix='.tmp', dir=target.parent)
        try:
            with os.fdopen(fd, 'wb') as out, candidate.open('rb') as src:
                shutil.copyfileobj(src, out, 1024 * 1024)
                out.flush()
                os.fsync(out.fileno())
            os.replace(stage, target)
        finally:
            if os.path.exists(stage):
                os.unlink(stage)
    log(f'Excel con customs validado: {target}')
    return resumen


def _publicar_principal(datos, salida, dir_plantilla, log, catalogo=None):
    """Valida y genera sin reemplazar la salida hasta comprobar el paquete."""
    from herramientas.validar_paquete import validar
    validar_datos(datos, catalogo=catalogo)
    target = Path(salida)
    if target.suffix.lower() != '.xlsm':
        raise ValueError('La salida debe tener extensión .xlsm.')
    log("Validando selección y preparando archivos locales…")
    with tempfile.TemporaryDirectory(prefix="dekra_generacion_") as tmp:
        candidate = Path(tmp) / 'datos.xlsm'
        log('Copiando las plantillas a la carpeta temporal local…')
        plantillas_locales = Path(tmp) / 'plantilla'
        shutil.copytree(dir_plantilla or DIR_PLANTILLA, plantillas_locales)
        dir_plantilla = str(plantillas_locales)
        resumen = (_generar(datos, str(candidate), dir_plantilla, log, catalogo) if catalogo is not None else
                   _generar(datos, str(candidate), dir_plantilla, log))
        # El contexto de fórmulas contiene cierres circulares que retienen las
        # hojas SAR. Liberarlos antes de cargar las vistas completas evita
        # acumular ambas matrices en memoria.
        gc.collect()
        from corregir_2g3g import corregir_en_sitio
        log('Comprobando fechas y formatos de 2G/3G…')
        corregir_en_sitio(candidate)
        if not datos['conducida']:
            names = {s: s.removeprefix('Conducted ') for s in resumen['hojas'] if s.startswith('Conducted ')}
            if names:
                renombrar_tecnologias(candidate, names)
                renombrar_resumen(resumen, names)
        if catalogo is not None:
            from sar_en_canales import aplicar as adaptar_canales_en
            log('Adaptando las referencias originales SAR…')
            resumen['formulas_cc_cd_en'] = 0  # SAR EN se restaura íntegramente desde su original.
            resumen['formulas_cc_cd_fcc'] = adaptar_canales_en(candidate, dir_plantilla or DIR_PLANTILLA,
                                                             destino='SAR FCC-ISED')
            gc.collect()
            from presentacion_tecnologias import aplicar
            # Solo la presentación de tecnologías necesita el mapa de Overview.
            # SAR EN recupera sus fórmulas del original al adaptar las referencias.
            from overview import BAT_LIBRES, FILA_CORTE
            extras = max(0, len(datos['baterias']) - BAT_LIBRES)
            overview = lambda row: row + extras if row >= FILA_CORTE else row
            log('Preparando la presentación de las tecnologías…')
            aplicar(candidate, datos, catalogo, resumen, overview=overview, log=log,
                    dir_originales=plantillas_locales / 'originales')
            gc.collect()
        from columnas_originales import aplicar as ocultar_columnas_originales
        log('Restaurando visibilidad de columnas y formatos…')
        resumen['columnas_originales'] = ocultar_columnas_originales(candidate)
        resumen['pestanas_protegidas_identicas'] = [name for name in resumen.get('pestanas_protegidas_identicas', [])
                                                   if name not in resumen['columnas_originales']['modificadas']]
        # No volver a sobrescribir los enlaces originales con el motor historico COUNT/INDEX.
        _inicializar_distancias_sar(candidate)
        _ajustar_bordes_bx_sar_en(candidate)
        log('Validando la estructura y los enlaces del Excel…')
        errors = validar(str(candidate), verbose=False)
        if errors:
            raise ValueError('El Excel no supera la validación: ' + '; '.join(errors))
        _validar_hojas_sar(candidate, datos['region'])
        log('Copiando el Excel validado a la carpeta de destino…')
        # Procesar localmente evita releer el libro decenas de veces por SMB.
        # Publicar mediante un temporal del destino mantiene el reemplazo atómico.
        fd, stage = tempfile.mkstemp(prefix='.' + target.name + '.', suffix='.tmp', dir=target.parent)
        try:
            with os.fdopen(fd, 'wb') as out, candidate.open('rb') as src:
                shutil.copyfileobj(src, out, 1024 * 1024)
                out.flush()
                os.fsync(out.fileno())
            os.replace(stage, target)
        finally:
            if os.path.exists(stage):
                os.unlink(stage)
    log(f'Excel validado: {target}')
    return resumen



def _inicializar_distancias_sar(path):
    """Inicializar solo CB de las filas de ensayo SAR a cero numérico."""
    from lxml import etree
    from posixpath import normpath
    ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    tag = '{' + ns['s'] + '}'
    with zipfile.ZipFile(path) as source:
        wb = etree.fromstring(source.read('xl/workbook.xml'))
        rels = {r.get('Id'): r.get('Target') for r in
                etree.fromstring(source.read('xl/_rels/workbook.xml.rels'))}
        changes = {}
        for sheet in wb.findall('s:sheets/s:sheet', ns):
            if sheet.get('name') not in ('SAR EN', 'SAR FCC-ISED'):
                continue
            target = rels[sheet.get('{' + NS_REL + '}id')]
            part = target.lstrip('/') if target.startswith('/') else normpath('xl/' + target)
            root = etree.fromstring(source.read(part))
            changed = False
            for row in root.findall('s:sheetData/s:row', ns):
                number = int(row.get('r'))
                if number <= 2:
                    continue  # Conservar los encabezados.
                cells = {re.sub(r'\d+$', '', c.get('r', '')): c for c in row.findall('s:c', ns)}
                cell = cells.get('CB')
                if cell is None:
                    if not any(col in cells and len(cells[col]) for col in ('BT', 'BU', 'CA')):
                        continue  # No añadir distancias a filas auxiliares vacías.
                    cell = etree.Element(tag + 'c', r=f'CB{number}')
                    later = next((i for i, c in enumerate(row)
                                  if c.tag == tag + 'c' and
                                  col2n(re.sub(r'\d+$', '', c.get('r', ''))) > col2n('CB')), len(row))
                    row.insert(later, cell)
                # Conservar estilo y formato; reemplazar solo el contenido inicial.
                cell.attrib.pop('t', None)
                for child in list(cell):
                    if child.tag in (tag + 'f', tag + 'v', tag + 'is'):
                        cell.remove(child)
                value = etree.Element(tag + 'v')
                value.text = '0'
                cell.insert(0, value)
                changed = True
            if changed:
                changes[part] = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
        if not changes:
            return
        with tempfile.TemporaryDirectory(dir=Path(path).parent) as tmp:
            updated = Path(tmp) / 'distancias.xlsm'
            with zipfile.ZipFile(updated, 'w', compression=zipfile.ZIP_DEFLATED) as output:
                for info in source.infolist():
                    output.writestr(info, changes.get(info.filename, source.read(info.filename)))
            source.close()
            os.replace(updated, path)



def _ajustar_bordes_bx_sar_en(path):
    """Conservar en BX solo los bordes exteriores de cada bloque de exposición."""
    from copy import deepcopy
    from lxml import etree as E
    from posixpath import normpath
    ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    tag = '{' + ns['s'] + '}'
    with zipfile.ZipFile(path) as source:
        wb = E.fromstring(source.read('xl/workbook.xml'))
        sheet = next((s for s in wb.findall('s:sheets/s:sheet', ns)
                      if s.get('name') == 'SAR EN'), None)
        if sheet is None:
            return
        rels = {r.get('Id'): r.get('Target') for r in
                E.fromstring(source.read('xl/_rels/workbook.xml.rels'))}
        target = rels[sheet.get('{' + NS_REL + '}id')]
        part = target.lstrip('/') if target.startswith('/') else normpath('xl/' + target)
        root = E.fromstring(source.read(part))
        styles = E.fromstring(source.read('xl/styles.xml'))
        xfs, borders = styles.find(tag + 'cellXfs'), styles.find(tag + 'borders')
        strings = []
        if 'xl/sharedStrings.xml' in source.namelist():
            strings = [''.join(si.itertext()) for si in
                       E.fromstring(source.read('xl/sharedStrings.xml'))]
        def value(cell):
            if cell is None:
                return ''
            formula = cell.findtext(tag + 'f')
            if formula is not None:
                return '=' + formula
            if cell.get('t') == 'inlineStr':
                return ''.join(cell.find(tag + 'is').itertext())
            text = cell.findtext(tag + 'v') or ''
            return strings[int(text)] if cell.get('t') == 's' and text else text
        groups, previous, inherited = [], None, {}
        for row in root.findall('s:sheetData/s:row', ns):
            if int(row.get('r')) <= 2:
                continue
            cells = {re.sub(r'\d+$', '', c.get('r', '')): c for c in row.findall(tag + 'c')}
            bx = cells.get('BX')
            if bx is None:
                previous, inherited = None, {}
                continue
            # Las celdas combinadas pueden dejar vacía la etiqueta de continuación.
            for col in ('BT', 'BU', 'BV', 'BW', 'BX'):
                text = value(cells.get(col))
                if text:
                    inherited[col] = text
            key = tuple(inherited.get(c, '') for c in ('BT', 'BU', 'BV', 'BW', 'BX'))
            if not key[0] or not key[-1]:
                previous = None
                continue
            if key != previous:
                groups.append([])
            groups[-1].append(bx)
            previous = key
        cache, changed = {}, False
        for group in groups:
            # Recuperar la línea exterior del propio bloque original; las filas
            # adicionales pueden haber heredado un borde de cierre intermedio.
            edge = {}
            for side, candidates in (('top', group), ('bottom', reversed(group))):
                for cell in candidates:
                    border = borders[int(xfs[int(cell.get('s', '0'))].get('borderId', '0'))]
                    node = border.find(tag + side)
                    if node is not None and node.get('style'):
                        edge[side] = deepcopy(node)
                        break
            for index, cell in enumerate(group):
                old = int(cell.get('s', '0'))
                key = old, index == 0, index == len(group) - 1, tuple(
                    E.tostring(edge[s]) if s in edge else b'' for s in ('top', 'bottom'))
                if key not in cache:
                    xf = deepcopy(xfs[old])
                    border = deepcopy(borders[int(xf.get('borderId', '0'))])
                    for side, outer in (('top', index == 0), ('bottom', index == len(group) - 1)):
                        node = border.find(tag + side)
                        replacement = deepcopy(edge[side]) if outer and side in edge else E.Element(tag + side)
                        if node is None:
                            # Mantener el orden de elementos del esquema OOXML.
                            before = ('bottom', 'diagonal', 'vertical', 'horizontal') if side == 'top' else ('diagonal', 'vertical', 'horizontal')
                            pos = next((i for i, child in enumerate(border)
                                        if E.QName(child).localname in before), len(border))
                            border.insert(pos, replacement)
                        else:
                            border.replace(node, replacement)
                    original = borders[int(xf.get('borderId', '0'))]
                    if E.tostring(border, method="c14n", exclusive=True) == E.tostring(original, method="c14n", exclusive=True):
                        cache[key] = old
                    else:
                        xf.set('borderId', str(len(borders)))
                        xf.set('applyBorder', '1')
                        borders.append(border)
                        cache[key] = len(xfs)
                        xfs.append(xf)
                if cache[key] != old:
                    cell.set('s', str(cache[key]))
                    changed = True
        if not changed:
            return
        borders.set('count', str(len(borders)))
        xfs.set('count', str(len(xfs)))
        changes = {part: E.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True),
                   'xl/styles.xml': E.tostring(styles, encoding='UTF-8', xml_declaration=True, standalone=True)}
        with tempfile.TemporaryDirectory(dir=Path(path).parent) as tmp:
            updated = Path(tmp) / 'bordes_bx.xlsm'
            with zipfile.ZipFile(updated, 'w', compression=zipfile.ZIP_DEFLATED) as output:
                for info in source.infolist():
                    output.writestr(info, changes.get(info.filename, source.read(info.filename)))
            source.close()
            os.replace(updated, path)


def _hojas_sar(regiones):
    regions = seleccion_multiple(regiones)
    return (['SAR EN'] if 'EN' in regions else []) + (
        ['SAR FCC-ISED'] if any(r in regions for r in ('FCC', 'ISED')) else [])


def _validar_hojas_sar(path, regiones):
    """Verificar el libro emitido, no solo el plan o el mensaje de éxito."""
    from lxml import etree
    from posixpath import normpath
    ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    expected = set(_hojas_sar(regiones))
    with zipfile.ZipFile(path) as z:
        wb = etree.fromstring(z.read('xl/workbook.xml'))
        sheets = {s.get('name'): s for s in wb.findall('s:sheets/s:sheet', ns)}
        actual = set(sheets) & {'SAR EN', 'SAR FCC-ISED'}
        if actual != expected:
            raise ValueError('Las hojas SAR del Excel no corresponden a las regiones seleccionadas. '
                             f'Esperadas: {sorted(expected)}; encontradas: {sorted(actual)}.')
        rels = {r.get('Id'): r.get('Target') for r in etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        for name in expected:
            sheet = sheets[name]
            if sheet.get('state', 'visible') != 'visible':
                raise ValueError(f'La hoja solicitada {name} ha quedado oculta.')
            target = rels[sheet.get('{' + NS_REL + '}id')]
            part = normpath('xl/' + target) if not target.startswith('/') else target.lstrip('/')
            found = False
            with z.open(part) as data:
                for _, row in etree.iterparse(data, tag='{' + ns['s'] + '}row'):
                    if int(row.get('r')) > 2 and any(c.get('r', '').startswith('BT') and len(c) for c in row):
                        found = True
                        break
                    row.clear()
                    while row.getprevious() is not None:
                        del row.getparent()[0]
            if not found:
                raise ValueError(f'La hoja solicitada {name} ha quedado sin filas de ensayo.')


def _generar(datos, salida, dir_plantilla=None, log=print, catalogo=None):
    """datos: dict (ver README). Escribe el .xlsm en `salida` y devuelve un resumen (dict)."""
    dirp = dir_plantilla or DIR_PLANTILLA
    base = zipfile.ZipFile(os.path.join(dirp, 'plantilla_base.zip'))
    man = json.loads(base.read('manifest.json'))
    t = datos['tecnologias']
    conducida = bool(datos['conducida'])
    regions = seleccion_multiple(datos['region'])
    sar_names = _hojas_sar(regions)

    # ---- 1) qué hojas habrá ----
    conds = hojas_conducted_necesarias(t)
    db_warnings, db_records = [], []
    if catalogo is not None:
        from hojas_base_datos import construir
        cache = {}
        def source(name):
            if name not in cache:
                cache[name] = Hoja(os.path.join(dirp, 'formatos', ARCHIVOS[name]))
            return cache[name]
        hojas, planes, db_records, db_warnings = construir(catalogo, datos, source, base, log=log)
        conds = [n for n in hojas if not n.startswith('SAR ')]
    # Las hojas seleccionadas son también plantillas de toma de datos cuando
    # no se prevén conducidos. Tune-Up conserva sus enlaces y límites originales.
    orden = ['Overview'] + (['Tune-Up'] if conds else []) + conds + sar_names + ['Test Campaign']
    if catalogo is not None:
        orden += ['Validations', 'Pretesting-Others']
    orden.sort(key=lambda n: _numero_hoja(man, n))
    log('Hojas: ' + ', '.join(orden))

    # ---- 2) planes de filas ----
    if catalogo is None:
        hojas, planes = {}, {}
    refs = {}
    for sar_name in sar_names if catalogo is None else []:
        hojas[sar_name] = Hoja(os.path.join(dirp, ARCHIVOS[sar_name]))
        planes[sar_name] = plan_sar(hojas[sar_name], 'EN' if sar_name == 'SAR EN' else 'FCC', datos)
        if not planes[sar_name]:
            raise ValueError(f'La plantilla original de {sar_name} no contiene filas para la selección de '
                             f'tecnología, banda y exposición: {datos["tecnologias"]}; {datos["exposure"]}. '
                             'No se ha guardado un Excel con una hoja SAR vacía.')
        family = 'EN' if sar_name == 'SAR EN' else 'FCC'
        for sheet, rows in referencias(hojas[sar_name], planes[sar_name]).items():
            refs.setdefault(sheet, {}).setdefault(family, set()).update(rows)
    for c in conds if catalogo is None else []:
        hojas[c] = Hoja(os.path.join(dirp, ARCHIVOS[c]))
        planes[c] = plan_conducted(hojas[c], datos, refs.get(c))

    ctx = Contexto()
    ctx.whole = set(orden) - set(hojas)
    for name, plan in planes.items():
        h = hojas[name]
        ctx.set_rows(name, {h.rows[it.i][0]: HEADER_ROWS + 1 + k for k, it in enumerate(plan) if not it.clone})

    # ---- 3) Overview ----
    ov_num = _numero_hoja(man, 'Overview')
    ov_xml = base.read(f'xl/worksheets/sheet{ov_num}.xml')
    d_part = next((p for p in man['owned'][str(ov_num)] if p.endswith('drawing1.xml')), None)
    v_part = next((p for p in man['owned'][str(ov_num)] if p.endswith('vmlDrawing1.vml')), None)
    ov_xml, drawing, vml, ctx.ov_map = editar_overview(
        ov_xml, base.read(d_part).decode('utf8') if d_part else None,
        base.read(v_part).decode('utf8', 'ignore') if v_part else None, datos)
    modificadas = {}
    if d_part: modificadas[d_part] = drawing.encode('utf8') if isinstance(drawing, str) else drawing
    if v_part: modificadas[v_part] = vml.encode('utf8') if isinstance(vml, str) else vml

    resolve = ctx.resolver()
    if catalogo is None and 'SAR EN' in hojas and any(item.extra for item in planes['SAR EN']):
        fcc = hojas.get('SAR FCC-ISED') or Hoja(os.path.join(dirp, ARCHIVOS['SAR FCC-ISED']))
        aplicar_formulas_extras(hojas['SAR EN'], planes['SAR EN'], fcc, ctx.rowmap['SAR EN'])
    if 'SAR EN' in hojas and catalogo is None:
        modificadas['xl/styles.xml'] = combinar_mode(hojas['SAR EN'], planes['SAR EN'], ctx,
                                                      base.read('xl/styles.xml'))
    ctx.inline = _hacer_inline(hojas, resolve, ctx.column_aliases, ctx.cell_anchors)
    ctx.blank = lambda sh: (HEADER_ROWS + len(planes[sh]) + 3) if sh in planes else None
    resumen = {'hojas': orden, 'filas': {}, 'sin_resolver': ctx.unresolved}

    # ---- 4) escribir el paquete ----
    nums = {n: _numero_hoja(man, n) for n in orden}
    partes_hoja = {n: [] for n in orden}
    for n in orden:
        partes_hoja[n] = man['owned'][str(nums[n])]
    escritas = set()
    filtros = {}
    with zipfile.ZipFile(salida, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as zo:
        previstas = {p for p in man['global_parts'] if p not in ('xl/workbook.xml', 'xl/_rels/workbook.xml.rels')}
        previstas |= {'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'docProps/app.xml'}
        for n in orden:
            previstas.add(f'xl/worksheets/sheet{nums[n]}.xml')
            previstas |= set(partes_hoja[n])
        ov = man['overrides']
        items = ''.join(f'<Default Extension="{e}" ContentType="{c}"/>' for e, c in man['defaults'].items())
        items += ''.join(f'<Override PartName="{p}" ContentType="{c}"/>' for p, c in ov.items()
                         if p.lstrip('/') in previstas)
        zo.writestr('[Content_Types].xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + items + '</Types>')
        for p in man['global_parts']:
            if p in ('xl/workbook.xml', 'xl/_rels/workbook.xml.rels'):
                continue
            content = modificadas.get(p, base.read(p))
            if p == 'xl/vbaProject.bin':
                from selector_hojas import sin_selector_automatico
                content = sin_selector_automatico(content)
            zo.writestr(p, content); escritas.add(p)
        for n in orden:
            num = nums[n]
            sp = f'xl/worksheets/sheet{num}.xml'
            if n in hojas:
                with zo.open(sp, 'w', force_zip64=True) as fo:
                    last_tail = ''
                    for trozo in iter_hoja(hojas[n], planes[n], ctx, resolve):
                        fo.write(trozo.encode('utf8'))
                        last_tail = trozo
                m = re.search(r'<autoFilter ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', last_tail)
                if m:
                    filtros[n] = f'${m.group(1)}${m.group(2)}:${m.group(3)}${m.group(4)}'
                resumen['filas'][n] = len(planes[n])
            else:
                data = modificadas.get(sp, ov_xml if n == 'Overview' else base.read(sp))
                zo.writestr(sp, data)
                if n == 'Test Campaign':
                    filtros[n] = '$A$1:$BP$1'
            escritas.add(sp)
            for p in partes_hoja[n]:
                if p in escritas:
                    continue
                zo.writestr(p, modificadas.get(p) or base.read(p)); escritas.add(p)

        # workbook.xml
        wb = base.read('xl/workbook.xml').decode('utf8')
        hojas_xml = ''.join(
            f'<sheet name="{escape(n)}" sheetId="{_sheet_id(wb, n)}" r:id="rId{nums[n]}"/>' for n in orden)
        wb = re.sub(r'<sheets>.*?</sheets>', f'<sheets>{hojas_xml}</sheets>', wb, flags=re.S)
        dn = ''.join(f'<definedName name="_xlnm._FilterDatabase" localSheetId="{i}" hidden="1">'
                     f"'{escape(n)}'!{filtros[n]}</definedName>" for i, n in enumerate(orden) if n in filtros)
        wb = re.sub(r'<definedNames>.*?</definedNames>', f'<definedNames>{dn}</definedNames>' if dn else '', wb, flags=re.S)
        wb = re.sub(r'<mc:AlternateContent.*?</mc:AlternateContent>', '', wb, flags=re.S)
        wb = re.sub(r'<xr:revisionPtr[^>]*/>', '', wb)
        # Recalcular las cachés al abrir, manteniendo después el cálculo
        # automático de dependencias. forceFullCalc=1 repetía todo el libro
        # en cada entrada, incluidas decenas de miles de llamadas VBA ajenas.
        calc = '<calcPr calcId="0" calcMode="auto" fullCalcOnLoad="1" forceFullCalc="0" calcOnSave="1"/>'
        if re.search(r'<calcPr\b', wb):
            wb = re.sub(r'<calcPr\b[^>]*/>', calc, wb)
        else:
            wb = wb.replace('</workbook>', calc + '</workbook>')
        zo.writestr('xl/workbook.xml', wb)

        rels = base.read('xl/_rels/workbook.xml.rels').decode('utf8')
        keep = []
        for rel in re.findall(r'<Relationship [^>]*/>', rels):
            tg = re.search(r'Target="([^"]*)"', rel).group(1)
            ty = rel.split('Type="')[1].split('"')[0].split('/')[-1]
            if ty == 'calcChain':
                continue
            mm = re.match(r'worksheets/sheet(\d+)\.xml', tg)
            if mm and int(mm.group(1)) not in nums.values():
                continue
            keep.append(rel)
        zo.writestr('xl/_rels/workbook.xml.rels',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    + ''.join(keep) + '</Relationships>')

        # docProps/app.xml
        titulos = ''.join(f'<vt:lpstr>{escape(n)}</vt:lpstr>' for n in orden)
        zo.writestr('docProps/app.xml',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
                    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                    '<Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>'
                    f'<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Hojas de cálculo</vt:lpstr></vt:variant>'
                    f'<vt:variant><vt:i4>{len(orden)}</vt:i4></vt:variant></vt:vector></HeadingPairs>'
                    f'<TitlesOfParts><vt:vector size="{len(orden)}" baseType="lpstr">{titulos}</vt:vector></TitlesOfParts>'
                    '<Company>AT4WIRELESS</Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>'
                    '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>')
        escritas.add('docProps/app.xml')

    resumen['sin_resolver'] = dict(ctx.unresolved)
    resumen['valores_por_defecto'] = dict(ctx.defaults)
    resumen['ejemplos'] = {f'{a}:{b}': v for (a, b), v in ctx.examples.items()}
    resumen['sin_resolver_cols'] = {f'{a}:{b}': n for (a, b), n in sorted(ctx.unres_cols.items(), key=lambda x: -x[1])}
    resumen['referencias_rotas_plantilla'] = dict(ctx.broken)
    resumen['avisos'] = []
    if catalogo is not None:
        resumen['base_datos'] = dict(archivo=catalogo.path.name, sha256=catalogo.sha256,
                                     registros_seleccionados=len(db_records))
        resumen['avisos'].extend(list(dict.fromkeys(db_warnings)))
    unknown_certs = {}
    for name in conds:
        count = sum(hojas[name].kv(it.i).get('B') in ('?', '#REF!') for it in planes[name])
        if count:
            unknown_certs[name] = count
    if unknown_certs:
        resumen['avisos'].append('Cert. original sin región definida (? o #REF!): ' +
                                ', '.join(f'{name} ({count})' for name, count in unknown_certs.items()) +
                                '. Se conserva el dato de origen; no se ha asignado una región nueva.')
    if ctx.unresolved:
        resumen['avisos'].append('Hay fórmulas de la plantilla sin enlace disponible; se han dejado vacías: ' +
                                ', '.join(f'{n} ({count})' for n, count in ctx.unresolved.items()) +
                                '. Revisa las referencias de origen antes de usar los resultados.')
    if ctx.broken:
        resumen['avisos'].append('La plantilla contiene fórmulas con #REF!: ' +
                                ', '.join(f'{n} ({count})' for n, count in ctx.broken.items()) +
                                '. Revisa estas fórmulas en Excel antes de usar los resultados.')
    if not conducida:
        resumen['avisos'].append('Ensayos conducidos no previstos: se incluyen las pestañas de tecnologías como plantilla, sin añadir medidas.')
    for sar_name in sar_names:
        if not resumen['filas'].get(sar_name):
            resumen['avisos'].append(f'No hay filas compatibles en {sar_name}; revisa tecnología, región y exposición.')
    base.close()
    log(f'Generado: {salida}')
    return resumen


def _sheet_id(wb, nombre):
    m = re.search(r'<sheet name="%s" sheetId="(\d+)"' % re.escape(escape(nombre)), wb)
    return m.group(1) if m else '99'


def _hacer_inline(hojas, resolve, column_aliases=None, cell_anchors=None):
    """Contenido de una celda maestra (para sustituir referencias a filas que no están en la selección)."""
    memo = {}

    def inline(sheet, col, old):
        key = (sheet, col, old)
        if key in memo:
            return memo[key]
        memo[key] = None
        h = hojas.get(sheet)
        if h is None or old not in h.by_old:
            return None
        r_old, tid, consts, aid, kv = h.rows[h.by_old[old]]
        k, objetivo = 0, col2n(col)
        for ci, s, kind, payload in h.templates[tid]:
            val = None
            if kind in (1, 2, 9, 10):
                val = h.cpool[consts[k]][1]; k += 1
            if ci == objetivo:
                if kind == 3:
                    pattern = remap_cells(h.patterns[payload], h.name, r_old, cell_anchors or {})
                    pattern = remap_columns(pattern, h.name, column_aliases or {})
                    txt = expand(pattern, r_old, resolve, h.name, None, inline, None)
                    # solo se sustituye si la fórmula es autocontenida (sin referencias a celdas de la propia hoja)
                    if txt is not None and any(m.group(1) is None
                                               for p in _STR.split(txt)[::2] for m in _REF.finditer(p)):
                        txt = None
                    memo[key] = txt
                elif kind == 1:
                    memo[key] = val
                elif kind == 2:
                    memo[key] = '"%s"' % val.replace('"', '""')
                return memo[key]
        return None
    return inline
