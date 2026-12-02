"""Separar el apoyo RF oculto de las tablas visibles que empiezan en fila 1."""
from copy import deepcopy
import re
import io
from lxml import etree as E
from sarlib import _REF, _STR, _sheetname, _fmt_sheet

M='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS={'s':M}


def renombrar_referencias(text, nombres):
    if not text or not nombres:
        return text
    def ref(m):
        nombre=_sheetname(m[1])
        return _fmt_sheet(nombres[nombre])+m[0][len(m[1]):] if nombre in nombres else m[0]
    parts=_STR.split(text)
    for i in range(0,len(parts),2):parts[i]=_REF.sub(ref,parts[i])
    return ''.join(parts)


def actualizar_xml(xml, nombres):
    if not nombres:
        return xml
    root=E.fromstring(xml);changed=False
    for node in root.iter():
        if E.QName(node).localname in ('f','formula','formula1','formula2','definedName') and node.text:
            new=renombrar_referencias(node.text,nombres)
            if new!=node.text:node.text=new;changed=True
    return E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True) if changed else xml


def construir_apoyo(plan, limpiar=None, log=None):
    """Mismos enlaces y desempates; normaliza cada fila visible una sola vez."""
    from tecnologias_originales import _filas, _value, _norm, _col
    from sarlib import col2n
    fields=('G','I','L','M','N','Q','R','S')
    visible={}
    for old,new,raw in _filas(plan):
        if old<=2:continue
        parsed=E.fromstring(raw)
        cells={_col(c):c for c in parsed}
        visible[new]=tuple(_norm(_value(cells.get(c),[])) for c in fields)
    by_record={}
    for index,positions in plan.view_rows.items():
        record=plan.registros[index].record
        key=record.tech,_norm(record.band),_norm(record.channel),_norm(record.frequency)
        by_record.setdefault(key,[]).extend(n for n in positions if n in visible)
    exact_indexes={}
    targets={}
    low,high=col2n('AC'),col2n('BD')
    def enlazar(row):
        cells={_col(c):c for c in row}
        values={c:_value(cells.get(c),[]) for c in ('J','K','T','U','X')}
        tech=values['J']
        if tech=='Cat M1':tech='LTE CAT M1'
        if tech in ('GPRS','EGPRS') and values['X'] is not None:tech+=f" {int(values['X'])}TX"
        key=tech,_norm(values['K']),_norm(values['T']),_norm(values['U'])
        choices=by_record.get(key,[])
        if not choices:
            return
        raw=tuple(_value(cells.get(c),[]) for c in fields)
        mask=tuple(i for i,v in enumerate(raw) if v is not None)
        wanted=tuple(_norm(raw[i]) for i in mask)
        cachekey=key,mask,wanted
        if cachekey not in targets:
            indexkey=key,mask
            if indexkey not in exact_indexes:
                index={}
                for number in choices:
                    signature=tuple(visible[number][i] for i in mask)
                    index.setdefault(signature,number)  # primer máximo, como max(...)
                exact_indexes[indexkey]=index
            target=exact_indexes[indexkey].get(wanted)
            if target is None:
                target=max(choices,key=lambda n:sum(visible[n][i]==value for i,value in zip(mask,wanted)))
            targets[cachekey]=target
        target=targets[cachekey]
        for cell in row:
            column=_col(cell)
            if not low<=col2n(column)<=high or cell.find('s:f',NS) is not None:continue
            ref=_fmt_sheet(plan.nombre)+column+str(target)
            for child in list(cell):cell.remove(child)
            cell.attrib.pop('t',None)
            E.SubElement(cell,'{'+M+'}f').text=f'IF({ref}="","",{ref})'
    marker = re.search(rb'<(?:[A-Za-z0-9_]+:)?sheetData\b[^>]*>', plan.backend)
    close = plan.backend.rfind(b'</sheetData>')
    if marker is None or close < marker.end():
        raise ValueError('No se encontró la tabla RF de apoyo.')
    meta = E.fromstring(plan.backend[:marker.start()] + marker.group()[:-1] + b'/>' + plan.backend[close+12:])
    if limpiar is not None:
        meta = limpiar(meta)
    blank = E.tostring(meta, encoding='UTF-8', xml_declaration=True, standalone=True)
    empty = re.search(rb'<sheetData\b[^>]*/>', blank)
    before, after = blank[:empty.start()], blank[empty.end():]
    output = io.BytesIO()
    output.write(before + empty.group()[:-2] + b'>')
    nsmap = meta.nsmap
    first = True
    with io.BytesIO(plan.backend) as source:
        for _, row in E.iterparse(source, tag='{'+M+'}row'):
            if first:
                output.write((row.getparent().text or '').encode())
                first = False
            number = int(row.get('r'))
            if log and number % 5000 == 0:
                log(f'{plan.nombre}: {number} filas enlazadas…')
            if number > 2:
                enlazar(row)
            if limpiar is not None:
                row = limpiar(row)
            raw = E.tostring(row, with_tail=True)
            end = raw.index(b'>')
            head = raw[:end]
            for prefix, uri in nsmap.items():
                declaration = (' xmlns' + (':'+prefix if prefix else '') + '="'+uri+'"').encode()
                head = head.replace(declaration, b'')
            output.write(head + raw[end:])
            row.clear()
            while row.getprevious() is not None:
                del row.getparent()[0]
    output.write(b'</sheetData>' + after)
    return output.getvalue()
