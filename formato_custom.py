"""Hoja nativa de custom y enlaces a los procedimientos SAR originales."""
from collections import defaultdict
from copy import deepcopy
from pathlib import Path
from types import SimpleNamespace
import os,re,tempfile,zipfile
from lxml import etree as E
from customs import M,R,P,C,NS,es_custom,leer_customs,_xml,_value,_strings,_cell,_write_zip,_props,_put_formula
from sarlib import _REF,_STR,_sheetname,col2n,n2col
from tecnologias_originales import EstilosOriginales,_inline,copiar_relacionados,_norm


def _set(row,col,value,formula=False):
    ref=col+row.get('r');node=next((c for c in row if re.sub(r'\d+$','',c.get('r',''))==col),None)
    if node is None:node=E.SubElement(row,'{'+M+'}c',r=ref)
    for child in list(node):node.remove(child)
    node.attrib.pop('t',None)
    if formula:E.SubElement(node,'{'+M+'}f').text=str(value)
    elif value is not None:
        replacement=_cell(ref,value)
        if replacement.get('t'):node.set('t',replacement.get('t'))
        node.extend(list(replacement))


def _ref_formula(text, old, new, first, last, name, overview=None):
    """Conservar funciones; reubicar fila, rangos y referencias al proyecto."""
    def one(m):
        sheet=_sheetname(m[1]);r=int(m[5]);end=int(m[9]) if m[7] else None
        def position(n):
            if n==2:return 1
            if n==old:return new
            if n<=27:return first
            if n==28:return first+(last-first)//2
            return last
        prefix=m[1] or ''
        if sheet=='Overview':
            at=overview(r) if overview else r
            result=prefix+m[2]+m[3]+m[4]+str(at)
            if m[7]:result+=':'+m[6]+m[7]+m[8]+str(overview(end) if overview else end)
            return result
        if sheet and sheet not in ('Conducted BT-Custom',name):return m[0]
        if m[7]:
            # Los rangos de ensayo se extienden a todas las filas de esta banda.
            a,b=(first,last) if r>=3 and end>=3 else (position(r),position(end))
            return ("'"+name.replace("'","''")+"'!" if sheet else '')+m[2]+m[3]+m[4]+str(a)+':'+m[6]+m[7]+m[8]+str(b)
        return ("'"+name.replace("'","''")+"'!" if sheet else '')+m[2]+m[3]+m[4]+str(position(r))
    pieces=_STR.split(text or '')
    for i in range(0,len(pieces),2):pieces[i]=_REF.sub(one,re.sub(r'\[\d+\]','',pieces[i]))
    return ''.join(pieces)


def _template(path):
    with zipfile.ZipFile(path) as z:
        root=E.fromstring(z.read('xl/worksheets/sheet1.xml'))
        from tecnologias_originales import _strings as source_strings
        strings=source_strings(z);shared={};rows={}
        for row in root.findall('s:sheetData/s:row',NS):
            _inline(row,strings,shared);rows[int(row.get('r'))]=row
        return root,rows,z.read('xl/styles.xml')


def _render(template,rows,items,name,styles,overview):
    root=deepcopy(template);data=root.find('s:sheetData',NS);data.clear()
    offsets=styles
    header=deepcopy(rows[2]);header.set('r','1')
    for c in header:c.set('r',re.sub(r'\d+$','',c.get('r'))+'1')
    data.append(header)
    by_band={}
    for item in items:by_band.setdefault(item.band,{}).setdefault(item.params.get('mode'),[]).append(item)
    groups=[(band,[r for records in modes.values() for r in records]) for band,modes in by_band.items()]
    links=[];ranges=[];placements=[];band_rows={};cursor=2
    generic={'G':'BU','J':'BS','K':'BV','N':'BZ','R':'BW','S':'BX','T':'BY','AG':'CD','BD':'CE','BE':'CF','BF':'CE','BG':'CG','BH':'CH','BL':'CI'}
    for band,records in groups:
        first=cursor;last=cursor+len(records)-1;ranges.append((first,last))
        for i,record in enumerate(records):
            proto=27 if i==0 else 29 if i==len(records)-1 else 28
            row=deepcopy(rows[proto]);row.set('r',str(cursor));row.attrib.pop('spans',None)
            for cell in row:
                col=re.sub(r'\d+$','',cell.get('r'));cell.set('r',col+str(cursor))
                f=cell.find('s:f',NS)
                if f is not None and f.text:
                    f.text=_ref_formula(f.text,proto,cursor,first,last,name,overview)
                    cell.attrib.pop('t',None)
                    for v in cell.findall('s:v',NS):cell.remove(v)
                elif cell.get('t')=='e':
                    for child in list(cell):cell.remove(child)
                    cell.attrib.pop('t',None)
            for left,right in generic.items():
                # Son los enlaces de la fila original 3, con la fila adaptada.
                _set(row,left,right+str(cursor),formula=True)
            values={'BS':name,'BT':record.params.get('cert'),'BV':record.band,
                    'BW':record.params.get('mode'),'BX':record.channel,'BY':record.frequency,
                    'BZ':record.params.get('modulation'),'M':record.params.get('bw'),
                    'CA':None,'CB':None,'CC':record.params.get('duty'),'CJ':record.notes or None}
            if record.params.get('module_port') is not None:values['BU']=record.params['module_port']
            for col,value in values.items():_set(row,col,value)
            source=rows[27].find("s:c[@r='CE27']/s:f",NS)
            if source is not None:_set(row,'CE',_ref_formula(source.text,27,cursor,first,last,name,overview),formula=True)
            row[:]=sorted(row,key=lambda c:col2n(re.sub(r'\d+$','',c.get('r'))))
            data.append(row);links.append((record,cursor));placements.append((proto,cursor,first,last));cursor+=1
        band_rows[band] = (first,last,[(r,n) for r,n in links if r.band==band])
    last=cursor-1
    # Los auxiliares siguen las fórmulas Low/Mid/High del original, pero
    # toman las entradas reales de cada modo, aunque haya 1, 2 o más de 3 canales.
    # Se conservan fuera del área de entrada, en filas ocultas.
    cursor=last+3;band_info={}
    helpercols=('CM','CN','CO','CP','CQ','CR','CS','CT','CU','CV','CW','CX','CY','CZ','DA')
    def helper(number,proto,columns):
        row=E.SubElement(data,'{'+M+'}row',r=str(number),hidden='1')
        for col in columns:
            cell=next((c for c in rows[proto] if c.get('r')==col+str(proto)),None)
            if cell is not None:
                cell=deepcopy(cell);cell.set('r',col+str(number));row.append(cell)
        return row
    for band,(first,end,entries) in band_rows.items():
        for row in data:
            if first<=int(row.get('r'))<=end:
                for col in helpercols:
                    if col not in ('CN','CO','CP','CQ'):_set(row,col,None)
        modes={}
        for r,n in entries:modes.setdefault(r.params.get('mode'),[]).append((r,n))
        input_start=cursor;default_samples=None
        for records in modes.values():
            ordered=sorted(records,key=lambda item:(item[0].frequency,item[0].channel))
            samples=[ordered[0][1],ordered[len(ordered)//2][1],ordered[-1][1]]
            if default_samples is None:default_samples=samples
            mode_first=min(n for _,n in records);mode_last=max(n for _,n in records)
            for role,sample in enumerate(samples):
                proto=27+role;row=helper(cursor,proto,('CM','CN','CO','CP','CQ'))
                for col in ('CM','CN','CO','CP','CQ'):
                    source=next(c for c in rows[proto] if c.get('r')==col+str(proto))
                    f=source.find('s:f',NS)
                    if f is not None:
                        formula=_ref_formula(f.text,proto,sample,mode_first,mode_last,name,overview)
                        if role==1 and len(records)>3 and col in ('CN','CO','CP','CQ'):
                            # El original usa tres canales. Con más entradas,
                            # el punto central debe incluir el máximo real de
                            # todas ellas, sin perder un pico en el 4.º/5.º canal.
                            origin=next(c for c in rows[27] if c.get('r')=='CS27').findtext('s:f',namespaces=NS)
                            formula=_ref_formula(origin,27,sample,mode_first,mode_last,name,overview)
                            formula=formula.replace('"MaxModeLow"','"Max"').replace('CM'+str(mode_first),'CL'+str(mode_first))
                            formula=re.sub(r',2,FALSE\)$',','+str({'CN':3,'CO':4,'CP':5,'CQ':6}[col])+',FALSE)',formula)
                        _set(row,col,formula,formula=True)
                cursor+=1
        input_end=cursor-1;cursor+=1;summary_start=cursor
        for role in range(3):
            proto=27+role;row=helper(cursor,proto,('CN','CO','CP','CQ','CR','CS','CT','CU','CV','CW','CX','CY','CZ','DA'))
            for col in ('CN','CO','CP','CQ'):
                f=next(c for c in rows[proto] if c.get('r')==col+str(proto)).find('s:f',NS)
                _set(row,col,_ref_formula(f.text,proto,default_samples[role],first,end,name,overview),formula=True)
            for col in ('CR','CS','CT','CU','CV','CX','CY','CZ','DA'):
                f=next(c for c in rows[proto] if c.get('r')==col+str(proto)).find('s:f',NS)
                start,finish=(input_start,input_end) if col in ('CS','CT','CU','CV') else (summary_start,summary_start+2)
                _set(row,col,_ref_formula(f.text,proto,cursor,start,finish,name,overview),formula=True)
            _set(row,'CW',role+1);cursor+=1
        band_info[band]={'summary':list(range(summary_start,summary_start+3)),
                         'samples':default_samples,'first':first,'last':end}
        cursor+=1
    for row in data:
        if row.get('s') is not None:row.set('s',str(int(row.get('s'))+offsets['cellXfs']))
        for cell in row:
            if cell.get('s') is not None:cell.set('s',str(int(cell.get('s'))+offsets['cellXfs']))
    for col in root.findall('s:cols/s:col',NS):
        if col.get('style') is not None:col.set('style',str(int(col.get('style'))+offsets['cellXfs']))
    pr=root.find('s:sheetPr',NS)
    if pr is not None:pr.attrib.pop('codeName',None)
    dim=root.find('s:dimension',NS)
    if dim is not None:dim.set('ref',f'A1:DR{cursor-2}')
    filt=root.find('s:autoFilter',NS)
    if filt is not None:
        filt.set('ref',f'BS1:CK{last}')
        for child in list(filt):filt.remove(child)
    views=root.find('s:sheetViews',NS)
    if views is not None:
        views.clear();view=E.SubElement(views,'{'+M+'}sheetView',workbookViewId='0',topLeftCell='BS1')
        E.SubElement(view,'{'+M+'}pane',ySplit='1',topLeftCell='BS2',activePane='bottomLeft',state='frozen')
        E.SubElement(view,'{'+M+'}selection',pane='bottomLeft',activeCell='BS2',sqref='BS2')
    # Conservar reglas del mismo bloque original y reubicar sus intervalos.
    for node in list(root.findall('s:conditionalFormatting',NS))+list(root.findall('s:dataValidations',NS)):
        root.remove(node)
    def areas(refs, source_row, first, last):
        result=[]
        for ref in (refs or '').split():
            match=re.fullmatch(r'\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?',ref)
            if match and int(match[2])<=source_row<=int(match[4] or match[2]):
                result.append(f'{match[1]}{first}:{match[3] or match[1]}{last}')
        return ' '.join(result)
    at=next((i for i,n in enumerate(root) if E.QName(n).localname in ('pageMargins','pageSetup','headerFooter','legacyDrawing')),len(root))
    priority=0
    for proto,number,first,end in placements:
        for original in template.findall('s:conditionalFormatting',NS):
            refs=areas(original.get('sqref'),proto,number,number)
            if not refs:continue
            node=deepcopy(original);node.set('sqref',refs)
            for rule in node.findall('s:cfRule',NS):
                priority+=1;rule.set('priority',str(priority))
                if rule.get('dxfId') is not None:rule.set('dxfId',str(int(rule.get('dxfId'))+offsets['dxfs']))
                for formula in rule.findall('s:formula',NS):
                    formula.text=_ref_formula(formula.text,proto,number,first,end,name,overview)
            root.insert(at,node);at+=1
    validations=template.find('s:dataValidations',NS)
    if validations is not None:
        node=E.Element('{'+M+'}dataValidations',**dict(validations.attrib))
        for first,end in ranges:
            for original in validations:
                refs=areas(original.get('sqref'),27,first,end)
                if not refs:continue
                copied=deepcopy(original);copied.set('sqref',refs)
                for formula in copied:
                    formula.text=_ref_formula(formula.text,27,first,first,end,name,overview)
                node.append(copied)
        if len(node):node.set('count',str(len(node)));root.insert(at,node)
    # Los estilos, reglas, comentarios, protección y configuración de página se conservan.
    return root,links,band_info


def aplicar(path,datos,catalogo,resumen,plantilla,overview=None,log=None):
    selected=[r for r in catalogo.seleccionar(datos) if es_custom(r.tech)]
    if not selected:return []
    reference=Path(plantilla)/'custom_original.xlsx'
    template,source_rows,source_styles=_template(reference)
    definitions=leer_customs(catalogo.path);groups=defaultdict(list)
    for record in selected:groups[record.tech].append(record)
    path=Path(path);public=[];powers={};summaries={}
    with tempfile.TemporaryDirectory(prefix='custom_nativo_') as folder:
        candidate=Path(folder)/'libro.xlsm'
        with zipfile.ZipFile(path) as z:
            wb=E.fromstring(z.read('xl/workbook.xml'));sheets=wb.find('s:sheets',NS)
            rels=E.fromstring(z.read('xl/_rels/workbook.xml.rels'));ct=E.fromstring(z.read('[Content_Types].xml'))
            styles=EstilosOriginales(z.read('xl/styles.xml'));offsets=styles.incorporar(source_styles)
            number=max(int(re.search(r'sheet(\d+)\.xml$',n)[1]) for n in z.namelist() if re.fullmatch(r'xl/worksheets/sheet\d+\.xml',n))
            sheet_id=max(int(n.get('sheetId')) for n in sheets);rid=max(int(r.get('Id')[3:]) for r in rels if re.fullmatch(r'rId\d+',r.get('Id','')))
            changes={};added={};names={s.get('name').casefold() for s in sheets}
            for slot,items in groups.items():
                name=definitions[slot]['nombre']
                if name.casefold() in names:raise ValueError('Nombre de hoja custom duplicado: '+name)
                names.add(name.casefold());public.append(name)
                if log:log(f'Creando la hoja {name} con el formato original…')
                root,links,band_info=_render(template,source_rows,items,name,offsets,overview)
                number+=1;sheet_id+=1;rid+=1;part=f'xl/worksheets/sheet{number}.xml';added[part]=_xml(root)
                E.SubElement(sheets,'{'+M+'}sheet',name=name,sheetId=str(sheet_id),**{'{'+R+'}id':f'rId{rid}'})
                E.SubElement(rels,'{'+P+'}Relationship',Id=f'rId{rid}',Type=R+'/worksheet',Target=part.removeprefix('xl/'))
                E.SubElement(ct,'{'+C+'}Override',PartName='/'+part,ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
                mapping={2:1,3:2,27:2,28:2+(len(items)-1)//2,29:1+len(items)}
                plan=SimpleNamespace(familia='CustomVista'+slot,archivo=reference,parte='xl/worksheets/sheet1.xml',offset=0,mapped=lambda n,role='single',mapping=mapping:mapping.get(n))
                copiar_relacionados(plan,part,changes,added,ct)
                powers[slot]=[(r,"'"+name.replace("'","''")+f"'!$CD${n}") for r,n in links]
                summaries[slot]=(name,band_info)
                resumen.setdefault('filas',{})[name]=len(items)
            targets={r.get('Id'):r.get('Target').lstrip('/') if r.get('Target').startswith('/') else 'xl/'+r.get('Target') for r in rels}
            strings=_strings(z);hidden=[];labels={slot:definitions[slot]['nombre'] for slot in groups};found=set()
            combined=('Conducted ' if datos['conducida'] else '')+'BT-Custom'
            rf=resumen.get('apoyo_rf',{}).get(combined)
            for sheet in sheets:
                name=sheet.get('name');part=targets[sheet.get('{'+R+'}id')]
                if name not in (combined,rf,'SAR EN','SAR FCC-ISED'):continue
                root=E.fromstring(z.read(part));dirty=False
                for row in root.findall('s:sheetData/s:row',NS):
                    cells={re.sub(r'\d+$','',c.get('r')):c for c in row}
                    values={c:_value(node,strings) for c,node in cells.items()}
                    if name.startswith('SAR '):
                        slot=values.get('BT')
                        if slot in labels:
                            public_name,info=summaries[slot]
                            band=str(values.get('BU'))
                            if band not in info:raise ValueError('Falta el resumen de la banda custom '+band)
                            group=info[band]
                            auxiliary=resumen.get('auxiliares_originales_por_familia',{}).get('Conducted BT-Custom')
                            def reference(match):
                                source=_sheetname(match[1])
                                if source not in (auxiliary,combined,rf):return match[0]
                                old=int(match[5]);role=(old-3)%3;column=match[3]
                                if col2n(column)>=col2n('CY'):
                                    dest=n2col(col2n(column)-1);number=group['summary'][role]
                                else:
                                    aliases={'B':'BT','G':'BU','J':'BS','K':'BV','M':'M','N':'BZ','S':'BW','T':'BX','U':'BY','AH':'CD',
                                             'BT':'BS','BU':'BT','BV':'BU','BW':'BV','BX':'BW','BY':'BX','BZ':'BY','CA':'BZ','CB':'CA','CC':'CB','CD':'CC','CE':'CD'}
                                    if column not in aliases:return match[0]
                                    dest=aliases[column];number=group['samples'][role]
                                prefix="'"+public_name.replace("'","''")+"'!"
                                if match[7]:
                                    last_role=(int(match[9])-3)%3
                                    end=group['summary'][last_role] if col2n(column)>=col2n('CY') else group['samples'][last_role]
                                    return prefix+match[2]+dest+match[4]+str(number)+':'+match[6]+dest+match[8]+str(end)
                                return prefix+match[2]+dest+match[4]+str(number)
                            for cell in row:
                                f=cell.find('s:f',NS)
                                if f is None or not f.text:continue
                                pieces=_STR.split(f.text)
                                for j in range(0,len(pieces),2):pieces[j]=_REF.sub(reference,pieces[j])
                                f.text=''.join(pieces)
                                for v in cell.findall('s:v',NS):cell.remove(v)
                            _set(row,'BT',labels[slot]);_set(row,'J',labels[slot]);dirty=True
                        continue
                    slot=values.get('J') if es_custom(values.get('J')) else values.get('BT')
                    if slot not in powers:continue
                    choices=[(r,link) for r,link in powers[slot] if _norm(r.band)==_norm(values.get('K'))
                        and _norm(r.channel)==_norm(values.get('T')) and _norm(r.frequency)==_norm(values.get('U'))
                        and ('bw' not in r.params or _norm(r.params['bw'])==_norm(values.get('M')))
                        and ('modulation' not in r.params or _norm(r.params['modulation'])==_norm(values.get('N')))]
                    if not choices:continue
                    record,link=max(choices,key=lambda p:(p[0].params.get('mode')==values.get('S'),p[0].params.get('cert')==values.get('B')))
                    for col in ('AH','CB'):_put_formula(row,col,f'IF({link}="","",{link})')
                    if name==combined:row.set('hidden','1')
                    found.add(slot);dirty=True
                if dirty:changes[part]=_xml(root)
                if name==combined and 'BT' not in datos['tecnologias']:
                    sheet.set('state','veryHidden');hidden.append(name)
            if set(groups)-found:raise ValueError('No se pudieron enlazar las potencias de: '+', '.join(set(groups)-found))
            changes.update({'xl/workbook.xml':_xml(wb),'xl/_rels/workbook.xml.rels':_xml(rels),'[Content_Types].xml':_xml(ct),'xl/styles.xml':styles.xml()})
            props=_props(z,sheets)
            if props is not None:changes['docProps/app.xml']=props
            _write_zip(z,candidate,changes,added)
        os.replace(candidate,path)
    resumen['hojas']=[n for n in resumen['hojas'] if n not in hidden]+public
    resumen['customs']=public
    return public
