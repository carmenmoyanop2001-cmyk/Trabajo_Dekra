"""Customs persistentes; actualiza solo sus hojas XLSX y añade sus vistas al ensayo."""
from copy import deepcopy
import hashlib
import json
import math
import os
from pathlib import Path
import re
import shutil
import tempfile
import zipfile

from lxml import etree as E

M='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P='http://schemas.openxmlformats.org/package/2006/relationships'
C='http://schemas.openxmlformats.org/package/2006/content-types'
NS={'s':M}
CONFIG=Path(__file__).with_name('customs_guardados.json')
RESERVADOS={'overview','tune-up','validations','sar en','sar fcc-ised','test campaign',
 'pretesting-others','2g','3g','2g-3g','lte','lte catm1','lte cat m1','lte nb-iot','5g',
 'wifi','wlan','bt','bt-custom'}
RESERVADOS |= {'conducted '+n for n in tuple(RESERVADOS)}


def es_custom(nombre):
    return bool(re.fullmatch(r'Custom[1-9]\d*', str(nombre), re.I))


def _xml(root):
    return E.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _part(target):
    return target.lstrip('/') if target.startswith('/') else 'xl/'+target


def _strings(z):
    if 'xl/sharedStrings.xml' not in z.namelist():
        return []
    return [''.join(n.itertext()) for n in E.fromstring(z.read('xl/sharedStrings.xml'))]


def _value(cell, strings):
    if cell is None:
        return None
    if cell.get('t')=='inlineStr':
        return ''.join(cell.xpath('.//s:t/text()',namespaces=NS))
    v=cell.findtext('s:v',namespaces=NS)
    if cell.get('t')=='s' and v is not None:
        return strings[int(v)]
    if v is not None and cell.get('t') in (None,'n'):
        try:
            n=float(v)
            return int(n) if n.is_integer() else n
        except ValueError:
            pass
    return v


def _cell(ref, value, style=None):
    c=E.Element('{'+M+'}c',r=ref)
    if style is not None:
        c.set('s',str(style))
    if isinstance(value,(int,float)) and not isinstance(value,bool):
        E.SubElement(c,'{'+M+'}v').text=str(value)
    elif value is not None:
        c.set('t','inlineStr')
        E.SubElement(E.SubElement(c,'{'+M+'}is'),'{'+M+'}t').text=str(value)
    return c


def _put_formula(row, col, formula):
    ref=col+row.get('r')
    c=next((c for c in row if c.get('r')==ref),None)
    if c is None:
        from sarlib import col2n
        c=_cell(ref,None)
        at=next((i for i,n in enumerate(row) if col2n(re.sub(r'\d','',n.get('r','A1')))>col2n(col)),len(row))
        row.insert(at,c)
    for child in list(c):
        c.remove(child)
    c.attrib.pop('t',None)
    E.SubElement(c,'{'+M+'}f').text=formula


def cargar_config(path=None):
    path=Path(path or CONFIG)
    if not path.exists():
        return {'version':1,'customs':[]}
    data=json.loads(path.read_text(encoding='utf-8'))
    if not isinstance(data,dict) or data.get('version')!=1 or not isinstance(data.get('customs'),list):
        raise ValueError('El archivo customs_guardados.json no tiene un formato válido.')
    return data


def guardar_base(base, config, path=None):
    """Recuerda la base elegida sin perder las definiciones de customs."""
    path=Path(path or CONFIG)
    updated=dict(config,base_datos=str(Path(base).resolve()))
    if Path(str(config.get('base_datos') or '')).name != Path(base).name:
        updated.pop('nombre_base',None)
    path.parent.mkdir(parents=True,exist_ok=True)
    fd,stage=tempfile.mkstemp(prefix='.customs_',suffix='.json',dir=path.parent)
    try:
        with os.fdopen(fd,'w',encoding='utf-8') as stream:
            json.dump(updated,stream,ensure_ascii=False,indent=2)
            stream.write('\n');stream.flush();os.fsync(stream.fileno())
        os.replace(stage,path)
    finally:
        Path(stage).unlink(missing_ok=True)
    return updated


def validar(definicion):
    d=dict(definicion)
    for key in ('nombre','banda','modo'):
        d[key]=str(d.get(key) or '').strip()
    name=d['nombre']
    if name and (len(name)>31 or re.search(r'[\[\]:*?/\\\x00-\x1f]',name) or name.startswith("'") or name.endswith("'")):
        raise ValueError('El nombre del custom debe ser un título de hoja Excel válido (máximo 31 caracteres).')
    if name.casefold() in RESERVADOS:
        raise ValueError('Ese nombre está reservado para otra pestaña del programa.')
    if not d['banda'] or not d['modo']:
        raise ValueError('Completa la banda y el modo del custom.')
    regs=d.get('regiones',[])
    if not isinstance(regs,list) or not regs or any(r not in ('EN','FCC','ISED') for r in regs):
        raise ValueError('Selecciona al menos una región: EN, FCC o ISED.')
    d['regiones']=list(dict.fromkeys(regs))
    for key in ('canal','frecuencia'):
        try:
            if isinstance(d.get(key),bool):
                raise ValueError
            number=float(str(d.get(key,'')).strip().replace(',','.'))
        except (ValueError,TypeError):
            raise ValueError('Canal y frecuencia deben ser números.') from None
        if not math.isfinite(number) or number<0 or (key=='frecuencia' and number==0):
            raise ValueError('El canal debe ser positivo o cero y la frecuencia mayor que cero.')
        if key=='canal' and not number.is_integer():
            raise ValueError('El canal debe ser un número entero.')
        d[key]=int(number) if number.is_integer() else number
    return d


def _customs(z):
    strings=_strings(z)
    wb=E.fromstring(z.read('xl/workbook.xml'))
    rels={r.get('Id'):_part(r.get('Target')) for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    result={}
    for sheet in wb.findall('s:sheets/s:sheet',NS):
        slot=sheet.get('name')
        if not es_custom(slot):
            continue
        root=E.fromstring(z.read(rels[sheet.get('{'+R+'}id')]))
        rows=root.findall('s:sheetData/s:row',NS)
        if not rows:
            continue
        headers={re.sub(r'\d','',c.get('r')):str(_value(c,strings) or '').strip() for c in rows[0]}
        cols={v.casefold():k for k,v in headers.items()}
        actual=[]
        for row in rows[1:]:
            values={re.sub(r'\d','',c.get('r')):_value(c,strings) for c in row}
            band=values.get(cols.get('banda'))
            ch=values.get(cols.get('canal'))
            freq=values.get(cols.get('frecuencia (mhz)'))
            if band in (None,'','?') and ch in (None,'',0,'0') and freq in (None,'',0,'0'):
                continue
            name=values.get(cols.get('nombre custom')) or slot
            reg=str(values.get(cols.get('región')) or '')
            actual.append(dict(slot=slot,nombre=str(name),banda=str(band or ''),canal=ch,
                frecuencia=freq,modo=str(values.get(cols.get('mode',cols.get('modo'))) or ''),
                regiones=re.findall(r'(?<![A-Z])(?:EN|FCC|ISED)(?![A-Z])',reg)))
        if actual:
            result[slot]=dict(actual[0],filas=len(actual))
    return result


def leer_customs(path):
    with zipfile.ZipFile(path) as z:
        return _customs(z)


def opciones(catalogo):
    return {slot:d['nombre'] for slot,d in leer_customs(catalogo.path).items() if slot in catalogo.by_tech}


def _props(z, sheets):
    if 'docProps/app.xml' not in z.namelist():
        return None
    root=E.fromstring(z.read('docProps/app.xml'))
    vt='http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
    for el in root:
        if E.QName(el).localname=='TitlesOfParts' and len(el):
            vector=el[0]
            vector[:]=[]
            for sh in sheets:
                E.SubElement(vector,'{'+vt+'}lpstr').text=sh.get('name')
            vector.set('size',str(len(sheets)))
        elif E.QName(el).localname=='HeadingPairs':
            n=el.find('.//{'+vt+'}i4')
            if n is not None:
                n.text=str(len(sheets))
    return _xml(root)


def _write_zip(src, dest, changes, additions=None):
    additions=additions or {}
    with zipfile.ZipFile(dest,'w',zipfile.ZIP_DEFLATED) as out:
        for info in src.infolist():
            if info.filename in changes:
                out.writestr(deepcopy(info),changes[info.filename])
            else:
                with src.open(info) as inp,out.open(deepcopy(info),'w',force_zip64=True) as target:
                    shutil.copyfileobj(inp,target,1024*1024)
        for name,value in additions.items():
            out.writestr(name,value)


def _tabla_custom(root, slot, d):
    rows=root.find('s:sheetData',NS)
    if rows is None:
        rows=E.SubElement(root,'{'+M+'}sheetData')
    oldhead=list(rows)[0] if len(rows) else None
    olddata=list(rows)[1] if len(rows)>1 else None
    hs=oldhead[0].get('s') if oldhead is not None and len(oldhead) else None
    ts=olddata[0].get('s') if olddata is not None and len(olddata) else None
    ns=next((c.get('s') for c in olddata if c.get('r','').startswith('D')),ts) if olddata is not None else ts
    fs=next((c.get('s') for c in olddata if c.get('r','').startswith('E')),ns) if olddata is not None else ns
    rows[:]=[]
    headers=['Región','Tecnología','Banda','Canal','Frecuencia (MHz)','Notas','Mode','Nombre Custom']
    for nr,values in ((1,headers),(2,['; '.join(d['regiones']),slot,d['banda'],d['canal'],d['frecuencia'],None,d['modo'],d['nombre']])):
        row=E.SubElement(rows,'{'+M+'}row',r=str(nr))
        if nr==1:
            row.set('ht','30');row.set('customHeight','1')
        for i,v in enumerate(values):
            row.append(_cell(chr(65+i)+str(nr),v,hs if nr==1 else fs if i==4 else ns if i==3 else ts))
    dim=root.find('s:dimension',NS)
    if dim is not None:
        dim.set('ref','A1:H2')
    filt=root.find('s:autoFilter',NS)
    if filt is not None:
        filt.set('ref','A1:H2')
        for child in list(filt):filt.remove(child)
    for tag in ('mergeCells','conditionalFormatting','dataValidations','tableParts'):
        for node in root.findall('s:'+tag,NS):root.remove(node)
    cols=root.find('s:cols',NS)
    if cols is not None:
        for i,width in ((7,20),(8,28)):
            for old in list(cols):
                if int(old.get('min'))<=i<=int(old.get('max')):
                    break
            else:E.SubElement(cols,'{'+M+'}col',min=str(i),max=str(i),width=str(width),customWidth='1')
    return _xml(root)


def crear_custom(base, definicion, config_path=None, cargar_catalogo=None):
    """Nueva copia de la base + configuración; la base de entrada no se sobrescribe."""
    base=Path(base).resolve();config_path=Path(config_path or CONFIG)
    d=validar(definicion);cfg=cargar_config(config_path)
    with zipfile.ZipFile(base) as z:
        existing=_customs(z)
        for item in existing.values():
            if d['nombre'] and item['nombre'].casefold()==d['nombre'].casefold():
                raise ValueError('Ya existe un custom con ese nombre en esta base de datos.')
        wb=E.fromstring(z.read('xl/workbook.xml'));sheets=wb.find('s:sheets',NS)
        rels=E.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        ct=E.fromstring(z.read('[Content_Types].xml'))
        available=sorted((sh.get('name') for sh in sheets if es_custom(sh.get('name')) and sh.get('name') not in existing),
                         key=lambda name:int(name[6:]))
        if not available:
            raise ValueError('No quedan pestañas Custom libres en esta base. No se sobrescriben los customs ya definidos.')
        slot=available[0]
        if not d['nombre']:d['nombre']=slot
        d['slot']=slot
        for saved in cfg.get('customs',[]):
            if saved['nombre'].casefold()==d['nombre'].casefold():
                keys=('banda','canal','frecuencia','modo','regiones')
                if any(saved.get(k)!=d.get(k) for k in keys):
                    raise ValueError('Ese nombre ya identifica otro custom guardado; elige un nombre distinto.')
        if any(s.get('name').casefold()==d['nombre'].casefold() and s.get('name')!=slot for s in sheets):
            raise ValueError('Ese nombre coincide con otra pestaña de la base de datos.')
        # Un nombre CustomN no debe confundirse con el identificador de otro slot.
        if es_custom(d['nombre']) and d['nombre'].casefold()!=slot.casefold():
            raise ValueError(f'Para ese identificador interno, usa {slot} o un nombre descriptivo.')
        targets={r.get('Id'):_part(r.get('Target')) for r in rels}
        node=next((s for s in sheets if s.get('name')==slot),None)
        added={};changed={}
        part=targets[node.get('{'+R+'}id')]
        changed[part]=_tabla_custom(E.fromstring(z.read(part)),slot,d)
        local=list(sheets).index(node)
        for defined in wb.findall('s:definedNames/s:definedName',NS):
            if defined.get('name')=='_xlnm._FilterDatabase' and defined.get('localSheetId')==str(local):
                defined.text=f"'{slot}'!$A$1:$H$2"
                changed['xl/workbook.xml']=_xml(wb)
        # El nombre raíz se mantiene entre altas sucesivas de la misma base.
        rootname=cfg.get('nombre_base') if cfg.get('base_datos')==str(base) else base.stem
        rootname=re.sub(r'xlsx$','',rootname or base.stem,flags=re.I).rstrip('_. ')
        names=[v['nombre'] for v in existing.values()]+[d['nombre']]
        safe=lambda t: re.sub(r'[<>:"/\\|?*\x00-\x1f]','_',t).strip(' .') or 'Custom'
        stem=(safe(rootname)+'_'+'_'.join(safe(n) for n in names))[:190].rstrip(' .')
        dest=base.with_name(stem+'.xlsx');num=2
        while dest.exists():
            dest=base.with_name(stem+f'_{num}.xlsx');num+=1
        with tempfile.TemporaryDirectory(prefix='custom_',dir=base.parent) as tmp:
            temp=Path(tmp)/'base.xlsx'
            _write_zip(z,temp,changed,added)
            catalogo=cargar_catalogo(temp) if cargar_catalogo else None
            current=list(existing.values())+[d]
            known={x['nombre'].casefold():x for x in cfg.get('customs',[])}
            known.update({x['nombre'].casefold():x for x in current})
            config=dict(version=1,base_datos=str(dest),nombre_base=rootname,customs=list(known.values()))
            config_path.parent.mkdir(parents=True,exist_ok=True)
            fd,stage=tempfile.mkstemp(prefix='.customs_',suffix='.json',dir=config_path.parent)
            try:
                with os.fdopen(fd,'w',encoding='utf-8') as f:
                    json.dump(config,f,ensure_ascii=False,indent=2);f.write('\n');f.flush();os.fsync(f.fileno())
                os.replace(temp,dest)
                try:os.replace(stage,config_path)
                except OSError:
                    dest.unlink();raise
            finally:
                if Path(stage).exists():Path(stage).unlink()
            if catalogo is not None:catalogo.path=dest
    return dict(base_datos=dest,custom=d,config=config,catalogo=catalogo)


def dialogo(master, regiones=(), definicion=None):
    import tkinter as tk
    from tkinter import ttk,messagebox
    class Dialogo(tk.Toplevel):
        def __init__(self):
            super().__init__(master);self.title('Crear custom');self.resultado=None
            self.transient(master);self.resizable(False,False)
            panel=ttk.Frame(self,padding=16);panel.pack(fill='both',expand=True)
            self.vars={}
            for i,(key,label) in enumerate((('nombre','Nombre (opcional)'),('banda','Banda'),('canal','Canal'),('frecuencia','Frecuencia (MHz)'),('modo','Modo'))):
                ttk.Label(panel,text=label+':').grid(row=i,column=0,sticky='w',pady=4)
                v=self.vars[key]=tk.StringVar(value=str((definicion or {}).get(key,'')))
                entry=ttk.Entry(panel,textvariable=v,width=36);entry.grid(row=i,column=1,sticky='ew',pady=4)
                if i==0:entry.focus_set()
            ttk.Label(panel,text='Regiones:').grid(row=5,column=0,sticky='nw',pady=8)
            frame=ttk.Frame(panel);frame.grid(row=5,column=1,sticky='w',pady=8)
            selected=(definicion or {}).get('regiones',regiones)
            self.regs={r:tk.BooleanVar(value=r in selected) for r in ('EN','FCC','ISED')}
            for r,v in self.regs.items():ttk.Checkbutton(frame,text=r,variable=v).pack(side='left',padx=(0,12))
            ttk.Label(panel,text='Se usará el primer CustomN libre y se guardará una copia de la base.',wraplength=430).grid(row=6,column=0,columnspan=2,sticky='w',pady=8)
            buttons=ttk.Frame(panel);buttons.grid(row=7,column=0,columnspan=2,sticky='e')
            ttk.Button(buttons,text='Cancelar',command=self.destroy).pack(side='left',padx=6)
            ttk.Button(buttons,text='Crear custom',command=self.aceptar).pack(side='left')
            self.bind('<Escape>',lambda _:self.destroy());self.protocol('WM_DELETE_WINDOW',self.destroy);self.grab_set()
        def aceptar(self):
            try:self.resultado=validar(dict({k:v.get() for k,v in self.vars.items()},regiones=[r for r,v in self.regs.items() if v.get()]))
            except ValueError as exc:messagebox.showerror('Custom no válido',str(exc),parent=self);return
            self.destroy()
    d=Dialogo();master.wait_window(d);return d.resultado


def _estilos_custom(raw):
    root=E.fromstring(raw)
    fonts=root.find('s:fonts',NS);fills=root.find('s:fills',NS);xfs=root.find('s:cellXfs',NS)
    font=E.SubElement(fonts,'{'+M+'}font')
    E.SubElement(font,'{'+M+'}b');E.SubElement(font,'{'+M+'}sz',val='11')
    E.SubElement(font,'{'+M+'}color',rgb='FFFFFFFF');E.SubElement(font,'{'+M+'}name',val='Calibri')
    font_id=len(fonts)-1;fonts.set('count',str(len(fonts)))
    fill=E.SubElement(fills,'{'+M+'}fill');pattern=E.SubElement(fill,'{'+M+'}patternFill',patternType='solid')
    E.SubElement(pattern,'{'+M+'}fgColor',rgb='FF17365D');E.SubElement(pattern,'{'+M+'}bgColor',indexed='64')
    fill_id=len(fills)-1;fills.set('count',str(len(fills)))
    hs=len(xfs);head=E.SubElement(xfs,'{'+M+'}xf',numFmtId='0',fontId=str(font_id),fillId=str(fill_id),borderId='0',xfId='0',applyFont='1',applyFill='1',applyAlignment='1')
    E.SubElement(head,'{'+M+'}alignment',horizontal='center',vertical='center',wrapText='1')
    ns=len(xfs);E.SubElement(xfs,'{'+M+'}xf',numFmtId='0',fontId='0',fillId='0',borderId='0',xfId='0')
    ps=len(xfs);E.SubElement(xfs,'{'+M+'}xf',numFmtId='2',fontId='0',fillId='0',borderId='0',xfId='0',applyNumberFormat='1')
    xfs.set('count',str(len(xfs)))
    return _xml(root),(hs,ns,ps)


def agregar_pestanas(path, datos, catalogo, resumen):
    """Vistas editables de customs; enlaza sus potencias al apoyo RF existente."""
    records=[r for r in catalogo.seleccionar(datos) if es_custom(r.tech)]
    if not records:
        return []
    definitions=leer_customs(catalogo.path)
    groups={}
    for r in records:groups.setdefault(r.tech,[]).append(r)
    path=Path(path)
    with tempfile.TemporaryDirectory(prefix='vistas_custom_',dir=path.parent) as tmp:
        with zipfile.ZipFile(path) as z:
            wb=E.fromstring(z.read('xl/workbook.xml'));sheets=wb.find('s:sheets',NS)
            rels=E.fromstring(z.read('xl/_rels/workbook.xml.rels'));ct=E.fromstring(z.read('[Content_Types].xml'))
            names={s.get('name').casefold() for s in sheets}
            targets={r.get('Id'):_part(r.get('Target')) for r in rels}
            number=max(int(re.search(r'sheet(\d+)\.xml$',t)[1]) for t in z.namelist() if re.fullmatch(r'xl/worksheets/sheet\d+\.xml',t))
            sheet_id=max(int(s.get('sheetId')) for s in sheets)
            rid=max([0]+[int(r.get('Id')[3:]) for r in rels if re.fullmatch(r'rId\d+',r.get('Id',''))])
            changes={};added={};links={};public=[]
            changes['xl/styles.xml'],(hs,ns,ps)=_estilos_custom(z.read('xl/styles.xml'))
            for slot,items in groups.items():
                name=definitions.get(slot,{}).get('nombre',slot)
                if name.casefold() in names:
                    raise ValueError(f'El nombre del custom «{name}» coincide con otra pestaña del Excel.')
                names.add(name.casefold());public.append(name)
                root=E.Element('{'+M+'}worksheet',nsmap={None:M})
                E.SubElement(root,'{'+M+'}dimension',ref=f'A1:G{len(items)+1}')
                views=E.SubElement(root,'{'+M+'}sheetViews');view=E.SubElement(views,'{'+M+'}sheetView',workbookViewId='0')
                E.SubElement(view,'{'+M+'}pane',ySplit='1',topLeftCell='A2',activePane='bottomLeft',state='frozen')
                E.SubElement(root,'{'+M+'}sheetFormatPr',defaultRowHeight='15')
                cols=E.SubElement(root,'{'+M+'}cols')
                for i,width in enumerate((20,30,18,16,24,24,28),1):E.SubElement(cols,'{'+M+'}col',min=str(i),max=str(i),width=str(width),customWidth='1')
                data=E.SubElement(root,'{'+M+'}sheetData')
                header=E.SubElement(data,'{'+M+'}row',r='1',ht='32',customHeight='1')
                for i,text in enumerate(('Región','Tecnología','Banda','Canal','Frecuencia (MHz)','Modo','Potencia media medida (dBm)')):
                    header.append(_cell(chr(65+i)+'1',text,hs))
                for i,r in enumerate(items,2):
                    row=E.SubElement(data,'{'+M+'}row',r=str(i))
                    values=[r.params.get('cert'),name,r.band,r.channel,r.frequency,r.params.get('mode'),None]
                    for j,v in enumerate(values):row.append(_cell(chr(65+j)+str(i),v,ps if j==6 else ns))
                    link="'"+name.replace("'","''")+f"'!$G${i}"
                    links.setdefault(slot,[]).append((r,link))
                E.SubElement(root,'{'+M+'}autoFilter',ref=f'A1:G{len(items)+1}')
                number+=1;sheet_id+=1;rid+=1;part=f'xl/worksheets/sheet{number}.xml'
                added[part]=_xml(root)
                E.SubElement(sheets,'{'+M+'}sheet',name=name,sheetId=str(sheet_id),**{'{'+R+'}id':f'rId{rid}'})
                E.SubElement(rels,'{'+P+'}Relationship',Id=f'rId{rid}',Type=R+'/worksheet',Target=part.removeprefix('xl/'))
                E.SubElement(ct,'{'+C+'}Override',PartName='/'+part,ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
                defined=wb.find('s:definedNames',NS)
                if defined is not None:
                    E.SubElement(defined,'{'+M+'}definedName',name='_xlnm._FilterDatabase',localSheetId=str(len(sheets)-1),hidden='1').text="'"+name.replace("'","''")+f"'!$A$1:$G${len(items)+1}"
                resumen.setdefault('filas',{})[name]=len(items)
            strings=_strings(z);found=set();hidden=[]
            for sheet in list(sheets):
                name=sheet.get('name')
                if 'btcustom' not in re.sub(r'[^a-z]','',name.casefold()):continue
                part=targets.get(sheet.get('{'+R+'}id'))
                if not part:continue
                root=E.fromstring(z.read(part));changed=False
                for row in root.findall('s:sheetData/s:row',NS):
                    vals={re.sub(r'\d','',c.get('r')):_value(c,strings) for c in row}
                    tech=vals.get('J') if es_custom(vals.get('J')) else vals.get('BT')
                    if tech not in links:continue
                    choices=[(r,link) for r,link in links[tech]
                             if str(r.band)==str(vals.get('K',vals.get('BW')))
                             and r.channel==vals.get('T',vals.get('BY'))
                             and r.frequency==vals.get('U',vals.get('BZ'))]
                    if not choices:continue
                    mode=vals.get('S',vals.get('BX'));cert=vals.get('B',vals.get('BU'))
                    r,link=max(choices,key=lambda p:(p[0].params.get('mode')==mode,p[0].params.get('cert')==cert))
                    formula=f'IF({link}="","",{link})'
                    for col in ('AH','CB'):_put_formula(row,col,formula)
                    if sheet.get('state','visible')=='visible':row.set('hidden','1')
                    changed=True;found.add(tech)
                if changed:
                    changes[part]=_xml(root)
                    if 'BT' not in datos['tecnologias'] and sheet.get('state','visible')=='visible':
                        sheet.set('state','hidden');hidden.append(name)
            if set(links)-found:
                raise ValueError('No se pudo enlazar la potencia del custom con su tabla RF: '+', '.join(sorted(set(links)-found)))
            changes.update({'xl/workbook.xml':_xml(wb),'xl/_rels/workbook.xml.rels':_xml(rels),'[Content_Types].xml':_xml(ct)})
            props=_props(z,sheets)
            if props is not None:changes['docProps/app.xml']=props
            dest=Path(tmp)/'customs.xlsm'
            _write_zip(z,dest,changes,added)
        # En Windows hay que cerrar el ZIP de entrada antes de sustituirlo.
        os.replace(dest,path)
    resumen['hojas']=[n for n in resumen['hojas'] if n not in hidden]+public
    resumen['customs']=public
    return public


def actualizar_catalogo(original, path):
    """Releer solo CustomN; comparte los registros RF de las demás tecnologías."""
    from copy import copy
    from base_datos import Catalogo
    path=Path(path)
    with zipfile.ZipFile(path) as z, tempfile.TemporaryDirectory(prefix='catalogo_custom_') as tmp:
        wb=E.fromstring(z.read('xl/workbook.xml'));sheets=wb.find('s:sheets',NS)
        sheets[:]=[s for s in sheets if es_custom(s.get('name'))]
        rels={r.get('Id'):_part(r.get('Target')) for r in E.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        mini=Path(tmp)/'customs.xlsx'
        with zipfile.ZipFile(mini,'w',zipfile.ZIP_DEFLATED) as out:
            out.writestr('xl/workbook.xml',_xml(wb))
            out.writestr('xl/_rels/workbook.xml.rels',z.read('xl/_rels/workbook.xml.rels'))
            if 'xl/sharedStrings.xml' in z.namelist():out.writestr('xl/sharedStrings.xml',z.read('xl/sharedStrings.xml'))
            for s in sheets:
                part=rels[s.get('{'+R+'}id')];out.writestr(part,z.read(part))
        fresh=Catalogo(mini)
    result=copy(original);result.path=path.resolve()
    digest=hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda:f.read(1024*1024),b''):digest.update(chunk)
    result.sha256=digest.hexdigest()
    result.records=[r for r in original.records if not es_custom(r.tech)]+fresh.records
    result.by_tech={k:v for k,v in original.by_tech.items() if not es_custom(k)}
    result.by_tech.update(fresh.by_tech)
    result.campos_fuente=dict(original.campos_fuente);result.campos_fuente.update(fresh.campos_fuente)
    result.variantes_fuente=dict(original.variantes_fuente);result.variantes_fuente.update(fresh.variantes_fuente)
    result.avisos=list(original.avisos)
    return result
