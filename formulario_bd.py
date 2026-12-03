"""Formulario con opciones de banda visibles bajo cada tecnología."""
import tkinter as tk
from tkinter import ttk
from entradas_bandas import banda_base_5g, resolver_bandas, opciones_bandas
from opciones_ensayo import slots_incluidos
from configuracion import OPCIONES_2G, OPCIONES_3G, VARIANTES_5G


class SelectorBandas(ttk.Frame):
    """Opciones visibles como texto y entrada de números separados por comas."""
    def __init__(self, master, nombre, disponibles):
        super().__init__(master, padding=(0, 4))
        self.nombre = nombre
        self.al_cambiar = None
        self.aceptadas = []
        self.texto = tk.StringVar(self)
        self.controles = ttk.Frame(self)
        self.controles.pack(fill='x')
        self.opciones = ttk.Label(self.controles, foreground='#555555', wraplength=570)
        self.opciones.pack(anchor='w')
        ttk.Label(self.controles, text='Bandas elegidas (separadas por comas):').pack(anchor='w', pady=(4, 0))
        row = ttk.Frame(self.controles)
        row.pack(fill='x', pady=(3, 0))
        self.entry = ttk.Entry(row, textvariable=self.texto, width=32)
        self.entry.pack(side='left')
        self.entry.bind('<Return>', lambda _: self.aceptar())
        ttk.Button(row, text='Aceptar bandas', command=self.aceptar).pack(side='left', padx=6)
        self.estado = ttk.Label(self, foreground='#1F5FA8', wraplength=570)
        self.estado.pack(anchor='w', pady=(3, 0))
        self.actualizar(disponibles)

    def actualizar(self, disponibles):
        self.disponibles = list(dict.fromkeys(disponibles))
        options = opciones_bandas(self.disponibles)
        self.opciones.configure(text='Bandas disponibles: (' + ', '.join(options) + ')' if options else
                               'La base no contiene bandas para esta opción.')
        if len(self.disponibles) > 1:
            self.estado.pack(anchor='w', pady=(3, 0))
            self.controles.pack(fill='x', before=self.estado)
        else:
            self.controles.pack_forget()
        if len(self.disponibles) == 1 and not self.texto.get().strip():
            self.texto.set(options[0])
        if self.texto.get().strip():
            self.aceptar()
        elif not self.disponibles:
            self.estado.configure(text='La base no contiene bandas para esta opción.', foreground='#B00020')
            self.estado.pack(anchor='w', pady=(3, 0))

    def aceptar(self):
        try:
            self.aceptadas = resolver_bandas(self.texto.get(), self.disponibles)
        except ValueError as exc:
            self.aceptadas = []
            self.estado.configure(text=str(exc), foreground='#B00020')
            self.estado.pack(anchor='w', pady=(3, 0))
            if self.disponibles:
                self.controles.pack(fill='x', before=self.estado)
            if self.al_cambiar:
                self.al_cambiar()
            return False
        shown = opciones_bandas(self.aceptadas, self.disponibles)
        self.texto.set(', '.join(shown))
        self.estado.configure(text='Seleccionadas: ' + ', '.join(self.aceptadas), foreground='#1F5FA8')
        if len(self.disponibles) == 1:
            self.controles.pack_forget()
            self.estado.pack_forget()
        else:
            self.estado.pack(anchor='w', pady=(3, 0))
        if self.al_cambiar:
            self.al_cambiar()
        return True

    def seleccion(self):
        return list(self.aceptadas)

    def validar(self):
        if not self.disponibles:
            return [f'{self.nombre}: la base no contiene bandas para esta opción.']
        try:
            bands = resolver_bandas(self.texto.get(), self.disponibles)
        except ValueError as exc:
            return [f'{self.nombre}: {exc}']
        return [] if bands == self.aceptadas else [f'{self.nombre}: pulsa «Aceptar bandas» para confirmar los cambios.']

    def cargar(self, bands):
        self.texto.set(', '.join(opciones_bandas(bands, self.disponibles)))
        self.aceptar()


class PanelCatalogo(ttk.Frame):
    def __init__(self, master, nombre, catalogo, tech=None):
        super().__init__(master, padding=(24, 4))
        self.nombre, self.tech = nombre, tech or nombre
        self.entrada = SelectorBandas(self, nombre, catalogo.bandas(self.tech))
        self.entrada.pack(fill='x')
        self.modos_guardados = []
        self.lbl_modos = ttk.Label(self, foreground='#555555', wraplength=570)

    def seleccion(self):
        bands = self.entrada.seleccion()
        return dict(bandas=bands, modos=list(self.modos_guardados)) if self.modos_guardados else bands

    def validar(self):
        return self.entrada.validar()

    def cargar(self, data):
        bands = data.get('bandas', []) if isinstance(data, dict) else data
        self.entrada.cargar(bands)
        self.modos_guardados = list(data.get('modos', [])) if isinstance(data, dict) else []
        if self.modos_guardados:
            self.lbl_modos.configure(text='Modos de las respuestas cargadas: ' + ', '.join(self.modos_guardados))
            self.lbl_modos.pack(anchor='w')

    def lineas(self):
        return ['Bandas: ' + ', '.join(opciones_bandas(self.entrada.seleccion(), self.entrada.disponibles))] + (
            ['Modos: ' + ', '.join(self.modos_guardados)] if self.modos_guardados else [])


class PanelCustomCatalogo(PanelCatalogo):
    """Los customs definidos muestran sus datos, sin ofrecer slots vacíos."""
    def __init__(self, master, nombre, catalogo):
        super().__init__(master, nombre, catalogo)
        self.registros_custom = catalogo.registros(nombre)
        text = '\n'.join(self._detalle(r) for r in self.registros_custom)
        ttk.Label(self, text=text, wraplength=590, foreground='#555555').pack(anchor='w', pady=4)

    @staticmethod
    def _detalle(r):
        return (f"Región: {r.params.get('cert', '-')} | Banda: {r.band} | Canal: {r.channel} | "
                f"Frecuencia: {r.frequency} MHz | Modo: {r.params.get('mode', '-')}" +
                (f" | BW: {r.params['bw']} MHz" if 'bw' in r.params else '') +
                (f" | Modulación: {r.params['modulation']}" if 'modulation' in r.params else ''))

    def lineas(self):
        selected = set(self.entrada.seleccion())
        return [self._detalle(r) for r in self.registros_custom if r.band in selected]


class Panel5GCatalogo(PanelCatalogo):
    def __init__(self, master, nombre, catalogo):
        super().__init__(master, nombre, catalogo)
        available = catalogo.bandas('5G')
        self.variantes = {}
        for band in available:
            self.variantes.setdefault(banda_base_5g(band), []).append(band)
        for number, order in VARIANTES_5G.items():
            base = f'n{number}'
            if base in self.variantes:
                options = self.variantes[base]
                self.variantes[base] = [b for b in order if b in options] + [b for b in options if b not in order]
        self.entrada.actualizar(self.variantes)
        self.variables = {b: tk.BooleanVar() for b in available}
        self.marco_variantes = ttk.Frame(self)
        self.marco_variantes.pack(fill='x')
        self.entrada.al_cambiar = self._pintar_variantes
        self._trazas_region = []
        for variable in getattr(self.winfo_toplevel(), 'var_region', {}).values():
            identificador = variable.trace_add('write', lambda *_: self._pintar_variantes())
            self._trazas_region.append((variable, identificador))

    def destroy(self):
        for variable, identificador in getattr(self, '_trazas_region', []):
            variable.trace_remove('write', identificador)
        self._trazas_region = []
        super().destroy()

    def _regiones(self):
        return [r for r, v in getattr(self.winfo_toplevel(), 'var_region', {}).items() if v.get()]

    def _automaticas(self):
        from variantes_5g import variantes_por_region
        bandas = [b for b in self.entrada.seleccion() if b in ('n77', 'n78')]
        if not bandas or not self._regiones():
            return []
        return variantes_por_region(bandas, self._regiones(), self.variables)

    def _pintar_variantes(self):
        try:
            automaticas = self._automaticas()
            error = ''
        except ValueError as exc:
            automaticas, error = [], str(exc)
        for option, variable in self.variables.items():
            if banda_base_5g(option) in ('n77', 'n78'):
                variable.set(option in automaticas)
        for child in self.marco_variantes.winfo_children():
            child.destroy()
        for band in self.entrada.seleccion():
            options = list(self.variantes[band])
            if band == 'n78' and 'n77 RSS-192' in automaticas and 'n77 RSS-192' not in options:
                options.append('n77 RSS-192')
            if len(options) > 1 or options != [band]:
                frame = ttk.LabelFrame(self.marco_variantes, text=f'Variantes de {band}', padding=6)
                frame.pack(fill='x', pady=4)
                for option in options:
                    ttk.Checkbutton(frame, text=option, variable=self.variables[option],
                        state='disabled' if band in ('n77', 'n78') else 'normal').pack(anchor='w')
        if any(b in ('n77', 'n78') for b in self.entrada.seleccion()):
            ttk.Label(self.marco_variantes, text=error or ('Variantes automaticas por region: ' + ', '.join(automaticas)),
                foreground='#B00020' if error else '#1F5FA8', wraplength=570).pack(anchor='w')

    def _bandas_seleccionadas(self):
        result = []
        automaticas = self._automaticas()
        for band in self.entrada.seleccion():
            options = self.variantes[band]
            if band in ('n77', 'n78'):
                result.extend(automaticas)
            else:
                result.extend([b for b in options if self.variables[b].get()] if options != [band] else [band])
        return list(dict.fromkeys(result))

    def seleccion(self):
        bands = self._bandas_seleccionadas()
        return dict(bandas=bands, modos=list(self.modos_guardados)) if self.modos_guardados else bands

    def validar(self):
        errors = self.entrada.validar()
        for band in self.entrada.seleccion():
            options = self.variantes.get(band, [])
            if band in ('n77', 'n78'):
                try:
                    if not self._automaticas():
                        errors.append('5G: selecciona una region para las variantes automaticas.')
                except ValueError as exc:
                    errors.append(str(exc))
                continue
            if options != [band] and not any(self.variables[b].get() for b in options):
                errors.append(f'5G: selecciona al menos una variante de {band}.')
        return errors

    def cargar(self, data):
        bands = data.get('bandas', []) if isinstance(data, dict) else data
        self.entrada.cargar(list(dict.fromkeys(banda_base_5g(b) for b in bands)))
        for band, variable in self.variables.items():
            variable.set(band in bands)
        self.modos_guardados = list(data.get('modos', [])) if isinstance(data, dict) else []
        if self.modos_guardados:
            self.lbl_modos.configure(text='Modos de las respuestas cargadas: ' + ', '.join(self.modos_guardados))
            self.lbl_modos.pack(anchor='w')

    def lineas(self):
        return ['Bandas: ' + ', '.join(self._bandas_seleccionadas())]


class Panel2GCatalogo(ttk.Frame):
    """Modos y slots 2G; las bandas se toman completas de la base elegida."""
    def __init__(self, master, nombre, catalogo):
        super().__init__(master, padding=(24, 4))
        self.sel, self.slots, self.detalles = {}, {}, {}
        for mode in OPCIONES_2G:
            block = ttk.Frame(self)
            block.pack(fill='x', pady=(2, 4))
            self.sel[mode] = tk.BooleanVar()
            ttk.Checkbutton(block, text=mode, variable=self.sel[mode],
                            command=lambda m=mode: self._mostrar(m)).pack(anchor='w')
            detail = self.detalles[mode] = ttk.Frame(block, padding=(20, 3, 0, 0))
            if mode != 'GSM':
                self.slots[mode] = {f'TX{n}': tk.BooleanVar() for n in range(1, 5)}
                for slot, variable in self.slots[mode].items():
                    ttk.Checkbutton(detail, text=slot, variable=variable,
                        command=lambda m=mode, s=slot: self._cambiar(m, s)).pack(side='left', padx=(0, 10))

    def _mostrar(self, mode):
        if self.sel[mode].get() and mode != 'GSM':
            self.detalles[mode].pack(anchor='w')
        else:
            self.detalles[mode].pack_forget()

    def _cambiar(self, mode, slot):
        n, checked = int(slot[2:]), self.slots[mode][slot].get()
        for s, variable in self.slots[mode].items():
            if checked and int(s[2:]) <= n:
                variable.set(True)
            elif not checked and int(s[2:]) >= n:
                variable.set(False)
        self.sel[mode].set(any(v.get() for v in self.slots[mode].values()))
        self._mostrar(mode)

    def seleccion(self):
        return {'GSM': self.sel['GSM'].get(), **{
            mode: [s for s, v in self.slots[mode].items() if v.get()] if self.sel[mode].get() else None
            for mode in ('GPRS', 'EGPRS')}}

    def validar(self):
        errors = []
        if not any(v.get() for v in self.sel.values()):
            errors.append('2G: selecciona al menos una tecnología.')
        for mode in ('GPRS', 'EGPRS'):
            if self.sel[mode].get() and not any(v.get() for v in self.slots[mode].values()):
                errors.append(f'{mode}: selecciona los slots TX.')
        return errors

    def cargar(self, data):
        for mode, variable in self.sel.items():
            variable.set(bool(data.get(mode)))
        for mode, variables in self.slots.items():
            active = slots_incluidos(data.get(mode))
            for slot, variable in variables.items():
                variable.set(slot in active)
        for mode in OPCIONES_2G:
            self._mostrar(mode)

    def lineas(self):
        lines = []
        for mode in OPCIONES_2G:
            if self.sel[mode].get():
                slots = ', '.join(s for s, v in self.slots.get(mode, {}).items() if v.get())
                lines.append(mode + (': ' + slots if slots else ''))
        return lines


class Panel3GCatalogo(ttk.Frame):
    def __init__(self, master, nombre, catalogo):
        super().__init__(master, padding=(24, 4))
        self.options = {}
        for tech in OPCIONES_3G:
            block = ttk.Frame(self)
            block.pack(fill='x', pady=2)
            variable = tk.BooleanVar()
            panel = PanelCatalogo(block, tech, catalogo)
            ttk.Checkbutton(block, text=tech, variable=variable,
                command=lambda v=variable, p=panel: p.pack(fill='x') if v.get() else p.pack_forget()).pack(anchor='w')
            self.options[tech] = variable, panel

    def seleccion(self):
        return {tech: p.seleccion() for tech, (v, p) in self.options.items() if v.get()}

    def validar(self):
        return ([e for v, p in self.options.values() if v.get() for e in p.validar()]
                if self.seleccion() else ['3G: selecciona una tecnología y sus bandas.'])

    def cargar(self, data):
        for tech, (variable, panel) in self.options.items():
            variable.set(tech in data)
            if tech in data:
                panel.cargar(data[tech] if isinstance(data, dict) else panel.entrada.disponibles)
                panel.pack(fill='x')
            else:
                panel.pack_forget()

    def lineas(self):
        return [tech + ' — ' + '; '.join(panel.lineas()) for tech, (v, panel) in self.options.items() if v.get()]


def fabricas(catalogo, wlan=None):
    if wlan is None:
        from cuestionario_ensayo import PanelWLAN
        wlan = PanelWLAN
    out = [('2G', lambda m, n: Panel2GCatalogo(m, n, catalogo)),
           ('3G', lambda m, n: Panel3GCatalogo(m, n, catalogo))]
    for tech in ('LTE', 'LTE CAT M1', 'LTE NB-IoT'):
        out.append((tech, lambda m, n: PanelCatalogo(m, n, catalogo)))
    out += [('5G', lambda m, n: Panel5GCatalogo(m, n, catalogo)), ('WLAN', wlan)]
    from customs import opciones
    if 'BT' in catalogo.by_tech:
        out.append(('BT', lambda m, n: PanelCatalogo(m, n, catalogo)))
    for tech in opciones(catalogo):
        out.append((tech, lambda m, n: PanelCustomCatalogo(m, n, catalogo)))
    return out
