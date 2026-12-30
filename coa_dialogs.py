"""Ventanas secundarias: microbiología, editores de formatos y selector de productos."""

import copy
import re
import tkinter as tk
from tkinter import messagebox, ttk

import coa_tema as Z
from coa_config import config
from coa_detect import _detect_micro_format, _normalizar_producto
from coa_storage import load_micro_history, save_config


def _vecino_vertical(widget_list, idx, delta):
    """
    Casilla de arriba (delta=-1) o de abajo (delta=+1) en la MISMA grilla: la fila más
    cercana en esa dirección y, dentro de ella, la columna más cercana. None si no hay.
    Así en VLM n1..n5 la flecha abajo baja de fila en vez de pasar a la casilla del lado.
    """
    w = widget_list[idx]
    try:
        gi = w.grid_info()
    except tk.TclError:
        return None
    if not gi:
        return None
    fila, col = int(gi["row"]), int(gi["column"])
    candidatos = []
    for j, otro in enumerate(widget_list):
        if j == idx or otro.master is not w.master:
            continue
        try:
            go = otro.grid_info()
        except tk.TclError:
            continue
        if not go:
            continue
        f2, c2 = int(go["row"]), int(go["column"])
        if (f2 - fila) * delta > 0:
            candidatos.append((abs(f2 - fila), abs(c2 - col), j))
    return min(candidatos)[2] if candidatos else None


def register_arrow_nav(widget_list):
    """
    Registra navegación fluida entre cajas de texto.
    - Flecha Abajo / Arriba: casilla de abajo / arriba en la misma columna (si están en
      una grilla); si no hay, la siguiente / anterior.
    - Enter / Tab: avanza a la siguiente casilla (Shift+Tab retrocede).
    - Flecha Izquierda/Derecha: salta de casilla al llegar al borde del texto.
    """
    def _go(idx, delta, target=None):
        if not widget_list: return
        if target is None:
            target = (idx + delta) % len(widget_list)
        w = widget_list[target]
        w.focus_set()
        try:
            w.select_range(0, tk.END) # Auto-seleccionar texto al enfocar
            w.icursor(tk.END if delta > 0 else tk.END)
        except Exception:
            pass

    for i, w in enumerate(widget_list):
        def _make(idx):
            def _key(e):
                keysym = e.keysym
                
                # Manejo de Tab y Shift+Tab
                if keysym in ("Tab", "ISO_Left_Tab"):
                    is_shift = bool(e.state & 0x0001) or keysym == "ISO_Left_Tab"
                    _go(idx, -1 if is_shift else 1)
                    return "break" # Detener el comportamiento torpe por defecto de Tkinter
                
                # Flechas Arriba / Abajo: misma columna de la grilla
                if keysym in ("Up", "Down"):
                    delta = -1 if keysym == "Up" else 1
                    _go(idx, delta, _vecino_vertical(widget_list, idx, delta))
                    return "break"

                # Enter: siguiente casilla
                if keysym in ("Return", "KP_Enter"):
                    _go(idx, 1)
                    return "break"
                    
                # Navegación con bordes para Izquierda / Derecha
                if keysym == "Left":
                    try:
                        if widget_list[idx].index(tk.INSERT) == 0:
                            _go(idx, -1)
                            return "break"
                    except Exception:
                        pass
                if keysym == "Right":
                    try:
                        w2 = widget_list[idx]
                        if w2.index(tk.INSERT) >= len(w2.get()):
                            _go(idx, 1)
                            return "break"
                    except Exception:
                        pass
            return _key
        w.bind("<Key>", _make(i))


# ============================================================
# VENTANA DE MICROBIOLOGÍA
# ============================================================

class MicrobiologyInputDialog(tk.Toplevel):
    _copiado = None     # (valores, descripción): sirve también al abrir la ventana en otro embarque

    def __init__(self, parent, productos_lotes, productos_formatos, cliente, micro_history, existing_results=None,
                 producto_inicial=None, texto_ok="✔  Confirmar y Generar", completar=None):
        super().__init__(parent)
        self.completar = completar or (lambda producto, formato: formato)    # agrega los parámetros que piden las reglas
        self.producto_inicial, self.texto_ok = producto_inicial, texto_ok
        self.title("Resultados Microbiológicos")
        self.geometry(f"{Z.px(980)}x{Z.px(680)}")  # Cambiado a 980px para dar margen a n1...n5
        self.resizable(True, True)
        self.transient(parent)
        self.grab_set()
        
        # Centra la ventana flotante en la pantalla respecto al programa principal
        self.update_idletasks()
        w, h = Z.px(980), Z.px(680)
        x = parent.winfo_x() + (parent.winfo_width() - w) // 2
        y = parent.winfo_y() + (parent.winfo_height() - h) // 2
        self.geometry(f"{w}x{h}+{max(0, x)}+{max(0, y)}")

        self.cliente            = cliente
        self.productos_lotes    = productos_lotes
        self.productos_formatos = productos_formatos
        self.micro_history      = micro_history
        self.existing_results   = existing_results or {}
        self.confirmed          = False
        self.vars               = {}
        self.formato_vars       = {}
        self.lote_nb_frames     = {}
        self._antes_de_pegar    = None  # (producto, lote, valores) para deshacer el último pegado
        self._nb_lotes          = {}

        self._build_ui()
        self.bind("<Control-Shift-KeyPress>", self._atajo)
        self.bind("<Control-Next>", lambda e: self._mover_lote(1))
        self.bind("<Control-Prior>", lambda e: self._mover_lote(-1))
        self._inicial = (self.get_results(), self.get_formatos())
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

    def _build_ui(self):
        # Botones fijos abajo
        btn = ttk.Frame(self)
        btn.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=8)
        ttk.Button(btn, style="Accent.TButton", text=self.texto_ok, command=self._on_confirm).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn, text="✘  Cancelar",            command=self._on_cancel).pack(side=tk.RIGHT)
        ttk.Button(btn, text="📥  Pegar tabla desde Excel…", command=self._pegar_excel).pack(side=tk.LEFT, padx=(0, 10))
        self.lbl_aviso = ttk.Label(btn, style="Info.TLabel", font=("Segoe UI", 9, "bold"),
                                   text=f"Copiado: {self._copiado[1]}" if self._copiado else "")
        self.lbl_aviso.pack(side=tk.LEFT)

        top = ttk.Frame(self)
        top.pack(fill=tk.BOTH, expand=True, padx=10, pady=(10,0))

        ttk.Label(top,
            text="Ctrl+Shift+C copia toda la micro del lote  ·  Ctrl+Shift+V la pega en el lote que estás viendo  ·  "
                 "Ctrl+Shift+Z deshace\nCtrl+AvPág / RePág cambia de lote  ·  ✔ = lote con todos sus resultados",
            style="Info.TLabel", font=("Segoe UI", 8, "italic")
        ).pack(anchor=tk.W, pady=(0, 6))

        nb = self._nb = ttk.Notebook(top)
        nb.pack(fill=tk.BOTH, expand=True)
        # Las casillas de otras pestañas no son visibles al abrir: re-registrar al cambiar
        nb.bind("<<NotebookTabChanged>>", lambda e: self._refrescar_nav())
        for producto, lotes in self.productos_lotes.items():
            tab = ttk.Frame(nb)
            nb.add(tab, text=producto[:30])
            self._build_product_tab(tab, producto, lotes)
            if producto == self.producto_inicial:
                nb.select(tab)

        # Rueda del mouse — apunta al canvas bajo el cursor
        def _route_mousewheel(e):
            w = e.widget
            while w:
                if isinstance(w, tk.Canvas):
                    w.yview_scroll(int(-1*(e.delta/120)), "units")
                    return "break"
                try:
                    w = w.master
                except Exception:
                    break
            return "break"
        self.bind("<MouseWheel>", _route_mousewheel)   # solo en esta ventana: no cambia la rueda en las demás
        self.after(150, self._apply_arrow_nav)

    def _build_product_tab(self, parent, producto, lotes):
        auto_micro = _detect_micro_format(self.cliente, producto)
        formato_actual = self.productos_formatos.get(producto, auto_micro)
        formato_var    = tk.StringVar(value=formato_actual)
        self.formato_vars[producto] = formato_var

        sel = ttk.LabelFrame(parent, text="Formato microbiológico", padding=5)
        sel.pack(fill=tk.X, padx=5, pady=5)
        combo = ttk.Combobox(sel, textvariable=formato_var,
                             values=list(config["micro_formats"].keys()),
                             state="readonly", width=30)
        combo.pack(side=tk.LEFT, padx=5)
        ttk.Button(sel, text="Aplicar",
                   command=lambda p=producto, l=lotes: self._rebuild_lote_tabs(p, l)
                   ).pack(side=tk.LEFT, padx=5)


        lote_container = ttk.Frame(parent)
        lote_container.pack(fill=tk.BOTH, expand=True)
        self.lote_nb_frames[producto] = lote_container
        self._rebuild_lote_tabs(producto, lotes)

    def _rebuild_lote_tabs(self, producto, lotes):
        container = self.lote_nb_frames[producto]
        if self.vars.get(producto):          # al cambiar de formato no se pierde lo recién digitado
            previos = dict(self.existing_results.get(producto, {}))
            for lote, campos in self.vars[producto].items():
                previos[lote] = {**previos.get(lote, {}), **{k: v.get() for k, v in campos.items()}}
            self.existing_results = {**self.existing_results, producto: previos}
        for w in container.winfo_children():
            w.destroy()

        fmt_nombre = self.formato_vars[producto].get()
        fmt        = self.completar(producto, config["micro_formats"].get(fmt_nombre, {}))
        params     = fmt.get("parametros", [])
        tipo       = fmt.get("tipo", "simple")

        nb_lotes = self._nb_lotes[producto] = ttk.Notebook(container)
        nb_lotes.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        nb_lotes.bind("<<NotebookTabChanged>>", lambda e: self._refrescar_nav())
        self.vars[producto] = {}
        for lote in lotes:
            tab = ttk.Frame(nb_lotes)
            nb_lotes.add(tab, text=f"Lote {lote}")
            self._build_lot_tab(tab, producto, lote, params, tipo)
            for v in self.vars[producto][lote].values():
                v.trace_add("write", lambda *a, p=producto, l=lote: self._marcar_lote(p, l))
            self._marcar_lote(producto, lote)
        self._refrescar_nav()

    def _marcar_lote(self, producto, lote):
        """✔ en la pestaña del lote cuando no le falta ningún resultado que haya que digitar."""
        from coa3_registro import faltan_micro
        fmt = self.completar(producto, config["micro_formats"].get(self.formato_vars[producto].get(), {}))
        vals = {k: v.get() for k, v in self.vars[producto][lote].items()}
        listo = vals and not faltan_micro(fmt, vals)
        i = list(self.productos_lotes[producto]).index(lote)
        self._nb_lotes[producto].tab(i, text=f"Lote {lote}" + ("  ✔" if listo else ""))

    def _lote_visible(self):
        """(producto, lote) de las pestañas que se están viendo."""
        producto = list(self.productos_lotes)[self._nb.index("current")]
        nb = self._nb_lotes[producto]
        lotes = list(self.productos_lotes[producto])
        return (producto, lotes[nb.index("current")]) if lotes else (producto, None)

    def _mover_lote(self, paso):
        producto, lote = self._lote_visible()
        nb = self._nb_lotes[producto]
        if nb.index("end"):
            nb.select((nb.index("current") + paso) % nb.index("end"))
        return "break"

    def _atajo(self, e):
        # por tecla física además de la letra: funciona igual con Bloq Mayús
        tecla = e.keysym.lower() if e.keysym.lower() in ("c", "v", "z") else {67: "c", 86: "v", 90: "z"}.get(e.keycode)
        if tecla is None:
            return None
        producto, lote = self._lote_visible()
        if lote is not None:
            {"c": self._copy_lote, "v": self._paste_lote, "z": lambda *_: self._deshacer_pegado()}[tecla](producto, lote)
        return "break"

    def _copy_lote(self, producto, lote):
        """Copia todos los resultados del lote."""
        vals = {k: v.get() for k, v in self.vars.get(producto, {}).get(lote, {}).items() if v.get().strip()}
        if not vals:
            self._avisar(f"El lote {lote} no tiene resultados para copiar.", False)
            return
        MicrobiologyInputDialog._copiado = (vals, f"lote {lote} · {producto[:28]} ({len(vals)} resultados)")
        self._avisar(f"Copiado: {self._copiado[1]}")

    def _paste_lote(self, producto, lote):
        """Pega los resultados copiados. Solo toca los parámetros que venían con valor."""
        if not self._copiado:
            self._avisar("Todavía no has copiado ningún lote (Ctrl+Shift+C).", False)
            return
        vals, origen = self._copiado
        lote_vars = self.vars.get(producto, {}).get(lote, {})
        self._antes_de_pegar = (producto, lote, {k: v.get() for k, v in lote_vars.items()})
        n = 0
        for k, v in vals.items():
            if k in lote_vars:
                lote_vars[k].set(v)
                n += 1
        faltan = len(vals) - n
        self._avisar(f"Pegado en lote {lote}: {n} resultados del {origen.split(' (')[0]}" + (
            f". {faltan} no existen en este formato" if faltan else ""), not faltan)

    def _pegar_excel(self):
        """Resultados de todos los lotes de una vez, desde una tabla copiada en Excel."""
        from coa3_ventanas import PegarMicroDialog
        formatos = {p: self.completar(p, config["micro_formats"].get(v.get(), {})) for p, v in self.formato_vars.items()}
        dlg = PegarMicroDialog(self, self.productos_lotes, formatos, self._lote_visible()[0])
        self.wait_window(dlg)
        n = 0
        for (p, lote), vals in (dlg.resultado or {}).items():
            for k, v in vals.items():
                if k in self.vars[p].get(lote, {}):
                    self.vars[p][lote][k].set(v)
                    n += 1
        if n:
            self._avisar(f"{n} resultados cargados desde Excel en {len(dlg.resultado)} lote(s).")

    def _deshacer_pegado(self):
        if not self._antes_de_pegar:
            return
        producto, lote, vals = self._antes_de_pegar
        self._antes_de_pegar = None
        for k, v in vals.items():
            if k in self.vars[producto].get(lote, {}):
                self.vars[producto][lote][k].set(v)
        self._avisar(f"Pegado deshecho en lote {lote}.")

    def _avisar(self, texto, bien=True):
        self.lbl_aviso.configure(text=texto, style="Ok.TLabel" if bien else "Aviso.TLabel")

# -------------------------------------------------------------
    def _buscar_en_historial(self, producto, lote):
        """Abre un explorador de la base de datos con buscador inteligente y columnas ordenables."""
        self.micro_history = load_micro_history()

        top = tk.Toplevel(self)
        top.title(f"Base de Datos - Asignar a Lote {lote}")
        top.geometry(f"{Z.px(850)}x{Z.px(420)}") 
        top.transient(self)
        top.grab_set()

        ttk.Label(top, text=f"Selecciona un resultado para cargar en el Lote {lote}:", font=("Segoe UI", 9, "bold")).pack(pady=10, padx=10, anchor="w")

        search_frame = ttk.Frame(top)
        search_frame.pack(fill=tk.X, padx=10, pady=(0, 10))
        ttk.Label(search_frame, text="🔍 Buscar:", style="Info.TLabel", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 5))
        
        search_var = tk.StringVar()
        search_entry = ttk.Entry(search_frame, textvariable=search_var, width=40)
        search_entry.pack(side=tk.LEFT)
        
        ttk.Button(search_frame, text="✖ Limpiar todo", command=lambda: search_var.set(""), style="Small.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Label(search_frame, text="(Usa múltiples palabras, ej: 'strawberries 53221')", font=("Segoe UI", 8, "italic"), style="Nota.TLabel").pack(side=tk.LEFT, padx=5)

        tree_frame = ttk.Frame(top)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10)

        cols = ("Lote", "Producto", "Cliente", "Fecha")
        tree = ttk.Treeview(tree_frame, columns=cols, show="headings", height=5)

        # --- NUEVO: FUNCIÓN PARA ORDENAR AL HACER CLIC ---
        def _sort_treeview(col, descending):
            data = [(tree.set(child, col), child) for child in tree.get_children('')]
            # Intenta ordenar como número (útil para Lotes), si falla usa orden alfabético
            try:
                data.sort(key=lambda t: float(t[0].replace(',', '.')), reverse=descending)
            except ValueError:
                data.sort(key=lambda t: t[0].lower(), reverse=descending)
            for index, (val, child) in enumerate(data):
                tree.move(child, '', index)
            # Cambia la dirección para el próximo clic
            tree.heading(col, command=lambda: _sort_treeview(col, not descending))

        tree.heading("Lote", text="Nro. Lote ↕", command=lambda: _sort_treeview("Lote", False))
        tree.heading("Producto", text="Producto ↕", command=lambda: _sort_treeview("Producto", False))
        tree.heading("Cliente", text="Cliente ↕", command=lambda: _sort_treeview("Cliente", False))
        tree.heading("Fecha", text="Fecha de Ingreso ↕", command=lambda: _sort_treeview("Fecha", False))
        
        tree.column("Lote", width=120, anchor="center")
        tree.column("Producto", width=250, anchor="w")
        tree.column("Cliente", width=200, anchor="w")
        tree.column("Fecha", width=120, anchor="center")
        
        scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scroll.set)
        
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

        registros_lista = []
        for key, record in self.micro_history.items():
            if isinstance(key, tuple) and len(key) == 3:
                rec_cli, rec_prod, rec_lote = key
                fecha = record.get("Fecha", "Sin fecha")
                nombre_prod_bd = record.get("Producto", rec_prod)
                registros_lista.append((rec_lote, nombre_prod_bd, rec_cli, fecha, record))
                
        registros_lista.reverse()

        # --- NUEVO: BÚSQUEDA INTELIGENTE ---
        def _actualizar_lista(*args):
            tree.delete(*tree.get_children())
            query_terms = search_var.get().lower().strip().split() # Divide las palabras
            
            for i, (r_lote, r_prod, r_cli, r_fecha, r_data) in enumerate(registros_lista):
                # Combina toda la información en un solo bloque de texto
                texto_combinado = f"{r_lote} {r_prod} {r_cli}".lower()
                
                # Verifica que TODAS las palabras escritas coincidan (sin importar el orden)
                if all(term in texto_combinado for term in query_terms):
                    tree.insert("", tk.END, iid=str(i), values=(r_lote, r_prod, r_cli, r_fecha))
            
            children = tree.get_children()
            if children:
                tree.selection_set(children[0])

        search_var.trace_add("write", _actualizar_lista)

        def _cargar():
            sel = tree.selection()
            if not sel: return
            idx = int(sel[0]) 
            encontrado = registros_lista[idx][4] 
            
            lote_vars = self.vars.get(producto, {}).get(lote, {})
            campos_llenados = 0
            for param, var in lote_vars.items():
                if param in encontrado and encontrado[param]:
                    var.set(encontrado[param])
                    campos_llenados += 1
                    
            from tkinter import messagebox
            messagebox.showinfo("Éxito", f"Se cargaron {campos_llenados} campos desde el registro seleccionado.", parent=top)
            top.lift()
            top.focus_force()
            
        tree.bind("<Double-1>", lambda e: _cargar())
        btn_frame = ttk.Frame(top)
        btn_frame.pack(fill=tk.X, pady=10, padx=10)
        ttk.Button(btn_frame, text="✅ Cargar Seleccionado", command=_cargar, style="Accent.TButton").pack(side=tk.RIGHT)
        ttk.Button(btn_frame, text="Cerrar", command=top.destroy).pack(side=tk.RIGHT, padx=5)
        
        search_var.set("")
        _actualizar_lista()
        search_entry.focus_set()     

    def _build_lot_tab(self, parent, producto, lote, params, tipo):
        hist_key = (self.cliente.lower().strip(), _normalizar_producto(producto), lote)
        hist     = dict(self.micro_history.get(hist_key, {}))
        # Lo ya digitado en esta sesión manda sobre el historial
        propio = self.existing_results.get(producto, {}).get(lote, {})
        hist.update(propio)

        # Barra superior con historial y botones copiar/pegar
        top_bar = ttk.Frame(parent)
        top_bar.pack(fill=tk.X, padx=10, pady=(5,0))

        if hist:
            ttk.Label(top_bar,
                text="✔ Ya ingresado en este COA" if any(str(v).strip() for v in propio.values()) else
                     f"↺ Precargado de un COA anterior de este lote ({hist.get('Fecha', '?')}): revísalo",
                style="Ok.TLabel", font=("Segoe UI", 9)
            ).pack(side=tk.LEFT)

        ttk.Button(top_bar, text="📋 Copiar resultados",
                   command=lambda p=producto, l=lote: self._copy_lote(p, l)
                   ).pack(side=tk.RIGHT, padx=(4,0))
        ttk.Button(top_bar, text="📌 Pegar resultados",
                   command=lambda p=producto, l=lote: self._paste_lote(p, l)
                   ).pack(side=tk.RIGHT, padx=(4,0))
# NUEVO BOTÓN: Auto-Rellenar desde el historial
        ttk.Button(top_bar, text="🔍 Buscar en BD",
                   command=lambda p=producto, l=lote: self._buscar_en_historial(p, l)
                   ).pack(side=tk.RIGHT, padx=(4,0))
        
        container = ttk.Frame(parent)
        container.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        sb = ttk.Scrollbar(container, orient="vertical")
        canvas = tk.Canvas(container, highlightthickness=0, bd=0, yscrollcommand=sb.set)
        sb.config(command=canvas.yview)
        
        sf = ttk.Frame(canvas)
        win = canvas.create_window((0, 0), window=sf, anchor="nw")

        def _ajustar_scroll(e=None):
            sf.update_idletasks()
            # Toma solo el bbox de los widgets reales dentro de sf
            bbox = canvas.bbox("all")
            if bbox:
                # Limita el desplazamiento estricto desde y=0 hasta el alto real de las filas
                canvas.configure(scrollregion=(0, 0, bbox[2], bbox[3]))
            canvas.itemconfig(win, width=canvas.winfo_width())

        sf.bind("<Configure>", _ajustar_scroll)
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win, width=e.width))

        sb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Forzar que el canvas arranque pegado arriba (y=0) sin espacios fantasma
        canvas.yview_moveto(0)
        self.after(50, lambda: (canvas.yview_moveto(0), _ajustar_scroll()))

        self.vars[producto][lote] = {}
        row_idx = 0

        for param in params:
            nombre   = param["nombre"]
            clave    = param["clave"]
            defecto  = param.get("defecto", "")
            ingresar = param.get("ingresar", False)
            n_series = param.get("n_series", False)

            if tipo == "n_series" and n_series:
                ttk.Label(sf, text=nombre, font=("Segoe UI", 9, 'bold'),
                          anchor=tk.W).grid(row=row_idx, column=0, columnspan=10,
                                            padx=5, pady=(8, 2), sticky=tk.W)
                row_idx += 1
                for n in range(1, 6):
                    val_key  = f"{clave}_n{n}"
                    hist_val = hist.get(val_key, defecto)
                    ttk.Label(sf, text=f"n{n}:", width=4, anchor=tk.E).grid(
                        row=row_idx, column=(n-1)*2, padx=(4,1), pady=1, sticky=tk.E)
                    var = tk.StringVar(value=str(hist_val) if hist_val else "")
                    entry = ttk.Entry(sf, textvariable=var, width=10)
                    entry.bind("<Control-Shift-KeyPress>", self._atajo)
                    entry.grid(row=row_idx, column=(n-1)*2+1, padx=(0,3), pady=1)
                    self.vars[producto][lote][val_key] = var
                row_idx += 1
            else:
                hist_val = hist.get(clave, defecto)
                ttk.Label(sf, text=nombre, width=26, anchor=tk.W).grid(
                    row=row_idx, column=0, padx=5, pady=3, sticky=tk.W)
                var = tk.StringVar(value=str(hist_val) if hist_val else "")
                entry = ttk.Entry(sf, textvariable=var, width=22)
                entry.bind("<Control-Shift-KeyPress>", self._atajo)
                entry.grid(row=row_idx, column=1, padx=5, pady=3)
                self.vars[producto][lote][clave] = var
                row_idx += 1

    def _refrescar_nav(self):
        """Re-registra las flechas cuando cambian las casillas visibles (pestañas, formato)."""
        if getattr(self, "_nav_pendiente", None):
            self.after_cancel(self._nav_pendiente)
        self._nav_pendiente = self.after(60, self._apply_arrow_nav)

    def _apply_arrow_nav(self):
        """Recolecta únicamente los campos Entry visibles para una navegación sin interrupciones."""
        entries = []
        def _collect(w):
            if isinstance(w, (ttk.Entry, tk.Entry)) and not isinstance(w, ttk.Combobox):
                try:
                    if w.winfo_viewable():
                        entries.append(w)
                except Exception:
                    pass
            for child in w.winfo_children():
                _collect(child)
        _collect(self)
        if entries:
            register_arrow_nav(entries)

    def _on_confirm(self):
        self.confirmed = True
        self.destroy()

    def _on_cancel(self):
        if (self.get_results(), self.get_formatos()) != self._inicial and not messagebox.askyesno(
                "Microbiología", "Hay resultados sin guardar.\n\n¿Cerrar y perderlos?", parent=self, default="no"):
            return
        self.confirmed = False
        self.destroy()

    def get_results(self):
        results = {}
        for producto, lotes_dict in self.vars.items():
            results[producto] = {}
            for lote, campos_dict in lotes_dict.items():
                results[producto][lote] = {k: v.get() for k, v in campos_dict.items()}
        return results

    def get_formatos(self):
        return {p: v.get() for p, v in self.formato_vars.items()}


# ============================================================
# EDITOR DE FORMATOS MICROBIOLÓGICOS
# ============================================================

class MicroFormatEditor(tk.Toplevel):
    """Crear, copiar, pegar y editar formatos de microbiología."""

    _copiado = None      # (nombre, formato) copiado con Ctrl+C
    _params = None       # (nombre de origen, [parámetros]) marcados para llevar a otro formato
    # (dato, título, ancho). Ancho 0 = casilla
    COLS = (("nombre", "Nombre parámetro", 22), ("clave", "Clave", 11), ("defecto", "Por defecto", 13),
            ("spec", "Spec si la ficha\nno la trae", 17), ("ingresar", "¿Se digita\nen cada lote?", 0),
            ("n_series", "¿Lleva\nn=5?", 0), ("sinonimos", "Sinónimos (con coma)", 16))

    def __init__(self, parent, inicial=None):
        super().__init__(parent)
        self.title("Formatos de microbiología")
        w, h = min(Z.px(1300), self.winfo_screenwidth() - 40), min(Z.px(640), self.winfo_screenheight() - 100)
        self.geometry(f"{w}x{h}+{(self.winfo_screenwidth() - w) // 2}+{max(0, (self.winfo_screenheight() - h) // 2 - 30)}")
        self.transient(parent.winfo_toplevel())
        self.grab_set()
        self.param_rows, self._actual, self._limpio = [], None, None
        self._build_ui()
        nombres = list(config["micro_formats"])
        if nombres:
            self._abrir(inicial if inicial in nombres else nombres[0])
        self.protocol("WM_DELETE_WINDOW", self._cerrar)
        self.bind("<Escape>", lambda e: self._cerrar())
        self.bind("<Control-s>", lambda e: self._save())

    # ------------------------------------------------------------ ventana
    def _build_ui(self):
        abajo = ttk.Frame(self)
        abajo.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=(4, 10))
        self.slbl = ttk.Label(abajo, text="", style="Ok.TLabel")
        self.slbl.pack(side=tk.LEFT)
        ttk.Button(abajo, text="💾 Guardar formato", style="Accent.TButton", command=self._save).pack(side=tk.RIGHT)
        ttk.Button(abajo, text="Cerrar", command=self._cerrar).pack(side=tk.RIGHT, padx=6)

        left = ttk.Frame(self)
        left.pack(side=tk.LEFT, fill=tk.Y, padx=(12, 8), pady=(10, 0))
        ttk.Label(left, text="Formatos", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 4))
        bf = ttk.Frame(left)
        bf.pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 0))
        botones = (("📄 Copiar", self._copiar), ("📋 Pegar", self._pegar), ("⧉ Duplicar", self._duplicar),
                   ("+ Nuevo", self._new), ("🗑 Borrar", self._delete), ("A-Z", self._sort_az),
                   ("▲ Subir", lambda: self._mover(-1)), ("▼ Bajar", lambda: self._mover(1)))
        for i, (t, f) in enumerate(botones):
            ttk.Button(bf, text=t, command=f).grid(row=i // 3, column=i % 3, sticky="ew", padx=1, pady=1)
        for c in range(3):
            bf.columnconfigure(c, weight=1)
        lb = ttk.Frame(left)
        lb.pack(fill=tk.BOTH, expand=True)
        self.listbox = tk.Listbox(lb, width=30, height=8, selectmode=tk.SINGLE, exportselection=False, activestyle="none")
        sb = ttk.Scrollbar(lb, orient="vertical", command=self.listbox.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.listbox.config(yscrollcommand=sb.set)
        self.listbox.bind("<<ListboxSelect>>", self._on_select)
        for tecla, f in (("c", self._copiar), ("v", self._pegar), ("d", self._duplicar)):
            for t in (tecla, tecla.upper()):
                self.listbox.bind(f"<Control-{t}>", lambda e, f=f: (f(), "break")[1])
        self.listbox.bind("<Delete>", lambda e: self._delete())

        right = ttk.Frame(self)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 12), pady=(10, 0))
        top = ttk.Frame(right)
        top.pack(fill=tk.X, pady=(0, 6))
        self.nombre_var, self.desc_var, self.tipo_var = tk.StringVar(), tk.StringVar(), tk.StringVar(value="simple")
        ttk.Label(top, text="Nombre:").grid(row=0, column=0, sticky=tk.E, padx=(0, 5))
        self.e_nombre = ttk.Entry(top, textvariable=self.nombre_var, width=26)
        self.e_nombre.grid(row=0, column=1, sticky=tk.W)
        ttk.Label(top, text="Tipo:").grid(row=0, column=2, sticky=tk.E, padx=(14, 5))
        ttk.Combobox(top, textvariable=self.tipo_var, values=["simple", "camerican", "n_series"], state="readonly",
                     width=12).grid(row=0, column=3, sticky=tk.W)
        ttk.Label(top, text="Descripción:").grid(row=1, column=0, sticky=tk.E, padx=(0, 5), pady=4)
        ttk.Entry(top, textvariable=self.desc_var, width=40).grid(row=1, column=1, columnspan=3, sticky="ew")

        pb = ttk.Frame(right)
        pb.pack(side=tk.BOTTOM, fill=tk.X, pady=4)
        ttk.Button(pb, text="+ Parámetro", command=self._add_row).pack(side=tk.LEFT)
        ttk.Button(pb, text="📄 Copiar marcados", command=self._copiar_params).pack(side=tk.LEFT, padx=(12, 4))
        self.b_pegar_p = ttk.Button(pb, text="📋 Pegar parámetros", command=self._pegar_params)
        self.b_pegar_p.pack(side=tk.LEFT)
        ttk.Label(pb, text="Marca filas con la casilla para llevarlas a otro formato.", style="Nota.TLabel").pack(
            side=tk.LEFT, padx=10)
        cf = ttk.Frame(right)
        cf.pack(fill=tk.BOTH, expand=True)
        # Los títulos van fuera de la zona que se desplaza: así nunca se pierden al bajar
        self.hcanvas = tk.Canvas(cf, highlightthickness=0, height=10)
        self.hcanvas.pack(side=tk.TOP, fill=tk.X)
        self.hsf = ttk.Frame(self.hcanvas)
        self.hcanvas.create_window((0, 0), window=self.hsf, anchor="nw")
        self.titulos = {}
        for i, (k, titulo, ancho) in enumerate(self.COLS, 2):
            t = self.titulos[k] = ttk.Label(self.hsf, text=titulo, font=("Segoe UI", 8, "bold"),
                                            justify=tk.LEFT if ancho else tk.CENTER)
            t.grid(row=0, column=i, sticky="sw" if ancho else "s", padx=3)
        self.sbx = ttk.Scrollbar(cf, orient="horizontal", command=self._mover_x)
        self.pcanvas = tk.Canvas(cf, highlightthickness=0, height=60)
        sb = ttk.Scrollbar(cf, orient="vertical", command=self.pcanvas.yview)
        self.psf = ttk.Frame(self.pcanvas)
        self.psf.columnconfigure(len(self.COLS) + 1, weight=1)      # los sinónimos ocupan lo que sobra
        self._id_filas = self.pcanvas.create_window((0, 0), window=self.psf, anchor="nw")
        self.psf.bind("<Configure>", lambda e: self._alinear())
        self.pcanvas.bind("<Configure>", lambda e: self._alinear())
        self.pcanvas.configure(yscrollcommand=sb.set, xscrollcommand=self.sbx.set)
        sb.pack(side="right", fill="y")
        self.pcanvas.pack(side="left", fill="both", expand=True)
        self.tipo_var.trace_add("write", lambda *_: self._ver_n5())

        def rueda(e):
            if self.pcanvas.yview() != (0.0, 1.0):
                self.pcanvas.yview_scroll(int(-e.delta / 120), "units")
            return "break"
        self.bind("<MouseWheel>", rueda)
        self._refresh_list()

    def _mover_x(self, *a):
        self.pcanvas.xview(*a)
        self._titulos_a_su_lugar()

    def _alinear(self):
        """Cada título encima de su columna, con cualquier tema, zoom o tamaño de ventana."""
        for i, (k, _, _a) in enumerate(self.COLS, 2):     # la columna nunca más angosta que su título
            visible = self.titulos[k].winfo_manager()
            self.psf.columnconfigure(i, minsize=self.titulos[k].winfo_reqwidth() + 6 if visible else 0)
        ancho = max(self.pcanvas.winfo_width(), self.psf.winfo_reqwidth())
        self.pcanvas.itemconfigure(self._id_filas, width=ancho)
        self.pcanvas.configure(scrollregion=(0, 0, ancho, self.psf.winfo_reqheight()))
        if self.psf.winfo_reqwidth() > self.pcanvas.winfo_width() > 1:
            if not self.sbx.winfo_manager():
                self.sbx.pack(side=tk.BOTTOM, fill=tk.X, before=self.hcanvas)
        elif self.sbx.winfo_manager():
            self.sbx.pack_forget()
        self.after_idle(self._titulos_a_su_lugar)      # recién ahí las filas tienen su tamaño definitivo

    def _titulos_a_su_lugar(self):
        if not self.winfo_exists():
            return
        izq, ancho, alto = self.pcanvas.canvasx(0), self.psf.winfo_width(), self.hsf.winfo_reqheight()
        for i in range(len(self.COLS) + 2):
            self.hsf.columnconfigure(i, minsize=self.psf.grid_bbox(i, 0)[2] if self.param_rows else 0)
        # los títulos tienen un poco más de ancho que las filas (la barra vertical): se compensa al desplazar
        total = ancho + max(0, self.hcanvas.winfo_width() - self.pcanvas.winfo_width())
        self.hcanvas.configure(height=alto, scrollregion=(0, 0, total, alto))
        self.hcanvas.xview_moveto(izq / total)

    def _ver_n5(self):
        """La casilla n=5 solo cuenta en los formatos n_series: en los demás no se muestra."""
        for w in [self.titulos["n_series"]] + [r["_n5"] for r in self.param_rows]:
            w.grid() if self.tipo_var.get() == "n_series" else w.grid_remove()
        self.after_idle(lambda: self.winfo_exists() and self._alinear())

    # ------------------------------------------------------------ datos
    def _leer(self):
        """El formato tal como está escrito en pantalla."""
        params = []
        for rv in self.param_rows:
            p = {k: (v.get().strip() if isinstance(v.get(), str) else v.get()) for k, v in rv.items() if k not in ("marca", "_n5")}
            if not p["spec"]:
                p.pop("spec")
            if p["nombre"] or p["clave"]:
                params.append(p)
        return {"tipo": self.tipo_var.get(), "descripcion": self.desc_var.get(), "parametros": params}

    def _mostrar(self, nombre, fmt, guardado=True):
        self.nombre_var.set(nombre)
        self.tipo_var.set(fmt.get("tipo", "simple"))
        self.desc_var.set(fmt.get("descripcion", ""))
        self._filas(fmt.get("parametros", []))
        self._actual = nombre if guardado else None
        self._limpio = (nombre, self._leer()) if guardado else None

    def _filas(self, params):
        for w in self.psf.winfo_children():
            w.destroy()
        self.param_rows = []
        self.pcanvas.yview_moveto(0)
        for p in params:
            self._add_row(p)

    def _add_row(self, param=None):
        param, i = param or {}, len(self.param_rows)
        rv = {"marca": tk.BooleanVar(value=False)}
        ttk.Checkbutton(self.psf, variable=rv["marca"]).grid(row=i, column=0)
        # la ✕ va al principio: a la derecha quedaba fuera de la vista en pantallas chicas
        ttk.Button(self.psf, text="✕", width=2, command=lambda: self._remove_row(rv)).grid(row=i, column=1, padx=(0, 3))
        for c, (k, _, ancho) in enumerate(self.COLS, 2):
            if ancho:
                rv[k] = tk.StringVar(value=param.get(k, "") or "")
                ttk.Entry(self.psf, textvariable=rv[k], width=ancho).grid(row=i, column=c, padx=2, pady=1, sticky="ew")
            else:
                rv[k] = tk.BooleanVar(value=bool(param.get(k, False)))
                cb = ttk.Checkbutton(self.psf, variable=rv[k])
                cb.grid(row=i, column=c, padx=6)
                if k == "n_series":
                    rv["_n5"] = cb
        self.param_rows.append(rv)
        self._ver_n5()

    def _remove_row(self, rv):
        self._filas([{k: v.get() for k, v in r.items() if k != "_n5"} for r in self.param_rows if r is not rv])

    def _refresh_list(self, elegir=None):
        self.listbox.delete(0, tk.END)
        for i, n in enumerate(config["micro_formats"]):
            self.listbox.insert(tk.END, n)
            if n == elegir:
                self.listbox.selection_set(i)
                self.listbox.see(i)

    def _avisar(self, texto, bien=True):
        self.slbl.configure(text=texto, style="Ok.TLabel" if bien else "Aviso.TLabel")

    def _sin_guardar(self):
        if self._limpio is None:
            return bool(self.param_rows)
        return (self.nombre_var.get(), self._leer()) != self._limpio

    def _puede_salir(self):
        """Pregunta qué hacer con los cambios sin guardar. False = quedarse."""
        if not self._sin_guardar():
            return True
        r = messagebox.askyesnocancel("Formatos", f"'{self.nombre_var.get()}' tiene cambios sin guardar.\n\n¿Guardarlos?",
                                      parent=self)
        return False if r is None else self._save() if r else True

    def _abrir(self, nombre):
        self._mostrar(nombre, config["micro_formats"][nombre])
        self._refresh_list(nombre)

    def _on_select(self, _e=None):
        sel = self.listbox.curselection()
        if not sel or self.listbox.get(sel[0]) == self._actual:
            return
        nombre = self.listbox.get(sel[0])
        if self._puede_salir():
            self._abrir(nombre)
        else:
            self._refresh_list(self._actual)

    def _cerrar(self):
        if self._puede_salir():
            self.destroy()

    # ------------------------------------------------------------ acciones
    def _libre(self, base):
        """'Sysco' -> 'Sysco (copia)', 'Sysco (copia 2)'…"""
        n, nombre = 1, f"{base} (copia)"
        while nombre in config["micro_formats"]:
            n += 1
            nombre = f"{base} (copia {n})"
        return nombre

    def _copiar(self):
        if self.param_rows:
            MicroFormatEditor._copiado = (self.nombre_var.get().strip(), copy.deepcopy(self._leer()))
            self._avisar(f"Copiado: {self._copiado[0]}. Pégalo para crear otro formato igual.")

    def _pegar(self):
        if not self._copiado:
            self._avisar("Primero copia un formato.", False)
        elif self._puede_salir():
            base, fmt = self._copiado
            nombre = self._libre(base)
            config["micro_formats"][nombre] = copy.deepcopy(fmt)
            save_config(config)
            self._abrir(nombre)
            self._avisar(f"✔ Creado '{nombre}'. Escribe el nombre nuevo y guarda.")
            self.e_nombre.focus_set()
            self.e_nombre.select_range(0, tk.END)

    def _duplicar(self):
        if self.param_rows:
            previo = self._copiado
            self._copiar()
            self._pegar()
            MicroFormatEditor._copiado = previo

    def _copiar_params(self):
        marcados = [r["marca"].get() for r in self.param_rows]
        if not any(marcados):
            self._avisar("Marca con la casilla los parámetros que quieres copiar.", False)
            return
        params = [{k: v.get() for k, v in r.items() if k not in ("marca", "_n5")} for r, m in zip(self.param_rows, marcados) if m]
        MicroFormatEditor._params = (self.nombre_var.get(), params)
        self._avisar("Copiados: " + ", ".join(p["nombre"] for p in params) + ". Abre otro formato y pégalos.")

    def _pegar_params(self):
        if not self._params:
            self._avisar("Primero marca y copia parámetros.", False)
            return
        ya = {r["clave"].get().strip() for r in self.param_rows}
        nuevos = [p for p in self._params[1] if p["clave"] not in ya]
        for p in nuevos:
            self._add_row(p)
        rep = len(self._params[1]) - len(nuevos)
        self._avisar((f"Agregados: {', '.join(p['nombre'] for p in nuevos)}. Falta guardar." if nuevos else
                      "Este formato ya tenía esos parámetros.") + (f" ({rep} ya estaban)" if rep and nuevos else ""), bool(nuevos))

    def _save(self):
        nombre, fmt = self.nombre_var.get().strip(), self._leer()
        if not nombre or not fmt["parametros"]:
            messagebox.showwarning("Formatos", "El formato necesita un nombre y al menos un parámetro.", parent=self)
            return False
        for p in fmt["parametros"]:
            p["nombre"] = p["nombre"] or p["clave"]
            p["clave"] = p["clave"] or re.sub(r"\W+", "", p["nombre"].title())
        claves = [p["clave"] for p in fmt["parametros"]]
        repetidas = sorted({c for c in claves if claves.count(c) > 1})
        if repetidas:
            messagebox.showwarning("Formatos", "Hay claves repetidas: " + ", ".join(repetidas) +
                                   ".\nCada parámetro necesita una clave distinta.", parent=self)
            return False
        formatos = config["micro_formats"]
        if nombre != self._actual and nombre in formatos and not messagebox.askyesno(
                "Formatos", f"Ya existe '{nombre}'. ¿Reemplazarlo?", parent=self, default="no"):
            return False
        renombra = False
        if self._actual and nombre != self._actual:
            usado = [e["keyword"] for m in ("client_map", "brand_map") for e in config.get(m, []) if e["formato"] == self._actual]
            r = True if "(copia" in self._actual else messagebox.askyesnocancel(
                "Formatos", f"¿Cambiar el nombre de '{self._actual}' a '{nombre}'?\n\nSí = cambia el nombre" +
                (f" (también en: {', '.join(usado)})" if usado else "") +
                ".\nNo = crea uno nuevo y deja el anterior como estaba.", parent=self)
            if r is None:
                return False
            renombra = r
        if renombra:
            viejo = self._actual
            formatos.pop(nombre, None)
            # los embarques y borradores que usaban el nombre anterior siguen el cambio
            config.setdefault("formatos_renombrados", {})[viejo] = nombre
            config["micro_formats"] = {(nombre if k == viejo else k): (fmt if k == viejo else f) for k, f in formatos.items()}
            for m in ("client_map", "brand_map"):
                for e in config.get(m, []):
                    if e["formato"] == viejo:
                        e["formato"] = nombre
            if "(copia" not in viejo:
                config.setdefault("formatos_borrados", []).append(viejo)
        else:
            formatos[nombre] = fmt
        if nombre in config.get("formatos_borrados", []):
            config["formatos_borrados"].remove(nombre)
        config.get("formatos_renombrados", {}).pop(nombre, None)
        save_config(config)
        self._abrir(nombre)
        self._avisar(f"✔ '{nombre}' guardado.")
        return True

    def _new(self):
        if self._puede_salir():
            self._mostrar("Nuevo formato", {}, guardado=False)
            self._refresh_list()
            self._add_row()
            self.e_nombre.focus_set()
            self.e_nombre.select_range(0, tk.END)

    def _delete(self):
        nombre = self._actual
        if not nombre or len(config["micro_formats"]) < 2:
            return
        usado = [e["keyword"] for m in ("client_map", "brand_map") for e in config.get(m, []) if e["formato"] == nombre]
        if messagebox.askyesno("Formatos", f"¿Eliminar '{nombre}'?" + (
                f"\n\nLo usan: {', '.join(usado)}. Esos clientes pasarán a otro formato." if usado else ""), parent=self,
                default="no"):
            config["micro_formats"].pop(nombre, None)
            config.setdefault("formatos_borrados", []).append(nombre)
            save_config(config)
            self._abrir(next(iter(config["micro_formats"])))
            self._avisar(f"'{nombre}' eliminado.")

    def _mover(self, paso):
        claves = list(config["micro_formats"])
        i = claves.index(self._actual) if self._actual in claves else -1
        j = i + paso
        if i < 0 or not 0 <= j < len(claves):
            return
        claves[i], claves[j] = claves[j], claves[i]
        config["micro_formats"] = {k: config["micro_formats"][k] for k in claves}
        save_config(config)
        self._refresh_list(self._actual)

    def _sort_az(self):
        config["micro_formats"] = {k: config["micro_formats"][k] for k in sorted(config["micro_formats"], key=str.lower)}
        save_config(config)
        self._refresh_list(self._actual)


# ============================================================
# EDITOR DE FORMATOS DE CALIDAD
# ============================================================

class QualityFormatEditor(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Editor de Formatos de Calidad (Defectos)")
        self.geometry(f"{Z.px(860)}x{Z.px(580)}")
        self.resizable(True, True)
        self.transient(parent)
        self.grab_set()
        self._build_ui()

    def _build_ui(self):
        main = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        main.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        left = ttk.Frame(main, width=200)
        main.add(left, weight=1)
        ttk.Label(left, text="Formatos:", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W)
        lb_frame = ttk.Frame(left)
        lb_frame.pack(fill=tk.BOTH, expand=True)
        self.listbox = tk.Listbox(lb_frame, width=22, height=18, selectmode=tk.SINGLE)
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lb_scroll = ttk.Scrollbar(lb_frame, orient="vertical", command=self.listbox.yview)
        lb_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox.config(yscrollcommand=lb_scroll.set)
        self.listbox.bind("<<ListboxSelect>>", self._on_select)
        bf = ttk.Frame(left)
        bf.pack(fill=tk.X, pady=5)
        ttk.Button(bf, text="+ Nuevo",  command=self._new,   width=7).pack(side=tk.LEFT, padx=1)
        ttk.Button(bf, text="Borrar",   command=self._delete,width=7).pack(side=tk.LEFT, padx=1)
        ttk.Button(bf, text="Subir",    command=self._move_up,  width=6).pack(side=tk.LEFT, padx=1)
        ttk.Button(bf, text="Bajar",    command=self._move_down,width=6).pack(side=tk.LEFT, padx=1)
        ttk.Button(bf, text="A-Z", command=self._sort_az, width=5).pack(side=tk.LEFT, padx=1)

        right = ttk.Frame(main)
        main.add(right, weight=4)

        top = ttk.Frame(right)
        top.pack(fill=tk.X, pady=5)
        ttk.Label(top, text="Nombre:").grid(row=0, column=0, sticky=tk.W, padx=5)
        self.nombre_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.nombre_var, width=24).grid(row=0, column=1, padx=5)
        ttk.Label(top, text="Columnas:").grid(row=0, column=2, sticky=tk.W, padx=5)
        self.cols_var = tk.StringVar(value="2")
        ttk.Combobox(top, textvariable=self.cols_var,
                     values=["2", "3"], state="readonly", width=6).grid(row=0, column=3, padx=5)
        ttk.Label(top, text="Descripción:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=5)
        self.desc_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.desc_var, width=55).grid(row=1, column=1, columnspan=3, padx=5)

        hdr = ttk.Frame(right)
        hdr.pack(fill=tk.X, padx=5, pady=(4,0))
        ttk.Label(hdr, text="Nombre parámetro", font=("Segoe UI", 8, "bold"),
                  width=28).grid(row=0, column=0, padx=2)
        ttk.Label(hdr, text="Limit (solo col 3)", font=("Segoe UI", 8, "bold"),
                  width=16).grid(row=0, column=1, padx=2)
        ttk.Label(hdr, text="Defecto", font=("Segoe UI", 8, "bold"),
                  width=10).grid(row=0, column=2, padx=2)

        cf = ttk.Frame(right)
        cf.pack(fill=tk.BOTH, expand=True, padx=5)
        self.pcanvas = tk.Canvas(cf, highlightthickness=0)
        sb = ttk.Scrollbar(cf, orient="vertical", command=self.pcanvas.yview)
        self.psf = ttk.Frame(self.pcanvas)
        self.psf.bind("<Configure>",
                      lambda e: self.pcanvas.configure(scrollregion=self.pcanvas.bbox("all")))
        self.pcanvas.create_window((0, 0), window=self.psf, anchor="nw")
        self.pcanvas.configure(yscrollcommand=sb.set)
        self.pcanvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.param_rows = []

        pb = ttk.Frame(right)
        pb.pack(fill=tk.X, padx=5, pady=3)
        ttk.Button(pb, text="+ Agregar parámetro", command=self._add_row).pack(side=tk.LEFT)

        sf2 = ttk.Frame(right)
        sf2.pack(fill=tk.X, padx=5, pady=8)
        ttk.Button(sf2, text="💾 Guardar formato", command=self._save).pack(side=tk.RIGHT)
        self.slbl = ttk.Label(sf2, text="", style="Ok.TLabel")
        self.slbl.pack(side=tk.LEFT)

        self._refresh_list()

    def _refresh_list(self):
        self.listbox.delete(0, tk.END)
        for n in config["quality_formats"]:
            self.listbox.insert(tk.END, n)

    def _on_select(self, event):
        sel = self.listbox.curselection()
        if not sel: return
        name = self.listbox.get(sel[0])
        fmt  = config["quality_formats"].get(name, {})
        self.nombre_var.set(name)
        self.cols_var.set(str(fmt.get("columnas", 2)))
        self.desc_var.set(fmt.get("descripcion", ""))
        for w in self.psf.winfo_children(): w.destroy()
        self.param_rows = []
        for p in fmt.get("parametros", []):
            self._add_row(p)

    def _add_row(self, param=None):
        i = len(self.param_rows)
        rv = {
            "nombre":  tk.StringVar(value=param.get("nombre",  "") if param else ""),
            "limit":   tk.StringVar(value=param.get("limit",   "") if param else ""),
            "defecto": tk.StringVar(value=param.get("defecto", "") if param else ""),
        }
        ttk.Entry(self.psf, textvariable=rv["nombre"],  width=28).grid(row=i, column=0, padx=2, pady=2)
        ttk.Entry(self.psf, textvariable=rv["limit"],   width=16).grid(row=i, column=1, padx=2, pady=2)
        ttk.Entry(self.psf, textvariable=rv["defecto"], width=10).grid(row=i, column=2, padx=2, pady=2)
        ttk.Button(self.psf, text="✕", width=2,
                   command=lambda r=rv: self._remove_row(r)).grid(row=i, column=3, padx=2)
        self.param_rows.append(rv)

    def _remove_row(self, rv):
        self.param_rows.remove(rv)
        for w in self.psf.winfo_children(): w.destroy()
        temp = list(self.param_rows)
        self.param_rows = []
        for p in temp:
            self._add_row({k: v.get() for k, v in p.items()})

    def _new(self):
        self.nombre_var.set("Nuevo Formato")
        self.cols_var.set("2")
        self.desc_var.set("")
        for w in self.psf.winfo_children(): w.destroy()
        self.param_rows = []

    def _move_up(self):
        sel = self.listbox.curselection()
        if not sel or sel[0] == 0: return
        idx = sel[0]
        keys = list(config["quality_formats"].keys())
        keys[idx-1], keys[idx] = keys[idx], keys[idx-1]
        config["quality_formats"] = {k: config["quality_formats"][k] for k in keys}
        save_config(config)
        self._refresh_list()
        self.listbox.selection_set(idx - 1)
        self.listbox.see(idx - 1)

    def _move_down(self):
        sel = self.listbox.curselection()
        keys = list(config["quality_formats"].keys())
        if not sel or sel[0] >= len(keys) - 1: return
        idx = sel[0]
        keys[idx], keys[idx+1] = keys[idx+1], keys[idx]
        config["quality_formats"] = {k: config["quality_formats"][k] for k in keys}
        save_config(config)
        self._refresh_list()
        self.listbox.selection_set(idx + 1)
        self.listbox.see(idx + 1)

    def _sort_az(self):
        keys = sorted(config["quality_formats"].keys(), key=lambda x: x.lower())
        config["quality_formats"] = {k: config["quality_formats"][k] for k in keys}
        save_config(config)
        self._refresh_list()    

    def _delete(self):
        sel = self.listbox.curselection()
        if not sel: return
        name = self.listbox.get(sel[0])
        if messagebox.askyesno("Eliminar", f"Eliminar formato '{name}'?"):
            config["quality_formats"].pop(name, None)
            config.setdefault("formatos_borrados", []).append(name)
            save_config(config)
            self._refresh_list()

    def _save(self):
        name = self.nombre_var.get().strip()
        if not name:
            messagebox.showwarning("Error", "El nombre no puede estar vacío.")
            return
        params = []
        for rv in self.param_rows:
            p = {k: v.get() for k, v in rv.items()}
            if p["nombre"].strip():
                params.append(p)
        if name in config.get("formatos_borrados", []):
            config["formatos_borrados"].remove(name)
        config["quality_formats"][name] = {
            "columnas":    int(self.cols_var.get()),
            "descripcion": self.desc_var.get(),
            "parametros":  params,
        }
        save_config(config)
        self._refresh_list()
        self.slbl.config(text=f"✔ Formato '{name}' guardado.")


# ============================================================
# SELECTOR DE PRODUCTOS DEL PACKING LIST
# ============================================================

def resumen_productos(products):
    """{producto: (lotes_unicos, total_cajas)} a partir de las filas extraídas del PDF."""
    res = {}
    for p in products:
        lotes, cajas = res.get(p["producto"], ([], 0.0))
        if p["lote"] not in lotes:
            lotes.append(p["lote"])
        try:
            cajas += float(p["cantidad"])
        except (TypeError, ValueError):
            pass
        res[p["producto"]] = (lotes, cajas)
    return res


class ProductSelectorDialog(tk.Toplevel):
    """Permite elegir qué productos del PL cargar. self.result = lista elegida o None si se cancela."""

    def __init__(self, parent, productos, resumen, preseleccion=None):
        super().__init__(parent)
        self.title("Elegir productos del Packing List")
        self.transient(parent)
        self.resizable(True, True)
        self.result = None
        preseleccion = set(preseleccion) if preseleccion else set(productos)

        ttk.Label(self, text="¿Qué productos quieres cargar?",
                  font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, padx=12, pady=(12, 6))

        self.var_todos = tk.BooleanVar(value=len(preseleccion) == len(productos))
        ttk.Checkbutton(self, text="Todos los productos", variable=self.var_todos,
                        command=self._toggle_todos).pack(anchor=tk.W, padx=12)
        ttk.Separator(self).pack(fill=tk.X, padx=12, pady=6)

        body = ttk.Frame(self)
        body.pack(fill=tk.BOTH, expand=True, padx=12)
        self.vars = {}
        for i, prod in enumerate(productos):
            lotes, cajas = resumen.get(prod, ([], 0))
            v = tk.BooleanVar(value=prod in preseleccion)
            self.vars[prod] = v
            ttk.Checkbutton(body, text=prod, variable=v, command=self._sync_todos).grid(
                row=i * 2, column=0, sticky=tk.W, pady=(4, 0))
            ttk.Button(body, text="⚡ Solo este", style="Small.TButton",
                       command=lambda p=prod: self._solo(p)).grid(row=i * 2, column=1, padx=(10, 0), sticky=tk.E)
            ttk.Label(body, text=f"    Lotes: {', '.join(lotes)}  ·  {int(cajas)} cajas",
                      font=("Segoe UI", 8, "italic")).grid(row=i * 2 + 1, column=0, sticky=tk.W)
        body.columnconfigure(0, weight=1)

        btns = ttk.Frame(self)
        btns.pack(fill=tk.X, padx=12, pady=12)
        ttk.Button(btns, text="Cargar seleccionados", style="Accent.TButton",
                   command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(btns, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)

        self.bind("<Return>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
            y = parent.winfo_rooty() + 80
            self.geometry(f"+{max(0, x)}+{max(0, y)}")
        except Exception:
            pass
        self.grab_set()

    def _toggle_todos(self):
        for v in self.vars.values():
            v.set(self.var_todos.get())

    def _sync_todos(self):
        self.var_todos.set(all(v.get() for v in self.vars.values()))

    def _solo(self, prod):
        self.result = [prod]
        self.destroy()

    def _ok(self):
        elegidos = [p for p, v in self.vars.items() if v.get()]
        if not elegidos:
            messagebox.showwarning("Sin productos", "Marca al menos un producto.", parent=self)
            return
        self.result = elegidos
        self.destroy()
