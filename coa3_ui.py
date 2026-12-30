"""Generador COA (oficial desde v3.0) — pestaña del programa y sus ventanas.

Flujo: Cargar PL → (primera vez) elegir ficha por producto → Calidad → Microbiología → Generar PDF + Word.
"""
from __future__ import annotations

import os
import re
import shutil
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import coa3_control as C
import coa3_doc as D
import coa3_registro as R
import coa3_specs as S
import coa3_tablas as T
import coa3_ventanas as W
import coa_tema as Z
from coa_config import config
from coa_detect import _detect_micro_format, canonical_client
from coa_dialogs import MicrobiologyInputDialog, register_arrow_nav
from coa_export import carpeta_embarque
from coa_pdf import extract_data_from_pdf
from coa_storage import load_micro_history, save_micro_history_record

CAMPOS_EMBARQUE = [("cliente", "Cliente"), ("embarque", "N° embarque"), ("po", "PO"),
                   ("contenedor", "Contenedor"), ("sello", "Sello"), ("recorder", "Termógrafo"),
                   ("load_type", "Carga")]


def _limpio(nombre):
    return re.sub(r'[\\/*?:"<>|]+', "", nombre).strip()[:90]


def _centrar(win, parent, w, h, escalar=True):
    if escalar:
        w, h = Z.px(w), Z.px(h)
    w, h = min(w, win.winfo_screenwidth() - 20), min(h, win.winfo_screenheight() - 90)
    win.update_idletasks()
    try:
        x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
    except tk.TclError:
        x = y = 50
    x = min(max(0, x), max(0, win.winfo_screenwidth() - w - 10))
    y = min(max(0, y), max(0, win.winfo_screenheight() - h - 80))
    win.geometry(f"{w}x{h}+{x}+{y}")


def _tabla(parent, columnas, alto=16, modo="browse", estirar=(), **pack):
    """Treeview con barra de desplazamiento. columnas: [(id, título, ancho)]."""
    marco = ttk.Frame(parent)
    marco.pack(fill=tk.BOTH, expand=True, **pack)
    tv = ttk.Treeview(marco, columns=[c[0] for c in columnas], show="headings", selectmode=modo,
                      height=alto if alto <= 10 else 5)      # crece con la ventana, sin empujar los botones de abajo
    for c, t, w in columnas:
        tv.heading(c, text=t)
        tv.column(c, width=Z.px(w), minwidth=Z.px(35), anchor=tk.W, stretch=not estirar or c in estirar)
    sb = ttk.Scrollbar(marco, orient=tk.VERTICAL, command=tv.yview)
    sb.pack(side=tk.RIGHT, fill=tk.Y)
    tv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    tv.configure(yscrollcommand=sb.set)
    return tv


def _buscador(parent, var, al_cambiar, ancho=34):
    """Casilla de búsqueda: filtra al dejar de escribir."""
    ttk.Label(parent, text="🔎 Buscar:").pack(side=tk.LEFT)
    e = ttk.Entry(parent, textvariable=var, width=ancho)
    e.pack(side=tk.LEFT, padx=(4, 0))
    ttk.Button(parent, text="✕", width=2, command=lambda: (var.set(""), e.focus_set())).pack(side=tk.LEFT, padx=(2, 0))
    espera = {"job": None}

    def filtrar():
        espera["job"] = None
        al_cambiar()

    def cambio(*_):
        if espera["job"]:
            e.after_cancel(espera["job"])
        espera["job"] = e.after(180, filtrar)

    def aplicar_ya():
        """Si queda una búsqueda pendiente, la hace ahora (Enter apenas se termina de escribir)."""
        if espera["job"]:
            e.after_cancel(espera["job"])
            filtrar()
    e.aplicar_ya = aplicar_ya
    var.trace_add("write", cambio)
    return e


def _filtro(parent, titulo, var, valores, al_cambiar, ancho=18):
    ttk.Label(parent, text=titulo).pack(side=tk.LEFT, padx=(10, 3))
    cb = ttk.Combobox(parent, textvariable=var, values=valores, state="readonly", width=ancho)
    cb.pack(side=tk.LEFT)
    cb.bind("<<ComboboxSelected>>", lambda e: al_cambiar())
    return cb


def _atajos_lista(win, entrada, tv, al_elegir=None):
    """Esc cierra, Ctrl+F va a la búsqueda, ↓ baja a la tabla, Enter y doble clic eligen la fila."""
    win.bind("<Escape>", lambda e: win.destroy())
    win.bind("<Control-f>", lambda e: (entrada.focus_set(), entrada.select_range(0, tk.END)))

    def bajar(_e):
        entrada.aplicar_ya()
        hijos = tv.get_children()
        if hijos:
            if not tv.selection():
                tv.selection_set(hijos[0])
            tv.focus_set()
            tv.focus(tv.selection()[0])
        return "break"
    entrada.bind("<Down>", bajar)
    if al_elegir:
        entrada.bind("<Return>", lambda e: (entrada.aplicar_ya(), al_elegir()))
        tv.bind("<Return>", lambda e: al_elegir())
        tv.bind("<Double-1>", lambda e: al_elegir() if T.en_fila(tv, e) else None)
    entrada.focus_set()


def _salida_segura(win, leer, que):
    """Cancelar, Esc o la X preguntan antes de perder lo digitado. leer() devuelve el contenido actual."""
    inicial = leer()

    def salir():
        if leer() == inicial or messagebox.askyesno(
                que, "Hay cambios sin guardar.\n\n¿Cerrar y perderlos?", parent=win, default="no"):
            win.destroy()
    win.protocol("WM_DELETE_WINDOW", salir)
    win.bind("<Escape>", lambda e: salir())
    return salir


def _rueda(win, canvas):
    """La rueda del mouse mueve la lista en toda la ventana."""
    def mover(e):
        if canvas.yview() != (0.0, 1.0):
            canvas.yview_scroll(int(-e.delta / 120), "units")
        return "break"
    win.bind("<MouseWheel>", mover)


def calidad_desde_ficha(ficha, resultados):
    """Calidad con los límites de 'ficha', conservando los resultados ya digitados con el mismo parámetro.

    Devuelve (calidad, [parámetros con resultado que la ficha nueva no tiene]).
    """
    editados, orden, mix = ficha.get("limites_editados", {}) or {}, [], False
    base = [("°Brix", ficha.get("brix", ""), None), ("pH", ficha.get("ph", ""), None)]
    for d in S.defectos_para_coa(ficha):
        lim = editados.get(d["parametro"], d["limite"])
        prom, es_prom = S.promedio_limite(lim)
        mix = mix or es_prom
        base.append((d["parametro"], prom, lim))
    quedan = {k: v for k, v in resultados.items() if str(v or "").strip()}
    for n, lim, orig in base:
        orden.append({"parametro": n, "limite": lim, "resultado": quedan.pop(n, ""), "orig": lim if orig is None else orig})
    dato = {o["parametro"]: {"limite": o["limite"], "resultado": o["resultado"]} for o in orden}
    return ({"filas": [{k: o[k] for k in ("parametro", "limite", "resultado")} for o in orden[2:]],
             "brix": dato["°Brix"], "ph": dato["pH"], "nota_mix": mix, "orden": orden,
             "ficha": ficha.get("codigo"), "ficha_asignada": ficha.get("codigo")}, sorted(quedan))


def formatos_con_alias():
    """Formatos por nombre, incluidos los nombres antiguos de los que se renombraron."""
    f = config["micro_formats"]
    ren = config.get("formatos_renombrados", {})
    return {**{v: f[R.formato_vigente(v, f, ren)] for v in ren if R.formato_vigente(v, f, ren)}, **f}


def armar_modelo(store, est, producto, coa_no="", fecha=None):
    """El COA de un producto, tal como saldría impreso, a partir del estado de un embarque o de un borrador."""
    nombre = est.get("formatos", {}).get(producto, "")
    cal = est.get("calidad", {}).get(producto) or {"filas": [], "brix": {}, "ph": {}}
    m = D.construir_modelo(
        store=store, info={k: str(v or "").strip() for k, v in est.get("info", {}).items()}, producto=producto,
        lotes=est.get("lotes", {}).get(producto) or [], ficha=store.ficha_de(producto), formato_nombre=nombre,
        formato=formatos_con_alias().get(nombre, {"tipo": "simple", "parametros": []}),
        micro_resultados=est.get("micro", {}).get(producto, {}),
        calidad=cal["filas"], brix=cal["brix"], ph=cal["ph"], coa_no=coa_no, fecha_emision=fecha,
        extras=est.get("extras", []), nota_mix=cal.get("nota_mix", False))
    return aplicar_opciones(m, est.get("opciones", {}).get(producto))


def _carpeta_ficha(f):
    return re.split(r"[\\/]", f.get("archivo", "") or "")[0]


def _calza_filtros(f, busqueda, carpeta, tipo):
    if carpeta not in ("", "Todas") and _carpeta_ficha(f) != carpeta:
        return False
    if tipo not in ("", "Todos") and bool(f.get("organico")) != (tipo == "Orgánico"):
        return False
    return T.calza(busqueda, f["codigo"], f.get("producto", ""), f.get("archivo", ""))


def _carpetas(store):
    return ["Todas"] + sorted({_carpeta_ficha(f) for f in store.fichas.values()} - {""}, key=S.fold)


def _abrir(parent, ruta, que="el archivo"):
    if not ruta or not os.path.exists(ruta):
        messagebox.showinfo("Abrir", f"No encontré {que}:\n{ruta or '(sin ruta)'}", parent=parent)
        return
    try:
        os.startfile(ruta)  # type: ignore[attr-defined]
    except Exception as e:
        messagebox.showinfo("Abrir", f"{ruta}\n({e})", parent=parent)


def _abrir_ficha_pdf(parent, store, codigo):
    f = store.fichas.get(codigo) or {}
    raiz = store.ajustes.get("carpeta_fichas") or S.AJUSTES_DEFAULT["carpeta_fichas"]
    ruta = os.path.normpath(os.path.join(raiz, f["archivo"])) if f.get("archivo") else ""
    _abrir(parent, ruta, f"el PDF de la ficha {codigo}")


# =====================================================================
# PESTAÑA
# =====================================================================


def _miles_es(x):
    """Número con punto de miles, como se lee en Chile: 4560 -> '4.560'."""
    try:
        return f"{float(x):,.0f}".replace(",", ".")
    except (TypeError, ValueError):
        return str(x)

class TabCOANuevo(ttk.Frame):
    def __init__(self, parent, root):
        super().__init__(parent)
        self.root = root
        self.store = S.Store()
        self.pl_path = ""
        self.productos = []          # nombres de producto en orden
        self.lotes = {}              # producto -> lista de lotes agrupados
        self.formatos = {}           # producto -> nombre de formato micro
        self.calidad = {}            # producto -> {"filas": [...], "brix": {}, "ph": {}, "nota_mix": bool}
        self.micro = {}              # producto -> {lote: {clave: valor}}
        self.extras = []             # [(etiqueta, valor)] campos adicionales del embarque
        self.opciones = {}           # producto -> pesticidas / organoléptico / micro (OpcionesDialog)
        self.sin_ficha = set()       # productos que se hacen sin ficha (COA manual)
        self.vars_emb = {}
        self.total_pl = None         # cajas que declara el PL, para comprobar que nada se pierda en el camino
        self._alertas = {}           # (producto, ficha) -> alerta de ficha dudosa ya calculada
        self._cargando = False
        self._job_guardar = None
        instalar_copiar_pegar(root)
        self._build()
        for v in list(self.vars_emb.values()) + [self.var_fecha]:
            v.trace_add("write", lambda *a: self._autoguardar())
        self.after(4000, lambda: threading.Thread(target=self._respaldo_diario, daemon=True).start())

    @staticmethod
    def _respaldo_diario():
        try:
            C.respaldo_diario()
        except Exception:
            import logging
            logging.error("No se pudo hacer el respaldo diario", exc_info=True)

    # ------------------------------------------------------------ UI
    def _build(self):
        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=12, pady=(10, 4))
        ttk.Button(top, text="📄 Cargar PL…", command=self.cargar_pl).pack(side=tk.LEFT)
        ttk.Label(top, text="o N° embarque:").pack(side=tk.LEFT, padx=(6, 2))
        self.var_npl = tk.StringVar()
        e_npl = ttk.Entry(top, textvariable=self.var_npl, width=9)
        e_npl.pack(side=tk.LEFT)
        e_npl.bind("<Return>", lambda e: self.cargar_pl_numero())
        ttk.Button(top, text="🔎", width=3, command=self.cargar_pl_numero).pack(side=tk.LEFT, padx=(2, 8))
        ttk.Button(top, text="✍ COA manual (sin PL)", command=self.nuevo_manual).pack(side=tk.LEFT, padx=4)
        self.lbl_pl = ttk.Label(top, text="Sin PL cargado", style="Nota.TLabel")
        self.lbl_pl.pack(side=tk.LEFT, padx=8)
        mb = ttk.Menubutton(top, text="☰ Más", style="Menu.TMenubutton")
        self.menu_mas = tk.Menu(mb, tearoff=0)
        self.menu_mas.add_command(label="🔎  Buscar un lote", command=lambda: self.wait_window(W.BuscarLoteDialog(self)))
        self.menu_mas.add_command(label="🔁  Comparar con otro PL", command=self.comparar_pl)
        self.menu_mas.add_command(label="💾  Respaldos", command=self.abrir_respaldos)
        self.menu_mas.add_separator()
        self.menu_mas.add_command(label="📐  Reglas por cliente", command=self.abrir_reglas)
        self.menu_mas.add_command(label="🧫  Formatos de microbiología", command=self.abrir_formatos)
        self.menu_mas.add_command(label="⚙  Ajustes del COA", command=self.abrir_ajustes)
        self.menu_tema = tk.Menu(self.menu_mas, tearoff=0)
        self.menu_mas.add_separator()
        self.menu_mas.add_cascade(label="🎨  Tema de colores", menu=self.menu_tema)
        mb.configure(menu=self.menu_mas)
        mb.pack(side=tk.RIGHT)
        ttk.Button(top, text="📚 Fichas", command=self.abrir_fichas).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="📒 Registro", command=self.abrir_registro).pack(side=tk.RIGHT)
        ttk.Button(top, text="📂 Borradores", command=self.abrir_borradores).pack(side=tk.RIGHT, padx=4)

        emb = ttk.LabelFrame(self, text=" Datos del embarque (los campos vacíos no se imprimen) ")
        emb.pack(fill=tk.X, padx=12, pady=8)
        for i, (k, etq) in enumerate(CAMPOS_EMBARQUE):
            ttk.Label(emb, text=etq).grid(row=i // 3, column=(i % 3) * 2, sticky=tk.E, padx=(8, 3), pady=3)
            v = tk.StringVar()
            ttk.Entry(emb, textvariable=v, width=22).grid(row=i // 3, column=(i % 3) * 2 + 1, sticky=tk.W, pady=3)
            self.vars_emb[k] = v
        n = len(CAMPOS_EMBARQUE)
        ttk.Label(emb, text="Fecha emisión").grid(row=n // 3, column=(n % 3) * 2, sticky=tk.E, padx=(8, 3))
        self.var_fecha = tk.StringVar(value=datetime.now().strftime("%d-%m-%Y"))
        ttk.Entry(emb, textvariable=self.var_fecha, width=22).grid(row=n // 3, column=(n % 3) * 2 + 1, sticky=tk.W)
        self.btn_extras = ttk.Button(emb, text="+ Extras (0)", command=self.editar_extras)
        self.btn_extras.grid(row=n // 3, column=((n + 1) % 3) * 2 + 1, sticky=tk.W, pady=3)

        prod = ttk.LabelFrame(self, text=" Productos ")
        prod.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)
        acc = ttk.Frame(prod)
        acc.pack(fill=tk.X, padx=6, pady=(6, 0))
        ttk.Button(acc, text="📚 Ficha…", command=self.elegir_ficha).pack(side=tk.LEFT)
        ttk.Button(acc, text="🗂 Lotes…", command=self.editar_lotes).pack(side=tk.LEFT, padx=3)
        ttk.Button(acc, text="📝 Calidad…", command=self.abrir_calidad).pack(side=tk.LEFT)
        ttk.Button(acc, text="🔬 Formato…", command=self.elegir_formato).pack(side=tk.LEFT, padx=3)
        ttk.Button(acc, text="🧫 Micro…", command=self.abrir_micro).pack(side=tk.LEFT)
        ttk.Button(acc, text="⚙ Opciones COA…", command=self.abrir_opciones).pack(side=tk.LEFT, padx=3)
        ttk.Button(acc, text="➕ Producto", command=self.agregar_producto).pack(side=tk.LEFT, padx=(12, 3))
        ttk.Button(acc, text="🗑", width=3, command=self.quitar_producto).pack(side=tk.LEFT)
        cols = ("producto", "lotes", "cajas", "ficha", "formato", "calidad", "micro")
        cuerpo = ttk.Frame(prod)
        cuerpo.pack(fill=tk.BOTH, expand=True)
        self.tree = ttk.Treeview(cuerpo, columns=cols, show="headings", height=5, selectmode="browse")
        for c, t, w in (("producto", "Producto", 250), ("lotes", "Lotes", 45), ("cajas", "Cajas", 60),
                        ("ficha", "Ficha técnica", 170), ("formato", "Formato micro", 110),
                        ("calidad", "Calidad", 55), ("micro", "Micro", 50)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=Z.px(w), minwidth=Z.px(40), stretch=c in ("producto", "ficha"),
                             anchor=tk.W if c in ("producto", "ficha", "formato") else tk.CENTER)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(6, 0), pady=6)
        sb = ttk.Scrollbar(cuerpo, orient=tk.VERTICAL, command=self.tree.yview)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=6)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.bind("<Double-1>", self._doble_clic)
        self._colores()
        Z.al_cambiar(self._colores)
        T.hacer_ordenable(self.tree, self._refrescar)

        bot = ttk.Frame(self)
        bot.pack(fill=tk.X, padx=12, pady=(4, 12))
        self.var_pdf = tk.BooleanVar(value=self.store.ajustes.get("formato_pdf", True))
        self.var_docx = tk.BooleanVar(value=self.store.ajustes.get("formato_word", True))
        ttk.Checkbutton(bot, text="PDF", variable=self.var_pdf).pack(side=tk.LEFT)
        ttk.Checkbutton(bot, text="Word (.docx)", variable=self.var_docx).pack(side=tk.LEFT, padx=8)
        self.lbl_estado = ttk.Label(bot, text="", style="Nota.TLabel")
        self.lbl_estado.pack(side=tk.LEFT, padx=12)
        ttk.Button(bot, text="Generar COA(s)…", style="Accent.TButton", command=self.generar).pack(side=tk.RIGHT)
        if getattr(self.store, "aviso_excel", ""):
            self.lbl_estado.configure(text=self.store.aviso_excel, style="Aviso.TLabel")
        if not self.store.fichas:
            self.lbl_estado.configure(
                text="No hay fichas cargadas: usa 📚 Fichas → Agregar fichas desde carpeta.", style="Aviso.TLabel")
        elif not self.lbl_estado.cget("text"):
            try:
                import coa3_revisor as V
                n = len(V.revisar_base(self.store))
                if n:
                    self.lbl_estado.configure(text=f"🧠 {n} límites de fichas para revisar: 📚 Fichas → Revisar límites.",
                                              style="Info.TLabel")
            except Exception:
                pass

    def _colores(self):
        self.tree.tag_configure("listo", foreground=Z.color("ok"))
        self.tree.tag_configure("falta", foreground=Z.color("aviso"))

    # ------------------------------------------------------------ PL / manual
    def cargar_pl(self):
        ini = config.get("pdf_folder") or os.path.expanduser("~")
        path = filedialog.askopenfilename(parent=self, title="Packing list (PDF)", initialdir=ini,
                                          filetypes=[("PDF", "*.pdf")])
        if path:
            self.cargar_pl_ruta(path)

    def cargar_pl_numero(self):
        """Busca el PL por número de embarque en la carpeta de PL y lo carga (si hay varios, pregunta cuál)."""
        texto = self.var_npl.get().strip()
        if not texto:
            messagebox.showinfo("PL", "Escribe el número de embarque, por ejemplo 10191.", parent=self)
            return
        carpeta = config.get("pdf_folder") or ""
        if not os.path.isdir(carpeta):
            messagebox.showwarning("PL", f"No encuentro la carpeta de PL:\n{carpeta or '(sin configurar)'}\n\n"
                                         "Revísala en la pestaña Configuración.", parent=self)
            return
        try:
            hallados = T.buscar_pl(carpeta, texto)
        except OSError as e:
            messagebox.showerror("PL", f"No se pudo leer la carpeta de PL:\n{e}", parent=self)
            return
        if not hallados:
            messagebox.showinfo("PL", f"No hay ningún PL '{texto}' en:\n{carpeta}", parent=self)
            return
        ruta = hallados[0][0]
        if len(hallados) > 1:
            dlg = ElegirPLDialog(self, hallados)
            self.wait_window(dlg)
            ruta = dlg.ruta
        if ruta:
            self.var_npl.set("")
            self.cargar_pl_ruta(ruta)

    def _limpiar(self):
        self.productos, self.lotes, self.formatos = [], {}, {}
        self.calidad, self.micro, self.extras = {}, {}, []
        self.opciones, self.sin_ficha = {}, set()
        self._emitido = ""
        self.total_pl = None
        self._extras_btn()

    def cargar_pl_ruta(self, path):
        try:
            data = extract_data_from_pdf(path)
        except Exception as e:
            messagebox.showerror("PL", f"No se pudo leer el PL:\n{e}", parent=self)
            return
        if not data.get("products"):
            messagebox.showwarning(
                "PL", "No pude reconocer los lotes de este PL: puede venir escaneado como imagen o con otro formato.\n\n"
                      "Mientras tanto puedes hacerlo con ✍ COA manual.", parent=self)
            return
        if self._job_guardar:                      # no perder lo último escrito en el embarque anterior
            self.after_cancel(self._job_guardar)
            self._guardar_ahora()
        self._cargando = True
        try:
            self._cargar_pl_datos(path, data)
        finally:
            self._cargando = False
        self._refrescar()

    def _cargar_pl_datos(self, path, data):
        self._limpiar()
        self.pl_path = path
        info = data["general_info"]
        for k, v in self.vars_emb.items():
            val = info.get(k, "")
            v.set("" if val == "SIN_EMBARQUE" else val)
        venc = D.vencimientos_pl(path)
        vida = int(self.store.reglas.get("vida_util_meses", 24))
        self.productos = list(dict.fromkeys(p["producto"] for p in data["products"]))
        self.lotes = {p: D.agrupar_lotes(data["products"], p, venc, vida) for p in self.productos}
        cliente = info.get("cliente", "")
        self.formatos = {p: _detect_micro_format(cliente, p) for p in self.productos}
        self.lbl_pl.configure(text=os.path.basename(path), style="TLabel")
        self._refrescar()
        if self.tree.get_children():
            self.tree.selection_set(self.tree.get_children()[0])
        cajas = sum(l["cajas"] for v in self.lotes.values() for l in v)
        total_pl = info.get("total_cajas_pl")
        try:
            total_pl = float(total_pl) if total_pl not in (None, "") else None
        except ValueError:
            total_pl = None
        if total_pl is not None and abs(total_pl - cajas) > 0.5:
            messagebox.showwarning(
                "Revisar PL", f"El PL dice {_miles_es(total_pl)} cajas en total, pero leí {_miles_es(cajas)}.\n\n"
                "Puede que falte un lote o un producto. Revisa con 🗂 Lotes… antes de generar.", parent=self)
        self.total_pl = total_pl
        self._decir_cuadre()
        prev = R.leer_borrador(R.clave_borrador(self.vars_emb["embarque"].get(), self.productos))
        if prev and (R.tiene_trabajo(prev) or prev.get("opciones") or prev.get("extras")):
            detalle = "\n".join("• " + self._texto_avance(prev, p) for p in prev.get("productos", [])[:12])
            if messagebox.askyesno(
                    "Borrador", f"Hay trabajo guardado de este embarque ({prev.get('guardado', '')}"
                    + (f", ya emitido el {prev['emitido']}" if prev.get("emitido") else "") + f"):\n\n{detalle}\n\n"
                    "¿Recuperarlo?\n\nSi eliges No, partes de cero y lo anterior queda en 📂 Borradores → Respaldos.",
                    parent=self):
                self._cargar_estado(prev, solo_trabajo=True)
                self._cargando = True
                self._decir_cuadre()              # con los lotes que quedaron, no con los que se leyeron
        if prev and prev.get("emitido"):
            self._emitido = prev["emitido"]
        faltan = [p for p in self.productos if not self.store.ficha_de(p)]
        if faltan:
            self.lbl_estado.configure(text=self.lbl_estado.cget("text") +
                                      f"  {len(faltan)} sin ficha: doble clic en su ficha para elegirla.",
                                      style="Aviso.TLabel")
            if len(self.productos) == 1:
                self.tree.selection_set(self.tree.get_children()[0])
                self.after(150, self.elegir_ficha)

    def _cuadre(self):
        """'' si las cajas son las del PL; si no, qué no cuadra."""
        cajas = sum(l["cajas"] for v in self.lotes.values() for l in v)
        if self.total_pl is None or abs(self.total_pl - cajas) <= 0.5:
            return ""
        return f"El PL dice {_miles_es(self.total_pl)} cajas y aquí hay {_miles_es(cajas)}."

    def _decir_cuadre(self):
        n_lotes = sum(len(v) for v in self.lotes.values())
        cajas = sum(l["cajas"] for v in self.lotes.values() for l in v)
        resumen = f"PL leído: {len(self.productos)} producto(s), {n_lotes} lote(s), {_miles_es(cajas)} cajas."
        mal = self._cuadre()
        self.lbl_estado.configure(text=resumen + (f" ⚠ {mal}" if mal else " ✔ Cuadra con el total del PL." if self.total_pl else ""),
                                  style="Aviso.TLabel" if mal else "Ok.TLabel" if self.total_pl else "Nota.TLabel")

    def comparar_pl(self):
        """Compara los lotes en pantalla con otro PDF (por ejemplo, el PL corregido) y toma los que se elijan."""
        if not self.productos:
            messagebox.showinfo("Comparar PL", "Primero carga el embarque; después elige el PL con el que compararlo.", parent=self)
            return
        path = filedialog.askopenfilename(parent=self, title="PL con el que comparar",
                                          initialdir=config.get("pdf_folder") or os.path.expanduser("~"), filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            data = extract_data_from_pdf(path)
        except Exception as e:
            messagebox.showerror("Comparar PL", f"No se pudo leer el PL:\n{e}", parent=self)
            return
        if not data.get("products"):
            messagebox.showwarning("Comparar PL", "No pude reconocer los lotes de ese PL.", parent=self)
            return
        venc, vida = D.vencimientos_pl(path), int(self.store.reglas.get("vida_util_meses", 24))
        nuevos = {p: D.agrupar_lotes(data["products"], p, venc, vida)
                  for p in dict.fromkeys(x["producto"] for x in data["products"])}
        otro = data["general_info"].get("embarque", "")
        mio = self.vars_emb["embarque"].get().strip()
        difs = C.comparar_lotes(self.lotes, nuevos)
        if not difs:
            messagebox.showinfo("Comparar PL", "Los lotes, cajas, kilos y fechas son iguales.", parent=self)
            return
        dlg = W.CompararDialog(self, difs, "En pantalla", "Otro PL", (
            f"⚠ Ese PL es del embarque {otro} y tienes abierto el {mio}.\n" if otro and mio and otro != mio else "") +
            f"{os.path.basename(path)}: elige, por producto, qué lotes quedan. La calidad y la micro no se tocan.")
        self.wait_window(dlg)
        if not dlg.usar_nuevo:
            return
        for p in dlg.usar_nuevo:
            if nuevos.get(p):
                self.lotes[p] = nuevos[p]
                if p not in self.productos:
                    self.productos.append(p)
                    self.formatos[p] = _detect_micro_format(self._cliente(), p)
        if otro == mio or not otro:
            try:
                self.total_pl = float(data["general_info"].get("total_cajas_pl"))
            except (TypeError, ValueError):
                self.total_pl = None
        quitados = [p for p in dlg.usar_nuevo if not nuevos.get(p)]
        self._refrescar()
        self._decir_cuadre()
        if quitados:
            messagebox.showinfo("Comparar PL", "Estos productos no vienen en el otro PL. Si ya no van, quítalos con 🗑:\n• " +
                                "\n• ".join(quitados), parent=self)

    def abrir_respaldos(self):
        if self._job_guardar:
            self.after_cancel(self._job_guardar)
            self._guardar_ahora()
        dlg = W.RespaldosDialog(self)
        self.wait_window(dlg)
        if dlg.restaurado:
            self._cargando = True                 # que nada de lo que hay en memoria pise lo restaurado
            self.root.destroy()

    def nuevo_manual(self):
        if self.productos and not messagebox.askyesno(
                "COA manual", "Se borrarán los datos cargados en esta pestaña. ¿Continuar?", parent=self):
            return
        self._limpiar()
        self.pl_path = ""
        for v in self.vars_emb.values():
            v.set("")
        self.lbl_pl.configure(text="Modo manual: escribe los datos y agrega el producto", style="Info.TLabel")
        self._refrescar()
        self.agregar_producto()

    def agregar_producto(self):
        nombre = simple_input(self, "Producto", "Nombre del producto (tal como irá en el COA):")
        if not nombre:
            return
        nombre = nombre.strip().upper()
        if nombre in self.productos:
            messagebox.showinfo("Producto", "Ese producto ya está en la lista.", parent=self)
            return
        self.productos.append(nombre)
        self.lotes[nombre] = []
        self.formatos[nombre] = _detect_micro_format(self._cliente(), nombre)
        self._refrescar()
        self.tree.selection_set(str(len(self.productos) - 1))
        self.editar_lotes()
        if not self.store.ficha_de(nombre):
            self.elegir_ficha()

    def quitar_producto(self):
        p = self._producto_sel()
        if p and messagebox.askyesno("Quitar", f"¿Quitar '{p}' de esta pestaña?", parent=self):
            self.productos.remove(p)
            for d in (self.lotes, self.formatos, self.calidad, self.micro, self.opciones):
                d.pop(p, None)
            self.sin_ficha.discard(p)
            self.tree.selection_remove(self.tree.selection())
            self._refrescar()

    def editar_lotes(self):
        p = self._producto_sel()
        if not p:
            return
        dlg = LotesDialog(self, p, self.lotes.get(p, []), int(self.store.reglas.get("vida_util_meses", 24)))
        self.wait_window(dlg)
        if dlg.resultado is not None:
            self.lotes[p] = dlg.resultado
            self._refrescar()

    def editar_extras(self):
        dlg = ExtrasDialog(self, self.extras)
        self.wait_window(dlg)
        if dlg.resultado is not None:
            self.extras = dlg.resultado
            self._extras_btn()
            self._autoguardar()

    def _extras_btn(self):
        self.btn_extras.configure(text=f"+ Extras ({len(self.extras)})")

    def _refrescar(self):
        for p, f in self.formatos.items():        # si el formato cambió de nombre en el editor, se sigue el cambio
            self.formatos[p] = R.formato_vigente(f, config["micro_formats"], config.get("formatos_renombrados")) or f
        sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        completos = {p: self._formato(p) for p in self.productos}
        est = {"calidad": self.calidad, "micro": self.micro, "lotes": self.lotes, "formatos": self.formatos}
        for i, p in enumerate(self.productos):
            f = self.store.ficha_de(p)
            cajas = sum(l["cajas"] for l in self.lotes.get(p, []))
            r, n, lm, nl = R.avance(dict(est, formatos={p: p}), p, completos)
            cal = "—" if not n else "✔" if r == n else f"{r}/{n}"
            mic = "—" if not nl or not any(R._con_dato(x) for x in (self.micro.get(p) or {}).values()) else \
                "✔" if lm == nl else f"{lm}/{nl}"
            fic = (f"{f['codigo']} · {f.get('producto', '')[:30]}" if f else
                   "Sin ficha (manual)" if p in self.sin_ficha else "⚠ elegir ficha")
            if self._alerta_ficha(p, f):
                fic = "⚠ " + fic
            if self._limites_distintos(p):
                cal = "⚠ " + cal
            existe = self.formatos.get(p) in config["micro_formats"]
            self.tree.insert("", tk.END, iid=str(i), values=(p, len(self.lotes.get(p, [])), _miles_es(cajas), fic,
                                                            self.formatos.get(p, "") if existe else "⚠ elegir formato",
                                                            cal, mic),
                             tags=("listo" if existe and cal == mic == "✔" and (f or p in self.sin_ficha) else "falta",))
        if sel and self.tree.exists(sel[0]):
            self.tree.selection_set(sel)
        T.reordenar(self.tree)
        self._autoguardar()

    def _formato(self, p):
        """Formato micro del producto con todo lo que se le pide: también lo que agregan las reglas."""
        return self.store.formato_completo(self._cliente(), p, config["micro_formats"].get(self.formatos.get(p, ""), {}))

    def _alerta_ficha(self, p, f):
        k = (p, (f or {}).get("codigo"), len(self.store.ajustes.get("fichas_ok", [])), len(self.store.fichas))
        if k not in self._alertas:
            try:
                self._alertas[k] = C.alerta_ficha(self.store, self._cliente(), p, f)
            except Exception:
                self._alertas[k] = ""
        return self._alertas[k]

    def _limites_distintos(self, p):
        """Límites de calidad que no son los de la ficha asignada (la ficha o sus límites cambiaron después)."""
        f, c = self.store.ficha_de(p), self.calidad.get(p)
        if not f or not c or c.get("limites_ok") == f["codigo"]:
            return []
        return C.limites_distintos(c, f, calidad_desde_ficha(f, {})[0])

    def actualizar_limites(self, productos, parent=None):
        """Pone los límites de la ficha vigente, conservando los resultados y lo cambiado a mano solo para este COA."""
        avisos = []
        for p in productos:
            c, f = self.calidad[p], self.store.ficha_de(p)
            nueva, perdidos = calidad_desde_ficha(f, {o["parametro"]: o.get("resultado") for o in c["orden"]})
            propios = {o["parametro"]: o["solo_coa"] for o in c["orden"] if o.get("solo_coa")}
            for o in nueva["orden"]:
                if o["parametro"] in propios:
                    o["limite"] = o["solo_coa"] = propios[o["parametro"]]
            for x in nueva["filas"]:
                x["limite"] = propios.get(x["parametro"], x["limite"])
            for k, n in (("brix", "°Brix"), ("ph", "pH")):
                nueva[k]["limite"] = propios.get(n, nueva[k]["limite"])
            self.calidad[p] = nueva
            if perdidos:
                avisos.append(f"{p}: " + ", ".join(perdidos))
        self._refrescar()
        if avisos:
            messagebox.showinfo("Límites actualizados", "La ficha no tiene estos parámetros, así que su resultado se quitó:\n• " +
                                "\n• ".join(avisos), parent=parent or self)

    def _avisar_limites(self):
        """Al retomar: si la ficha cambió desde que se hizo la calidad, ofrece ponerla al día."""
        malos = [p for p in self.productos if self._limites_distintos(p)]
        if not malos:
            return
        det = "\n".join(f"• {p[:45]} ({self.store.ficha_de(p)['codigo']}): " + "; ".join(
            f"{n}: {a or 'vacío'} → {b}" for n, a, b in self._limites_distintos(p)[:3]) for p in malos[:8])
        if messagebox.askyesno("Límites de la ficha", "La ficha de estos productos, o sus límites, cambiaron desde que hiciste "
                               f"la calidad:\n\n{det}\n\n¿Poner los límites de la ficha actual? Los resultados se conservan.\n\n"
                               "Si eliges No, quedan los que tiene el borrador.", parent=self):
            self.actualizar_limites(malos)
        else:
            for p in malos:
                self.calidad[p]["limites_ok"] = self.store.ficha_de(p)["codigo"]
            self._refrescar()

    def _doble_clic(self, event):
        """Doble clic sobre una celda abre lo de esa columna (lotes, ficha, formato, calidad o micro)."""
        fila = self.tree.identify_row(event.y)
        if not fila or not T.en_fila(self.tree, event):
            return
        self.tree.selection_set(fila)
        col = self.tree.identify_column(event.x)
        accion = {"#2": self.editar_lotes, "#3": self.editar_lotes, "#4": self.elegir_ficha,
                  "#5": self.elegir_formato, "#6": self.abrir_calidad, "#7": self.abrir_micro}.get(col)
        if accion is None:
            p = self._producto_sel()
            accion = (self.elegir_ficha if not (self.store.ficha_de(p) or p in self.sin_ficha) else
                      self.editar_lotes if not self.lotes.get(p) else
                      self.abrir_calidad if not self.calidad.get(p) else self.abrir_micro)
        accion()

    # ------------------------------------------------------------ borradores (se guardan solos)
    def _estado(self):
        return {"info": {k: v.get() for k, v in self.vars_emb.items()}, "fecha": self.var_fecha.get(),
                "pl_path": self.pl_path, "productos": self.productos, "lotes": self.lotes,
                "formatos": self.formatos, "calidad": self.calidad, "micro": self.micro,
                "extras": [list(x) for x in self.extras], "opciones": self.opciones,
                "sin_ficha": sorted(self.sin_ficha), "emitido": getattr(self, "_emitido", ""), "total_pl": self.total_pl}

    def _autoguardar(self):
        if self._cargando or not self.productos:
            return
        if self._job_guardar:
            self.after_cancel(self._job_guardar)
        self._job_guardar = self.after(800, self._guardar_ahora)

    def _guardar_ahora(self):
        self._job_guardar = None
        try:
            R.guardar_borrador(R.clave_borrador(self.vars_emb["embarque"].get(), self.productos), self._estado())
        except Exception:
            import logging
            logging.error("No se pudo guardar el borrador", exc_info=True)

    def _cargar_estado(self, d, solo_trabajo=False):
        self._cargando = True
        try:
            if not solo_trabajo:
                for k, v in self.vars_emb.items():
                    v.set(d.get("info", {}).get(k, ""))
                self.var_fecha.set(d.get("fecha") or datetime.now().strftime("%d-%m-%Y"))
                self.pl_path = d.get("pl_path", "")
                self.productos = list(d.get("productos", []))
                self.formatos = dict(d.get("formatos", {}))
                self.total_pl = d.get("total_pl")
            if solo_trabajo:
                self._mezclar_lotes(d.get("lotes", {}))
                self.formatos.update({p: f for p, f in d.get("formatos", {}).items()
                                      if p in self.productos and f in formatos_con_alias()})
            else:
                self.lotes.update({p: l for p, l in d.get("lotes", {}).items() if p in self.productos})
            self.calidad = {p: c for p, c in d.get("calidad", {}).items() if p in self.productos}
            self.micro = {p: m for p, m in d.get("micro", {}).items() if p in self.productos}
            pasados = []
            for p in self.productos:       # borradores de Sysco hechos antes de que existiera su formato
                if self.formatos.get(p) == "Estándar" and "Sysco" in config["micro_formats"] and \
                        _detect_micro_format(self.vars_emb["cliente"].get(), p) == "Sysco":
                    self.formatos[p] = "Sysco"
                    pasados.append(p)
                    R.completar_defecto(config["micro_formats"]["Sysco"], self.micro.get(p))
            self.opciones = {p: o for p, o in d.get("opciones", {}).items() if p in self.productos}
            self.extras = [tuple(x) for x in d.get("extras", [])]
            self.sin_ficha = set(d.get("sin_ficha", [])) & set(self.productos)
            self._emitido = d.get("emitido", "")
            self._extras_btn()
        finally:
            self._cargando = False
        self._refrescar()
        if pasados:
            messagebox.showinfo("Formato Sysco", "Este borrador usaba el formato Estándar y pasó al formato Sysco, que "
                                "agrega Hepatitis A y Norovirus:\n\n" + "\n".join(f"• {p}" for p in pasados) +
                                "\n\nLos lotes que ya tenían micro quedaron con 'Negative' en ambos. "
                                "Confírmalo con el informe del laboratorio antes de emitir.", parent=self)
        self._avisar_limites()

    @staticmethod
    def _texto_avance(estado, p):
        cal, filas, mic, lotes = R.avance(estado, p, formatos_con_alias())
        return f"{p[:48]}: calidad {f'{cal}/{filas}' if filas else 'sin datos'}, micro {mic}/{lotes} lotes"

    def _mezclar_lotes(self, lotes_borrador):
        """Al recuperar un borrador sobre un PL recién leído, los lotes del PL mandan.
        Si algo difiere (lotes, cajas, kilos o fechas) se muestra y el usuario elige por producto."""
        previos = {p: l for p, l in lotes_borrador.items() if l}
        for p in self.productos:
            if not self.lotes.get(p) and previos.get(p):
                self.lotes[p] = previos[p]
        difs = C.comparar_lotes(previos, self.lotes)
        if not difs:
            return
        dlg = W.CompararDialog(self, difs, "Borrador", "PL recién leído", "El PL no trae lo mismo que el borrador. Puede ser un PL "
                               "corregido, o un cambio que hiciste a mano en los lotes. Elige, por producto, qué queda "
                               "(si no cambias nada, queda lo del PL). La calidad y la micro se recuperan igual.")
        self.wait_window(dlg)
        for p in previos:
            if dlg.usar_nuevo is not None and p in dlg.productos and p not in dlg.usar_nuevo:
                self.lotes[p] = previos[p]
                if p not in self.productos:
                    self.productos.append(p)
                    self.formatos[p] = _detect_micro_format(self._cliente(), p)

    def abrir_borradores(self):
        dlg = BorradoresDialog(self)
        self.wait_window(dlg)
        if dlg.clave:
            self.retomar(dlg.clave)

    def retomar(self, clave):
        """Abre un borrador guardado."""
        if clave:
            d = R.leer_borrador(clave)
            if d:
                if self._job_guardar:
                    self.after_cancel(self._job_guardar)
                    self._guardar_ahora()
                self._limpiar()
                hoy = datetime.now().strftime("%d-%m-%Y")
                # la fecha que se puso sola el día del borrador no sirve para emitir hoy; una escrita a mano sí
                vieja = d.get("fecha", "")
                if vieja != hoy and vieja == str(d.get("guardado", ""))[:10] and not d.get("emitido"):
                    d["fecha"] = hoy
                self._cargar_estado(d)
                self.lbl_estado.configure(text="Fecha de emisión actualizada a hoy." if d["fecha"] != vieja else "",
                                          style="Info.TLabel")
                self.lbl_pl.configure(text=f"Borrador: {d.get('info', {}).get('embarque') or clave}",
                                      style="Info.TLabel")

    def abrir_formatos(self):
        from coa_dialogs import MicroFormatEditor
        sel = self.tree.selection()
        self._refrescar()
        actual = self.formatos.get(self.productos[int(sel[0])]) if sel else None
        self.wait_window(MicroFormatEditor(self, actual))
        if self.productos:
            self._refrescar()

    def abrir_registro(self):
        if not os.path.exists(R.F_REGISTRO):
            messagebox.showinfo("Registro", "Aún no se ha emitido ningún COA con este generador.", parent=self)
            return
        self.wait_window(RegistroDialog(self))

    def _producto_sel(self):
        sel = self.tree.selection()
        if not sel:
            if len(self.productos) == 1:
                return self.productos[0]
            messagebox.showinfo("Producto", "Selecciona un producto de la lista.", parent=self)
            return None
        return self.productos[int(sel[0])]

    def _cliente(self):
        return self.vars_emb["cliente"].get().strip()

    # ------------------------------------------------------------ acciones por producto
    def elegir_ficha(self):
        p = self._producto_sel()
        if not p:
            return
        if not self.store.fichas:
            messagebox.showwarning("Fichas", "Primero carga las fichas técnicas (📚 Fichas).", parent=self)
            return
        dlg = SelectorFicha(self, self.store, self._cliente(), p, permitir_sin_ficha=True)
        self.wait_window(dlg)
        if dlg.codigo:
            antes = (self.store.ficha_de(p) or {}).get("codigo")
            self.store.asignar(p, dlg.codigo)
            self.sin_ficha.discard(p)
            previos = {o["parametro"]: o.get("resultado") for o in (self.calidad.get(p) or {}).get("orden", [])}
            if any(str(v or "").strip() for v in previos.values()):
                if antes != dlg.codigo:
                    self.calidad[p], perdidos = calidad_desde_ficha(self.store.fichas[dlg.codigo], previos)
                    messagebox.showinfo(
                        "Ficha cambiada", f"Los límites ahora son los de {dlg.codigo}. Se conservaron los resultados de los "
                        "parámetros que tiene la ficha nueva." + (
                            "\n\nLa ficha nueva no tiene estos, así que su resultado se quitó:\n• " + "\n• ".join(
                                f"{n}: {previos[n]}" for n in perdidos) if perdidos else ""), parent=self)
            else:
                self.calidad.pop(p, None)
            self._refrescar()
        elif dlg.sin_ficha:
            self.store.quitar(S.clave_producto(p))
            self.sin_ficha.add(p)
            self._refrescar()

    def elegir_formato(self):
        p = self._producto_sel()
        if not p:
            return
        win = tk.Toplevel(self)
        win.title("Formato micro")
        win.transient(self)
        win.grab_set()
        ttk.Label(win, text=p, font=("Segoe UI", 9, "bold")).pack(padx=12, pady=(10, 4))
        v = tk.StringVar(value=self.formatos.get(p, ""))
        cb = ttk.Combobox(win, textvariable=v, values=list(config.get("micro_formats", {}).keys()),
                          state="readonly", width=40)
        cb.pack(padx=12, pady=4)

        def ok():
            self.formatos[p] = v.get()                # los resultados ya digitados se conservan
            R.completar_defecto(self._formato(p), self.micro.get(p))
            win.destroy()
            self._refrescar()
        ttk.Button(win, style="Accent.TButton", text="Aceptar", command=ok).pack(pady=10)
        _centrar(win, self, 380, 140)

    def abrir_calidad(self):
        p = self._producto_sel()
        if not p:
            return
        f = self.store.ficha_de(p)
        if not f and p not in self.sin_ficha:
            messagebox.showinfo("Calidad", "Primero elige la ficha técnica del producto (o 'Sin ficha').",
                                parent=self)
            return
        dlg = CalidadDialog(self, self.store, f, p, self.calidad.get(p))
        self.wait_window(dlg)
        if dlg.resultado:
            self.calidad[p] = dlg.resultado
            self._refrescar()

    def abrir_opciones(self):
        p = self._producto_sel()
        if not p:
            return
        dlg = OpcionesDialog(self, self.store, self._cliente(), p, self.store.ficha_de(p), self.formatos.get(p, ""),
                             self.opciones.get(p))
        self.wait_window(dlg)
        if dlg.resultado:
            self.opciones[p] = dlg.resultado
            self._autoguardar()

    def abrir_micro(self):
        if not self.productos:
            messagebox.showinfo("Microbiología", "Carga un PL o crea un COA manual primero.", parent=self)
            return
        sin_lotes = [p for p in self.productos if not self.lotes.get(p)]
        if sin_lotes:
            messagebox.showinfo("Microbiología", "Falta ingresar los lotes de:\n• " + "\n• ".join(sin_lotes),
                                parent=self)
            return
        cliente = canonical_client(self._cliente())
        prods_lotes = {p: [l["lote"] for l in self.lotes[p]] for p in self.productos}
        hist = {}
        for (cli, prod, lote), rec in load_micro_history().items():
            hist.setdefault((canonical_client(cli).lower().strip(), prod, lote), rec)
        dlg = MicrobiologyInputDialog(self.root, prods_lotes, dict(self.formatos), cliente, hist,
                                      existing_results=self.micro, texto_ok="✔ Aceptar",
                                      completar=lambda p, f: self.store.formato_completo(self._cliente(), p, f),
                                      producto_inicial=(self.productos[int(self.tree.selection()[0])]
                                                        if self.tree.selection() else None))
        self.root.wait_window(dlg)
        if dlg.confirmed:
            self.micro = dlg.get_results()
            self.formatos.update(dlg.get_formatos())
            self._refrescar()

    # ------------------------------------------------------------ carpeta de destino
    def _carpeta_destino(self, info):
        """Pregunta dónde guardar (propone la subcarpeta del cliente) y crea 'E-xxxxx PO xxxx' adentro."""
        aj = self.store.ajustes
        raiz = aj.get("carpeta_salida") or S.AJUSTES_DEFAULT["carpeta_salida"]
        if not os.path.isdir(raiz):
            raiz = config.get("output_folder") or os.path.expanduser("~")
        cli_key = S.fold(canonical_client(info.get("cliente", "")) or info.get("cliente", ""))
        inicial = aj.get("carpeta_por_cliente", {}).get(cli_key) or _subcarpeta_cliente(raiz, info.get("cliente", ""))
        if not inicial or not os.path.isdir(inicial):
            inicial = raiz if os.path.isdir(raiz) else os.path.expanduser("~")
        base = filedialog.askdirectory(parent=self, initialdir=inicial, mustexist=False,
                                       title="¿En qué carpeta guardo? (adentro se crea la carpeta del embarque)")
        if not base:
            return None
        if cli_key:
            aj.setdefault("carpeta_por_cliente", {})[cli_key] = base
            self.store.guardar_ajustes()
        partes = [info.get("embarque", "").strip()]
        if info.get("po", "").strip():
            partes.append(f"PO {info['po'].strip()}")
        nombre = _limpio(" ".join(x for x in partes if x)) or _limpio(
            f"COA {self.productos[0] if self.productos else ''} {datetime.now():%d-%m-%Y}")
        destino = os.path.join(base, nombre)
        os.makedirs(destino, exist_ok=True)
        return destino

    # ------------------------------------------------------------ revisión final
    def _revision_final(self, info, fecha):
        """Muestra todo lo que hay que mirar antes de emitir. None = volver a corregir."""
        generales, registro = [], []
        try:
            registro = R.leer_registro()
        except Exception as e:
            generales.append(f"No se pudo leer Registro_COAs.xlsx ({e}): los N° de COA podrían repetirse. Si está dañado, repónlo "
                             "desde ☰ Más → Respaldos.")
        if self._cuadre():
            generales.append(self._cuadre() + " Revisa los lotes, o que no falte un producto.")
        faltan = [n for k, n in (("cliente", "Cliente"), ("embarque", "N° embarque")) if not info.get(k)]
        if faltan:
            generales.append(f"Falta: {', '.join(faltan)}.")
        manual = not info["embarque"]
        prefijo = "COA-" + (info["embarque"].replace("E-", "E") or fecha.strftime("M%y%m%d"))

        def calcular():
            est = self._estado()
            nums = C.numerar(registro, prefijo, self.productos, manual=manual, cliente=info["cliente"], po=info["po"])
            out = []
            for p in self.productos:
                f = self.store.ficha_de(p)
                m = armar_modelo(self.store, est, p, nums[p]["base"], fecha)
                dist = self._limites_distintos(p)
                obs = C.revisar_producto(
                    self.store, m, producto=p, ficha=f, sin_ficha=p in self.sin_ficha, formato=self._formato(p),
                    formato_nombre=self.formatos.get(p, ""), calidad=self.calidad.get(p), micro=self.micro.get(p),
                    opciones=self.opciones.get(p), distintos=dist)
                copias = C.leer_emitidos(nums[p]["anterior"]) if nums[p]["anterior"] else []
                out.append({"producto": p, "ficha": f["codigo"] if f else "—", "obs": obs, "modelo": m, "num": nums[p],
                            "distintos": dist, "cambios": C.diferencias(copias[0]["modelo"], m) if copias else None})
            return out
        dlg = W.RevisionDialog(self, calcular, generales)
        self.wait_window(dlg)
        return dlg.resultado

    def _escribir(self, m, base):
        """PDF y Word a la vez: se arman aparte y solo entonces se reemplazan, para que nunca queden distintos."""
        partes = []
        try:
            for ext, si, hacer in ((".docx", self.var_docx.get(), D.generar_docx), (".pdf", self.var_pdf.get(), D.generar_pdf)):
                if si:
                    if os.path.exists(base + ext):
                        with open(base + ext, "r+b"):      # abierto en Word o Acrobat: avisa antes de tocar nada
                            pass
                    tmp = f"{base}.tmp{ext}"
                    partes.append((tmp, base + ext))
                    hacer(m, tmp)
            for tmp, final in partes:
                os.replace(tmp, final)
            return [final for _, final in partes]
        finally:
            for tmp, _ in partes:
                if os.path.exists(tmp):
                    os.remove(tmp)

    # ------------------------------------------------------------ generar
    def generar(self):
        if not self.productos:
            messagebox.showinfo("Generar", "Carga un PL o crea un COA manual primero.", parent=self)
            return
        if not (self.var_pdf.get() or self.var_docx.get()):
            messagebox.showinfo("Generar", "Marca PDF, Word o ambos.", parent=self)
            return
        try:
            fecha = datetime.strptime(self.var_fecha.get().strip(), "%d-%m-%Y")
        except ValueError:
            messagebox.showwarning("Fecha", f"La fecha de emisión '{self.var_fecha.get()}' no es válida.\n"
                                            "Escríbela como dd-mm-aaaa.", parent=self)
            return
        hoy = datetime.now()
        if fecha.date() != hoy.date():
            resp = messagebox.askyesnocancel(
                "Fecha de emisión", f"La fecha de emisión es {fecha:%d-%m-%Y} y hoy es {hoy:%d-%m-%Y}.\n\n"
                "Sí = usar la fecha de hoy.\nNo = dejar la que está.\nCancelar = no generar.", parent=self)
            if resp is None:
                return
            if resp:
                fecha = datetime(hoy.year, hoy.month, hoy.day)
                self.var_fecha.set(f"{fecha:%d-%m-%Y}")
        info = {k: v.get().strip() for k, v in self.vars_emb.items()}
        eleccion = self._revision_final(info, fecha)
        if not eleccion:
            return
        try:
            destino = self._carpeta_destino(info)
        except OSError as e:
            messagebox.showerror("Carpeta", f"No se pudo crear la carpeta:\n{e}", parent=self)
            return
        if not destino:
            return
        hechos, errores, registros = [], [], []
        mismo = eleccion["modo"] == "mismo"
        nombres = {f["producto"]: _limpio(" ".join(x for x in ("COA", info["embarque"], f["producto"]) if x))
                   for f in eleccion["filas"]}
        # Archivos en la carpeta que el registro no conoce (de otro PC, o de antes de que existiera)
        sueltos = [p for f in eleccion["filas"] for p in [f["producto"]]
                   if not f["num"]["rev"] and R.siguiente_revision(destino, nombres[p]) > 1]
        if sueltos:
            resp = messagebox.askyesnocancel(
                "Reemisión", "En la carpeta ya hay un COA de estos productos que no está en el registro:\n• " + "\n• ".join(sueltos) +
                "\n\nSí = emitir una revisión nueva que lo reemplaza.\nNo = sobrescribir el archivo.\nCancelar = no generar.",
                parent=self)
            if resp is None:
                return
        est = self._estado()
        for f in eleccion["filas"]:
            p, num = f["producto"], f["num"]
            en_carpeta = R.siguiente_revision(destino, nombres[p])
            if num["rev"]:
                rev = num["rev"] if mismo else max(num["rev"] + 1, en_carpeta)
                anterior = num["anterior"]
            else:
                rev = en_carpeta if p in sueltos and resp else max(1, en_carpeta - 1)
                anterior = C.numero(num["base"], rev - 1)
            try:
                m = armar_modelo(self.store, est, p, C.numero(num["base"], rev), fecha)
                if rev > 1:
                    m["reemplaza"] = C.numero(num["base"], rev - 1) if mismo or not num["rev"] else anterior
                nombre = nombres[p] + (f" Rev{rev:02d}" if rev > 1 else "")
                salidas = self._escribir(m, os.path.join(destino, nombre))
                hechos += salidas
                try:
                    C.guardar_emitido(m, os.path.join(destino, nombre))
                except OSError:
                    import logging
                    logging.error("No se pudo guardar la copia de lo emitido", exc_info=True)
                registros.append({
                    "Fecha emisión": fecha.strftime("%d-%m-%Y") + datetime.now().strftime(" %H:%M"),
                    "N° COA": m["coa_no"], "Revisión": f"{rev:02d}", "Reemplaza a": m.get("reemplaza", ""),
                    "Cliente": info.get("cliente", ""), "Embarque": info.get("embarque", ""), "PO": info.get("po", ""),
                    "Producto": p, "Ficha": m.get("ficha", "") or "Sin ficha",
                    "Lotes": ", ".join(l["lote"] for l in self.lotes[p]), "N° lotes": len(self.lotes[p]),
                    "Cajas": D._miles(m["cajas"]), "Kg netos": D._miles(m["neto"]),
                    "Archivo": os.path.join(destino, nombre), "Emitido por": R.usuario(),
                    "Origen": "PL" if self.pl_path else "Manual",
                    "Motivo": (("Mismo número, archivos reemplazados. " if mismo else "") + eleccion["motivo"]).strip()
                    if num["rev"] else "",
                    "Fuera de límite": "; ".join(f"{n}{f' {lote}' if lote else ''}: {v} ({lim})"
                                                 for n, lote, v, lim in C.excesos(m))})
                for l in self.lotes[p]:
                    vals = self.micro.get(p, {}).get(l["lote"], {})
                    if any(str(v).strip() for v in vals.values()):
                        try:
                            save_micro_history_record(canonical_client(info["cliente"]), p, l["lote"], vals,
                                                      config, self.formatos.get(p, ""))
                        except Exception:
                            pass
            except PermissionError:
                errores.append(f"{p[:40]}: el archivo está abierto en otro programa. Ciérralo y vuelve a generarlo")
            except Exception as e:
                import logging
                import traceback
                logging.error(traceback.format_exc())
                errores.append(f"{p[:40]}: {e}")
        self.store.ajustes["formato_pdf"] = self.var_pdf.get()
        self.store.ajustes["formato_word"] = self.var_docx.get()
        self.store.guardar_ajustes()
        if registros:
            aviso = R.registrar(registros)
            if aviso:
                messagebox.showwarning("Registro", aviso, parent=self)
            self._emitido = datetime.now().strftime("%d-%m-%Y %H:%M")
            self._guardar_ahora()
        if errores:
            messagebox.showerror("Generar", "Errores:\n" + "\n".join(errores), parent=self)
        if hechos:
            self.lbl_estado.configure(text=f"✔ {len(hechos)} archivo(s) en {destino}", style="Ok.TLabel")
            dlg = ListoDialog(self, destino, hechos, info.get("embarque", ""))
            self.wait_window(dlg)
            if dlg.siguiente:
                self.retomar(dlg.siguiente)

    # ------------------------------------------------------------ ventanas generales
    def abrir_ajustes(self):
        dlg = AjustesDialog(self, self.store)
        self.wait_window(dlg)

    def abrir_reglas(self):
        dlg = ReglasDialog(self, self.store)
        self.wait_window(dlg)

    def abrir_fichas(self):
        dlg = FichasDialog(self, self.store)
        self.wait_window(dlg)
        self._refrescar()
        if self.store.fichas and "No hay fichas" in str(self.lbl_estado.cget("text")):
            self.lbl_estado.configure(text="")


def limpiar_opciones(op):
    """Opciones guardadas antes de la v4.2: traían todas las specs, también las que nadie tocó.

    Una spec vacía de esa época no fue decisión de nadie (la ventana no la conocía), así que se descarta.
    """
    if not op or op.get("v") == 2:
        return op or {}
    op = dict(op, micro={k: {a: b for a, b in d.items() if not (a == "spec" and not str(b).strip())}
                         for k, d in op.get("micro", {}).items()})
    return op


def aplicar_opciones(m, op):
    """Aplica al modelo lo elegido en 'Opciones COA' (pesticidas, organoléptico, specs micro)."""
    op = limpiar_opciones(op)
    if not op:
        return m
    pe = op.get("pesticidas", {})
    if pe:
        m["pesticidas"] = pe.get("texto", "") if pe.get("incluir", True) else ""
    if "organoleptico" in op:
        m["organoleptico"] = [x for x in op["organoleptico"] if x[0]]
    mic = op.get("micro", {})
    if mic:
        cols = []
        for c in m["micro_cols"]:
            o = mic.get(c["clave"])
            if o is None:
                cols.append(c)
                continue
            if not o.get("incluir", True):
                continue
            c = dict(c)
            if o.get("titulo"):
                c["titulo"] = o["titulo"]
            if o.get("spec") is not None and o.get("spec") != c["spec"]:
                c["spec"], c["origen"] = o["spec"], "Editado en el COA"
            cols.append(c)
        m["micro_cols"] = cols
    return m


def _subcarpeta_cliente(raiz, cliente):
    """Subcarpeta de la raíz de exportación cuyo nombre más se parece al cliente."""
    try:
        subs = [d for d in os.listdir(raiz) if os.path.isdir(os.path.join(raiz, d))]
    except OSError:
        return ""
    tok_cli = set(re.findall(r"[a-z0-9]{3,}", S.fold(canonical_client(cliente) + " " + cliente)))
    mejor, puntos = "", 0
    for d in subs:
        tok = set(re.findall(r"[a-z0-9]{3,}", S.fold(d)))
        p = len(tok & tok_cli)
        if p > puntos:
            mejor, puntos = d, p
    return os.path.join(raiz, mejor) if mejor else ""


def simple_input(parent, titulo, texto, inicial=""):
    win = tk.Toplevel(parent)
    win.title(titulo)
    win.transient(parent)
    win.grab_set()
    ttk.Label(win, text=texto).pack(anchor=tk.W, padx=12, pady=(12, 4))
    v = tk.StringVar(value=inicial)
    e = ttk.Entry(win, textvariable=v, width=60)
    e.pack(padx=12)
    res = {"v": None}

    def ok(*_):
        res["v"] = v.get()
        win.destroy()
    e.bind("<Return>", ok)
    bb = ttk.Frame(win)
    bb.pack(fill=tk.X, padx=12, pady=10)
    ttk.Button(bb, style="Accent.TButton", text="Aceptar", command=ok).pack(side=tk.RIGHT)
    ttk.Button(bb, text="Cancelar", command=win.destroy).pack(side=tk.RIGHT, padx=6)
    _centrar(win, parent, 470, 140)
    e.focus_set()
    parent.wait_window(win)
    return res["v"]


# =====================================================================
# COPIAR / PEGAR (Ctrl+C/V/X/A aunque esté Bloq Mayús, y menú con botón derecho)
# =====================================================================

_INSTALADO = False


def instalar_copiar_pegar(root):
    global _INSTALADO
    if _INSTALADO:
        return
    _INSTALADO = True
    teclas = {67: "<<Copy>>", 86: "<<Paste>>", 88: "<<Cut>>"}   # keycodes de Windows (C, V, X)

    def ctrl(e):
        # Las combinaciones normales (c/v/x minúscula) ya las maneja Tk; esto cubre Bloq Mayús y teclados raros
        if e.keysym in ("c", "v", "x", "a"):
            if e.keysym == "a":
                return _sel_todo(e.widget)
            return None
        ev = teclas.get(e.keycode)
        if ev:
            e.widget.event_generate(ev)
            return "break"
        if e.keycode == 65:
            return _sel_todo(e.widget)
        return None

    def _sel_todo(w):
        try:
            if isinstance(w, tk.Text):
                w.tag_add("sel", "1.0", "end")
            else:
                w.select_range(0, tk.END)
                w.icursor(tk.END)
        except tk.TclError:
            pass
        return "break"

    menu = tk.Menu(root, tearoff=0)
    estado = {"w": None}

    def hacer(ev):
        w = estado["w"]
        if w is not None:
            try:
                w.focus_set()
                if ev == "todo":
                    _sel_todo(w)
                else:
                    w.event_generate(ev)
            except tk.TclError:
                pass
    menu.add_command(label="Copiar          Ctrl+C", command=lambda: hacer("<<Copy>>"))
    menu.add_command(label="Pegar            Ctrl+V", command=lambda: hacer("<<Paste>>"))
    menu.add_command(label="Cortar           Ctrl+X", command=lambda: hacer("<<Cut>>"))
    menu.add_separator()
    menu.add_command(label="Seleccionar todo  Ctrl+A", command=lambda: hacer("todo"))

    def popup(e):
        estado["w"] = e.widget
        try:
            e.widget.focus_set()
            menu.tk_popup(e.x_root, e.y_root)
        finally:
            menu.grab_release()
        return "break"

    for clase in ("TEntry", "Entry", "Text", "TCombobox"):
        root.bind_class(clase, "<Control-KeyPress>", ctrl, add="+")
        root.bind_class(clase, "<Button-3>", popup)

    # En las listas (Treeview): clic derecho copia la fila
    tmenu = tk.Menu(root, tearoff=0)
    testado = {"w": None, "item": None}

    def copiar_fila():
        w, item = testado["w"], testado["item"]
        if w is not None and item:
            filas = w.selection() if item in w.selection() else [item]
            root.clipboard_clear()
            root.clipboard_append("\n".join("\t".join(str(v) for v in w.item(i, "values")) for i in filas))
    tmenu.add_command(label="Copiar fila(s)", command=copiar_fila)

    def tpopup(e):
        item = e.widget.identify_row(e.y)
        if item:
            if item not in e.widget.selection():
                e.widget.selection_set(item)
            testado.update(w=e.widget, item=item)
            tmenu.tk_popup(e.x_root, e.y_root)
            tmenu.grab_release()
    root.bind_class("Treeview", "<Button-3>", tpopup)
    root.bind_class("Treeview", "<Control-c>", lambda e: (testado.update(w=e.widget, item=(e.widget.selection() or [None])[0]),
                                                          copiar_fila()))


# =====================================================================
# LOTES (editar los del PL o ingresarlos a mano)
# =====================================================================

class LotesDialog(tk.Toplevel):
    COLS = (("lote", "Lote", 10), ("produccion", "Producción", 12), ("vencimiento", "Vencimiento", 12),
            ("cajas", "Cajas", 8), ("neto", "Kg netos", 10))

    def __init__(self, parent, producto, lotes, vida_util):
        super().__init__(parent)
        self.title("Lotes")
        self.transient(parent)
        self.grab_set()
        self.vida = vida_util
        self.resultado = None
        ttk.Label(self, text=producto, font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, padx=12, pady=(10, 0))
        ttk.Label(self, text="Fechas en formato dd-mm-aaaa. Si el vencimiento queda vacío se calcula como producción + vida útil. "
                             "Puedes copiar filas desde Excel (Lote, Producción, Vencimiento, Cajas, Kg) "
                             "y usar 'Pegar desde Excel'.", style="Nota.TLabel", wraplength=Z.px(640)).pack(anchor=tk.W, padx=12)
        pf = ttk.Frame(self)
        pf.pack(fill=tk.X, padx=12, pady=6)
        ttk.Label(pf, text="Peso neto por caja (kg):").pack(side=tk.LEFT)
        self.v_peso = tk.StringVar(value=str(lotes[0].get("peso_unidad", "")) if lotes else "")
        ttk.Entry(pf, textvariable=self.v_peso, width=10).pack(side=tk.LEFT, padx=6)
        cont = ttk.Frame(self)
        cont.pack(fill=tk.BOTH, expand=True, padx=12)
        canvas = tk.Canvas(cont, highlightthickness=0)
        sb = ttk.Scrollbar(cont, orient=tk.VERTICAL, command=canvas.yview)
        self.sf = ttk.Frame(canvas)
        canvas.create_window((0, 0), window=self.sf, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        self.sf.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.LEFT, fill=tk.Y)
        for i, (_, t, w) in enumerate(self.COLS):
            ttk.Label(self.sf, text=t, font=("Segoe UI", 8, "bold")).grid(row=0, column=i, padx=3, sticky=tk.W)
        self.filas, self.entradas = [], []
        for l in lotes:
            self._fila(l["lote"], D._fmt_fecha(l["produccion"]), D._fmt_fecha(l["vencimiento"]),
                       D._miles(l["cajas"]).replace(",", ""), D._miles(l["neto"]).replace(",", "") if l["neto"] else "")
        if not lotes:
            self._fila()
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="+ Lote", command=self._fila).pack(side=tk.LEFT)
        ttk.Button(bb, text="📋 Pegar desde Excel", command=self._pegar).pack(side=tk.LEFT, padx=6)
        ttk.Button(bb, style="Accent.TButton", text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
        salir = _salida_segura(self, lambda: [self.v_peso.get()] + [t for t in (
            tuple(v.get() for v in vs) for vs in self.filas) if any(t)], "Lotes")
        ttk.Button(bb, text="Cancelar", command=salir).pack(side=tk.RIGHT, padx=6)
        self.lbl_tot = ttk.Label(bb, style="Info.TLabel")
        self.lbl_tot.pack(side=tk.LEFT, padx=10)
        self.v_peso.trace_add("write", lambda *a: self._totales())
        self._totales()
        _rueda(self, canvas)
        _centrar(self, parent, 700, 520)
        self.after(100, self._nav)

    def _nav(self):
        register_arrow_nav(self.entradas)

    def _totales(self):
        if not hasattr(self, "lbl_tot"):
            return
        n, cajas, kg, peso = 0, 0, 0, _numero(self.v_peso.get()) or 0
        for vs in self.filas:
            if vs[0].get().strip():
                c = _numero(vs[3].get()) or 0
                n, cajas, kg = n + 1, cajas + c, kg + (_numero(vs[4].get()) or c * peso)
        self.lbl_tot.configure(text=f"{n} lote(s) · {_miles_es(cajas)} cajas · {_miles_es(kg)} kg")

    def _fila(self, *vals):
        r = len(self.filas) + 1
        vs = []
        for i, (_, _, w) in enumerate(self.COLS):
            v = tk.StringVar(value=vals[i] if i < len(vals) else "")
            e = ttk.Entry(self.sf, textvariable=v, width=w)
            e.grid(row=r, column=i, padx=3, pady=1, sticky=tk.W)
            v.trace_add("write", lambda *a: self._totales())
            self.entradas.append(e)
            vs.append(v)
        b = ttk.Button(self.sf, text="✕", width=2)
        b.grid(row=r, column=len(self.COLS), padx=2)
        b.configure(command=lambda vs=vs: [v.set("") for v in vs])
        self.filas.append(vs)
        if hasattr(self, "lbl_tot"):
            self._totales()
            self._nav()

    def _pegar(self):
        try:
            txt = self.clipboard_get()
        except tk.TclError:
            return
        vacias = [vs for vs in self.filas if not any(v.get().strip() for v in vs)]
        for linea in txt.splitlines():
            celdas = [c.strip() for c in linea.split("\t")]
            if not celdas or not celdas[0] or not re.search(r"\d", celdas[0]):
                continue
            if vacias:
                vs = vacias.pop(0)
                for v, c in zip(vs, celdas):
                    v.set(c)
            else:
                self._fila(*celdas)

    def _ok(self):
        from datetime import timedelta
        out, errores, avisos = [], [], []
        peso = self.v_peso.get().strip()
        for vs in self.filas:
            lote, prod, venc, cajas, neto = (v.get().strip() for v in vs)
            if not lote:
                continue
            fp = D._fecha(prod.replace(".", "-")) if prod else None
            if prod and not fp:
                errores.append(f"Lote {lote}: fecha de producción '{prod}' no válida (dd-mm-aaaa)")
            fv = D._fecha(venc.replace(".", "-")) if venc else D.sumar_meses(fp, self.vida)
            nc = _numero(cajas)
            if cajas and nc is None:
                errores.append(f"Lote {lote}: cajas '{cajas}' no es un número")
            nn = _numero(neto) or 0
            pu = _numero(peso)
            if not nn and nc and pu:
                nn = round(nc * pu, 2)
            elif nn and nc and pu and abs(nn - nc * pu) > max(1, 0.01 * nc * pu):
                avisos.append(f"Lote {lote}: {_fmt(nn)} kg no cuadra con {_fmt(nc)} cajas × {_fmt(pu)} kg "
                              f"= {_fmt(nc * pu)} kg")
            nc = nc or 0
            out.append({"lote": lote, "cajas": nc, "neto": nn, "bruto": 0, "produccion": fp, "vencimiento": fv,
                        "peso_unidad": peso})
        vistos = [l["lote"] for l in out]
        rep = sorted({x for x in vistos if vistos.count(x) > 1})
        if rep:
            errores.append("Lote repetido: " + ", ".join(rep) + ". Déjalo en una sola fila con la suma de las cajas.")
        if errores:
            messagebox.showwarning("Lotes", "\n".join(errores[:10]), parent=self)
            return
        if avisos and not messagebox.askyesno(
                "Lotes", "\n".join(avisos[:10]) + "\n\n¿Guardar igual?", parent=self):
            return
        pu = _numero(peso)
        for l in out:
            l["peso_unidad"] = _fmt(pu) if pu else ""
        self.resultado = out
        self.destroy()


def _numero(txt):
    """Número escrito a la chilena o a la gringa: '5.000' -> 5000, '1.234,5' -> 1234.5, '2,26' -> 2.26."""
    txt = (txt or "").strip()
    if not txt or not re.search(r"\d", txt):
        return None
    if re.search(r"[^\d.,\s]", txt):
        return None
    from coa_pdf import _parse_pdf_number
    return _parse_pdf_number(txt)


def _fmt(n):
    return f"{n:,.2f}".rstrip("0").rstrip(".") if n % 1 else f"{int(n):,}"


class BorradoresDialog(tk.Toplevel):
    """Trabajo guardado automáticamente: se puede buscar, ordenar, retomar o borrar."""

    def __init__(self, parent):
        super().__init__(parent)
        self.title("Borradores")
        self.transient(parent)
        self.grab_set()
        self.clave = None
        self.emitidos = R.emitidos_por_embarque()
        self._leer()
        ttk.Label(self, text="El programa guarda solo cada COA en preparación. Elige uno para retomarlo. "
                             "Clic en un encabezado para ordenar.",
                  style="Nota.TLabel").pack(anchor=tk.W, padx=12, pady=(10, 4))
        fb = ttk.Frame(self)
        fb.pack(fill=tk.X, padx=12, pady=(0, 6))
        self.q, self.v_est, self.v_cli = tk.StringVar(), tk.StringVar(value="Todos"), tk.StringVar(value="Todos")
        e = _buscador(fb, self.q, self._llenar, 28)
        _filtro(fb, "Estado:", self.v_est, ["Todos", "Sin emitir", "Completos sin emitir", "Con datos pendientes",
                                             "Emitidos", "Respaldos"], self._llenar, 21)
        _filtro(fb, "Cliente:", self.v_cli,
                ["Todos"] + sorted({r["cliente"] for _, r in self.lista if r["cliente"]}, key=S.fold), self._llenar, 26)
        self.lbl_n = ttk.Label(fb, style="Nota.TLabel")
        self.lbl_n.pack(side=tk.RIGHT)
        self.tv = _tabla(self, (("g", "Guardado", 135), ("c", "Cliente", 190), ("e", "Embarque", 90),
                                ("p", "Productos", 300), ("k", "Calidad", 150), ("m", "Micro", 60),
                                ("x", "Emitido", 135)), 16, "extended", ("c", "p"), padx=12)
        T.hacer_ordenable(self.tv, self._llenar, "borradores")
        self._llenar()
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="🗑 Borrar seleccionados", command=self._borrar).pack(side=tk.LEFT)
        ttk.Button(bb, style="Accent.TButton", text="Retomar", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        self.tv.tag_configure("listo", foreground=Z.color("ok"))
        _centrar(self, parent, 1120, 540)
        _atajos_lista(self, e, self.tv, self._ok)

    def _leer(self):
        f = formatos_con_alias()
        self.lista, self.respaldos = R.listar_borradores(f), R.listar_borradores(f, anteriores=True)
        for _, r in self.lista:                       # si el borrador perdió la marca, la da el registro
            r["emitido"] = r["emitido"] or self.emitidos.get(r["embarque"].strip(), "")

    def _llenar(self):
        self.tv.delete(*self.tv.get_children())
        est = self.v_est.get()
        lista = self.respaldos if est == "Respaldos" else self.lista
        for clave, r in lista:
            emi, com = bool(r["emitido"]), r["completo"]
            if not {"Sin emitir": not emi, "Completos sin emitir": com and not emi, "Emitidos": emi,
                    "Con datos pendientes": not com and not emi}.get(est, True):
                continue
            if self.v_cli.get() not in ("Todos", r["cliente"]):
                continue
            if not T.calza(self.q.get(), r["cliente"], r["embarque"], *r["productos"]):
                continue
            self.tv.insert("", tk.END, iid=clave, tags=("listo",) if com and not emi else (), values=(
                r["guardado"], r["cliente"], r["embarque"], "; ".join(r["productos"])[:120], r["calidad"], r["micro"],
                r["emitido"] or "—"))
        T.reordenar(self.tv)
        n = len(self.tv.get_children())
        self.lbl_n.configure(text=f"{n} de {len(lista)}")

    def _borrar(self):
        sel = self.tv.selection()
        if sel and messagebox.askyesno("Borradores", f"¿Borrar {len(sel)} borrador(es)? No se puede deshacer. "
                                                     "Los COA ya emitidos no se tocan.", parent=self):
            for c in sel:
                R.borrar_borrador(c)
            self._leer()
            self._llenar()

    def _ok(self):
        sel = self.tv.selection() or self.tv.get_children()[:1]
        if len(sel) > 1:
            messagebox.showinfo("Borradores", "Selecciona solo uno para retomarlo.", parent=self)
        elif sel:
            self.clave = sel[0]
            self.destroy()


class ListoDialog(tk.Toplevel):
    """COAs generados: revisar el PDF, abrir la carpeta o seguir con el próximo borrador."""

    def __init__(self, parent, destino, hechos, embarque):
        super().__init__(parent)
        self.title("COA generado")
        self.transient(parent)
        self.grab_set()
        self.siguiente = None
        ttk.Label(self, text=f"✔ {len(hechos)} archivo(s) generados", style="Ok.TLabel",
                  font=("Segoe UI", 11, "bold")).pack(anchor=tk.W, padx=14, pady=(12, 0))
        ttk.Label(self, text=destino, style="Nota.TLabel", wraplength=Z.px(560)).pack(anchor=tk.W, padx=14, pady=(0, 6))
        ttk.Label(self, text="Doble clic para abrir. Revisa cada PDF antes de enviarlo.").pack(anchor=tk.W, padx=14)
        self.hechos = sorted(hechos, key=lambda r: not r.lower().endswith(".pdf"))
        tv = self.tv = _tabla(self, (("a", "Archivo", 540),), min(10, max(3, len(hechos))), padx=14, pady=6)
        for i, r in enumerate(self.hechos):
            tv.insert("", tk.END, iid=str(i), values=(os.path.basename(r),))
        tv.selection_set("0")
        tv.bind("<Double-1>", lambda e: self._ver() if T.en_fila(tv, e) else None)
        tv.bind("<Return>", lambda e: self._ver())
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=14, pady=(0, 12))
        ttk.Button(bb, text="📄 Abrir", command=self._ver).pack(side=tk.LEFT)
        ttk.Button(bb, text="📁 Abrir carpeta", command=lambda: _abrir(self, destino, "la carpeta")).pack(side=tk.LEFT, padx=4)
        ttk.Button(bb, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT)
        prox = self._proximo(embarque)
        if prox:
            ttk.Button(bb, text=f"Siguiente borrador: {prox[1]} ▶", command=lambda: self._seguir(prox[0])).pack(
                side=tk.RIGHT, padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        _centrar(self, parent, max(Z.px(620), self.winfo_reqwidth()), self.winfo_reqheight(), escalar=False)
        tv.focus_set()

    @staticmethod
    def _proximo(embarque):
        """El borrador sin emitir que sigue por número de embarque (o el primero pendiente)."""
        emi = R.emitidos_por_embarque()
        pend = sorted(((T.clave_orden(r["embarque"]), c, r["embarque"]) for c, r in R.listar_borradores()
                       if r["embarque"] and r["embarque"] != embarque and not r["emitido"]
                       and r["embarque"].strip() not in emi))
        sig = [x for x in pend if x[0] > T.clave_orden(embarque)] or pend
        return sig[0][1:] if sig else None

    def _ver(self):
        if self.tv.selection():
            _abrir(self, self.hechos[int(self.tv.selection()[0])], "el COA")

    def _seguir(self, clave):
        self.siguiente = clave
        self.destroy()


class ElegirPLDialog(tk.Toplevel):
    """Varios PL calzan con el número escrito: elegir cuál."""

    def __init__(self, parent, hallados):
        super().__init__(parent)
        self.title("Elegir PL")
        self.transient(parent)
        self.grab_set()
        self.ruta, self.hallados = "", hallados
        ttk.Label(self, text="Hay más de un PL con ese número. El más reciente está primero.",
                  style="Nota.TLabel").pack(anchor=tk.W, padx=12, pady=(10, 6))
        self.tv = _tabla(self, (("n", "Archivo", 340), ("f", "Modificado", 130)), 8, "browse", ("n",), padx=12)
        T.hacer_ordenable(self.tv, self._llenar)
        self._llenar()
        self.tv.selection_set("0")
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, style="Accent.TButton", text="Cargar", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.tv.bind("<Return>", lambda e: self._ok())
        self.tv.bind("<Double-1>", lambda e: self._ok() if T.en_fila(self.tv, e) else None)
        _centrar(self, parent, 540, 300)
        self.tv.focus_set()
        self.tv.focus("0")

    def _llenar(self):
        self.tv.delete(*self.tv.get_children())
        for i, (r, t) in enumerate(self.hallados):
            self.tv.insert("", tk.END, iid=str(i), values=(os.path.basename(r), T.fecha_archivo(t)))
        T.reordenar(self.tv)

    def _ok(self):
        if self.tv.selection():
            self.ruta = self.hallados[int(self.tv.selection()[0])][0]
            self.destroy()


class RegistroDialog(tk.Toplevel):
    """COAs emitidos: buscar, ordenar y abrir el archivo sin pasar por el Excel."""

    COLS = (("Fecha emisión", 135), ("N° COA", 130), ("Revisión", 60), ("Cliente", 170), ("Embarque", 85),
            ("PO", 85), ("Producto", 260), ("Ficha", 65), ("Lotes", 130), ("Cajas", 60), ("Motivo", 120))

    def __init__(self, parent):
        super().__init__(parent)
        self.store = parent.store
        self.title("Registro de COAs emitidos")
        self.transient(parent)
        self.grab_set()
        try:
            self.filas = R.leer_registro()
        except Exception as e:
            self.filas = []
            messagebox.showwarning("Registro", f"No se pudo leer el registro:\n{e}", parent=parent)
        fb = ttk.Frame(self)
        fb.pack(fill=tk.X, padx=12, pady=(10, 6))
        self.q, self.v_cli = tk.StringVar(), tk.StringVar(value="Todos")
        e = _buscador(fb, self.q, self._llenar)
        _filtro(fb, "Cliente:", self.v_cli,
                ["Todos"] + sorted({f["Cliente"] for f in self.filas if f["Cliente"]}, key=S.fold), self._llenar, 28)
        self.v_vig = tk.BooleanVar(value=True)
        ttk.Checkbutton(fb, text="Solo vigentes (sin repetidos ni reemplazados)", variable=self.v_vig,
                        command=self._llenar).pack(side=tk.LEFT, padx=10)
        self.lbl_n = ttk.Label(fb, style="Nota.TLabel")
        self.lbl_n.pack(side=tk.RIGHT)
        self.tv = _tabla(self, [(c, c, w) for c, w in self.COLS], 18, "browse", ("Cliente", "Producto"), padx=12)
        T.hacer_ordenable(self.tv, self._llenar, "registro")
        self._llenar()
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="📄 Abrir COA", command=self._abrir_coa).pack(side=tk.LEFT)
        ttk.Button(bb, text="📁 Abrir carpeta", command=self._abrir_carpeta).pack(side=tk.LEFT, padx=4)
        ttk.Button(bb, text="🧾 Qué decía", command=self._que_decia).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(bb, text="📗 Abrir Excel del registro", command=lambda: _abrir(self, R.F_REGISTRO)).pack(side=tk.LEFT)
        ttk.Button(bb, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT)
        _centrar(self, parent, 1180, 560)
        _atajos_lista(self, e, self.tv, self._abrir_coa)

    def _llenar(self):
        self.tv.delete(*self.tv.get_children())
        vig = {id(f) for f in R.vigentes(self.filas)}
        for i in range(len(self.filas) - 1, -1, -1):            # lo último emitido, arriba
            f = self.filas[i]
            if self.v_vig.get() and id(f) not in vig:
                continue
            if self.v_cli.get() not in ("Todos", f["Cliente"]):
                continue
            if T.calza(self.q.get(), *(f[c] for c, _ in self.COLS)):
                self.tv.insert("", tk.END, iid=str(i), values=[f[c] for c, _ in self.COLS])
        T.reordenar(self.tv)
        self.lbl_n.configure(text=f"{len(self.tv.get_children())} de {len(self.filas)}")

    def _archivo(self):
        sel = self.tv.selection()
        if not sel:
            messagebox.showinfo("Registro", "Selecciona un COA de la lista.", parent=self)
            return None
        return os.path.normpath(self.filas[int(sel[0])]["Archivo"])

    def _que_decia(self):
        if not self._archivo():
            return
        f = self.filas[int(self.tv.selection()[0])]
        copias = C.leer_emitidos(f["N° COA"])
        if not copias:
            messagebox.showinfo("Registro", "No hay copia de los datos de este COA: se guardan desde la versión 4.2.\n\n"
                                "Lo que decía está en su PDF.", parent=self)
            return
        d = R.leer_borrador(R.clave_borrador(f["Embarque"], [f["Producto"]]))
        p = next((x for x in (d or {}).get("productos", []) if C.clave_num(x) == C.clave_num(f["Producto"])), None)
        self.wait_window(W.EmitidoDialog(self, f["N° COA"], copias, armar_modelo(self.store, d, p) if p else None))

    def _abrir_coa(self):
        base = self._archivo()
        if base:
            _abrir(self, next((base + x for x in (".pdf", ".docx") if os.path.exists(base + x)), base + ".pdf"), "el COA")

    def _abrir_carpeta(self):
        base = self._archivo()
        if base:
            _abrir(self, os.path.dirname(base), "la carpeta")


class ExtrasDialog(tk.Toplevel):
    """Campos adicionales que se imprimen en la banda del embarque (ej. Invoice, Vessel, Booking)."""

    def __init__(self, parent, extras):
        super().__init__(parent)
        self.title("Campos extra")
        self.transient(parent)
        self.grab_set()
        self.resultado = None
        ttk.Label(self, text="Se imprimen junto a los datos del embarque (en inglés, tal cual los escribas).",
                  style="Nota.TLabel").pack(anchor=tk.W, padx=12, pady=(10, 4))
        self.body = ttk.Frame(self)
        self.body.pack(fill=tk.X, padx=12)
        ttk.Label(self.body, text="Etiqueta").grid(row=0, column=0, sticky=tk.W)
        ttk.Label(self.body, text="Valor").grid(row=0, column=1, sticky=tk.W)
        self.filas = []
        for e, v in extras or []:
            self._fila(e, v)
        if not extras:
            for e in ("Invoice", "Vessel", "Booking"):
                self._fila(e, "")
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="+ Campo", command=lambda: self._fila("", "")).pack(side=tk.LEFT)
        ttk.Button(bb, style="Accent.TButton", text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 520, 320)

    def _fila(self, e, v):
        r = len(self.filas) + 1
        ve, vv = tk.StringVar(value=e), tk.StringVar(value=v)
        ttk.Entry(self.body, textvariable=ve, width=22).grid(row=r, column=0, padx=2, pady=1)
        ttk.Entry(self.body, textvariable=vv, width=40).grid(row=r, column=1, padx=2, pady=1)
        self.filas.append((ve, vv))

    def _ok(self):
        self.resultado = [(e.get().strip(), v.get().strip()) for e, v in self.filas
                          if e.get().strip() and v.get().strip()]
        self.destroy()


# =====================================================================
# SELECTOR DE FICHA (se usa una sola vez por producto)
# =====================================================================

class SelectorFicha(tk.Toplevel):
    def __init__(self, parent, store, cliente, producto, permitir_sin_ficha=False):
        super().__init__(parent)
        self.title("Elegir ficha técnica")
        self.sin_ficha = False
        self.transient(parent)
        self.grab_set()
        self.store, self.cliente, self.producto = store, cliente, producto
        self.codigo = None
        ttk.Label(self, text="Producto del PL:", style="Nota.TLabel").pack(anchor=tk.W, padx=12, pady=(10, 0))
        ttk.Label(self, text=producto, font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, padx=12)
        ttk.Label(self, text="Las primeras son las más probables. La elección queda guardada para los próximos PL.",
                  style="Info.TLabel").pack(anchor=tk.W, padx=12, pady=(2, 6))
        fb = ttk.Frame(self)
        fb.pack(fill=tk.X, padx=12)
        self.q, self.v_car, self.v_tipo = tk.StringVar(), tk.StringVar(value="Todas"), tk.StringVar(value="Todos")
        e = _buscador(fb, self.q, self._llenar, 28)
        _filtro(fb, "Carpeta:", self.v_car, _carpetas(store), self._llenar, 30)
        _filtro(fb, "Tipo:", self.v_tipo, ["Todos", "Orgánico", "Convencional"], self._llenar, 13)
        self.tv = _tabla(self, (("codigo", "Código", 80), ("producto", "Producto", 330), ("marca", "Carpeta / marca", 220),
                                ("org", "Org.", 55), ("rev", "Revisión", 110)), 16, "browse", ("producto", "marca"),
                         padx=12, pady=6)
        T.hacer_ordenable(self.tv, self._llenar)
        self.tv.bind("<<TreeviewSelect>>", lambda e: self._detalle())
        self.det = tk.Text(self, height=7, wrap=tk.WORD, font=("Consolas", 8))
        self.det.pack(fill=tk.X, padx=12)
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, style="Accent.TButton", text="Usar esta ficha", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        if permitir_sin_ficha:
            ttk.Button(bb, text="Sin ficha (todo manual)", command=self._ninguna).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bb, text="📄 Ver ficha (PDF)", command=lambda: self.tv.selection() and _abrir_ficha_pdf(
            self, self.store, self.tv.selection()[0])).pack(side=tk.LEFT)
        self._sugeridas = store.sugerir(cliente, producto, limite=60)
        self._llenar()
        _centrar(self, parent, 940, 620)
        _atajos_lista(self, e, self.tv, self._ok)

    def _llenar(self):
        q, car, tipo = self.q.get().strip(), self.v_car.get(), self.v_tipo.get()
        self.tv.delete(*self.tv.get_children())
        if q or car != "Todas" or tipo != "Todos":
            lista = [f for f in self.store.fichas.values() if _calza_filtros(f, q, car, tipo)]
            lista.sort(key=lambda f: f["codigo"])
        else:
            lista = self._sugeridas
        for f in lista:
            self.tv.insert("", tk.END, iid=f["codigo"], values=(
                f["codigo"], f.get("producto", ""), f.get("archivo", "").split("/")[0].split("\\")[0],
                "Sí" if f.get("organico") else "", f.get("revision", "")))
        T.reordenar(self.tv)
        hijos = self.tv.get_children()
        if hijos:
            self.tv.selection_set(hijos[0])

    def _detalle(self):
        sel = self.tv.selection()
        self.det.delete("1.0", tk.END)
        if not sel:
            return
        f = self.store.fichas[sel[0]]
        lin = [f"Archivo: {f.get('archivo', '')}", f"Brix: {f.get('brix', '')}   pH: {f.get('ph', '')}",
               "Micro: " + "; ".join(f"{m['parametro']} {m['spec']}" for m in f.get("micro", []))[:400],
               "Defectos: " + "; ".join(f"{d['parametro']} {d['limite']}" for d in S.defectos_para_coa(f))[:400]]
        self.det.insert("1.0", "\n".join(lin))

    def _ok(self):
        sel = self.tv.selection()
        if sel:
            self.codigo = sel[0]
            self.destroy()

    def _ninguna(self):
        self.sin_ficha = True
        self.destroy()


# =====================================================================
# CALIDAD (defectos promedio, Brix, pH)
# =====================================================================

class CalidadDialog(tk.Toplevel):
    """Parámetros de calidad: todo editable (nombre, límite, resultado), se pueden quitar y agregar filas."""

    def __init__(self, parent, store, ficha, producto, previo=None):
        super().__init__(parent)
        self.title("Calidad")
        self.transient(parent)
        self.grab_set()
        self.store, self.ficha, self.producto = store, ficha, producto
        self.resultado = None
        self.nota_mix = bool((previo or {}).get("nota_mix"))
        # De qué ficha son los límites y cuál estaba asignada: sirve para avisar si después cambia
        self.origen = {k: (previo or {}).get(k) for k in ("ficha", "ficha_asignada", "limites_ok")} if (previo or {}).get("orden") \
            else {"ficha": (ficha or {}).get("codigo"), "ficha_asignada": (ficha or {}).get("codigo")}
        self.asignada = (ficha or {}).get("codigo")
        ttk.Label(self, text=producto, font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, padx=12, pady=(10, 0))
        self.lbl_ficha = ttk.Label(self, style="Nota.TLabel", wraplength=Z.px(820))
        self.lbl_ficha.pack(anchor=tk.W, padx=12, pady=(0, 6))
        cont = ttk.Frame(self)
        cont.pack(fill=tk.BOTH, expand=True, padx=12)
        canvas = tk.Canvas(cont, highlightthickness=0)
        sb = ttk.Scrollbar(cont, orient=tk.VERTICAL, command=canvas.yview)
        self.sf = ttk.Frame(canvas)
        canvas.create_window((0, 0), window=self.sf, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        self.sf.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.LEFT, fill=tk.Y)
        for i, t in enumerate(("Parámetro", "Límite", "Resultado")):
            ttk.Label(self.sf, text=t, font=("Segoe UI", 9, "bold")).grid(row=0, column=i, sticky=tk.W, padx=4)
        self.filas = []
        self._fila_n = 0
        if previo and previo.get("orden"):
            for f in previo["orden"]:
                self._fila(f["parametro"], f.get("limite", ""), f.get("resultado", ""),
                           orig=f.get("orig"))["solo_coa"] = f.get("solo_coa")
        elif ficha:
            self._cargar_ficha(ficha)
        else:
            for n in ("°Brix", "pH", "Color variation", "Foreign matter"):
                self._fila(n, "", "")
        self._texto_ficha()
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="+ Parámetro", command=lambda: self._fila("", "", "")).pack(side=tk.LEFT)
        ttk.Button(bb, text="📚 Cargar estándar de una ficha…", command=self._elegir_ficha).pack(side=tk.LEFT, padx=6)
        ttk.Button(bb, text="Vacíos = 0", command=self._ceros).pack(side=tk.LEFT)
        ttk.Label(bb, text="El % se agrega solo cuando el límite está en %.", style="Nota.TLabel").pack(side=tk.LEFT, padx=8)
        ttk.Button(bb, style="Accent.TButton", text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
        salir = _salida_segura(self, lambda: [(f["vn"].get(), f["vl"].get(), f["vr"].get()) for f in self.filas
                                              if not f["borrada"]], "Calidad")
        ttk.Button(bb, text="Cancelar", command=salir).pack(side=tk.RIGHT, padx=6)
        _rueda(self, canvas)
        _centrar(self, parent, 1060, 620)
        self.after(100, self._nav)

    def _texto_ficha(self):
        if self.ficha:
            t = (f"Estándar: ficha {self.ficha['codigo']} · {self.ficha.get('producto', '')}. Todo es editable: "
                 "cambia nombres o límites, quita filas con ✕ o agrega las que necesites. Las filas sin resultado "
                 "no se imprimen. En mezclas el límite es el promedio de los ingredientes.")
        else:
            t = ("Sin ficha asignada: escribe los parámetros a mano o carga el estándar de una ficha. "
                 "Las filas sin resultado no se imprimen.")
        self.lbl_ficha.configure(text=t)

    def _nav(self):
        vivos = [f["er"] for f in self.filas if not f["borrada"]]
        if vivos:
            register_arrow_nav(vivos)

    def _cargar_ficha(self, ficha):
        self.nota_mix = False
        editados = ficha.get("limites_editados", {})
        self._fila("°Brix", ficha.get("brix", ""), "")
        self._fila("pH", ficha.get("ph", ""), "")
        for d in S.defectos_para_coa(ficha):
            lim = editados.get(d["parametro"], d["limite"])
            lim_prom, se_prom = S.promedio_limite(lim)
            self.nota_mix = self.nota_mix or se_prom
            self._fila(d["parametro"], lim_prom, "", orig=lim)

    def _elegir_ficha(self):
        dlg = SelectorFicha(self, self.store, "", self.producto)
        self.wait_window(dlg)
        if not dlg.codigo:
            return
        ficha = self.store.fichas.get(dlg.codigo)
        if not ficha:
            return
        hay = any(not f["borrada"] and f["vr"].get().strip() for f in self.filas)
        if hay and not messagebox.askyesno("Calidad", "Se reemplazarán las filas actuales. ¿Continuar?", parent=self):
            return
        for f in self.filas:
            self._borrar(f)
        self.ficha = ficha
        self.origen = {"ficha": ficha["codigo"], "ficha_asignada": self.asignada}
        self._cargar_ficha(ficha)
        self._texto_ficha()
        self._nav()

    def _fila(self, nombre, limite, resultado, orig=None):
        self._fila_n += 1
        r = self._fila_n
        vn, vl, vr = tk.StringVar(value=nombre), tk.StringVar(value=limite), tk.StringVar(value=resultado)
        en = ttk.Entry(self.sf, textvariable=vn, width=26)
        en.grid(row=r, column=0, padx=4, pady=2, sticky=tk.W)
        el = ttk.Entry(self.sf, textvariable=vl, width=42)
        el.grid(row=r, column=1, padx=4, pady=2, sticky=tk.W)
        er = ttk.Entry(self.sf, textvariable=vr, width=14)
        er.grid(row=r, column=2, padx=4, pady=2)
        fila = {"vn": vn, "vl": vl, "vr": vr, "er": er, "orig": orig if orig is not None else limite,
                "borrada": False, "widgets": [en, el, er]}
        er.bind("<FocusOut>", lambda e, f=fila: self._completar_pct(f))
        b0 = ttk.Button(self.sf, text="0", width=2, command=lambda f=fila: self._cero(f))
        b0.grid(row=r, column=3, padx=(2, 0))
        bx = ttk.Button(self.sf, text="✕", width=2, command=lambda f=fila: (self._borrar(f), self._nav()))
        bx.grid(row=r, column=4, padx=2)
        fila["widgets"] += [b0, bx]
        if orig is not None and orig != limite:
            lb = ttk.Label(self.sf, text="promedio", style="Info.TLabel")
            lb.grid(row=r, column=6, sticky=tk.W)
            fila["widgets"].append(lb)
        import coa3_revisor as V
        try:
            _, motivos = V.analizar(nombre, orig if orig is not None else limite, es_mezcla=bool(orig and orig != limite))
        except Exception:
            motivos = []
        if motivos and self.ficha and V.esta_ok(self.ficha["codigo"], nombre, orig if orig is not None else limite):
            motivos = []
        if any(len(V.partir(x)) > 1 for x in (limite, orig or "")):
            bc = ttk.Button(self.sf, text="🧮", width=3, command=lambda f=fila: self._calcular(f))
            bc.grid(row=r, column=5, padx=2)
            fila["widgets"].append(bc)
        if motivos and limite:
            lw = ttk.Label(self.sf, text="⚠ revisar", style="Aviso.TLabel")
            lw.grid(row=r, column=7, sticky=tk.W, padx=4)
            lw.bind("<Button-1>", lambda e, m="; ".join(motivos): messagebox.showinfo(
                "Límite para revisar", m + "\n\nCorrígelo aquí para este COA, o en 📚 Fichas → Revisar límites "
                "para que quede bien en la base.", parent=self))
            fila["widgets"].append(lw)
        self.filas.append(fila)
        return fila

    def _calcular(self, fila):
        import coa3_revisor as V
        lim = fila["vl"].get()
        if len(V.partir(lim)) < 2 and fila["orig"]:
            lim = fila["orig"]
        dlg = ValoresDialog(self, fila["vn"].get(), lim)
        self.wait_window(dlg)
        if dlg.resultado:
            fila["vl"].set(dlg.resultado)
            self._completar_pct(fila)

    def _borrar(self, fila):
        fila["borrada"] = True
        for w in fila["widgets"]:
            w.grid_forget()

    @staticmethod
    def _cero_de(fila):
        """'0%' si el límite del parámetro está en %, si no '0'."""
        return "0%" if D.es_porcentaje(fila["vl"].get()) else "0"

    def _cero(self, fila):
        fila["vr"].set(self._cero_de(fila))

    def _completar_pct(self, fila):
        r = fila["vr"].get().strip()
        if r and D.es_porcentaje(fila["vl"].get()) and re.fullmatch(r"[<>]?\s*\d+(?:[.,]\d+)?", r):
            fila["vr"].set(r + "%")

    def _ceros(self):
        for f in self.filas:
            n = f["vn"].get().strip()
            if not f["borrada"] and n and n.lower() not in ("°brix", "brix", "ph") and not f["vr"].get().strip() \
                    and C.tipo_limite(f["vl"].get()) not in ("rango", "minimo"):      # 0 no cumple '180 to 550'
                f["vr"].set(self._cero_de(f))

    def _ok(self):
        filas, brix, ph, orden = [], {}, {}, []
        editados = dict((self.ficha or {}).get("limites_editados", {}))
        nombres_ficha = {d["parametro"] for d in S.defectos_para_coa(self.ficha)} if self.ficha else set()
        cambiados = {}
        for f in self.filas:
            if f["borrada"]:
                continue
            n, l, r = f["vn"].get().strip(), f["vl"].get().strip(), f["vr"].get().strip()
            if not n:
                continue
            orden.append({"parametro": n, "limite": l, "resultado": r, "orig": f["orig"],
                          "solo_coa": f.get("solo_coa")})
            if n.lower() in ("°brix", "brix"):
                brix = {"limite": l, "resultado": r}
            elif n.lower() == "ph":
                ph = {"limite": l, "resultado": r}
            else:
                filas.append({"parametro": n, "limite": l, "resultado": r})
                orig = f["orig"] or ""
                if (n in nombres_ficha and l != orig and l != S.promedio_limite(orig)[0]
                        and l not in (f.get("solo_coa"), editados.get(n))):
                    cambiados[n] = (orig, l)
        if cambiados:
            resp = messagebox.askyesnocancel(
                "Límites cambiados", f"Cambiaste límites de la ficha {self.ficha['codigo']}:\n\n" + "\n".join(
                    f"• {n}: {o or '(vacío)'}  →  {l or '(vacío)'}" for n, (o, l) in cambiados.items()) +
                "\n\n¿Guardarlos también en la ficha, para los próximos COA?\n\n"
                "Sí = quedan en la ficha.\nNo = solo para este COA.", parent=self)
            if resp is None:
                return
            for n, (_, l) in cambiados.items():
                if resp:
                    editados[n] = l
                else:
                    for o in orden:
                        if o["parametro"] == n:
                            o["solo_coa"] = l
        if self.ficha and editados != self.ficha.get("limites_editados", {}):
            self.ficha["limites_editados"] = editados
            aviso = self.store.guardar_db()
            if aviso:
                messagebox.showwarning("Base de fichas", aviso, parent=self)
        self.resultado = {"filas": filas, "brix": brix, "ph": ph, "nota_mix": self.nota_mix, "orden": orden,
                          **{k: v for k, v in self.origen.items() if v}}
        self.destroy()


# =====================================================================
# OPCIONES DEL COA (pesticidas, orgánico/convencional, organoléptico, micro)
# =====================================================================

class OpcionesDialog(tk.Toplevel):
    def __init__(self, parent, store, cliente, producto, ficha, formato_nombre, previo=None):
        super().__init__(parent)
        self.title("Opciones del COA")
        self.transient(parent)
        self.grab_set()
        self.store = store
        self.resultado = None
        prev = previo or {}
        r = store.reglas
        ttk.Label(self, text=producto, font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, padx=12, pady=(10, 4))
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)

        # --- pesticidas
        fp = ttk.Frame(nb)
        nb.add(fp, text="  Pesticidas  ")
        libre = store.texto_pesticidas(cliente, ficha, producto) == r.get("texto_pesticidas_free")
        self.pest_base = ("free" if libre else "mrl", store.texto_pesticidas(cliente, ficha, producto).strip())
        organico_def = bool(ficha and ficha.get("organico")) or "organic" in S.fold(producto)
        pp = prev.get("pesticidas", {})
        self.v_incluir = tk.BooleanVar(value=pp.get("incluir", True))
        self.v_tipo = tk.StringVar(value=pp.get("tipo") or ("free" if store.texto_pesticidas(cliente, ficha, producto)
                                                            == r.get("texto_pesticidas_free") else "mrl"))
        self.v_texto = tk.StringVar(value=pp.get("texto") or (r.get("texto_pesticidas_free") if self.v_tipo.get() == "free"
                                                             else r.get("texto_pesticidas_mrl")))
        ttk.Checkbutton(fp, text="Incluir declaración de pesticidas en el COA", variable=self.v_incluir).pack(
            anchor=tk.W, padx=10, pady=(12, 6))
        ttk.Radiobutton(fp, text="Convencional (cumple LMR del mercado de destino)", value="mrl", variable=self.v_tipo,
                        command=self._tipo).pack(anchor=tk.W, padx=24)
        ttk.Radiobutton(fp, text="Orgánico (libre de residuos químicos)", value="free", variable=self.v_tipo,
                        command=self._tipo).pack(anchor=tk.W, padx=24)
        ttk.Label(fp, text="Texto que se imprime (editable):").pack(anchor=tk.W, padx=10, pady=(10, 2))
        ttk.Entry(fp, textvariable=self.v_texto, width=95).pack(anchor=tk.W, padx=10)
        if organico_def:
            ttk.Label(fp, text="La ficha o el nombre indican producto orgánico.", style="Nota.TLabel").pack(
                anchor=tk.W, padx=10, pady=6)

        # --- organoléptico
        fo = ttk.Frame(nb)
        nb.add(fo, text="  Organoléptico  ")
        self.org_body = ttk.Frame(fo)
        self.org_body.pack(fill=tk.X, padx=10, pady=10)
        self.org = []
        for par, txt in prev.get("organoleptico", r.get("organoleptico", [])):
            self._fila_org(par, txt)
        ttk.Button(fo, text="+ Fila", command=lambda: self._fila_org("", "")).pack(anchor=tk.W, padx=10)

        # --- micro
        fm = ttk.Frame(nb)
        nb.add(fm, text="  Microbiología (specs)  ")
        ttk.Label(fm, text=f"Formato: {formato_nombre}. Desmarca para no imprimir un parámetro; puedes cambiar el "
                           "nombre de la columna y la especificación.", style="Nota.TLabel", wraplength=Z.px(780)).pack(
            anchor=tk.W, padx=10, pady=(8, 4))
        mb = ttk.Frame(fm)
        mb.pack(fill=tk.X, padx=10)
        for i, t in enumerate(("Imprimir", "Columna (nombre)", "Especificación", "Origen")):
            ttk.Label(mb, text=t, font=("Segoe UI", 8, "bold")).grid(row=0, column=i, sticky=tk.W, padx=3)
        fmt = config.get("micro_formats", {}).get(formato_nombre, {})
        pm = limpiar_opciones(prev).get("micro", {})
        self.micro, self.base = {}, {}
        for i, p in enumerate(D.columnas_micro(store, cliente, producto, ficha, formato_nombre, fmt), 1):
            spec, origen = p["spec"], p["origen"]
            pv = pm.get(p["clave"], {})
            vi = tk.BooleanVar(value=pv.get("incluir", True))
            self.base[p["clave"]] = (D.encabezado_col(p), spec)
            vn = tk.StringVar(value=pv.get("titulo") or D.encabezado_col(p))
            vs = tk.StringVar(value=pv.get("spec", spec))
            ttk.Checkbutton(mb, variable=vi).grid(row=i, column=0)
            ttk.Entry(mb, textvariable=vn, width=22).grid(row=i, column=1, padx=3, pady=1)
            ttk.Entry(mb, textvariable=vs, width=36).grid(row=i, column=2, padx=3, pady=1)
            cambiada = "spec" in pv and pv["spec"] != spec
            ttk.Label(mb, text=f"Cambiada a mano (era {spec or 'vacía'})"[:52] if cambiada else origen[:40],
                      style="Aviso.TLabel" if cambiada else "Nota.TLabel").grid(row=i, column=3, sticky=tk.W, padx=3)
            self.micro[p["clave"]] = (vi, vn, vs)

        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, style="Accent.TButton", text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 860, 520)

    def _tipo(self):
        r = self.store.reglas
        self.v_texto.set(r.get("texto_pesticidas_free") if self.v_tipo.get() == "free" else r.get("texto_pesticidas_mrl"))

    def _fila_org(self, par, txt):
        i = len(self.org)
        vp, vt = tk.StringVar(value=par), tk.StringVar(value=txt)
        ep = ttk.Entry(self.org_body, textvariable=vp, width=20)
        et = ttk.Entry(self.org_body, textvariable=vt, width=62)
        ep.grid(row=i, column=0, padx=2, pady=1)
        et.grid(row=i, column=1, padx=2, pady=1)
        item = [vp, vt, False]
        bx = ttk.Button(self.org_body, text="✕", width=2)
        bx.grid(row=i, column=2)
        bx.configure(command=lambda: (item.__setitem__(2, True), ep.grid_forget(), et.grid_forget(), bx.grid_forget()))
        self.org.append(item)

    def _ok(self):
        # Solo se guarda lo que cambió: lo demás sigue a la ficha y a las reglas aunque cambien después
        r = self.store.reglas
        res = {"v": 2, "micro": {}}
        texto = self.v_texto.get().strip()
        if not self.v_incluir.get() or (self.v_tipo.get(), texto) != self.pest_base:
            res["pesticidas"] = {"incluir": self.v_incluir.get(), "tipo": self.v_tipo.get(), "texto": texto}
        org = [[p.get().strip(), t.get().strip()] for p, t, borrada in self.org if not borrada and p.get().strip()]
        if org != [[a.strip(), b.strip()] for a, b in r.get("organoleptico", [])]:
            res["organoleptico"] = org
        for k, (vi, vn, vs) in self.micro.items():
            titulo, spec = self.base[k]
            d = {}
            if not vi.get():
                d["incluir"] = False
            if vn.get().strip() and vn.get().strip() != titulo:
                d["titulo"] = vn.get().strip()
            if vs.get().strip() != spec.strip():
                d["spec"] = vs.get().strip()
            if d:
                res["micro"][k] = d
        self.resultado = res
        self.destroy()


# =====================================================================
# AJUSTES
# =====================================================================

class AjustesDialog(tk.Toplevel):
    def __init__(self, parent, store):
        super().__init__(parent)
        self.title("Ajustes del COA nuevo")
        self.transient(parent)
        self.grab_set()
        self.store = store
        a = store.ajustes
        self.v = {k: tk.StringVar(value=a.get(k, "")) for k in
                  ("firmante", "cargo", "firma_img", "logo_img", "empresa", "direccion", "carpeta_fichas",
                   "carpeta_salida")}
        g = ttk.Frame(self)
        g.pack(fill=tk.X, padx=12, pady=10)
        filas = [("Firmante", "firmante", None), ("Cargo", "cargo", None),
                 ("Imagen de firma", "firma_img", "img"), ("Logo por defecto", "logo_img", "img"),
                 ("Empresa", "empresa", None), ("Dirección", "direccion", None),
                 ("Carpeta de fichas técnicas", "carpeta_fichas", "dir"),
                 ("Carpeta de exportación (con subcarpetas por cliente)", "carpeta_salida", "dir")]
        for i, (etq, k, tipo) in enumerate(filas):
            ttk.Label(g, text=etq).grid(row=i, column=0, sticky=tk.E, padx=4, pady=3)
            ttk.Entry(g, textvariable=self.v[k], width=44).grid(row=i, column=1, sticky=tk.W, pady=3)
            if tipo:
                ttk.Button(g, text="…", width=3, command=lambda k=k, t=tipo: self._buscar(k, t)).grid(
                    row=i, column=2, padx=3)
        dc = ttk.LabelFrame(self, text=" Control documental del formato (se imprime en el pie de cada página) ")
        dc.pack(fill=tk.X, padx=12, pady=4)
        self.v_doc = {}
        for i, (k, etq) in enumerate((("codigo", "Código"), ("version", "Versión"), ("revision", "Revisión"),
                                       ("vigencia", "Fecha"))):
            ttk.Label(dc, text=etq).grid(row=0, column=i * 2, sticky=tk.E, padx=(8, 3), pady=4)
            v = tk.StringVar(value=a.get(f"doc_{k}", ""))
            ttk.Entry(dc, textvariable=v, width=14).grid(row=0, column=i * 2 + 1, sticky=tk.W, pady=4)
            self.v_doc[k] = v
        ttk.Label(dc, text="Déjalos vacíos hasta que Control Documental los asigne; vacíos no se imprimen.",
                  style="Nota.TLabel").grid(row=1, column=0, columnspan=8, sticky=tk.W, padx=8, pady=(0, 4))
        self.v_rangos = tk.BooleanVar(value=bool(a.get("mostrar_rangos_fechas", False)))
        ttk.Checkbutton(self, text="Mostrar 'Production' y 'Best before' en el recuadro del producto "
                                   "(las fechas siempre van en el detalle de lotes)",
                        variable=self.v_rangos).pack(anchor=tk.W, padx=14, pady=(0, 4))
        cf = ttk.LabelFrame(self, text=" Colores del documento ")
        cf.pack(fill=tk.X, padx=12, pady=4)
        self.colores = {}
        for i, (k, etq, defecto) in enumerate((("color_principal", "Principal (títulos, encabezados de tabla)", "16324F"),
                                               ("color_suave", "Suave (fondos de bandas y filas de spec)", "EEF3F8"))):
            v = tk.StringVar(value=(a.get(k) or defecto).lstrip("#").upper())
            ttk.Label(cf, text=etq).grid(row=i, column=0, sticky=tk.E, padx=4, pady=3)
            muestra = tk.Label(cf, width=4, relief="solid", bd=1, bg="#" + v.get())
            muestra.grid(row=i, column=1, padx=4)
            ttk.Entry(cf, textvariable=v, width=9).grid(row=i, column=2, padx=2)
            ttk.Button(cf, text="Elegir…", command=lambda v=v, mu=muestra: self._color(v, mu)).grid(row=i, column=3)
            ttk.Button(cf, text="Original", command=lambda v=v, mu=muestra, d=defecto: (v.set(d), mu.configure(bg="#" + d))
                       ).grid(row=i, column=4, padx=4)
            self.colores[k] = v
        lf = ttk.LabelFrame(self, text=" Logo por cliente (si el nombre del cliente contiene la palabra) ")
        lf.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)
        self.lf_body = ttk.Frame(lf)
        self.lf_body.pack(fill=tk.X, padx=6, pady=4)
        self.logos = []
        for item in a.get("logos_cliente", []):
            self._fila_logo(item.get("cliente", ""), item.get("logo", ""))
        ttk.Button(lf, text="+ Agregar cliente", command=lambda: self._fila_logo("", "")).pack(anchor=tk.W, padx=6,
                                                                                              pady=4)
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, style="Accent.TButton", text="Guardar", command=self._guardar).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 900, 720)

    def _color(self, var, muestra):
        from tkinter import colorchooser
        _, hexa = colorchooser.askcolor(color="#" + var.get(), parent=self, title="Elegir color")
        if hexa:
            var.set(hexa.lstrip("#").upper())
            muestra.configure(bg=hexa)

    def _fila_logo(self, cliente, logo):
        r = len(self.logos)
        vc, vl = tk.StringVar(value=cliente), tk.StringVar(value=logo)
        ttk.Entry(self.lf_body, textvariable=vc, width=18).grid(row=r, column=0, padx=3, pady=2)
        ttk.Entry(self.lf_body, textvariable=vl, width=48).grid(row=r, column=1, padx=3, pady=2)
        ttk.Button(self.lf_body, text="…", width=3,
                   command=lambda: self._buscar_var(vl)).grid(row=r, column=2, padx=3)
        self.logos.append((vc, vl))

    def _copiar_img(self, ruta):
        if not ruta:
            return ""
        os.makedirs(S.IMG_DIR, exist_ok=True)
        destino = os.path.join(S.IMG_DIR, os.path.basename(ruta))
        if os.path.abspath(ruta) != os.path.abspath(destino):
            shutil.copy2(ruta, destino)
        return os.path.relpath(destino, S.DIR)

    def _buscar_var(self, var):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Imagen", "*.png *.jpg *.jpeg")])
        if p:
            var.set(self._copiar_img(p))

    def _buscar(self, k, tipo):
        if tipo == "img":
            self._buscar_var(self.v[k])
            if k == "firma_img" and self.v[k].get():
                ruta = S.ruta_img(self.v[k].get())
                try:
                    from PIL import Image
                    with Image.open(ruta) as im:
                        chica = im.width < 800
                    if chica and messagebox.askyesno(
                            "Firma", "La imagen es de baja resolución. ¿La mejoro (más nítida, fondo transparente)?",
                            parent=self):
                        base = os.path.splitext(ruta)[0] + "_hd.png"
                        S.mejorar_firma(ruta, base)
                        self.v[k].set(os.path.relpath(base, S.DIR))
                except Exception as e:
                    messagebox.showwarning("Firma", f"No se pudo mejorar la imagen: {e}", parent=self)
        else:
            p = filedialog.askdirectory(parent=self)
            if p:
                self.v[k].set(p)

    def _guardar(self):
        for k, v in self.v.items():
            self.store.ajustes[k] = v.get().strip()
        self.store.ajustes["mostrar_rangos_fechas"] = self.v_rangos.get()
        for k, v in self.v_doc.items():
            self.store.ajustes[f"doc_{k}"] = v.get().strip()
        for k, v in self.colores.items():
            val = v.get().strip().lstrip("#").upper()
            if re.fullmatch(r"[0-9A-F]{6}", val):
                self.store.ajustes[k] = val
        self.store.ajustes["logos_cliente"] = [{"cliente": c.get().strip(), "logo": l.get().strip()}
                                               for c, l in self.logos if c.get().strip()]
        self.store.guardar_ajustes()
        self.destroy()


# =====================================================================
# REGLAS
# =====================================================================

class ReglasDialog(tk.Toplevel):
    def __init__(self, parent, store):
        super().__init__(parent)
        self.title("Reglas de especificaciones")
        self.transient(parent)
        self.grab_set()
        self.store = store
        r = store.reglas
        pf = ttk.LabelFrame(self, text=" ¿Qué especificación micro manda? ")
        pf.pack(fill=tk.X, padx=12, pady=(10, 6))
        self.prio = tk.StringVar(value=r.get("prioridad_micro", "ficha"))
        for val, txt in (("ficha", "La ficha técnica vigente (recomendado: es el documento controlado)"),
                         ("plantilla", "La plantilla antigua del cliente"),
                         ("mas_estricta", "La más estricta de las dos")):
            ttk.Radiobutton(pf, text=txt, value=val, variable=self.prio).pack(anchor=tk.W, padx=8, pady=1)
        ttk.Label(pf, text="Si la ficha no trae un parámetro (ej. Hepatitis A), se usa el de la plantilla antigua.",
                  style="Nota.TLabel").pack(anchor=tk.W, padx=8, pady=(2, 6))

        ef = ttk.LabelFrame(self, text=" Excepciones (mandan sobre todo lo anterior) ")
        ef.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)
        enc = ttk.Frame(ef)
        enc.pack(fill=tk.X, padx=6)
        for i, (t, w) in enumerate((("Cliente contiene", 16), ("Ficha (* = todas)", 14),
                                    ("Parámetro", 14), ("Especificación", 18), ("Nota", 34))):
            ttk.Label(enc, text=t, width=w).grid(row=0, column=i, padx=2)
        self.ex_body = ttk.Frame(ef)
        self.ex_body.pack(fill=tk.X, padx=6)
        self.exc = []
        claves = ["tpc", "coliforms", "ecoli", "saureus", "yeast", "mold", "yeast_mold", "salmonella", "listeria",
                  "listeria_mono", "hepa", "noro", "noro_gi", "noro_gii", "stec"]
        self._claves = claves
        for e in r.get("excepciones", []):
            self._fila_exc(e)
        ttk.Button(ef, text="+ Agregar excepción", command=lambda: self._fila_exc({})).pack(anchor=tk.W, padx=6,
                                                                                          pady=4)
        tf = ttk.LabelFrame(self, text=" Textos ")
        tf.pack(fill=tk.X, padx=12, pady=6)
        self.t_mrl = tk.StringVar(value=r.get("texto_pesticidas_mrl", ""))
        self.t_free = tk.StringVar(value=r.get("texto_pesticidas_free", ""))
        self.t_cli = tk.StringVar(value=", ".join(r.get("pesticidas_free_clientes", [])))
        for i, (etq, var) in enumerate((("Pesticidas (convencional)", self.t_mrl),
                                        ("Pesticidas (orgánico)", self.t_free),
                                        ("Clientes que usan el texto orgánico", self.t_cli))):
            ttk.Label(tf, text=etq).grid(row=i, column=0, sticky=tk.E, padx=4, pady=2)
            ttk.Entry(tf, textvariable=var, width=80).grid(row=i, column=1, sticky=tk.W, pady=2)
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, style="Accent.TButton", text="Guardar", command=self._guardar).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 860, 560)

    def _fila_exc(self, e):
        r = len(self.exc)
        vs = [tk.StringVar(value=e.get(k, "*" if k == "ficha" else "")) for k in
              ("cliente", "ficha", "parametro", "spec", "nota")]
        ttk.Entry(self.ex_body, textvariable=vs[0], width=16).grid(row=r, column=0, padx=2, pady=1)
        ttk.Entry(self.ex_body, textvariable=vs[1], width=14).grid(row=r, column=1, padx=2, pady=1)
        ttk.Combobox(self.ex_body, textvariable=vs[2], values=self._claves, width=12).grid(row=r, column=2, padx=2)
        ttk.Entry(self.ex_body, textvariable=vs[3], width=18).grid(row=r, column=3, padx=2)
        ttk.Entry(self.ex_body, textvariable=vs[4], width=34).grid(row=r, column=4, padx=2)
        self.exc.append(vs)

    def _guardar(self):
        r = self.store.reglas
        r["prioridad_micro"] = self.prio.get()
        r["excepciones"] = [dict(zip(("cliente", "ficha", "parametro", "spec", "nota"), (v.get().strip() for v in vs)))
                            for vs in self.exc if vs[2].get().strip() and vs[3].get().strip()]
        r["texto_pesticidas_mrl"] = self.t_mrl.get().strip()
        r["texto_pesticidas_free"] = self.t_free.get().strip()
        r["pesticidas_free_clientes"] = [x.strip() for x in self.t_cli.get().split(",") if x.strip()]
        self.store.guardar_reglas()
        self.destroy()


# =====================================================================
# FICHAS TÉCNICAS
# =====================================================================


class ValoresDialog(tk.Toplevel):
    """Calculadora para límites con varios valores ('5%; 1%'): sacar el promedio o ponerle nombre a cada valor."""

    ETIQUETAS = {
        "color": ("immature", "uncolored", "light/dark", "green", "color variation"),
        "stem": ("<1/8″", "1/8″–½″", ">½″"),
        "insect": ("insect damage", "insects"),
        "damage": ("mechanical", "sun", "insect bite", "mould", "russet", "decay"),
    }

    def __init__(self, parent, parametro, limite):
        super().__init__(parent)
        import coa3_revisor as V
        self.V = V
        self.title("Calculadora de límites")
        self.transient(parent)
        self.grab_set()
        self.resultado = None
        ttk.Label(self, text=parametro or "Límite", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, padx=14, pady=(10, 0))
        ttk.Label(self, text=f"Actual: {limite}", style="Nota.TLabel", wraplength=Z.px(520)).pack(anchor=tk.W, padx=14)
        self.body = ttk.Frame(self)
        self.body.pack(fill=tk.X, padx=14, pady=(8, 2))
        for i, t in enumerate(("Usar", "Valor", "Qué mide (opcional)")):
            ttk.Label(self.body, text=t, font=("Segoe UI", 8, "bold")).grid(row=0, column=i, sticky=tk.W, padx=3)
        claves = S.fold(parametro or "")
        self.sugeridas = [x for k, xs in self.ETIQUETAS.items() if k in claves for x in xs]
        self.filas = []
        for v in V.valores_de(limite) or [{"texto": "", "etiqueta": ""}]:
            self._fila(v["texto"], v["etiqueta"])
        ttk.Button(self, text="+ Valor", command=lambda: self._fila("", "")).pack(anchor=tk.W, padx=16)
        self.v_red = tk.BooleanVar(value=True)
        fp = ttk.LabelFrame(self, text=" Promedio ")
        fp.pack(fill=tk.X, padx=14, pady=(10, 4))
        ttk.Checkbutton(fp, text="Redondear al 0,5 más cercano", variable=self.v_red, command=self._ver).pack(
            anchor=tk.W, padx=8, pady=(4, 0))
        l1 = ttk.Frame(fp)
        l1.pack(fill=tk.X, padx=8, pady=6)
        self.lbl_prom = ttk.Label(l1, font=("Segoe UI", 12, "bold"), wraplength=Z.px(360))
        self.lbl_prom.pack(side=tk.LEFT)
        self.b_prom = ttk.Button(l1, text="Usar promedio", command=lambda: self._usar(self._prom))
        self.b_prom.pack(side=tk.RIGHT)
        fe = ttk.LabelFrame(self, text=" Mantener cada valor con su nombre ")
        fe.pack(fill=tk.X, padx=14, pady=4)
        l2 = ttk.Frame(fe)
        l2.pack(fill=tk.X, padx=8, pady=6)
        self.lbl_etq = ttk.Label(l2, wraplength=Z.px(360))
        self.lbl_etq.pack(side=tk.LEFT)
        self.b_etq = ttk.Button(l2, text="Usar así", command=lambda: self._usar(self._etq))
        self.b_etq.pack(side=tk.RIGHT)
        ttk.Label(self, style="Aviso.TLabel", wraplength=Z.px(520), justify=tk.LEFT, text=(
            "Si los valores miden cosas distintas (por ejemplo, 5% claro/oscuro y 0% verde), la ficha exige cada uno "
            "por separado: ahí conviene ponerles nombre, porque el promedio no es un límite de la ficha.")).pack(
            anchor=tk.W, padx=14, pady=(4, 0))
        ttk.Button(self, text="Cancelar", command=self.destroy).pack(anchor=tk.E, padx=14, pady=8)
        self.bind("<Escape>", lambda e: self.destroy())
        self._ver()
        self.update_idletasks()
        _centrar(self, parent, max(Z.px(560), self.winfo_reqwidth()), self.winfo_reqheight() + 10, escalar=False)

    def _fila(self, valor, etiqueta):
        r = len(self.filas) + 1
        vu, vv, ve = tk.BooleanVar(value=True), tk.StringVar(value=valor), tk.StringVar(value=etiqueta)
        ttk.Checkbutton(self.body, variable=vu, command=self._ver).grid(row=r, column=0)
        ttk.Entry(self.body, textvariable=vv, width=16).grid(row=r, column=1, padx=3, pady=2)
        ttk.Combobox(self.body, textvariable=ve, values=self.sugeridas, width=34).grid(row=r, column=2, padx=3, pady=2)
        for v in (vv, ve):
            v.trace_add("write", lambda *a: self._ver())
        self.filas.append((vu, vv, ve))
        if hasattr(self, "b_etq"):
            self.update_idletasks()
            self.geometry(f"{self.winfo_width()}x{self.winfo_reqheight() + 10}")

    def _ver(self):
        if not hasattr(self, "b_etq"):
            return
        usados = [(v.get(), e.get()) for u, v, e in self.filas if u.get() and v.get().strip()]
        self._prom, error = self.V.promediar([v for v, _ in usados], self.v_red.get())
        self.lbl_prom.configure(text=self._prom or error, style="Info.TLabel" if self._prom else "Aviso.TLabel")
        self.b_prom.state(["!disabled" if self._prom else "disabled"])
        self._etq = self.V.con_etiquetas(usados)
        self.lbl_etq.configure(text=self._etq or "—")
        self.b_etq.state(["!disabled" if self._etq else "disabled"])

    def _usar(self, texto):
        self.resultado = texto
        self.destroy()


class RevisorDialog(tk.Toplevel):
    """Revisa y edita los límites de la base de fichas. Nada cambia hasta que se aplica.

    codigo: abre mostrando todos los límites de esa ficha (desde Fichas → Ver / editar límites).
    """

    COLS = (("codigo", "Ficha", 80), ("producto", "Producto", 200), ("parametro", "Parámetro", 150),
            ("limite", "Límite actual", 220), ("sugerencia", "Sugerencia", 230), ("motivo", "Motivo", 250))

    def __init__(self, parent, store, codigo=None):
        super().__init__(parent)
        import coa3_revisor as V
        self.V, self.store = V, store
        self.title("Límites de las fichas")
        self.transient(parent)
        self.grab_set()
        self.cambios, self.deshacer, self.grupos, self._sel_previa, self._auto = 0, [], {}, set(), ""
        ttk.Label(self, wraplength=Z.px(1130), justify=tk.LEFT, text=(
            "1) Selecciona una o varias filas (Ctrl o Shift + clic).  2) Escribe el nuevo límite abajo, o usa la "
            "sugerencia o la calculadora.  3) Aplica: el cambio va a todo lo seleccionado. Con «Agrupar iguales», una fila "
            "reúne todas las fichas que dicen lo mismo.")).pack(anchor=tk.W, padx=12, pady=(10, 6))
        fb = ttk.Frame(self)
        fb.pack(fill=tk.X, padx=12)
        self.var_buscar = tk.StringVar(value=codigo or "")
        self.var_motivo = tk.StringVar(value="Todos")
        self.v_par, self.v_car = tk.StringVar(value="Todos"), tk.StringVar(value="Todas")
        e = _buscador(fb, self.var_buscar, self._llenar, 22)
        self.cb_par = _filtro(fb, "Parámetro:", self.v_par, ["Todos"], self._llenar, 24)
        _filtro(fb, "Carpeta:", self.v_car, _carpetas(store), self._llenar, 24)
        self.cb_motivo = _filtro(fb, "Motivo:", self.var_motivo, ["Todos"], self._llenar, 32)
        fc = ttk.Frame(self)
        fc.pack(fill=tk.X, padx=12, pady=(6, 0))
        self.v_grupo = tk.BooleanVar(value=not codigo)
        self.v_todos = tk.BooleanVar(value=bool(codigo))
        ttk.Checkbutton(fc, text="Agrupar iguales", variable=self.v_grupo, command=self._llenar).pack(side=tk.LEFT)
        ttk.Checkbutton(fc, text="Mostrar todos los límites, no solo los por revisar", variable=self.v_todos,
                        command=self._calcular).pack(side=tk.LEFT, padx=12)
        self.lbl_n = ttk.Label(fc, style="Nota.TLabel")
        self.lbl_n.pack(side=tk.RIGHT)
        # la parte de abajo se arma antes que la tabla para que nunca quede fuera de la ventana
        bb = ttk.Frame(self)
        bb.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=(2, 10))
        ttk.Button(bb, text="✔ Aplicar sugerencias", command=self._aplicar_sel).pack(side=tk.LEFT)
        ttk.Button(bb, text="Está bien así", command=self._ok).pack(side=tk.LEFT, padx=4)
        ttk.Button(bb, text="🔎 Buscar etiquetas en los PDF", command=self._buscar_pdf).pack(side=tk.LEFT)
        ttk.Button(bb, text="📄 Ver ficha (PDF)", command=self._ver_pdf).pack(side=tk.LEFT, padx=4)
        self.b_des = ttk.Button(bb, text="↩ Deshacer", command=self._deshacer)
        self.b_des.pack(side=tk.LEFT)
        self.b_des.state(["disabled"])
        ttk.Button(bb, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT)
        self.lbl_prog = ttk.Label(bb, style="Nota.TLabel")
        self.lbl_prog.pack(side=tk.RIGHT, padx=8)
        det = ttk.LabelFrame(self, text=" Selección ")
        det.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=4)
        self.lbl_det = ttk.Label(det, style="Nota.TLabel", wraplength=Z.px(1110), justify=tk.LEFT)
        self.lbl_det.pack(anchor=tk.W, padx=8, pady=(4, 2))
        fe = ttk.Frame(det)
        fe.pack(fill=tk.X, padx=8, pady=(0, 6))
        ttk.Label(fe, text="Nuevo límite:").pack(side=tk.LEFT)
        self.var_nuevo = tk.StringVar()
        self.b_apl = ttk.Button(fe, style="Accent.TButton", text="✔ Aplicar", command=self._aplicar)
        self.b_apl.pack(side=tk.RIGHT)
        ttk.Button(fe, text="🧮 Calculadora", command=self._calculadora).pack(side=tk.RIGHT, padx=4)
        self.e_nuevo = ttk.Entry(fe, textvariable=self.var_nuevo)
        self.e_nuevo.pack(side=tk.LEFT, padx=6, fill=tk.X, expand=True)
        self.e_nuevo.bind("<Return>", lambda e: self._aplicar())
        self.tree = _tabla(self, self.COLS, 14, "extended", ("producto", "limite", "sugerencia", "motivo"), padx=12, pady=6)
        self.tree.tag_configure("sin", foreground=Z.color("aviso"))
        T.hacer_ordenable(self.tree, self._llenar)
        self.tree.bind("<<TreeviewSelect>>", self._al_seleccionar)
        self._calcular()
        _centrar(self, parent, 1180, 680)
        _atajos_lista(self, e, self.tree, self._editar)

    # -------------------------------------------------------------- datos
    def _calcular(self):
        self.items = self.V.revisar_base(self.store, todos=self.v_todos.get())
        motivos = sorted({m.split(" (")[0].split(":")[0] for h in self.items for m in h["motivo"].split("; ") if m})
        self.cb_motivo.configure(values=["Todos"] + motivos)
        self.cb_par.configure(values=["Todos"] + sorted({h["parametro"] for h in self.items}, key=S.fold))
        self._llenar()

    def _visibles(self):
        q, mot, par, car = self.var_buscar.get(), self.var_motivo.get(), self.v_par.get(), self.v_car.get()
        for h in self.items:
            if mot != "Todos" and mot not in h["motivo"]:
                continue
            if par not in ("Todos", h["parametro"]):
                continue
            if car != "Todas" and _carpeta_ficha(self.store.fichas.get(h["codigo"], {})) != car:
                continue
            if T.calza(q, h["codigo"], h["producto"], h["parametro"], h["limite"], h["sugerencia"]):
                yield h

    def _llenar(self):
        self.tree.delete(*self.tree.get_children())
        self.grupos, n = {}, 0
        for h in self._visibles():
            n += 1
            clave = ("g\x1f" + "\x1f".join((h["parametro"], h["limite"], h["sugerencia"], h["motivo"]))
                     if self.v_grupo.get() else h["codigo"] + "\x1f" + h["parametro"])
            self.grupos.setdefault(clave, []).append(h)
        for clave, hs in self.grupos.items():
            h = hs[0]
            prods = list(dict.fromkeys(x["producto"] for x in hs))
            self.tree.insert("", tk.END, iid=clave, tags=() if h["sugerencia"] else ("sin",), values=(
                h["codigo"] if len(hs) == 1 else f"{len(hs)} fichas", ", ".join(prods)[:80], h["parametro"], h["limite"],
                "— escribir a mano —" if not h["sugerencia"] else
                "" if h["sugerencia"] == h["limite"] and not h["motivo"] else h["sugerencia"], h["motivo"]))
        T.reordenar(self.tree)
        que = "límites" if self.v_todos.get() else "límites por revisar"
        filas = f" en {len(self.grupos)} filas" if len(self.grupos) != n else ""
        self.lbl_n.configure(text=f"{n} de {len(self.items)} {que}{filas}")
        self._sel_previa = set()
        self._al_seleccionar()

    def _sel(self):
        return [h for iid in self.tree.selection() for h in self.grupos.get(iid, [])]

    def _al_seleccionar(self, _e=None):
        ids, sel = set(self.tree.selection()), self._sel()
        # lo escrito a mano se conserva al agregar o quitar filas; al pasar a otras filas, no
        escrito = self.var_nuevo.get() != self._auto
        if not (escrito and self._sel_previa & ids):
            textos = {h["sugerencia"] or h["limite"] for h in sel}
            self._auto = textos.pop() if len(textos) == 1 else ""
            self.var_nuevo.set(self._auto)
        self._sel_previa = ids
        self.b_apl.configure(text=f"✔ Aplicar a {len(sel)}" if len(sel) > 1 else "✔ Aplicar")
        self.b_apl.state(["!disabled" if sel else "disabled"])
        if len(sel) == 1:
            h = sel[0]
            t = (f"{h['codigo']} · {h['producto']} · {h['parametro']}" +
                 (f"\nMotivo: {h['motivo']}" if h["motivo"] else "") +
                 (f"\nEn la ficha: {h['detalle'][:300]}" if h.get("detalle") else ""))
        elif sel:
            cods = list(dict.fromkeys(h["codigo"] for h in sel))
            t = (f"{len(sel)} límites de {len(cods)} fichas: {', '.join(cods[:14])}{'…' if len(cods) > 14 else ''}\n"
                 + "Dicen: " + self._resumen(sel, 6, "   |   "))
        else:
            t = "Selecciona una o varias filas."
        self.lbl_det.configure(text=t)

    @staticmethod
    def _resumen(sel, maximo, union):
        cuenta = {}
        for h in sel:
            k = f"{h['parametro']}: {h['limite'][:60]}"
            cuenta[k] = cuenta.get(k, 0) + 1
        filas = [f"{k} ({n})" for k, n in sorted(cuenta.items(), key=lambda x: -x[1])]
        return union.join(filas[:maximo]) + (f"{union}… y {len(filas) - maximo} más" if len(filas) > maximo else "")

    # -------------------------------------------------------------- acciones
    def _editar(self):
        if not self.tree.selection() and self.tree.get_children():
            self.tree.selection_set(self.tree.get_children()[0])
            self._al_seleccionar()
        self.e_nuevo.focus_set()
        self.e_nuevo.select_range(0, tk.END)

    def _calculadora(self):
        sel = self._sel()
        if not sel:
            messagebox.showinfo("Calculadora", "Selecciona primero la fila.", parent=self)
            return
        dlg = ValoresDialog(self, sel[0]["parametro"], sel[0]["limite"])
        self.wait_window(dlg)
        self.grab_set()
        if dlg.resultado:
            self.var_nuevo.set(dlg.resultado)
            self.e_nuevo.focus_set()

    def _guardar(self, pares):
        """pares: [(hallazgo, nuevo límite)]"""
        previo = [(h["codigo"], h["parametro"], h["limite"], h.get("revisar", "")) for h, _ in pares]
        aviso = self.V.aplicar(self.store, [(h["codigo"], h["parametro"], n) for h, n in pares])
        nuevos = [{"codigo": h["codigo"], "parametro": h["parametro"], "limite": n} for h, n in pares]
        self.V.marcar_ok(nuevos)                      # lo aplicado queda aprobado: no vuelve a salir como dudoso
        self.deshacer.append((previo, nuevos))
        self._despues(len(pares), aviso)

    def _despues(self, n, aviso):
        if aviso:
            messagebox.showwarning("Base de fichas", aviso, parent=self)
        self.cambios += n
        self.b_des.state(["!disabled" if self.deshacer else "disabled"])
        sug = {(h["codigo"], h["parametro"], h["limite"]): (h["sugerencia"], h["motivo"]) for h in self.items}
        self.items = self.V.revisar_base(self.store, todos=self.v_todos.get())
        for h in self.items:                          # conserva las sugerencias ya sacadas de los PDF
            s = sug.get((h["codigo"], h["parametro"], h["limite"]))
            if s and s[0] and not h["sugerencia"]:
                h["sugerencia"], h["motivo"] = s
        self._llenar()
        self.lbl_prog.configure(text=f"{self.cambios} corrección(es) guardadas en la base")

    def _aplicar(self):
        sel, nuevo = self._sel(), self.var_nuevo.get().strip()
        if not sel or not nuevo:
            messagebox.showinfo("Límites", "Selecciona las filas y escribe el nuevo límite.", parent=self)
            return
        if all(h["limite"] == nuevo for h in sel):
            messagebox.showinfo("Límites", "Eso es lo mismo que ya dice. Cambia el texto, o usa «Está bien así» para que "
                                           "no vuelva a aparecer.", parent=self)
            return
        distintos = {(h["parametro"], h["limite"]) for h in sel}
        if len(sel) > 1:
            if not messagebox.askyesno(
                    "Aplicar", f"Se escribirá:\n\n{nuevo}\n\nen {len(sel)} límites que hoy dicen:\n"
                    f"{self._resumen(sel, 8, chr(10))}\n\nProductos: "
                    f"{', '.join(list(dict.fromkeys(h['producto'] for h in sel))[:8])}\n\n¿Aplicar?", parent=self,
                    icon="warning" if len(distintos) > 1 else "question"):
                return
        elif not self.v_grupo.get():
            h, ids = sel[0], {id(sel[0])}
            iguales = [x for x in self.V.revisar_base(self.store, todos=True)
                       if (x["parametro"], x["limite"]) == (h["parametro"], h["limite"])
                       and x["codigo"] != h["codigo"] and id(x) not in ids]
            if self.V.partir(h["limite"])[1:] and iguales:
                resp = messagebox.askyesnocancel(
                    "Aplicar", f"Hay {len(iguales)} ficha(s) más donde '{h['parametro']}' dice lo mismo:\n{h['limite']}\n\n"
                    f"¿Aplico el cambio también a esas?", parent=self)
                if resp is None:
                    return
                if resp:
                    sel = sel + iguales
        self._guardar([(h, nuevo) for h in sel])

    def _aplicar_sel(self):
        sel = [h for h in self._sel() if h["sugerencia"] and h["motivo"]]
        if not sel:
            messagebox.showinfo("Límites", "Selecciona filas que tengan sugerencia. Las naranjas no tienen: escribe el "
                                           "límite abajo, o usa la calculadora.", parent=self)
            return
        self._guardar([(h, h["sugerencia"]) for h in sel])

    def _deshacer(self):
        if not self.deshacer:
            return
        previo, nuevos = self.deshacer.pop()
        aviso = self.V.aplicar(self.store, previo)
        self.V.desmarcar_ok(nuevos)
        self._despues(-len(previo), aviso)

    def _ok(self):
        sel = self._sel()
        if sel:
            self.V.marcar_ok(sel)
            self._despues(0, "")

    def _ver_pdf(self):
        sel = self._sel()
        if sel:
            _abrir_ficha_pdf(self, self.store, sel[0]["codigo"])

    def _buscar_pdf(self):
        pend = [h for h in (self._sel() or list(self._visibles()))
                if not h["sugerencia"] and "sin etiqueta" in h["motivo"]]
        if not pend:
            messagebox.showinfo("Límites", "No hay filas 'sin etiqueta' y sin sugerencia en la selección.", parent=self)
            return
        estado = {"n": 0, "ok": 0, "fin": False}

        def trabajo():
            for h in pend:
                sug = self.V.etiquetas_desde_pdf(self.store, h["codigo"], h["parametro"], h["limite"])
                if sug:
                    h["sugerencia"] = sug
                    h["motivo"] = h["motivo"].replace("escribe a qué corresponde cada uno",
                                                      "etiquetas tomadas del PDF de la ficha")
                    estado["ok"] += 1
                estado["n"] += 1
            estado["fin"] = True

        def mirar():
            if not self.winfo_exists():
                return
            if not estado["fin"]:
                self.lbl_prog.configure(text=f"Leyendo fichas… {estado['n']}/{len(pend)}")
                self.after(200, mirar)
                return
            self._llenar()
            self.lbl_prog.configure(text=f"Etiquetas encontradas en {estado['ok']} de {len(pend)} fichas.")
        threading.Thread(target=trabajo, daemon=True).start()
        mirar()


class FichasDialog(tk.Toplevel):
    def __init__(self, parent, store):
        super().__init__(parent)
        self.title("Fichas técnicas")
        self.transient(parent)
        self.grab_set()
        self.store = store
        self._cancelar = False
        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=12, pady=(10, 4))
        self.lbl = ttk.Label(top, text="")
        self.lbl.pack(side=tk.LEFT)
        bar = ttk.Frame(self)
        bar.pack(fill=tk.X, padx=12, pady=2)
        ttk.Button(bar, text="📗 Abrir Excel de fichas", command=self._abrir_excel).pack(side=tk.LEFT)
        ttk.Button(bar, text="🔄 Recargar Excel", command=self._recargar).pack(side=tk.LEFT, padx=4)
        ttk.Button(bar, text="➕ Agregar fichas nuevas desde carpeta", command=self._actualizar).pack(side=tk.LEFT)
        ttk.Button(bar, text="Importar plantillas…", command=self._plantillas).pack(side=tk.LEFT, padx=4)
        ttk.Button(bar, text="🧠 Revisar límites…", command=self._revisar).pack(side=tk.LEFT)
        ttk.Label(self, text="La base maestra es COA3\\Base_Fichas.xlsx: puedes corregirla a mano (guárdala y ciérrala "
                             "antes de generar). Al agregar fichas nuevas solo se leen los PDF cuyo código no está en "
                             "el Excel.", style="Nota.TLabel", wraplength=Z.px(860)).pack(anchor=tk.W, padx=12)
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)
        f1, f2 = ttk.Frame(nb), ttk.Frame(nb)
        nb.add(f1, text="  Fichas  ")
        nb.add(f2, text="  Productos asignados  ")
        sf = ttk.Frame(f1)
        sf.pack(fill=tk.X, pady=4)
        self.q, self.v_car, self.v_tipo = tk.StringVar(), tk.StringVar(value="Todas"), tk.StringVar(value="Todos")
        self.v_pend = tk.BooleanVar()
        e = _buscador(sf, self.q, self._llenar, 26)
        self.cb_car = _filtro(sf, "Carpeta:", self.v_car, _carpetas(store), self._llenar, 26)
        _filtro(sf, "Tipo:", self.v_tipo, ["Todos", "Orgánico", "Convencional"], self._llenar, 13)
        ttk.Checkbutton(sf, text="Por revisar", variable=self.v_pend, command=self._llenar).pack(
            side=tk.LEFT, padx=10)
        self.tv = _tabla(f1, (("c", "Código", 80), ("p", "Producto", 300), ("m", "Carpeta", 210), ("o", "Org.", 55),
                              ("r", "Revisión", 115), ("d", "Defectos", 75), ("mi", "Micro", 60),
                              ("x", "Por revisar", 85)), 16, "browse", ("p", "m"))
        T.hacer_ordenable(self.tv, self._llenar, "fichas")
        bf = ttk.Frame(f1)
        bf.pack(fill=tk.X, pady=4)
        ttk.Button(bf, text="✏ Ver / editar límites", command=self._editar).pack(side=tk.LEFT)
        ttk.Button(bf, text="📄 Ver ficha (PDF)", command=lambda: self.tv.selection() and _abrir_ficha_pdf(
            self, self.store, self.tv.selection()[0])).pack(side=tk.LEFT, padx=4)
        self.lbl_n = ttk.Label(bf, style="Nota.TLabel")
        self.lbl_n.pack(side=tk.RIGHT)
        sm = ttk.Frame(f2)
        sm.pack(fill=tk.X, pady=4)
        self.qm = tk.StringVar()
        _buscador(sm, self.qm, self._llenar)
        self.tm = _tabla(f2, (("p", "Producto del PL", 520), ("f", "Ficha", 320)), 16, "extended")
        T.hacer_ordenable(self.tm, self._llenar, "asignados")
        ttk.Button(f2, text="Quitar asignación (se volverá a preguntar)", command=self._quitar).pack(anchor=tk.W, pady=4)
        self.prog = ttk.Progressbar(self, mode="determinate")
        self.prog.pack(fill=tk.X, padx=12)
        ttk.Button(self, text="Cerrar", command=self._cerrar).pack(anchor=tk.E, padx=12, pady=8)
        self.protocol("WM_DELETE_WINDOW", self._cerrar)
        self._llenar()
        _centrar(self, parent, 1060, 640)
        _atajos_lista(self, e, self.tv, self._editar)
        self.bind("<Escape>", lambda e: self._cerrar())

    def _revisar(self):
        self.wait_window(RevisorDialog(self, self.store))
        self._llenar()

    def _editar(self):
        sel = self.tv.selection() or self.tv.get_children()[:1]
        if sel:
            self.wait_window(RevisorDialog(self, self.store, codigo=sel[0]))
            self._llenar()

    def _llenar(self):
        import coa3_revisor as V
        pend = {}
        for h in V.revisar_base(self.store):
            pend[h["codigo"]] = pend.get(h["codigo"], 0) + 1
        self.cb_car.configure(values=_carpetas(self.store))
        sel, selm = self.tv.selection(), self.tm.selection()
        self.lbl.configure(text=f"{len(self.store.fichas)} fichas · actualizado {self.store.actualizado or '—'}")
        self.tv.delete(*self.tv.get_children())
        for f in sorted(self.store.fichas.values(), key=lambda x: x["codigo"]):
            if self.v_pend.get() and f["codigo"] not in pend:
                continue
            if not _calza_filtros(f, self.q.get(), self.v_car.get(), self.v_tipo.get()):
                continue
            self.tv.insert("", tk.END, iid=f["codigo"], values=(
                f["codigo"], f.get("producto", ""), _carpeta_ficha(f), "Sí" if f.get("organico") else "",
                f.get("revision", ""), len(f.get("defectos", [])), len(f.get("micro", [])),
                pend.get(f["codigo"], "")))
        T.reordenar(self.tv)
        self.lbl_n.configure(text=f"{len(self.tv.get_children())} de {len(self.store.fichas)} fichas")
        self.tm.delete(*self.tm.get_children())
        for prod, cod in sorted(self.store.mapeo.items()):
            f = self.store.fichas.get(cod, {})
            if T.calza(self.qm.get(), prod, cod, f.get("producto", "")):
                self.tm.insert("", tk.END, iid=prod, values=(prod, f"{cod} · {f.get('producto', '')}"))
        T.reordenar(self.tm)
        for tv, previa in ((self.tv, sel), (self.tm, selm)):
            vivos = [i for i in previa if tv.exists(i)]
            if vivos:
                tv.selection_set(vivos)
                tv.see(vivos[0])

    def _quitar(self):
        for iid in self.tm.selection():
            self.store.quitar(iid)
        self._llenar()

    def _actualizar(self):
        carpeta = self.store.ajustes.get("carpeta_fichas", "")
        if not carpeta or not os.path.isdir(carpeta):
            carpeta = filedialog.askdirectory(parent=self, title="Carpeta de fichas técnicas (COAS SPECS)")
            if not carpeta:
                return
            self.store.ajustes["carpeta_fichas"] = carpeta
            self.store.guardar_ajustes()
        self._estado = {"i": 0, "n": 1, "nombre": "", "fin": None}

        def prog(i, n, nombre):
            self._estado.update(i=i, n=n, nombre=nombre)

        def trabajo():
            try:
                self._estado["fin"] = ("ok", self.store.actualizar_desde_carpeta(carpeta, prog, lambda: self._cancelar))
            except Exception as e:
                self._estado["fin"] = ("error", str(e))
        threading.Thread(target=trabajo, daemon=True).start()
        self._poll()

    def _poll(self):
        e = self._estado
        self.prog.configure(maximum=max(1, e["n"]), value=e["i"])
        self.lbl.configure(text=f"Leyendo {e['i']}/{e['n']}: {e['nombre'][:60]}")
        if e["fin"] is None:
            self.after(300, self._poll)
            return
        tipo, val = e["fin"]
        if tipo == "ok":
            msg = (f"{len(val)} ficha(s) nueva(s): {', '.join(val[:15])}{'…' if len(val) > 15 else ''}"
                   if val else "No hay fichas nuevas en la carpeta.")
            aviso = getattr(self.store, "ultimo_aviso", "")
            messagebox.showinfo("Fichas", msg + (f"\n\n{aviso}" if aviso else ""), parent=self)
        else:
            messagebox.showerror("Fichas", f"Error: {val}", parent=self)
        self._llenar()

    def _abrir_excel(self):
        if not os.path.exists(S.F_EXCEL):
            aviso = self.store.guardar_db()
            if aviso:
                messagebox.showwarning("Excel", aviso, parent=self)
                return
        try:
            os.startfile(S.F_EXCEL)  # type: ignore[attr-defined]
        except Exception as e:
            messagebox.showinfo("Excel", f"Archivo: {S.F_EXCEL}\n({e})", parent=self)

    def _recargar(self):
        self.store.recargar()
        if self.store.aviso_excel:
            messagebox.showwarning("Excel", self.store.aviso_excel, parent=self)
        self._llenar()

    def _plantillas(self):
        carpeta = filedialog.askdirectory(parent=self, title="Carpeta Templates (plantillas antiguas)",
                                          initialdir=config.get("template_folder") or "")
        if not carpeta:
            return
        try:
            self.store.plantillas = S.plantillas_desde_carpeta(carpeta)
            self.store.guardar_db()
            messagebox.showinfo("Plantillas", f"{len(self.store.plantillas)} plantillas importadas como respaldo.",
                                parent=self)
        except Exception as e:
            messagebox.showerror("Plantillas", str(e), parent=self)

    def _cerrar(self):
        self._cancelar = True
        self.destroy()
