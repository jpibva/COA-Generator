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

import coa3_doc as D
import coa3_registro as R
import coa3_specs as S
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


def _centrar(win, parent, w, h):
    win.update_idletasks()
    try:
        x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
    except tk.TclError:
        x = y = 50
    win.geometry(f"{w}x{h}+{max(0, x)}+{max(0, y)}")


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
        self._cargando = False
        self._job_guardar = None
        instalar_copiar_pegar(root)
        self._build()
        for v in list(self.vars_emb.values()) + [self.var_fecha]:
            v.trace_add("write", lambda *a: self._autoguardar())

    # ------------------------------------------------------------ UI
    def _build(self):
        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=12, pady=(10, 4))
        ttk.Button(top, text="📄 Cargar PL…", command=self.cargar_pl).pack(side=tk.LEFT)
        ttk.Button(top, text="✍ COA manual (sin PL)", command=self.nuevo_manual).pack(side=tk.LEFT, padx=4)
        self.lbl_pl = ttk.Label(top, text="Sin PL cargado", foreground="gray")
        self.lbl_pl.pack(side=tk.LEFT, padx=8)
        ttk.Button(top, text="⚙ Ajustes", command=self.abrir_ajustes).pack(side=tk.RIGHT)
        ttk.Button(top, text="📒 Registro", command=self.abrir_registro).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="📂 Borradores", command=self.abrir_borradores).pack(side=tk.RIGHT)
        ttk.Button(top, text="📐 Reglas", command=self.abrir_reglas).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="📚 Fichas", command=self.abrir_fichas).pack(side=tk.RIGHT)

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
        self.tree = ttk.Treeview(cuerpo, columns=cols, show="headings", height=8, selectmode="browse")
        for c, t, w in (("producto", "Producto", 250), ("lotes", "Lotes", 45), ("cajas", "Cajas", 60),
                        ("ficha", "Ficha técnica", 170), ("formato", "Formato micro", 110),
                        ("calidad", "Calidad", 55), ("micro", "Micro", 50)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, minwidth=40, stretch=c in ("producto", "ficha"),
                             anchor=tk.W if c in ("producto", "ficha", "formato") else tk.CENTER)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(6, 0), pady=6)
        sb = ttk.Scrollbar(cuerpo, orient=tk.VERTICAL, command=self.tree.yview)
        sb.pack(side=tk.LEFT, fill=tk.Y, pady=6)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.bind("<Double-1>", self._doble_clic)

        bot = ttk.Frame(self)
        bot.pack(fill=tk.X, padx=12, pady=(4, 12))
        self.var_pdf = tk.BooleanVar(value=self.store.ajustes.get("formato_pdf", True))
        self.var_docx = tk.BooleanVar(value=self.store.ajustes.get("formato_word", True))
        ttk.Checkbutton(bot, text="PDF", variable=self.var_pdf).pack(side=tk.LEFT)
        ttk.Checkbutton(bot, text="Word (.docx)", variable=self.var_docx).pack(side=tk.LEFT, padx=8)
        self.lbl_estado = ttk.Label(bot, text="", foreground="gray")
        self.lbl_estado.pack(side=tk.LEFT, padx=12)
        ttk.Button(bot, text="✅ Generar COA(s)…", command=self.generar).pack(side=tk.RIGHT)
        if getattr(self.store, "aviso_excel", ""):
            self.lbl_estado.configure(text=self.store.aviso_excel, foreground="#B45309")
        if not self.store.fichas:
            self.lbl_estado.configure(
                text="No hay fichas cargadas: usa 📚 Fichas → Agregar fichas desde carpeta.", foreground="#B45309")
        elif not self.lbl_estado.cget("text"):
            try:
                import coa3_revisor as V
                n = len(V.revisar_base(self.store))
                if n:
                    self.lbl_estado.configure(text=f"🧠 {n} límites de fichas para revisar: 📚 Fichas → Revisar límites.",
                                              foreground="#16324F")
            except Exception:
                pass

    # ------------------------------------------------------------ PL / manual
    def cargar_pl(self):
        ini = config.get("pdf_folder") or os.path.expanduser("~")
        path = filedialog.askopenfilename(parent=self, title="Packing list (PDF)", initialdir=ini,
                                          filetypes=[("PDF", "*.pdf")])
        if path:
            self.cargar_pl_ruta(path)

    def _limpiar(self):
        self.productos, self.lotes, self.formatos = [], {}, {}
        self.calidad, self.micro, self.extras = {}, {}, []
        self.opciones, self.sin_ficha = {}, set()
        self._emitido = ""
        self._extras_btn()

    def cargar_pl_ruta(self, path):
        try:
            data = extract_data_from_pdf(path)
        except Exception as e:
            messagebox.showerror("PL", f"No se pudo leer el PL:\n{e}", parent=self)
            return
        if not data.get("products"):
            messagebox.showwarning("PL", "No encontré lotes en este PL.", parent=self)
            return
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
        self.lbl_pl.configure(text=os.path.basename(path), foreground="black")
        self._refrescar()
        if self.tree.get_children():
            self.tree.selection_set(self.tree.get_children()[0])
        n_lotes = sum(len(v) for v in self.lotes.values())
        cajas = sum(l["cajas"] for v in self.lotes.values() for l in v)
        resumen = f"PL leído: {len(self.productos)} producto(s), {n_lotes} lote(s), {_miles_es(cajas)} cajas."
        total_pl = info.get("total_cajas_pl")
        try:
            total_pl = float(total_pl) if total_pl not in (None, "") else None
        except ValueError:
            total_pl = None
        if total_pl is not None and abs(total_pl - cajas) > 0.5:
            messagebox.showwarning(
                "Revisar PL", f"El PL dice {_miles_es(total_pl)} cajas en total, pero leí {_miles_es(cajas)}.\n\n"
                "Puede que falte un lote o un producto. Revisa con 🗂 Lotes… antes de generar.", parent=self)
            self.lbl_estado.configure(text=resumen + f" ⚠ El PL dice {_miles_es(total_pl)}.", foreground="#B45309")
        else:
            self.lbl_estado.configure(text=resumen + (" ✔ Cuadra con el total del PL." if total_pl else ""),
                                      foreground="#15803D" if total_pl else "gray")
        prev = R.leer_borrador(R.clave_borrador(self.vars_emb["embarque"].get(), self.productos))
        if prev and messagebox.askyesno(
                "Borrador", f"Hay trabajo guardado de este embarque ({prev.get('guardado', '')}"
                + (f", ya emitido el {prev['emitido']}" if prev.get("emitido") else "") +
                ").\n\n¿Recuperar calidad, microbiología, opciones y cambios en lotes?", parent=self):
            self._cargar_estado(prev, solo_trabajo=True)
        faltan = [p for p in self.productos if not self.store.ficha_de(p)]
        if faltan:
            self.lbl_estado.configure(text=self.lbl_estado.cget("text") +
                                      f"  {len(faltan)} sin ficha: doble clic en su ficha para elegirla.",
                                      foreground="#B45309")
            if len(self.productos) == 1:
                self.tree.selection_set(self.tree.get_children()[0])
                self.after(150, self.elegir_ficha)

    def nuevo_manual(self):
        if self.productos and not messagebox.askyesno(
                "COA manual", "Se borrarán los datos cargados en esta pestaña. ¿Continuar?", parent=self):
            return
        self._limpiar()
        self.pl_path = ""
        for v in self.vars_emb.values():
            v.set("")
        self.lbl_pl.configure(text="Modo manual: escribe los datos y agrega el producto", foreground="#16324F")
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
        sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        for i, p in enumerate(self.productos):
            f = self.store.ficha_de(p)
            cajas = sum(l["cajas"] for l in self.lotes.get(p, []))
            cal = "✔" if self.calidad.get(p) else "—"
            mic = self._avance_micro(p)
            fic = (f"{f['codigo']} · {f.get('producto', '')[:30]}" if f else
                   "Sin ficha (manual)" if p in self.sin_ficha else "⚠ elegir ficha")
            self.tree.insert("", tk.END, iid=str(i), values=(p, len(self.lotes.get(p, [])), _miles_es(cajas), fic,
                                                            self.formatos.get(p, ""), cal, mic))
        if sel and self.tree.exists(sel[0]):
            self.tree.selection_set(sel)
        self._autoguardar()

    def _avance_micro(self, p):
        """'✔' si todos los lotes tienen micro, '2/4' si faltan, '—' si no hay nada."""
        lotes = [str(l["lote"]) for l in self.lotes.get(p, [])]
        hechos = sum(1 for l in lotes if any(str(v).strip() for v in (self.micro.get(p) or {}).get(l, {}).values()))
        if not hechos:
            return "—"
        return "✔" if hechos >= len(lotes) else f"{hechos}/{len(lotes)}"

    def _doble_clic(self, event):
        """Doble clic sobre una celda abre lo de esa columna (lotes, ficha, formato, calidad o micro)."""
        fila = self.tree.identify_row(event.y)
        if not fila:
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
                "sin_ficha": sorted(self.sin_ficha), "emitido": getattr(self, "_emitido", "")}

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
            if solo_trabajo:
                self._mezclar_lotes(d.get("lotes", {}))
            else:
                self.lotes.update({p: l for p, l in d.get("lotes", {}).items() if p in self.productos})
            self.calidad = {p: c for p, c in d.get("calidad", {}).items() if p in self.productos}
            self.micro = {p: m for p, m in d.get("micro", {}).items() if p in self.productos}
            self.opciones = {p: o for p, o in d.get("opciones", {}).items() if p in self.productos}
            self.extras = [tuple(x) for x in d.get("extras", [])]
            self.sin_ficha = set(d.get("sin_ficha", [])) & set(self.productos)
            self._emitido = d.get("emitido", "")
            self._extras_btn()
        finally:
            self._cargando = False
        self._refrescar()

    def _mezclar_lotes(self, lotes_borrador):
        """Al recuperar un borrador sobre un PL recién leído, los lotes del PL mandan.
        Del borrador se toman los cambios hechos a mano solo si tiene exactamente los mismos lotes;
        si el PL trae lotes que el borrador no tenía (por ejemplo, un borrador guardado con una
        lectura incompleta), se usan los del PL y se avisa."""
        distintos = []
        for p, previos in lotes_borrador.items():
            if p not in self.productos or not previos:
                continue
            actuales = self.lotes.get(p) or []
            if not actuales:
                self.lotes[p] = previos
                continue
            if sorted(str(l["lote"]) for l in previos) == sorted(str(l["lote"]) for l in actuales):
                self.lotes[p] = previos
            else:
                distintos.append(p)
        if distintos:
            messagebox.showinfo(
                "Borrador", "El PL trae lotes distintos a los del borrador en:\n• " + "\n• ".join(distintos) +
                "\n\nSe usaron los lotes del PL. Calidad, micro y opciones sí se recuperaron.", parent=self)

    def abrir_borradores(self):
        dlg = BorradoresDialog(self)
        self.wait_window(dlg)
        if dlg.clave:
            d = R.leer_borrador(dlg.clave)
            if d:
                self._limpiar()
                self._cargar_estado(d)
                self.lbl_pl.configure(text=f"Borrador: {d.get('info', {}).get('embarque') or dlg.clave}",
                                      foreground="#16324F")

    def abrir_registro(self):
        if not os.path.exists(R.F_REGISTRO):
            messagebox.showinfo("Registro", "Aún no se ha emitido ningún COA con este generador.", parent=self)
            return
        try:
            os.startfile(R.F_REGISTRO)  # type: ignore[attr-defined]
        except Exception as e:
            messagebox.showinfo("Registro", f"Archivo: {R.F_REGISTRO}\n({e})", parent=self)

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
            self.store.asignar(p, dlg.codigo)
            self.sin_ficha.discard(p)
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
        ttk.Label(win, text=p, font=("Helvetica", 9, "bold")).pack(padx=12, pady=(10, 4))
        v = tk.StringVar(value=self.formatos.get(p, ""))
        cb = ttk.Combobox(win, textvariable=v, values=list(config.get("micro_formats", {}).keys()),
                          state="readonly", width=40)
        cb.pack(padx=12, pady=4)

        def ok():
            self.formatos[p] = v.get()
            self.micro.pop(p, None)
            win.destroy()
            self._refrescar()
        ttk.Button(win, text="Aceptar", command=ok).pack(pady=10)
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
                                      existing_results=self.micro)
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

    # ------------------------------------------------------------ generar
    def generar(self):
        if not self.productos:
            messagebox.showinfo("Generar", "Carga un PL o crea un COA manual primero.", parent=self)
            return
        if not (self.var_pdf.get() or self.var_docx.get()):
            messagebox.showinfo("Generar", "Marca PDF, Word o ambos.", parent=self)
            return
        sin_ficha = [p for p in self.productos if not self.store.ficha_de(p) and p not in self.sin_ficha]
        if sin_ficha:
            messagebox.showwarning("Generar", "Falta elegir la ficha de:\n• " + "\n• ".join(sin_ficha), parent=self)
            return
        sin_lotes = [p for p in self.productos if not self.lotes.get(p)]
        if sin_lotes:
            messagebox.showwarning("Generar", "Falta ingresar los lotes de:\n• " + "\n• ".join(sin_lotes),
                                   parent=self)
            return
        avisos = []
        for p in self.productos:
            if not self.calidad.get(p):
                avisos.append(f"{p[:45]}: sin resultados de calidad")
            fmt = config["micro_formats"].get(self.formatos.get(p, ""), {})
            for l in self.lotes[p]:
                r = self.micro.get(p, {}).get(l["lote"], {})
                faltan = [x["nombre"] for x in fmt.get("parametros", []) if x.get("ingresar") and not any(
                    str(v).strip() for k, v in r.items() if k == x["clave"] or k.startswith(x["clave"] + "_n"))]
                if faltan:
                    avisos.append(f"{p[:30]} lote {l['lote']}: falta {', '.join(faltan)}")
                    break
        if avisos and not messagebox.askyesno(
                "Revisar", "Hay datos incompletos:\n\n" + "\n".join(avisos[:12]) + "\n\n¿Generar de todos modos?",
                parent=self):
            return
        info = {k: v.get().strip() for k, v in self.vars_emb.items()}
        try:
            destino = self._carpeta_destino(info)
        except OSError as e:
            messagebox.showerror("Carpeta", f"No se pudo crear la carpeta:\n{e}", parent=self)
            return
        if not destino:
            return
        try:
            fecha = datetime.strptime(self.var_fecha.get().strip(), "%d-%m-%Y")
        except ValueError:
            fecha = datetime.now()
        hechos, errores, registros = [], [], []
        emb_corto = info["embarque"].replace("E-", "E") or fecha.strftime("M%y%m%d")
        nombres = {p: _limpio(" ".join(x for x in ("COA", info["embarque"], p) if x)) for p in self.productos}
        revs = {p: R.siguiente_revision(destino, nombres[p]) for p in self.productos}
        if any(r > 1 for r in revs.values()):
            resp = messagebox.askyesnocancel(
                "Reemisión", "Ya existe un COA de este embarque en la carpeta.\n\n"
                "Sí = emitir una revisión nueva (Rev02, Rev03…) que indica a cuál reemplaza.\n"
                "No = sobrescribir el archivo anterior.\nCancelar = no generar.", parent=self)
            if resp is None:
                return
            if resp is False:
                revs = {p: max(1, r - 1) for p, r in revs.items()}
        for i, p in enumerate(self.productos, 1):
            try:
                ficha = self.store.ficha_de(p)
                fmt_nombre = self.formatos.get(p, "")
                fmt = config["micro_formats"].get(fmt_nombre, {"tipo": "simple", "parametros": []})
                cal = self.calidad.get(p) or {"filas": [], "brix": {}, "ph": {}}
                m = D.construir_modelo(
                    store=self.store, info=info, producto=p, lotes=self.lotes[p], ficha=ficha,
                    formato_nombre=fmt_nombre, formato=fmt, micro_resultados=self.micro.get(p, {}),
                    calidad=cal["filas"], brix=cal["brix"], ph=cal["ph"],
                    coa_no=f"COA-{emb_corto}-{i:02d}" + (f"-R{revs[p]:02d}" if revs[p] > 1 else ""),
                    fecha_emision=fecha, extras=self.extras,
                    nota_mix=cal.get("nota_mix", False))
                aplicar_opciones(m, self.opciones.get(p))
                if revs[p] > 1:
                    base_no = f"COA-{emb_corto}-{i:02d}"
                    m["reemplaza"] = base_no + (f"-R{revs[p] - 1:02d}" if revs[p] > 2 else "")
                nombre = nombres[p] + (f" Rev{revs[p]:02d}" if revs[p] > 1 else "")
                if self.var_pdf.get():
                    hechos.append(D.generar_pdf(m, os.path.join(destino, nombre + ".pdf")))
                if self.var_docx.get():
                    hechos.append(D.generar_docx(m, os.path.join(destino, nombre + ".docx")))
                registros.append({
                    "Fecha emisión": fecha.strftime("%d-%m-%Y") + datetime.now().strftime(" %H:%M"),
                    "N° COA": m["coa_no"], "Revisión": f"{revs[p]:02d}", "Reemplaza a": m.get("reemplaza", ""),
                    "Cliente": info.get("cliente", ""), "Embarque": info.get("embarque", ""), "PO": info.get("po", ""),
                    "Producto": p, "Ficha": m.get("ficha", "") or "Sin ficha",
                    "Lotes": ", ".join(l["lote"] for l in self.lotes[p]), "N° lotes": len(self.lotes[p]),
                    "Cajas": D._miles(m["cajas"]), "Kg netos": D._miles(m["neto"]),
                    "Archivo": os.path.join(destino, nombre), "Emitido por": R.usuario(),
                    "Origen": "PL" if self.pl_path else "Manual"})
                for l in self.lotes[p]:
                    vals = self.micro.get(p, {}).get(l["lote"], {})
                    if any(str(v).strip() for v in vals.values()):
                        try:
                            save_micro_history_record(canonical_client(info["cliente"]), p, l["lote"], vals,
                                                      config, fmt_nombre)
                        except Exception:
                            pass
            except PermissionError:
                errores.append(f"{p[:40]}: el archivo está abierto en otro programa")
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
            self.lbl_estado.configure(text=f"✔ {len(hechos)} archivo(s) en {destino}", foreground="green")
            if messagebox.askyesno("Listo", f"Se generaron {len(hechos)} archivo(s) en:\n{destino}\n\n"
                                            "¿Abrir la carpeta?", parent=self):
                try:
                    os.startfile(destino)  # type: ignore[attr-defined]
                except Exception:
                    pass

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


def aplicar_opciones(m, op):
    """Aplica al modelo lo elegido en 'Opciones COA' (pesticidas, organoléptico, specs micro)."""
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
    ttk.Button(bb, text="Aceptar", command=ok).pack(side=tk.RIGHT)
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
            vals = w.item(item, "values")
            root.clipboard_clear()
            root.clipboard_append("\t".join(str(v) for v in vals))
    tmenu.add_command(label="Copiar fila", command=copiar_fila)

    def tpopup(e):
        item = e.widget.identify_row(e.y)
        if item:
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
        ttk.Label(self, text=producto, font=("Helvetica", 10, "bold")).pack(anchor=tk.W, padx=12, pady=(10, 0))
        ttk.Label(self, text="Fechas en formato dd-mm-aaaa. Si el vencimiento queda vacío se calcula como producción + vida útil. "
                             "Puedes copiar filas desde Excel (Lote, Producción, Vencimiento, Cajas, Kg) "
                             "y usar 'Pegar desde Excel'.", foreground="gray", wraplength=640).pack(anchor=tk.W, padx=12)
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
            ttk.Label(self.sf, text=t, font=("Helvetica", 8, "bold")).grid(row=0, column=i, padx=3, sticky=tk.W)
        self.filas = []
        for l in lotes:
            self._fila(l["lote"], D._fmt_fecha(l["produccion"]), D._fmt_fecha(l["vencimiento"]),
                       D._miles(l["cajas"]).replace(",", ""), D._miles(l["neto"]).replace(",", "") if l["neto"] else "")
        if not lotes:
            self._fila()
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="+ Lote", command=self._fila).pack(side=tk.LEFT)
        ttk.Button(bb, text="📋 Pegar desde Excel", command=self._pegar).pack(side=tk.LEFT, padx=6)
        ttk.Button(bb, text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 700, 520)

    def _fila(self, *vals):
        r = len(self.filas) + 1
        vs = []
        for i, (_, _, w) in enumerate(self.COLS):
            v = tk.StringVar(value=vals[i] if i < len(vals) else "")
            ttk.Entry(self.sf, textvariable=v, width=w).grid(row=r, column=i, padx=3, pady=1, sticky=tk.W)
            vs.append(v)
        b = ttk.Button(self.sf, text="✕", width=2)
        b.grid(row=r, column=len(self.COLS), padx=2)
        b.configure(command=lambda vs=vs: [v.set("") for v in vs])
        self.filas.append(vs)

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
    """Trabajo guardado automáticamente: se puede retomar o borrar."""

    def __init__(self, parent):
        super().__init__(parent)
        self.title("Borradores")
        self.transient(parent)
        self.grab_set()
        self.clave = None
        ttk.Label(self, text="El programa guarda solo cada COA en preparación. Elige uno para retomarlo.",
                  foreground="gray").pack(anchor=tk.W, padx=12, pady=(10, 4))
        self.tv = ttk.Treeview(self, columns=("g", "c", "e", "p", "x"), show="headings", height=14)
        for c, t, w in (("g", "Guardado", 120), ("c", "Cliente", 170), ("e", "Embarque", 90),
                        ("p", "Productos", 300), ("x", "Emitido", 110)):
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w)
        self.tv.pack(fill=tk.BOTH, expand=True, padx=12)
        self.tv.bind("<Double-1>", lambda e: self._ok())
        self._llenar()
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="🗑 Borrar", command=self._borrar).pack(side=tk.LEFT)
        ttk.Button(bb, text="Retomar", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 840, 440)

    def _llenar(self):
        self.tv.delete(*self.tv.get_children())
        for clave, r in R.listar_borradores():
            self.tv.insert("", tk.END, iid=clave, values=(r["guardado"], r["cliente"], r["embarque"],
                                                          "; ".join(r["productos"])[:90], r["emitido"] or "—"))

    def _borrar(self):
        sel = self.tv.selection()
        if sel and messagebox.askyesno("Borradores", "¿Borrar el borrador seleccionado?", parent=self):
            R.borrar_borrador(sel[0])
            self._llenar()

    def _ok(self):
        sel = self.tv.selection()
        if sel:
            self.clave = sel[0]
            self.destroy()


class ExtrasDialog(tk.Toplevel):
    """Campos adicionales que se imprimen en la banda del embarque (ej. Invoice, Vessel, Booking)."""

    def __init__(self, parent, extras):
        super().__init__(parent)
        self.title("Campos extra")
        self.transient(parent)
        self.grab_set()
        self.resultado = None
        ttk.Label(self, text="Se imprimen junto a los datos del embarque (en inglés, tal cual los escribas).",
                  foreground="gray").pack(anchor=tk.W, padx=12, pady=(10, 4))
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
        ttk.Button(bb, text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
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
        ttk.Label(self, text="Producto del PL:", foreground="gray").pack(anchor=tk.W, padx=12, pady=(10, 0))
        ttk.Label(self, text=producto, font=("Helvetica", 10, "bold")).pack(anchor=tk.W, padx=12)
        ttk.Label(self, text="Las primeras son las más probables. La elección queda guardada para los próximos PL.",
                  foreground="#16324F").pack(anchor=tk.W, padx=12, pady=(2, 6))
        fb = ttk.Frame(self)
        fb.pack(fill=tk.X, padx=12)
        ttk.Label(fb, text="Buscar:").pack(side=tk.LEFT)
        self.q = tk.StringVar()
        e = ttk.Entry(fb, textvariable=self.q, width=40)
        e.pack(side=tk.LEFT, padx=6)
        self.q.trace_add("write", lambda *a: self._llenar())
        cols = ("codigo", "producto", "marca", "org", "rev")
        self.tv = ttk.Treeview(self, columns=cols, show="headings", height=16, selectmode="browse")
        for c, t, w in (("codigo", "Código", 80), ("producto", "Producto", 330), ("marca", "Carpeta / marca", 220),
                        ("org", "Org.", 45), ("rev", "Revisión", 110)):
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w, anchor=tk.W)
        self.tv.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)
        self.tv.bind("<Double-1>", lambda e: self._ok())
        self.tv.bind("<<TreeviewSelect>>", lambda e: self._detalle())
        self.det = tk.Text(self, height=7, wrap=tk.WORD, font=("Consolas", 8))
        self.det.pack(fill=tk.X, padx=12)
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="Usar esta ficha", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        if permitir_sin_ficha:
            ttk.Button(bb, text="Sin ficha (todo manual)", command=self._ninguna).pack(side=tk.LEFT)
        self._sugeridas = store.sugerir(cliente, producto, limite=60)
        self._llenar()
        _centrar(self, parent, 860, 600)
        e.focus_set()

    def _llenar(self):
        q = S.fold(self.q.get())
        self.tv.delete(*self.tv.get_children())
        if q:
            lista = [f for f in self.store.fichas.values()
                     if all(t in S.fold(f["codigo"] + " " + f.get("producto", "") + " " + f.get("archivo", ""))
                            for t in q.split())]
            lista.sort(key=lambda f: f["codigo"])
        else:
            lista = self._sugeridas
        for f in lista[:300]:
            self.tv.insert("", tk.END, iid=f["codigo"], values=(
                f["codigo"], f.get("producto", ""), f.get("archivo", "").split("/")[0].split("\\")[0],
                "Sí" if f.get("organico") else "", f.get("revision", "")))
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
        ttk.Label(self, text=producto, font=("Helvetica", 10, "bold")).pack(anchor=tk.W, padx=12, pady=(10, 0))
        self.lbl_ficha = ttk.Label(self, foreground="gray", wraplength=820)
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
            ttk.Label(self.sf, text=t, font=("Helvetica", 9, "bold")).grid(row=0, column=i, sticky=tk.W, padx=4)
        self.filas = []
        self._fila_n = 0
        if previo and previo.get("orden"):
            for f in previo["orden"]:
                self._fila(f["parametro"], f.get("limite", ""), f.get("resultado", ""), orig=f.get("orig"))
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
        ttk.Label(bb, text="El % se agrega solo cuando el límite está en %.", foreground="gray").pack(side=tk.LEFT, padx=8)
        ttk.Button(bb, text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 920, 620)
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
            lb = ttk.Label(self.sf, text="promedio", foreground="#16324F")
            lb.grid(row=r, column=5, sticky=tk.W)
            fila["widgets"].append(lb)
        try:
            import coa3_revisor as V
            _, motivos = V.analizar(nombre, orig if orig is not None else limite, es_mezcla=bool(orig and orig != limite))
        except Exception:
            motivos = []
        if motivos and limite:
            lw = ttk.Label(self.sf, text="⚠ revisar", foreground="#B45309")
            lw.grid(row=r, column=6, sticky=tk.W)
            lw.bind("<Button-1>", lambda e, m="; ".join(motivos): messagebox.showinfo(
                "Límite para revisar", m + "\n\nCorrígelo aquí para este COA, o en 📚 Fichas → Revisar límites "
                "para que quede bien en la base.", parent=self))
            fila["widgets"].append(lw)
        self.filas.append(fila)
        return fila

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
            if not f["borrada"] and n and n.lower() not in ("°brix", "brix", "ph") and not f["vr"].get().strip():
                f["vr"].set(self._cero_de(f))

    def _ok(self):
        filas, brix, ph, orden = [], {}, {}, []
        editados = dict((self.ficha or {}).get("limites_editados", {}))
        nombres_ficha = {d["parametro"] for d in S.defectos_para_coa(self.ficha)} if self.ficha else set()
        for f in self.filas:
            if f["borrada"]:
                continue
            n, l, r = f["vn"].get().strip(), f["vl"].get().strip(), f["vr"].get().strip()
            if not n:
                continue
            orden.append({"parametro": n, "limite": l, "resultado": r, "orig": f["orig"]})
            if n.lower() in ("°brix", "brix"):
                brix = {"limite": l, "resultado": r}
            elif n.lower() == "ph":
                ph = {"limite": l, "resultado": r}
            else:
                filas.append({"parametro": n, "limite": l, "resultado": r})
                orig = f["orig"] or ""
                if (n in nombres_ficha and l != orig and l != S.promedio_limite(orig)[0]):
                    editados[n] = l
        if self.ficha and editados != self.ficha.get("limites_editados", {}):
            self.ficha["limites_editados"] = editados
            aviso = self.store.guardar_db()
            if aviso:
                messagebox.showwarning("Base de fichas", aviso, parent=self)
        self.resultado = {"filas": filas, "brix": brix, "ph": ph, "nota_mix": self.nota_mix, "orden": orden}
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
        ttk.Label(self, text=producto, font=("Helvetica", 10, "bold")).pack(anchor=tk.W, padx=12, pady=(10, 4))
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)

        # --- pesticidas
        fp = ttk.Frame(nb)
        nb.add(fp, text="  Pesticidas  ")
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
            ttk.Label(fp, text="La ficha o el nombre indican producto orgánico.", foreground="gray").pack(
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
                           "nombre de la columna y la especificación.", foreground="gray", wraplength=780).pack(
            anchor=tk.W, padx=10, pady=(8, 4))
        mb = ttk.Frame(fm)
        mb.pack(fill=tk.X, padx=10)
        for i, t in enumerate(("Imprimir", "Columna (nombre)", "Especificación", "Origen")):
            ttk.Label(mb, text=t, font=("Helvetica", 8, "bold")).grid(row=0, column=i, sticky=tk.W, padx=3)
        from coa3_specs import clave_std_param
        fmt = config.get("micro_formats", {}).get(formato_nombre, {})
        pm = prev.get("micro", {})
        self.micro = {}
        params = list(fmt.get("parametros", []))
        claves = {p["clave"] for p in params}
        for ex in store.parametros_extra(cliente, producto):
            if ex["clave"] not in claves:
                params.append({"clave": ex["clave"], "nombre": ex["nombre"]})
        for i, p in enumerate(params, 1):
            k = clave_std_param(p)
            spec, origen = store.spec_micro(cliente, ficha, k)
            pv = pm.get(p["clave"], {})
            vi = tk.BooleanVar(value=pv.get("incluir", True))
            vn = tk.StringVar(value=pv.get("titulo") or D.encabezado_col({"nombre": p["nombre"], "clave_std": k,
                                                                         "spec": spec, "origen": origen}))
            vs = tk.StringVar(value=pv.get("spec", spec))
            ttk.Checkbutton(mb, variable=vi).grid(row=i, column=0)
            ttk.Entry(mb, textvariable=vn, width=22).grid(row=i, column=1, padx=3, pady=1)
            ttk.Entry(mb, textvariable=vs, width=36).grid(row=i, column=2, padx=3, pady=1)
            ttk.Label(mb, text=origen[:40], foreground="gray").grid(row=i, column=3, sticky=tk.W, padx=3)
            self.micro[p["clave"]] = (vi, vn, vs)

        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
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
        self.resultado = {
            "pesticidas": {"incluir": self.v_incluir.get(), "tipo": self.v_tipo.get(),
                           "texto": self.v_texto.get().strip()},
            "organoleptico": [[p.get().strip(), t.get().strip()] for p, t, borrada in self.org
                              if not borrada and p.get().strip()],
            "micro": {k: {"incluir": vi.get(), "titulo": vn.get().strip(), "spec": vs.get().strip()}
                      for k, (vi, vn, vs) in self.micro.items()},
        }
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
                  foreground="gray").grid(row=1, column=0, columnspan=8, sticky=tk.W, padx=8, pady=(0, 4))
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
        ttk.Button(bb, text="Guardar", command=self._guardar).pack(side=tk.RIGHT)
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
                  foreground="gray").pack(anchor=tk.W, padx=8, pady=(2, 6))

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
        ttk.Button(bb, text="Guardar", command=self._guardar).pack(side=tk.RIGHT)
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


class RevisorDialog(tk.Toplevel):
    """Revisa los límites de la base de fichas y propone correcciones. Nada cambia hasta que se aplica."""

    COLS = (("codigo", "Ficha", 70), ("producto", "Producto", 170), ("parametro", "Parámetro", 140),
            ("limite", "Límite actual", 230), ("sugerencia", "Sugerencia", 230), ("motivo", "Motivo", 260))

    def __init__(self, parent, store):
        super().__init__(parent)
        import coa3_revisor as V
        self.V, self.store = V, store
        self.title("Revisar límites de las fichas")
        self.transient(parent)
        self.grab_set()
        self.cambios = 0
        ttk.Label(self, wraplength=1050, justify=tk.LEFT, text=(
            "Estos límites probablemente quedaron mal al leer las fichas: valores sin etiqueta, texto en español, "
            "comillas raras o textos muy largos. Revisa la sugerencia, corrígela abajo si hace falta y aplícala. "
            "Nada cambia en la base hasta que aplicas. Si un límite está bien así, márcalo y no vuelve a aparecer.")
        ).pack(anchor=tk.W, padx=12, pady=(10, 4))
        fb = ttk.Frame(self)
        fb.pack(fill=tk.X, padx=12)
        ttk.Label(fb, text="Buscar:").pack(side=tk.LEFT)
        self.var_buscar = tk.StringVar()
        ttk.Entry(fb, textvariable=self.var_buscar, width=28).pack(side=tk.LEFT, padx=4)
        ttk.Label(fb, text="Motivo:").pack(side=tk.LEFT, padx=(10, 2))
        self.var_motivo = tk.StringVar(value="Todos")
        self.cb_motivo = ttk.Combobox(fb, textvariable=self.var_motivo, state="readonly", width=44)
        self.cb_motivo.pack(side=tk.LEFT)
        self.lbl_n = ttk.Label(fb, foreground="gray")
        self.lbl_n.pack(side=tk.RIGHT)
        cuerpo = ttk.Frame(self)
        cuerpo.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)
        self.tree = ttk.Treeview(cuerpo, columns=[c[0] for c in self.COLS], show="headings", height=16)
        for c, t, w in self.COLS:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, minwidth=50, stretch=c in ("limite", "sugerencia", "motivo"))
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb = ttk.Scrollbar(cuerpo, orient=tk.VERTICAL, command=self.tree.yview)
        sb.pack(side=tk.LEFT, fill=tk.Y)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.tag_configure("sin", foreground="#B45309")
        det = ttk.LabelFrame(self, text=" Fila seleccionada ")
        det.pack(fill=tk.X, padx=12, pady=4)
        self.lbl_det = ttk.Label(det, foreground="gray", wraplength=1040, justify=tk.LEFT)
        self.lbl_det.pack(anchor=tk.W, padx=8, pady=(4, 2))
        fe = ttk.Frame(det)
        fe.pack(fill=tk.X, padx=8, pady=(0, 6))
        ttk.Label(fe, text="Nuevo límite:").pack(side=tk.LEFT)
        self.var_nuevo = tk.StringVar()
        ttk.Entry(fe, textvariable=self.var_nuevo, width=90).pack(side=tk.LEFT, padx=6, fill=tk.X, expand=True)
        ttk.Button(fe, text="✔ Aplicar este", command=self._aplicar_uno).pack(side=tk.LEFT)
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=(2, 10))
        ttk.Button(bb, text="✔ Aplicar sugerencias a los seleccionados", command=self._aplicar_sel).pack(side=tk.LEFT)
        ttk.Button(bb, text="Seleccionar iguales", command=self._sel_iguales).pack(side=tk.LEFT, padx=4)
        ttk.Button(bb, text="🔎 Buscar etiquetas en los PDF", command=self._buscar_pdf).pack(side=tk.LEFT)
        ttk.Button(bb, text="Está bien así", command=self._ok).pack(side=tk.LEFT, padx=4)
        ttk.Button(bb, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT)
        self.lbl_prog = ttk.Label(bb, foreground="gray")
        self.lbl_prog.pack(side=tk.RIGHT, padx=8)
        self.tree.bind("<<TreeviewSelect>>", self._al_seleccionar)
        self.var_buscar.trace_add("write", lambda *a: self._llenar())
        self.cb_motivo.bind("<<ComboboxSelected>>", lambda e: self._llenar())
        self._calcular()
        _centrar(self, parent, 1100, 640)

    # -------------------------------------------------------------- datos
    def _calcular(self):
        self.items = self.V.revisar_base(self.store)
        motivos = sorted({m.split(" (")[0].split(":")[0] for h in self.items for m in h["motivo"].split("; ")})
        self.cb_motivo.configure(values=["Todos"] + motivos)
        self._llenar()

    def _visibles(self):
        q, mot = S.fold(self.var_buscar.get().strip()), self.var_motivo.get()
        for i, h in enumerate(self.items):
            if mot != "Todos" and mot not in h["motivo"]:
                continue
            if q and q not in S.fold(" ".join((h["codigo"], h["producto"], h["parametro"], h["limite"]))):
                continue
            yield i, h

    def _llenar(self):
        self.tree.delete(*self.tree.get_children())
        n = 0
        for i, h in self._visibles():
            self.tree.insert("", tk.END, iid=str(i), tags=() if h["sugerencia"] else ("sin",),
                             values=(h["codigo"], h["producto"][:40], h["parametro"], h["limite"],
                                     h["sugerencia"] or "— escribir a mano —", h["motivo"]))
            n += 1
        self.lbl_n.configure(text=f"{n} de {len(self.items)} límites para revisar")

    def _sel(self):
        return [self.items[int(i)] for i in self.tree.selection()]

    def _al_seleccionar(self, _e=None):
        sel = self._sel()
        if len(sel) == 1:
            h = sel[0]
            self.lbl_det.configure(text=f"{h['codigo']} · {h['producto']} · {h['parametro']}\n"
                                        f"Motivo: {h['motivo']}" +
                                        (f"\nEn la ficha: {h['detalle'][:300]}" if h.get("detalle") else ""))
            self.var_nuevo.set(h["sugerencia"] or h["limite"])
        else:
            self.lbl_det.configure(text=f"{len(sel)} filas seleccionadas." if sel else "")

    # -------------------------------------------------------------- acciones
    def _guardar(self, cambios):
        aviso = self.V.aplicar(self.store, cambios)
        if aviso:
            messagebox.showwarning("Base de fichas", aviso, parent=self)
        self.cambios += len(cambios)
        hechos = {(c, p) for c, p, _ in cambios}
        self.items = [h for h in self.items if (h["codigo"], h["parametro"]) not in hechos]
        self._llenar()
        self.lbl_prog.configure(text=f"{self.cambios} corrección(es) guardadas en Base_Fichas.xlsx")

    def _aplicar_uno(self):
        sel = self._sel()
        nuevo = self.var_nuevo.get().strip()
        if len(sel) != 1 or not nuevo:
            messagebox.showinfo("Revisar", "Selecciona una fila y escribe el nuevo límite.", parent=self)
            return
        h = sel[0]
        cambios = [(h["codigo"], h["parametro"], nuevo)]
        iguales = [x for x in self.items if x is not h and x["parametro"] == h["parametro"] and x["limite"] == h["limite"]]
        if iguales and messagebox.askyesno(
                "Revisar", f"Hay {len(iguales)} ficha(s) más con el mismo límite en '{h['parametro']}':\n"
                f"{h['limite']}\n\n¿Les aplico el mismo cambio?", parent=self):
            cambios += [(x["codigo"], x["parametro"], nuevo) for x in iguales]
        self._guardar(cambios)

    def _aplicar_sel(self):
        sel = [h for h in self._sel() if h["sugerencia"]]
        if not sel:
            messagebox.showinfo("Revisar", "Selecciona filas que tengan sugerencia (las naranjas se escriben a mano).",
                                parent=self)
            return
        self._guardar([(h["codigo"], h["parametro"], h["sugerencia"]) for h in sel])

    def _sel_iguales(self):
        sel = self._sel()
        if not sel:
            return
        claves = {(h["parametro"], h["limite"]) for h in sel}
        ids = [iid for iid in self.tree.get_children()
               if (self.items[int(iid)]["parametro"], self.items[int(iid)]["limite"]) in claves]
        self.tree.selection_set(ids)

    def _ok(self):
        sel = self._sel()
        if not sel:
            return
        self.V.marcar_ok(sel)
        ids = {id(h) for h in sel}
        self.items = [h for h in self.items if id(h) not in ids]
        self._llenar()

    def _buscar_pdf(self):
        pend = [h for h in (self._sel() or [h for _, h in self._visibles()])
                if not h["sugerencia"] and "sin etiqueta" in h["motivo"]]
        if not pend:
            messagebox.showinfo("Revisar", "No hay filas 'sin etiqueta' sin sugerencia en la selección.", parent=self)
            return

        def trabajo():
            encontrados = 0
            for n, h in enumerate(pend, 1):
                self.after(0, lambda n=n: self.lbl_prog.configure(text=f"Leyendo fichas… {n}/{len(pend)}"))
                sug = self.V.etiquetas_desde_pdf(self.store, h["codigo"], h["parametro"], h["limite"])
                if sug:
                    h["sugerencia"] = sug
                    h["motivo"] = h["motivo"].replace("escribe a qué corresponde cada uno",
                                                      "etiquetas tomadas del PDF de la ficha")
                    encontrados += 1
            self.after(0, lambda: (self._llenar(), self.lbl_prog.configure(
                text=f"Etiquetas encontradas en {encontrados} de {len(pend)} fichas.")))

        threading.Thread(target=trabajo, daemon=True).start()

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
                             "el Excel.", foreground="gray", wraplength=860).pack(anchor=tk.W, padx=12)
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True, padx=12, pady=6)
        f1, f2 = ttk.Frame(nb), ttk.Frame(nb)
        nb.add(f1, text="  Fichas  ")
        nb.add(f2, text="  Productos asignados  ")
        sf = ttk.Frame(f1)
        sf.pack(fill=tk.X, pady=4)
        ttk.Label(sf, text="Buscar:").pack(side=tk.LEFT)
        self.q = tk.StringVar()
        ttk.Entry(sf, textvariable=self.q, width=40).pack(side=tk.LEFT, padx=6)
        self.q.trace_add("write", lambda *a: self._llenar())
        self.tv = ttk.Treeview(f1, columns=("c", "p", "m", "o", "r", "d", "mi"), show="headings", height=16)
        for c, t, w in (("c", "Código", 80), ("p", "Producto", 300), ("m", "Carpeta", 200), ("o", "Org.", 40),
                        ("r", "Revisión", 100), ("d", "Defectos", 65), ("mi", "Micro", 50)):
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w)
        self.tv.pack(fill=tk.BOTH, expand=True)
        self.tm = ttk.Treeview(f2, columns=("p", "f"), show="headings", height=16)
        self.tm.heading("p", text="Producto del PL")
        self.tm.heading("f", text="Ficha")
        self.tm.column("p", width=520)
        self.tm.column("f", width=260)
        self.tm.pack(fill=tk.BOTH, expand=True, pady=4)
        ttk.Button(f2, text="Quitar asignación (se volverá a preguntar)", command=self._quitar).pack(anchor=tk.W)
        self.prog = ttk.Progressbar(self, mode="determinate")
        self.prog.pack(fill=tk.X, padx=12)
        ttk.Button(self, text="Cerrar", command=self._cerrar).pack(anchor=tk.E, padx=12, pady=8)
        self.protocol("WM_DELETE_WINDOW", self._cerrar)
        self._llenar()
        _centrar(self, parent, 900, 600)

    def _revisar(self):
        dlg = RevisorDialog(self, self.store)
        self.wait_window(dlg)
        if dlg.cambios:
            self._llenar()

    def _llenar(self):
        self.lbl.configure(text=f"{len(self.store.fichas)} fichas · actualizado {self.store.actualizado or '—'}")
        q = S.fold(self.q.get())
        self.tv.delete(*self.tv.get_children())
        for f in sorted(self.store.fichas.values(), key=lambda x: x["codigo"]):
            texto = S.fold(f["codigo"] + " " + f.get("producto", "") + " " + f.get("archivo", ""))
            if q and not all(t in texto for t in q.split()):
                continue
            self.tv.insert("", tk.END, values=(f["codigo"], f.get("producto", ""),
                                               re.split(r"[\\/]", f.get("archivo", ""))[0],
                                               "Sí" if f.get("organico") else "", f.get("revision", ""),
                                               len(f.get("defectos", [])), len(f.get("micro", []))))
        self.tm.delete(*self.tm.get_children())
        for prod, cod in sorted(self.store.mapeo.items()):
            f = self.store.fichas.get(cod, {})
            self.tm.insert("", tk.END, iid=prod, values=(prod, f"{cod} · {f.get('producto', '')}"))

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
