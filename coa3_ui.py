"""COA nuevo (beta) — pestaña del programa y sus ventanas.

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

class TabCOANuevo(ttk.Frame):
    def __init__(self, parent, root):
        super().__init__(parent)
        self.root = root
        self.store = S.Store()
        self.pl_path = ""
        self.data = None
        self.productos = []          # nombres de producto en orden del PL
        self.lotes = {}              # producto -> lista de lotes agrupados
        self.formatos = {}           # producto -> nombre de formato micro
        self.calidad = {}            # producto -> {"filas": [...], "brix": {}, "ph": {}}
        self.micro = {}              # producto -> {lote: {clave: valor}}
        self.vars_emb = {}
        self._build()

    # ------------------------------------------------------------ UI
    def _build(self):
        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=12, pady=(10, 4))
        ttk.Button(top, text="📄 Cargar packing list…", command=self.cargar_pl).pack(side=tk.LEFT)
        self.lbl_pl = ttk.Label(top, text="Sin PL cargado", foreground="gray")
        self.lbl_pl.pack(side=tk.LEFT, padx=10)
        ttk.Button(top, text="⚙ Ajustes (firma, logos)", command=self.abrir_ajustes).pack(side=tk.RIGHT)
        ttk.Button(top, text="📐 Reglas", command=self.abrir_reglas).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="📚 Fichas técnicas", command=self.abrir_fichas).pack(side=tk.RIGHT)

        aviso = ttk.Label(self, foreground="#16324F",
                          text="Versión beta: arma el COA desde cero con los datos de la ficha técnica. "
                               "No usa plantillas .docx ni reemplaza el flujo actual.")
        aviso.pack(fill=tk.X, padx=12)

        emb = ttk.LabelFrame(self, text=" Datos del embarque (desde el PL; puedes corregirlos) ")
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

        prod = ttk.LabelFrame(self, text=" Productos ")
        prod.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)
        acc = ttk.Frame(prod)
        acc.pack(fill=tk.X, padx=6, pady=(6, 0))
        ttk.Button(acc, text="📚 Elegir ficha…", command=self.elegir_ficha).pack(side=tk.LEFT)
        ttk.Button(acc, text="📝 Calidad…", command=self.abrir_calidad).pack(side=tk.LEFT, padx=4)
        ttk.Button(acc, text="🔬 Formato micro…", command=self.elegir_formato).pack(side=tk.LEFT)
        ttk.Button(acc, text="🧫 Microbiología (todos los productos)…", command=self.abrir_micro).pack(side=tk.LEFT,
                                                                                                    padx=4)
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
        self.tree.bind("<Double-1>", lambda e: self.elegir_ficha())

        bot = ttk.Frame(self)
        bot.pack(fill=tk.X, padx=12, pady=(4, 12))
        self.var_pdf = tk.BooleanVar(value=self.store.ajustes.get("formato_pdf", True))
        self.var_docx = tk.BooleanVar(value=self.store.ajustes.get("formato_word", True))
        ttk.Checkbutton(bot, text="PDF", variable=self.var_pdf).pack(side=tk.LEFT)
        ttk.Checkbutton(bot, text="Word (.docx)", variable=self.var_docx).pack(side=tk.LEFT, padx=8)
        self.lbl_estado = ttk.Label(bot, text="", foreground="gray")
        self.lbl_estado.pack(side=tk.LEFT, padx=12)
        ttk.Button(bot, text="✅ Generar COA(s)", command=self.generar).pack(side=tk.RIGHT)
        if getattr(self.store, "aviso_excel", ""):
            self.lbl_estado.configure(text=self.store.aviso_excel, foreground="#B45309")
        if not self.store.fichas:
            self.lbl_estado.configure(
                text="No hay fichas cargadas: usa 📚 Fichas técnicas → Actualizar desde carpeta.", foreground="#B45309")

    # ------------------------------------------------------------ PL
    def cargar_pl(self):
        ini = config.get("pdf_folder") or os.path.expanduser("~")
        path = filedialog.askopenfilename(parent=self, title="Packing list (PDF)", initialdir=ini,
                                          filetypes=[("PDF", "*.pdf")])
        if path:
            self.cargar_pl_ruta(path)

    def cargar_pl_ruta(self, path):
        try:
            data = extract_data_from_pdf(path)
        except Exception as e:
            messagebox.showerror("PL", f"No se pudo leer el PL:\n{e}", parent=self)
            return
        if not data.get("products"):
            messagebox.showwarning("PL", "No encontré lotes en este PL.", parent=self)
            return
        self.pl_path, self.data = path, data
        info = data["general_info"]
        for k, v in self.vars_emb.items():
            v.set(info.get(k, "") if k != "embarque" or info.get(k) != "SIN_EMBARQUE" else "")
        venc = D.vencimientos_pl(path)
        vida = int(self.store.reglas.get("vida_util_meses", 24))
        self.productos = list(dict.fromkeys(p["producto"] for p in data["products"]))
        self.lotes = {p: D.agrupar_lotes(data["products"], p, venc, vida) for p in self.productos}
        cliente = info.get("cliente", "")
        self.formatos = {p: _detect_micro_format(cliente, p) for p in self.productos}
        self.calidad, self.micro = {}, {}
        self.lbl_pl.configure(text=os.path.basename(path), foreground="black")
        self._refrescar()
        faltan = [p for p in self.productos if not self.store.ficha_de(p)]
        if faltan:
            self.lbl_estado.configure(text=f"{len(faltan)} producto(s) sin ficha: doble clic para elegirla.",
                                      foreground="#B45309")
            if len(self.productos) == 1:
                self.tree.selection_set(self.tree.get_children()[0])
                self.after(150, self.elegir_ficha)

    def _refrescar(self):
        sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        for i, p in enumerate(self.productos):
            f = self.store.ficha_de(p)
            cajas = sum(l["cajas"] for l in self.lotes[p])
            cal = "✔" if self.calidad.get(p) else "—"
            mic = "✔" if self.micro.get(p) else "—"
            fic = f"{f['codigo']} · {f.get('producto', '')[:30]}" if f else "⚠ elegir ficha"
            self.tree.insert("", tk.END, iid=str(i), values=(p, len(self.lotes[p]), D._miles(cajas), fic,
                                                            self.formatos.get(p, ""), cal, mic))
        if sel and self.tree.exists(sel[0]):
            self.tree.selection_set(sel)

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
            messagebox.showwarning("Fichas", "Primero carga las fichas técnicas (📚 Fichas técnicas).", parent=self)
            return
        dlg = SelectorFicha(self, self.store, self._cliente(), p)
        self.wait_window(dlg)
        if dlg.codigo:
            self.store.asignar(p, dlg.codigo)
            self.calidad.pop(p, None)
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
        if not f:
            messagebox.showinfo("Calidad", "Primero elige la ficha técnica del producto.", parent=self)
            return
        dlg = CalidadDialog(self, self.store, f, p, self.calidad.get(p))
        self.wait_window(dlg)
        if dlg.resultado:
            self.calidad[p] = dlg.resultado
            self._refrescar()

    def abrir_micro(self):
        if not self.productos:
            messagebox.showinfo("Microbiología", "Carga primero un PL.", parent=self)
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

    # ------------------------------------------------------------ generar
    def generar(self):
        if not self.productos:
            messagebox.showinfo("Generar", "Carga primero un PL.", parent=self)
            return
        if not (self.var_pdf.get() or self.var_docx.get()):
            messagebox.showinfo("Generar", "Marca PDF, Word o ambos.", parent=self)
            return
        sin_ficha = [p for p in self.productos if not self.store.ficha_de(p)]
        if sin_ficha:
            messagebox.showwarning("Generar", "Falta elegir la ficha de:\n• " + "\n• ".join(sin_ficha), parent=self)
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
        if not info.get("embarque"):
            messagebox.showwarning("Generar", "Falta el N° de embarque.", parent=self)
            return
        base = self.store.ajustes.get("carpeta_salida") or config.get("output_folder") or os.path.expanduser("~")
        try:
            destino = carpeta_embarque(base, info["embarque"], info["cliente"])
        except OSError as e:
            messagebox.showerror("Carpeta", f"No se pudo crear la carpeta de salida:\n{e}", parent=self)
            return
        try:
            fecha = datetime.strptime(self.var_fecha.get().strip(), "%d-%m-%Y")
        except ValueError:
            fecha = datetime.now()
        hechos, errores = [], []
        emb_corto = info["embarque"].replace("E-", "E")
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
                    coa_no=f"COA-{emb_corto}-{i:02d}", fecha_emision=fecha)
                nombre = _limpio(f"COA {info['embarque']} {p}")
                if self.var_pdf.get():
                    hechos.append(D.generar_pdf(m, os.path.join(destino, nombre + ".pdf")))
                if self.var_docx.get():
                    hechos.append(D.generar_docx(m, os.path.join(destino, nombre + ".docx")))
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
        if errores:
            messagebox.showerror("Generar", "Errores:\n" + "\n".join(errores), parent=self)
        if hechos:
            self.lbl_estado.configure(text=f"✔ {len(hechos)} archivo(s) en {destino}", foreground="green")
            if messagebox.askyesno("Listo", f"Se generaron {len(hechos)} archivo(s).\n\n¿Abrir la carpeta?",
                                   parent=self):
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


# =====================================================================
# SELECTOR DE FICHA (se usa una sola vez por producto)
# =====================================================================

class SelectorFicha(tk.Toplevel):
    def __init__(self, parent, store, cliente, producto):
        super().__init__(parent)
        self.title("Elegir ficha técnica")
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


# =====================================================================
# CALIDAD (defectos promedio, Brix, pH)
# =====================================================================

class CalidadDialog(tk.Toplevel):
    def __init__(self, parent, store, ficha, producto, previo=None):
        super().__init__(parent)
        self.title("Calidad — promedio de todos los lotes")
        self.transient(parent)
        self.grab_set()
        self.store, self.ficha, self.producto = store, ficha, producto
        self.resultado = None
        ttk.Label(self, text=producto, font=("Helvetica", 10, "bold")).pack(anchor=tk.W, padx=12, pady=(10, 0))
        ttk.Label(self, text=f"Ficha {ficha['codigo']} · {ficha.get('producto', '')}. "
                             "Los límites vienen de la ficha; si corriges uno, queda guardado para esa ficha. "
                             "Los parámetros sin resultado no se imprimen.",
                  foreground="gray", wraplength=760).pack(anchor=tk.W, padx=12, pady=(0, 6))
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
        prev = {f["parametro"]: f for f in (previo or {}).get("filas", [])}
        brix_prev = (previo or {}).get("brix", {})
        ph_prev = (previo or {}).get("ph", {})
        self._fila("°Brix", brix_prev.get("limite", ficha.get("brix", "")), brix_prev.get("resultado", ""), fijo=True)
        self._fila("pH", ph_prev.get("limite", ficha.get("ph", "")), ph_prev.get("resultado", ""), fijo=True)
        editados = ficha.get("limites_editados", {})
        for d in S.defectos_para_coa(ficha):
            pv = prev.get(d["parametro"], {})
            self._fila(d["parametro"], pv.get("limite", editados.get(d["parametro"], d["limite"])),
                       pv.get("resultado", ""))
        for nombre, pv in prev.items():
            if not any(f[0].get() == nombre for f in self.filas):
                self._fila(nombre, pv.get("limite", ""), pv.get("resultado", ""))
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="+ Agregar parámetro", command=lambda: self._fila("", "", "")).pack(side=tk.LEFT)
        ttk.Button(bb, text="Rellenar vacíos con 0.00 %", command=self._ceros).pack(side=tk.LEFT, padx=6)
        ttk.Button(bb, text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 900, 600)
        self.after(100, lambda: register_arrow_nav([f[2] for f in self.filas]) if self.filas else None)

    def _fila(self, nombre, limite, resultado, fijo=False):
        r = len(self.filas) + 1
        vn, vl, vr = tk.StringVar(value=nombre), tk.StringVar(value=limite), tk.StringVar(value=resultado)
        en = ttk.Entry(self.sf, textvariable=vn, width=26, state="readonly" if fijo else "normal")
        en.grid(row=r, column=0, padx=4, pady=2, sticky=tk.W)
        ttk.Entry(self.sf, textvariable=vl, width=44).grid(row=r, column=1, padx=4, pady=2, sticky=tk.W)
        er = ttk.Entry(self.sf, textvariable=vr, width=14)
        er.grid(row=r, column=2, padx=4, pady=2)
        self.filas.append((vn, vl, er, vr, fijo, limite))

    def _ceros(self):
        for vn, vl, er, vr, fijo, _ in self.filas:
            if not fijo and not vr.get().strip() and vn.get().strip():
                vr.set("0.00 %")

    def _ok(self):
        filas, brix, ph = [], {}, {}
        editados = dict(self.ficha.get("limites_editados", {}))
        for vn, vl, er, vr, fijo, lim_orig in self.filas:
            n, l, r = vn.get().strip(), vl.get().strip(), vr.get().strip()
            if n == "°Brix":
                brix = {"limite": l, "resultado": r}
            elif n == "pH":
                ph = {"limite": l, "resultado": r}
            elif n:
                filas.append({"parametro": n, "limite": l, "resultado": r})
                if l != lim_orig:
                    editados[n] = l
        if editados != self.ficha.get("limites_editados", {}):
            self.ficha["limites_editados"] = editados
            aviso = self.store.guardar_db()
            if aviso:
                messagebox.showwarning("Base de fichas", aviso, parent=self)
        self.resultado = {"filas": filas, "brix": brix, "ph": ph}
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
                 ("Carpeta de salida (vacío = la del programa)", "carpeta_salida", "dir")]
        for i, (etq, k, tipo) in enumerate(filas):
            ttk.Label(g, text=etq).grid(row=i, column=0, sticky=tk.E, padx=4, pady=3)
            ttk.Entry(g, textvariable=self.v[k], width=62).grid(row=i, column=1, sticky=tk.W, pady=3)
            if tipo:
                ttk.Button(g, text="…", width=3, command=lambda k=k, t=tipo: self._buscar(k, t)).grid(
                    row=i, column=2, padx=3)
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
        _centrar(self, parent, 820, 520)

    def _fila_logo(self, cliente, logo):
        r = len(self.logos)
        vc, vl = tk.StringVar(value=cliente), tk.StringVar(value=logo)
        ttk.Entry(self.lf_body, textvariable=vc, width=18).grid(row=r, column=0, padx=3, pady=2)
        ttk.Entry(self.lf_body, textvariable=vl, width=60).grid(row=r, column=1, padx=3, pady=2)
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
        else:
            p = filedialog.askdirectory(parent=self)
            if p:
                self.v[k].set(p)

    def _guardar(self):
        for k, v in self.v.items():
            self.store.ajustes[k] = v.get().strip()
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
