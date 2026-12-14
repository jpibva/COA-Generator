"""
Pestaña "Nacional": del Excel de despachos al COA en PDF subido a Drive.

Flujo:
  1. Leer despachos  -> lotes nuevos (material + lote) que faltan en el Registro
  2. Agregar al Registro (Google Sheet)
  3. Lotes pendientes -> Emitir COA: micro (revisión manual), Brix/pH, defectos
     -> Word -> PDF -> Drive -> Registro con Micro/COA/Apto = Sí
"""

import datetime as dt
import logging
import os
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from coa_config import APP_DIR, config
from coa_export import docx_to_pdf
from coa_nacional_data import (
    Mapeador, aprender_de_registro, calcular_nuevos, clave_nombre, fmt_fecha,
    formato_desde_nombre, leer_despachos,
)
from coa_nacional_doc import (
    PESTICIDAS_DEFECTO, PESTICIDAS_ORGANICO, crear_plantilla, filas_calidad, fuera_de_rango,
    llenar_coa_nacional, nombre_archivo_coa,
)
from coa_nacional_sheets import ErrorPuente, PuenteSheets
from coa_storage import load_micro_history, save_config, save_micro_history_record

CLIENTE_NACIONAL = "Venta Nacional"
NO_LLEVA = "— No lleva COA —"
NUEVO = "➕ Producto nuevo…"


def cfg():
    """Sección 'nacional' de config.json (se crea con valores por defecto)."""
    c = config.setdefault("nacional", {})
    c.setdefault("url", "")
    c.setdefault("clave", "")
    c.setdefault("excel_despachos", "")
    c.setdefault("plantilla", os.path.join(APP_DIR, "plantillas_nacional", "COA_Nacional.docx"))
    c.setdefault("carpeta_salida", "")
    c.setdefault("dias_atras", 45)
    c.setdefault("aprendidos", {})
    c.setdefault("ignorados", [])
    c.setdefault("fechas_corregidas", {})
    return c


def _abrir(path):
    try:
        if sys.platform == "win32":
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Abrir", f"No se pudo abrir:\n{e}")


def _centrar(win, parent, w, h):
    try:
        win.configure(bg=parent.winfo_toplevel().cget("bg"))   # mismo fondo que el tema
    except tk.TclError:
        pass
    win.update_idletasks()
    try:
        x = parent.winfo_rootx() + max((parent.winfo_width() - w) // 2, 0)
        y = parent.winfo_rooty() + 40
        win.geometry(f"{w}x{h}+{x}+{y}")
    except Exception:
        win.geometry(f"{w}x{h}")


class NacionalTab(ttk.Frame):
    def __init__(self, parent, root):
        super().__init__(parent)
        self.root = root
        self.datos = None          # {registro, maestro, defectos, micro}
        self.despachos = []
        self.vida_util_pl = {}
        self.nuevos = []
        self.por_confirmar = {}
        self.problemas = []
        self._build()

    # ------------------------------------------------------------------ UI
    def _build(self):
        PAD = dict(padx=12, pady=5)
        top = ttk.Frame(self)
        top.pack(fill=tk.X, **PAD)
        ttk.Button(top, text="⚙ Conexión y archivos", command=self.abrir_configuracion).pack(side=tk.LEFT)
        ttk.Button(top, text="📦 Maestro de productos", command=self.abrir_maestro).pack(side=tk.LEFT, padx=6)
        self.lbl_estado = ttk.Label(top, text="", font=("Segoe UI", 9, "italic"))
        self.lbl_estado.pack(side=tk.LEFT, padx=10)

        # ── 1. Despachos nuevos
        s1 = ttk.LabelFrame(self, text="  1 · Lotes nuevos desde el Excel de despachos", padding=(10, 6))
        s1.pack(fill=tk.BOTH, expand=True, **PAD)
        r1 = ttk.Frame(s1)
        r1.pack(fill=tk.X)
        ttk.Button(r1, text="🔄 Leer despachos", style="Accent.TButton", command=self.leer).pack(side=tk.LEFT)
        ttk.Label(r1, text="  Fabricados en los últimos").pack(side=tk.LEFT)
        self.var_dias = tk.IntVar(value=int(cfg().get("dias_atras", 45)))
        ttk.Spinbox(r1, from_=1, to=730, width=5, textvariable=self.var_dias).pack(side=tk.LEFT, padx=4)
        ttk.Label(r1, text="días").pack(side=tk.LEFT)
        self.btn_confirmar = ttk.Button(r1, text="Confirmar productos", command=self.confirmar_productos)
        self.btn_fechas = ttk.Button(r1, text="Fechas a revisar", command=self.revisar_fechas)
        self.lbl_resumen = ttk.Label(s1, text="Presiona 'Leer despachos'.", font=("Segoe UI", 9, "italic"))
        self.lbl_resumen.pack(anchor=tk.W, pady=(6, 2))

        cols = ("Material", "Producto", "Lote", "Fabricación", "Caducidad", "Pallets")
        self.tree_nuevos = self._tree(s1, cols, (90, 330, 70, 95, 95, 60), height=7)
        r1b = ttk.Frame(s1)
        r1b.pack(fill=tk.X, pady=(4, 0))
        self.btn_agregar = ttk.Button(r1b, text="➕ Agregar seleccionados al Registro",
                                      command=self.agregar_al_registro, state=tk.DISABLED)
        self.btn_agregar.pack(side=tk.LEFT)
        ttk.Label(r1b, text="(Ctrl+clic o Shift+clic para elegir varios; por defecto van todos)",
                  font=("Segoe UI", 8, "italic")).pack(side=tk.LEFT, padx=8)

        # ── 2. Pendientes de COA
        s2 = ttk.LabelFrame(self, text="  2 · Lotes del Registro sin COA", padding=(10, 6))
        s2.pack(fill=tk.BOTH, expand=True, **PAD)
        cols = ("Material", "Producto", "Lote", "Fabricación", "Micro", "COA", "Apto")
        self.tree_pend = self._tree(s2, cols, (90, 330, 70, 95, 55, 55, 55), height=8)
        self.tree_pend.bind("<Double-1>", lambda e: self.emitir())
        r2 = ttk.Frame(s2)
        r2.pack(fill=tk.X, pady=(4, 0))
        ttk.Button(r2, text="🧾 Emitir COA del lote seleccionado", style="Accent.TButton",
                   command=self.emitir).pack(side=tk.LEFT)
        ttk.Button(r2, text="🔄 Actualizar", command=self.recargar_hoja).pack(side=tk.LEFT, padx=6)
        self._estado_conexion()

    def _tree(self, parent, cols, anchos, height):
        fr = ttk.Frame(parent)
        fr.pack(fill=tk.BOTH, expand=True)
        tree = ttk.Treeview(fr, columns=cols, show="headings", height=height, selectmode="extended")
        for c, w in zip(cols, anchos):
            tree.heading(c, text=c)
            tree.column(c, width=w, anchor="w" if c == "Producto" else "center", stretch=c == "Producto")
        sb = ttk.Scrollbar(fr, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        return tree

    def _estado_conexion(self):
        c = cfg()
        faltan = [n for n, ok in (("conexión con Google", c["url"] and c["clave"]),
                                  ("Excel de despachos", c["excel_despachos"]),
                                  ("plantilla", os.path.exists(c["plantilla"]))) if not ok]
        self.lbl_estado.config(text=("⚠ Falta configurar: " + ", ".join(faltan)) if faltan else "✔ Configurado",
                               foreground="#B9770E" if faltan else "green")

    def _puente(self):
        c = cfg()
        return PuenteSheets(c["url"], c["clave"])

    def _ocupado(self, texto):
        self.lbl_resumen.config(text=texto)
        self.root.config(cursor="watch")
        self.root.update_idletasks()

    def _libre(self):
        self.root.config(cursor="")

    # ------------------------------------------------------------------ datos
    def recargar_hoja(self, silencioso=False):
        try:
            self._ocupado("Leyendo la hoja de Google…")
            self.datos = self._puente().leer()
        except ErrorPuente as e:
            if not silencioso:
                messagebox.showerror("Google Sheets", str(e))
            return False
        finally:
            self._libre()
        self._llenar_pendientes()
        return True

    def _maestro_ix(self):
        return {p["material"]: p for p in (self.datos or {}).get("maestro", [])}

    def _mapeador(self):
        c = cfg()
        return Mapeador(self.datos["maestro"], c["aprendidos"], c["ignorados"])

    @staticmethod
    def _buscar_excel():
        """El más reciente entre el archivo configurado (OneDrive) y los 'Detalle…Despachos*' de Descargas (con espacios o guiones)."""
        import glob
        c = cfg()
        cands = [c["excel_despachos"]] if c["excel_despachos"] and os.path.exists(c["excel_despachos"]) else []
        for carpeta in (os.path.join(os.path.expanduser("~"), "Downloads"), os.path.join(os.path.expanduser("~"), "Descargas")):
            cands += glob.glob(os.path.join(carpeta, "Detalle*Despachos*.xls*"))
        cands = [p for p in cands if not os.path.basename(p).startswith("~$")]
        return max(cands, key=os.path.getmtime) if cands else ""

    def leer(self):
        c = cfg()
        path = self._buscar_excel()
        if not path:
            path = filedialog.askopenfilename(title="Excel de despachos (Detalle de Carga)",
                                              filetypes=[("Excel", "*.xlsx *.xlsm")])
            if not path:
                return
            c["excel_despachos"] = path
            save_config(config)
        if not self.recargar_hoja():
            return
        try:
            self._ocupado("Leyendo el Excel de despachos…")
            self.despachos, self.vida_util_pl = leer_despachos(path)
        except Exception as e:
            logging.exception("Error leyendo despachos")
            messagebox.showerror("Excel de despachos", f"No se pudo leer el archivo:\n{path}\n\n{e}\n\n"
                                 "Si está abierto y bloqueado por OneDrive, espera a que sincronice.")
            return
        finally:
            self._libre()
        # fechas corregidas a mano
        for d in self.despachos:
            k = self._clave_despacho(d)
            if k in c["fechas_corregidas"]:
                d["fecha_pallet"] = dt.datetime.strptime(c["fechas_corregidas"][k], "%d-%m-%Y").date()
                d["problema"] = ""
        # aprender del Registro lo que aún no se conoce (no pisa lo ya confirmado)
        self.excel_usado = (path, dt.datetime.fromtimestamp(os.path.getmtime(path)))
        aprendidos = aprender_de_registro(self.despachos, self.datos["registro"])
        nuevos_aprendidos = {k: v for k, v in aprendidos.items()
                             if k not in c["aprendidos"] and k not in c["ignorados"]}
        if nuevos_aprendidos:
            c["aprendidos"].update(nuevos_aprendidos)
            save_config(config)
        c["dias_atras"] = int(self.var_dias.get() or 45)
        self.calcular()

    def _clave_despacho(self, d):
        return f"{d.get('hoja')}|{d.get('fila')}|{d.get('pallet')}|{d.get('producto')}"

    def calcular(self):
        desde = dt.date.today() - dt.timedelta(days=int(self.var_dias.get() or 45))
        self.nuevos, self.por_confirmar, self.problemas = calcular_nuevos(
            self.despachos, self._mapeador(), self.datos["registro"], self.datos["maestro"],
            self.vida_util_pl, desde=desde)
        self.tree_nuevos.delete(*self.tree_nuevos.get_children())
        for i, n in enumerate(self.nuevos):
            self.tree_nuevos.insert("", tk.END, iid=str(i), values=(
                n["material"], n["nombre"], n["lote"], n["fabricacion"], n["caducidad"], n["pallets"]))
        partes = [f"{len(self.nuevos)} lote(s) nuevo(s) para el Registro"]
        self.btn_confirmar.pack_forget()
        self.btn_fechas.pack_forget()
        if self.por_confirmar:
            partes.append(f"{len(self.por_confirmar)} producto(s) sin material")
            self.btn_confirmar.config(text=f"⚠ Confirmar productos ({len(self.por_confirmar)})")
            self.btn_confirmar.pack(side=tk.LEFT, padx=(12, 0))
        if self.problemas:
            partes.append(f"{len(self.problemas)} pallet(s) con fecha a revisar")
            self.btn_fechas.config(text=f"⚠ Fechas a revisar ({len(self.problemas)})")
            self.btn_fechas.pack(side=tk.LEFT, padx=(6, 0))
        usado = getattr(self, "excel_usado", None)
        origen = f"  ·  Excel: {os.path.basename(usado[0])} ({usado[1]:%d-%m %H:%M})" if usado else ""
        self.lbl_resumen.config(text=" · ".join(partes) + f"  (desde {fmt_fecha(desde)}){origen}")
        self.btn_agregar.config(state=tk.NORMAL if self.nuevos else tk.DISABLED)

    def agregar_al_registro(self):
        sel = self.tree_nuevos.selection()
        filas = [self.nuevos[int(i)] for i in sel] if sel else list(self.nuevos)
        if not filas:
            return
        if not messagebox.askyesno("Agregar al Registro",
                                   f"¿Agregar {len(filas)} lote(s) al Registro de la hoja de Google?"):
            return
        try:
            self._ocupado("Agregando al Registro…")
            n = self._puente().agregar_registro(filas)
        except ErrorPuente as e:
            messagebox.showerror("Google Sheets", str(e))
            return
        finally:
            self._libre()
        messagebox.showinfo("Registro", f"Se agregaron {n} lote(s) al Registro.")
        self.recargar_hoja()
        self.calcular()

    def _llenar_pendientes(self):
        self.tree_pend.delete(*self.tree_pend.get_children())
        pend = [r for r in self.datos["registro"] if (r.get("coa_disponible") or "").lower() not in ("si", "sí")]
        self._pendientes = pend
        for i, r in enumerate(pend):
            self.tree_pend.insert("", tk.END, iid=str(i), values=(
                r["material"], r["nombre"], r["lote"], r["fabricacion"], r.get("micro", ""),
                r.get("coa_disponible", ""), r.get("apto", "")))

    # ------------------------------------------------------------------ diálogos
    def confirmar_productos(self):
        if not self.por_confirmar:
            return
        dlg = ConfirmarProductosDialog(self.root, self.por_confirmar, self.datos["maestro"], self)
        self.root.wait_window(dlg)
        if dlg.cambios:
            save_config(config)
            self.calcular()

    def revisar_fechas(self):
        dlg = FechasDialog(self.root, self.problemas)
        self.root.wait_window(dlg)
        if dlg.corregidas:
            c = cfg()
            for d, fecha in dlg.corregidas:
                c["fechas_corregidas"][self._clave_despacho(d)] = fmt_fecha(fecha)
                d["fecha_pallet"], d["problema"] = fecha, ""
            save_config(config)
            self.calcular()

    def abrir_configuracion(self):
        ConfigNacionalDialog(self.root, self)

    def abrir_maestro(self):
        if self.datos is None and not self.recargar_hoja():
            return
        MaestroDialog(self.root, self)

    def nuevo_producto(self, nombre_sugerido=""):
        """Abre el formulario de producto nuevo. Devuelve el material guardado o None."""
        if self.datos is None and not self.recargar_hoja():
            return None
        dlg = ProductoDialog(self.root, self, {"nombre": nombre_sugerido,
                                               "formato": formato_desde_nombre(nombre_sugerido),
                                               "vida_util": 24})
        self.root.wait_window(dlg)
        return dlg.guardado

    def guardar_producto(self, producto):
        self._puente().guardar_producto(producto)
        self.recargar_hoja(silencioso=True)

    def emitir(self):
        sel = self.tree_pend.selection()
        if not sel:
            messagebox.showinfo("Emitir COA", "Selecciona un lote de la lista de pendientes.")
            return
        fila = self._pendientes[int(sel[0])]
        prod = self._maestro_ix().get(str(fila["material"]))
        if not prod:
            messagebox.showwarning("Emitir COA", f"El material {fila['material']} no está en el Maestro de Productos.")
            return
        if not os.path.exists(cfg()["plantilla"]):
            messagebox.showwarning("Plantilla", "Falta la plantilla del COA Nacional. Configúrala en "
                                   "'⚙ Conexión y archivos'.")
            return
        dlg = EmitirCOADialog(self.root, self, fila, prod)
        self.root.wait_window(dlg)
        if dlg.subido:
            self.recargar_hoja(silencioso=True)


# ======================================================================
# CONFIGURACIÓN
# ======================================================================

class ConfigNacionalDialog(tk.Toplevel):
    def __init__(self, parent, tab):
        super().__init__(parent)
        self.title("COA Nacional — conexión y archivos")
        self.transient(parent)
        self.tab = tab
        c = cfg()
        self.vars = {k: tk.StringVar(value=str(c.get(k, ""))) for k in
                     ("url", "clave", "excel_despachos", "plantilla", "carpeta_salida")}
        filas = [
            ("URL del Apps Script (…/exec)", "url", None),
            ("Clave", "clave", None),
            ("Excel de despachos (OneDrive)", "excel_despachos", "archivo_xlsx"),
            ("Plantilla COA Nacional (.docx)", "plantilla", "archivo_docx"),
            ("Carpeta local de COAs nacionales", "carpeta_salida", "carpeta"),
        ]
        fr = ttk.Frame(self, padding=12)
        fr.pack(fill=tk.BOTH, expand=True)
        fr.columnconfigure(1, weight=1)
        for i, (lbl, k, tipo) in enumerate(filas):
            ttk.Label(fr, text=lbl + ":").grid(row=i, column=0, sticky=tk.W, pady=4)
            ttk.Entry(fr, textvariable=self.vars[k], width=70, show="•" if k == "clave" else "").grid(
                row=i, column=1, sticky=tk.EW, padx=6)
            if tipo:
                ttk.Button(fr, text="…", width=3, command=lambda k=k, t=tipo: self._elegir(k, t)).grid(row=i, column=2)
        ttk.Label(fr, text="Si la carpeta local queda vacía, se usa la carpeta de destino del Generador + '/Nacional'.",
                  font=("Segoe UI", 8, "italic")).grid(row=len(filas), column=0, columnspan=3, sticky=tk.W)
        b = ttk.Frame(fr)
        b.grid(row=len(filas) + 1, column=0, columnspan=3, sticky=tk.EW, pady=(10, 0))
        ttk.Button(b, text="Probar conexión", command=self._probar).pack(side=tk.LEFT)
        ttk.Button(b, text="Crear plantilla desde logo y firma…", command=self._crear_plantilla).pack(side=tk.LEFT, padx=6)
        ttk.Button(b, text="Guardar", style="Accent.TButton", command=self._guardar).pack(side=tk.RIGHT)
        ttk.Button(b, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 820, 300)
        self.grab_set()

    def _elegir(self, k, tipo):
        if tipo == "carpeta":
            p = filedialog.askdirectory(parent=self)
        else:
            ext = "*.xlsx *.xlsm" if tipo == "archivo_xlsx" else "*.docx"
            p = filedialog.askopenfilename(parent=self, filetypes=[("Archivo", ext)])
        if p:
            self.vars[k].set(p)

    def _probar(self):
        try:
            d = PuenteSheets(self.vars["url"].get(), self.vars["clave"].get()).leer()
            messagebox.showinfo("Conexión", f"✔ Conectado.\n\nRegistro: {len(d['registro'])} lotes\n"
                                f"Maestro: {len(d['maestro'])} productos\n"
                                f"Plantillas de defectos: {len(d['defectos'])}\n"
                                f"Formatos micro: {len(d['micro'])}", parent=self)
        except ErrorPuente as e:
            messagebox.showerror("Conexión", str(e), parent=self)

    def _crear_plantilla(self):
        logo = filedialog.askopenfilename(parent=self, title="Logo (PNG, opcional)", filetypes=[("Imagen", "*.png *.jpg")])
        firma = filedialog.askopenfilename(parent=self, title="Firma (PNG, opcional)", filetypes=[("Imagen", "*.png *.jpg")])
        destino = self.vars["plantilla"].get() or os.path.join(APP_DIR, "plantillas_nacional", "COA_Nacional.docx")
        crear_plantilla(destino, logo or None, firma or None)
        self.vars["plantilla"].set(destino)
        if messagebox.askyesno("Plantilla", f"Plantilla creada:\n{destino}\n\n¿Abrirla en Word para revisarla?", parent=self):
            _abrir(destino)

    def _guardar(self):
        c = cfg()
        for k, v in self.vars.items():
            c[k] = v.get().strip()
        save_config(config)
        self.tab._estado_conexion()
        self.destroy()


# ======================================================================
# CONFIRMAR PRODUCTOS / FECHAS
# ======================================================================

class ConfirmarProductosDialog(tk.Toplevel):
    """Asigna material a los nombres nuevos de la planilla (se recuerda para la próxima)."""

    def __init__(self, parent, por_confirmar, maestro, tab):
        super().__init__(parent)
        self.title("Confirmar productos de la planilla de despachos")
        self.transient(parent)
        self.tab, self.maestro, self.cambios = tab, maestro, False
        ttk.Label(self, text="Asigna el material de tu Maestro a cada nombre. Se recordará para las próximas cargas.",
                  font=("Segoe UI", 9, "bold")).pack(anchor=tk.W, padx=12, pady=(12, 6))
        cont = ttk.Frame(self)
        cont.pack(fill=tk.BOTH, expand=True, padx=12)
        canvas = tk.Canvas(cont, highlightthickness=0, height=120, bg=parent.winfo_toplevel().cget("bg"))
        sb = ttk.Scrollbar(cont, orient="vertical", command=canvas.yview)
        body = ttk.Frame(canvas)
        body.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=body, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        opciones_base = [f"{p['material']} — {p['nombre']}" for p in maestro]
        self.filas = []
        for i, (nombre, cands) in enumerate(sorted(por_confirmar.items())):
            ttk.Label(body, text=nombre, width=46, anchor="w").grid(row=i, column=0, sticky=tk.W, pady=2)
            ranked = [f"{m} — {n}" for s, m, n in cands]
            valores = [NO_LLEVA, NUEVO] + ranked + [o for o in opciones_base if o not in ranked]
            sugerido = ranked[0] if cands and cands[0][0] >= 0.6 else ""
            var = tk.StringVar(value=sugerido)
            cb = ttk.Combobox(body, textvariable=var, values=valores, width=58, state="readonly")
            cb.grid(row=i, column=1, padx=6, pady=2)
            self.filas.append((nombre, var))
        b = ttk.Frame(self)
        b.pack(fill=tk.X, padx=12, pady=10)
        ttk.Label(b, text="Las sugerencias vienen preseleccionadas: revisa y corrige antes de guardar.",
                  font=("Segoe UI", 8, "italic")).pack(side=tk.LEFT)
        ttk.Button(b, text="Guardar", style="Accent.TButton", command=self._guardar).pack(side=tk.RIGHT)
        ttk.Button(b, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 1000, max(260, min(150 + 32 * len(self.filas), 640)))
        self.grab_set()

    def _guardar(self):
        c = cfg()
        for nombre, var in self.filas:
            v = var.get()
            if not v:
                continue
            k = clave_nombre(nombre)
            if v == NO_LLEVA:
                c["aprendidos"].pop(k, None)
                if k not in c["ignorados"]:
                    c["ignorados"].append(k)
            elif v == NUEVO:
                mat = self.tab.nuevo_producto(nombre)
                if mat:
                    c["aprendidos"][k] = mat
                    if k in c["ignorados"]:
                        c["ignorados"].remove(k)
            else:
                c["aprendidos"][k] = v.split(" — ")[0].strip()
                if k in c["ignorados"]:
                    c["ignorados"].remove(k)
            self.cambios = True
        self.destroy()


class FechasDialog(tk.Toplevel):
    def __init__(self, parent, problemas):
        super().__init__(parent)
        self.title("Pallets con fecha a revisar")
        self.transient(parent)
        self.corregidas = []
        ttk.Label(self, text="Escribe la fecha de fabricación correcta (dd-mm-aaaa) o deja en blanco para omitir.",
                  font=("Segoe UI", 9, "bold")).pack(anchor=tk.W, padx=12, pady=(12, 6))
        body = ttk.Frame(self)
        body.pack(fill=tk.BOTH, expand=True, padx=12)
        for j, h in enumerate(("Fila", "Pallet", "Producto", "En la planilla", "Problema", "Fecha correcta")):
            ttk.Label(body, text=h, font=("Segoe UI", 8, "bold")).grid(row=0, column=j, sticky=tk.W, padx=3)
        self.vars = []
        for i, d in enumerate(problemas[:60], start=1):
            orig = d.get("fecha_original")
            orig = orig.strftime("%d-%m-%Y") if hasattr(orig, "strftime") else str(orig or "")
            for j, v in enumerate((d.get("fila"), d.get("pallet"), d["producto"][:40], orig, d["problema"][:45])):
                ttk.Label(body, text=str(v or "")).grid(row=i, column=j, sticky=tk.W, padx=3)
            var = tk.StringVar(value=fmt_fecha(d["fecha_pallet"]) if d.get("fecha_pallet") else "")
            ttk.Entry(body, textvariable=var, width=12).grid(row=i, column=5, padx=3)
            self.vars.append((d, var))
        b = ttk.Frame(self)
        b.pack(fill=tk.X, padx=12, pady=10)
        ttk.Button(b, text="Guardar", style="Accent.TButton", command=self._guardar).pack(side=tk.RIGHT)
        ttk.Button(b, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 1050, max(220, min(160 + 28 * len(self.vars), 650)))
        self.grab_set()

    def _guardar(self):
        from coa_nacional_data import normalizar_fecha
        malas = []
        for d, var in self.vars:
            txt = var.get().strip()
            if not txt:
                continue
            f = normalizar_fecha(txt, referencia=d.get("fecha_carga"))
            if f:
                self.corregidas.append((d, f))
            else:
                malas.append(txt)
        if malas:
            messagebox.showwarning("Fechas", "No se entendieron estas fechas:\n" + "\n".join(malas), parent=self)
            self.corregidas = []
            return
        self.destroy()


# ======================================================================
# MAESTRO DE PRODUCTOS
# ======================================================================

class MaestroDialog(tk.Toplevel):
    def __init__(self, parent, tab):
        super().__init__(parent)
        self.title("Maestro de Productos (hoja de Google)")
        self.transient(parent)
        self.tab = tab
        top = ttk.Frame(self, padding=(10, 10, 10, 4))
        top.pack(fill=tk.X)
        ttk.Label(top, text="🔍").pack(side=tk.LEFT)
        self.buscar = tk.StringVar()
        ttk.Entry(top, textvariable=self.buscar, width=40).pack(side=tk.LEFT, padx=4)
        self.solo_incompletos = tk.BooleanVar(value=False)
        ttk.Checkbutton(top, text="Solo sin límites", variable=self.solo_incompletos,
                        command=self._llenar).pack(side=tk.LEFT, padx=8)
        cols = ("Material", "Producto", "Formato", "Vida útil", "Brix", "pH", "Defectos", "Micro")
        fr = ttk.Frame(self)
        fr.pack(fill=tk.BOTH, expand=True, padx=10)
        self.tree = ttk.Treeview(fr, columns=cols, show="headings", height=16)
        for c, w in zip(cols, (85, 300, 75, 65, 70, 70, 110, 140)):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=w, anchor="w" if c == "Producto" else "center")
        sb = ttk.Scrollbar(fr, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<Double-1>", lambda e: self._editar())
        b = ttk.Frame(self, padding=10)
        b.pack(fill=tk.X)
        ttk.Button(b, text="➕ Producto nuevo", command=self._nuevo).pack(side=tk.LEFT)
        ttk.Button(b, text="✏ Editar", command=self._editar).pack(side=tk.LEFT, padx=6)
        ttk.Button(b, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT)
        self.buscar.trace_add("write", lambda *a: self._llenar())
        self._llenar()
        _centrar(self, parent, 1000, 500)

    def _llenar(self):
        self.tree.delete(*self.tree.get_children())
        terms = self.buscar.get().lower().split()
        for p in self.tab.datos["maestro"]:
            txt = f"{p['material']} {p['nombre']}".lower()
            if not all(t in txt for t in terms):
                continue
            incompleto = p.get("brix_min") is None and p.get("ph_min") is None or not p.get("plantilla_defectos")
            if self.solo_incompletos.get() and not incompleto:
                continue
            rango = lambda a, b: f"{a:g}-{b:g}" if a is not None and b is not None else "—"
            self.tree.insert("", tk.END, iid=p["material"], values=(
                p["material"], p["nombre"], p.get("formato") or formato_desde_nombre(p["nombre"]),
                p.get("vida_util") or "—", rango(p.get("brix_min"), p.get("brix_max")),
                rango(p.get("ph_min"), p.get("ph_max")), p.get("plantilla_defectos") or "—",
                p.get("formato_micro") or "—"))

    def _editar(self):
        sel = self.tree.selection()
        if not sel:
            return
        p = self.tab._maestro_ix().get(sel[0])
        dlg = ProductoDialog(self, self.tab, dict(p), editando=True)
        self.wait_window(dlg)
        self._llenar()

    def _nuevo(self):
        dlg = ProductoDialog(self, self.tab, {"vida_util": 24})
        self.wait_window(dlg)
        self._llenar()


class ProductoDialog(tk.Toplevel):
    CAMPOS = [("material", "N° Material"), ("nombre", "Denominación del producto"), ("formato", "Formato (ej. 10 x 1 kg)"),
              ("vida_util", "Vida útil (meses)"), ("brix_min", "Brix mín"), ("brix_max", "Brix máx"),
              ("ph_min", "pH mín"), ("ph_max", "pH máx")]

    def __init__(self, parent, tab, producto, editando=False):
        super().__init__(parent)
        self.title("Editar producto" if editando else "Producto nuevo")
        self.transient(parent)
        self.tab, self.guardado = tab, None
        fr = ttk.Frame(self, padding=12)
        fr.pack(fill=tk.BOTH, expand=True)
        self.vars = {}
        for i, (k, lbl) in enumerate(self.CAMPOS):
            ttk.Label(fr, text=lbl + ":").grid(row=i, column=0, sticky=tk.W, pady=3)
            v = producto.get(k)
            v = "" if v is None else (f"{v:g}" if isinstance(v, float) else str(v))
            self.vars[k] = tk.StringVar(value=v)
            e = ttk.Entry(fr, textvariable=self.vars[k], width=50 if k == "nombre" else 16)
            e.grid(row=i, column=1, sticky=tk.W, padx=6)
            if k == "material" and editando:
                e.config(state="readonly")
        n = len(self.CAMPOS)
        defectos = sorted(tab.datos.get("defectos", {}).keys())
        micro = sorted(tab.datos.get("micro", {}).keys())
        ttk.Label(fr, text="Plantilla de defectos:").grid(row=n, column=0, sticky=tk.W, pady=3)
        self.vars["plantilla_defectos"] = tk.StringVar(value=producto.get("plantilla_defectos") or (defectos[0] if defectos else ""))
        ttk.Combobox(fr, textvariable=self.vars["plantilla_defectos"], values=defectos, width=30).grid(row=n, column=1, sticky=tk.W, padx=6)
        ttk.Label(fr, text="Formato micro:").grid(row=n + 1, column=0, sticky=tk.W, pady=3)
        self.vars["formato_micro"] = tk.StringVar(value=producto.get("formato_micro") or (micro[0] if micro else ""))
        ttk.Combobox(fr, textvariable=self.vars["formato_micro"], values=micro, width=30).grid(row=n + 1, column=1, sticky=tk.W, padx=6)
        ttk.Label(fr, text="Las plantillas de defectos y formatos micro se editan en sus hojas de Google "
                           "('Plantillas Defectos' y 'Formatos Micro Nacional').",
                  font=("Segoe UI", 8, "italic"), wraplength=480).grid(row=n + 2, column=0, columnspan=2, sticky=tk.W, pady=(6, 0))
        b = ttk.Frame(fr)
        b.grid(row=n + 3, column=0, columnspan=2, sticky=tk.EW, pady=(12, 0))
        ttk.Button(b, text="Guardar en el Maestro", style="Accent.TButton", command=self._guardar).pack(side=tk.RIGHT)
        ttk.Button(b, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        _centrar(self, parent, 640, 440)
        self.grab_set()

    def _guardar(self):
        v = {k: var.get().strip() for k, var in self.vars.items()}
        if not v["material"].isdigit() or not v["nombre"]:
            messagebox.showwarning("Producto", "El N° de material (solo números) y la denominación son obligatorios.", parent=self)
            return

        def num(k):
            if not v[k]:
                return None
            return float(v[k].replace(",", "."))
        try:
            p = {"material": v["material"], "nombre": v["nombre"].upper(),
                 "formato": v["formato"] or formato_desde_nombre(v["nombre"]),
                 "vida_util": int(num("vida_util")) if v["vida_util"] else 24,
                 "brix_min": num("brix_min"), "brix_max": num("brix_max"),
                 "ph_min": num("ph_min"), "ph_max": num("ph_max"),
                 "plantilla_defectos": v["plantilla_defectos"], "formato_micro": v["formato_micro"]}
        except ValueError:
            messagebox.showwarning("Producto", "Vida útil, Brix y pH deben ser números.", parent=self)
            return
        try:
            self.tab.guardar_producto(p)
        except ErrorPuente as e:
            messagebox.showerror("Google Sheets", str(e), parent=self)
            return
        self.guardado = p["material"]
        self.destroy()


# ======================================================================
# EMITIR COA
# ======================================================================

class EmitirCOADialog(tk.Toplevel):
    def __init__(self, parent, tab, fila, producto):
        super().__init__(parent)
        self.title(f"COA Nacional — Lote {fila['lote']}")
        self.transient(parent)
        self.tab, self.fila, self.prod, self.subido = tab, fila, producto, False
        datos = tab.datos
        fr = ttk.Frame(self, padding=12)
        fr.pack(fill=tk.BOTH, expand=True)

        ttk.Label(fr, text=producto["nombre"], font=("Segoe UI", 11, "bold")).grid(row=0, column=0, columnspan=4, sticky=tk.W)
        info = (f"SKU {fila['material']} · Lote {fila['lote']} · Fab. {fila['fabricacion']} · Cad. {fila['caducidad']} · "
                f"Formato {producto.get('formato') or formato_desde_nombre(producto['nombre'])}")
        ttk.Label(fr, text=info, foreground="#21618C").grid(row=1, column=0, columnspan=4, sticky=tk.W, pady=(0, 8))

        # ── Microbiología (revisión manual)
        lf_m = ttk.LabelFrame(fr, text="  Microbiología (revisar)", padding=8)
        lf_m.grid(row=2, column=0, sticky="nsew", padx=(0, 8))
        self.var_fmt_micro = tk.StringVar(value=producto.get("formato_micro") or next(iter(datos["micro"]), ""))
        cb = ttk.Combobox(lf_m, textvariable=self.var_fmt_micro, values=sorted(datos["micro"]), state="readonly", width=30)
        cb.pack(anchor=tk.W)
        cb.bind("<<ComboboxSelected>>", lambda e: self._armar_micro())
        self.lbl_hist = ttk.Label(lf_m, text="", foreground="green", font=("Segoe UI", 8, "italic"))
        self.lbl_hist.pack(anchor=tk.W)
        self.frame_micro = ttk.Frame(lf_m)
        self.frame_micro.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
        self.micro_vars = []
        self._armar_micro()

        # ── Calidad
        lf_c = ttk.LabelFrame(fr, text="  Calidad", padding=8)
        lf_c.grid(row=2, column=1, sticky="nsew")
        self.var_brix, self.var_ph = tk.StringVar(), tk.StringVar()
        r = 0
        for lbl, var, a, b in (("Promedio Brix", self.var_brix, "brix_min", "brix_max"),
                               ("Promedio pH", self.var_ph, "ph_min", "ph_max")):
            lim = (f"{producto[a]:g} – {producto[b]:g}" if producto.get(a) is not None and producto.get(b) is not None
                   else "sin límite")
            ttk.Label(lf_c, text=lbl).grid(row=r, column=0, sticky=tk.W, pady=2)
            e = ttk.Entry(lf_c, textvariable=var, width=10)
            e.grid(row=r, column=1, padx=4)
            ttk.Label(lf_c, text=lim, foreground="#21618C").grid(row=r, column=2, sticky=tk.W)
            var.trace_add("write", lambda *x, e=e, var=var, a=a, b=b: self._chequear(e, var, a, b))
            r += 1
        ttk.Separator(lf_c).grid(row=r, column=0, columnspan=3, sticky=tk.EW, pady=6)
        r += 1
        plantilla = producto.get("plantilla_defectos") or ""
        ttk.Label(lf_c, text=f"Defectos ({plantilla or 'sin plantilla'})", font=("Segoe UI", 8, "bold")).grid(
            row=r, column=0, columnspan=3, sticky=tk.W)
        r += 1
        self.def_vars = []
        for d in datos["defectos"].get(plantilla, []):
            ttk.Label(lf_c, text=d["parametro"]).grid(row=r, column=0, sticky=tk.W, pady=2)
            v = tk.StringVar(value=d.get("defecto", ""))
            ttk.Entry(lf_c, textvariable=v, width=10).grid(row=r, column=1, padx=4)
            ttk.Label(lf_c, text=f"lím. {d['limite']}", foreground="#21618C").grid(row=r, column=2, sticky=tk.W)
            self.def_vars.append((d, v))
            r += 1
        if not self.def_vars:
            ttk.Label(lf_c, text="Asigna una plantilla de defectos al producto en el Maestro.",
                      foreground="#B9770E").grid(row=r, column=0, columnspan=3, sticky=tk.W)

        # ── Declaraciones y decisión
        lf_d = ttk.LabelFrame(fr, text="  Declaración y liberación", padding=8)
        lf_d.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        organico = "ORGANIC" in producto["nombre"].upper() or "ORGANICO" in producto["nombre"].upper()
        self.var_pest = tk.StringVar(value=PESTICIDAS_ORGANICO if organico else PESTICIDAS_DEFECTO)
        ttk.Label(lf_d, text="Pesticidas:").grid(row=0, column=0, sticky=tk.W)
        ttk.Combobox(lf_d, textvariable=self.var_pest, values=[PESTICIDAS_DEFECTO, PESTICIDAS_ORGANICO],
                     width=70).grid(row=0, column=1, sticky=tk.W, padx=4)
        self.var_apto = tk.BooleanVar(value=True)
        ttk.Checkbutton(lf_d, text="Apto para venta", variable=self.var_apto).grid(row=1, column=0, sticky=tk.W, pady=(6, 0))
        ttk.Label(lf_d, text="Observaciones:").grid(row=2, column=0, sticky=tk.W)
        self.var_obs = tk.StringVar(value=fila.get("observaciones", ""))
        ttk.Entry(lf_d, textvariable=self.var_obs, width=72).grid(row=2, column=1, sticky=tk.W, padx=4)

        b = ttk.Frame(fr)
        b.grid(row=4, column=0, columnspan=2, sticky=tk.EW, pady=(10, 0))
        self.lbl_estado = ttk.Label(b, text="")
        self.lbl_estado.pack(side=tk.LEFT)
        ttk.Button(b, text="✅ Generar PDF y subir", style="Accent.TButton", command=self._generar).pack(side=tk.RIGHT)
        ttk.Button(b, text="👁 Vista previa", command=self._preview).pack(side=tk.RIGHT, padx=6)
        ttk.Button(b, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT)
        fr.columnconfigure(0, weight=1)
        fr.columnconfigure(1, weight=1)
        _centrar(self, parent, 980, 640)
        self.grab_set()

    def _armar_micro(self):
        for w in self.frame_micro.winfo_children():
            w.destroy()
        params = self.tab.datos["micro"].get(self.var_fmt_micro.get(), [])
        hist = load_micro_history().get((CLIENTE_NACIONAL.lower(), self._prod_norm(), str(self.fila["lote"])), {})
        self.lbl_hist.config(text=f"✔ Precargado del historial ({hist.get('Fecha', '')})" if hist else "")
        self.micro_vars = []
        for i, p in enumerate(params):
            ttk.Label(self.frame_micro, text=p["parametro"], width=30, anchor="w").grid(row=i, column=0, sticky=tk.W, pady=2)
            v = tk.StringVar(value=hist.get(p["parametro"], p.get("defecto", "")))
            ttk.Entry(self.frame_micro, textvariable=v, width=12).grid(row=i, column=1, padx=4)
            ttk.Label(self.frame_micro, text=p["limite"], foreground="#21618C").grid(row=i, column=2, sticky=tk.W)
            self.micro_vars.append((p, v))
        if not params:
            ttk.Label(self.frame_micro, text="No hay formatos micro en la hoja 'Formatos Micro Nacional'.",
                      foreground="#B9770E").grid(row=0, column=0)

    def _prod_norm(self):
        from coa_storage import normalize_product_name
        return normalize_product_name(self.prod["nombre"])

    def _chequear(self, entry, var, a, b):
        fuera = fuera_de_rango(var.get(), self.prod.get(a), self.prod.get(b))
        entry.configure(foreground="red" if fuera else "black")

    def _datos(self):
        p, f = self.prod, self.fila
        return {
            "nombre": p["nombre"], "sku": str(f["material"]),
            "formato": p.get("formato") or formato_desde_nombre(p["nombre"]),
            "lote": str(f["lote"]), "fabricacion": f["fabricacion"], "caducidad": f["caducidad"],
            "pesticidas": self.var_pest.get().strip() or PESTICIDAS_DEFECTO,
            "micro": [(d["parametro"], d["limite"], v.get().strip()) for d, v in self.micro_vars],
            "calidad": filas_calidad(p, self.var_brix.get().strip(), self.var_ph.get().strip(),
                                     [(d["parametro"], d["limite"], v.get().strip()) for d, v in self.def_vars]),
        }

    def _faltantes(self):
        faltan = [d["parametro"] for d, v in self.micro_vars if not v.get().strip()]
        if self.prod.get("brix_min") is not None and not self.var_brix.get().strip():
            faltan.append("Promedio Brix")
        if self.prod.get("ph_min") is not None and not self.var_ph.get().strip():
            faltan.append("Promedio pH")
        faltan += [d["parametro"] for d, v in self.def_vars if not v.get().strip()]
        return faltan

    def _carpeta(self):
        c = cfg()
        carpeta = c.get("carpeta_salida") or os.path.join(config.get("output_folder") or APP_DIR, "Nacional")
        os.makedirs(carpeta, exist_ok=True)
        return carpeta

    def _preview(self):
        out = os.path.join(tempfile.gettempdir(), f"vista_previa_COA_{self.fila['lote']}.docx")
        llenar_coa_nacional(cfg()["plantilla"], self._datos(), out)
        _abrir(out)

    def _generar(self):
        faltan = self._faltantes()
        if faltan and not messagebox.askyesno("Campos vacíos", "Faltan valores en:\n\n• " + "\n• ".join(faltan[:10]) +
                                              "\n\n¿Generar de todas formas?", parent=self):
            return
        fuera = [lbl for lbl, var, a, b in (("Brix", self.var_brix, "brix_min", "brix_max"), ("pH", self.var_ph, "ph_min", "ph_max"))
                 if fuera_de_rango(var.get(), self.prod.get(a), self.prod.get(b))]
        if fuera and not messagebox.askyesno("Fuera de límite", f"{' y '.join(fuera)} fuera del límite del producto.\n\n"
                                             "¿Generar de todas formas?", parent=self):
            return
        datos = self._datos()
        nombre_pdf = nombre_archivo_coa(datos["lote"], datos["sku"])
        docx_path = os.path.join(self._carpeta(), nombre_pdf.replace(".pdf", ".docx"))
        self.lbl_estado.config(text="Generando Word y PDF…")
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            llenar_coa_nacional(cfg()["plantilla"], datos, docx_path)
            pdf_path = docx_to_pdf(docx_path)
        except Exception as e:
            self.config(cursor="")
            logging.exception("COA nacional")
            messagebox.showerror("COA Nacional", f"No se pudo crear el PDF:\n{e}\n\nEl Word quedó en:\n{docx_path}", parent=self)
            return
        # guardar micro para la próxima (mismo cliente 'Venta Nacional')
        valores = {d["parametro"]: v.get().strip() for d, v in self.micro_vars}
        save_micro_history_record(CLIENTE_NACIONAL, self.prod["nombre"], str(self.fila["lote"]), valores,
                                  {"micro_formats": {}}, formato_nombre=f"Nacional - {self.var_fmt_micro.get()}")
        self.lbl_estado.config(text="Subiendo a Drive y actualizando el Registro…")
        resultado = {}
        # leer los widgets AQUÍ: Tk no se puede tocar desde el hilo de subida
        puente, apto, obs = self.tab._puente(), self.var_apto.get(), self.var_obs.get().strip()

        def _subir():
            try:
                resultado["ok"] = puente.subir_coa(datos["sku"], datos["lote"], pdf_path, apto=apto, observaciones=obs)
            except Exception as e:
                resultado["error"] = e

        hilo = threading.Thread(target=_subir, daemon=True)
        hilo.start()

        def _esperar():
            if hilo.is_alive():
                self.after(200, _esperar)
                return
            self.config(cursor="")
            if "error" in resultado:
                messagebox.showerror("Google", f"El PDF se generó, pero no se pudo subir:\n{resultado['error']}\n\n"
                                     f"Archivo: {pdf_path}", parent=self)
                self.lbl_estado.config(text="PDF generado sin subir.")
                return
            self.subido = True
            if messagebox.askyesno("COA Nacional", f"✔ {nombre_pdf} subido y Registro actualizado.\n\n¿Abrir el PDF?", parent=self):
                _abrir(pdf_path)
            self.destroy()
        _esperar()
