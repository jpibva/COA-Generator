"""Generador COA — ventanas de control: revisión final, comparar PL, pegar micro, buscar lote, lo emitido y respaldos."""
from __future__ import annotations

import os
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import coa3_control as C
import coa3_registro as R
import coa3_tablas as T
import coa_tema as Z

ICONO = {"bloquea": "⛔", "mal": "✖", "aviso": "⚠", "info": "ℹ"}
_ORDEN = ("bloquea", "mal", "aviso", "info")


def _u():
    import coa3_ui
    return coa3_ui


def _abrir_ventana(win, parent, titulo):
    win.title(titulo)
    win.transient(parent.winfo_toplevel())
    win.grab_set()


def _colores(tv):
    for tag, col in (("bloquea", "mal"), ("mal", "mal"), ("aviso", "aviso"), ("ok", "ok"), ("info", "info")):
        tv.tag_configure(tag, foreground=Z.color(col))


def _detalle(parent, tv, texto):
    """Bajo la tabla, el texto completo de la fila elegida (en la tabla se corta)."""
    lb = ttk.Label(parent, wraplength=Z.px(980), justify=tk.LEFT)
    tv.bind("<<TreeviewSelect>>", lambda e: lb.configure(text=texto() if tv.selection() else ""), add="+")
    return lb


# =====================================================================
# REVISIÓN FINAL ANTES DE EMITIR
# =====================================================================

class RevisionDialog(tk.Toplevel):
    """Todo lo que hay que mirar antes de emitir, por producto. Nada se genera hasta apretar Generar."""

    def __init__(self, tab, calcular, generales):
        """calcular() -> [{"producto", "ficha", "obs", "modelo", "num" (de C.numerar), "cambios" (None si no hay copia)}]"""
        super().__init__(tab)
        _abrir_ventana(self, tab, "Revisión final antes de emitir")
        self.tab, self.calcular = tab, calcular
        self.resultado = None
        self.filas = calcular()
        self.emitir = {f["producto"]: not self._bloqueado(f) and f["cambios"] != [] for f in self.filas}
        hay_rev = any(f["num"]["rev"] for f in self.filas)

        bb = ttk.Frame(self)
        bb.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=10)
        self.b_ok = ttk.Button(bb, style="Accent.TButton", command=self._ok)
        self.b_ok.pack(side=tk.RIGHT)
        ttk.Button(bb, text="← Volver a corregir", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        self.lbl_pie = ttk.Label(bb, style="Aviso.TLabel")
        self.lbl_pie.pack(side=tk.LEFT)

        self.v_modo, self.v_motivo = tk.StringVar(value="revision"), tk.StringVar()
        if hay_rev:
            fr = ttk.LabelFrame(self, text=" Ya hay COA emitidos de este embarque ")
            fr.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=(6, 0))
            ttk.Radiobutton(fr, text="Emitir una revisión nueva, que indica a cuál reemplaza", value="revision",
                            variable=self.v_modo, command=self._llenar).grid(row=0, column=0, sticky=tk.W, padx=8, pady=(4, 0))
            ttk.Radiobutton(fr, text="Mantener el número y reemplazar los archivos (solo si todavía no se envió al cliente)",
                            value="mismo", variable=self.v_modo, command=self._llenar).grid(row=1, column=0, sticky=tk.W, padx=8)
            fm = ttk.Frame(fr)
            fm.grid(row=2, column=0, sticky=tk.W, padx=8, pady=(2, 6))
            ttk.Label(fm, text="Motivo (queda en el registro):").pack(side=tk.LEFT)
            ttk.Entry(fm, textvariable=self.v_motivo, width=70).pack(side=tk.LEFT, padx=6)

        for t in generales:
            ttk.Label(self, text="⚠ " + t, style="Aviso.TLabel", wraplength=Z.px(1000), justify=tk.LEFT).pack(
                anchor=tk.W, padx=12, pady=(8, 0))
        ttk.Label(self, text="Clic en la casilla para elegir qué productos emitir.", style="Nota.TLabel").pack(
            anchor=tk.W, padx=12, pady=(8, 2))
        self.tv = _u()._tabla(self, (("s", "Emitir", 50), ("n", "N° COA", 150), ("p", "Producto", 330), ("f", "Ficha", 75),
                                     ("e", "Estado", 330)), min(8 if self.winfo_screenheight() / Z.ESCALA > 800 else 4, max(3, len(self.filas))),
                             "browse", ("p", "e"), padx=12)
        self.tv.master.pack_configure(expand=False)
        _colores(self.tv)
        self.tv.bind("<Button-1>", self._clic)
        self.tv.bind("<space>", lambda e: self._alternar(self.tv.focus()))
        self.tv.bind("<<TreeviewSelect>>", lambda e: self._mostrar())

        nb = self.nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True, padx=12, pady=(8, 0))
        f1, f2, self.f3 = ttk.Frame(nb), ttk.Frame(nb), ttk.Frame(nb)
        nb.add(f1, text="  Observaciones  ")
        nb.add(f2, text="  Límites y resultados  ")
        nb.add(self.f3, text="  Cambios desde lo emitido  ")
        acc = ttk.Frame(f1)
        acc.pack(side=tk.BOTTOM, fill=tk.X, padx=6, pady=6)
        self.b_lim = ttk.Button(acc, text="Actualizar límites a la ficha", command=self._actualizar_limites)
        self.b_ficha = ttk.Button(acc, text="La ficha está bien", command=self._ficha_ok)
        self.to = _u()._tabla(f1, (("i", "", 30), ("t", "Tema", 120), ("d", "Detalle", 820)), 8, "browse", ("d",), padx=6, pady=(6, 0))
        _colores(self.to)
        _detalle(f1, self.to, lambda: self.to.set(self.to.selection()[0], "d")).pack(
            side=tk.BOTTOM, anchor=tk.W, padx=8, pady=(4, 0), before=self.to.master)
        self.tc = _u()._tabla(f2, (("p", "Parámetro", 230), ("l", "Lote", 90), ("s", "Límite", 300), ("r", "Resultado", 160),
                                   ("e", "", 130)), 8, "browse", ("s",), padx=6, pady=6)
        _colores(self.tc)
        self.td = _u()._tabla(self.f3, (("s", "Sección", 170), ("d", "Dato", 180), ("a", "Antes", 300), ("b", "Ahora", 300)),
                              8, "browse", ("a", "b"), padx=6, pady=6)
        self._llenar()
        self.bind("<Escape>", lambda e: self.destroy())
        _u()._centrar(self, tab.winfo_toplevel(), 1080, 700)
        self.tv.focus_set()

    @staticmethod
    def _bloqueado(f):
        return any(o[0] == "bloquea" for o in f["obs"])

    def _numero(self, f):
        n = f["num"]
        rev = n["rev"] + 1 if self.v_modo.get() == "revision" or not n["rev"] else n["rev"]
        return C.numero(n["base"], rev)

    @staticmethod
    def _resumen(f):
        cuenta = {k: sum(1 for o in f["obs"] if o[0] == k) for k in _ORDEN}
        if cuenta["bloquea"]:
            return "⛔ No se puede emitir todavía", "bloquea"
        partes = ([f"✖ {cuenta['mal']} en rojo"] if cuenta["mal"] else []) + ([f"⚠ {cuenta['aviso']} aviso(s)"] if cuenta["aviso"] else [])
        texto = " · ".join(partes) or "✔ Sin observaciones"
        if f["cambios"] == []:
            texto += " · igual al ya emitido"
        return texto, "mal" if cuenta["mal"] else "aviso" if cuenta["aviso"] else "ok"

    def _llenar(self):
        sel = self.tv.selection()
        self.tv.delete(*self.tv.get_children())
        for i, f in enumerate(self.filas):
            texto, tag = self._resumen(f)
            p = f["producto"]
            self.tv.insert("", tk.END, iid=str(i), tags=(tag,), values=(
                "☑" if self.emitir[p] else "☐", self._numero(f) if self.emitir[p] else "—", p, f["ficha"], texto))
        primero = next((i for i, f in enumerate(self.filas) if any(o[0] in ("bloquea", "mal") for o in f["obs"])), 0)
        self.tv.selection_set(sel if sel and self.tv.exists(sel[0]) else str(primero))
        self._pie()

    def _pie(self):
        n = sum(self.emitir.values())
        self.b_ok.configure(text=f"Generar {n} COA" + ("s" if n > 1 else ""), state="normal" if n else "disabled")
        rojos = sum(1 for f in self.filas if self.emitir[f["producto"]] for o in f["obs"] if o[1] == "Fuera de límite")
        self.lbl_pie.configure(text=f"Vas a emitir con {rojos} resultado(s) fuera de límite: quedará anotado en el registro."
                               if rojos else "")

    def _clic(self, e):
        if self.tv.identify_region(e.x, e.y) == "cell" and self.tv.identify_column(e.x) == "#1":
            self._alternar(self.tv.identify_row(e.y))

    def _alternar(self, iid):
        if not iid:
            return "break"
        f = self.filas[int(iid)]
        p = f["producto"]
        if self._bloqueado(f):
            messagebox.showinfo("Revisión", next(o[2] for o in f["obs"] if o[0] == "bloquea"), parent=self)
        else:
            self.emitir[p] = not self.emitir[p]
            self.tv.set(iid, "s", "☑" if self.emitir[p] else "☐")
            self.tv.set(iid, "n", self._numero(f) if self.emitir[p] else "—")
            self._pie()
        return "break"

    def _sel(self):
        return self.filas[int(self.tv.selection()[0])] if self.tv.selection() else None

    def _mostrar(self):
        f = self._sel()
        if not f:
            return
        for tv in (self.to, self.tc, self.td):
            tv.delete(*tv.get_children())
        for o in sorted(f["obs"], key=lambda o: _ORDEN.index(o[0])):
            self.to.insert("", tk.END, tags=(o[0],), values=(ICONO[o[0]], o[1], o[2]))
        if not f["obs"]:
            self.to.insert("", tk.END, tags=("ok",), values=("✔", "", "Sin observaciones."))
        for n, lote, lim, r, mal in C.comparacion(f["modelo"]):
            self.tc.insert("", tk.END, tags=("mal" if mal else "ok" if mal is False else "",), values=(
                n, lote, lim or "—", r or "—", "✖ Fuera de límite" if mal else "✔ Cumple" if mal is False else "Sin comparar"))
        if f["cambios"] is None:
            texto = ("No hay copia guardada del COA anterior: se guardan desde la versión 4.2." if f["num"]["rev"]
                     else "Este producto todavía no se ha emitido.")
            self.td.insert("", tk.END, values=(texto, "", "", ""))
        elif not f["cambios"]:
            self.td.insert("", tk.END, values=("Sin cambios", "", "", ""))
        else:
            for x in f["cambios"]:
                self.td.insert("", tk.END, values=x)
        self.nb.tab(self.f3, text=f"  Cambios desde lo emitido{f' ({len(f['cambios'])})' if f['cambios'] else ''}  ")
        for b, ver in ((self.b_lim, f["distintos"]), (self.b_ficha, any(o[1] == "Ficha dudosa" for o in f["obs"]))):
            b.pack_forget()
            if ver:
                b.pack(side=tk.LEFT, padx=(0, 6))
        for tv in (self.to, self.tc, self.td):
            Z.rayas(tv)

    def _recalcular(self):
        self.filas = self.calcular()
        for f in self.filas:
            if self._bloqueado(f):
                self.emitir[f["producto"]] = False
        self._llenar()
        self._mostrar()

    def _actualizar_limites(self):
        f = self._sel()
        if f:
            self.tab.actualizar_limites([f["producto"]], self)
            self._recalcular()

    def _ficha_ok(self):
        f = self._sel()
        if f:
            C.ficha_confirmada(self.tab.store, f["producto"], f["ficha"])
            self._recalcular()

    def _ok(self):
        elegidos = [f for f in self.filas if self.emitir[f["producto"]]]
        self.resultado = {"filas": elegidos, "modo": self.v_modo.get(), "motivo": self.v_motivo.get().strip()}
        self.destroy()


# =====================================================================
# COMPARAR LOTES (PL nuevo contra lo que había)
# =====================================================================

class CompararDialog(tk.Toplevel):
    """Diferencias de lotes entre dos fuentes. Se elige, por producto, cuál queda."""

    def __init__(self, parent, difs, antes, ahora, explicacion):
        super().__init__(parent)
        _abrir_ventana(self, parent, "Diferencias en los lotes")
        self.usar_nuevo = None           # productos que quedan con lo nuevo (None = canceló)
        self.antes, self.ahora = antes, ahora
        self.productos = list(dict.fromkeys(d[0] for d in difs))
        self.nuevo = dict.fromkeys(self.productos, True)
        ttk.Label(self, text=explicacion, wraplength=Z.px(900), justify=tk.LEFT).pack(anchor=tk.W, padx=12, pady=(10, 4))
        bb = ttk.Frame(self)
        bb.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=10)
        ttk.Button(bb, text="Cambiar cuál se usa", command=self._cambiar).pack(side=tk.LEFT)
        ttk.Button(bb, style="Accent.TButton", text="Aceptar", command=self._ok).pack(side=tk.RIGHT)
        marco = ttk.Frame(self)
        marco.pack(fill=tk.BOTH, expand=True, padx=12)
        tv = self.tv = ttk.Treeview(marco, columns=("d", "a", "b", "u"), height=6)
        for c, t, w in (("#0", "Producto / lote", 340), ("d", "Dato", 110), ("a", antes, 150), ("b", ahora, 150), ("u", "Se usa", 130)):
            tv.heading(c, text=t)
            tv.column(c, width=Z.px(w), anchor=tk.W, stretch=c == "#0")
        sb = ttk.Scrollbar(marco, orient=tk.VERTICAL, command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        tv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        for i, p in enumerate(self.productos):
            tv.insert("", tk.END, iid=f"p{i}", text=p, open=True, values=("", "", "", ahora))
            for _, lote, dato, a, b in (d for d in difs if d[0] == p):
                tv.insert(f"p{i}", tk.END, text=lote or "—", values=(dato, a, b, ""))
        tv.selection_set("p0")
        tv.bind("<Double-1>", lambda e: (self._cambiar(), "break")[1])
        self.bind("<Escape>", lambda e: self.destroy())
        _u()._centrar(self, parent.winfo_toplevel(), 940, 480)

    def _cambiar(self):
        if self.tv.selection():
            iid = self.tv.parent(self.tv.selection()[0]) or self.tv.selection()[0]
            p = self.productos[int(iid[1:])]
            self.nuevo[p] = not self.nuevo[p]
            self.tv.set(iid, "u", self.ahora if self.nuevo[p] else self.antes)

    def _ok(self):
        self.usar_nuevo = {p for p, n in self.nuevo.items() if n}
        self.destroy()


# =====================================================================
# PEGAR MICRO DESDE EXCEL
# =====================================================================

class PegarMicroDialog(tk.Toplevel):
    def __init__(self, parent, productos, formatos, actual):
        super().__init__(parent)
        _abrir_ventana(self, parent, "Pegar microbiología desde Excel")
        self.productos, self.formatos, self.actual = productos, formatos, actual
        self.cambios, self.resultado = {}, None
        ttk.Label(self, text="En Excel selecciona la tabla con sus títulos (Lote, TPC, Levaduras, Mohos…), cópiala y pégala aquí. "
                             "Los lotes pueden ir hacia abajo o hacia el lado. Las celdas vacías no tocan nada.",
                  wraplength=Z.px(900), justify=tk.LEFT).pack(anchor=tk.W, padx=12, pady=(10, 4))
        bb = ttk.Frame(self)
        bb.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=10)
        self.b_ok = ttk.Button(bb, style="Accent.TButton", text="Usar estos resultados", command=self._ok, state="disabled")
        self.b_ok.pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cancelar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        self.lbl_n = ttk.Label(bb, style="Info.TLabel")
        self.lbl_n.pack(side=tk.LEFT)
        f = ttk.Frame(self)
        f.pack(fill=tk.X, padx=12)
        self.txt = tk.Text(f, height=6, wrap=tk.NONE, undo=True, font=("Consolas", 9), bg=Z.color("campo"), fg=Z.color("campo_fg"),
                           insertbackground=Z.color("campo_fg"), relief="solid", bd=1)
        self.txt.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(f, text="📋 Pegar", command=self._pegar).pack(side=tk.LEFT, padx=(6, 0), anchor=tk.N)
        self.lbl_av = ttk.Label(self, style="Aviso.TLabel", wraplength=Z.px(900), justify=tk.LEFT)
        self.lbl_av.pack(anchor=tk.W, padx=12, pady=(6, 2))
        ttk.Label(self, text="Así se va a cargar (revísalo antes de aceptar):", style="Nota.TLabel").pack(anchor=tk.W, padx=12)
        self.tv = _u()._tabla(self, (("p", "Producto", 270), ("l", "Lote", 90), ("v", "Resultados", 560)), 10, "browse", ("v",),
                              padx=12)
        _detalle(self, self.tv, lambda: self.tv.set(self.tv.selection()[0], "v")).pack(anchor=tk.W, padx=12, pady=(4, 0))
        self.txt.bind("<KeyRelease>", lambda e: self._leer())
        self.txt.bind("<<Paste>>", lambda e: self.after(10, self._leer), add="+")
        self.bind("<Escape>", lambda e: self.destroy())
        _u()._centrar(self, parent, 960, 620)
        try:
            if "\t" in self.clipboard_get():
                self._pegar()
        except tk.TclError:
            pass
        self.txt.focus_set()

    def _pegar(self):
        try:
            texto = self.clipboard_get()
        except tk.TclError:
            return
        self.txt.delete("1.0", tk.END)
        self.txt.insert("1.0", texto)
        self._leer()

    def _leer(self):
        self.tv.delete(*self.tv.get_children())
        texto = self.txt.get("1.0", tk.END)
        self.cambios, avisos, no_rec = C.leer_pegado(texto, self.productos, self.formatos, self.actual) if texto.strip() else ({}, [], [])
        if no_rec:
            avisos.append("Columnas que no reconocí y no se usan: " + ", ".join(no_rec))
        nombres = {}
        for f in self.formatos.values():
            for p in f.get("parametros", []):
                nombres[p["clave"]] = p["nombre"]
                nombres.update({f"{p['clave']}_n{i}": f"{p['nombre']} n{i}" for i in range(1, 6)})
        for (p, l), v in self.cambios.items():
            self.tv.insert("", tk.END, values=(p, l, "  ·  ".join(f"{nombres.get(k, k)}: {x}" for k, x in v.items())))
        self.lbl_av.configure(text="\n".join("⚠ " + a for a in avisos[:6]) + (f"\n… y {len(avisos) - 6} más" if len(avisos) > 6 else ""))
        n = sum(len(v) for v in self.cambios.values())
        self.lbl_n.configure(text=f"{n} resultado(s) para {len(self.cambios)} lote(s)" if n else "")
        self.b_ok.configure(state="normal" if n else "disabled")
        Z.rayas(self.tv)

    def _ok(self):
        self.resultado = self.cambios
        self.destroy()


# =====================================================================
# BUSCAR UN LOTE
# =====================================================================

class BuscarLoteDialog(tk.Toplevel):
    COLS = (("Lote", 80), ("Estado", 130), ("N° COA", 150), ("Fecha", 130), ("Cliente", 190), ("Embarque", 85), ("PO", 80),
            ("Producto", 280), ("Cajas del lote", 95))

    def __init__(self, parent):
        super().__init__(parent)
        _abrir_ventana(self, parent, "Buscar un lote")
        try:
            self.registro = R.leer_registro()
        except Exception as e:
            self.registro = []
            messagebox.showwarning("Registro", f"No se pudo leer el registro, solo busco en borradores:\n{e}", parent=parent)
        self.borradores = [d for d in (R.leer_borrador(c) for c, _ in R.listar_borradores()) if d]
        fb = ttk.Frame(self)
        fb.pack(fill=tk.X, padx=12, pady=(10, 2))
        self.q, self.hallados = tk.StringVar(), []
        e = _u()._buscador(fb, self.q, self._llenar)
        self.lbl = ttk.Label(fb, style="Info.TLabel")
        self.lbl.pack(side=tk.LEFT, padx=10)
        ttk.Label(self, text="Escribe el lote completo, o varios separados por espacio. Busca en los COA emitidos con este "
                             "generador y en los borradores; no incluye los del generador anterior.",
                  style="Nota.TLabel").pack(anchor=tk.W, padx=12, pady=(0, 6))
        self.tv = _u()._tabla(self, [(c, c, w) for c, w in self.COLS], 14, "browse", ("Cliente", "Producto"), padx=12)
        _colores(self.tv)
        T.hacer_ordenable(self.tv, self._llenar)
        bb = ttk.Frame(self)
        bb.pack(fill=tk.X, padx=12, pady=8)
        ttk.Button(bb, text="📄 Abrir COA", command=self._abrir).pack(side=tk.LEFT)
        ttk.Button(bb, text="📗 Guardar en Excel…", command=self._excel).pack(side=tk.LEFT, padx=6)
        ttk.Button(bb, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT)
        _u()._centrar(self, parent.winfo_toplevel(), 1240, 480)
        _u()._atajos_lista(self, e, self.tv, self._abrir)

    def _llenar(self):
        self.tv.delete(*self.tv.get_children())
        self.hallados = C.buscar_lote(self.q.get(), self.registro, self.borradores) if self.q.get().strip() else []
        for i, f in enumerate(self.hallados):
            tag = {"Vigente": "ok", "Reemplazado": ""}.get(f["Estado"], "aviso")
            self.tv.insert("", tk.END, iid=str(i), tags=(tag,), values=[f[c] for c, _ in self.COLS])
        T.reordenar(self.tv)
        vig = [f for f in self.hallados if f["Estado"] == "Vigente"]
        self.lbl.configure(text="" if not self.q.get().strip() else "No aparece en ningún COA ni borrador." if not self.hallados else
                           f"{len({f['N° COA'] for f in vig})} COA vigente(s), {len({f['Cliente'] for f in vig})} cliente(s), "
                           f"{len({f['Embarque'] for f in vig})} embarque(s)")

    def _abrir(self):
        sel = self.tv.selection()
        base = self.hallados[int(sel[0])]["Archivo"] if sel else ""
        if base:
            base = os.path.normpath(base)
            _u()._abrir(self, next((base + x for x in (".pdf", ".docx") if os.path.exists(base + x)), base + ".pdf"), "el COA")

    def _excel(self):
        if not self.hallados:
            return
        ruta = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                            initialfile=f"Trazabilidad lote {self.q.get().strip()[:40]}.xlsx".replace("/", "-"))
        if not ruta:
            return
        from openpyxl import Workbook
        from openpyxl.styles import Font
        wb = Workbook()
        ws = wb.active
        ws.title = "Lotes"
        cab = [c for c, _ in self.COLS] + ["Archivo"]
        ws.append(cab)
        for f in self.hallados:
            ws.append([f[c] for c in cab])
        for c in ws[1]:
            c.font = Font(bold=True)
            ws.column_dimensions[c.column_letter].width = 22
        ws.append([])
        ws.append([f"Generado el {datetime.now():%d-%m-%Y %H:%M} por {R.usuario()}"])
        try:
            wb.save(ruta)
        except OSError as e:
            messagebox.showerror("Excel", f"No se pudo guardar:\n{e}", parent=self)
            return
        _u()._abrir(self, ruta, "el Excel")


# =====================================================================
# QUÉ DECÍA UN COA EMITIDO
# =====================================================================

class EmitidoDialog(tk.Toplevel):
    """Copia exacta de los datos con que se emitió, comparada con el borrador de hoy."""

    def __init__(self, parent, coa_no, copias, actual):
        super().__init__(parent)
        _abrir_ventana(self, parent, f"Qué decía {coa_no}")
        self.copias = copias
        fb = ttk.Frame(self)
        fb.pack(fill=tk.X, padx=12, pady=10)
        ttk.Label(fb, text=f"{coa_no} · emitido:").pack(side=tk.LEFT)
        self.v = tk.StringVar(value=copias[0]["emitido"])
        cb = ttk.Combobox(fb, textvariable=self.v, state="readonly", width=20,
                          values=[c["emitido"] + (f"  ({i + 1})" if i else "") for i, c in enumerate(copias)])
        cb.current(0)
        cb.pack(side=tk.LEFT, padx=6)
        self.lbl = ttk.Label(fb, style="Info.TLabel")
        self.lbl.pack(side=tk.LEFT, padx=8)
        self.actual, self.cb = actual, cb
        cb.bind("<<ComboboxSelected>>", lambda e: self._llenar())
        self.tv = _u()._tabla(self, (("s", "Sección", 180), ("d", "Dato", 200), ("v", "Lo que se emitió", 330),
                                     ("h", "Borrador de hoy (si cambió)", 300)), 16, "browse", ("v", "h"), padx=12)
        _colores(self.tv)
        ttk.Button(self, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT, padx=12, pady=10)
        self.bind("<Escape>", lambda e: self.destroy())
        self._llenar()
        _u()._centrar(self, parent.winfo_toplevel(), 1060, 620)

    def _llenar(self):
        self.tv.delete(*self.tv.get_children())
        m = self.copias[self.cb.current()]["modelo"]
        difs = {(s, d): (a, b) for s, d, a, b in C.diferencias(m, self.actual)} if self.actual else {}
        vistos = set()
        for s, d, v in C.contenido(m):
            vistos.add((s, d))
            self.tv.insert("", tk.END, tags=("aviso",) if (s, d) in difs else (),
                           values=(s, d, v, difs[(s, d)][1] if (s, d) in difs else ""))
        for (s, d), (a, b) in difs.items():
            if (s, d) not in vistos:
                self.tv.insert("", tk.END, tags=("aviso",), values=(s, d, a, b))
        self.lbl.configure(text="No encontré el borrador para comparar." if not self.actual else
                           f"El borrador cambió después de emitir: {len(difs)} dato(s)." if difs else
                           "El borrador de hoy es igual a lo emitido.",
                           style="Aviso.TLabel" if difs else "Info.TLabel")
        Z.rayas(self.tv)


# =====================================================================
# RESPALDOS
# =====================================================================

class RespaldosDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        _abrir_ventana(self, parent, "Respaldos")
        self.restaurado = False
        ttk.Label(self, text="El programa guarda un respaldo por día al abrirse y conserva los últimos 30. "
                             f"Están en la carpeta {os.path.basename(C.DIR_RESPALDOS)}, junto al programa.",
                  style="Nota.TLabel", wraplength=Z.px(600), justify=tk.LEFT).pack(anchor=tk.W, padx=12, pady=(10, 6))
        bb = ttk.Frame(self)
        bb.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=10)
        ttk.Button(bb, text="💾 Respaldar ahora", command=self._ahora).pack(side=tk.LEFT)
        ttk.Button(bb, text="📁 Abrir carpeta", command=lambda: _u()._abrir(self, C.DIR_RESPALDOS, "la carpeta")).pack(side=tk.LEFT, padx=6)
        ttk.Button(bb, style="Accent.TButton", text="Restaurar…", command=self._restaurar).pack(side=tk.RIGHT)
        ttk.Button(bb, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT, padx=6)
        q = ttk.LabelFrame(self, text=" Qué restaurar ")
        q.pack(side=tk.BOTTOM, fill=tk.X, padx=12, pady=(8, 0))
        self.v = {}
        for g, titulo, _ in C.GRUPOS:
            self.v[g] = tk.BooleanVar(value=False)
            ttk.Checkbutton(q, text=titulo, variable=self.v[g]).pack(anchor=tk.W, padx=8, pady=1)
        self.tv = _u()._tabla(self, (("f", "Respaldo", 380), ("t", "Tamaño", 100)), 8, "browse", ("f",), padx=12)
        self._llenar()
        self.bind("<Escape>", lambda e: self.destroy())
        _u()._centrar(self, parent.winfo_toplevel(), 640, 520)

    def _llenar(self):
        self.tv.delete(*self.tv.get_children())
        self.lista = C.listar_respaldos()
        for i, (_, n, t) in enumerate(self.lista):
            self.tv.insert("", tk.END, iid=str(i), values=(n, f"{t / 1e6:.1f} MB"))
        if self.lista:
            self.tv.selection_set("0")
        Z.rayas(self.tv)

    def _ahora(self):
        try:
            C.respaldar("manual")
        except OSError as e:
            messagebox.showerror("Respaldos", f"No se pudo respaldar:\n{e}", parent=self)
        self._llenar()

    def _restaurar(self):
        grupos = [g for g, v in self.v.items() if v.get()]
        if not self.tv.selection() or not grupos:
            messagebox.showinfo("Respaldos", "Elige un respaldo y marca qué quieres restaurar.", parent=self)
            return
        ruta, nombre, _ = self.lista[int(self.tv.selection()[0])]
        titulos = "\n• ".join(t for g, t, _ in C.GRUPOS if g in grupos)
        aviso = ("\n\n⚠ Los COA emitidos después de esa fecha dejarán de aparecer en el registro (los archivos no se tocan)."
                 if "registro" in grupos else "")
        if not messagebox.askyesno("Restaurar", f"Se repondrá lo que había el {nombre}:\n• {titulos}{aviso}\n\n"
                                   "Antes se guarda cómo está todo ahora, por si te arrepientes. Al terminar, el programa se "
                                   "cierra y hay que abrirlo de nuevo.\n\n¿Restaurar?", parent=self, default="no", icon="warning"):
            return
        try:
            n = C.restaurar(ruta, grupos)
        except PermissionError as e:
            messagebox.showerror("Restaurar", f"Un archivo está abierto en otro programa. Ciérralo e intenta otra vez:\n{e}", parent=self)
            return
        except Exception as e:
            messagebox.showerror("Restaurar", f"No se pudo restaurar:\n{e}", parent=self)
            return
        self.restaurado = True
        messagebox.showinfo("Restaurar", f"Listo: {n} archivo(s) repuestos. El programa se cerrará; ábrelo de nuevo.", parent=self)
        self.destroy()
