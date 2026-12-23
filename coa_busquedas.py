"""Ventanas de búsqueda: historial de calidad y COAs emitidos."""

import os
import tkinter as tk
from tkinter import ttk, messagebox

import coa_tema as Z


def _sort_key(valor):
    txt = str(valor or "").strip()
    try:
        return (0, float(txt.replace(",", ".")))
    except ValueError:
        return (1, txt.lower())


class _BuscadorBase(tk.Toplevel):
    """Ventana con buscador multi-palabra y tabla ordenable por columna."""

    def __init__(self, parent, titulo, columnas, anchos, geometry="900x460"):
        super().__init__(parent)
        self.title(titulo)
        w, h = (Z.px(int(x)) for x in geometry.split('x'))
        self.geometry(f"{w}x{h}")
        self.transient(parent)
        self.filas = []        # [(valores_tupla, payload)]

        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=10, pady=(10, 6))
        ttk.Label(top, text="🔍 Buscar:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        entry = ttk.Entry(top, textvariable=self.search_var, width=40)
        entry.pack(side=tk.LEFT, padx=6)
        ttk.Button(top, text="✖ Limpiar", style="Small.TButton",
                   command=lambda: self.search_var.set("")).pack(side=tk.LEFT)
        ttk.Label(top, text="(varias palabras, en cualquier orden)",
                  font=("Segoe UI", 8, "italic")).pack(side=tk.LEFT, padx=6)
        self.count_label = ttk.Label(top, text="")
        self.count_label.pack(side=tk.RIGHT)

        self.body = ttk.Frame(self)
        self.body.pack(fill=tk.BOTH, expand=True, padx=10)
        tframe = ttk.Frame(self.body)
        tframe.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.tree = ttk.Treeview(tframe, columns=columnas, show="headings", height=5)
        for col, ancho in zip(columnas, anchos):
            self.tree.heading(col, text=f"{col} ↕", command=lambda c=col: self._ordenar(c, False))
            self.tree.column(col, width=Z.px(ancho), anchor="w")
        sb = ttk.Scrollbar(tframe, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.btns = ttk.Frame(self)
        self.btns.pack(fill=tk.X, padx=10, pady=10)
        ttk.Button(self.btns, text="Cerrar", command=self.destroy).pack(side=tk.RIGHT)

        self.search_var.trace_add("write", lambda *a: self._filtrar())
        entry.focus_set()

    def cargar(self, filas):
        self.filas = filas
        self._filtrar()

    def _filtrar(self):
        self.tree.delete(*self.tree.get_children())
        terms = self.search_var.get().lower().split()
        n = 0
        for i, (valores, _) in enumerate(self.filas):
            texto = " ".join(str(v or "") for v in valores).lower()
            if all(t in texto for t in terms):
                self.tree.insert("", tk.END, iid=str(i), values=valores)
                n += 1
        self.count_label.config(text=f"{n} resultado(s)")
        hijos = self.tree.get_children()
        if hijos:
            self.tree.selection_set(hijos[0])
            self.tree.focus(hijos[0])

    def _ordenar(self, col, desc):
        data = [(self.tree.set(k, col), k) for k in self.tree.get_children("")]
        data.sort(key=lambda t: _sort_key(t[0]), reverse=desc)
        for idx, (_, k) in enumerate(data):
            self.tree.move(k, "", idx)
        self.tree.heading(col, command=lambda: self._ordenar(col, not desc))

    def seleccionado(self):
        sel = self.tree.selection()
        return self.filas[int(sel[0])][1] if sel else None


class QualityHistoryDialog(_BuscadorBase):
    """Explora Historial_Calidad.json y carga un registro en el producto actual."""

    def __init__(self, parent, history, producto, lotes, on_load):
        super().__init__(parent, f"Historial de Calidad — {producto[:40]}",
                         ("Coincidencia", "Lotes", "Producto", "Cliente", "Formato", "Fecha"),
                         (95, 160, 220, 150, 120, 110), geometry="1080x480")
        self.on_load = on_load
        lotes_set = {str(l) for l in lotes}

        prev = ttk.LabelFrame(self.body, text="Vista previa", padding=6)
        prev.pack(side=tk.RIGHT, fill=tk.Y, padx=(8, 0))
        self.preview = tk.Text(prev, width=38, height=18, font=("Consolas", 8), wrap=tk.WORD,
                               state=tk.DISABLED)
        self.preview.pack(fill=tk.BOTH, expand=True)
        ttk.Button(self.btns, text="✅ Cargar en este producto", style="Accent.TButton",
                   command=self._cargar).pack(side=tk.RIGHT, padx=6)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._preview())
        self.tree.bind("<Double-1>", lambda e: self._cargar())

        filas = []
        for rec in history.values():
            comunes = len(lotes_set & set(rec.get("lotes", [])))
            filas.append(((f"{comunes}/{len(lotes_set)} lotes", ", ".join(rec.get("lotes", [])),
                           rec.get("producto", ""), rec.get("cliente", ""), rec.get("formato", ""),
                           rec.get("fecha", "")), rec, comunes))
        filas.sort(key=lambda t: -t[2])  # más lotes en común primero
        self.cargar([(v, r) for v, r, _ in filas])
        # pre-filtrar por el producto actual
        palabra = next((w for w in producto.split() if len(w) > 4), "")
        if palabra:
            self.search_var.set(palabra.lower())

    def _preview(self):
        rec = self.seleccionado()
        lineas = []
        if rec:
            bp = rec.get("brix_ph", {})
            if "camerican" in bp:
                lineas += [f"{k}: {v}" for k, v in bp["camerican"].items()]
            else:
                lineas += [f"Brix: {bp.get('brix', '')}", f"pH: {bp.get('ph', '')}"]
            lineas.append("")
            defectos = rec.get("defectos", {})
            if "__camerican_matrix__" in defectos:
                for p, fd in defectos["__camerican_matrix__"].items():
                    lineas.append(f"{p}: " + ", ".join(f"{f}={v}" for f, v in fd.items()))
            else:
                lineas += [f"{k}: {v}" for k, v in defectos.items()]
        self.preview.config(state=tk.NORMAL)
        self.preview.delete("1.0", tk.END)
        self.preview.insert(tk.END, "\n".join(lineas))
        self.preview.config(state=tk.DISABLED)

    def _cargar(self):
        rec = self.seleccionado()
        if rec:
            self.on_load(rec)
            self.destroy()


class ShipmentSearchDialog(_BuscadorBase):
    """Busca en Registro_COAs.xlsx y abre el .docx/.pdf generado con doble clic."""

    COLS = ("Fecha Generación", "Embarque", "Cliente", "PO", "Producto", "Lotes", "Cajas Totales",
            "Archivo Generado", "Usuario")

    def __init__(self, parent, registros, carpeta_salida, abrir_archivo):
        super().__init__(parent, "Buscar Embarques / COAs emitidos", self.COLS,
                         (115, 85, 150, 80, 230, 140, 70, 240, 80), geometry="1240x480")
        self.carpeta_salida = carpeta_salida
        self.abrir_archivo = abrir_archivo
        ttk.Button(self.btns, text="📄 Abrir .docx", command=lambda: self._abrir(".docx")).pack(side=tk.RIGHT, padx=6)
        ttk.Button(self.btns, text="📕 Abrir .pdf", command=lambda: self._abrir(".pdf")).pack(side=tk.RIGHT)
        ttk.Button(self.btns, text="📂 Abrir carpeta", command=self._abrir_carpeta).pack(side=tk.RIGHT, padx=6)
        self.tree.bind("<Double-1>", lambda e: self._abrir(".docx"))
        self.cargar([(tuple(r.get(c, "") for c in self.COLS), r) for r in registros])

    def _ruta(self, rec):
        ruta = rec.get("Ruta Archivo") or ""
        if ruta and os.path.exists(ruta):
            return ruta
        nombre = rec.get("Archivo Generado") or ""
        if not nombre or not self.carpeta_salida:
            return ruta
        directo = os.path.join(self.carpeta_salida, nombre)
        if os.path.exists(directo):
            return directo
        # COAs guardados en subcarpeta por embarque
        for raiz, _, files in os.walk(self.carpeta_salida):
            if nombre in files:
                return os.path.join(raiz, nombre)
        return ruta or directo

    def _abrir(self, ext):
        rec = self.seleccionado()
        if not rec:
            return
        ruta = os.path.splitext(self._ruta(rec))[0] + ext
        if not os.path.exists(ruta):
            messagebox.showwarning("No encontrado", f"No existe el archivo:\n{ruta}", parent=self)
            return
        self.abrir_archivo(ruta)

    def _abrir_carpeta(self):
        rec = self.seleccionado()
        if rec:
            carpeta = os.path.dirname(self._ruta(rec))
            if os.path.isdir(carpeta):
                self.abrir_archivo(carpeta)
