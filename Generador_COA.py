"""Generador de COAs: ventana principal.

La lógica está repartida en módulos:
  coa_config   versión, carpeta del programa, config compartida y log rotativo
  coa_pdf      extracción del packing list
  coa_docx     llenado de las plantillas Word
  coa_detect   detección de cliente y formatos
  coa_dialogs  ventanas de microbiología, editores y selector de productos
  coa_storage  archivos de configuración, historiales, registro y sesión
"""

import os
import re
import logging
import traceback
import getpass
import queue
import threading
import subprocess
import sys
from datetime import datetime

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from docx import Document
from PIL import Image, ImageTk

from coa_config import APP_DIR, APP_VERSION, config, setup_logging
from coa_formats import DEFAULT_BRAND_MAP, DEFAULT_CLIENT_MAP
from coa_template_match import is_mix_text, score_template_candidate
from coa_export import carpeta_embarque, docx_to_pdf
from coa_busquedas import QualityHistoryDialog, ShipmentSearchDialog
from coa_generacion import construir_documento, revisar_plantilla
# Algunos nombres se re-exportan para compatibilidad (pruebas y scripts externos).
from coa_pdf import (  # noqa: F401
    _parse_pdf_boxes, _parse_pdf_number, _parse_pdf_weight,
    detect_palletized, extract_data_from_pdf, format_shipment_number,
)
from coa_detect import (  # noqa: F401
    CAMERICAN_QUALITY_OPTION, QUALITY_KEYWORDS, _detect_micro_format, _detect_quality_format,
    _fold, _normalizar_producto, canonical_client, _resolve_format_name,
    is_camerican, is_livemore, is_organic, is_special_customer,
)
from coa_docx import (  # noqa: F401
    MICRO_TYPE_SMALL, MICRO_TYPE_SIMPLE,
    _calcular_exp, _parse_fecha, _sumar_años, años_vencimiento,
    duplicate_camerican_tables, duplicate_n_series_tables, estilizar_nombre_archivo,
    fill_all_tables, fill_camerican_brix_ph, fill_camerican_defects, fill_defects_table,
    fill_lot_table, fill_micro_simple, fill_micro_small, fill_palletized, find_micro_tables,
    read_camerican_brix_labels, read_camerican_defect_structure, replace_pesticide_text,
)
from coa_dialogs import (
    MicroFormatEditor, MicrobiologyInputDialog, ProductSelectorDialog, QualityFormatEditor,
    register_arrow_nav, resumen_productos,
)
from coa_storage import (
    COA_REGISTRY,
    LOG_FILE,
    MICRO_HISTORY,
    _create_backup,
    export_micro_history_xlsx,
    import_micro_history_xlsx,
    find_quality_matches,
    load_coa_registry,
    load_quality_history,
    save_quality_record,
    get_registro_path as _storage_get_registro_path,
    load_micro_history,
    load_session_data,
    registrar_coa as _storage_registrar_coa,
    save_config,
    save_micro_history_record as _storage_save_micro_history_record,
    save_session_data,
)

setup_logging()


def save_micro_history_record(cliente, producto, lote, micro_values, formato_nombre=""):
    return _storage_save_micro_history_record(
        cliente,
        producto,
        lote,
        micro_values,
        config,
        formato_nombre=formato_nombre,
        history_file=MICRO_HISTORY,
    )


def get_registro_path():
    return _storage_get_registro_path(APP_DIR)


def registrar_coa(filas):
    return _storage_registrar_coa(filas, APP_DIR)


# Paletas de la app: los nombres del selector salen de estas claves.
TEMAS = {
    "Frutiger Aero":     {"bg": "#D4E6F1", "bg2": "#EAF2F8", "accent": "#3498DB", "fg": "#154360", "entry_bg": "#FFFFFF", "entry_fg": "#154360", "success": "#1E7C42", "done_bg": "#C8DFF0", "btn_txt": "white", "status": "#255F96", "work": "#1A4F7A"},
    "Naranja Atardecer": {"bg": "#FDF2E9", "bg2": "#FEF9E7", "accent": "#E67E22", "fg": "#6E2C00", "entry_bg": "#FFFFFF", "entry_fg": "#6E2C00", "success": "#D35400", "done_bg": "#FDEBD0", "btn_txt": "white", "status": "#BA4A00", "work": "#873600"},
    "Modo Oscuro Pro":   {"bg": "#121212", "bg2": "#1E1E1E", "accent": "#BB86FC", "fg": "#E0E0E0", "entry_bg": "#2C2C2C", "entry_fg": "#FFFFFF", "success": "#03DAC6", "done_bg": "#272727", "btn_txt": "black", "status": "#000000", "work": "#121212"},
    "Cyberpunk":         {"bg": "#0B0C10", "bg2": "#1F2833", "accent": "#66FCF1", "fg": "#C5C6C7", "entry_bg": "#121212", "entry_fg": "#66FCF1", "success": "#45A29E", "done_bg": "#1A1A1D", "btn_txt": "black", "status": "#0B0C10", "work": "#000000"},
    "Rojo Carmesí":      {"bg": "#FDEDEC", "bg2": "#FADBD8", "accent": "#E74C3C", "fg": "#78281F", "entry_bg": "#FFFFFF", "entry_fg": "#78281F", "success": "#B03A2E", "done_bg": "#F5B7B1", "btn_txt": "white", "status": "#943126", "work": "#641E16"},
    "Celeste Menta":     {"bg": "#E0F7FA", "bg2": "#E0F2F1", "accent": "#00ACC1", "fg": "#004D40", "entry_bg": "#FFFFFF", "entry_fg": "#004D40", "success": "#00796B", "done_bg": "#B2DFDB", "btn_txt": "white", "status": "#006064", "work": "#004D40"},
    "Azul GitHub":       {"bg": "#F6F8FA", "bg2": "#FFFFFF", "accent": "#0969DA", "fg": "#24292F", "entry_bg": "#F6F8FA", "entry_fg": "#24292F", "success": "#2DA44E", "done_bg": "#EAF0F6", "btn_txt": "white", "status": "#24292F", "work": "#1F2328"},
    "Nordic Slate":      {"bg": "#2E3440", "bg2": "#3B4252", "accent": "#88C0D0", "fg": "#ECEFF4", "entry_bg": "#434C5E", "entry_fg": "#ECEFF4", "success": "#A3BE8C", "done_bg": "#434C5E", "btn_txt": "black", "status": "#2E3440", "work": "#2E3440"}
}

class COAGeneratorApp:
    def _crear_boton_icono(self, parent, text, icon_name, command, state=tk.NORMAL, style="TButton", size=(20, 20), emoji=""):
        """Intenta cargar un PNG de la carpeta 'iconos', si no existe, usa el emoji de respaldo."""
        btn = ttk.Button(parent, text=f"  {text}", command=command, state=state, style=style)
        path = os.path.join(APP_DIR, "iconos", icon_name)
        if os.path.exists(path):
            try:
                img = ImageTk.PhotoImage(Image.open(path).resize(size, Image.Resampling.LANCZOS))
                if not hasattr(self, '_icon_cache'):
                    self._icon_cache = []
                self._icon_cache.append(img)  # Guardar en memoria para que no desaparezca
                btn.config(image=img, compound=tk.LEFT)
                return btn
            except Exception as e:
                logging.error(f"Error cargando icono {icon_name}: {e}")
        # Respaldo si no encuentra la imagen
        btn.config(text=f"{emoji}  {text}")
        return btn
    def _cargar_imagen(self, icon_name, size=(20, 20)):
        """Carga una imagen PNG suelta para usar en pestañas o cualquier otro lugar."""
        path = os.path.join(APP_DIR, "iconos", icon_name)
        if os.path.exists(path):
            try:
                img = ImageTk.PhotoImage(Image.open(path).resize(size, Image.Resampling.LANCZOS))
                if not hasattr(self, '_icon_cache'):
                    self._icon_cache = []
                self._icon_cache.append(img)
                return img
            except Exception as e:
                logging.error(f"Error cargando imagen suelta {icon_name}: {e}")
        return None
    def _aplicar_tema(self, nombre_tema, guardar=False):
        """Aplica la paleta de colores inmersiva a ABSOLUTAMENTE TODOS los widgets."""

        t = TEMAS.get(nombre_tema, TEMAS["Frutiger Aero"])
        self.current_theme_colors = t  # Guardamos el tema actual en memoria

        style = ttk.Style()
        style.theme_use("clam")

        self.root.configure(bg=t["bg"])
        style.configure(".", background=t["bg"], foreground=t["fg"], font=("Segoe UI", 9))
        style.configure("TFrame", background=t["bg"])
        style.configure("TLabel", background=t["bg"], foreground=t["fg"])
        
        style.configure("TNotebook", background=t["bg"])
        style.configure("TNotebook.Tab", background=t["bg2"], foreground=t["fg"], padding=(12, 4))
        style.map("TNotebook.Tab", background=[("selected", t["bg"])], foreground=[("selected", t["accent"])])
        
        style.configure("TLabelframe", background=t["bg2"], bordercolor=t["accent"], borderwidth=1)
        style.configure("TLabelframe.Label", background=t["bg2"], foreground=t["fg"], font=("Segoe UI", 9, "bold"))
        
        style.configure("TButton", background=t["bg2"], foreground=t["fg"], font=("Segoe UI", 9, "bold"))
        style.map("TButton", background=[("active", t["accent"])], foreground=[("active", t["btn_txt"])])
        style.configure("Accent.TButton", background=t["accent"], foreground=t["btn_txt"], font=("Segoe UI", 10, "bold"))

        # Arreglo de contraste para cajas de texto y comboboxes
        style.configure("TEntry", fieldbackground=t["entry_bg"], foreground=t["entry_fg"])
        style.configure("TCombobox", fieldbackground=t["entry_bg"], foreground=t["entry_fg"])
        style.map("TCombobox", fieldbackground=[("readonly", t["entry_bg"])])

        # Actualización forzada de elementos específicos
        if hasattr(self, "_gen_canvas"):
            self._gen_canvas.configure(bg=t["bg"])
            
        if hasattr(self, "summary_text"):
            self.summary_text.configure(bg=t["entry_bg"], fg=t["entry_fg"], selectbackground=t["accent"])

        if hasattr(self, "status_label") and hasattr(self, "work_label"):
            self.status_label.master.configure(bg=t["status"])
            self.status_label.configure(bg=t["status"], fg="white")
            self.work_label.configure(bg=t["work"], fg="white")

        # Re-aplicar estilos a los pasos que ya estén completados
        if hasattr(self, "_step_status"):
            for step, is_done in self._step_status.items():
                self._set_step_done(step, is_done)

        if guardar:
            config["tema_visual"] = nombre_tema
            save_config(config)
            messagebox.showinfo("Tema Guardado", f"El tema '{nombre_tema}' se ha guardado como predeterminado.")
    def __init__(self, root):
        self.root = root
        self.root.title(f"Generador de Certificados de Análisis (COA)  ·  v{APP_VERSION}")
        self.root.geometry("860x800")
        self.root.minsize(700, 600)

        self.pdf_path            = tk.StringVar()
        self.output_folder       = tk.StringVar(value=config.get("output_folder", ""))
        self.last_generated_file = None
        self.all_data            = {}
        self.product_widgets     = {}
        self.full_pdf_path       = ""
        # Guarda los resultados micro ingresados para poder revisarlos después
        self._micro_results      = {}
        self._micro_formatos     = {}
        self._productos_lotes    = {}
        self._productos_agg      = {}
        self.selected_products   = None
        self.last_generated_files = []
        self._quality_frames     = {}

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

# ── Paleta Real Frutiger Aero (Burbujas, Cristal y Naturaleza) ─────
        BG        = "#D4E6F1"   # Fondo principal: Celeste cielo/agua
        BG2       = "#EAF2F8"   # Paneles internos: Celeste casi transparente
        PANEL     = "#FFFFFF"   # Blanco puro para contrastar
        ACCENT    = "#3498DB"   # Azul brillante (burbuja principal)
        ACCENT2   = "#5DADE2"   # Celeste brillante (hover/brillo)
        ACCENT_LT = "#AED6F6"   # Celeste suave
        FG        = "#154360"   # Texto azul marino profundo
        FG_MID    = "#21618C"   # Texto secundario
        FG_DIS    = "#85C1E9"   # Texto desactivado
        BORDER    = "#85C1E9"   # Bordes cristalinos
        SUCCESS   = "#2ECC71"   # Verde vibrante (naturaleza)

        self.root.configure(bg=BG)

        style.configure(".",
            background=BG, foreground=FG,
            font=("Segoe UI", 9), borderwidth=0)

        style.configure("TFrame", background=BG)
        style.configure("TLabel", background=BG, foreground=FG, font=("Segoe UI", 9))

        # Pestañas (Efecto solapa con relieve)
        style.configure("TNotebook", background=BG)
        style.configure("TNotebook.Tab",
            background=ACCENT_LT, foreground=FG_MID,
            font=("Segoe UI", 9), padding=(14, 5), relief="raised", borderwidth=2)
        style.map("TNotebook.Tab",
            background=[("selected", PANEL)],
            foreground=[("selected", ACCENT)],
            font=[("selected", ("Segoe UI", 9, "bold"))],
            padding=[("selected", (16, 7))])

        # Cajas (Efecto panel de cristal con borde doble/ridge)
        style.configure("TLabelframe",
            background=BG2, relief="ridge", borderwidth=3, bordercolor=ACCENT_LT)
        style.configure("TLabelframe.Label",
            background=BG2, foreground=FG, font=("Segoe UI", 9, "bold"))

        # Botones (EFECTO BURBUJA / 3D)
        style.configure("TButton",
            background=ACCENT_LT, foreground=FG, font=("Segoe UI", 9, "bold"),
            padding=(10, 5), relief="raised", borderwidth=3)
        style.map("TButton",
            background=[("active", ACCENT2)],
            relief=[("pressed", "sunken")])  # Se hunde al hacer clic

        # Entradas de texto (Efecto hundido 3D)
        style.configure("TEntry",
            fieldbackground="white", foreground=FG,
            padding=(6, 4), relief="sunken", borderwidth=2)
        style.map("TEntry", fieldbackground=[("focus", "#E8F8F5")])

        style.configure("TCombobox",
            fieldbackground="white", foreground=FG,
            padding=(6, 4), relief="sunken", borderwidth=2)
        style.map("TCombobox", fieldbackground=[("readonly", "white")])

        # Botón Grande (Burbuja Azul Vibrante)
        style.configure("Accent.TButton",
            background=ACCENT, foreground="white",
            font=("Segoe UI", 10, "bold"), padding=(14, 7), relief="raised", borderwidth=4)
        style.map("Accent.TButton",
            background=[("active", "#2980B9"), ("disabled", ACCENT_LT)],
            relief=[("pressed", "sunken")])

        # Botón Éxito (Burbuja Verde Naturaleza)
        style.configure("Success.TButton",
            background=SUCCESS, foreground="white",
            font=("Segoe UI", 9, "bold"), padding=(10, 5), relief="raised", borderwidth=3)
        style.map("Success.TButton",
            background=[("active", "#27AE60")],
            relief=[("pressed", "sunken")])

        # Botones Pequeños
        style.configure("Small.TButton",
            background=ACCENT_LT, foreground=FG,
            font=("Segoe UI", 8), padding=(6, 3), relief="raised", borderwidth=2)
        style.map("Small.TButton",
            background=[("active", ACCENT2)],
            relief=[("pressed", "sunken")])

        style.configure("TSeparator", background=BORDER)
        style.configure("TScrollbar", background=ACCENT_LT, troughcolor=BG2, arrowcolor=FG, borderwidth=2, relief="raised")

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=(8,0))
        self.tab_gen    = ttk.Frame(self.notebook)
        self.tab_config = ttk.Frame(self.notebook)
        
        # 1. Cargar las imágenes
        img_gen = self._cargar_imagen("home.png", (18, 18))
        img_cfg = self._cargar_imagen("config.png", (18, 18))
        img_inf = self._cargar_imagen("info.png", (16, 16))
        
        # 2. Configurar las pestañas (si la imagen existe, la pone, si no, solo el texto)
        kw_gen = {"text": "  Generador  "}
        if img_gen: kw_gen.update({"image": img_gen, "compound": tk.LEFT})
            
        kw_cfg = {"text": "  Configuración  "}
        if img_cfg: kw_cfg.update({"image": img_cfg, "compound": tk.LEFT})

        # Generador oficial (v3): documento desde cero. El anterior (plantillas .docx) queda disponible.
        try:
            from coa3_ui import TabCOANuevo
            self.tab_coa3 = TabCOANuevo(self.notebook, root)
            kw_nuevo = dict(kw_gen, text="  Generador COA  ")
            self.notebook.add(self.tab_coa3, **kw_nuevo)
        except Exception:
            logging.error("No se pudo cargar el Generador COA", exc_info=True)
        kw_ant = {"text": "  Generador anterior (plantillas)  "}
        self.notebook.add(self.tab_gen, **kw_ant)
        self.notebook.add(self.tab_config, **kw_cfg)
        if getattr(self, "tab_coa3", None) is not None:
            self.notebook.select(self.tab_coa3)
        
        # 3. Botón Acerca de (con estilo Burbuja Frutiger Aero)
        kw_info = {"text": " Acerca de", "bg": "#3498DB", "fg": "white", 
                   "relief": "raised", "borderwidth": 2, "font": ("Segoe UI", 8, "bold"), 
                   "cursor": "hand2", "command": self._open_about, "padx": 8, "pady": 3}
        if img_inf: kw_info.update({"image": img_inf, "compound": tk.LEFT})
            
        about_btn = tk.Button(root, **kw_info)
        about_btn.place(relx=1.0, rely=0.0, anchor="ne", x=-4, y=4)

        self._build_generator_tab()
        self._build_config_tab()

        # Barra de progreso (encima del status bar)
        self.progress_bar = ttk.Progressbar(root, orient="horizontal",
            mode="determinate", length=100)
        # No se hace pack aquí — se muestra solo al generar

        # Status bar moderna — dos secciones
        status_bar = tk.Frame(root, bg="#255F96", height=28)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)

        self.status_label = tk.Label(status_bar, text="  Listo para empezar.",
            bg="#255F96", fg="white",
            font=("Segoe UI", 9), anchor=tk.W)
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=6)

        # Info embarque/PO siempre visible a la derecha
        self.work_label = tk.Label(status_bar, text="",
            bg="#1A4F7A", fg="#B8D9F5",
            font=("Segoe UI", 9, "bold"), anchor=tk.E, padx=10)
        self.work_label.pack(side=tk.RIGHT)

        # ====== AQUÍ SE CARGA EL TEMA GUARDADO ======
        self._aplicar_tema(config.get("tema_visual", "Frutiger Aero"))

        # --- ATAJOS DE TECLADO ---
        self.root.bind("<Control-o>", lambda e: self.select_pdf())
        self.root.bind("<Control-O>", lambda e: self.select_pdf())
        self.root.bind("<Control-g>", lambda e: self.generate_coas() if self.generate_button['state'] == tk.NORMAL else None)
        self.root.bind("<Control-G>", lambda e: self.generate_coas() if self.generate_button['state'] == tk.NORMAL else None)
        self.root.bind("<Control-n>", lambda e: self.reset_all())
        self.root.bind("<Control-N>", lambda e: self.reset_all())

    def _copiar_resumen_portapapeles(self):
        """Copia una línea formateada con los datos del embarque para Teams/Email."""
        emb = self.edit_embarque.get().strip() or "S/E"
        po = self.edit_po.get().strip() or "S/PO"
        cnt = self.edit_contenedor.get().strip() or "S/C"
        cli = self.edit_cliente.get().strip() or "S/CL"
        texto = f"Embarque: {emb} | PO: {po} | Contenedor: {cnt} | Cliente: {cli}"
        
        self.root.clipboard_clear()
        self.root.clipboard_append(texto)
        messagebox.showinfo("Copiado", f"Resumen copiado al portapapeles:\n\n{texto}")

    def _open_about(self):
        """Ventana Acerca de."""
        win = tk.Toplevel(self.root)
        win.title("Acerca de")
        win.transient(self.root)
        win.geometry("460x250")
        win.resizable(False, False)
        win.configure(bg="#D4E6F1")
        win.grab_set()
        win.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width()  - 460) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 250) // 2
        win.geometry(f"+{x}+{y}")

        tk.Label(win, text=f"Generador de COAs  v{APP_VERSION}",
            bg="#D4E6F1", fg="#154360",
            font=("Segoe UI", 16, "bold")).pack(pady=(28, 8))
        sep = tk.Frame(win, bg="#85C1E9", height=2)
        sep.pack(fill=tk.X, padx=40, pady=(0, 18))
        tk.Label(win,
            text="Desarrollado por José Pablo Ibarra\nAnalista de Aseguramiento de Calidad e Inocuidad.",
            bg="#D4E6F1", fg="#21618C",
            font=("Segoe UI", 10, "bold"), justify="center").pack(pady=(0, 10))
        tk.Label(win,
            text="Herramienta interna para generación de COAs\ny registro operativo.",
            bg="#D4E6F1", fg="#154360",
            font=("Segoe UI", 9), justify="center").pack(pady=(0, 18))
        ttk.Button(win, text="Cerrar", command=win.destroy).pack(pady=12)

    def _apply_arrow_nav_main(self):
        """Registra navegación con flechas y auto-selección de texto en campos editables."""
        entries = []
        
        # Función que selecciona todo el texto al hacer clic
        def _seleccionar_todo(event):
            event.widget.select_range(0, tk.END)
            event.widget.icursor(tk.END)

        def _collect(w):
            if isinstance(w, (ttk.Entry, tk.Entry)) and not isinstance(w, ttk.Combobox):
                try:
                    if w.winfo_viewable():
                        entries.append(w)
                        # Vincular el evento de recibir foco al clic o TAB
                        w.bind("<FocusIn>", _seleccionar_todo)
                except Exception:
                    pass
            for child in w.winfo_children():
                _collect(child)

        _collect(self.root)
        if entries:
            register_arrow_nav(entries)

    def _refresh_nav(self):
        """Re-registra la navegación con flechas cuando cambian los campos visibles."""
        self.root.after(150, self._apply_arrow_nav_main)

    def _build_generator_tab(self):
        # ── Canvas + scrollbar vertical ────────────────────────────────
        outer = ttk.Frame(self.tab_gen)
        outer.pack(fill=tk.BOTH, expand=True)

        vsb = ttk.Scrollbar(outer, orient="vertical")
        self._gen_canvas = tk.Canvas(outer, yscrollcommand=vsb.set,
                                     highlightthickness=0, bg="#D4E6F1", # Fondo celeste Frutiger Aero
                                     bd=0)
        vsb.config(command=self._gen_canvas.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self._gen_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        main = ttk.Frame(self._gen_canvas)
        self._gen_canvas_win = self._gen_canvas.create_window(
            (0, 0), window=main, anchor="nw")

        def _on_frame_configure(e):
            self._gen_canvas.configure(scrollregion=self._gen_canvas.bbox("all"))
        def _on_canvas_configure(e):
            self._gen_canvas.itemconfig(self._gen_canvas_win, width=e.width)
        main.bind("<Configure>", _on_frame_configure)
        self._gen_canvas.bind("<Configure>", _on_canvas_configure)

        def _on_mousewheel(e):
            w = e.widget
            while w:
                if isinstance(w, tk.Canvas):
                    bbox = w.bbox("all")
                    if bbox and bbox[3] > w.winfo_height():
                        w.yview_scroll(int(-1*(e.delta/120)), "units")
                    return
                try:
                    w = w.master
                except Exception:
                    break
        self._gen_canvas.bind_all("<MouseWheel>", _on_mousewheel)

        PAD = dict(padx=14, pady=5)

        # ── Paso 1 ──────────────────────────────────────────────────────
        self._step_titles = {}
        self._step_frames = {}
        s1 = ttk.LabelFrame(main, text="  1 · Packing List", padding=(12,8))
        self._step_frames[1] = s1
        s1.pack(fill=tk.X, **PAD)
        row1 = ttk.Frame(s1)
        row1.pack(fill=tk.X)
        
        self.btn_sel_pdf = self._crear_boton_icono(row1, "Seleccionar PDF", "folder.png", self.select_pdf, emoji="📂")
        self.btn_sel_pdf.pack(side=tk.LEFT, padx=(0,6))
        
        self.recent_button = ttk.Button(row1, text="⚡ Recientes", command=self.open_recent_pdfs_menu)
        self.recent_button.pack(side=tk.LEFT, padx=(0,6))

        self.view_pdf_button = self._crear_boton_icono(row1, "Ver PDF", "view.png", self.open_selected_pdf, state=tk.DISABLED, emoji="👁")
        self.view_pdf_button.pack(side=tk.LEFT, padx=(0,10))
        
        self.pdf_label = ttk.Label(row1, textvariable=self.pdf_path,
                   foreground="#21618C", font=("Segoe UI", 9, "italic"))
        self.pdf_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        btn_clear = self._crear_boton_icono(row1, "Nueva carga", "clear.png", self.reset_all, style="Small.TButton", size=(16,16), emoji="✖")
        btn_clear.pack(side=tk.RIGHT, padx=(6,0))

        # ── Paso 2 ──────────────────────────────────────────────────────
        s2 = ttk.LabelFrame(main, text="  2 · Cargar Datos", padding=(12,8))
        self._step_frames[2] = s2
        s2.pack(fill=tk.X, **PAD)
        row2 = ttk.Frame(s2)
        row2.pack(fill=tk.X)
        
        self.process_button = self._crear_boton_icono(row2, "Elegir Productos / Recargar", "load.png", lambda: self.process_pdf(elegir=True), state=tk.DISABLED, emoji="🔄")
        self.process_button.pack(side=tk.LEFT, padx=(0,12))
        
        self.summary_text = tk.Text(s2, height=4, state=tk.DISABLED,
                   background="#EAF2F8", relief=tk.SUNKEN, borderwidth=2,
                   font=("Consolas", 9), fg="#154360",
                   padx=8, pady=6, wrap=tk.NONE)
        self.summary_text.pack(fill=tk.X, pady=(8,0))

        # ── Paso 2.5 ────────────────────────────────────────────────────
        self.edit_embarque   = tk.StringVar()
        self.edit_fecha      = tk.StringVar()
        self.edit_cliente    = tk.StringVar()
        self.edit_po         = tk.StringVar()
        self.edit_contenedor = tk.StringVar()
        self.edit_sello      = tk.StringVar()
        self.edit_recorder   = tk.StringVar()
        self.edit_palletized = tk.StringVar(value="pallet")

        self.s25 = ttk.LabelFrame(main, text="  2.5 · Verificar y Corregir Datos", padding=(12,8))

        grid25 = ttk.Frame(self.s25)
        grid25.pack(fill=tk.X, pady=(0,4))
        campos = [
            ("Embarque:",      self.edit_embarque),
            ("Fecha Emb.:",    self.edit_fecha),
            ("Cliente:",       self.edit_cliente),
            ("PO Number:",     self.edit_po),
            ("Contenedor:",    self.edit_contenedor),
            ("Sello:",         self.edit_sello),
            ("Ryan Recorder:", self.edit_recorder),
        ]
        self._edit_entries_25 = []
        for i, (lbl, var) in enumerate(campos):
            col = (i % 3) * 2
            row = i // 3
            ttk.Label(grid25, text=lbl, anchor="e",
                      font=("Segoe UI", 9), foreground="#21618C").grid(
                row=row, column=col, sticky=tk.E, padx=(8,4), pady=4)
            e = ttk.Entry(grid25, textvariable=var, width=22)
            e.grid(row=row, column=col+1, sticky=tk.EW, padx=(0,10), pady=4)
            self._edit_entries_25.append(e)
        for c in range(6):
            grid25.columnconfigure(c, weight=1 if c % 2 == 1 else 0)

        pal_row = ttk.Frame(self.s25)
        pal_row.pack(anchor=tk.W, padx=6, pady=(0,6))
        ttk.Label(pal_row, text="Tipo de carga:",
                  foreground="#21618C").pack(side=tk.LEFT, padx=(0,6))
        ttk.Combobox(pal_row, textvariable=self.edit_palletized,
                     values=["pallet", "floor", "slipsheet"],
                     state="readonly", width=14).pack(side=tk.LEFT)
        self._crear_boton_icono(pal_row, "Copiar Resumen", "copy.png", self._copiar_resumen_portapapeles, style="Small.TButton", size=(14,14), emoji="📋").pack(side=tk.LEFT, padx=(10,0))

        self.brix_ph_frame = ttk.LabelFrame(self.s25,
                     text="  Brix, pH y Calidad por Producto", padding=(8,6))
        self.brix_ph_frame.pack(fill=tk.X, padx=6, pady=(4,4))
        self.brix_ph_vars    = {}
        self.quality_formato = {}
        self.quality_vars    = {}

        self.root.after(200, self._apply_arrow_nav_main)

        # ── Paso 3 ──────────────────────────────────────────────────────
        s3 = ttk.LabelFrame(main, text="  3 · Plantillas por Producto", padding=(12,8))
        self._step_frames[3] = s3
        s3.pack(fill=tk.X, **PAD)
        self.products_frame = ttk.Frame(s3)
        self.products_frame.pack(fill=tk.X)

        # ── Paso 4 ──────────────────────────────────────────────────────
        s4 = ttk.LabelFrame(main, text="  4 · Carpeta de Destino", padding=(12,8))
        self._step_frames[4] = s4
        s4.pack(fill=tk.X, **PAD)
        row4 = ttk.Frame(s4)
        row4.pack(fill=tk.X)
        
        btn_out = self._crear_boton_icono(row4, "Seleccionar Carpeta", "folder2.png", self.select_output_folder, emoji="📁")
        btn_out.pack(side=tk.LEFT, padx=(0,10))
        
        ttk.Label(row4, textvariable=self.output_folder,
                  foreground="#21618C",
                  font=("Segoe UI", 9, "italic")).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # ── Paso 5 ──────────────────────────────────────────────────────
        s5 = ttk.LabelFrame(main, text="  5 · Microbiología", padding=(12,8))
        self._step_frames[5] = s5
        s5.pack(fill=tk.X, **PAD)
        row5 = ttk.Frame(s5)
        row5.pack(fill=tk.X)
        
        self.micro_button = self._crear_boton_icono(row5, "Ingresar / Revisar Microbiología", "micro.png", self.open_micro_dialog, state=tk.DISABLED, emoji="🔬")
        self.micro_button.pack(side=tk.LEFT, padx=(0,12))
        
        self.micro_status_label = ttk.Label(row5, text="Sin resultados ingresados.",
                   foreground="#21618C", font=("Segoe UI", 9, "italic"))
        self.micro_status_label.pack(side=tk.LEFT)

        # ── Paso 6 ──────────────────────────────────────────────────────
        s6 = ttk.LabelFrame(main, text="  6 · Generar Archivos", padding=(12,10))
        self._step_frames[6] = s6
        s6.pack(fill=tk.X, **PAD)
        row6a = ttk.Frame(s6)
        row6a.pack(fill=tk.X, pady=(0,6))
        
        self.generate_button = self._crear_boton_icono(row6a, "Generar COAs", "generate.png", self.generate_coas, state=tk.DISABLED, style="Accent.TButton", size=(28,28), emoji="✅")
        self.generate_button.pack(side=tk.LEFT, padx=(0,8))
        
        self.open_file_button = self._crear_boton_icono(row6a, "Abrir COA", "doc.png", self.open_recent_files_menu, emoji="📄")
        self.open_folder_button = self._crear_boton_icono(row6a, "Abrir Carpeta", "folder_open.png", self.open_output_folder, emoji="📂")
        
        # NUEVA: Barra de Progreso Verde (Frutiger Aero Style)
        style = ttk.Style()
        style.configure("Green.Horizontal.TProgressbar", background="#2ECC71", troughcolor="#EAF2F8")
        self.progress_bar = ttk.Progressbar(s6, orient="horizontal", mode="determinate", style="Green.Horizontal.TProgressbar")
        self.progress_bar.pack(fill=tk.X, pady=(8,4), padx=6)

        row6b = ttk.Frame(s6)
        row6b.pack(fill=tk.X)
        
        btn_reg = self._crear_boton_icono(row6b, "Ver Registro", "registry.png", self.open_registro, emoji="📋")
        btn_reg.pack(side=tk.LEFT, padx=(0,6))
        ttk.Button(row6b, text="🔎 Buscar Embarques", command=self.open_shipment_search).pack(side=tk.LEFT, padx=(0,12))

        self.var_export_pdf = tk.BooleanVar(value=config.get("export_pdf", False))
        self.var_subcarpeta = tk.BooleanVar(value=config.get("subcarpeta_embarque", False))
        def _guardar_opciones():
            config["export_pdf"] = self.var_export_pdf.get()
            config["subcarpeta_embarque"] = self.var_subcarpeta.get()
            save_config(config)
        ttk.Checkbutton(row6b, text="Exportar también en PDF", variable=self.var_export_pdf,
                        command=_guardar_opciones).pack(side=tk.LEFT, padx=(0,10))
        ttk.Checkbutton(row6b, text="Agrupar en subcarpeta por embarque", variable=self.var_subcarpeta,
                        command=_guardar_opciones).pack(side=tk.LEFT)


    def _show_step_25(self):
        """Muestra el paso 2.5 siempre entre el paso 2 y el paso 3."""
        if self.s25.winfo_manager():
            self.s25.pack_forget()
        self.s25.pack(fill=tk.X, padx=10, pady=4, after=self.summary_text.master)

    def _cliente_actual(self):
        return self.edit_cliente.get().strip() or self.all_data.get("general_info", {}).get("cliente", "")

    def _learned_key(self, producto):
        return f"{_fold(canonical_client(self._cliente_actual())).strip()}|{_normalizar_producto(producto)}"

    def _learned_template(self, producto):
        path = config.get("learned_templates", {}).get(self._learned_key(producto), "")
        return path if path and os.path.exists(path) else ""

    def _learn_template(self, producto, path):
        """Recuerda Cliente + Producto -> Plantilla cuando el usuario la elige a mano."""
        if not path or not self._cliente_actual():
            return
        learned = config.setdefault("learned_templates", {})
        key = self._learned_key(producto)
        if learned.get(key) != path:
            learned[key] = path
            save_config(config)

    def _set_template_for_product(self, producto, path, auto=False, learn=False, origen=None):
        if not path:
            return
        if learn:
            self._learn_template(producto, path)
        carpeta = os.path.basename(os.path.dirname(path))
        prefijo = {"aprendida": "✔ Aprendida: ", "auto": "✔ Auto: "}.get(origen or ("auto" if auto else ""), "")
        texto = f"{prefijo}{os.path.basename(path)}  —  📂 {carpeta}"
        self.product_widgets[producto]['path'] = path
        self.product_widgets[producto]['label_var'].set(texto)
        self.product_widgets[producto]['button'].configure(style="Success.TButton")

        for k in ('preview_btn', 'clear_btn'):
            if k in self.product_widgets[producto]:
                self.product_widgets[producto][k].configure(state=tk.NORMAL)

        cliente_actual = self.all_data.get("general_info", {}).get("cliente", "")
        if is_camerican(cliente_actual):
            self._refresh_camerican_fields(producto, path)
        self.check_if_ready_to_generate()

    def _build_config_tab(self):
        cfg_nb = ttk.Notebook(self.tab_config)
        cfg_nb.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        tab_rutas = ttk.Frame(cfg_nb)
        tab_mapas = ttk.Frame(cfg_nb)
        tab_log   = ttk.Frame(cfg_nb)
        cfg_nb.add(tab_rutas, text="  Rutas y Formatos  ")
        cfg_nb.add(tab_mapas, text="  Clientes / Marcas  ")
        cfg_nb.add(tab_log,   text="  Log de Errores  ")
        self._build_rutas_tab(tab_rutas)
        self._build_mapas_tab(tab_mapas)
        self._build_log_tab(tab_log)

    def _build_rutas_tab(self, parent):
        outer = ttk.Frame(parent)
        outer.pack(fill=tk.BOTH, expand=True, padx=20, pady=16)
        ttk.Label(outer, text="Rutas por defecto",
                  font=("Segoe UI", 11, "bold"),
                  foreground="#255F96").pack(anchor=tk.W, pady=(0,12))
        self.cfg_pdf_folder      = tk.StringVar(value=config.get("pdf_folder", ""))
        self.cfg_template_folder = tk.StringVar(value=config.get("template_folder", ""))
        self.cfg_output_folder   = tk.StringVar(value=config.get("output_folder", ""))
        rutas = [
            ("Packing Lists (PDFs):", self.cfg_pdf_folder),
            ("Plantillas (Templates):", self.cfg_template_folder),
            ("Destino (COAs):",         self.cfg_output_folder),
        ]
        frame = ttk.Frame(outer)
        frame.pack(fill=tk.X)
        frame.columnconfigure(1, weight=1)
        for i, (lbl, var) in enumerate(rutas):
            ttk.Label(frame, text=lbl, foreground="#2A4A6B",
                      font=("Segoe UI", 9)).grid(
                row=i, column=0, sticky=tk.W, pady=6, padx=(0,10))
            ttk.Entry(frame, textvariable=var).grid(
                row=i, column=1, sticky=tk.EW, padx=(0,8), pady=6)
            ttk.Button(frame, text="Examinar",
                       command=lambda v=var: self._browse_folder(v)).grid(
                row=i, column=2, pady=6)
        ttk.Separator(outer, orient="horizontal").pack(fill=tk.X, pady=12)
        fmt_f = ttk.Frame(outer)
        fmt_f.pack(fill=tk.X)
        ttk.Label(fmt_f, text="Formatos Microbiologicos:",
                  font=("Segoe UI", 9, "bold"), foreground="#2A4A6B").grid(
            row=0, column=0, sticky=tk.W, pady=5)
        ttk.Button(fmt_f, text="Editar Formatos Microbiologicos",
                   command=lambda: MicroFormatEditor(self.root)).grid(
            row=0, column=1, sticky=tk.W, padx=10)
        ttk.Label(fmt_f, text="Formatos de Calidad (Defectos):",
                  font=("Segoe UI", 9, "bold"), foreground="#2A4A6B").grid(
            row=1, column=0, sticky=tk.W, pady=5)
        ttk.Button(fmt_f, text="Editar Formatos de Calidad",
                   command=lambda: QualityFormatEditor(self.root)).grid(
            row=1, column=1, sticky=tk.W, padx=10)
        ttk.Label(fmt_f, text="Plantillas aprendidas:",
                  font=("Segoe UI", 9, "bold"), foreground="#2A4A6B").grid(
            row=2, column=0, sticky=tk.W, pady=5)
        ttk.Button(fmt_f, text="Ver / Olvidar aprendizajes",
                   command=self._open_learned_templates).grid(
            row=2, column=1, sticky=tk.W, padx=10)
        ttk.Separator(outer, orient="horizontal").pack(fill=tk.X, pady=12)

        
        # NUEVA SECCIÓN: Gestión de Base de Datos
        db_f = ttk.Frame(outer)
        db_f.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(db_f, text="Base de Datos:",
                  font=("Segoe UI", 9, "bold"), foreground="#21618C").grid(
            row=0, column=0, sticky=tk.W, pady=5)
            
        btn_importar = self._crear_boton_icono(db_f, "Importar / Restaurar Historial Micro", "folder2.png", self._importar_historial_micro, emoji="📥")
        btn_importar.grid(row=0, column=1, sticky=tk.W, padx=10)

        btn_backup = self._crear_boton_icono(db_f, "Restaurar Backups Automáticos", "backup.png", self._abrir_ventana_restaurar, emoji="⏱")
        btn_backup.grid(row=0, column=2, sticky=tk.W, padx=10)

        ttk.Button(db_f, text="📤 Exportar Historial Micro a Excel",
                   command=self._exportar_historial_micro).grid(row=1, column=1, sticky=tk.W, padx=10, pady=(6, 0))

        ttk.Separator(outer, orient="horizontal").pack(fill=tk.X, pady=12)
        
        bot_row = ttk.Frame(outer)
        bot_row.pack(anchor=tk.W)
        ttk.Button(bot_row, text="Guardar Configuracion",
                   command=self.save_configuration,
                   style="Accent.TButton").pack(side=tk.LEFT, padx=(0,10))
        self.config_status_label = ttk.Label(bot_row, text="", foreground="#1E7C42",
                                             font=("Segoe UI", 9, "bold"))
        self.config_status_label.pack(side=tk.LEFT)
    # Selector y Botón de Tema Visual
        ttk.Separator(outer, orient="horizontal").pack(fill=tk.X, pady=12)
        row_theme = ttk.Frame(outer)
        row_theme.pack(fill=tk.X)
        
        ttk.Label(row_theme, text="Paleta de Colores:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 10))
        
        self.tema_var = tk.StringVar(value=config.get("tema_visual", "Frutiger Aero"))
        combo_tema = ttk.Combobox(row_theme, textvariable=self.tema_var,
                                  values=list(TEMAS.keys()), state="readonly", width=22)
        combo_tema.pack(side=tk.LEFT, padx=(0, 10))
        
        # Botón 1: Vista previa rápida
        ttk.Button(row_theme, text="Probar", command=lambda: self._aplicar_tema(self.tema_var.get(), guardar=False)).pack(side=tk.LEFT, padx=(0, 5))
        
        # Botón 2: Guardar por defecto
        ttk.Button(row_theme, text="💾 Guardar Tema", command=lambda: self._aplicar_tema(self.tema_var.get(), guardar=True), style="Accent.TButton").pack(side=tk.LEFT)
    def _build_mapas_tab(self, parent):
        """Pestaña editable de mapas cliente-formato y marca-formato."""
        outer = ttk.Frame(parent)
        outer.pack(fill=tk.BOTH, expand=True, padx=12, pady=10)
        outer.columnconfigure(0, weight=1)
        outer.columnconfigure(1, weight=1)

        def _make_panel(col, titulo, data_key, default_data):
            lf = ttk.LabelFrame(outer, text=titulo, padding=(10, 8))
            lf.grid(row=0, column=col, sticky="nsew", padx=(0, 6) if col == 0 else (6, 0))
            lf.columnconfigure(0, weight=1)
            lf.columnconfigure(1, weight=1)
            ttk.Label(lf, text="Palabra clave", font=("Segoe UI", 8, "bold"),
                      foreground="#255F96").grid(row=0, column=0, sticky=tk.W, padx=4, pady=2)
            ttk.Label(lf, text="Formato micro", font=("Segoe UI", 8, "bold"),
                      foreground="#255F96").grid(row=0, column=1, sticky=tk.W, padx=4, pady=2)
            rows_f = ttk.Frame(lf)
            rows_f.grid(row=1, column=0, columnspan=3, sticky="ew")
            rows_f.columnconfigure(0, weight=1)
            rows_f.columnconfigure(1, weight=1)
            entry_rows = []
            fmt_keys = list(config.get("micro_formats", {}).keys())

            def _add_row(kw="", fmt="", rows_f=rows_f, entry_rows=entry_rows, fmt_keys=fmt_keys):
                r = len(entry_rows)
                kw_v  = tk.StringVar(value=kw)
                fmt_v = tk.StringVar(value=fmt)
                kw_e  = ttk.Entry(rows_f, textvariable=kw_v, width=18)
                fmt_c = ttk.Combobox(rows_f, textvariable=fmt_v,
                                     values=fmt_keys, state="readonly", width=18)
                del_b = ttk.Button(rows_f, text="x", width=2,
                                   command=lambda i=r: _del_row(i, entry_rows))
                kw_e.grid( row=r, column=0, padx=3, pady=2, sticky="ew")
                fmt_c.grid(row=r, column=1, padx=3, pady=2, sticky="ew")
                del_b.grid(row=r, column=2, padx=2, pady=2)
                entry_rows.append([kw_v, fmt_v, kw_e, fmt_c, del_b])

            def _del_row(idx, entry_rows):
                if idx < len(entry_rows) and entry_rows[idx]:
                    for w in entry_rows[idx][2:]:
                        w.destroy()
                    entry_rows[idx] = None

            def _save(data_key=data_key, entry_rows=entry_rows):
                data = [{"keyword": r[0].get().strip().lower(),
                         "formato": r[1].get().strip()}
                        for r in entry_rows if r and r[0].get().strip()]
                config[data_key] = data
                save_config(config)
                self.config_status_label["text"] = "Guardado."
                self.root.after(3000, lambda: self.config_status_label.config(text=""))

            for entry in config.get(data_key, default_data):
                _add_row(entry.get("keyword", ""), entry.get("formato", ""))

            ttk.Button(lf, text="+ Agregar", command=_add_row,
                       style="Small.TButton").grid(row=2, column=0, sticky=tk.W, pady=(6, 2))
            ttk.Button(lf, text="Guardar", command=_save,
                       style="Small.TButton").grid(row=2, column=1, sticky=tk.W, pady=(6, 2))

        _make_panel(0, "  Clientes", "client_map", DEFAULT_CLIENT_MAP)
        _make_panel(1, "  Marcas en Producto", "brand_map", DEFAULT_BRAND_MAP)
        self._build_alias_panel(outer)

    def _build_alias_panel(self, outer):
        """Alias de clientes: distintos nombres del PL que son el mismo cliente para los historiales."""
        lf = ttk.LabelFrame(outer, text="  Alias de clientes (unifican historiales y plantillas aprendidas)", padding=(10, 8))
        lf.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=(10, 0))
        ttk.Label(lf, text="Nombre en el PL (o inicio del nombre)", font=("Segoe UI", 8, "bold"),
                  foreground="#255F96").grid(row=0, column=0, sticky=tk.W, padx=4)
        ttk.Label(lf, text="Cliente canónico", font=("Segoe UI", 8, "bold"),
                  foreground="#255F96").grid(row=0, column=1, sticky=tk.W, padx=4)
        rows_f = ttk.Frame(lf)
        rows_f.grid(row=1, column=0, columnspan=3, sticky="ew")
        filas = []

        def _add(alias="", canonico=""):
            r = len(filas)
            av, cv = tk.StringVar(value=alias), tk.StringVar(value=canonico)
            widgets = [ttk.Entry(rows_f, textvariable=av, width=34),
                       ttk.Entry(rows_f, textvariable=cv, width=30)]
            widgets[0].grid(row=r, column=0, padx=3, pady=2, sticky="ew")
            widgets[1].grid(row=r, column=1, padx=3, pady=2, sticky="ew")
            fila = [av, cv, widgets]
            btn = ttk.Button(rows_f, text="x", width=2, command=lambda f=fila: _del(f))
            btn.grid(row=r, column=2, padx=2)
            widgets.append(btn)
            filas.append(fila)

        def _del(fila):
            for w in fila[2]:
                w.destroy()
            filas.remove(fila)

        def _save():
            config["client_aliases"] = [{"alias": a.get().strip(), "canonico": c.get().strip()}
                                        for a, c, _ in filas if a.get().strip() and c.get().strip()]
            save_config(config)
            self.config_status_label["text"] = "Alias guardados."
            self.root.after(3000, lambda: self.config_status_label.config(text=""))

        for e in config.get("client_aliases", []):
            _add(e.get("alias", ""), e.get("canonico", ""))
        ttk.Button(lf, text="+ Agregar", command=_add, style="Small.TButton").grid(row=2, column=0, sticky=tk.W, pady=(6, 2))
        ttk.Button(lf, text="Guardar", command=_save, style="Small.TButton").grid(row=2, column=1, sticky=tk.W, pady=(6, 2))

    def _build_log_tab(self, parent):
        """Pestaña con el contenido del error_log.txt."""
        outer = ttk.Frame(parent)
        outer.pack(fill=tk.BOTH, expand=True, padx=12, pady=10)
        btn_row = ttk.Frame(outer)
        btn_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(btn_row, text="Ultimos errores registrados:",
                  font=("Segoe UI", 9, "bold"), foreground="#255F96").pack(side=tk.LEFT)
        ttk.Button(btn_row, text="Actualizar",
                   command=lambda: self._refresh_log(log_text),
                   style="Small.TButton").pack(side=tk.LEFT, padx=8)
        ttk.Button(btn_row, text="Limpiar log",
                   command=lambda: self._clear_log(log_text),
                   style="Small.TButton").pack(side=tk.LEFT)
        log_frame = ttk.Frame(outer)
        log_frame.pack(fill=tk.BOTH, expand=True)
        vsb = ttk.Scrollbar(log_frame, orient="vertical")
        log_text = tk.Text(log_frame, height=18, state=tk.DISABLED,
                           font=("Consolas", 8), bg="#0D1B2A", fg="#A8D8EA",
                           relief=tk.FLAT, padx=8, pady=6,
                           yscrollcommand=vsb.set, wrap=tk.NONE)
        vsb.config(command=log_text.yview)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self._refresh_log(log_text)

    def _refresh_log(self, text_widget):
        text_widget.config(state=tk.NORMAL)
        text_widget.delete(1.0, tk.END)
        try:
            log_path = LOG_FILE
            if os.path.exists(log_path):
                with open(log_path, "r", encoding="utf-8", errors="replace") as f:
                    lineas = f.read().splitlines()[-200:]
                text_widget.insert(tk.END, "\n".join(lineas))
                text_widget.see(tk.END)
            else:
                text_widget.insert(tk.END, "No hay errores registrados.")
        except Exception as e:
            text_widget.insert(tk.END, f"Error leyendo log: {e}")
        text_widget.config(state=tk.DISABLED)

    def _clear_log(self, text_widget):
        if not messagebox.askyesno("Limpiar log", "Borrar el registro de errores?"):
            return
        try:
            open(LOG_FILE, "w").close()
            self._refresh_log(text_widget)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo limpiar: {e}")

    def _browse_folder(self, sv):
        path = filedialog.askdirectory()
        if path: sv.set(path)

    def _check_embarque_duplicado(self, embarque, po=""):
        """Revisa Registro_COAs.xlsx y avisa si el embarque ya fue procesado."""
        try:
            import openpyxl
            rpath = get_registro_path()
            if not os.path.exists(rpath):
                return
            wb = openpyxl.load_workbook(rpath, read_only=True)
            encontrados = []
            for sname in wb.sheetnames:
                ws = wb[sname]
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if row and str(row[1] or "").strip() == embarque.strip():
                        fecha   = str(row[0] or "")
                        cliente = str(row[2] or "")
                        prod    = str(row[4] or "")
                        if not any(e[0]==fecha and e[2]==prod for e in encontrados):
                            encontrados.append((fecha, cliente, prod))
            wb.close()
            if encontrados:
                lineas = ["  \u2022 " + e[2] + " \u2014 " + e[1] + " (" + e[0] + ")"
                          for e in encontrados[:8]]
                detalle = "\n".join(lineas)
                if len(encontrados) > 8:
                    detalle += f"\n  ... y {len(encontrados)-8} mas"
                messagebox.showwarning(
                    "\u26a0 Embarque ya registrado",
                    f"El embarque '{embarque}' ya tiene COAs generados:\n\n"
                    f"{detalle}\n\n"
                    "Puedes continuar, pero verifica que no sea un duplicado."
                )
        except Exception:
            pass

    def save_configuration(self):
        config["pdf_folder"]      = self.cfg_pdf_folder.get()
        config["template_folder"] = self.cfg_template_folder.get()
        config["output_folder"]   = self.cfg_output_folder.get()
        save_config(config)
        self.output_folder.set(config["output_folder"])
        self.config_status_label['text'] = "✔ Configuración guardada."
        self.check_if_ready_to_generate()
    def _importar_historial_micro(self):
        import shutil
        from tkinter import filedialog, messagebox
        
        filepath = filedialog.askopenfilename(
            title="Seleccionar archivo de Historial de Microbiología (.xlsx)",
            filetypes=[("Excel files", "*.xlsx")]
        )
        if not filepath:
            return
            
        confirm = messagebox.askyesno(
            "Confirmar Importación", 
            "Esto reemplazará tu base de datos de microbiología actual.\n\n"
            "Se hará una copia de seguridad automática de tu base actual por seguridad.\n\n"
            "¿Deseas continuar?"
        )
        
        if confirm:
            try:
                # Respaldo de la base actual en _backups/ y carga del Excel en la base SQLite
                n = import_micro_history_xlsx(filepath, MICRO_HISTORY, reemplazar=True)
                messagebox.showinfo("Éxito", f"Se importaron {n} registro(s) de microbiología.\n\n"
                                    "El programa usará esta base de datos a partir de ahora.")
            except Exception as e:
                logging.error(f"Error importando historial micro: {e}")
                messagebox.showerror("Error", f"No se pudo cargar el archivo.\nAsegúrate de no tener el Excel abierto.\n\nDetalle:\n{e}")
    
    def _exportar_historial_micro(self):
        path = filedialog.asksaveasfilename(
            title="Exportar historial de microbiología",
            defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
            initialfile=f"Historial_Microbiologia_{datetime.now().strftime('%Y%m%d')}.xlsx")
        if not path:
            return
        try:
            n = export_micro_history_xlsx(path, MICRO_HISTORY)
            if messagebox.askyesno("Exportado", f"Se exportaron {n} registro(s).\n\n¿Abrir el archivo?"):
                self._open_file_path(path)
        except Exception as e:
            logging.error(f"Error exportando historial micro: {e}")
            messagebox.showerror("Error", f"No se pudo exportar:\n{e}")

    def _abrir_ventana_restaurar(self):
        import glob
        import re
        import shutil
        from tkinter import messagebox
        
        backup_dir = os.path.join(APP_DIR, "_backups")
        if not os.path.exists(backup_dir):
            messagebox.showinfo("Sin backups", "No se encontró la carpeta de backups automáticos.")
            return
            
        backups = glob.glob(os.path.join(backup_dir, "*.bak"))
        if not backups:
            messagebox.showinfo("Sin backups", "No hay backups guardados actualmente.")
            return
            
        # Ordenar los backups del más nuevo al más viejo
        backups.sort(key=os.path.getmtime, reverse=True)
        
        top = tk.Toplevel(self.root)
        top.title("Bóveda de Backups Automáticos")
        top.transient(self.root)
        top.geometry("650x300")
        top.configure(bg="#D4E6F1")
        top.grab_set()
        
        ttk.Label(top, text="Selecciona la copia de seguridad que deseas restaurar:", font=("Segoe UI", 9, "bold"), background="#D4E6F1", foreground="#154360").pack(pady=10, padx=10, anchor="w")
        
        frame_lista = ttk.Frame(top)
        frame_lista.pack(fill=tk.BOTH, expand=True, padx=10)
        
        scrollbar = ttk.Scrollbar(frame_lista)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        lista = tk.Listbox(frame_lista, yscrollcommand=scrollbar.set, font=("Consolas", 9), selectbackground="#3498DB")
        lista.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=lista.yview)
        
        for b in backups:
            fname = os.path.basename(b)
            # Extraer fecha de modificación humana
            mtime = datetime.fromtimestamp(os.path.getmtime(b)).strftime('%d/%m/%Y %H:%M:%S')
            lista.insert(tk.END, f"{mtime}  |  {fname}")
            
        lista.selection_set(0)
        
        def _restaurar():
            sel = lista.curselection()
            if not sel: return
            
            b_path = backups[sel[0]]
            b_name = os.path.basename(b_path)
            
            # Adivinar el nombre del archivo original quitando la fecha y el .bak
            original_name = re.sub(r'_\d{8}_\d{6}_\d+(\.[^.]+)\.bak$', r'\1', b_name)
            
            confirm = messagebox.askyesno(
                "Confirmar Restauración", 
                f"¿Estás seguro de restaurar este archivo?\n\n"
                f"Archivo que se recuperará: {original_name}\n"
                f"Fecha del backup: {lista.get(sel[0]).split('|')[0].strip()}\n\n"
                f"¡OJO! Esto sobrescribirá la versión actual de tu archivo."
            )
            
            if confirm:
                dest_path = os.path.join(APP_DIR, original_name)
                try:
                    shutil.copy2(b_path, dest_path)
                    top.destroy()
                    messagebox.showinfo("Éxito", f"El archivo '{original_name}' ha sido restaurado correctamente.\n\nSi restauraste la 'config', cierra y vuelve a abrir el programa para ver los cambios.")
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo restaurar (¿Quizás tienes el archivo abierto en Excel?):\n\n{e}")
                    
        btn_frame = ttk.Frame(top)
        btn_frame.pack(fill=tk.X, pady=10, padx=10)
        btn_frame.configure(style="TFrame")
        ttk.Button(btn_frame, text="✅ Restaurar Seleccionado", command=_restaurar, style="Accent.TButton").pack(side=tk.RIGHT)
        ttk.Button(btn_frame, text="Cancelar", command=top.destroy).pack(side=tk.RIGHT, padx=5)

    def open_selected_pdf(self):
        if not self.full_pdf_path: return
        try:
            if sys.platform == "win32":    os.startfile(self.full_pdf_path)
            elif sys.platform == "darwin": subprocess.Popen(["open", self.full_pdf_path])
            else:                          subprocess.Popen(["xdg-open", self.full_pdf_path])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el PDF:\n{e}")

    def select_pdf(self):
        path = filedialog.askopenfilename(
            title="Selecciona el Packing List en PDF",
            filetypes=[("PDF files", "*.pdf")],
            initialdir=config.get("pdf_folder", "")
        )
        if path:
            self.load_pdf(path)

    def load_pdf(self, path):
        """Selecciona un PDF y carga sus datos de inmediato (sin el clic extra del Paso 2)."""
        if not path or not os.path.exists(path):
            messagebox.showwarning("PDF no encontrado", f"No existe el archivo:\n{path}")
            return
        self.pdf_path.set(os.path.basename(path))
        self.full_pdf_path = path
        self.selected_products = None
        self.process_button['state']  = tk.NORMAL
        self.view_pdf_button['state'] = tk.NORMAL
        self._set_step_done(1, True)
        self._add_recent_pdf(path)
        self.process_pdf(elegir=True)

    def _add_recent_pdf(self, path):
        recientes = [p for p in config.get("recent_pdfs", []) if os.path.normcase(p) != os.path.normcase(path)]
        config["recent_pdfs"] = ([path] + recientes)[:10]
        try:
            save_config(config)
        except Exception as e:
            logging.error(f"No se pudo guardar recientes: {e}")

    def open_recent_pdfs_menu(self):
        """Menú con los últimos PDFs abiertos y los más nuevos de la carpeta de Packing Lists."""
        menu = tk.Menu(self.root, tearoff=0)
        vistos = set()

        def _item(path):
            try:
                fecha = datetime.fromtimestamp(os.path.getmtime(path)).strftime("%d/%m %H:%M")
            except OSError:
                fecha = "--"
            menu.add_command(label=f"{fecha}   {os.path.basename(path)}",
                             command=lambda p=path: self.load_pdf(p))
            vistos.add(os.path.normcase(path))

        recientes = [p for p in config.get("recent_pdfs", []) if os.path.exists(p)]
        if recientes:
            menu.add_command(label="Abiertos recientemente", state=tk.DISABLED)
            for p in recientes[:8]:
                _item(p)

        carpeta = config.get("pdf_folder", "")
        nuevos = []
        if carpeta and os.path.isdir(carpeta):
            try:
                nuevos = sorted((os.path.join(carpeta, f) for f in os.listdir(carpeta)
                                 if f.lower().endswith(".pdf")),
                                key=os.path.getmtime, reverse=True)
            except OSError:
                nuevos = []
        nuevos = [p for p in nuevos if os.path.normcase(p) not in vistos][:8]
        if nuevos:
            if recientes:
                menu.add_separator()
            menu.add_command(label="Más nuevos en la carpeta de Packing Lists", state=tk.DISABLED)
            for p in nuevos:
                _item(p)

        if not recientes and not nuevos:
            menu.add_command(label="(sin PDFs recientes)", state=tk.DISABLED)
        if recientes:
            menu.add_separator()
            menu.add_command(label="Limpiar recientes", command=self._clear_recent_pdfs)
        x = self.recent_button.winfo_rootx()
        y = self.recent_button.winfo_rooty() + self.recent_button.winfo_height()
        menu.tk_popup(x, y)

    def _clear_recent_pdfs(self):
        config["recent_pdfs"] = []
        save_config(config)

    def open_output_folder(self):
        folder = getattr(self, "_last_output_dir", "") or self.output_folder.get()
        if not folder: return
        try:
            if sys.platform == "win32":    os.startfile(folder)
            elif sys.platform == "darwin": subprocess.Popen(["open", folder])
            else:                          subprocess.Popen(["xdg-open", folder])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir la carpeta:\n{e}")

    def _build_quality_fields(self, producto):
        """Construye los campos de defectos, soportando modo manual y modo plantilla (Camerican)"""
        fmt_nombre = self.quality_formato.get(producto, tk.StringVar()).get()

        # Encontrar frames del producto (por diccionario: dos productos pueden compartir los primeros 50 caracteres)
        sep = getattr(self, "_quality_frames", {}).get(producto)
        if sep is None or not hasattr(sep, "_quality_fields_frame"):
            return
        parent_frame = sep._quality_fields_frame
        brix_frame = getattr(sep, "_brix_frame", None)

        # Limpiar Frames
        for w in parent_frame.winfo_children(): w.destroy()
        self.quality_vars[producto] = {}
        if brix_frame:
            for w in brix_frame.winfo_children(): w.destroy()
            self.brix_ph_vars[producto] = {}

        if fmt_nombre == CAMERICAN_QUALITY_OPTION:
            # --- MODO LECTURA DE PLANTILLA ---
            tdata = getattr(self, "camerican_template_data", {}).get(producto, {})
            cam_brix_labels = tdata.get("brix_labels", [])
            cam_frutas = tdata.get("frutas", [])
            cam_params = tdata.get("params", [])
            cam_defaults = tdata.get("defaults", {})
            cam_limits = tdata.get("limits", {})

            # Brix/pH Dinámico
            if not cam_brix_labels:
                ttk.Label(brix_frame, text="Asigna una plantilla en el Paso 3 para leer Brix/pH", foreground="#21618C").pack(side=tk.LEFT)
            else:
                brix_ph_cam = {}
                for label_orig, _ in cam_brix_labels:
                    v = tk.StringVar()
                    brix_ph_cam[label_orig] = v
                    ttk.Label(brix_frame, text=label_orig + ":", anchor="e").pack(side=tk.LEFT, padx=(0,4))
                    ttk.Entry(brix_frame, textvariable=v, width=8).pack(side=tk.LEFT, padx=(0,12))
                self.brix_ph_vars[producto] = {"camerican": brix_ph_cam}

            # Matriz de Defectos
            if not cam_params:
                ttk.Label(parent_frame, text="Asigna una plantilla en el Paso 3 para leer los defectos.", foreground="#21618C").pack(pady=4)
            else:
                ttk.Label(parent_frame, text="Resultados de Defectos (Auto-leídos):", font=("Helvetica", 8, "bold")).pack(anchor=tk.W, pady=(4,2))
                cam_frame = ttk.Frame(parent_frame)
                cam_frame.pack(fill=tk.X)
                ttk.Label(cam_frame, text="Parámetro", width=22, font=("Helvetica", 8, "bold")).grid(row=0, column=0, padx=2, sticky="w")
                for ci, fruta in enumerate(cam_frutas):
                    ttk.Label(cam_frame, text=fruta, width=12, font=("Helvetica", 8, "bold")).grid(row=0, column=ci+1, padx=2)
                cam_matrix = {}
                for ri, param in enumerate(cam_params):
                    ttk.Label(cam_frame, text=param, width=22, anchor="w").grid(row=ri+1, column=0, padx=2, pady=1, sticky="w")
                    cam_matrix[param] = {}
                    for ci, fruta in enumerate(cam_frutas):
                        v = tk.StringVar(value=cam_defaults.get(param, {}).get(fruta, ""))
                        cam_matrix[param][fruta] = v
                        entry = ttk.Entry(cam_frame, textvariable=v, width=10)
                        entry.grid(row=ri+1, column=ci+1, padx=2, pady=1)

                        lim_num, lim_tipo, lim_txt = cam_limits.get(param, {}).get(fruta, (None, None, ""))
                        def _make_validator(e, sv, ln, lt2):
                            def _check(*_):
                                val_txt = sv.get().strip()
                                if ln is None or lt2.lower() in ("none", "n/a", "na", ""):
                                    e.configure(foreground="black"); return
                                import re
                                m = re.search(r"(\d+\.?\d*)", val_txt)
                                if not m: e.configure(foreground="black"); return
                                try: e.configure(foreground="red" if float(m.group(1)) > ln else "black")
                                except: e.configure(foreground="black")
                            sv.trace_add("write", _check)
                            _check()
                        _make_validator(entry, v, lim_num, lim_txt)
                self.quality_vars[producto] = {"__camerican_matrix__": cam_matrix, "__frutas__": cam_frutas}
        else:
            # --- MODO MANUAL (FORMATO NORMAL) ---
            brix_var = tk.StringVar()
            ph_var   = tk.StringVar()
            ttk.Label(brix_frame, text="Average Brix:", width=16, anchor="e").pack(side=tk.LEFT, padx=(0,4))
            ttk.Entry(brix_frame, textvariable=brix_var, width=10).pack(side=tk.LEFT, padx=(0,16))
            ttk.Label(brix_frame, text="Average pH:", width=14, anchor="e").pack(side=tk.LEFT, padx=(0,4))
            ttk.Entry(brix_frame, textvariable=ph_var, width=10).pack(side=tk.LEFT)
            self.brix_ph_vars[producto] = {"brix": brix_var, "ph": ph_var}

            fmt = config["quality_formats"].get(fmt_nombre, {})
            params = fmt.get("parametros", [])
            ncols = fmt.get("columnas", 2)

            header = ttk.Frame(parent_frame)
            header.pack(fill=tk.X, padx=4)
            ttk.Label(header, text="Parámetro", width=30, anchor="w", font=("Helvetica", 8, "bold")).pack(side=tk.LEFT)
            if ncols == 3:
                ttk.Label(header, text="Limit", width=12, anchor="center", font=("Helvetica", 8, "bold")).pack(side=tk.LEFT, padx=(0,4))
            ttk.Label(header, text="Results", width=10, anchor="center", font=("Helvetica", 8, "bold")).pack(side=tk.LEFT)
            ttk.Separator(parent_frame, orient="horizontal").pack(fill=tk.X, padx=4, pady=2)

            for param in params:
                nombre = param["nombre"]
                row = ttk.Frame(parent_frame)
                row.pack(fill=tk.X, padx=4, pady=1)
                ttk.Label(row, text=nombre, width=30, anchor="w").pack(side=tk.LEFT)
                if ncols == 3:
                    ttk.Label(row, text=param.get("limit", ""), width=12, anchor="center", foreground="#21618C").pack(side=tk.LEFT, padx=(0,4))
                var = tk.StringVar(value=param.get("defecto", ""))
                ttk.Entry(row, textvariable=var, width=10).pack(side=tk.LEFT)
                self.quality_vars[producto][nombre] = var

            self._refresh_nav()
            add_row = ttk.Frame(parent_frame)
            add_row.pack(anchor=tk.W, padx=4, pady=(4,0))
            self._crear_boton_icono(add_row, "Agregar parámetro", "add.png", lambda p=producto, pf=parent_frame, n=ncols: self._add_quality_param(p, pf, n), style="Small.TButton", emoji="+").pack(side=tk.LEFT)

    def _add_quality_param(self, producto, parent_frame, ncols, nombre="", valor=""):
        """Agrega un campo de parámetro extra al final de la lista (opcionalmente precargado)."""
        # Insertar antes del botón de agregar (último widget)
        widgets = parent_frame.winfo_children()
        add_btn_frame = widgets[-1] if widgets else None

        row = ttk.Frame(parent_frame)
        if add_btn_frame:
            row.pack(fill=tk.X, padx=4, pady=1, before=add_btn_frame)
        else:
            row.pack(fill=tk.X, padx=4, pady=1)

        nombre_var = tk.StringVar()
        ttk.Entry(row, textvariable=nombre_var, width=30).pack(side=tk.LEFT)
        if ncols == 3:
            ttk.Label(row, text="", width=12).pack(side=tk.LEFT, padx=(0,4))
        val_var = tk.StringVar(value=valor)
        ttk.Entry(row, textvariable=val_var, width=10).pack(side=tk.LEFT)

        # Registrar con clave dinámica — se actualiza al escribir el nombre
        key = f"__extra_{len(self.quality_vars[producto])}"
        self.quality_vars[producto][key] = val_var

        def _update_key(*args, k=key):
            new_key = nombre_var.get().strip()
            if new_key and k in self.quality_vars[producto]:
                self.quality_vars[producto][new_key] = self.quality_vars[producto].pop(k)
        nombre_var.trace_add("write", _update_key)
        if nombre:
            nombre_var.set(nombre)
        self._refresh_nav()


    def open_shipment_search(self):
        registros = load_coa_registry(APP_DIR)
        if not registros:
            messagebox.showinfo("Buscar Embarques", "Aún no hay COAs registrados.")
            return
        ShipmentSearchDialog(self.root, registros,
                             self.output_folder.get() or config.get("output_folder", ""),
                             self._open_file_path)

    def _open_learned_templates(self):
        """Ver y olvidar las plantillas aprendidas (Cliente + Producto -> Plantilla)."""
        win = tk.Toplevel(self.root)
        win.title("Plantillas aprendidas")
        win.geometry("760x360")
        win.transient(self.root)
        lb = tk.Listbox(win, font=("Consolas", 9))
        lb.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        def _refresh():
            lb.delete(0, tk.END)
            for k, v in sorted(config.get("learned_templates", {}).items()):
                cli, prod = (k.split("|", 1) + [""])[:2]
                lb.insert(tk.END, f"{cli}  |  {prod}  →  {os.path.basename(v)}")
        def _olvidar():
            sel = lb.curselection()
            if not sel:
                return
            key = sorted(config.get("learned_templates", {}))[sel[0]]
            config["learned_templates"].pop(key, None)
            save_config(config)
            _refresh()
        bf = ttk.Frame(win)
        bf.pack(fill=tk.X, padx=10, pady=(0, 10))
        ttk.Button(bf, text="Cerrar", command=win.destroy).pack(side=tk.RIGHT)
        ttk.Button(bf, text="Olvidar seleccionada", command=_olvidar).pack(side=tk.RIGHT, padx=6)
        _refresh()

    def open_registro(self):
        path = get_registro_path()
        if not os.path.exists(path):
            messagebox.showinfo("Registro", "Aún no hay COAs registrados.")
            return
        try:
            if sys.platform == "win32":    os.startfile(path)
            elif sys.platform == "darwin": subprocess.Popen(["open", path])
            else:                          subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el registro:\n{e}")

    def open_recent_files_menu(self):
        """Muestra un menú desplegable si se generaron múltiples COAs."""
        if not hasattr(self, "last_generated_files") or not self.last_generated_files:
            if self.last_generated_file:
                self._open_file_path(self.last_generated_file)
            else:
                messagebox.showinfo("Abrir COA", "Aún no has generado archivos en esta sesión.")
            return
        if len(self.last_generated_files) == 1:
            self._open_file_path(self.last_generated_files[0])
            return

        menu = tk.Menu(self.root, tearoff=0)
        for fpath in self.last_generated_files:
            fname = os.path.basename(fpath)
            menu.add_command(label=f"📄 {fname}", command=lambda p=fpath: self._open_file_path(p))
        
        x = self.open_file_button.winfo_rootx()
        y = self.open_file_button.winfo_rooty() + self.open_file_button.winfo_height()
        menu.tk_popup(x, y)

    def _open_file_path(self, path):
        """Abre un archivo de disco de forma segura."""
        try:
            if sys.platform == "win32":    os.startfile(path)
            elif sys.platform == "darwin": subprocess.Popen(["open", path])
            else:                          subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el archivo:\n{e}")

    def select_output_folder(self):
        path = filedialog.askdirectory(
            title="Selecciona la carpeta para guardar los COA",
            initialdir=config.get("output_folder", "")
        )
        if path:
            self._set_step_done(4, True)
        if path:
            self.output_folder.set(path)
            self.check_if_ready_to_generate()

    def process_pdf(self, elegir=True, seleccion=None):
        """
        Extrae el PDF y carga los productos. Con 2+ productos abre el selector
        (salvo que venga `seleccion`, p. ej. al restaurar la sesión).
        """
        if not self.full_pdf_path:
            return
        self.clear_products()

        # 1. Feedback visual: cambiar cursor a reloj de arena y desactivar botón temporalmente
        self.root.config(cursor="watch")
        self.process_button['state'] = tk.DISABLED
        self.status_label['text'] = "Extrayendo información del PDF... Por favor espere."
        self.root.update_idletasks()

        try:
            self.all_data = extract_data_from_pdf(self.full_pdf_path)
            if not self.all_data.get("products"):
                messagebox.showerror("Error de Lectura", "No se pudieron extraer productos del PDF.")
                return
            todos = sorted(set(p['producto'] for p in self.all_data['products']))
            if seleccion is not None:
                productos = [p for p in todos if p in seleccion] or todos
            elif len(todos) > 1 and elegir:
                self.root.config(cursor="")
                dlg = ProductSelectorDialog(self.root, todos, resumen_productos(self.all_data['products']),
                                            preseleccion=self.selected_products or None)
                self.root.wait_window(dlg)
                if dlg.result is None:
                    self.status_label['text'] = "Carga cancelada. Usa 'Elegir Productos / Recargar' para volver a intentarlo."
                    self.all_data = {}
                    return
                productos = [p for p in todos if p in dlg.result]
            else:
                productos = todos
            self.selected_products = productos
            self.update_summary_text()
            self._fill_editable_fields()
            self._show_step_25()
            for prod in productos:
                self.add_product_widget(prod)
            if seleccion is None:
                self._precargar_calidad()
            omitidos = len(todos) - len(productos)
            extra = f" ({omitidos} omitido(s))" if omitidos else ""
            self.status_label['text']     = f"{len(productos)} producto(s) cargado(s){extra}. Asigne plantillas."
            self._set_step_done(2, True)
            embarque_v = self.edit_embarque.get().strip() or self.all_data["general_info"].get("embarque","")
            po_v       = self.edit_po.get().strip()       or self.all_data["general_info"].get("po","")
            self.work_label.config(
                text=f"  Trabajando en:  {embarque_v}  ·  PO {po_v}  " if embarque_v else "")
            if embarque_v:
                self._check_embarque_duplicado(embarque_v, po_v)
            self.view_pdf_button['state'] = tk.NORMAL
            self._refresh_nav()
        except Exception as e:
            messagebox.showerror("Error Crítico", f"Error al procesar el PDF:\n{e}")
        finally:
            # 2. Restaurar cursor y estado del botón SIEMPRE
            self.root.config(cursor="")
            self.process_button['state'] = tk.NORMAL

    def _fill_editable_fields(self):
        """Precarga los campos editables y siempre muestra el selector de formato."""
        info = self.all_data.get("general_info", {})
        self.edit_embarque.set(info.get("embarque", ""))
        self.edit_fecha.set(info.get("fecha_embarque", ""))
        self.edit_cliente.set(info.get("cliente", ""))
        self.edit_po.set(info.get("po", ""))
        self.edit_contenedor.set(info.get("contenedor", ""))
        self.edit_sello.set(info.get("sello", ""))
        self.edit_recorder.set(info.get("recorder", ""))
        load_raw = info.get("load_type", "")
        self.edit_palletized.set(detect_palletized(load_raw) or "pallet")

        for w in self.brix_ph_frame.winfo_children():
            w.destroy()
            
        self.brix_ph_vars    = {}
        self.quality_formato = {}
        self.quality_vars    = {}
        self.camerican_template_data = {} 
        
        productos = self._productos_cargados()
        cliente_actual = self.all_data.get("general_info", {}).get("cliente", "")
        es_camerican   = is_camerican(cliente_actual)
        self._quality_frames = {}

        for i, prod in enumerate(productos):
            sep = ttk.LabelFrame(self.brix_ph_frame, text=prod[:50], padding=6)
            sep.pack(fill=tk.X, pady=4, padx=4)
            self._quality_frames[prod] = sep

            # Frame Brix / pH
            row_bp = ttk.Frame(sep)
            row_bp.pack(fill=tk.X, pady=(0,4))
            sep._brix_frame = row_bp 

            # Frame Selector
            row_fmt = ttk.Frame(sep)
            row_fmt.pack(fill=tk.X, pady=(0,4))

            # Obtener lista y ordenarla alfabéticamente
            opciones = sorted(list(config["quality_formats"].keys()), key=lambda x: x.lower())
            if es_camerican:
                opciones.insert(0, CAMERICAN_QUALITY_OPTION)

            auto_fmt = CAMERICAN_QUALITY_OPTION if es_camerican else _detect_quality_format(prod, cliente_actual)
            fmt_var = tk.StringVar(value=auto_fmt if auto_fmt in opciones else (opciones[0] if opciones else ""))
            self.quality_formato[prod] = fmt_var

            ttk.Label(row_fmt, text="Formato calidad:", width=16, anchor="e").pack(side=tk.LEFT, padx=(0,4))
            fmt_combo = ttk.Combobox(row_fmt, textvariable=fmt_var, values=opciones, state="readonly", width=28)
            fmt_combo.pack(side=tk.LEFT, padx=(0,8))
            
            self._crear_boton_icono(row_fmt, "Cargar campos", "load.png", lambda p=prod: self._build_quality_fields(p), style="Small.TButton", size=(14,14), emoji="🔄").pack(side=tk.LEFT)
            ttk.Button(row_fmt, text="🔍 Historial Calidad", style="Small.TButton",
                       command=lambda p=prod: self._abrir_historial_calidad(p)).pack(side=tk.LEFT, padx=(6,0))
            sep._hist_label = ttk.Label(row_fmt, text="", font=("Segoe UI", 8, "italic"))
            sep._hist_label.pack(side=tk.LEFT, padx=(8,0))

            # Frame Defectos
            fields_frame = ttk.Frame(sep)
            fields_frame.pack(fill=tk.X)
            sep._quality_fields_frame = fields_frame
            self.quality_vars[prod] = {}

            self._build_quality_fields(prod)

    def update_summary_text(self):
        self.summary_text.config(state=tk.NORMAL)
        self.summary_text.delete(1.0, tk.END)
        info = self.all_data.get("general_info", {})
        self.summary_text.insert(tk.END,
            f"Cliente:    {info.get('cliente', 'No encontrado')}\n"
            f"Embarque:   {info.get('embarque', 'No encontrado')}\n"
            f"Fecha Emb.: {info.get('fecha_embarque', 'No encontrada')}\n"
            f"PO Número:  {info.get('po', 'No encontrado')}\n"
            f"Contenedor: {info.get('contenedor', 'No encontrado')}"
        )
        self.summary_text.config(state=tk.DISABLED)

    def _get_available_templates(self):
        """Retorna un diccionario {nombre_relativo: ruta_completa} de los templates .docx."""
        folder = config.get("template_folder", "")
        if not folder or not os.path.isdir(folder):
            return {}
        templates = {}
        for root_dir, _, files in os.walk(folder):
            for f in files:
                if f.lower().endswith(".docx") and not f.startswith("~$") and not f.upper().startswith("COA_"):
                    rel = os.path.relpath(os.path.join(root_dir, f), folder)
                    templates[rel] = os.path.join(root_dir, f)
        return templates
    
    def _find_template_auto(self, producto):
        """Busca recursivamente un template que coincida con producto/cliente.
        Si el producto es un mix, busca Template_Mix en la carpeta del cliente."""
        template_folder = config.get("template_folder", "")
        if not template_folder or not os.path.isdir(template_folder):
            return ""
        cliente = self.all_data.get("general_info", {}).get("cliente", "").lower()
        prod_lower = producto.lower()

        # ── Caso Mix: buscar Template_Mix en carpeta del cliente ─────────
        if is_mix_text(producto):
            cliente_words = [w for w in re.split(r"[\s\-_/]+", cliente)
                             if len(w) > 2]
            for dirpath, _, files in os.walk(template_folder):
                folder_low = dirpath.lower()
                # La carpeta debe corresponder al cliente
                if not any(w in folder_low for w in cliente_words):
                    continue
                for fname in files:
                    if (fname.lower().startswith("template_mix")
                            and fname.lower().endswith(".docx")):
                        return os.path.join(dirpath, fname)

        # ── Caso normal: buscar por palabras clave del producto ──────────
        ignore = {"iqf", "frozen", "organic", "conventional", "the", "and", "with",
                  "de", "del", "para", "por", "fresh", "sliced", "blend", "mixed",
                  "mix", "berry", "fruit", "assorted"}
        prod_words = [w for w in re.split(r"[\s\-_/&+]+", prod_lower)
                      if len(w) > 2 and w not in ignore]
        cliente_words = [w for w in re.split(r"[\s\-_/]+", cliente)
                         if len(w) > 2 and w not in ignore]

        best_path  = ""
        best_score = 0
        best_fname_score = -1
        for dirpath, _, files in os.walk(template_folder):
            for fname in files:
                # ignorar temporales de Word y COAs ya generados que quedaron en la carpeta
                if not fname.lower().endswith(".docx") or fname.startswith("~$") or fname.upper().startswith("COA_"):
                    continue
                fpath      = os.path.join(dirpath, fname)
                score      = score_template_candidate(producto, cliente, fpath, ignore)
                fname_score = score_template_candidate(producto, "", fpath, ignore)
                if score > best_score or (score == best_score and fname_score > best_fname_score):
                    best_score = score
                    best_fname_score = fname_score
                    best_path = fpath
        return best_path if best_score >= 4 else ""

    def add_product_widget(self, producto):
        # Contenedor principal para este producto y su resumen
        prod_container = ttk.Frame(self.products_frame)
        prod_container.pack(fill=tk.X, pady=4)

        # Fila superior: Botón de asignación, Ojito y Etiqueta
        top_row = ttk.Frame(prod_container)
        top_row.pack(fill=tk.X)
        
        nombre = producto[:40] + ("..." if len(producto) > 40 else "")
        btn = ttk.Button(top_row, text=f"Asignar Plantilla para '{nombre}'",
                         command=lambda p=producto: self.select_template(p))
        btn.pack(side=tk.LEFT)
        
        # --- NUEVO: BOTÓN DE PREVISUALIZACIÓN (OJITO) ---
        btn_prev = self._crear_boton_icono(
            top_row, "", "view.png",
            lambda p=producto: self._preview_template(p),
            style="Small.TButton", size=(16, 16), emoji="👁️"
        )
        btn_prev.pack(side=tk.LEFT, padx=(4, 2))
        btn_prev.configure(state=tk.DISABLED) # Se activa solo cuando hay ruta válida

        btn_quitar = ttk.Button(top_row, text="✖", width=3, style="Small.TButton",
                                command=lambda p=producto: self._clear_template_for_product(p))
        btn_quitar.pack(side=tk.LEFT, padx=(0, 6))
        btn_quitar.configure(state=tk.DISABLED)

        # Selector desplegable directo de plantillas
        tmps = self._get_available_templates()
        if tmps:
            combo_var = tk.StringVar(value="-- Seleccionar Plantilla --")
            combo = ttk.Combobox(top_row, textvariable=combo_var, values=list(tmps.keys()), state="readonly", width=28)
            combo.pack(side=tk.LEFT, padx=(0, 6))
            combo.bind("<<ComboboxSelected>>", lambda e, p=producto, t=tmps, cv=combo_var: self._set_template_for_product(p, t[cv.get()], learn=True))
        
        lv = tk.StringVar(value="Buscando plantilla...")
        lbl = ttk.Label(top_row, textvariable=lv, font=("Segoe UI", 9, "bold"))
        lbl.pack(side=tk.LEFT, padx=5)
        
        self.product_widgets[producto] = {
            'button': btn, 'label_var': lv, 'path': '',
            'preview_btn': btn_prev,
            'clear_btn': btn_quitar,
            'micro_formato': list(config["micro_formats"].keys())[0]
        }

        # Resumen de lotes y fechas debajo del botón
        df = [p for p in self.all_data.get('products', []) if p['producto'] == producto]
        if df:
            lotes_unicos = list(dict.fromkeys(p['lote'] for p in df))
            fechas_unicas = list(dict.fromkeys(p['fecha_produccion'] for p in df if p['fecha_produccion']))
            try:
                total_cajas = sum(float(p['cantidad']) for p in df if p['cantidad'].replace('.', '', 1).isdigit())
            except:
                total_cajas = 0
            
            texto_resumen = f"📦 Lotes: {', '.join(lotes_unicos)}  |  📅 Fechas: {', '.join(fechas_unicas)}  |  📊 Total: {int(total_cajas)} cajas"
            ttk.Label(prod_container, text=texto_resumen, font=("Segoe UI", 8, "italic")).pack(anchor=tk.W, padx=5, pady=(2, 0))

        # 1. Plantilla aprendida (elegida antes a mano para este cliente+producto)
        # 2. Autodetección por puntaje
        learned = self._learned_template(producto)
        auto_path = learned or self._find_template_auto(producto)
        if auto_path:
            self._set_template_for_product(producto, auto_path, origen="aprendida" if learned else "auto")
        else:
            lv.set("Ninguna plantilla seleccionada.")

    def _clear_template_for_product(self, producto):
        """Desasigna la plantilla: el producto se omitirá al generar."""
        w = self.product_widgets.get(producto)
        if not w:
            return
        w['path'] = ''
        w['label_var'].set("Sin plantilla — se omitirá al generar.")
        w['button'].configure(style="TButton")
        for k in ('preview_btn', 'clear_btn'):
            if k in w:
                w[k].configure(state=tk.DISABLED)
        self.check_if_ready_to_generate()

    def _productos_cargados(self):
        """Productos elegidos en el selector (o todos los del PDF)."""
        todos = sorted(set(p["producto"] for p in self.all_data.get("products", [])))
        sel = getattr(self, "selected_products", None)
        return [p for p in todos if p in sel] if sel else todos

    def _lotes_base(self, producto):
        """Lotes base (sin sufijo -N) del producto, en el orden del PDF."""
        lotes = []
        for p in self.all_data.get("products", []):
            if p["producto"] == producto:
                base = p["lote"].split("-")[0]
                if base not in lotes:
                    lotes.append(base)
        return lotes

    def _precargar_calidad(self):
        """Precarga calidad SOLO si coincide la misma combinación exacta de lotes."""
        history = load_quality_history()
        if not history:
            return
        cliente = self._cliente_actual()
        for prod in self.quality_formato:
            exacto, parciales = find_quality_matches(history, cliente, prod, self._lotes_base(prod),
                                                     normalizar_cliente=canonical_client)
            label = getattr(self._quality_frames.get(prod), "_hist_label", None)
            if exacto:
                self._aplicar_calidad(prod, exacto)
                msg, color = f"✔ Precargado del historial ({exacto.get('fecha', '')})", "green"
            elif parciales:
                msg, color = f"ℹ {len(parciales)} registro(s) con lotes en común — revisa 🔍 Historial", "#B9770E"
            else:
                continue
            if label is not None:
                label.config(text=msg, foreground=color)

    def _abrir_historial_calidad(self, producto):
        history = load_quality_history()
        if not history:
            messagebox.showinfo("Historial de Calidad", "Aún no hay registros de calidad guardados.\n"
                                "Se guardan automáticamente al generar COAs.")
            return
        QualityHistoryDialog(self.root, history, producto, self._lotes_base(producto),
                             on_load=lambda rec, p=producto: (self._aplicar_calidad(p, rec), self._refresh_nav()))

    def _productos_con_plantilla(self):
        return {p for p, w in self.product_widgets.items() if w.get('path')}

    def select_template(self, producto):
        path = filedialog.askopenfilename(
            title=f"Selecciona el template para: {producto}",
            filetypes=[("Word files", "*.docx")],
            initialdir=config.get("template_folder", "")
        )
        if path:
            self._set_template_for_product(producto, path, learn=True)

    def _preview_template(self, producto):
        """Abre directamente la plantilla Word asignada al producto."""
        path = self.product_widgets.get(producto, {}).get('path', '')
        if not path or not os.path.exists(path):
            messagebox.showwarning("Sin Plantilla", f"No hay una plantilla asignada o válida para '{producto}'.")
            return
        try:
            if sys.platform == "win32":    os.startfile(path)
            elif sys.platform == "darwin": subprocess.Popen(["open", path])
            else:                          subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir la plantilla Word:\n{e}")        

    def _refresh_camerican_fields(self, producto, template_path):
        """Lee silenciosamente la plantilla y actualiza si está en modo Camerican."""
        try:
            tdoc = Document(template_path)
            cam_brix_labels = read_camerican_brix_labels(tdoc)
            cam_frutas, cam_params, _, cam_defaults, cam_limits = read_camerican_defect_structure(tdoc)
            
            if not hasattr(self, "camerican_template_data"):
                self.camerican_template_data = {}
                
            self.camerican_template_data[producto] = {
                "brix_labels": cam_brix_labels,
                "frutas": cam_frutas,
                "params": cam_params,
                "defaults": cam_defaults,
                "limits": cam_limits
            }
        except Exception as e:
            logging.warning(f"_refresh_camerican_fields error: {e}")
            return

        # Refrescar los campos solo si el usuario tiene seleccionado el Modo Plantilla
        if self.quality_formato.get(producto, tk.StringVar()).get() == CAMERICAN_QUALITY_OPTION:
            self._build_quality_fields(producto)

    def clear_products(self):
        self.open_folder_button.pack_forget()
        self.open_file_button.pack_forget()
        for w in self.products_frame.winfo_children():
            w.destroy()
        self.product_widgets  = {}
        self._micro_results   = {}
        self._micro_formatos  = {}
        self._productos_lotes = {}
        self._productos_agg   = {}
        self.summary_text.config(state=tk.NORMAL)
        self.summary_text.delete(1.0, tk.END)
        self.summary_text.config(state=tk.DISABLED)
        self.generate_button['state'] = tk.DISABLED
        self.micro_button['state']    = tk.DISABLED
        self.micro_status_label['text'] = "Sin resultados ingresados."
        self.micro_status_label['foreground'] = "#2A4A6B"

    # ── SESION ─────────────────────────────────────────────────────
    def save_session(self):
        """Guarda el estado actual para restaurarlo la proxima vez."""
        try:
            session = {
                "pdf_path":       self.full_pdf_path,
                "output_folder":  self.output_folder.get(),
                "embarque":       self.edit_embarque.get(),
                "cliente":        self.edit_cliente.get(),
                "po":             self.edit_po.get(),
                "contenedor":     self.edit_contenedor.get(),
                "sello":          self.edit_sello.get(),
                "recorder":       self.edit_recorder.get(),
                "palletized":     self.edit_palletized.get(),
                "fecha_embarque": self.edit_fecha.get(),
                "selected_products": list(self.selected_products or []),
                "templates":      {p: w["path"] for p, w in self.product_widgets.items()},
                "micro_formatos": self._micro_formatos,
                "micro_results":  self._micro_results,
                "calidad":        self._snapshot_calidad(),
            }
            save_session_data(session, APP_DIR)
        except Exception as e:
            logging.error(f"No se pudo guardar la sesión: {e}")

    def _snapshot_calidad(self):
        """Formato, Brix/pH y defectos de cada producto en un dict serializable."""
        out = {}
        for prod, fmt_var in self.quality_formato.items():
            bp = self.brix_ph_vars.get(prod, {})
            if "camerican" in bp:
                brix_ph = {"camerican": {k: v.get() for k, v in bp["camerican"].items()}}
            else:
                brix_ph = {k: v.get() for k, v in bp.items() if hasattr(v, "get")}
            q = self.quality_vars.get(prod, {})
            if "__camerican_matrix__" in q:
                defectos = {"__camerican_matrix__": {p: {f: v.get() for f, v in fd.items()}
                                                      for p, fd in q["__camerican_matrix__"].items()}}
            else:
                defectos = {k: v.get() for k, v in q.items()
                            if not k.startswith("__extra_") and hasattr(v, "get")}
            out[prod] = {"formato": fmt_var.get(), "brix_ph": brix_ph, "defectos": defectos}
        return out

    def _aplicar_calidad(self, prod, datos):
        """Carga en pantalla formato, Brix/pH y defectos guardados (sesión o historial)."""
        if prod not in self.quality_formato or not datos:
            return
        fmt = datos.get("formato", "")
        if fmt and fmt != self.quality_formato[prod].get():
            self.quality_formato[prod].set(fmt)
            self._build_quality_fields(prod)
        bp_vars = self.brix_ph_vars.get(prod, {})
        bp = datos.get("brix_ph", {})
        if "camerican" in bp and "camerican" in bp_vars:
            for k, v in bp["camerican"].items():
                if k in bp_vars["camerican"]:
                    bp_vars["camerican"][k].set(v)
        else:
            for k in ("brix", "ph"):
                if k in bp and k in bp_vars:
                    bp_vars[k].set(bp[k])
        q_vars = self.quality_vars.get(prod, {})
        defectos = datos.get("defectos", {})
        if "__camerican_matrix__" in defectos and "__camerican_matrix__" in q_vars:
            for p, fd in defectos["__camerican_matrix__"].items():
                for f, v in fd.items():
                    if f in q_vars["__camerican_matrix__"].get(p, {}):
                        q_vars["__camerican_matrix__"][p][f].set(v)
            return
        sep = self._quality_frames.get(prod)
        ncols = config["quality_formats"].get(self.quality_formato[prod].get(), {}).get("columnas", 2)
        for nombre, valor in defectos.items():
            if nombre in q_vars:
                q_vars[nombre].set(valor)
            elif sep is not None and nombre.strip():
                # parámetro extra agregado a mano
                self._add_quality_param(prod, sep._quality_fields_frame, ncols, nombre=nombre, valor=valor)

    def load_session(self):
        """Carga sesion guardada. Devuelve dict o None."""
        try:
            return load_session_data(APP_DIR)
        except Exception:
            pass
        return None

    def restore_session(self, session):
        """Intenta restaurar una sesion guardada."""
        pdf = session.get("pdf_path", "")
        if not pdf or not os.path.exists(pdf):
            return
        emb = session.get("embarque", "")
        cli = session.get("cliente", "")
        po  = session.get("po", "")
        resp = messagebox.askyesno(
            "Restaurar sesion",
            "Sesion guardada encontrada:\n\n"
            f"  PDF:      {os.path.basename(pdf)}\n"
            f"  Embarque: {emb}\n"
            f"  Cliente:  {cli}\n\n"
            "Deseas continuar donde lo dejaste?"
        )
        if not resp:
            return
        self.full_pdf_path = pdf
        self.pdf_path.set(os.path.basename(pdf))
        self.process_button["state"]  = tk.NORMAL
        self.view_pdf_button["state"] = tk.NORMAL
        self._set_step_done(1, True)
        if session.get("output_folder"):
            self.output_folder.set(session["output_folder"])
        # 1. Releer el PDF con los mismos productos elegidos (sin mostrar el selector)
        self.process_pdf(elegir=False, seleccion=session.get("selected_products") or None)
        if not self.all_data.get("products"):
            return
        # 2. Recién ahora pisar los campos con lo editado (antes _fill_editable_fields los sobreescribía)
        self.edit_embarque.set(emb)
        self.edit_cliente.set(cli)
        self.edit_po.set(po)
        self.edit_fecha.set(session.get("fecha_embarque", self.edit_fecha.get()))
        self.edit_contenedor.set(session.get("contenedor", ""))
        self.edit_sello.set(session.get("sello", ""))
        self.edit_recorder.set(session.get("recorder", ""))
        self.edit_palletized.set(session.get("palletized", "pallet"))
        # 3. Plantillas: respetar las asignadas y también las quitadas a propósito
        templates = session.get("templates", {})
        for prod in self.product_widgets:
            if prod not in templates:
                continue
            path = templates[prod]
            if path and os.path.exists(path):
                self._set_template_for_product(prod, path)
            elif not path:
                self._clear_template_for_product(prod)
        # 4. Calidad (después de las plantillas: Camerican reconstruye campos al asignarlas)
        for prod, datos in session.get("calidad", {}).items():
            self._aplicar_calidad(prod, datos)
        self._micro_formatos = session.get("micro_formatos", {})
        self._micro_results  = session.get("micro_results",  {})
        if self._micro_results:
            total = sum(1 for p in self._micro_results.values()
                        for l in p.values() for v in l.values() if v)
            self.micro_status_label["text"]       = f"Micro restaurada: {total} campo(s)."
            self.micro_status_label["foreground"] = "green"
        if emb:
            self.work_label.config(text=f"  Trabajando en:  {emb}  ·  PO {po}  ")
        self.micro_button["state"] = tk.NORMAL
        self.check_if_ready_to_generate()
        self.status_label["text"] = "  Sesion restaurada correctamente."

    def reset_all(self):
        """Limpia todo y vuelve al estado inicial."""
        if self.product_widgets or self.all_data:
            if not messagebox.askyesno("Nueva carga",
                    "¿Limpiar todo y empezar de nuevo?\n\nSe perderán los datos actuales."):
                return
        # Limpiar productos y estado
        self.clear_products()
        # Resetear PDF
        self.pdf_path.set("")
        self.full_pdf_path = ""
        self.all_data      = {}
        self.selected_products = None
        self.last_generated_file = None
        # Resetear campos editables
        for var in [self.edit_embarque, self.edit_cliente, self.edit_po,
                    self.edit_contenedor, self.edit_sello, self.edit_recorder]:
            var.set("")
        self.edit_palletized.set("pallet")
        # Limpiar brix/ph y calidad
        for w in self.brix_ph_frame.winfo_children():
            w.destroy()
        self.brix_ph_vars    = {}
        self.quality_formato = {}
        self.quality_vars    = {}
        # Ocultar paso 2.5
        self.s25.pack_forget()
        # Resetear botones
        self.process_button['state']  = tk.DISABLED
        self.view_pdf_button['state'] = tk.DISABLED
        # Resetear work_label y status
        self.work_label.config(text="")
        self.status_label['text'] = "  Listo para empezar."
        # Scroll al tope
        self._gen_canvas.yview_moveto(0)

    def _set_step_done(self, step, done):
        """Marca un paso como completo respetando ABSOLUTAMENTE el tema actual."""
        if not hasattr(self, "_step_status"):
            self._step_status = {}
        self._step_status[step] = done

        frame = self._step_frames.get(step)
        if not frame:
            return
            
        labels = {
            1: "  1 · Packing List",
            2: "  2 · Cargar Datos",
            3: "  3 · Plantillas por Producto",
            4: "  4 · Carpeta de Destino",
            5: "  5 · Microbiología",
            6: "  6 · Generar Archivos",
        }
        base = labels.get(step, "")
        
        t = getattr(self, "current_theme_colors", None)
        if not t:
            return

        style = ttk.Style()
        if done:
            frame.configure(text=base + "  \u2714")
            try:
                # Usa el color de éxito y el fondo completado del tema actual
                style.configure(f"Done{step}.TLabelframe.Label", background=t["done_bg"], foreground=t["success"], font=("Segoe UI", 9, "bold"))
                style.configure(f"Done{step}.TLabelframe", background=t["done_bg"], bordercolor=t["success"])
                frame.configure(style=f"Done{step}.TLabelframe")
            except Exception:
                pass
        else:
            frame.configure(text=base)
            try:
                frame.configure(style="TLabelframe")
            except Exception:
                pass

    def check_if_ready_to_generate(self):
        # Evaluamos si AL MENOS UN producto tiene plantilla (any) en vez de TODOS (all)
        any_set = any(w['path'] for w in self.product_widgets.values())
        
        # Actualizar checkmarks
        self._set_step_done(3, bool(any_set and self.product_widgets))
        self._set_step_done(4, bool(self.output_folder.get()))
        self._set_step_done(5, bool(self._micro_results))
        
        if self.output_folder.get() and any_set and self.product_widgets:
            self.generate_button['state'] = tk.NORMAL
            self.micro_button['state']    = tk.NORMAL
            self.status_label['text']     = "  \u2714 Listo para generar (los productos sin plantilla serán omitidos)."
        else:
            self.generate_button['state'] = tk.DISABLED

    def _prepare_lotes(self):
        """Agrupa lotes por producto. Llena _productos_lotes y _productos_agg."""
        self._productos_lotes = {}
        self._productos_agg   = {}
        for producto, widgets in self.product_widgets.items():
            try:
                if not widgets['path']: continue
                df = [p for p in self.all_data['products'] if p['producto'] == producto]
                if not df: continue
                agg = {}
                for lot in df:
                    base = lot['lote'].split('-')[0]
                    try:    qty = float(lot['cantidad'])
                    except: qty = 0
                    if base not in agg:
                        agg[base] = {'cantidad_total': qty, 'fecha_produccion': lot['fecha_produccion']}
                    else:
                        agg[base]['cantidad_total'] += qty
                self._productos_lotes[producto] = list(agg.keys())
                self._productos_agg[producto]   = agg
            except Exception as e:
                    import traceback
                    logging.error(f"Error generando {producto}: {traceback.format_exc()}")
                    messagebox.showerror(
                        "Error en Producto", 
                        f"Ocurrió un error al generar '{producto[:30]}':\n{e}\n\nEl programa continuará con los demás productos."
                    )
                    continue

    def open_micro_dialog(self):
        """Paso 5: abre la ventana de microbiología para ingresar o revisar."""
        self._prepare_lotes()
        cliente_actual = self.edit_cliente.get().strip() or self.all_data["general_info"].get("cliente", "")
        # Si ya se eligió un formato antes, usarlo; si no, auto-detectar por cliente
        productos_formatos = {
            p: self._micro_formatos[p] if p in self._micro_formatos
               else _detect_micro_format(cliente_actual, p)
            for p in self.product_widgets
        }
        # Historial con clientes unificados por alias (registros antiguos con otro nombre también calzan)
        micro_history = {}
        for (cli, prod, lote), rec in load_micro_history().items():
            micro_history.setdefault((canonical_client(cli).lower().strip(), prod, lote), rec)
        dialogo = MicrobiologyInputDialog(
            self.root, self._productos_lotes, productos_formatos,
            canonical_client(cliente_actual), micro_history,
            existing_results=self._micro_results,   # conserva lo ya digitado o restaurado
        )
        self.root.wait_window(dialogo)

        if dialogo.confirmed:
            self._micro_results  = dialogo.get_results()
            self._micro_formatos = dialogo.get_formatos()
            # Contar cuántos campos tienen valor
            total = sum(
                1 for p in self._micro_results.values()
                for l in p.values()
                for v in l.values() if v
            )
            self.micro_status_label['text']       = f"✔ {total} resultado(s) ingresado(s)."
            self.micro_status_label['foreground'] = "green"
            self._set_step_done(5, True)

    def _validar_antes_generar(self):
        """Chequea que todo esté listo. Devuelve lista de problemas, rechazos y campos vacíos."""
        problemas = []
            
        for prod, w in self.product_widgets.items():
            if w['path'] and not os.path.exists(w['path']):
                problemas.append(f"\u26a0 '{prod[:40]}': plantilla no encontrada en disco.")

        if not self.product_widgets:
            problemas.append("\u26a0 No hay productos cargados.")
        activos = self._productos_con_plantilla()

        # --- 0. REVISIÓN DE PLANTILLAS: que tengan dónde escribir cada dato ---
        for prod in sorted(activos):
            path = self.product_widgets[prod]['path']
            if not os.path.exists(path):
                continue
            tipo_micro = None
            if self._micro_results.get(prod):
                fmt_micro = self._micro_formatos.get(prod, "")
                tipo_micro = config["micro_formats"].get(fmt_micro, {}).get("tipo", "simple")
            fmt_cal = self.quality_formato[prod].get() if prod in self.quality_formato else ""
            con_valor = [k for k, v in self.quality_vars.get(prod, {}).items()
                         if not k.startswith("__") and hasattr(v, "get") and v.get().strip()]
            bp = self.brix_ph_vars.get(prod, {})
            espera_brix = "brix" in bp and bool(bp["brix"].get().strip())
            for p in revisar_plantilla(path, tipo_micro, fmt_cal, con_valor, espera_brix):
                problemas.append(f"\U0001F4C4 Plantilla de '{prod[:30]}': {p}")

        # --- 1. VALIDACIÓN DE CALIDAD FUERA DE ESPECIFICACIONES (CAMERICAN) ---
        for prod, q_vars in self.quality_vars.items():
            if prod not in activos:
                continue
            fmt_calidad = self.quality_formato.get(prod, tk.StringVar()).get()
            
            if fmt_calidad == "* Plantilla (Camerican) *" and "__camerican_matrix__" in q_vars:
                cam_limits = self.camerican_template_data.get(prod, {}).get("limits", {})
                for param, f_dict in q_vars["__camerican_matrix__"].items():
                    for fruta, var in f_dict.items():
                        val_txt = var.get().strip()
                        lim_num, _, lim_txt = cam_limits.get(param, {}).get(fruta, (None, None, ""))
                        
                        if lim_num is not None and lim_txt.lower() not in ("none", "n/a", "na", ""):
                            m = re.search(r"(\d+\.?\d*)", val_txt)
                            if m:
                                try:
                                    if float(m.group(1)) > lim_num:
                                        problemas.append(f"🛑 RECHAZO DE CALIDAD ({prod[:20]}):\n   El parámetro '{param}' para {fruta} tiene {val_txt}, pero el límite máximo es {lim_txt}.")
                                except:
                                    pass

        # --- 2. NUEVO: DETECCIÓN DE CAMPOS DE CALIDAD EN BLANCO ---
        campos_vacios = []
        for prod, q_vars in self.quality_vars.items():
            if prod not in activos:
                continue
            fmt_calidad = self.quality_formato.get(prod, tk.StringVar()).get()
            
            # Revisar Brix y pH
            brix_ph = self.brix_ph_vars.get(prod, {})
            if "brix" in brix_ph and not brix_ph["brix"].get().strip():
                campos_vacios.append(f"  • {prod[:25]}: Average Brix en blanco")
            if "ph" in brix_ph and not brix_ph["ph"].get().strip():
                campos_vacios.append(f"  • {prod[:25]}: Average pH en blanco")
                
            # Revisar Brix por label en Camerican
            if "camerican" in brix_ph:
                for lbl_orig, var in brix_ph["camerican"].items():
                    if not var.get().strip():
                        campos_vacios.append(f"  • {prod[:25]}: '{lbl_orig}' en blanco")

            # Revisar parámetros de defectos
            if fmt_calidad == "* Plantilla (Camerican) *" and "__camerican_matrix__" in q_vars:
                for param, f_dict in q_vars["__camerican_matrix__"].items():
                    for fruta, var in f_dict.items():
                        if not var.get().strip():
                            campos_vacios.append(f"  • {prod[:25]}: Defecto '{param}' ({fruta}) en blanco")
            else:
                for param, var in q_vars.items():
                    if not param.startswith("__extra_") and not var.get().strip():
                        campos_vacios.append(f"  • {prod[:25]}: Defecto '{param}' en blanco")

        if campos_vacios:
            if len(campos_vacios) > 5:
                resumen_vacios = "\n".join(campos_vacios[:5]) + f"\n  ... y {len(campos_vacios)-5} campos más."
            else:
                resumen_vacios = "\n".join(campos_vacios)
            problemas.append(f"⚠️ CAMPOS EN BLANCO EN CALIDAD:\n{resumen_vacios}")

        return problemas

    def _asegurar_carpeta_destino(self):
        """Verifica la carpeta de destino ANTES de generar. Devuelve True si se puede continuar."""
        folder = self.output_folder.get().strip()
        if not folder:
            messagebox.showwarning("Carpeta de destino", "Elige la carpeta donde se guardarán los COAs.")
            self.select_output_folder()
            return bool(self.output_folder.get().strip()) and os.path.isdir(self.output_folder.get())
        if not os.path.isdir(folder):
            resp = messagebox.askyesnocancel(
                "Carpeta de destino no existe",
                f"La carpeta de destino no existe:\n\n{folder}\n\n"
                "• Sí → crearla\n• No → elegir otra carpeta\n• Cancelar → no generar")
            if resp is None:
                return False
            if resp:
                try:
                    os.makedirs(folder, exist_ok=True)
                except OSError as e:
                    messagebox.showerror("Carpeta de destino", f"No se pudo crear la carpeta:\n{e}")
                    return False
            else:
                self.select_output_folder()
                if not os.path.isdir(self.output_folder.get()):
                    return False
        # Guardar COAs dentro de la carpeta de plantillas hace que luego se confundan con plantillas
        tpl = config.get("template_folder", "")
        try:
            dentro = bool(tpl) and os.path.commonpath(
                [os.path.abspath(tpl), os.path.abspath(self.output_folder.get())]) == os.path.abspath(tpl)
        except ValueError:   # unidades distintas en Windows
            dentro = False
        if dentro and not messagebox.askyesno(
                "Carpeta de destino",
                "La carpeta de destino está DENTRO de la carpeta de plantillas:\n\n"
                f"{self.output_folder.get()}\n\n"
                "Los COAs generados podrían mezclarse con las plantillas. ¿Generar ahí de todas formas?"):
            return False
        return True

    def generate_coas(self):
        if getattr(self, "_generando", False):
            return
        if not self._asegurar_carpeta_destino():
            return
        # Validar antes de empezar
        problemas = self._validar_antes_generar()
        if problemas:
            detalle = "\n".join(problemas)
            continuar = messagebox.askyesno(
                "Problemas detectados",
                f"Se encontraron los siguientes problemas:\n\n{detalle}\n\n"
                "¿Deseas continuar de todas formas?"
            )
            if not continuar:
                return

        usar_micro = bool(self._micro_results)
        if not usar_micro:
            usar_micro = messagebox.askyesno(
                "Microbiología",
                "No has ingresado resultados microbiológicos.\n\n"
                "¿Deseas ingresarlos ahora antes de generar?\n\n"
                "• Sí → Abre la ventana de ingreso\n"
                "• No → Genera sin llenar microbiología"
            )
            if usar_micro:
                self.open_micro_dialog()
                usar_micro = bool(self._micro_results)

        try:
            ctx, jobs = self._recolectar_trabajos(usar_micro)
        except Exception as e:
            logging.error("Error preparando la generación:\n" + traceback.format_exc())
            messagebox.showerror("Error", f"No se pudo preparar la generación:\n\n{e}")
            return
        if not jobs:
            self.status_label['text'] = "Proceso finalizado. No hay productos con plantilla."
            return

        # Interfaz en modo "trabajando"
        self._generando = True
        self.generate_button['state'] = tk.DISABLED
        self.status_label['text'] = "Generando archivos... puedes seguir mirando la ventana."
        self.open_folder_button.pack_forget()
        self.open_file_button.pack_forget()
        self.progress_bar['value'] = 0
        self._gen_queue = queue.Queue()
        self._gen_respuesta = {"evento": threading.Event(), "valor": False}
        threading.Thread(target=self._worker_generacion, args=(ctx, jobs), daemon=True).start()
        self.root.after(100, self._poll_generacion)

    def _recolectar_trabajos(self, usar_micro):
        """Hilo principal: copia todo lo que hay en pantalla a datos simples para el hilo de trabajo."""
        general_info   = dict(self.all_data["general_info"])
        embarque       = self.edit_embarque.get().strip() or general_info.get("embarque", "SIN_EMBARQUE")
        cliente_actual = self.edit_cliente.get().strip()  or general_info.get("cliente", "")
        general_info.update({
            "embarque":   embarque,
            "cliente":    cliente_actual,
            "po":         self.edit_po.get().strip()         or general_info.get("po", ""),
            "contenedor": self.edit_contenedor.get().strip() or general_info.get("contenedor", ""),
            "sello":      self.edit_sello.get().strip()      or general_info.get("sello", ""),
            "recorder":   self.edit_recorder.get().strip()   or general_info.get("recorder", ""),
            "palletized": self.edit_palletized.get(),
        })
        self._prepare_lotes()

        try:
            usuario = getpass.getuser()
        except Exception:
            usuario = os.environ.get("USERNAME", "")
        carpeta_salida = self.output_folder.get()
        if self.var_subcarpeta.get():
            carpeta_salida = carpeta_embarque(carpeta_salida, embarque, cliente_actual)
        calidad_snapshot = self._snapshot_calidad()

        ctx = {
            "embarque": embarque, "cliente": cliente_actual, "cliente_canonico": canonical_client(cliente_actual),
            "po": general_info.get("po", ""), "usuario": usuario, "carpeta_salida": carpeta_salida,
            "export_pdf": self.var_export_pdf.get(), "fecha_gen": datetime.now().strftime("%d/%m/%Y %H:%M"),
        }

        jobs = []
        for producto, widgets in self.product_widgets.items():
            template_path = widgets['path']
            if not template_path:
                continue  # omitido a propósito por el usuario
            if not os.path.exists(template_path):
                logging.error(f"Plantilla no encontrada para '{producto}': {template_path}")
                continue
            df = [p for p in self.all_data['products'] if p['producto'] == producto]
            if not df:
                continue

            agg              = self._productos_agg.get(producto, {})
            final_lotes      = list(agg.keys())
            final_cantidades = [str(d['cantidad_total']) for d in agg.values()]
            final_fechas     = [d['fecha_produccion']    for d in agg.values()]
            suma_cajas = sum(float(p['cantidad'])         for p in df)
            suma_neto  = sum(float(p['peso_neto_total'])  for p in df)
            suma_bruto = sum(float(p['peso_bruto_total']) for p in df)

            replacements = {
                "Product Name":                  producto,
                "Customer":                      cliente_actual,
                "Shipment Number":               f"{embarque} / {general_info.get('po','')}",
                "FCL Number":                    general_info.get("contenedor", ""),
                "Seal Number":                   general_info.get("sello", ""),
                "Ryan Recorder Number":          general_info.get("recorder", ""),
                "Net Weight per unit":           str(df[0]["peso_x_unidad"]),
                "Net Weight per Container":      f"{suma_neto:.2f}",
                "Gross Weight per Container":    f"{suma_bruto:.2f}",
                "Number of units per Container": f"{int(suma_cajas)}",
                "Manufacture Date":              ", ".join(final_fechas),
                "Expiration Date":               "",
            }
            años_exp = años_vencimiento(cliente_actual, self._micro_formatos.get(producto, ""))
            if años_exp:
                replacements["Expiration Date"] = ", ".join(
                    _calcular_exp(ds, años_exp, "%d/%m/%Y") or "N/A" for ds in final_fechas)

            brix_ph = self.brix_ph_vars.get(producto, {})
            cam_brix_vals = {}
            if is_camerican(cliente_actual) and "camerican" in brix_ph:
                cam_brix_vals = {k: v.get().strip() for k, v in brix_ph["camerican"].items() if v.get().strip()}
            else:
                for clave, etiqueta in (("brix", "Average Brix"), ("ph", "Average pH")):
                    val = brix_ph[clave].get().strip() if clave in brix_ph else ""
                    if val:
                        replacements[etiqueta] = val

            fmt_calidad = self.quality_formato[producto].get() if producto in self.quality_formato else ""
            q_vars = self.quality_vars.get(producto, {})
            quality_matrix, frutas_cam, quality_values = None, [], {}
            if fmt_calidad == CAMERICAN_QUALITY_OPTION and "__camerican_matrix__" in q_vars:
                quality_matrix = {param: {fruta: v.get().strip() for fruta, v in fd.items()}
                                  for param, fd in q_vars["__camerican_matrix__"].items()}
                frutas_cam = list(q_vars.get("__frutas__", []))
            else:
                quality_values = {k: v.get() for k, v in q_vars.items() if not k.startswith("__extra_")}

            fmt_nombre = self._micro_formatos.get(producto, widgets['micro_formato'])
            filename = estilizar_nombre_archivo(embarque, general_info.get('po', 'S_PO'), producto)
            jobs.append({
                "producto": producto, "template_path": template_path,
                "replacements": replacements, "cam_brix_vals": cam_brix_vals,
                "lot_data": {"Lotes": final_lotes, "Cantidades": final_cantidades, "Fechas": final_fechas,
                             "Cliente": cliente_actual, "MicroFormato": self._micro_formatos.get(producto, "")},
                "palletized": general_info.get("palletized", ""),
                "fmt_calidad": fmt_calidad, "quality_matrix": quality_matrix, "frutas_cam": frutas_cam,
                "quality_values": quality_values,
                "usar_micro": usar_micro,
                "micro_per_lote": dict(self._micro_results.get(producto, {})),
                "fmt_micro": fmt_nombre,
                "tipo_micro": config["micro_formats"].get(fmt_nombre, {}).get("tipo", "simple"),
                "filename": filename, "output_path": os.path.join(carpeta_salida, filename),
                "suma_cajas": suma_cajas, "calidad": calidad_snapshot.get(producto),
            })
        return ctx, jobs

    def _preguntar_reintento(self, filename):
        """Desde el hilo de trabajo: pide a la ventana principal que pregunte y espera la respuesta."""
        resp = self._gen_respuesta
        resp["evento"].clear()
        self._gen_queue.put(("bloqueado", filename))
        resp["evento"].wait()
        return resp["valor"]

    def _worker_generacion(self, ctx, jobs):
        """Hilo de trabajo: NO toca widgets; todo aviso va por self._gen_queue."""
        q = self._gen_queue
        generados, registro_filas, errores_pdf, errores = [], [], [], []
        try:
            for i, job in enumerate(jobs, start=1):
                q.put(("progreso", i - 1, len(jobs), f"Generando {job['filename']}..."))
                try:
                    doc = construir_documento(job)
                    while True:
                        try:
                            doc.save(job["output_path"])
                            break
                        except PermissionError:
                            if not self._preguntar_reintento(job["filename"]):
                                raise RuntimeError(f"cancelado: '{job['filename']}' está abierto en Word")
                except Exception as e:
                    logging.error(f"Error generando {job['producto']}:\n{traceback.format_exc()}")
                    errores.append(f"{job['producto'][:40]}: {e}")
                    continue

                generados.append(job["output_path"])
                if ctx["export_pdf"]:
                    q.put(("progreso", i - 1, len(jobs), f"Convirtiendo a PDF: {job['filename']}..."))
                    try:
                        docx_to_pdf(job["output_path"])
                    except Exception as e:
                        logging.error(f"PDF {job['filename']}: {e}")
                        errores_pdf.append(f"{job['filename']}: {e}")

                # Historiales
                if job["usar_micro"]:
                    for lote in job["lot_data"]["Lotes"]:
                        datos = job["micro_per_lote"].get(lote, {})
                        if any(datos.values()):
                            save_micro_history_record(ctx["cliente_canonico"], job["producto"], lote, datos, job["fmt_micro"])
                if job["calidad"]:
                    save_quality_record(ctx["cliente_canonico"], job["producto"], job["lot_data"]["Lotes"], job["calidad"])

                registro_filas.append([
                    ctx["fecha_gen"], ctx["embarque"], ctx["cliente"], ctx["po"], job["producto"],
                    ", ".join(job["lot_data"]["Lotes"]), int(job["suma_cajas"]), job["filename"],
                    job["output_path"], ctx["usuario"], os.path.basename(job["template_path"]), APP_VERSION,
                ])
                q.put(("progreso", i, len(jobs), f"Listo: {job['filename']}"))

            if registro_filas:
                registrar_coa(registro_filas)
            q.put(("fin", {"generados": generados, "errores": errores, "errores_pdf": errores_pdf,
                           "carpeta": ctx["carpeta_salida"], "embarque": ctx["embarque"]}))
        except Exception as e:
            logging.error("Excepción no controlada:\n" + traceback.format_exc())
            q.put(("error", str(e)))

    def _poll_generacion(self):
        """Hilo principal: procesa los avisos del hilo de trabajo."""
        try:
            while True:
                tipo, *datos = self._gen_queue.get_nowait()
                if tipo == "progreso":
                    hechos, total, texto = datos
                    self.progress_bar['value'] = int(hechos / max(total, 1) * 100)
                    self.status_label['text'] = f"  [{hechos}/{total}] {texto}"
                elif tipo == "bloqueado":
                    self._gen_respuesta["valor"] = messagebox.askretrycancel(
                        "Archivo bloqueado",
                        f"El archivo '{datos[0]}' está abierto en Word.\n\nCiérralo y haz clic en 'Reintentar'.")
                    self._gen_respuesta["evento"].set()
                elif tipo == "fin":
                    self._fin_generacion(datos[0])
                    return
                elif tipo == "error":
                    self._generando = False
                    self.generate_button['state'] = tk.NORMAL
                    self.status_label['text'] = "Error durante la generación. Revisa el log de errores."
                    messagebox.showerror("Error Crítico", f"Ocurrió un error inesperado:\n\n{datos[0]}\n\n"
                                         "Se guardó el detalle en el log de errores (Configuración).")
                    return
        except queue.Empty:
            pass
        self.root.after(100, self._poll_generacion)

    def _fin_generacion(self, res):
        self._generando = False
        self.generate_button['state'] = tk.NORMAL
        generados = res["generados"]
        if res["errores"]:
            messagebox.showwarning("Productos con error",
                "No se generaron:\n\n" + "\n".join(res["errores"][:8]) + "\n\nEl detalle está en el log de errores.")
        if not generados:
            self.progress_bar['value'] = 0
            self.status_label['text'] = "Proceso finalizado. No se generó ningún archivo."
            return
        self.progress_bar['value'] = 100
        self.status_label['text'] = f"¡Proceso completado! Se generaron {len(generados)} COA(s)."
        self._last_output_dir = res["carpeta"]
        self.last_generated_files = list(generados)
        self.last_generated_file  = generados[-1]
        self.open_folder_button.pack(side=tk.RIGHT, padx=5)
        self.open_file_button.pack(side=tk.RIGHT, padx=5)
        if res["errores_pdf"]:
            messagebox.showwarning("Exportación a PDF",
                "Los .docx se generaron, pero no se pudo crear el PDF de:\n\n" + "\n".join(res["errores_pdf"][:5]))
        messagebox.showinfo("Proceso Completado",
            f"Se generaron {len(generados)} COA(s) para el embarque {res['embarque']}.\n"
            f"Registro actualizado en '{COA_REGISTRY}'.")

# ============================================================
# PUNTO DE ENTRADA
# ============================================================
def aplicar_menu_click_derecho(root):
    """Crea un menú de Copiar/Pegar y lo asigna al click derecho en todos los Entries."""
    menu = tk.Menu(root, tearoff=0)
    menu.add_command(label="Copiar", command=lambda: root.focus_get().event_generate("<<Copy>>"))
    menu.add_command(label="Pegar", command=lambda: root.focus_get().event_generate("<<Paste>>"))
    menu.add_command(label="Cortar", command=lambda: root.focus_get().event_generate("<<Cut>>"))

    def mostrar_menu(e):
        w = e.widget
        if isinstance(w, (tk.Entry, ttk.Entry)):
            w.focus_set()
            menu.tk_popup(e.x_root, e.y_root)

    root.bind_all("<Button-3>", mostrar_menu)  # Windows / Mac


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Generador de COA - Control de Calidad")
    
    for _ico in (os.path.join(getattr(sys, "_MEIPASS", APP_DIR), "app.ico"),
                 os.path.join(APP_DIR, "app.ico"), os.path.join(APP_DIR, "ico.ico")):
        try:
            if os.path.exists(_ico):
                root.iconbitmap(default=_ico)
                break
        except Exception:
            pass
        
    app = COAGeneratorApp(root)
    
    aplicar_menu_click_derecho(root)
    
    def _cerrar():
        if getattr(app, "_generando", False) and not messagebox.askyesno(
                "Generación en curso", "Todavía se están generando COAs.\n\n¿Cerrar de todas formas?"):
            return
        app.save_session()
        tab = getattr(app, "tab_coa3", None)
        if tab is not None and getattr(tab, "_job_guardar", None):
            tab._guardar_ahora()                      # lo último digitado, si aún no se guardaba
        root.destroy()
    root.protocol("WM_DELETE_WINDOW", _cerrar)

    def _error_inesperado(tipo, valor, tb):
        """En el exe un error en un botón no se veía en ninguna parte: ahora se anota y se avisa."""
        import traceback
        logging.error("".join(traceback.format_exception(tipo, valor, tb)))
        try:
            messagebox.showerror("Error inesperado", f"{tipo.__name__}: {valor}\n\nTu trabajo sigue guardado como "
                                 "borrador. El detalle quedó en error_log.txt.")
        except tk.TclError:
            pass
    root.report_callback_exception = _error_inesperado
    session = app.load_session()
    if session:
        root.after(400, lambda: app.restore_session(session))
    root.mainloop()