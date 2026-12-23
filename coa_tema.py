"""Aspecto del programa: controles planos y redondeados, pintados con las paletas de colores del generador.

Cada paleta se dibuja con Pillow al aplicarla (botones, casillas, pestañas, barras), así que no hay archivos
de imagen que acompañar. Los textos de color usan estilos con nombre (Nota, Info, Aviso, Ok) para que se lean
bien en cualquier paleta, clara u oscura.
"""
from __future__ import annotations

import sys
import tkinter as tk
from tkinter import ttk

from PIL import Image, ImageDraw, ImageTk

LETRA = "Segoe UI"
TEMAS = {
    # Cielo, vidrio y pasto: el único con brillo ("aero") y franja de paisaje arriba
    "Frutiger Aero":     {"bg": "#CDEFFB", "bg2": "#F2FCFF", "accent": "#0A9FE0", "fg": "#0B4560", "entry_bg": "#FFFFFF", "entry_fg": "#0B3F5C", "success": "#2F8F12", "done_bg": "#D8F5C4", "btn_txt": "white", "status": "#2A7A16", "work": "#2A7A16", "aero": True},
    # El de las versiones 1 a 3: mismos colores y botones en relieve
    "Original":          {"bg": "#D4E6F1", "bg2": "#EAF2F8", "accent": "#3498DB", "fg": "#154360", "entry_bg": "#FFFFFF", "entry_fg": "#154360", "success": "#1E7C42", "done_bg": "#C8DFF0", "btn_txt": "white", "status": "#255F96", "work": "#1A4F7A", "clasico": True},
    "Naranja Atardecer": {"bg": "#FDF2E9", "bg2": "#FEF9E7", "accent": "#E67E22", "fg": "#6E2C00", "entry_bg": "#FFFFFF", "entry_fg": "#6E2C00", "success": "#D35400", "done_bg": "#FDEBD0", "btn_txt": "white", "status": "#BA4A00", "work": "#873600"},
    "Modo Oscuro Pro":   {"bg": "#121212", "bg2": "#1E1E1E", "accent": "#BB86FC", "fg": "#E0E0E0", "entry_bg": "#2C2C2C", "entry_fg": "#FFFFFF", "success": "#03DAC6", "done_bg": "#272727", "btn_txt": "black", "status": "#000000", "work": "#121212"},
    "Cyberpunk":         {"bg": "#0B0C10", "bg2": "#1F2833", "accent": "#66FCF1", "fg": "#C5C6C7", "entry_bg": "#121212", "entry_fg": "#66FCF1", "success": "#45A29E", "done_bg": "#1A1A1D", "btn_txt": "black", "status": "#0B0C10", "work": "#000000"},
    "Rojo Carmesí":      {"bg": "#FDEDEC", "bg2": "#FADBD8", "accent": "#E74C3C", "fg": "#78281F", "entry_bg": "#FFFFFF", "entry_fg": "#78281F", "success": "#B03A2E", "done_bg": "#F5B7B1", "btn_txt": "white", "status": "#943126", "work": "#641E16"},
    "Celeste Menta":     {"bg": "#E0F7FA", "bg2": "#E0F2F1", "accent": "#00ACC1", "fg": "#004D40", "entry_bg": "#FFFFFF", "entry_fg": "#004D40", "success": "#00796B", "done_bg": "#B2DFDB", "btn_txt": "white", "status": "#006064", "work": "#004D40"},
    "Azul GitHub":       {"bg": "#F6F8FA", "bg2": "#FFFFFF", "accent": "#0969DA", "fg": "#24292F", "entry_bg": "#F6F8FA", "entry_fg": "#24292F", "success": "#2DA44E", "done_bg": "#EAF0F6", "btn_txt": "white", "status": "#24292F", "work": "#1F2328"},
    "Nordic Slate":      {"bg": "#2E3440", "bg2": "#3B4252", "accent": "#88C0D0", "fg": "#ECEFF4", "entry_bg": "#434C5E", "entry_fg": "#ECEFF4", "success": "#A3BE8C", "done_bg": "#434C5E", "btn_txt": "black", "status": "#2E3440", "work": "#2E3440"},
}
POR_DEFECTO = "Frutiger Aero"

ESCALA = 1.0            # 1,25 / 1,5 en pantallas con zoom de Windows
C: dict = {}            # colores de la paleta aplicada
_al_cambiar: list = []
_listos: set = set()


# ------------------------------------------------------------------ colores
def _rgb(h):
    h = {"white": "#FFFFFF", "black": "#000000"}.get(h, h).lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def mezcla(a, b, t):
    """Color entre a (t=0) y b (t=1)."""
    return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(_rgb(a), _rgb(b)))


def _luz(c):
    v = [x / 255 for x in _rgb(c)]
    v = [x / 12.92 if x <= .03928 else ((x + .055) / 1.055) ** 2.4 for x in v]
    return .2126 * v[0] + .7152 * v[1] + .0722 * v[2]


def contraste(a, b):
    x, y = sorted((_luz(a), _luz(b)), reverse=True)
    return (x + .05) / (y + .05)


def _legible(color, fondos, hacia, minimo=4.5):
    """Acerca 'color' a 'hacia' solo lo necesario para que se lea sobre todos los fondos."""
    for i in range(21):
        c = mezcla(color, hacia, i / 20)
        if all(contraste(c, f) >= minimo for f in fondos):
            return c
    return hacia


def paleta(nombre):
    """Colores completos de un tema, derivados de su paleta de siempre."""
    t = TEMAS.get(nombre) or TEMAS[POR_DEFECTO]
    osc = _luz(t["bg"]) < .2
    bg = t["bg"] if osc or t.get("clasico") else mezcla(t["bg"], "#FFFFFF", .35)
    campo = t["entry_bg"] if osc else "#FFFFFF"
    alt = mezcla(campo, t["accent"], .06)
    extremo = "#FFFFFF" if osc else "#000000"
    fondos = [bg, campo, alt]
    if osc:
        ac, ac_txt = t["accent"], "#101014"
    else:
        ac, ac_txt = _legible(t["accent"], ["#FFFFFF"], "#000000"), "#FFFFFF"
    c = {
        "aero": bool(t.get("aero")), "clasico": bool(t.get("clasico")), "oscuro": osc, "bg": bg, "fg": _legible(t["fg"], fondos, extremo, 7), "campo": campo, "alt": alt,
        "campo_fg": _legible(t["entry_fg"], [campo, alt], extremo, 7),
        "boton": mezcla(t["bg2"], "#FFFFFF", .05 if osc else .6), "borde": mezcla(bg, t["fg"], .30 if osc else .24),
        "linea": mezcla(bg, t["fg"], .16), "accent": ac, "accent_txt": ac_txt,
        "accent2": mezcla(ac, "#FFFFFF" if osc else "#000000", .15), "suave": mezcla(bg, t["accent"], .16),
        "sel": mezcla(campo, t["accent"], .32 if osc else .28), "nota": _legible(mezcla(t["fg"], bg, .40), fondos, extremo),
        "info": _legible(t["accent"], fondos, extremo), "ok": _legible("#4ADE80" if osc else "#15803D", fondos, extremo),
        "aviso": _legible("#FBBF24" if osc else "#B45309", fondos, extremo),
        "mal": _legible("#F87171" if osc else "#B91C1C", fondos, extremo),
        "status": t["status"], "work": t["status"],
    }
    c.update(marca=c["accent"], marca_txt=c["accent_txt"], titulo=c["info"])
    if c["aero"]:
        verde = "#2F8F12"
        c.update(marca=verde, marca_txt="#FFFFFF", titulo=_legible(verde, fondos, extremo), alt=mezcla(campo, "#7ED321", .10),
                 sel="#A9E3FA", borde="#7CC4E0", linea="#A5D8EB", suave="#BDEBFB")
    return c


def color(nombre):
    return C.get(nombre, "#000000")


# ------------------------------------------------------------------ tamaños
def px(n):
    return int(round(n * ESCALA))


def nitidez():
    """Antes de crear la ventana: pide a Windows que no agrande el programa como una foto borrosa."""
    if sys.platform != "win32":
        return
    import ctypes
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _barra_titulo(win):
    """Barra de título oscura en los temas oscuros (Windows 10/11)."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        h = ctypes.windll.user32.GetParent(win.winfo_id())
        v = ctypes.c_int(1 if C.get("oscuro") else 0)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(h, 20, ctypes.byref(v), ctypes.sizeof(v))
    except Exception:
        pass


# ------------------------------------------------------------------ dibujo
def _caja(lado, radio, relleno, borde, grosor=1.0, abajo=None, ancho=None, alto=None):
    """Rectángulo redondeado sin transparencia (fondo del tema en las esquinas).

    Se dibuja grande a propósito: Tk rellena los controles repitiendo el centro de la imagen, y con un
    centro chico una ventana con tablas demoraba segundos en abrir.
    """
    k = 4
    chico = Image.new("RGB", (px(lado) * k,) * 2, C["bg"])
    n = chico.width
    d = ImageDraw.Draw(chico)
    g = max(1, round(grosor * ESCALA)) * k
    d.rounded_rectangle((0, 0, n - 1, n - 1), px(radio) * k, fill=borde or relleno)
    if borde:
        d.rounded_rectangle((g, g, n - 1 - g, n - 1 - g), max(0, px(radio) * k - g), fill=relleno)
    if abajo:
        d.rounded_rectangle((n * .18, n - 3 * px(1) * k, n * .82, n - px(1) * k), px(1) * k, fill=abajo)
    chico = chico.resize((n // k, n // k), Image.LANCZOS)
    n, m = chico.width, chico.width // 2
    w, h = max(n, px(ancho or 0)), max(n, px(alto or 0))
    if (w, h) == (n, n):
        return chico
    im = Image.new("RGB", (w, h), relleno)
    r = n - m
    im.paste(chico.crop((m, 0, m + 1, n)).resize((w, n)).crop((0, 0, w, m)), (0, 0))
    im.paste(chico.crop((m, 0, m + 1, n)).resize((w, n)).crop((0, n - r, w, n)), (0, h - r))
    im.paste(chico.crop((0, m, m, m + 1)).resize((m, h)), (0, 0))
    im.paste(chico.crop((n - r, m, n, m + 1)).resize((r, h)), (w - r, 0))
    for caja, pos in (((0, 0, m, m), (0, 0)), ((n - r, 0, n, m), (w - r, 0)), ((0, n - r, m, n), (0, h - r)),
                      ((n - r, n - r, n, n), (w - r, h - r))):
        im.paste(chico.crop(caja), pos)
    return im


def _vidrio(claro, medio, base, reflejo, borde, radio=9, alto=44):
    """Botón de vidrio: brillo arriba, corte al medio y reflejo abajo. El centro es liso para que calce a cualquier alto."""
    k, w, h, m = 4, px(220), px(alto), px(13)
    tira = Image.new("RGB", (1, h), base)
    for y in range(m):
        tira.putpixel((0, y), _rgb(mezcla(claro, medio, y / (m - 1))))
        tira.putpixel((0, h - 1 - y), _rgb(mezcla(reflejo, base, y / (m - 1))))
    lamina = tira.resize((w, h))
    g, r = max(1, px(1)), px(radio)

    def forma(x0, rad):
        f = Image.new("L", (w * k, h * k), 0)
        ImageDraw.Draw(f).rounded_rectangle((x0 * k, x0 * k, (w - x0) * k - 1, (h - x0) * k - 1), rad * k, fill=255)
        return f.resize((w, h), Image.LANCZOS)
    im = Image.new("RGB", (w, h), C["bg"])
    im.paste(Image.new("RGB", (w, h), borde), (0, 0), forma(0, r))
    im.paste(Image.new("RGB", (w, h), mezcla(claro, "#FFFFFF", .6)), (0, 0), forma(g, max(1, r - g)))   # filo de luz
    im.paste(lamina, (0, 0), forma(2 * g, max(1, r - 2 * g)))
    return im


def paisaje(ancho, alto):
    """Franja de cielo con luz, cerros verdes y burbujas para el encabezado del tema Frutiger Aero."""
    import math
    k = 2
    w, h = max(ancho, 50) * k, alto * k
    im = Image.new("RGB", (1, h))
    for y in range(h):
        im.putpixel((0, y), _rgb(mezcla("#0C8FD6", "#C9F3FF", (y / h) ** .8)))
    im = im.resize((w, h)).convert("RGBA")

    def capa(dibujar, alfa):
        c = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        dibujar(ImageDraw.Draw(c))
        c.putalpha(c.getchannel("A").point(lambda a: int(a * alfa)))
        im.alpha_composite(c)
    for i in range(3):                                        # ondas de luz
        capa(lambda d, i=i: d.ellipse((w * (.10 + .22 * i), -h * (2.2 - .3 * i), w * (.95 + .25 * i), h * (.62 - .12 * i)),
                                      fill="#FFFFFF"), .13)

    def cerro(fase, base, amp, col, luz):
        pts = [(x, h * (base - amp * math.sin(x / w * math.pi * 2.1 + fase))) for x in range(0, w + 8, 8)]
        capa(lambda d: d.polygon(pts + [(w, h), (0, h)], fill=col), 1)
        capa(lambda d: d.line(pts, fill=luz, width=2 * k), .75)
    cerro(.6, .80, .13, "#6FCB2B", "#D8FF8A")
    cerro(3.4, .92, .11, "#3FA51A", "#A6EE55")
    for x, y, r in ((.42, .42, .17), (.47, .22, .08), (.585, .50, .11), (.70, .30, .20), (.755, .58, .09), (.86, .26, .12),
                    (.93, .48, .19), (.975, .20, .07)):
        cx, cy, r = w * x, h * y, h * r
        capa(lambda d: d.ellipse((cx - r, cy - r, cx + r, cy + r), fill="#FFFFFF"), .22)
        capa(lambda d: d.ellipse((cx - r, cy - r, cx + r, cy + r), outline="#FFFFFF", width=k), .75)
        capa(lambda d: d.ellipse((cx - r * .62, cy - r * .72, cx + r * .10, cy - r * .18), fill="#FFFFFF"), .75)
    return im.convert("RGB").resize((w // k, h // k), Image.LANCZOS)


def _G(*a, **k):
    return _caja(*a, ancho=220, alto=44, **k)


def _marca(tipo, relleno, borde, trazo):
    """Casilla (check) u opción (radio) de 18 px con un margen a la derecha para el texto."""
    k, lado = 4, px(18)
    n = lado * k
    im = Image.new("RGBA", (n + px(7) * k, n), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    g = max(1, px(1)) * k
    r = n // 2 if tipo == "radio" else px(4) * k
    d.rounded_rectangle((0, 0, n - 1, n - 1), r, fill=borde)
    d.rounded_rectangle((g, g, n - 1 - g, n - 1 - g), max(1, r - g), fill=relleno)
    if trazo:
        if tipo == "radio":
            d.ellipse((n * .31, n * .31, n * .69, n * .69), fill=trazo)
        else:
            d.line([(n * .25, n * .52), (n * .43, n * .70), (n * .76, n * .32)], fill=trazo, width=int(n * .11), joint="curve")
    return im.resize((im.width // k, im.height // k), Image.LANCZOS)


def _flecha(col, fondo=None):
    k = 4
    w, h = px(22) * k, px(16) * k
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(im).line([(w * .30, h * .38), (w * .5, h * .64), (w * .70, h * .38)], fill=col, width=px(2) * k,
                            joint="curve")
    return im.resize((w // k, h // k), Image.LANCZOS)


def _pastilla(ancho, alto, col, horizontal):
    k = 4
    w, h = (px(alto), px(ancho)) if horizontal else (px(ancho), px(alto))
    im = Image.new("RGBA", (w * k, h * k), (0, 0, 0, 0))
    m = px(3) * k
    caja = (0, m, w * k - 1, h * k - 1 - m) if horizontal else (m, 0, w * k - 1 - m, h * k - 1)
    ImageDraw.Draw(im).rounded_rectangle(caja, px(4) * k, fill=col)
    return im.resize((w, h), Image.LANCZOS)


def _botones_planos(st, c, juego):
    st.layout("TButton", juego("B.fondo", c["boton"], c["borde"], mezcla(c["boton"], c["accent"], .14), c["accent"],
                               mezcla(c["boton"], c["accent"], .28)))
    st.layout("Accent.TButton", juego("A.fondo", c["accent"], None, c["accent2"], None, mezcla(c["accent"], c["bg"], .25)))
    ok = mezcla(c["boton"], c["ok"], .18)
    st.layout("Success.TButton", juego("S.fondo", ok, c["ok"], mezcla(ok, c["ok"], .15), c["ok"], mezcla(ok, c["ok"], .3)))


def _crear_clasico(root, st, clave, c):
    """El aspecto original del programa: relieve en botones, pestañas y cuadros."""
    st.theme_create(clave, parent="clam")
    st.theme_use(clave)
    f, fn = (LETRA, 9), (LETRA, 9, "bold")
    panel, celeste = "#EAF2F8", "#3498DB"
    st.configure(".", background=c["bg"], foreground=c["fg"], font=f, borderwidth=0, troughcolor=panel,
                 selectbackground=c["accent"], selectforeground="white", insertcolor=c["fg"])
    st.configure("TNotebook", background=c["bg"])
    st.configure("TNotebook.Tab", background=panel, foreground=c["fg"], font=f, padding=(px(12), px(4)), relief="raised",
                 borderwidth=2)
    st.map("TNotebook.Tab", background=[("selected", c["bg"])], foreground=[("selected", c["info"])],
           font=[("selected", fn)], padding=[("selected", (px(16), px(7)))])
    st.configure("TLabelframe", background=c["bg"], relief="ridge", borderwidth=3, bordercolor=celeste)
    st.configure("TLabelframe.Label", background=c["bg"], foreground=c["fg"], font=fn)
    for n, pad in (("TButton", (8, 4)), ("Menu.TMenubutton", (8, 4)), ("Small.TButton", (6, 3)), ("Success.TButton", (8, 4))):
        st.configure(n, background=panel, foreground=c["fg"], font=(LETRA, 8) if n[0:2] == "Sm" else fn, width=0,
                     padding=tuple(map(px, pad)), relief="raised", borderwidth=3 if n != "Small.TButton" else 2, anchor="center")
        st.map(n, background=[("disabled", c["bg"]), ("active", "#85C1E9")], relief=[("pressed", "sunken")],
               foreground=[("disabled", mezcla(c["nota"], c["bg"], .45))])
    st.configure("Success.TButton", background="#2ECC71", foreground="#0B3D1E")
    st.configure("Accent.TButton", background=c["accent"], foreground="white", font=(LETRA, 10, "bold"), relief="raised",
                 padding=(px(14), px(6)), borderwidth=4, width=0, anchor="center")
    st.map("Accent.TButton", background=[("disabled", "#AED6F6"), ("active", c["accent2"])], relief=[("pressed", "sunken")])
    for n in ("TEntry", "TCombobox"):
        st.configure(n, fieldbackground="white", foreground=c["campo_fg"], padding=(px(6), px(4)), relief="sunken",
                     borderwidth=2, background=panel, arrowcolor=c["fg"], arrowsize=px(13))
        st.map(n, fieldbackground=[("disabled", c["bg"]), ("readonly", "white"), ("focus", "#E8F8F5")])
    st.configure("TCombobox", selectbackground="white", selectforeground=c["campo_fg"])
    for n in ("TCheckbutton", "TRadiobutton"):
        st.configure(n, background=c["bg"], foreground=c["fg"], indicatorsize=px(12), padding=px(2))
        st.map(n, background=[("active", c["bg"])])
    st.configure("Treeview", background="white", fieldbackground="white", foreground=c["campo_fg"], rowheight=px(22))
    st.map("Treeview", background=[("selected", c["accent"])], foreground=[("selected", "white")])
    st.configure("Treeview.Heading", background=panel, foreground=c["fg"], font=fn, relief="raised", borderwidth=2)
    st.map("Treeview.Heading", background=[("active", "#AED6F6")])
    st.configure("TScrollbar", background="#AED6F6", troughcolor=panel, arrowcolor=c["fg"], borderwidth=2, relief="raised",
                 arrowsize=px(14))
    st.configure("TSeparator", background="#85C1E9")
    st.configure("TProgressbar", background="#2ECC71", troughcolor=panel)
    for n, k in (("Nota", "nota"), ("Info", "info"), ("Aviso", "aviso"), ("Ok", "ok"), ("Mal", "mal")):
        st.configure(f"{n}.TLabel", foreground=c[k])


def _crear(root, st, clave, c):
    """Crea el tema ttk de una paleta (una sola vez)."""
    img = root.__dict__.setdefault("_coa_imgs", [])

    def I(im):
        f = ImageTk.PhotoImage(im, master=root)
        img.append(f)
        return f

    vacio = mezcla(c["boton"], c["bg"], .6)
    st.theme_create(clave, parent="clam")
    st.theme_use(clave)
    b = px(8)

    def elemento(nombre, normal, *estados, borde=b, pad=0):
        st.element_create(nombre, "image", I(normal), *[(*e[:-1], I(e[-1])) for e in estados], border=borde,
                          padding=pad, sticky="nsew", width=px(20), height=px(20))

    def juego(nombre, rel, bor, hov, hov_b, pre):
        elemento(nombre, _G(24, 6, rel, bor), ("disabled", _G(24, 6, vacio, c["linea"])),
                 ("pressed", _G(24, 6, pre, hov_b)), ("active", _G(24, 6, hov, hov_b)),
                 ("focus", _G(24, 6, rel, c["accent"], 1.6)))
        return [(nombre, {"sticky": "nsew", "children": [("Button.padding", {"sticky": "nsew", "children": [
            ("Button.label", {"sticky": "nsew"})]})]})]

    def juego_vidrio(nombre, tonos, borde, foco):
        """tonos: (claro, medio, base, reflejo) del botón; se aclara al pasar el mouse y se oscurece al apretar."""
        def v(hacia, t, bor):
            return _vidrio(*(mezcla(x, hacia, t) for x in tonos), bor)
        m = px(13)
        st.element_create(nombre, "image", I(v("#FFFFFF", 0, borde)), ("disabled", I(v("#E4EEF2", .8, c["linea"]))),
                          ("pressed", I(v("#0B4560", .16, foco))), ("active", I(v("#FFFFFF", .35, foco))),
                          ("focus", I(v("#FFFFFF", 0, foco))), border=(px(10), m, px(10), m), padding=0, sticky="nsew",
                          width=px(22), height=2 * m)
        return [(nombre, {"sticky": "nsew", "children": [("Button.padding", {"sticky": "nsew", "children": [
            ("Button.label", {"sticky": "nsew"})]})]})]

    if c["aero"]:
        st.layout("TButton", juego_vidrio("B.fondo", ("#FFFFFF", "#DDF5FE", "#BCE8FA", "#E6FAFF"), "#6DBBDB", c["accent"]))
        st.layout("Accent.TButton", juego_vidrio("A.fondo", ("#F0FFC4", "#BDEE62", "#8FDC2C", "#D2F98A"), "#4E9E14", "#2F7D0E"))
        st.layout("Success.TButton", juego_vidrio("S.fondo", ("#FFFFFF", "#E2F9CF", "#C4EFA0", "#EEFFDD"), "#6DB83A", c["marca"]))
    else:
        _botones_planos(st, c, juego)
    ok = mezcla(c["boton"], c["ok"], .18)
    st.layout("Small.TButton", st.layout("TButton"))
    st.layout("Menu.TMenubutton", [("B.fondo", {"sticky": "nsew", "children": [("Menubutton.padding", {
        "sticky": "nsew", "children": [("Menubutton.label", {"sticky": "nsew"})]})]})])

    foco = _G(24, 6, c["campo"], c["accent"], 2)
    campo = (("disabled", _G(24, 6, vacio, c["linea"])), ("focus", foco),
             ("active", _G(24, 6, c["campo"], mezcla(c["borde"], c["accent"], .5))))
    elemento("C.fondo", _G(24, 6, c["campo"], c["borde"]), *campo)
    st.layout("TEntry", [("C.fondo", {"sticky": "nsew", "children": [("Entry.padding", {"sticky": "nsew", "children": [
        ("Entry.textarea", {"sticky": "nsew"})]})]})])
    st.element_create("C.flecha", "image", I(_flecha(c["campo_fg"])), sticky="")
    st.layout("TCombobox", [("C.fondo", {"sticky": "nsew", "children": [
        ("C.flecha", {"side": "right", "sticky": "ns"}),
        ("Combobox.padding", {"sticky": "nsew", "children": [("Combobox.textarea", {"sticky": "nsew"})]})]})])

    for wid, tipo in (("TCheckbutton", "check"), ("TRadiobutton", "radio")):
        n = f"{tipo}.marca"
        st.element_create(n, "image", I(_marca(tipo, c["campo"], c["borde"], None)),
                          ("disabled", I(_marca(tipo, vacio, c["linea"], None))),
                          ("selected", I(_marca(tipo, c["marca"], c["marca"], c["marca_txt"]))),
                          ("active", I(_marca(tipo, c["campo"], c["accent"], None))), sticky="w")
        base = wid[1:]
        st.layout(wid, [(f"{base}.padding", {"sticky": "nsew", "children": [
            (n, {"side": "left", "sticky": ""}), (f"{base}.label", {"side": "left", "sticky": "nsew"})]})])

    elemento("L.borde", _caja(24, 8, c["bg"], c["linea"], ancho=900, alto=400), borde=px(9))
    st.layout("TLabelframe", [("L.borde", {"sticky": "nsew"})])

    elemento("P.fondo", _caja(28, 6, c["bg"], None), ("selected", _caja(28, 6, c["suave"], None, abajo=c["marca"])),
             ("active", _caja(28, 6, mezcla(c["bg"], c["accent"], .08), None)), borde=(px(9), px(6), px(9), px(6)))
    st.layout("TNotebook.Tab", [("P.fondo", {"sticky": "nsew", "children": [("Notebook.padding", {
        "sticky": "nsew", "children": [("Notebook.label", {"sticky": ""})]})]})])
    st.layout("TNotebook", [("Notebook.client", {"sticky": "nsew"})])

    for ori, hor, pega in (("Vertical", False, "ns"), ("Horizontal", True, "ew")):
        gris = mezcla(c["bg"], c["fg"], .30)
        st.element_create(f"{ori}.R.barra", "image", I(_pastilla(14, 30, gris, hor)),
                          ("active", I(_pastilla(14, 30, mezcla(gris, c["fg"], .3), hor))),
                          border=(px(6), 0) if hor else (0, px(6)), sticky="nsew")
        st.layout(f"{ori}.TScrollbar", [(f"{ori}.Scrollbar.trough", {"sticky": pega, "children": [
            (f"{ori}.R.barra", {"expand": "1", "sticky": "nsew"})]})])
        st.configure(f"{ori}.TScrollbar", troughcolor=c["bg"], background=c["bg"], bordercolor=c["bg"], relief="flat",
                     troughrelief="flat", borderwidth=0, lightcolor=c["bg"], darkcolor=c["bg"], arrowsize=px(14))

    f = (LETRA, 9)
    st.configure(".", background=c["bg"], foreground=c["fg"], font=f, borderwidth=0, focuscolor=c["accent"],
                 selectbackground=c["accent"], selectforeground=c["accent_txt"], insertcolor=c["campo_fg"],
                 troughcolor=c["linea"])
    st.map(".", foreground=[("disabled", mezcla(c["nota"], c["bg"], .45))])
    for n, pad in (("TButton", (10, 5)), ("Accent.TButton", (16, 7)), ("Success.TButton", (10, 5)), ("Small.TButton", (7, 3)),
                   ("Menu.TMenubutton", (10, 5))):
        st.configure(n, padding=tuple(map(px, pad)), anchor="center", foreground=c["fg"], width=0)
    st.configure("Accent.TButton", foreground="#123F04" if c["aero"] else c["accent_txt"], font=(LETRA, 10, "bold"))
    st.configure("Success.TButton", foreground=_legible(c["ok"], [ok], "#FFFFFF" if c["oscuro"] else "#000000"))
    st.configure("Small.TButton", font=(LETRA, 8))
    st.configure("TEntry", padding=(px(7), px(4)), foreground=c["campo_fg"], insertcolor=c["campo_fg"])
    st.configure("TCombobox", padding=(px(7), px(4)), foreground=c["campo_fg"], insertcolor=c["campo_fg"],
                 selectbackground=c["campo"], selectforeground=c["campo_fg"])
    st.map("TCombobox", foreground=[("disabled", c["nota"])])
    for n in ("TCheckbutton", "TRadiobutton"):
        st.configure(n, padding=(px(2), px(3)), background=c["bg"])
        st.map(n, background=[])
    st.configure("TLabelframe", background=c["bg"], padding=px(6), labelmargins=(px(10), 0, 0, px(3)))
    st.configure("TLabelframe.Label", background=c["bg"], foreground=c["titulo"], font=(LETRA, 9, "bold"))
    st.configure("TNotebook", background=c["bg"], tabmargins=(px(2), px(4), px(2), px(4)), bordercolor=c["bg"],
                 lightcolor=c["bg"], darkcolor=c["bg"])
    st.configure("TNotebook.Tab", padding=(px(14), px(6)), foreground=c["nota"], background=c["bg"], font=f)
    st.map("TNotebook.Tab", foreground=[("selected", c["fg"]), ("active", c["fg"])], expand=[], padding=[],
           background=[], lightcolor=[], bordercolor=[])
    st.layout("Treeview", [("C.lista", {"sticky": "nsew", "children": [("Treeview.treearea", {"sticky": "nsew"})]})]) \
        if elemento("C.lista", _caja(24, 5, c["campo"], c["linea"], ancho=900, alto=500), borde=px(6), pad=px(2)) is None else None
    st.configure("Treeview", background=c["campo"], fieldbackground=c["campo"], foreground=c["campo_fg"], rowheight=px(27))
    st.map("Treeview", background=[("selected", c["sel"])],
           foreground=[("selected", _legible(c["campo_fg"], [c["sel"]], "#FFFFFF" if c["oscuro"] else "#000000"))])
    st.configure("Treeview.Heading", background=c["bg"], foreground=c["nota"], font=(LETRA, 9, "bold"), relief="flat",
                 padding=(px(4), px(6)), borderwidth=0)
    st.map("Treeview.Heading", background=[("active", c["suave"])], foreground=[("active", c["fg"])], relief=[])
    if c["aero"]:
        st.configure("Treeview.Heading", background="#D3F1FC", foreground="#0B4560")
    st.configure("TProgressbar", background=c["marca"], troughcolor=c["linea"], bordercolor=c["linea"],
                 lightcolor=c["marca"], darkcolor=c["marca"], thickness=px(6))
    st.configure("TSeparator", background=c["linea"])
    for n, k in (("Nota", "nota"), ("Info", "info"), ("Aviso", "aviso"), ("Ok", "ok"), ("Mal", "mal")):
        st.configure(f"{n}.TLabel", foreground=c[k])
    st.configure("Titulo.TLabel", font=(LETRA, 11, "bold"))


# ------------------------------------------------------------------ uso
def al_cambiar(funcion):
    """Registra una función que se llama después de cada cambio de tema."""
    _al_cambiar.append(funcion)


def aplicar(root, nombre):
    """Pinta todo el programa con el tema 'nombre'."""
    global ESCALA
    if not _listos and sys.platform == "win32":
        ESCALA = max(1.0, root.winfo_fpixels("1i") / 96)
    nombre = nombre if nombre in TEMAS else POR_DEFECTO
    C.clear()
    C.update(paleta(nombre))
    st = ttk.Style(root)
    clave = "coa-" + str(list(TEMAS).index(nombre))
    if clave not in st.theme_names():
        (_crear_clasico if C["clasico"] else _crear)(root, st, clave, C)
    if not _listos:
        root.bind_class("Toplevel", "<Map>", lambda e: _barra_titulo(e.widget), add="+")
        root.bind_class("Treeview", "<<Rayas>>", lambda e: rayas(e.widget))
    _listos.add(clave)
    st.theme_use(clave)
    # controles que no son ttk: los nuevos nacen con estos colores y los que ya existen se repintan
    sel = {"selectBackground": C["accent"], "selectForeground": C["accent_txt"]}
    por_clase = {
        "Toplevel": {"background": C["bg"]}, "Canvas": {"background": C["bg"], "highlightThickness": 0},
        "Text": {"background": C["campo"], "foreground": C["campo_fg"], "insertBackground": C["campo_fg"], "relief": "flat",
                 "highlightThickness": 1, "highlightBackground": C["linea"], "highlightColor": C["accent"], **sel},
        "Listbox": {"background": C["campo"], "foreground": C["campo_fg"], "relief": "flat", "borderWidth": 0,
                    "highlightThickness": 1, "highlightBackground": C["linea"], "highlightColor": C["linea"], **sel},
        "Menu": {"background": C["campo"], "foreground": C["campo_fg"], "activeBackground": C["accent"],
                 "activeForeground": C["accent_txt"], "relief": "flat", "borderWidth": 1, "activeBorderWidth": 0},
    }
    for clase, ops in por_clase.items():
        for o, v in ops.items():
            root.option_add(f"*{clase}.{o}", v, 80)
    root.configure(background=C["bg"])

    def repintar(w):
        ops = por_clase.get(w.winfo_class())
        if ops:
            try:
                w.configure(**{o.lower(): v for o, v in ops.items()})
            except tk.TclError:
                pass
        if w.winfo_class() == "Treeview":
            rayas(w)
        for h in w.winfo_children():
            repintar(h)
    repintar(root)
    _barra_titulo(root)
    for fn in list(_al_cambiar):
        try:
            fn()
        except tk.TclError:
            _al_cambiar.remove(fn)


def rayas(tv):
    """Filas alternadas en una tabla."""
    tv.tag_configure("raya", background=C.get("alt", ""))
    for i, iid in enumerate(tv.get_children()):
        t = [x for x in tv.item(iid, "tags") if x != "raya"]
        tv.item(iid, tags=t + ["raya"] if i % 2 else t)


class Franja(tk.Canvas):
    """Encabezado con el paisaje; solo se ve en el tema Frutiger Aero."""

    def __init__(self, root, titulo, antes_de):
        super().__init__(root, height=px(56), highlightthickness=0, bd=0)
        self.titulo, self.antes_de, self._job, self._img = titulo, antes_de, None, None
        self.bind("<Configure>", self._pronto)
        al_cambiar(self.actualizar)
        self.actualizar()

    def actualizar(self):
        if C.get("aero"):
            if not self.winfo_manager():
                self.pack(fill=tk.X, side=tk.TOP, before=self.antes_de)
        else:
            self.pack_forget()

    def _pronto(self, e):
        if self._job:
            self.after_cancel(self._job)
        self._job = self.after(60, self._pintar)

    def _pintar(self):
        self._job = None
        w, h = self.winfo_width(), px(56)
        self._img = ImageTk.PhotoImage(paisaje(w, h), master=self)
        self.delete("all")
        self.create_image(0, 0, image=self._img, anchor="nw")
        f = (LETRA, 17, "bold")
        self.create_text(px(23), h // 2 + 1, text=self.titulo, font=f, fill="#075A8C", anchor="w")
        self.create_text(px(22), h // 2 - 1, text=self.titulo, font=f, fill="#FFFFFF", anchor="w")
