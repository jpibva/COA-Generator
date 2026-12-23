"""Tablas del generador: ordenar con un clic en el encabezado, buscar por palabras y encontrar un PL por número."""
from __future__ import annotations

import os
import re
from datetime import datetime

import coa3_specs as S

_MESES = {m: i for i, m in enumerate(("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov",
                                      "dec"), 1)}
_MESES.update({"ene": 1, "abr": 4, "ago": 8, "dic": 12})
_MEMO = {}      # nombre de tabla -> (columna, descendente): recuerda el orden mientras el programa está abierto


def clave_orden(texto):
    """Clave para ordenar un valor de tabla: fechas, 'March 2025' y números por su valor; lo demás, alfabético.

    Los vacíos ('' o '—') se tratan aparte en ordenar().
    """
    t = str(texto or "").strip()
    m = re.match(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:\s+(\d{1,2}):(\d{2}))?", t)
    if m:
        d, me, a, h, mi = (int(x or 0) for x in m.groups())
        return (0, a * 1e8 + me * 1e6 + d * 1e4 + h * 100 + mi, "")
    m = re.fullmatch(r"([A-Za-zÁ-ú]{3,})\.?\s+(?:de\s+)?(\d{4})", t)
    if m and S.fold(m.group(1))[:3] in _MESES:
        return (0, int(m.group(2)) * 1e8 + _MESES[S.fold(m.group(1))[:3]] * 1e6, "")
    m = re.fullmatch(r"(\d[\d.,]*)\s*%?", t)
    if m:
        n = m.group(1)
        if re.fullmatch(r"\d{1,3}(?:[.,]\d{3})+", n):          # 4.560 / 22,848 = miles
            n = re.sub(r"[.,]", "", n)
        try:
            return (0, float(n.replace(",", ".")), "")
        except ValueError:
            pass
    # alfabético, con los números de adentro por su valor (E-9999 antes que E-10191)
    return (1, 0, re.sub(r"\d+", lambda x: x.group().zfill(12), S.fold(t)))


def ordenar(pares, descendente=False):
    """[(valor, id)] ordenado. Los vacíos quedan siempre al final."""
    llenos = [p for p in pares if str(p[0] or "").strip() not in ("", "—")]
    vacios = [p for p in pares if str(p[0] or "").strip() in ("", "—")]
    return sorted(llenos, key=lambda p: clave_orden(p[0]), reverse=descendente) + vacios


def calza(busqueda, *textos):
    """True si todas las palabras buscadas están en los textos, en cualquier orden y sin importar tildes."""
    todo = S.fold(" ".join(str(t or "") for t in textos))
    return all(p in todo for p in S.fold(busqueda).split())


def hacer_ordenable(tv, rellenar, nombre=None):
    """Clic en un encabezado: A→Z, otro clic: Z→A, otro: orden original.

    'rellenar' vuelve a llenar la tabla y debe terminar llamando a reordenar(tv).
    """
    tv._titulos = {c: tv.heading(c, "text") for c in tv["columns"]}
    tv._memo = nombre
    tv._orden = _MEMO.get(nombre) if nombre else None

    def clic(col):
        o = tv._orden
        tv._orden = (col, False) if not o or o[0] != col else (col, True) if not o[1] else None
        if nombre:
            _MEMO[nombre] = tv._orden
        if tv._orden is None:
            sel = tv.selection()
            rellenar()
            tv.selection_set([i for i in sel if tv.exists(i)])
        reordenar(tv)
        if tv.selection():
            tv.see(tv.selection()[0])

    for c in tv["columns"]:
        tv.heading(c, command=lambda c=c: clic(c))
    _flechas(tv)


def _flechas(tv):
    for c, t in tv._titulos.items():
        o = tv._orden
        tv.heading(c, text=t + ("" if not o or o[0] != c else "  ▼" if o[1] else "  ▲"))


def reordenar(tv):
    _flechas(tv)
    if tv._orden:
        col, desc = tv._orden
        for i, (_, iid) in enumerate(ordenar([(tv.set(i, col), i) for i in tv.get_children()], desc)):
            tv.move(iid, "", i)
    if tv.winfo_exists():
        import coa_tema
        coa_tema.rayas(tv)


def en_fila(tv, evento):
    """True si el doble clic fue sobre una fila (no sobre el encabezado, que ahora ordena)."""
    return tv.identify_region(evento.x, evento.y) == "cell" and bool(tv.identify_row(evento.y))


def buscar_pl(carpeta, texto):
    """Archivos PL de la carpeta que corresponden a un número: '10191', 'E-10191' o 'E-010191'.

    Devuelve [(ruta, fecha de modificación)], el más reciente primero.
    """
    t = (texto or "").strip()
    if not t:
        return []
    m = re.search(r"\d+", t)
    num = int(m.group()) if m else None
    exactos, parecidos = [], []
    with os.scandir(carpeta) as it:
        for e in it:
            if not e.name.lower().endswith(".pdf"):
                continue
            if num is not None and num in [int(x) for x in re.findall(r"\d+", e.name)]:
                exactos.append((e.path, e.stat().st_mtime))
            elif calza(t, e.name):
                parecidos.append((e.path, e.stat().st_mtime))
    return sorted(exactos or parecidos, key=lambda x: -x[1])


def fecha_archivo(ts):
    return datetime.fromtimestamp(ts).strftime("%d-%m-%Y %H:%M")
