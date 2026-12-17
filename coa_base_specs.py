"""Cruza plantillas COA (.docx) con fichas técnicas (PDF) y arma la base de specs.

Uso: python coa_base_specs.py <templates> <fichas.json> <salida.xlsx>
"""
from __future__ import annotations

import json
import re
import sys
from collections import defaultdict
from pathlib import Path

from coa_fichas import IGNORAR, NOMBRES_DEFECTOS, NOMBRES_MICRO, canon
from coa_importar_plantillas import importar, parse_spec

# ---------------------------------------------------------------- decisiones del usuario
# 1) Woolworths: E. coli se declara <10 cfu/g (es lo que entrega el laboratorio).
CORRECCIONES_MICRO = {("Woolworths", "ecoli"): "<10 cfu/g"}
# 3) Orgánico vs convencional: la diferencia de tolerancia es intencional.
ORGANICO_DISTINTO_OK = True

# 5) Textos estandarizados
PESTICIDAS = {
    "mrl": "Chemical pesticide residues comply with the MRLs of the destination market.",
    "free": "Product free from chemical residues.",
}
ORGANOLEPTICO = {
    "colour": ("Colour", "Typical of mature fruit."),
    "flavour": ("Flavour and aroma", "Good flavour and aroma, typical of the fruit."),
    "texture": ("Texture", "Firm, not soft after defrosting."),
}

# Cliente de la plantilla -> carpetas de fichas donde buscar
CLIENTE_MARCAS = {
    "Camerican": ["Estándar", "AMAZON"],
    "Woodland": ["Food Lion", "Hannaford", "Estándar"],
    "VLM": ["GREAT VALUE", "JAMES FARMS", "Estándar"],
    "Woolworths": ["Woolworths"],
    "Trader Joe's": ["TRADER JOE"],
    "Kobe Bussan": ["Kobe Bussan"],
    "LiveMore": ["AMAZON"],
    "Inabata": ["Estándar"],
    "Genérico": ["Estándar"],
}

FRUTA_PREFIJO = [
    (r"sliced strawberr", ["FT"], "sliced"),
    (r"banana.*strawberr|strawberr.*banana", ["MF"], ""),
    (r"mango.*berry|mango berry", ["MF"], ""),
    (r"triple|4 berry|mix|medley|blend|antioxidant|tropical|fruits and kale|kale|smoothie|sunrise|dragon fruit.*mango|mango.*dragon",
     ["MB", "MF"], ""),
    (r"crumble", ["FB"], "crumble"),
    (r"strawberr", ["FT"], "whole"),
    (r"blueberr", ["AR"], ""),
    (r"raspberr", ["FB"], ""),
    (r"blackberr", ["MR"], ""),
    (r"cherr", ["CR"], ""),
    (r"mango", ["MG"], ""),
    (r"pineapple", ["PI"], ""),
    (r"peach", ["DR"], ""),
    (r"banana", ["BN"], ""),
    (r"avocado", ["AV"], ""),
    (r"dragon", ["DF"], ""),
    (r"aril|pomegran", ["GR"], ""),
    (r"grape", ["UV"], ""),
]


def prefijos(producto: str):
    p = producto.lower()
    for rx, pre, sub in FRUTA_PREFIJO:
        if re.search(rx, p):
            return pre, sub
    return [], ""


def _limpio(s):
    return re.sub(r"\s+", " ", (s or "")).strip()


import unicodedata


def _ascii(s):
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().lower()


STOP = {"and", "fruit", "fruits", "iqf", "organic", "the", "with", "blend", "smoothie"}


def _tokens(s):
    out = set()
    for w in re.findall(r"[a-z]+", _ascii(s)):
        if w.endswith("ies"):
            w = w[:-3] + "y"
        elif w.endswith("es") and w[:-2] in ("peach", "cherri"):
            w = w[:-2]
        elif w.endswith("s") and len(w) > 3:
            w = w[:-1]
        if w not in STOP:
            out.add(w)
    return out


def candidatos(pl, fichas):
    out = _candidatos(pl, fichas, True)
    return out or _candidatos(pl, fichas, False)


def _candidatos(pl, fichas, filtrar_corte):
    marcas = [_ascii(m) for m in CLIENTE_MARCAS.get(pl.cliente, ["Estándar"])]
    pre, sub = prefijos(pl.producto)
    es_mezcla = any(x in ("MB", "MF") for x in pre)
    tok_pl = _tokens(pl.producto) - {"mix", "mixed"}
    out = []
    for f in fichas:
        if not any(m.replace("estandar", "estandar") in _ascii(f["archivo"]) for m in marcas):
            continue
        if es_mezcla and tok_pl and not tok_pl <= _tokens(f["producto"] + " " + Path(f["archivo"]).stem):
            continue
        if not any(f["codigo"].startswith(x) and not (x == "CR" and f["codigo"].startswith("CRA")) for x in pre):
            continue
        if f["organico"] != pl.organico:
            continue
        nombre = (f["producto"] + " " + f["archivo"]).lower()
        if not filtrar_corte:
            pass
        elif sub == "sliced" and "slice" not in nombre:
            continue
        if sub == "whole" and ("slice" in nombre or "diced" in nombre):
            continue
        if sub == "crumble" and "crumble" not in nombre:
            continue
        if sub != "crumble" and "crumble" in nombre:
            continue
        if any(w in nombre for w in ("pulp", "juice", "jugo", "imperfect", "grade b", " b grade", "°b", "dirty")):
            continue
        out.append(f)
    return out


def firma_defectos(f):
    return tuple(sorted((d["clave"] or d["parametro_original"], d.get("fruta", ""), d.get("detalle", "")[:30], d["limite"])
                        for d in f["defectos"]))


def recanon(fichas):
    for f in fichas:
        defs = []
        for d in f["defectos"]:
            if IGNORAR.match(d["parametro_original"]):
                continue
            clave, nombre = canon(d["parametro_original"], NOMBRES_DEFECTOS)
            if clave in ("brix", "ph"):
                continue
            d["clave"], d["parametro"] = clave, nombre or d["parametro_original"]
            defs.append(d)
        f["defectos"] = defs
        for m in f["micro"]:
            m["clave"], m["parametro"] = canon(m["parametro_original"], NOMBRES_MICRO)
            m["parametro"] = m["parametro"] or m["parametro_original"]


def _num(spec):
    op, val, _ = parse_spec(spec.replace(",", "") if re.search(r"\d,\d{3}", spec) else spec)
    return op, val


def misma_spec(a, b):
    if not a or not b:
        return False
    oa, va = _num(a)
    ob, vb = _num(b)
    if va is not None and vb is not None:
        return va == vb
    def _q(x):
        x = re.sub(r"[^a-z0-9]", "", x.lower())
        x = re.sub(r"negativo$", "", x)
        for w in ("absence", "nonedetected", "notdetected", "nd", "negative"):
            x = x.replace(w, "NEG")
        x = x.replace("NEGin", "NEG").replace("NEGNEG", "NEG")
        return x
    na, nb = _q(a), _q(b)
    if na == "NEG" or nb == "NEG":
        return na.startswith("NEG") and nb.startswith("NEG") and (na == "NEG" or nb == "NEG" or na == nb)
    return na == nb


def construir(templates: Path, fichas_json: Path, salida: Path):
    plantillas, _ = importar(templates)
    fichas = json.load(open(fichas_json))
    recanon(fichas)
    por_codigo = {f["codigo"]: f for f in fichas}

    filas_prod, filas_micro, filas_def, filas_org, pendientes = [], [], [], [], []

    for pl in sorted(plantillas, key=lambda p: (p.cliente, p.producto, p.organico)):
        org = "Sí" if pl.organico else "No"
        cands = candidatos(pl, fichas)
        grupos = defaultdict(list)
        for c in cands:
            grupos[firma_defectos(c)].append(c)
        if not cands:
            estado = "Sin ficha encontrada"
        elif len(grupos) == 1:
            estado = "Asignada (todas las fichas candidatas tienen los mismos límites)"
        else:
            estado = f"Revisar: {len(grupos)} variantes de límites entre las fichas candidatas"
        # ficha de referencia: la variante más común, y dentro de ella la revisión más nueva
        ref = None
        if grupos:
            mayor = max(grupos.values(), key=len)
            ref = sorted(mayor, key=lambda f: f["codigo"])[0]
        codigos = ", ".join(sorted(c["codigo"] for c in cands))

        decl = pl.datos.get("Pesticides declaration", "").lower()
        pest = PESTICIDAS["free"] if "free" in decl else PESTICIDAS["mrl"]

        filas_prod.append([pl.cliente, pl.producto, org, ref["codigo"] if ref else "", codigos, estado,
                           ref["brix"] if ref else "", ref["ph"] if ref else "",
                           ref["revision"] if ref else "", pest, pl.archivo])
        if not ref or len(grupos) > 1:
            pendientes.append([pl.cliente, pl.producto, org, estado, codigos])

        # ---- micro: plantilla vs ficha
        micro_ficha = {}
        if ref:
            for m in ref["micro"]:
                micro_ficha.setdefault(m["clave"] or m["parametro"], m["spec"])
        vistos = set()
        for m in pl.micro:
            clave, nombre = canon(m["parametro"], NOMBRES_MICRO)
            nombre = nombre or m["parametro"]
            spec_pl = m["spec"]
            corr = CORRECCIONES_MICRO.get((pl.cliente, clave))
            nota = ""
            if corr:
                nota = f"Corregido de '{spec_pl}' a '{corr}' (decisión QA)"
                spec_pl = corr
            spec_fi = micro_ficha.get(clave, "")
            if clave == "yeast" and not spec_fi:
                spec_fi = micro_ficha.get("yeast_mold", "")
            if clave == "mold" and not spec_fi:
                spec_fi = micro_ficha.get("yeast_mold", "")
            if clave in ("listeria", "listeria_mono") and not spec_fi:
                spec_fi = micro_ficha.get("listeria_mono", "") or micro_ficha.get("listeria", "")
            if not ref:
                coincide = "—"
            elif not spec_fi:
                coincide = "No está en la ficha"
            else:
                coincide = "Sí" if misma_spec(spec_pl, spec_fi) else "NO"
            vistos.add(clave)
            filas_micro.append([pl.cliente, pl.producto, org, nombre, m["parametro"], spec_pl, spec_fi,
                                ref["codigo"] if ref else "", coincide, m["m"], m["M"], m["c"], m["plan"],
                                m["metodo"], nota])

        # ---- defectos: nombres estandarizados + límite desde la ficha
        lim_ficha = defaultdict(list)
        if ref:
            for d in ref["defectos"]:
                txt = d["limite"] + (f" ({d['detalle'][:50]})" if d.get("detalle") and d["clave"] == "stem" else "")
                if d.get("fruta"):
                    txt = f"{d['fruta']}: {d['limite']}"
                lim_ficha[d["clave"] or d["parametro"]].append(txt)
        usados = set()
        for d in pl.defectos:
            clave, nombre = canon(d["parametro"], NOMBRES_DEFECTOS)
            nombre = nombre or d["parametro"]
            lim = " | ".join(lim_ficha.get(clave, [])) if clave else ""
            if not lim and clave == "mould":
                lim = " | ".join(lim_ficha.get("damage_combo", []))
            if not lim and clave in ("insect", "damage"):
                lim = " | ".join(lim_ficha.get("damage_combo", []))
            usados.add(clave)
            origen = "Ficha " + ref["codigo"] if lim else ("Plantilla" if d["limite"] else "")
            filas_def.append([pl.cliente, pl.producto, org, nombre, d["parametro"],
                              lim or d["limite"], origen, d["resultado_defecto"]])
        # defectos que la ficha exige y la plantilla no declara
        if ref:
            for clave, lims in lim_ficha.items():
                if clave in usados or clave in ("caliber", ""):
                    continue
                if clave == "damage_combo" and usados & {"mould", "insect", "damage"}:
                    continue
                nombre = next((n for k, n, _ in NOMBRES_DEFECTOS if k == clave), clave)
                filas_def.append([pl.cliente, pl.producto, org, nombre, "(no está en la plantilla)",
                                  " | ".join(lims), "Ficha " + ref["codigo"], ""])

        for f in pl.fisico:
            k = f["parametro"].lower()
            if "brix" in k or k.startswith("average ph") or k == "ph":
                continue
            for clave, (nom, texto) in ORGANOLEPTICO.items():
                if clave[:5] in k or (clave == "colour" and "color" in k) or (clave == "flavour" and "flavor" in k):
                    filas_org.append([pl.cliente, pl.producto, org, nom, texto, f["parametro"], f["texto_fijo"]])
                    break

    # ---- fichas (todas)
    filas_fichas = [[f["codigo"], f["marca"], f["producto"], "Sí" if f["organico"] else "No", f["revision"],
                     f["brix"], f["ph"], len(f["defectos"]), len(f["micro"]), f["archivo"]] for f in fichas]
    filas_fd = [[f["codigo"], f["marca"], d["parametro"], d["parametro_original"], d.get("detalle", ""),
                 d.get("fruta", ""), d["limite"]] for f in fichas for d in f["defectos"]]
    filas_fm = [[f["codigo"], f["marca"], m["parametro"], m["parametro_original"], m["spec"]]
                for f in fichas for m in f["micro"]]

    escribir(salida, {
        "Productos": (["Cliente", "Producto", "Orgánico", "Ficha asignada", "Fichas candidatas", "Estado",
                       "Brix (ficha)", "pH (ficha)", "Revisión ficha", "Declaración pesticidas (estándar)",
                       "Plantilla"], filas_prod),
        "Microbiologia": (["Cliente", "Producto", "Orgánico", "Parámetro (estándar)", "Nombre en plantilla",
                           "Spec plantilla", "Spec ficha", "Ficha", "¿Coinciden?", "m", "M", "c", "Plan",
                           "Método", "Nota"], filas_micro),
        "Defectos": (["Cliente", "Producto", "Orgánico", "Parámetro (estándar)", "Nombre en plantilla",
                      "Límite", "Origen del límite", "Resultado por defecto"], filas_def),
        "Organoleptico": (["Cliente", "Producto", "Orgánico", "Parámetro (estándar)", "Texto estándar",
                           "Nombre en plantilla", "Texto en plantilla"], filas_org),
        "Pendientes": (["Cliente", "Producto", "Orgánico", "Motivo", "Fichas candidatas"], pendientes),
        "Fichas": (["Código", "Marca/carpeta", "Producto", "Orgánico", "Revisión", "Brix", "pH",
                    "N° defectos", "N° micro", "Archivo"], filas_fichas),
        "Fichas_Defectos": (["Código", "Marca/carpeta", "Parámetro (estándar)", "Nombre en ficha",
                             "Detalle", "Fruta", "Límite"], filas_fd),
        "Fichas_Micro": (["Código", "Marca/carpeta", "Parámetro (estándar)", "Nombre en ficha", "Spec"], filas_fm),
    })
    return filas_prod, filas_micro, filas_def, pendientes


def escribir(salida, hojas):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    wb.remove(wb.active)
    rojo = PatternFill("solid", fgColor="F8D7DA")
    amar = PatternFill("solid", fgColor="FFF3CD")
    cab_fill = PatternFill("solid", fgColor="16324F")
    for nombre, (cab, filas) in hojas.items():
        ws = wb.create_sheet(nombre)
        ws.append(cab)
        for f in filas:
            ws.append(f)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = cab_fill
            c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for i, col in enumerate(ws.columns, 1):
            ancho = max((len(str(c.value or "")) for c in col), default=8)
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, ancho + 2), 55)
        if nombre == "Microbiologia":
            for row in ws.iter_rows(min_row=2):
                if row[8].value == "NO":
                    for c in row:
                        c.fill = rojo
                elif row[14].value:
                    for c in row:
                        c.fill = amar
        if nombre == "Productos":
            for row in ws.iter_rows(min_row=2):
                if not str(row[5].value).startswith("Asignada"):
                    for c in row:
                        c.fill = amar
        if nombre == "Defectos":
            for row in ws.iter_rows(min_row=2):
                if not row[5].value:
                    for c in row:
                        c.fill = amar
                elif row[4].value == "(no está en la plantilla)":
                    for c in row:
                        c.fill = rojo
    wb.save(salida)


if __name__ == "__main__":
    p, m, d, pe = construir(Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3]))
    print(len(p), "productos;", sum(1 for x in m if x[8] == "NO"), "micro distintas;",
          sum(1 for x in d if not x[5]), "defectos sin límite;", len(pe), "pendientes")
