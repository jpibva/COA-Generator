"""Lector de fichas técnicas (PDF "FROZEN PRODUCT SPECIFICATION").

Extrae de cada ficha: código de spec, producto, marca/carpeta, orgánico,
Brix, pH, fecha de revisión, defectos (con límite) y microbiología.
Los nombres de parámetros se estandarizan con NOMBRES_DEFECTOS / NOMBRES_MICRO.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

import pdfplumber

CODIGO = re.compile(r"(?<![A-Za-z])((?:AR|GR|BN|MB|BO|CRA|CR|DF|DR|FB|FT|KWS|MG|ML|MR|AV|PA|PI|UV|MF)\d{4})", re.I)

# ------------------------------------------------------------ estandarización
# (clave canónica, nombre a imprimir en el COA, palabras que lo identifican)
NOMBRES_DEFECTOS = [
    ("damage_combo", "Damage (mould, mechanical, insect)", []),
    ("color", "Color variation", ["color", "colour", "inmatur", "immatur", "pale", "white", "unripe"]),
    ("stem", "Stem", ["stem", "pedunc", "pedúnc", "stalk", "calyx", "crown"]),
    ("evm", "Extraneous vegetable matter", ["extraneous veget", "vegetal", "vegetable", "e.v.m", "leaves", "leaf"]),
    ("fm", "Foreign matter", ["foreign", "foreing", "harmless extraneous"]),
    ("overmature", "Overmature / crushed", ["overmatur", "over matur", "crushed", "sobremadur"]),
    ("mould", "Mould damage", ["mould", "mold", "decay", "rot"]),
    ("insect_count", "Insect / larvae count", ["insect count", "larva", "count of insect"]),
    ("insect", "Insect damage", ["insect"]),
    ("damage", "Damage (mechanical / sun)", ["damage", "bruis", "blemish", "sun"]),
    ("broken", "Broken / crumble", ["broken", "crumble", "pieces", "partid"]),
    ("flat", "Flat fruit", ["flat", "monkey"]),
    ("blocked", "Blocked / clusters", ["block", "bloc k", "cluster", "clump", "welded"]),
    ("dehydration", "Dehydration", ["dehydrat", "freezer burn"]),
    ("caliber", "Out of size", ["caliber", "size", "calib", "undersize", "diameter", "dimension", "unit weight", "count per", "thickness", "length", "targ et"]),
    ("pits", "Pits / pit fragments", ["pit", "carozo", "hueso", "stone fragment"]),
    ("brix", "Brix", ["brix"]),
    ("ph", "pH", ["ph"]),
]

NOMBRES_MICRO = [
    ("tpc", "Total Plate Count", ["aerobic", "plate count", "mesof", "t.v.c", "tpc", "apc"]),
    ("coliforms", "Total Coliforms", ["coliform"]),
    ("ecoli", "E. coli", ["coli"]),
    ("saureus", "Staphylococcus aureus", ["staph", "aureus"]),
    ("yeast_mold", "Yeast and mold", ["yeast and mold", "yeast & mold", "yeasts and molds", "combined"]),
    ("yeast", "Yeast", ["yeast", "yeats", "levadur"]),
    ("mold", "Mold", ["mold", "mould", "hongo"]),
    ("salmonella", "Salmonella", ["salmonella"]),
    ("listeria_mono", "Listeria monocytogenes", ["monocytogenes"]),
    ("listeria", "Listeria spp.", ["listeria"]),
    ("hepa", "Hepatitis A", ["hepatitis"]),
    ("noro", "Norovirus", ["norovirus"]),
    ("stec", "STEC", ["stec", "shiga"]),
    ("cronobacter", "Cronobacter", ["cronobacter"]),
]


IGNORAR = re.compile(r"^(stra?ndards?|defects|frozen product specification|especificaci[oó]n de producto congelado)$", re.I)


def canon(texto: str, tabla):
    t = texto.lower()
    if tabla is NOMBRES_DEFECTOS and sum(k in t for k in ("mold", "mould", "mechanical", "insect")) >= 2:
        return "damage_combo", "Damage (mould, mechanical, insect)"
    if tabla is NOMBRES_MICRO and "coli" in t and "coliform" in t:
        return "coliforms", "Total Coliforms"
    for clave, nombre, palabras in tabla:
        for p in palabras:
            if p == "ph":
                if re.search(r"\bph\b", t):
                    return clave, nombre
            elif p in t:
                return clave, nombre
    return "", ""


# ------------------------------------------------------------ utilidades


def _c(x):
    return re.sub(r"\s+", " ", (x or "").replace("\n", " ")).strip()


def _ingles(nombre: str) -> str:
    n = _c(nombre).rstrip("/ ").strip()
    if " / " in n or "/" in n:
        partes = [p.strip() for p in n.split("/") if p.strip()]
        return partes[0] if partes else n
    return n


def _es_vacia(fila):
    return not any(_c(c) for c in fila)


# ------------------------------------------------------------ defectos


def _defectos_tabla(tabla):
    filas = [[_c(c) for c in f] for f in tabla]
    if not filas:
        return []
    ncol = max(len(f) for f in filas)
    filas = [f + [""] * (ncol - len(f)) for f in filas]
    cab = filas[0]
    out = []

    # Formato multi-fruta: ['Standard', 'Strawberries', 'Blueberries', ...]
    if cab[0].lower().startswith("standard") and ncol >= 2 and any(cab[1:]):
        frutas = cab[1:]
        for f in filas[1:]:
            if not f[0]:
                continue
            for fr, lim in zip(frutas, f[1:]):
                if lim:
                    out.append({"parametro_original": _ingles(f[0]), "detalle": "",
                                "fruta": fr, "limite": lim})
        return out

    if ncol == 2:
        for f in filas:
            if f[0] and f[1] and not f[0].lower().startswith(("standard", "parameter")):
                out.append({"parametro_original": _ingles(f[0]), "detalle": "",
                            "fruta": "", "limite": f[1]})
        return out

    # Formato descriptivo de 3+ columnas: nombre | descripción | límite
    actual = ""
    for i, f in enumerate(filas):
        lim = f[-1]
        if not lim or _es_vacia(f[:-1]) and not actual:
            if not lim:
                continue
        nombre = f[0]
        if nombre:
            j = i + 1
            while "/" not in nombre and j < len(filas) and not filas[j][-1] and filas[j][0]:
                nombre += " " + filas[j][0]
                j += 1
            actual = nombre
        else:
            sig = filas[i + 1] if i + 1 < len(filas) else None
            if sig and sig[0] and not sig[-1] and "/" in sig[0]:
                actual = sig[0]
        if not actual:
            continue
        out.append({"parametro_original": _ingles(actual), "detalle": f[1] if ncol >= 3 else "",
                    "fruta": "", "limite": lim})
    return out


# ------------------------------------------------------------ micro


def _micro_tabla(tabla):
    out = []
    for f in tabla[1:]:
        f = [_c(c) for c in f]
        if not f or not f[0]:
            continue
        spec = " ".join(x for x in f[1:] if x)
        if not spec:
            continue
        out.append({"parametro_original": _ingles(f[0]), "spec": spec})
    return out


# ------------------------------------------------------------ ficha completa


def leer_ficha(ruta: Path, raiz: Path):
    rel = ruta.relative_to(raiz)
    ficha = {"archivo": str(rel), "marca": rel.parts[0].replace("SPECS ", "").replace("ESTANDAR ", "Estándar ").strip(),
             "codigo": "", "producto": "", "organico": False, "brix": "", "ph": "",
             "revision": "", "defectos": [], "micro": [], "error": ""}
    m = CODIGO.search(ruta.name)
    ficha["codigo"] = m.group(1).upper() if m else ""
    try:
        with pdfplumber.open(str(ruta)) as pdf:
            textos = [(p.extract_text() or "") for p in pdf.pages]
            texto = "\n".join(textos)
            mc = re.search(r"SPEC\s*N[ºo°]?\s*([A-Z]{2,3}\d{4})", texto)
            if mc:
                ficha["codigo"] = mc.group(1)
            mp = re.search(r"Product:\s*\n?(.+)", texto)
            if mp:
                prod = _c(mp.group(1))
                if prod.lower().startswith("net weight") or not prod:
                    prod = ""
                ficha["producto"] = prod
            mr = re.search(r"Q\.\s*Assurance\s*/\s*([A-Za-z]+\s+\d{4})", texto)
            ficha["revision"] = mr.group(1) if mr else ""
            ficha["organico"] = bool(re.search(r"organic|org\.", ruta.name + " " + ficha["producto"], re.I))
            for pi, pagina in enumerate(pdf.pages):
                t = textos[pi]
                for tabla in pagina.extract_tables():
                    if not tabla or not tabla[0]:
                        continue
                    plano = " ".join(_c(c) for f in tabla for c in f).lower()
                    cab = " ".join(_c(c) for c in tabla[0]).lower()
                    if "ferrous" in plano or "nutrition" in plano or "calories" in plano:
                        continue
                    if "microbiolog" in cab:
                        ficha["micro"] += _micro_tabla(tabla)
                    elif re.search(r"standards and tolerances|normas y tolerancias", t, re.I):
                        for d in _defectos_tabla(tabla):
                            ficha["defectos"].append(d)
                    for f in tabla:
                        f = [_c(c) for c in f]
                        if len(f) >= 2 and f[0]:
                            if re.search(r"brix", f[0], re.I) and not ficha["brix"]:
                                ficha["brix"] = next((x for x in f[1:] if x), "")
                            if re.fullmatch(r"ph(\s*/.*)?", f[0], re.I) and not ficha["ph"]:
                                ficha["ph"] = next((x for x in f[1:] if x), "")
            if not ficha["brix"]:
                mb = re.search(r"°\s*Brix\s+([\d.,]+\s*[-–]\s*[\d.,]+)", texto)
                ficha["brix"] = mb.group(1) if mb else ""
            if not ficha["ph"]:
                mph = re.search(r"\bpH\s+([\d.,]+\s*[-–]\s*[\d.,]+)", texto)
                ficha["ph"] = mph.group(1) if mph else ""
    except Exception as e:
        ficha["error"] = repr(e)
    # quitar Brix/pH/tamaño de la lista de defectos y estandarizar nombres
    defs = []
    for d in ficha["defectos"]:
        clave, nombre = canon(d["parametro_original"], NOMBRES_DEFECTOS)
        if clave in ("brix", "ph") or IGNORAR.match(d["parametro_original"]):
            continue
        d["clave"], d["parametro"] = clave, nombre or d["parametro_original"]
        defs.append(d)
    ficha["defectos"] = defs
    for mi in ficha["micro"]:
        clave, nombre = canon(mi["parametro_original"], NOMBRES_MICRO)
        mi["clave"], mi["parametro"] = clave, nombre or mi["parametro_original"]
    return ficha


def leer_carpeta(carpeta: Path):
    fichas = []
    for ruta in sorted(carpeta.rglob("*.pdf")):
        fichas.append(leer_ficha(ruta, carpeta))
    return fichas


if __name__ == "__main__":
    import json
    fs = leer_carpeta(Path(sys.argv[1]))
    json.dump(fs, open(sys.argv[2], "w"), ensure_ascii=False, indent=1)
    print(len(fs), "fichas")
