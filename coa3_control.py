"""Generador COA — controles antes y después de emitir (sin ventanas).

Fuera de límite, ficha dudosa, límites de otra ficha, numeración desde el registro, copia de lo emitido,
comparación de packing lists, búsqueda por lote, micro pegada desde Excel y respaldos.
"""
from __future__ import annotations

import json
import os
import re
import zipfile
from datetime import datetime

import coa3_registro as R
import coa3_specs as S

DIR_EMITIDOS = os.path.join(S.DIR, "emitidos")
DIR_RESPALDOS = os.path.join(S.APP_DIR, "Respaldos_COA")

# =====================================================================
# RESULTADO CONTRA LÍMITE
# =====================================================================
_NEG = re.compile(r"negativ|absen[ct]|ausen|none detected|not detected|no detectad|\bn\.?d\.?\b", re.I)
_POS = re.compile(r"positiv|presen[ct]|detect", re.I)
_NUM = r"\d+(?:[.,]\d+)?"


def _es_neg(t):
    return bool(_NEG.search(t))


def num_micro(t):
    """'100.000' / '100,000' -> 100000; '1,0x10^3' -> 1000; '<10' -> 10. None si no hay un número."""
    t = re.sub(r"(?<=\d)\s+(?=\d{3}\b)", "", str(t or ""))
    m = re.search(rf"({_NUM})\s*[x×*]\s*10\s*\^?\s*(\d+)", t, re.I)
    if m:
        return float(m.group(1).replace(",", ".")) * 10 ** int(m.group(2))
    m = re.search(r"\d{1,3}(?:[.,]\d{3})+(?!\d)|" + _NUM, t)
    if not m:
        return None
    n = m.group()
    return float(re.sub(r"[.,]", "", n)) if re.fullmatch(r"\d{1,3}(?:[.,]\d{3})+", n) else float(n.replace(",", "."))


def limite_micro(spec):
    """(número, estricto) del límite: '<5.000 cfu/g' -> (5000, True). En 'combined' manda el último '<'."""
    s = re.sub(r"(?<=\d)\s+(?=\d{3}\b)", "", spec or "")
    hallados = re.findall(r"([<≤˂])\s*([\d.,]*\d)", s)
    if hallados:
        signo, n = hallados[-1]
        return num_micro(n), signo != "≤"
    return num_micro(s), False


def fuera_micro(spec, resultado):
    """True = fuera de límite, False = cumple, None = no se puede comparar."""
    s, r = str(spec or "").strip(), str(resultado or "").strip()
    if not s or not r:
        return None
    if _es_neg(s):
        return False if _es_neg(r) else True if _POS.search(r) else None
    lim, estricto = limite_micro(s)
    if lim is None:
        return None
    if _es_neg(r):
        return False
    n = num_micro(r)
    if n is None:
        return None
    if r.lstrip().startswith(("<", "≤", "˂")):       # '<10' con límite '<10' cumple
        return False if n <= lim else None
    return n >= lim if estricto and not r.startswith(">") else n > lim or (r.startswith(">") and n >= lim)


def tipo_limite(limite):
    """'rango', 'minimo', 'maximo', 'ninguno' o '' (vacío o no aplica)."""
    t = S.fold(str(limite or "").replace("–", "-").replace("≥", ">=").replace("≻", ">").replace("≤", "<="))
    if not t or re.match(r"n\.?/?a\b", t):
        return ""
    if re.match(rf"\D{{0,3}}{_NUM}\s*(?:-|to|a)\s*{_NUM}", t) or re.match(rf"{_NUM}\s*\+", t):
        return "rango"
    if re.search(r">|greater|\bmin\b|\bminimo", t) and "%" not in t and not re.search(r"\bun\b|\bmm\b|\"", t):
        return "minimo"
    if re.fullmatch(r"none|ningun[oa]?|no|0\s*%?", t):
        return "ninguno"
    return "maximo"


def fuera_calidad(limite, resultado):
    """Igual que fuera_micro, para calidad, °Brix y pH. Ante la duda devuelve None: no inventa excesos."""
    lim, r = str(limite or "").strip(), str(resultado or "").strip()
    tipo = tipo_limite(lim)
    if not tipo or not r:
        return None
    if re.fullmatch(r"(?i)none|ningun[oa]?|no|n/?d", r):
        return False if tipo in ("ninguno", "maximo") else None
    m = re.search(_NUM, r)
    if not m:
        return None
    n = float(m.group().replace(",", "."))
    nums = [float(x.replace(",", ".")) for x in re.findall(_NUM, lim)]
    if tipo == "rango":
        t = lim.replace("–", "-")
        mm = re.search(rf"({_NUM})\s*\+\s*-\s*({_NUM})", t)
        if mm:
            c, d = (float(x.replace(",", ".")) for x in mm.groups())
            return not c - d <= n <= c + d
        return not nums[0] <= n <= nums[1]
    if tipo == "minimo":
        return n < nums[0] or (n == nums[0] and ">" in lim.replace("≻", ">") and "≥" not in lim)
    if n == 0:
        return False
    if tipo == "ninguno":
        return True
    if ("%" in r) != ("%" in lim) and "%" in r:
        return None
    if "%" in lim:
        topes = [float(x.replace(",", ".")) for x in re.findall(rf"({_NUM})\s*%", lim)]
        return n > max(topes)
    if re.search(r"/\s*\d|[″”\"]|\bin\b|\bper\b", lim) or len(nums) > 1:     # '1/440 lb', '1/32″', '3 un in 30 lb'
        return None
    return n > nums[0] if nums else None


def excesos(m):
    """Resultados fuera de límite del COA ya armado: [(parámetro, lote o '', resultado, límite)]."""
    out = []
    for nombre, d in (("°Brix", m["brix"]), ("pH", m["ph"])):
        if fuera_calidad(d.get("limite"), d.get("resultado")):
            out.append((nombre, "", d["resultado"], d["limite"]))
    for c in m["calidad"]:
        if fuera_calidad(c.get("limite"), c.get("resultado")):
            out.append((c["parametro"], "", c["resultado"], c["limite"]))
    from coa3_doc import encabezado_col
    for l in m["lotes"]:
        r = m["micro_res"].get(l["lote"], {})
        suma = {}
        for c in m["micro_cols"]:
            nombre = encabezado_col(c)
            if c.get("n_series"):
                m_, _ = limite_micro(c.get("m") or c["spec"])
                tope = num_micro(c.get("M") or "")
                entre = 0
                for i in range(1, 6):
                    v = str(r.get(f"{c['clave']}_n{i}") or "").strip()
                    n = None if v.startswith("<") else num_micro(v)
                    if n is not None and tope is not None and n > tope:
                        out.append((f"{nombre} n{i}", l["lote"], v, f"M {c['M']}"))
                    elif n is not None and m_ is not None and n > m_:
                        entre += 1
                if str(c.get("c", "")).isdigit() and entre > int(c["c"]):
                    out.append((nombre, l["lote"], f"{entre} muestras sobre m", f"m {c.get('m', '')}, c = {c['c']}"))
                continue
            v = str(r.get(c["clave"]) or "").strip()
            if fuera_micro(c["spec"], v):
                out.append((nombre, l["lote"], v, c["spec"]))
            if c["clave_std"] in ("yeast", "mold") and "combined" in c["spec"].lower() and num_micro(v) is not None:
                suma[c["clave_std"]] = (num_micro(v), v, c["spec"])
        if len(suma) == 2:
            lim, estricto = limite_micro(suma["yeast"][2])
            total = suma["yeast"][0] + suma["mold"][0]
            solos = any(fuera_micro(x[2], x[1]) for x in suma.values())
            if lim is not None and not solos and (total >= lim if estricto else total > lim):
                out.append(("Yeast + mould", l["lote"], f"{suma['yeast'][1]} + {suma['mold'][1]}", suma["yeast"][2]))
    return out


# =====================================================================
# FICHA DUDOSA
# =====================================================================
_MARCAS = {"great value": ("great value",), "happy belly": ("happy belly",), "bowl & basket": ("bowl",),
           "wholesome pantry": ("wholesome", "whole some"), "nature's promise": ("nature",),
           "food lion": ("food lion",), "hannaford": ("hannaford",), "sysco": ("sysco",),
           "trader joe's": ("trader joe",), "lidl": ("lidl",), "james farm": ("james farm",),
           "livemore": ("livemore", "live more"), "taeq": ("taeq",), "qualita": ("qualita",), "seiyu": ("seiyu",)}


def marcas(texto):
    t = re.sub(r"\s+", " ", re.sub(r"[_\-]", " ", S.fold(texto)))
    return {m for m, claves in _MARCAS.items() if any(c in t for c in claves)}


def _marcas_ficha(f):
    propias = marcas(f.get("producto", "") + " " + os.path.basename(re.sub(r"\\", "/", f.get("archivo", ""))))
    return propias or marcas(f.get("archivo", ""))


def alerta_ficha(store, cliente, producto, ficha):
    """Texto si la ficha asignada parece de otra marca o de otra fruta y hay una mejor; '' si se ve bien."""
    if not ficha or f"{S.clave_producto(producto)}|{ficha['codigo']}" in store.ajustes.get("fichas_ok", []):
        return ""
    prod = S.fold(producto)
    mp, mf = marcas(producto), _marcas_ficha(ficha)
    frutas = {p for k, p in S.PREFIJO_FRUTA if k in prod}
    mezcla = len(frutas) > 1 or any(re.search(rf"\b{w}", prod) for w in ("mix", "medley", "blend", "triple", "cherry berry"))
    organico = bool(re.search(r"\borganic\b", prod))
    es_mezcla = ficha["codigo"].startswith(("MB", "MF"))
    otra_marca = bool(mp and mf and not mp & mf)
    otra_fruta = mezcla and not es_mezcla
    if not (otra_marca or otra_fruta):
        return ""

    def sirve(f):
        cod = f["codigo"]
        return (f is not ficha and (not mp or mp & _marcas_ficha(f)) and bool(f.get("organico")) == organico
                and (cod.startswith(("MB", "MF")) if mezcla else any(cod.startswith(p) for p in frutas)))
    mejores = [f for f in store.sugerir(cliente, producto, 60) if sirve(f)]
    palabras = set(re.findall(r"[a-z]{4,}", prod))
    mejores.sort(key=lambda f: -len(palabras & set(re.findall(r"[a-z]{4,}", S.fold(f.get("producto", ""))))))
    if not mejores and not otra_marca:
        return ""
    porque = (f"la ficha es de {', '.join(sorted(mf))} y el producto es {', '.join(sorted(mp))}" if otra_marca else
              "el producto es una mezcla y la ficha es de una sola fruta")
    return porque + (f". Podría ser {mejores[0]['codigo']} ({mejores[0].get('producto', '')[:45]})" if mejores else "")


def ficha_confirmada(store, producto, codigo):
    store.ajustes.setdefault("fichas_ok", []).append(f"{S.clave_producto(producto)}|{codigo}")
    store.guardar_ajustes()


def limites_distintos(calidad, ficha, esperado, fichas=None):
    """Diferencias entre los límites guardados en el COA y los de la ficha: [(parámetro, en el COA, en la ficha)].

    'esperado' es la calidad armada con la ficha vigente. No cuenta lo que el usuario cambió a mano
    (solo este COA) ni un estándar de otra ficha elegido a propósito.
    """
    if not calidad or not ficha:
        return []
    if calidad.get("ficha") and calidad.get("ficha_asignada") == ficha["codigo"] != calidad["ficha"]:
        return []
    nuevos = {o["parametro"]: o for o in esperado["orden"]}
    out = []
    for o in calidad.get("orden", []):
        n, viejo = o.get("parametro"), str(o.get("orig") or "").strip()
        if not n or not viejo or o.get("solo_coa"):
            continue
        if n not in nuevos:
            out.append((n, o.get("limite", ""), "(no está en la ficha)"))
        elif viejo != str(nuevos[n]["orig"] or "").strip() and o.get("limite") != nuevos[n]["limite"]:
            out.append((n, o.get("limite", ""), nuevos[n]["limite"] or "(vacío)"))
    return out


# =====================================================================
# NUMERACIÓN Y REVISIONES
# =====================================================================
_NUMERO = re.compile(r"^(COA-.+-(\d{2,}))(?:-R(\d+))?$")


def clave_num(producto):
    """El mismo producto aunque el PL traiga o no el país: 'MANGO … (PERU)' = 'MANGO …'."""
    return S.clave_producto(re.sub(r"\([^)]*\)", " ", producto or ""))


def numerar(filas, prefijo, productos, *, manual=False, cliente="", po=""):
    """N° de COA de cada producto según el registro.

    filas: registro completo. prefijo: 'COA-E010191'. Devuelve
    {producto: {"base", "rev" (última emitida, 0 si ninguna), "anterior" (N° que se reemplazaría), "fila"}}.
    """
    usados, por_producto = {}, {}
    for f in filas:
        m = _NUMERO.match(f.get("N° COA", "").strip())
        if not m or not m.group(1).startswith(prefijo + "-"):
            continue
        k = clave_num(f.get("Producto", ""))
        usados.setdefault(m.group(1), k)
        if manual and (S.fold(f.get("Cliente", "")) != S.fold(cliente) or f.get("PO", "").strip() != po.strip()):
            continue                          # dos COA manuales del mismo día no son el mismo COA
        rev = int(m.group(3) or 1)
        prev = por_producto.get(k)
        if not prev or rev >= prev["rev"]:
            por_producto[k] = {"base": m.group(1), "rev": rev, "anterior": f["N° COA"].strip(), "fila": f}
    out, tomados = {}, set(usados)
    for p in productos:
        if clave_num(p) in por_producto and por_producto[clave_num(p)]["base"] not in {x["base"] for x in out.values()}:
            out[p] = dict(por_producto[clave_num(p)])
    for i, p in enumerate(productos, 1):
        if p in out:
            continue
        n = i if f"{prefijo}-{i:02d}" not in tomados else 1
        while f"{prefijo}-{n:02d}" in tomados:
            n += 1
        base = f"{prefijo}-{n:02d}"
        tomados.add(base)
        out[p] = {"base": base, "rev": 0, "anterior": "", "fila": None}
    return out


def numero(base, rev):
    return base + (f"-R{rev:02d}" if rev > 1 else "")


# =====================================================================
# COPIA DE LO EMITIDO
# =====================================================================

def guardar_emitido(m, archivo):
    """Guarda los datos exactos con que se imprimió el COA. Nunca pisa una copia anterior."""
    os.makedirs(DIR_EMITIDOS, exist_ok=True)
    base = re.sub(r"[^A-Za-z0-9_-]+", "_", m["coa_no"]) + f"_{datetime.now():%Y%m%d-%H%M%S}"
    ruta, n = os.path.join(DIR_EMITIDOS, base + ".json"), 1
    while os.path.exists(ruta):
        n += 1
        ruta = os.path.join(DIR_EMITIDOS, f"{base}_{n}.json")
    with open(ruta, "w", encoding="utf-8") as f:
        json.dump({"coa_no": m["coa_no"], "archivo": archivo, "emitido": f"{datetime.now():%d-%m-%Y %H:%M}", "modelo": m},
                  f, ensure_ascii=False, default=R._serial)
    return ruta


def leer_emitidos(coa_no):
    """Copias guardadas de ese N° de COA, de la más nueva a la más antigua."""
    pre = re.sub(r"[^A-Za-z0-9_-]+", "_", coa_no) + "_"
    try:
        nombres = [n for n in os.listdir(DIR_EMITIDOS) if n.startswith(pre) and n.endswith(".json")]
    except OSError:
        return []
    out = []
    for n in sorted(nombres, reverse=True):
        try:
            with open(os.path.join(DIR_EMITIDOS, n), encoding="utf-8") as f:
                out.append(json.load(f, object_hook=R._deserial))
        except (OSError, ValueError):
            pass
    return out


def contenido(m):
    """Lo que dice el COA, como [(sección, dato, valor)], tal como se imprime."""
    import coa3_doc as D
    out = [("Embarque", e, v) for e, v in (("Producto", m["producto"]), ("Ficha", m["ficha"] or "Sin ficha"),
                                           ("Embarque", m["embarque"]), ("PO", m["po"]))]
    out += [("Embarque", e, v) for e, v in D.datos_banda(m)]
    enc, filas, total = D.tabla_lotes(m)
    for f in filas + [total]:
        out.append(("Lotes", str(f[0]), " · ".join(f"{c}: {v}" for c, v in list(zip(enc, f))[1:] if v)))
    out += [("Calidad", n, f"{r or '—'}   (límite {l or '—'})") for n, l, r in D.filas_calidad(m)]
    cols = m["micro_cols"]
    for c in cols:
        spec = (f"{c.get('m')} / {c.get('M')}" if c.get("m") else c["spec"]) or "—"
        out.append(("Micro: especificación", D.encabezado_col(c), spec))
    for l in m["lotes"]:
        r = m["micro_res"].get(l["lote"], {})
        for c in cols:
            v = (" / ".join(str(r.get(f"{c['clave']}_n{i}") or "—") for i in range(1, 6)) if c.get("n_series")
                 else str(r.get(c["clave"]) or "—"))
            out.append((f"Micro: lote {l['lote']}", D.encabezado_col(c), v))
    out += [("Declaración", "Pesticidas", m.get("pesticidas") or "(no se imprime)")]
    out += [("Declaración", a, b) for a, b in m.get("organoleptico", [])]
    return out


def diferencias(antes, ahora):
    """Cambios entre dos COA: [(sección, dato, antes, ahora)]."""
    a = {(s, d): v for s, d, v in contenido(antes)}
    b = {(s, d): v for s, d, v in contenido(ahora)}
    return [(s, d, a.get((s, d), "(no estaba)"), b.get((s, d), "(ya no está)"))
            for s, d in list(a) + [k for k in b if k not in a] if a.get((s, d)) != b.get((s, d))]


# =====================================================================
# COMPARAR LOTES DE DOS PL
# =====================================================================
_CAMPOS_LOTE = (("cajas", "Cajas"), ("neto", "Kg netos"), ("bruto", "Kg brutos"), ("produccion", "Producción"),
                ("vencimiento", "Vencimiento"))


def _txt(v):
    if isinstance(v, datetime):
        return v.strftime("%d-%m-%Y")
    if isinstance(v, (int, float)):
        return f"{v:,.2f}".rstrip("0").rstrip(".") if v % 1 else f"{int(v):,}"
    return str(v or "—")


def comparar_lotes(antes, ahora):
    """[(producto, lote, dato, antes, ahora)] entre dos {producto: [lotes]}."""
    out = []
    for p in list(antes) + [x for x in ahora if x not in antes]:
        if not ahora.get(p):
            if antes.get(p):
                out.append((p, "", "Producto", "estaba", "no está"))
            continue
        if not antes.get(p):
            out.append((p, "", "Producto", "no estaba", "nuevo"))
            continue
        a, b = {str(l["lote"]): l for l in antes[p]}, {str(l["lote"]): l for l in ahora[p]}
        for lote in list(a) + [x for x in b if x not in a]:
            if lote not in b:
                out.append((p, lote, "Lote", f"{_txt(a[lote]['cajas'])} cajas", "no está"))
            elif lote not in a:
                out.append((p, lote, "Lote", "no estaba", f"{_txt(b[lote]['cajas'])} cajas"))
            else:
                for k, titulo in _CAMPOS_LOTE:
                    x, y = a[lote].get(k), b[lote].get(k)
                    if isinstance(x, (int, float)) and isinstance(y, (int, float)):
                        distinto = abs(x - y) > 0.01
                    else:
                        distinto = (x or None) != (y or None)
                    if distinto:
                        out.append((p, lote, titulo, _txt(x), _txt(y)))
    return out


# =====================================================================
# BUSCAR UN LOTE (recall)
# =====================================================================

def buscar_lote(texto, filas, borradores=()):
    """COA emitidos y borradores donde aparece un lote. Acepta '63071-2' y varios separados por espacio o coma."""
    from coa_pdf import base_lote
    buscados = {base_lote(x.upper()) for x in re.split(r"[\s,;]+", texto.strip()) if x}
    vig = {id(f) for f in R.vigentes(filas)}
    out, con_coa = [], set()
    for f in filas:
        for lote in {x.strip() for x in f["Lotes"].split(",") if x.strip()}:
            if base_lote(lote.upper()) not in buscados:
                continue
            cajas = ""
            for copia in leer_emitidos(f["N° COA"])[:1]:
                cajas = next((_txt(l["cajas"]) for l in copia["modelo"]["lotes"] if str(l["lote"]) == lote), "")
            out.append({"Lote": lote, "Estado": "Vigente" if id(f) in vig else "Reemplazado", "N° COA": f["N° COA"],
                        "Fecha": f["Fecha emisión"], "Cliente": f["Cliente"], "Embarque": f["Embarque"], "PO": f["PO"],
                        "Producto": f["Producto"], "Cajas del lote": cajas, "Archivo": f["Archivo"]})
            con_coa.add((f["Embarque"].strip(), clave_num(f["Producto"]), lote))
    for d in borradores:
        info = d.get("info", {})
        for p, lotes in d.get("lotes", {}).items():
            for l in lotes or []:
                lote = str(l["lote"])
                if base_lote(lote.upper()) in buscados and (info.get("embarque", "").strip(), clave_num(p), lote) not in con_coa:
                    out.append({"Lote": lote, "Estado": "Borrador, sin emitir", "N° COA": "", "Fecha": d.get("guardado", ""),
                                "Cliente": info.get("cliente", ""), "Embarque": info.get("embarque", ""),
                                "PO": info.get("po", ""), "Producto": p, "Cajas del lote": _txt(l.get("cajas")),
                                "Archivo": ""})
    orden = {"Vigente": 0, "Borrador, sin emitir": 1}
    return sorted(out, key=lambda x: orden.get(x["Estado"], 2))


# =====================================================================
# MICRO PEGADA DESDE EXCEL
# =====================================================================
_SINONIMOS = {
    "tpc": ("total plate count", "tpc", "tvc", "ram", "recuento total", "aerobios", "plate count", "mesofilos"),
    "coliforms": ("total coliforms", "coliforms", "coliformes"), "ecoli": ("e. coli", "e.coli", "e coli", "escherichia"),
    "yeast": ("yeast", "yeasts", "levadura", "levaduras"), "mold": ("mold", "molds", "mould", "moulds", "moho", "mohos", "hongos"),
    "yeast_mold": ("yeast and mold", "yeast & mould", "yeast & mold", "mohos y levaduras", "hongos y levaduras"),
    "saureus": ("staphylococcus", "s. aureus", "s aureus", "staph", "aureus", "estafilococo"),
    "salmonella": ("salmonella",), "listeria": ("listeria",), "hepa": ("hepatitis", "hep a", "hepa", "vha", "hav"),
    "noro_gi": ("norovirus gi", "noro gi"), "noro_gii": ("norovirus gii", "noro gii"), "noro": ("norovirus", "noro"),
    "stec": ("stec",), "ecoli_o157": ("o157",)}


def _es_o157(t):
    return "o157" in t


def _param_de(titulo, params):
    """Parámetro del formato que corresponde a un título de columna escrito a mano. None si ninguno calza."""
    t = re.sub(r"\s+", " ", re.sub(r"\([^)]*\)|\bufc\b.*|\bcfu\b.*", " ", S.fold(titulo))).strip(" .:/")
    if not t:
        return None
    for p in params:
        exactos = {S.fold(p["nombre"]), S.fold(p["clave"])} | {S.fold(x).strip() for x in (p.get("sinonimos") or "").split(",")}
        if t in exactos - {""}:
            return p
    std = None
    if _es_o157(t):
        std = "ecoli_o157"
    elif re.search(r"levadura|yeast", t) and re.search(r"moho|hongo|mou?ld", t):
        std = "yeast_mold"
    elif re.search(r"noro.*\b(gii|g2|ii)\b", t):
        std = "noro_gii"
    elif re.search(r"noro.*\b(gi|g1|i)\b", t):
        std = "noro_gi"
    else:
        std = next((k for k, vs in _SINONIMOS.items() if any(re.search(rf"\b{re.escape(v)}", t) for v in vs)), None)
    if std is None:
        return None
    for p in params:
        k = S.clave_std_param(p)
        if k == std or {k, std} == {"listeria", "listeria_mono"}:
            return p
    return None


def leer_pegado(texto, productos, formatos, actual=None):
    """Interpreta una tabla copiada de Excel: lotes hacia abajo y parámetros hacia el lado, o al revés.

    productos: {producto: [lotes]}; formatos: {producto: formato con todos sus parámetros}.
    Devuelve (cambios {(producto, lote): {clave: valor}}, avisos [texto], columnas no reconocidas [texto]).
    """
    from coa_pdf import base_lote
    filas = [[c.strip().strip('"').strip() for c in l.split("\t")] for l in texto.replace("\r", "").split("\n") if l.strip()]
    if not filas or max(len(f) for f in filas) < 2:
        return {}, ["No veo una tabla. Copia desde Excel el encabezado y las filas, con los lotes incluidos."], []
    ancho = max(len(f) for f in filas)
    filas = [f + [""] * (ancho - len(f)) for f in filas]
    todos = {base_lote(str(l).upper()): str(l) for ls in productos.values() for l in ls}

    def lote_de(c):
        t = re.sub(r"(?i)^\s*(lote|lot)\s*(n[°ºo]\.?)?\s*:?\s*", "", c).strip()
        t = re.sub(r"\.0+$", "", t).upper()
        return todos.get(base_lote(t))

    params = {}
    for f in formatos.values():
        for p in f.get("parametros", []):
            params.setdefault(p["clave"], p)
    params = list(params.values())
    # La orientación con más lotes en una misma columna es la correcta; si no, se da vuelta
    def lotes_en_columna(t):
        return max(sum(1 for f in t if lote_de(f[c])) for c in range(len(t[0])))
    vuelta = [list(x) for x in zip(*filas)]
    if lotes_en_columna(vuelta) > lotes_en_columna(filas) or (
            lotes_en_columna(vuelta) == lotes_en_columna(filas)
            and sum(1 for c in filas[0] if _param_de(c, params)) < sum(1 for c in vuelta[0] if _param_de(c, params))):
        filas = vuelta
    i_enc = max(range(min(6, len(filas))), key=lambda i: sum(1 for c in filas[i] if _param_de(c, params)))
    enc = filas[i_enc]
    if not any(_param_de(c, params) for c in enc):
        return {}, ["No reconocí los nombres de los parámetros. Incluye la fila de títulos (TPC, Yeast, Mold…)."], []
    datos = filas[i_enc + 1:]
    c_lote = max(range(len(enc)), key=lambda c: (bool(re.match(r"(?i)\s*lot", enc[c])), sum(1 for f in datos if lote_de(f[c]))))
    c_prod = next((i for i, c in enumerate(enc) if re.match(r"(?i)\s*(producto?|descrip)", c)), None)
    c_n = next((i for i, c in enumerate(enc) if re.fullmatch(r"(?i)\s*(n|n[°º]|muestra|sample)\s*", c)), None)
    no_rec = [c for i, c in enumerate(enc) if c and i not in (c_lote, c_prod, c_n) and not _param_de(c, params)
              and not re.match(r"(?i)\s*(fecha|date|cliente|customer|embarque|obs)", c)]
    cambios, avisos, cuenta, ultimo = {}, [], {}, None
    for f in datos:
        crudo = f[c_lote].strip()
        lote = lote_de(crudo) if crudo else ultimo
        if not lote:
            if crudo and re.search(r"\d", crudo) and re.match(r"(?i)\s*lot", enc[c_lote]):
                avisos.append(f"Lote {crudo}: no está en este embarque, no se usa.")
            ultimo = None
            continue
        ultimo = lote
        destinos = [p for p, ls in productos.items() if lote in map(str, ls)]
        if len(destinos) > 1 and c_prod is not None and f[c_prod]:
            iguales = [p for p in destinos if clave_num(p) == clave_num(f[c_prod])]
            destinos = iguales or [p for p in destinos if S.clave_producto(f[c_prod]) in S.clave_producto(p)] or destinos
        if len(destinos) > 1 and actual in destinos and c_prod is None:
            destinos = [actual]
            avisos.append(f"Lote {lote}: está en varios productos; se usa el que tienes abierto ({actual[:40]}).")
        if len(destinos) != 1:
            avisos.append(f"Lote {lote}: está en varios productos. Agrega una columna Producto o abre su pestaña antes de pegar.")
            continue
        p = destinos[0]
        fmt = formatos[p]
        ps = fmt.get("parametros", [])
        n = cuenta[(p, lote)] = cuenta.get((p, lote), 0) + 1
        if c_n is not None and re.search(r"[1-5]", f[c_n]):
            n = int(re.search(r"[1-5]", f[c_n]).group())
        for i, c in enumerate(enc):
            if i in (c_lote, c_prod, c_n) or not f[i]:
                continue
            q = _param_de(c, ps)
            if not q:
                continue
            serie = fmt.get("tipo") == "n_series" and q.get("n_series")
            mm = re.search(r"\bn\s*([1-5])\b", S.fold(c))
            clave = f"{q['clave']}_n{int(mm.group(1)) if mm else min(n, 5)}" if serie else q["clave"]
            previo = cambios.setdefault((p, lote), {}).get(clave)
            if previo is not None and previo != f[i]:
                avisos.append(f"Lote {lote}: {q['nombre']} viene dos veces con valores distintos ({previo} y {f[i]}). Queda {previo}.")
                continue
            cambios[(p, lote)][clave] = f[i]
    sin = [f"{l} ({p[:25]})" for p, ls in productos.items() for l in map(str, ls) if (p, l) not in cambios]
    if cambios and sin:
        avisos.append("Lotes de este embarque que no venían en la tabla: " + ", ".join(sin[:12]) + (" …" if len(sin) > 12 else ""))
    if not cambios and not avisos:
        avisos.append("Ningún lote de la tabla corresponde a este embarque.")
    return {k: v for k, v in cambios.items() if v}, list(dict.fromkeys(avisos)), no_rec


# =====================================================================
# RESPALDOS
# =====================================================================
GRUPOS = (("fichas", "Fichas y su asignación a productos", ("Base_Fichas.xlsx", "specs_db.json", "mapeo_productos.json", "revisor_ok.json")),
          ("ajustes", "Formatos, reglas, ajustes, firma y logos", ("config.json", "reglas.json", "ajustes.json", "imagenes/")),
          ("borradores", "Borradores", ("borradores/",)),
          ("registro", "Registro de COA emitidos y sus copias", ("Registro_COAs.xlsx", "registro_pendiente.csv", "emitidos/")))


def _grupo(nombre):
    n = nombre[5:] if nombre.startswith("COA3/") else nombre
    return next((g for g, _, rutas in GRUPOS if any(n == r or (r.endswith("/") and n.startswith(r)) for r in rutas)), None)


def respaldar(etiqueta="", mantener=30):
    """Comprime COA3 y config.json en Respaldos_COA. Devuelve la ruta."""
    os.makedirs(DIR_RESPALDOS, exist_ok=True)
    nombre = f"COA_{datetime.now():%Y-%m-%d}" + (f"_{datetime.now():%H%M%S}_{etiqueta}" if etiqueta else "") + ".zip"
    ruta = os.path.join(DIR_RESPALDOS, nombre)
    tmp = ruta + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        cfg = os.path.join(S.APP_DIR, "config.json")
        if os.path.exists(cfg):
            z.write(cfg, "config.json")
        for raiz, _, archivos in os.walk(S.DIR):
            for a in archivos:
                if a.endswith(".tmp") or a.startswith("~$") or a.endswith(".tmp.xlsx"):
                    continue
                r = os.path.join(raiz, a)
                try:
                    with open(r, "rb") as f:
                        z.writestr("COA3/" + os.path.relpath(r, S.DIR).replace(os.sep, "/"), f.read())
                except OSError:
                    pass                  # abierto en otro programa: el resto igual se respalda
    os.replace(tmp, ruta)
    diarios = sorted(n for n in os.listdir(DIR_RESPALDOS) if re.fullmatch(r"COA_\d{4}-\d\d-\d\d\.zip", n))
    for viejo in diarios[:-mantener]:
        try:
            os.remove(os.path.join(DIR_RESPALDOS, viejo))
        except OSError:
            pass
    return ruta


def respaldo_diario():
    """Uno por día, al abrir el programa. Devuelve la ruta si lo hizo."""
    if not os.path.isdir(S.DIR) or os.path.exists(os.path.join(DIR_RESPALDOS, f"COA_{datetime.now():%Y-%m-%d}.zip")):
        return ""
    return respaldar()


def listar_respaldos():
    """[(ruta, nombre legible, tamaño)] del más nuevo al más antiguo."""
    try:
        rutas = [os.path.join(DIR_RESPALDOS, n) for n in os.listdir(DIR_RESPALDOS) if n.endswith(".zip")]
    except OSError:
        return []
    rutas.sort(key=os.path.getmtime, reverse=True)
    return [(r, datetime.fromtimestamp(os.path.getmtime(r)).strftime("%d-%m-%Y %H:%M") +
             ("  (antes de restaurar)" if "antes" in os.path.basename(r) else ""), os.path.getsize(r)) for r in rutas]


def restaurar(ruta, grupos):
    """Repone los grupos elegidos. Antes guarda cómo está todo ahora. Devuelve cuántos archivos repuso."""
    with zipfile.ZipFile(ruta) as z:
        malo = z.testzip()
        if malo:
            raise OSError(f"El respaldo está dañado ({malo}).")
        nombres = [n for n in z.namelist() if ".." not in n and _grupo(n) in grupos and not n.endswith("/")]
        respaldar("antes")
        for n in nombres:
            destino = os.path.join(S.APP_DIR, *n.split("/"))
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            tmp = destino + ".tmp"
            with open(tmp, "wb") as f:
                f.write(z.read(n))
            os.replace(tmp, destino)
    return len(nombres)


# =====================================================================
# REVISIÓN FINAL
# =====================================================================

def revisar_producto(store, m, *, producto, ficha, sin_ficha, formato, formato_nombre, calidad, micro, opciones, distintos):
    """Observaciones de un producto antes de emitir: [(nivel, tema, texto)].

    nivel: 'bloquea' (no se puede emitir), 'mal' (rojo), 'aviso' (amarillo), 'info'.
    formato: el completo, con los parámetros que agregan las reglas.
    """
    out = []
    if not formato.get("parametros"):
        out.append(("bloquea", "Formato", f"El formato de micro '{formato_nombre or '(vacío)'}' no existe o no tiene parámetros. "
                                          "Elige otro con 🔬 Formato…"))
    if not ficha and not sin_ficha:
        out.append(("bloquea", "Ficha", "Falta elegir la ficha técnica (o marcarlo sin ficha)."))
    if not m["lotes"]:
        out.append(("bloquea", "Lotes", "Falta ingresar los lotes."))
    for n, lote, v, lim in excesos(m):
        out.append(("mal", "Fuera de límite", f"{n}{f' · lote {lote}' if lote else ''}: {v}  (límite {lim})"))
    if distintos:
        out.append(("mal", "Límites", f"No son los de la ficha {ficha['codigo']}: " + "; ".join(
            f"{n}: {a or '(vacío)'} → ficha {b}" for n, a, b in distintos[:6]) + (" …" if len(distintos) > 6 else "")))
    orden = [o for o in (calidad or {}).get("orden", []) if o.get("parametro")]
    vacios = [o["parametro"] for o in orden if not str(o.get("resultado") or "").strip()]
    if len(vacios) == len(orden):
        out.append(("aviso", "Calidad", "Sin resultados de calidad."))
    elif vacios:
        base = [n for n in vacios if n.lower() in ("°brix", "brix", "ph")]
        otros = [n for n in vacios if n not in base]
        con_limite = [n for n in base if m["ph" if n.lower() == "ph" else "brix"].get("limite")]
        partes = ([f"{', '.join(con_limite)}: saldrá el límite con el resultado en blanco"] if con_limite else []) + (
            [f"{', '.join(otros)}: no saldrá en el COA"] if otros else [])
        if partes:
            out.append(("aviso", "Calidad", "Sin resultado. " + ". ".join(partes) + "."))
    exigidos, por_falta = R.faltan_micro(formato, {}), {}
    for l in m["lotes"]:
        r = (micro or {}).get(l["lote"], {})
        faltan = R.faltan_micro(formato, r)
        if faltan and set(exigidos) <= set(faltan) and R._con_dato(r):
            faltan = ["NINGÚN resultado digitado (los «Negative» y «<10» son los que vienen por defecto)"]
        if faltan:
            por_falta.setdefault(", ".join(faltan), []).append(l["lote"])
    for faltan, lotes in por_falta.items():
        out.append(("aviso", "Micro", f"Lote {', '.join(lotes)}: {'' if faltan.startswith('NING') else 'sin '}{faltan}"))
    from coa3_doc import encabezado_col
    sin_spec = [encabezado_col(c) for c in m["micro_cols"] if not (c["spec"] or c.get("m"))]
    if sin_spec:
        out.append(("aviso", "Micro", f"Columnas sin especificación (saldrá «—»): {', '.join(sin_spec)}"))
    a_mano = [f"{encabezado_col(c)}: {c['spec'] or '(vacía)'}" for c in m["micro_cols"] if c["origen"] == "Editado en el COA"]
    if a_mano:
        out.append(("aviso", "Micro", f"Especificación cambiada en ⚙ Opciones COA, distinta a la de la ficha: {'; '.join(a_mano)}"))
    alerta = alerta_ficha(store, m["cliente"], producto, ficha)
    if alerta:
        out.append(("aviso", "Ficha dudosa", f"{ficha['codigo']}: {alerta}."))
    import coa3_revisor as V
    dudosos = []
    for o in orden if ficha else []:
        orig = o.get("orig") if o.get("orig") is not None else o.get("limite", "")
        if str(o.get("resultado") or "").strip() and o.get("limite") and not o.get("solo_coa") \
                and V.analizar(o["parametro"], orig, es_mezcla=bool(orig and orig != o.get("limite")))[1] \
                and not V.esta_ok(ficha["codigo"], o["parametro"], orig):
            dudosos.append(f"{o['parametro']} ({o['limite']})")
    if dudosos:
        out.append(("info", "Límites", f"Por revisar, pueden estar mal leídos de la ficha: {'; '.join(dudosos)}"))
    negativos = [encabezado_col(c) for c in m["micro_cols"] if _es_neg(c["spec"]) and any(
        _es_neg(str(m["micro_res"].get(l["lote"], {}).get(c["clave"]) or "")) for l in m["lotes"])]
    if negativos:
        out.append(("info", "Confirmar", f"Se certifica negativo o ausencia: {', '.join(negativos)} — ese valor viene puesto "
                                         "por defecto: confírmalo con el informe del laboratorio."))
    return out


def comparacion(m):
    """[(parámetro, lote, límite, resultado, estado)] de todo lo que se imprime. estado: True fuera, False ok, None."""
    from coa3_doc import encabezado_col, filas_calidad
    out = [(n, "", l, r, fuera_calidad(l, r)) for n, l, r in filas_calidad(m)]
    malos = {(n, l) for n, l, _, _ in excesos(m)}
    for l in m["lotes"]:
        r = m["micro_res"].get(l["lote"], {})
        for c in m["micro_cols"]:
            n = encabezado_col(c)
            if c.get("n_series"):
                v = " / ".join(str(r.get(f"{c['clave']}_n{i}") or "—") for i in range(1, 6))
                mal = any(x[1] == l["lote"] and (x[0] == n or x[0].startswith(n + " n")) for x in malos)
                out.append((n, l["lote"], f"{c.get('m') or c['spec']} / {c.get('M', '')}", v, mal if "—" not in v else mal or None))
            else:
                v = str(r.get(c["clave"]) or "")
                out.append((n, l["lote"], c["spec"], v, fuera_micro(c["spec"], v)))
    return out
