"""Revisor de límites de la base de fichas.

Recorre los límites de defectos y marca los que probablemente están mal leídos o mal escritos,
con una sugerencia de corrección. Son reglas fijas, no inteligencia artificial: cada hallazgo
dice el motivo, y nada cambia en la base hasta que el usuario aplica la corrección.
"""
from __future__ import annotations

import json
import os
import re

import coa3_specs as S

F_OK = os.path.join(S.DIR, "revisor_ok.json")

# Español -> inglés (solo frases típicas de las fichas; el resto queda para revisión manual)
TRADUCCIONES = [
    (r"\bpor\s+caja\b", "per case"), (r"\bpor\s+bolsa\b", "per bag"), (r"\bpor\s+(?:1\s*)?kg\b", "per kg"),
    (r"\bpor\s+(?:1\s*)?lb\b", "per lb"), (r"\bm[aá]x(?:imo)?\.?(?=\s|\d|$)", "Max."), (r"\bm[ií]n(?:imo)?\.?(?=\s|\d|$)", "Min."),
    (r"\bningun[oa]\b", "None"), (r"\bunidades\b", "units"), (r"\bunidad\b", "unit"),
    (r"\bfrutos?\b|\bfrutas?\b", "fruit"), (r"\bdaños?\b", "damage"), (r"\bmoho\b", "mould"),
    (r"\bpudrici[oó]n\b", "decay"), (r"\bmordeduras?\s+de\s+insectos?\b", "insect bite"),
    (r"\bverdes?\b", "green"), (r"\bclaros?\b", "light"), (r"\boscuros?\b", "dark"),
    (r"\btallos?\b", "stem"), (r"\bhojas?\b", "leaves"), (r"\bcajas?\b", "case"), (r"\bbolsas?\b", "bag"),
]
ESPANOL = re.compile(r"\b(por|m[aá]ximo|m[ií]nimo|ningun[oa]|unidad(?:es)?|frutos?|frutas?|daños?|moho|"
                     r"pudrici[oó]n|verdes?|claros?|oscuros?|tallos?|hojas?|cajas?|bolsas?|seg[uú]n|hasta|menos)\b",
                     re.IGNORECASE)
COMILLAS = re.compile(r"´´|''|”|“|\"")
VALOR_SOLO = re.compile(r"^(?:max\.?\s*)?[<>≤≥]?\s*\d+(?:[.,]\d+)?\s*(?:%|un|units?|pcs?)?\.?$", re.IGNORECASE)
LARGO_MAX = 110


def _leer_ok():
    try:
        with open(F_OK, encoding="utf-8") as fh:
            return set(json.load(fh))
    except (OSError, ValueError):
        return set()


def _clave(codigo, parametro, limite):
    return f"{codigo}|{parametro}|{limite}"


def marcar_ok(items):
    """Recuerda que estos límites están bien tal como están (no se vuelven a mostrar)."""
    ok = _leer_ok()
    ok.update(_clave(h["codigo"], h["parametro"], h["limite"]) for h in items)
    os.makedirs(os.path.dirname(F_OK), exist_ok=True)
    with open(F_OK, "w", encoding="utf-8") as fh:
        json.dump(sorted(ok), fh, ensure_ascii=False, indent=0)


def _nombres_del_parametro(parametro):
    """'Overmature / crushed' -> ['overmature', 'crushed']."""
    return [x.strip().lower() for x in re.split(r"\s*/\s*|\s+and\s+|\s*,\s*", parametro or "") if x.strip()]


def analizar(parametro, limite, revisar="", es_mezcla=False):
    """Devuelve (sugerencia, [motivos]). Sugerencia '' = no hay arreglo automático, hay que escribirlo."""
    lim = (limite or "").strip()
    motivos, sug = [], lim
    if not lim:
        return "", []
    # 1. comillas raras de pulgadas: 1/16´´sq -> 1/16″ sq
    if COMILLAS.search(sug):
        sug = COMILLAS.sub("″", sug)
        sug = re.sub(r"″(?=[A-Za-z])", "″ ", sug)
        motivos.append("Comillas de pulgadas mal escritas")
    # 2. texto en español
    if ESPANOL.search(sug):
        antes = sug
        for rx, en in TRADUCCIONES:
            sug = re.sub(rx, en, sug, flags=re.IGNORECASE)
        sug = re.sub(r"\s+", " ", sug).strip()
        motivos.append("Texto en español" + ("" if not ESPANOL.search(sug) else " (traducir a mano lo que queda)"))
        if sug == antes:
            sug = ""
    # 3. varios valores sin decir a qué corresponde cada uno (fichas de una fruta)
    partes = [p.strip() for p in (sug or lim).split(";") if p.strip()]
    if not es_mezcla and len(partes) >= 2 and all(VALOR_SOLO.match(p) for p in partes):
        nombres = _nombres_del_parametro(parametro)
        if len(nombres) == len(partes):
            sug = "; ".join(f"{v} ({n})" for v, n in zip(partes, nombres))
            motivos.append("Varios valores sin etiqueta: se asignaron según el nombre del parámetro")
        else:
            sug = ""
            motivos.append("Varios valores sin etiqueta: escribe a qué corresponde cada uno")
    # 4. etiquetas puestas por la limpieza automática u otra marca de la columna Revisar del Excel
    rv = (revisar or "").lower()
    if "automátic" in rv:
        motivos.append("Etiquetas asignadas automáticamente: confirmar con la ficha")
    elif revisar and "largo" not in rv and not motivos:
        motivos.append(re.sub(r"^Revisar:\s*", "", revisar).capitalize())
    # 5. muy largo para la tabla del COA (en las mezclas se imprime el promedio, así que no importa)
    if not es_mezcla and len(sug or lim) > LARGO_MAX:
        motivos.append(f"Texto muy largo para el COA ({len(sug or lim)} caracteres)")
    return sug, motivos


def revisar_base(store):
    """Lista de hallazgos: {codigo, producto, parametro, limite, sugerencia, motivo, detalle}."""
    ok = _leer_ok()
    out = []
    for codigo, f in sorted(store.fichas.items()):
        editados = f.get("limites_editados", {}) or {}
        extra = {d.get("parametro"): d for d in f.get("defectos", [])}
        for d in S.defectos_para_coa(f):
            par = d["parametro"]
            lim = editados.get(par, d["limite"])
            if _clave(codigo, par, lim) in ok:
                continue
            mezcla = S.promedio_limite(lim)[1]
            sug, motivos = analizar(par, lim, (extra.get(par) or {}).get("revisar", ""), mezcla)
            if motivos:
                out.append({"codigo": codigo, "producto": f.get("producto", ""), "parametro": par, "limite": lim,
                            "sugerencia": sug, "motivo": "; ".join(motivos),
                            "detalle": (extra.get(par) or {}).get("detalle_ficha", "")})
    return out


def aplicar(store, cambios):
    """cambios: [(codigo, parametro, nuevo_limite)]. Escribe en la base (json + Excel). Devuelve aviso o ''."""
    for codigo, par, nuevo in cambios:
        f = store.fichas.get(codigo)
        if not f:
            continue
        filas = [d for d in f.get("defectos", []) if d.get("parametro") == par]
        if len(filas) == 1:
            filas[0]["limite"] = nuevo
            filas[0]["revisar"] = ""
            (f.get("limites_editados") or {}).pop(par, None)
        else:                                   # parámetro armado con varias filas (mezclas recién importadas)
            f.setdefault("limites_editados", {})[par] = nuevo
            for d in filas:
                d["revisar"] = ""
    return store.guardar_db() or ""


# ---------------------------------------------------------------- etiquetas desde el PDF de la ficha
_RUIDO = re.compile(r"\b(fruits?|berries|raspberries|blueberries|strawberries|blackberries|cherries|units?|pieces?|"
                    r"frutos?|frutas?|with|of|the|in|max\.?)\b", re.IGNORECASE)
_ARREGLOS = {"inmature": "immature", "inmaturity": "immaturity", "insectos": "insects", "insecto": "insect",
             "colour": "color", "verdes": "green", "claros": "light", "oscuros": "dark"}


def etiqueta_corta(nombre):
    """'Inmature fruits' -> 'immature'; 'Light or dark color fruits' -> 'light or dark color'."""
    t = re.split(r"\s*/\s*", nombre or "")[0]                       # parte en inglés de 'Inglés / Español'
    t = _RUIDO.sub(" ", t)
    t = re.sub(r"[^\w\s\-/<>.,%″]+", " ", t)
    t = re.sub(r"\s+", " ", t).strip(" .,-").lower()
    for a, b in _ARREGLOS.items():
        t = re.sub(rf"\b{a}\b", b, t)
    return t or (nombre or "").strip().lower()


def etiquetas_de_ficha(defectos_originales, parametro, valores):
    """Busca en los defectos leídos del PDF (una fila por valor, con su nombre original) las etiquetas
    de cada valor de 'parametro'. Devuelve el límite etiquetado o '' si no calzan."""
    filas = [d for d in defectos_originales if d.get("parametro") == parametro and (d.get("limite") or "").strip()]
    if len(filas) != len(valores):
        return ""
    norm = lambda v: re.sub(r"[^\d.,%]", "", v).replace(",", ".")
    if [norm(d["limite"]) for d in filas] != [norm(v) for v in valores]:
        return ""
    etiquetas = [etiqueta_corta(d.get("parametro_original") or d.get("detalle", "")) for d in filas]
    if len(set(etiquetas)) != len(etiquetas):
        return ""
    return "; ".join(f"{v} ({e})" for v, e in zip(valores, etiquetas))


def etiquetas_desde_pdf(store, codigo, parametro, limite):
    """Relee el PDF de la ficha (si está en la carpeta de fichas) para saber a qué corresponde cada valor."""
    f = store.fichas.get(codigo) or {}
    raiz = store.ajustes.get("carpeta_fichas") or S.AJUSTES_DEFAULT["carpeta_fichas"]
    ruta = os.path.join(raiz, f.get("archivo", "")) if f.get("archivo") else ""
    if not ruta or not os.path.exists(ruta):
        return ""
    try:
        from pathlib import Path
        import coa_fichas
        leida = coa_fichas.leer_ficha(Path(ruta), Path(raiz))
    except Exception:
        return ""
    valores = [p.strip() for p in limite.split(";") if p.strip()]
    return etiquetas_de_ficha((leida or {}).get("defectos", []), parametro, valores)
