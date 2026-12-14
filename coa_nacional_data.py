"""
COA Nacional — datos de despacho.

Lee la planilla de despachos (tabla con "Fecha de Pallet" y "Producto"), normaliza
fechas escritas de cualquier forma, calcula lote y caducidad, y asigna el número de
material de tu Maestro de Productos a cada nombre de producto.

Reglas verificadas contra el Registro (684/684 filas):
  lote      = último dígito del año + día del año (3 dígitos) + "1"   (18-11-2026 -> 63221)
  caducidad = fabricación + vida útil (24 o 36 meses)
"""

import calendar
import collections
import datetime as _dt
import re
import unicodedata
from difflib import SequenceMatcher

# ============================================================
# FECHAS
# ============================================================

_MESES = {"ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6, "jul": 7, "ago": 8,
          "sep": 9, "set": 9, "oct": 10, "nov": 11, "dic": 12,
          "jan": 1, "apr": 4, "aug": 8, "dec": 12}


def _a_date(v):
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    return None


def normalizar_fecha(valor, referencia=None):
    """
    Convierte una fecha escrita de cualquier forma en `date` (o None si no se puede):
      - fecha de Excel, número de serie de Excel (45900)
      - texto: 18-11-2026, 18/11/26, 18.11.2026, 2026-11-18, 18-nov-2026, 18 nov 26
      - sin año (18-11 o 18/11): se usa el año de `referencia` (fecha de carga) y, si
        quedara posterior a ella, el año anterior.
    """
    d = _a_date(valor)
    if d:
        return d
    if valor is None:
        return None
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        if 20000 < valor < 80000:   # número de serie de Excel
            return (_dt.datetime(1899, 12, 30) + _dt.timedelta(days=int(valor))).date()
        return None
    txt = str(valor).strip().lower().replace("\xa0", " ")
    if not txt:
        return None
    txt = re.sub(r"\s+", " ", txt)
    # mes escrito con letras
    m = re.match(r"^(\d{1,2})[\s\-/.]+([a-záéíóú]{3,})\.?[\s\-/.]*(\d{2,4})?$", txt)
    if m:
        mes = _MESES.get(unicodedata.normalize("NFKD", m.group(2))[:3])
        if not mes:
            return None
        return _armar(int(m.group(1)), mes, m.group(3), referencia)
    m = re.match(r"^(\d{4})[\-/.](\d{1,2})[\-/.](\d{1,2})", txt)            # 2026-11-18
    if m:
        return _armar(int(m.group(3)), int(m.group(2)), m.group(1), referencia)
    m = re.match(r"^(\d{1,2})[\s\-/.]+(\d{1,2})(?:[\s\-/.]+(\d{2,4}))?$", txt)  # 18-11-2026 / 18-11
    if m:
        return _armar(int(m.group(1)), int(m.group(2)), m.group(3), referencia)
    return None


def _armar(dia, mes, anio_txt, referencia):
    ref = _a_date(referencia)
    try:
        if anio_txt:
            anio = int(anio_txt)
            if anio < 100:
                anio += 2000
            return _dt.date(anio, mes, dia)
        if not ref:
            return None
        d = _dt.date(ref.year, mes, dia)
        return d if d <= ref else _dt.date(ref.year - 1, mes, dia)
    except ValueError:
        return None


def lote_desde_fecha(fecha, sufijo="1"):
    """18-11-2026 -> '63221' (último dígito del año + día del año + sufijo)."""
    return f"{fecha.year % 10}{fecha.timetuple().tm_yday:03d}{sufijo}"


def sumar_meses(fecha, meses):
    """Suma meses manteniendo el día (29-02 + 24 meses -> 28-02 si no es bisiesto)."""
    total = fecha.month - 1 + int(meses)
    anio, mes = fecha.year + total // 12, total % 12 + 1
    return _dt.date(anio, mes, min(fecha.day, calendar.monthrange(anio, mes)[1]))


def fmt_fecha(d):
    return d.strftime("%d-%m-%Y") if d else ""


# ============================================================
# LECTURA DE LA PLANILLA DE DESPACHOS
# ============================================================

def _norm_header(h):
    h = unicodedata.normalize("NFKD", str(h or ""))
    return "".join(c for c in h if not unicodedata.combining(c)).strip().lower()


def _tablas(wb):
    for ws in wb.worksheets:
        for name in ws.tables:
            tbl = ws.tables[name]
            ref = tbl.ref if hasattr(tbl, "ref") else tbl
            yield ws, name, ref


def _filas_tabla(ws, ref):
    rows = [[c.value for c in r] for r in ws[ref]]
    if not rows:
        return [], []
    return [_norm_header(h) for h in rows[0]], rows[1:]


def leer_despachos(path):
    """
    Devuelve (despachos, vida_util_por_material).
    despachos: lista de dicts {fila, desde, fecha_carga, pallet, fecha_pallet, fecha_original,
    producto, cajas, problema}. Busca la tabla que tenga 'Fecha de Pallet' y 'Producto'.
    """
    import openpyxl
    import warnings

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(path, data_only=True)

    despachos, vida_util = [], {}
    for ws, name, ref in _tablas(wb):
        headers, rows = _filas_tabla(ws, ref)
        if "fecha de pallet" in headers and "producto" in headers:
            ix = {h: i for i, h in enumerate(headers)}
            fila0 = int(re.match(r"[A-Z]+(\d+)", ref.split(":")[0]).group(1)) + 1
            for n, r in enumerate(rows):
                producto = str(r[ix["producto"]] or "").replace("\xa0", " ").strip()
                if not producto or producto.lower() == "total":
                    continue
                carga = normalizar_fecha(r[ix["fecha de carga"]]) if "fecha de carga" in ix else None
                original = r[ix["fecha de pallet"]]
                fecha = normalizar_fecha(original, referencia=carga)
                problema = ""
                if fecha is None:
                    problema = "sin fecha" if original in (None, "") else f"fecha ilegible: {original!r}"
                elif carga and fecha > carga:
                    problema = f"fecha de pallet posterior a la carga ({fmt_fecha(carga)})"
                elif carga and (carga - fecha).days > 400:
                    problema = f"más de 400 días antes de la carga ({fmt_fecha(carga)})"
                despachos.append({
                    "fila": fila0 + n, "hoja": ws.title,
                    "desde": str(r[ix.get("desde", 0)] or "").strip() if "desde" in ix else "",
                    "fecha_carga": carga,
                    "pallet": r[ix["n° de pallet"]] if "n° de pallet" in ix else None,
                    "fecha_pallet": fecha, "fecha_original": original,
                    "producto": producto,
                    "cajas": r[ix["cantidad de cajas"]] if "cantidad de cajas" in ix else None,
                    "problema": problema,
                })
        elif "material" in headers and "vida util" in headers:
            ix = {h: i for i, h in enumerate(headers)}
            for r in rows:
                mat, vu = r[ix["material"]], r[ix["vida util"]]
                if mat and isinstance(vu, (int, float)):
                    vida_util[str(int(mat)) if isinstance(mat, (int, float)) else str(mat).strip()] = int(vu)
    wb.close()
    return despachos, vida_util


# ============================================================
# NOMBRES DE PRODUCTO -> MATERIAL
# ============================================================

def clave_nombre(texto):
    """Forma canónica de un nombre: 'ARANDANO IQF BOU 10X1 KG.' == 'ARANDANOS IQF BOU 10X1KG'."""
    t = unicodedata.normalize("NFKD", str(texto or "").upper().replace("\xa0", " "))
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r"(\d)\s*X\s*(\d)", r"\1X\2", t)
    t = re.sub(r"(\d)\s+(KG|GRS?|G|OZ)\b", r"\1\2", t)
    t = re.sub(r"(\d)GRS?\b", r"\1G", t)
    t = re.sub(r"\bGRS?\b", "G", t)
    t = re.sub(r"(\d),(\d)", r"\1.\2", t)
    t = re.sub(r"[^A-Z0-9/. ]", " ", t)
    t = re.sub(r"(?<!\d)\.|\.(?!\d)", " ", t)
    toks = []
    for w in t.split():
        if w in ("FRUTA", "CONG", "MAQUILA"):
            continue
        if len(w) > 4 and w.endswith("S") and not w.endswith("SS"):
            w = w[:-1]
        toks.append(w)
    return " ".join(toks)


def similitud(a, b):
    A, B = set(clave_nombre(a).split()), set(clave_nombre(b).split())
    if not A or not B:
        return 0.0
    jac = len(A & B) / len(A | B)
    seq = SequenceMatcher(None, " ".join(sorted(A)), " ".join(sorted(B))).ratio()
    return 0.6 * jac + 0.4 * seq


class Mapeador:
    """
    Asigna material a cada nombre de la planilla de despachos:
      1. lo que ya confirmaste (aprendidos) o marcaste como 'No lleva COA' (ignorados);
      2. si no, sugiere por similitud con el Maestro — nunca asigna solo un caso dudoso.
    """

    def __init__(self, maestro, aprendidos=None, ignorados=None):
        self.maestro = [(str(m["material"]), m["nombre"]) for m in maestro if m.get("material")]
        self.aprendidos = dict(aprendidos or {})        # clave_nombre -> material
        self.ignorados = set(ignorados or [])            # clave_nombre

    def resolver(self, nombre):
        """('material', mat) | ('ignorar', None) | ('confirmar', [(score, mat, nombre), ...])."""
        k = clave_nombre(nombre)
        if k in self.ignorados:
            return "ignorar", None
        if k in self.aprendidos:
            return "material", self.aprendidos[k]
        ranked = sorted(((similitud(nombre, n), m, n) for m, n in self.maestro), reverse=True)
        return "confirmar", ranked[:5]

    def aprender(self, nombre, material):
        self.aprendidos[clave_nombre(nombre)] = str(material)
        self.ignorados.discard(clave_nombre(nombre))

    def ignorar(self, nombre):
        self.ignorados.add(clave_nombre(nombre))
        self.aprendidos.pop(clave_nombre(nombre), None)


def aprender_de_registro(despachos, registro, minimo=2, proporcion=0.8, desde=None):
    """
    Deduce nombre -> material a partir de lo que ya registraste: para cada pallet, el
    lote calculado se busca en el Registro y se toma el material de nombre más parecido.
    Solo devuelve asociaciones consistentes (>= `minimo` veces y >= `proporcion`).
    """
    por_lote = collections.defaultdict(set)
    for r in registro:
        if r.get("material") and r.get("lote"):
            por_lote[str(r["lote"]).strip()].add((str(r["material"]), r.get("nombre", "")))
    votos = collections.defaultdict(collections.Counter)
    for d in despachos:
        if not d["fecha_pallet"] or (desde and d["fecha_pallet"] < desde):
            continue
        cands = por_lote.get(lote_desde_fecha(d["fecha_pallet"]))
        if not cands:
            continue
        mejor = max(cands, key=lambda c: similitud(d["producto"], c[1]))
        if similitud(d["producto"], mejor[1]) >= 0.45:
            votos[clave_nombre(d["producto"])][mejor[0]] += 1
    out = {}
    for k, cnt in votos.items():
        mat, n = cnt.most_common(1)[0]
        if n >= minimo and n / sum(cnt.values()) >= proporcion:
            out[k] = mat
    return out


# ============================================================
# FILAS NUEVAS PARA EL REGISTRO
# ============================================================

def calcular_nuevos(despachos, mapeador, registro, maestro, vida_util_pl=None, sufijo="1", desde=None):
    """
    Devuelve (nuevos, por_confirmar, problemas):
      nuevos       lista de {material, nombre, lote, fabricacion, caducidad, pallets}
                   única por material+lote y que aún no está en el Registro
      por_confirmar {nombre_planilla: [candidatos]} nombres sin material asignado
      problemas     despachos con fecha faltante o dudosa (no se agregan)
    `desde`: solo considera pallets fabricados desde esa fecha (evita lotes antiguos nunca registrados).
    """
    maestro_ix = {str(m["material"]): m for m in maestro}
    existentes = {(str(r.get("material")), str(r.get("lote"))) for r in registro}
    vida_util_pl = vida_util_pl or {}
    nuevos, por_confirmar, problemas = {}, {}, []
    for d in despachos:
        if desde and d["fecha_pallet"] and d["fecha_pallet"] < desde:
            continue
        if desde and not d["fecha_pallet"] and d["fecha_carga"] and d["fecha_carga"] < desde:
            continue
        accion, dato = mapeador.resolver(d["producto"])
        if accion == "ignorar":
            continue
        if accion == "confirmar":
            por_confirmar.setdefault(d["producto"], dato)
            continue
        if d["problema"] or not d["fecha_pallet"]:
            problemas.append(d)
            continue
        material = dato
        lote = lote_desde_fecha(d["fecha_pallet"], sufijo)
        key = (material, lote)
        if key in existentes:
            continue
        if key in nuevos:
            nuevos[key]["pallets"] += 1
            continue
        prod = maestro_ix.get(material, {})
        meses = prod.get("vida_util") or vida_util_pl.get(material) or (36 if "36M" in prod.get("nombre", "") else 24)
        nuevos[key] = {
            "material": material, "nombre": prod.get("nombre", d["producto"]), "lote": lote,
            "fabricacion": fmt_fecha(d["fecha_pallet"]),
            "caducidad": fmt_fecha(sumar_meses(d["fecha_pallet"], int(meses))),
            "pallets": 1,
        }
    lista = sorted(nuevos.values(), key=lambda x: (x["fabricacion"][6:], x["fabricacion"][3:5], x["fabricacion"][:2], x["nombre"]))
    return lista, por_confirmar, problemas


def formato_desde_nombre(nombre):
    """'MANGO CUBO 10MM IQF VALLE FRIO 1X10KG' -> '1 x 10 kg'; '... 6X333 GRS.' -> '6 x 333 g'."""
    m = re.search(r"(\d+)\s*X\s*(\d+(?:[.,]\d+)?)\s*(KG|GRS?|G|OZ)\b", str(nombre).upper())
    if not m:
        return ""
    unidad = {"KG": "kg", "OZ": "oz"}.get(m.group(3), "g")
    return f"{m.group(1)} x {m.group(2).replace('.', ',')} {unidad}"
