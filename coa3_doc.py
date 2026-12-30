"""COA nuevo — arma el documento desde cero (sin plantillas) en PDF y Word.

Diseño "Opción C": lotes como filas y parámetros como columnas, así la tabla de
microbiología crece solo hacia abajo y pasa a otras hojas sin romper la estructura.
Cada hoja repite encabezado compacto, títulos de columnas y fila de especificación.
"""
from __future__ import annotations

import os
import re
from datetime import datetime, timedelta

T_ENC = 7.5     # encabezados de tabla (lotes, calidad, micro)
T_CUERPO = 8    # celdas de tabla y fila de especificación
AZUL = "16324F"
CLARO = "EEF3F8"
GRIS = "5B6775"
LINEA = "D5DCE4"


# =====================================================================
# MODELO
# =====================================================================

def _fecha(txt):
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y", "%d-%m-%y"):
        try:
            return datetime.strptime(txt.strip(), fmt)
        except (ValueError, AttributeError):
            pass
    return None


def sumar_meses(fecha, meses):
    """07-02-2026 + 24 meses -> 07-02-2028 (mismo día; si no existe, último día del mes)."""
    import calendar
    if not fecha:
        return None
    m = fecha.month - 1 + int(meses)
    anio, mes = fecha.year + m // 12, m % 12 + 1
    dia = min(fecha.day, calendar.monthrange(anio, mes)[1])
    return fecha.replace(year=anio, month=mes, day=dia)


def _fmt_fecha(d):
    return d.strftime("%d-%m-%Y") if d else ""


def _miles(n):
    try:
        v = float(n)
    except (TypeError, ValueError):
        return str(n or "")
    s = f"{v:,.2f}" if v % 1 else f"{int(v):,}"
    return s


def vencimientos_pl(pdf_path):
    """{lote: fecha de vencimiento} leída del PL (columna Expiration Date)."""
    import pdfplumber
    out = {}
    try:
        with pdfplumber.open(pdf_path) as pdf:
            from coa_pdf import FILA_LOTE, _texto_por_posicion, base_lote
            texto = "\n".join(_texto_por_posicion(p) for p in pdf.pages)
        for m in FILA_LOTE.finditer(texto):
            if m["venc"]:
                out[base_lote(m["lote"].replace(" ", ""))] = m["venc"]
    except Exception:
        pass
    return out


def agrupar_lotes(filas_pl, producto, vencimientos=None, vida_util_meses=24):
    """Lotes de un producto (sumando sub-lotes 12345-1, 12345-2) ordenados por producción."""
    from coa_pdf import base_lote
    vencimientos = vencimientos or {}
    agg = {}
    for f in filas_pl:
        if f.get("producto") != producto:
            continue
        base = base_lote(f["lote"])
        try:
            q = float(f.get("cantidad") or 0)
        except ValueError:
            q = 0
        try:
            neto = float(f.get("peso_neto_total") or 0)
            bruto = float(f.get("peso_bruto_total") or 0)
        except ValueError:
            neto = bruto = 0
        if base not in agg:
            prod = _fecha(f.get("fecha_produccion", ""))
            venc = _fecha(vencimientos.get(base, "")) or sumar_meses(prod, vida_util_meses)
            agg[base] = {"lote": base, "cajas": 0, "neto": 0, "bruto": 0,
                         "produccion": prod, "vencimiento": venc,
                         "peso_unidad": f.get("peso_x_unidad", "")}
        agg[base]["cajas"] += q
        agg[base]["neto"] += neto
        agg[base]["bruto"] += bruto
    return sorted(agg.values(), key=lambda x: (x["produccion"] or datetime.max, x["lote"]))


def corto_spec(spec):
    """'<50.000 cfu/g' -> '<50,000' ; 'Negative in 25g' -> 'Neg./25 g' (para la fila de specs)."""
    s = re.sub(r"\s+", " ", spec or "").strip()
    if not s:
        return "—"
    if re.search(r"combined", s, re.I):
        mm = re.search(r"([<≤]\s*[\d.,]+)\s*(cfu|ufc)?", s.split("combined")[0][::-1][::-1], re.I)
        todos = re.findall(r"[<≤]\s*[\d.,]+", s)
        if todos:
            s = todos[-1].replace(" ", "") + " (Y+M)"
    s = re.sub(r"\s*(cfu|ufc)\s*/\s*g\b", "", s, flags=re.I)
    s = re.sub(r"(?<=\d)\.(?=\d{3}\b)", ",", s)
    s = re.sub(r"\b(negative|absence|none detected|not detected|nd)\b\s*(in|/)?\s*(\d+)\s*g\b",
               lambda m: f"Neg./{m.group(3)} g", s, flags=re.I)
    s = re.sub(r"^(negative|absence|none detected)$", "Negative", s, flags=re.I)
    s = s.replace("<=", "≤").replace(">=", "≥")
    s = re.sub(r"\s*/\s*Negativo", "", s, flags=re.I)
    return s.strip()


def construir_modelo(*, store, info, producto, lotes, ficha, formato_nombre, formato,
                     micro_resultados, calidad, brix, ph, coa_no, fecha_emision=None, extras=None,
                     nota_mix=False):
    """Junta todo lo necesario para dibujar el COA de un producto."""
    import coa3_specs as S
    from coa3_specs import clave_std_param
    cliente = info.get("cliente", "")
    tipo = formato.get("tipo", "simple")
    plan = store.reglas.get("planes_muestreo", {}).get(formato_nombre, {})
    columnas = []
    for p in formato.get("parametros", []):
        clave = clave_std_param(p)
        spec, origen = store.spec_micro(cliente, ficha, clave)
        if not spec:                       # la ficha no lo trae: la del formato, o la de la regla de ese parámetro
            # (la regla solo vale para su cliente: no se le pone la spec de VLM a otro)
            regla = next((x.get("spec", "") for x in store.parametros_extra(cliente, producto)
                          if x.get("clave") == p["clave"]), "")
            spec = p.get("spec") or regla
            origen = "Formato " + formato_nombre if spec else ""
        col = {"clave": p["clave"], "nombre": p["nombre"], "clave_std": clave,
               "spec": spec, "origen": origen,
               "n_series": bool(p.get("n_series")) and tipo == "n_series"}
        if tipo == "n_series" and p["clave"] in plan:
            col.update(plan[p["clave"]])
        columnas.append(col)
    micro_resultados = {k: dict(v) for k, v in (micro_resultados or {}).items()}
    for extra in store.parametros_extra(cliente, producto):
        if any(c["clave"] == extra["clave"] or c["clave_std"] == extra.get("clave_std") for c in columnas):
            continue
        spec, origen = store.spec_micro(cliente, ficha, extra.get("clave_std", ""))
        columnas.append({"clave": extra["clave"], "nombre": extra["nombre"], "clave_std": extra.get("clave_std", ""),
                         "spec": spec or extra.get("spec", ""), "origen": origen or "Regla: parámetros extra",
                         "n_series": False})
        for l in lotes:
            r = micro_resultados.setdefault(l["lote"], {})
            if not str(r.get(extra["clave"], "")).strip():
                r[extra["clave"]] = extra.get("resultado", "")
    fecha_emision = fecha_emision or datetime.now()
    prods = [l["produccion"] for l in lotes if l["produccion"]]
    vencs = [l["vencimiento"] for l in lotes if l["vencimiento"]]
    cajas = sum(l["cajas"] for l in lotes)
    neto = sum(l["neto"] for l in lotes)
    bruto = sum(l["bruto"] for l in lotes)
    return {
        "coa_no": coa_no, "fecha_emision": fecha_emision,
        "cliente": cliente, "producto": producto,
        "embarque": info.get("embarque", ""), "po": info.get("po", ""),
        "contenedor": info.get("contenedor", ""), "sello": info.get("sello", ""),
        "recorder": info.get("recorder", ""), "carga": info.get("load_type", ""),
        "ficha": ficha["codigo"] if ficha else "", "ficha_rev": (ficha or {}).get("revision", ""),
        "lotes": lotes, "cajas": cajas, "neto": neto, "bruto": bruto,
        "peso_unidad": lotes[0].get("peso_unidad", "") if lotes else "",
        "rango_prod": (min(prods), max(prods)) if prods else None,
        "rango_venc": (min(vencs), max(vencs)) if vencs else None,
        "calidad": calidad, "brix": brix, "ph": ph,
        "organoleptico": store.reglas.get("organoleptico", []),
        "pesticidas": store.texto_pesticidas(cliente, ficha, producto),
        "micro_tipo": tipo, "micro_cols": columnas, "micro_res": micro_resultados or {},
        "firmante": store.ajustes.get("firmante", ""), "cargo": store.ajustes.get("cargo", ""),
        "firma_img": S.ruta_img(store.ajustes.get("firma_img", "")), "logo_img": store.logo_para(cliente),
        "empresa": store.ajustes.get("empresa", ""), "direccion": store.ajustes.get("direccion", ""),
        "extras": [(e, v) for e, v in (extras or []) if str(e).strip() and str(v).strip()],
        "color1": (store.ajustes.get("color_principal") or AZUL).lstrip("#").upper(),
        "color2": (store.ajustes.get("color_suave") or CLARO).lstrip("#").upper(),
        "nota_mix": nota_mix,
        "mostrar_rangos": bool(store.ajustes.get("mostrar_rangos_fechas", False)),
        "control": {k: store.ajustes.get(f"doc_{k}", "") for k in ("codigo", "version", "revision", "vigencia")},
    }


def _rango(r):
    if not r:
        return ""
    a, b = r
    return _fmt_fecha(a) if a == b else f"{_fmt_fecha(a)} – {_fmt_fecha(b)}"


def texto_control(m):
    """Código / versión / revisión / vigencia del formato (control documental). Vacío = no se imprime."""
    c = m.get("control") or {}
    partes = [("Doc. code", c.get("codigo")), ("Version", c.get("version")), ("Rev.", c.get("revision")),
              ("Date", c.get("vigencia"))]
    return " · ".join(f"{e}: {v}" for e, v in partes if str(v or "").strip())


def datos_banda(m):
    """Pares (etiqueta, valor) de la banda de producto. Los campos vacíos no se imprimen."""
    unidad = m["peso_unidad"]
    pares = [
        ("Customer", m["cliente"]),
        ("Container", m["contenedor"]),
        ("Seal", m["sello"]),
        ("Temp. recorder", m["recorder"]),
        ("Load", m["carga"]),
        ("Net weight / case", f"{unidad} kg" if unidad else ""),
        ("Net / gross weight" if m["bruto"] else "Net weight",
         (f"{_miles(m['neto'])} / {_miles(m['bruto'])} kg" if m["bruto"] else f"{_miles(m['neto'])} kg")
         if m["neto"] else ""),
    ]
    if m.get("mostrar_rangos"):   # por defecto no: las fechas ya están en el detalle de lotes
        pares += [("Production", _rango(m["rango_prod"])), ("Best before", _rango(m["rango_venc"]))]
    pares += [(e, v) for e, v in m.get("extras", [])]
    return [(e, str(v)) for e, v in pares if str(v or "").strip() and str(e or "").strip()]


def tabla_lotes(m):
    """Encabezado y filas del detalle de lotes (con fila de total)."""
    hay_neto = any(l.get("neto") for l in m["lotes"])
    hay_venc = any(l.get("vencimiento") for l in m["lotes"])
    enc = ["Lot", "Production date"] + (["Best before"] if hay_venc else []) + ["Cases"] + \
          (["Net weight (kg)"] if hay_neto else [])
    filas = []
    for l in m["lotes"]:
        f = [l["lote"], _fmt_fecha(l["produccion"])] + ([_fmt_fecha(l["vencimiento"])] if hay_venc else [])
        f += [_miles(l["cajas"])] + ([_miles(l["neto"])] if hay_neto else [])
        filas.append(f)
    total = ["Total", ""] + ([""] if hay_venc else []) + [_miles(m["cajas"])] + ([_miles(m["neto"])] if hay_neto else [])
    return enc, filas, total


def filas_calidad(m):
    filas = []
    if m["brix"].get("resultado") or m["brix"].get("limite"):
        filas.append(("°Brix", m["brix"].get("limite", ""), fmt_resultado("brix", m["brix"].get("resultado", ""))))
    if m["ph"].get("resultado") or m["ph"].get("limite"):
        filas.append(("pH", m["ph"].get("limite", ""), m["ph"].get("resultado", "")))
    for c in m["calidad"]:
        if str(c.get("resultado", "")).strip():
            filas.append((c["parametro"], c.get("limite", ""), fmt_resultado(c["parametro"], c["resultado"], c.get("limite", ""))))
    return filas


def es_porcentaje(limite):
    """Un parámetro se mide en % si su límite lo dice."""
    return "%" in str(limite or "")


def fmt_resultado(parametro, res, limite=""):
    """Normaliza un resultado de calidad: '0.00 %' -> '0%', '1,30%' -> '1.3%', '12º' (Brix) -> '12'.
    Si el límite está en % y el resultado es solo un número, le agrega el %."""
    t = str(res or "").strip()
    if not t:
        return t
    if es_porcentaje(limite) and re.fullmatch(r"[<>≤≥]?\s*\d+(?:[.,]\d+)?", t):
        t += "%"
    if "brix" in str(parametro).lower():
        t = re.sub(r"\s*[º°˚]\s*$", "", t)
    mm = re.fullmatch(r"([<>≤≥]?)\s*(\d+(?:[.,]\d+)?)\s*%", t)
    if mm:
        num = mm.group(2).replace(",", ".")
        if "." in num:
            num = num.rstrip("0").rstrip(".")
        t = f"{mm.group(1)}{num}%"
    return t


def notas_coa(m):
    """Nota al pie: solo explica las abreviaturas que aparecen en la tabla de micro."""
    enc, specs, filas, _ = tabla_micro(m)
    celdas = " | ".join(str(x) for fila in specs + filas for x in fila)
    abrev = []
    if re.search(r"\bNeg\.", celdas):
        abrev.append("Neg. = negative")
    if re.search(r"\bND\b", celdas):
        abrev.append("ND = not detected")
    if "Y+M" in celdas:
        abrev.append("Y+M = combined yeast and mould")
    n_lotes = len(m["lotes"])
    partes = ["; ".join(abrev) + "." if abrev else ""]
    partes.append((f"Covers all {n_lotes} lots ({_miles(m['cajas'])} cases)" if n_lotes != 1 else
                   f"Covers lot {m['lotes'][0]['lote'] if m['lotes'] else ''} ({_miles(m['cajas'])} cases)")
                  + (f" of shipment {m['embarque']}." if m["embarque"] else "."))
    if m["micro_tipo"] == "n_series":
        partes.append("m = acceptable level; M = rejection level; c = max. samples between m and M.")
    if m.get("reemplaza"):
        partes.append(f"This certificate supersedes {m['reemplaza']}.")
    if m.get("nota_mix"):
        partes.append("Defect limits for blends are the average of the ingredient limits.")
    return " ".join(x for x in partes if x)


CORTOS = {
    "tpc": "TPC", "coliforms": "Coliforms", "ecoli": "E. coli", "saureus": "S. aureus",
    "yeast": "Yeast", "mold": "Mould", "yeast_mold": "Yeast & mould", "salmonella": "Salmonella",
    "listeria": "Listeria spp.", "listeria_mono": "L. mono", "hepa": "Hepatitis A", "noro": "Norovirus",
    "noro_gi": "Norovirus GI", "noro_gii": "Norovirus GII", "stec": "STEC", "ecoli_o157": "E. coli O157",
}


def encabezado_col(c):
    if c.get("titulo"):
        return c["titulo"]
    nombre = c["nombre"]
    if "coagulase" in nombre.lower():
        return "Coag.+ staph."
    k = c.get("clave_std", "")
    if k == "listeria" and re.search(r"125|monocyt", c.get("spec", "") + c.get("origen", ""), re.I):
        return "L. mono"
    return CORTOS.get(k, nombre)


def tabla_micro(m):
    """Devuelve (encabezado, fila_spec, filas, bloques) listos para dibujar.

    bloques: lista de (fila_inicio, fila_fin) que no deben separarse entre páginas.
    """
    cols = m["micro_cols"]
    res = m["micro_res"]
    if m["micro_tipo"] == "n_series":
        enc = ["Lot", "n"] + [encabezado_col(c) for c in cols]
        spec = ["m / M", "c"] + [
            (f"{c.get('m', '')} / {c.get('M', '')}".strip(" /") or corto_spec(c["spec"])) for c in cols]
        spec_c = ["", ""] + [str(c.get("c", "")) for c in cols]
        filas, bloques = [], []
        for l in m["lotes"]:
            r = res.get(l["lote"], {})
            ini = len(filas)
            for n in range(1, 6):
                fila = [f"{l['lote']}\n{_fmt_fecha(l['produccion'])}" if n == 1 else "", f"n{n}"]
                for c in cols:
                    if c["n_series"]:
                        fila.append(r.get(f"{c['clave']}_n{n}", ""))
                    else:
                        fila.append(r.get(c["clave"], "") if n == 1 else "")
                filas.append(fila)
            bloques.append((ini, len(filas) - 1))
        return enc, [spec, spec_c], filas, bloques
    enc = ["Lot"] + [encabezado_col(c) for c in cols]
    spec = ["Spec."] + [corto_spec(c["spec"]) for c in cols]
    filas = []
    for l in m["lotes"]:
        r = res.get(l["lote"], {})
        fila = [l["lote"]] + [r.get(c["clave"], "") for c in cols]
        filas.append(fila)
    return enc, [spec], filas, [(i, i) for i in range(len(filas))]


# =====================================================================
# PDF (reportlab)
# =====================================================================

_FUENTE = None


def _registrar_fuentes():
    global _FUENTE
    if _FUENTE:
        return _FUENTE
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    candidatos = [
        (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
        (r"C:\Windows\Fonts\calibri.ttf", r"C:\Windows\Fonts\calibrib.ttf"),
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ]
    for normal, negrita in candidatos:
        if os.path.exists(normal) and os.path.exists(negrita):
            pdfmetrics.registerFont(TTFont("COA", normal))
            pdfmetrics.registerFont(TTFont("COA-B", negrita))
            from reportlab.lib.fonts import addMapping
            addMapping("COA", 0, 0, "COA")
            addMapping("COA", 1, 0, "COA-B")
            addMapping("COA", 0, 1, "COA")
            addMapping("COA", 1, 1, "COA-B")
            _FUENTE = ("COA", "COA-B")
            return _FUENTE
    _FUENTE = ("Helvetica", "Helvetica-Bold")
    return _FUENTE


def _txt_seguro(s):
    s = "" if s is None else str(s)
    if _FUENTE and _FUENTE[0] == "Helvetica":
        s = s.replace("≤", "<=").replace("≥", ">=").replace("–", "-").replace("°", " deg")
    return s


def _armar_pdf(m, ruta, compacto=False):
    k = 0.5 if compacto else 1.0
    total_paginas = [0]
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import (BaseDocTemplate, Frame, Image, KeepTogether, LongTable, NextPageTemplate,
                                    PageTemplate, Paragraph, Spacer, Table, TableStyle)
    from reportlab.pdfgen import canvas as rl_canvas

    F, FB = _registrar_fuentes()
    C1, C2 = m.get("color1") or AZUL, m.get("color2") or CLARO
    azul = colors.HexColor("#" + C1)
    claro = colors.HexColor("#" + C2)
    gris = colors.HexColor("#" + GRIS)
    linea = colors.HexColor("#" + LINEA)
    W, H = letter
    M = 0.55 * inch
    ancho = W - 2 * M

    def st(size=8.5, bold=False, color=colors.black, align=TA_LEFT, leading=None):
        return ParagraphStyle("s", fontName=FB if bold else F, fontSize=size, textColor=color,
                              alignment=align, leading=leading or size * 1.25)

    def P(t, raw=False, **kw):
        if raw:
            return Paragraph(_txt_seguro(t).replace("\n", "<br/>"), st(**kw))
        t = _txt_seguro(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br/>")
        return Paragraph(t, st(**kw))

    ref = " · ".join(x for x in (m["embarque"], f"PO {m['po']}" if m["po"] else "") if x)

    class NumCanvas(rl_canvas.Canvas):
        def __init__(self, *a, **k):
            super().__init__(*a, **k)
            self._paginas = []

        def showPage(self):
            self._paginas.append(dict(self.__dict__))
            self._startPage()

        def save(self):
            total = len(self._paginas)
            total_paginas[0] = total
            for i, estado in enumerate(self._paginas, 1):
                self.__dict__.update(estado)
                self._pie(i, total)
                super().showPage()
            super().save()

        def _pie(self, n, total):
            self.setStrokeColor(linea)
            self.line(M, 0.62 * inch, W - M, 0.62 * inch)
            self.setFont(F, 7.5)
            self.setFillColor(gris)
            izq = "Continues on next page" if n < total else "End of certificate"
            control = texto_control(m)
            if control:
                self.drawString(M, 0.45 * inch, _txt_seguro(control))
                self.drawCentredString(W / 2, 0.30 * inch, _txt_seguro(izq))
            else:
                self.drawString(M, 0.45 * inch, _txt_seguro(izq))
            self.drawRightString(W - M, 0.45 * inch, _txt_seguro(f"{ref + ' · ' if ref else ''}Page {n} of {total}"))
            if n > 1:
                # encabezado compacto de continuación
                self.setFont(F, 8)
                self.setFillColor(gris)
                self.drawString(M, H - 0.62 * inch, "Certificate of Analysis · continued")
                self.setFont(FB, 11)
                self.setFillColor(colors.black)
                self.drawString(M, H - 0.82 * inch, _txt_seguro(m["producto"])[:70])
                self.setFont(FB, 11)
                self.setFillColor(azul)
                self.drawRightString(W - M, H - 0.64 * inch, _txt_seguro(ref))
                self.setFont(F, 8)
                self.setFillColor(gris)
                self.drawRightString(W - M, H - 0.82 * inch, _txt_seguro(f"No. {m['coa_no']} · Page {n} of {total}"))
                self.setStrokeColor(colors.black)
                self.line(M, H - 0.92 * inch, W - M, H - 0.92 * inch)

    doc = BaseDocTemplate(ruta, pagesize=letter, leftMargin=M, rightMargin=M, topMargin=M, bottomMargin=0.8 * inch,
                          title=f"Certificate of Analysis {m['coa_no']}", author=m["empresa"])
    f1 = Frame(M, 0.8 * inch, ancho, H - M - 0.8 * inch, id="f1", leftPadding=0, rightPadding=0, topPadding=0)
    f2 = Frame(M, 0.8 * inch, ancho, H - 1.05 * inch - 0.8 * inch, id="f2", leftPadding=0, rightPadding=0,
               topPadding=0)
    doc.addPageTemplates([PageTemplate(id="primera", frames=[f1]), PageTemplate(id="resto", frames=[f2])])

    h = [NextPageTemplate("resto")]

    # ---------- encabezado
    logo = ""
    if m["logo_img"] and os.path.exists(m["logo_img"]):
        logo = _imagen_rl(Image, m["logo_img"], 1.9 * inch, 0.62 * inch)
    titulo = [P("Certificate of Analysis", size=17, bold=True, align=TA_RIGHT, leading=21),
              P(f"No. {m['coa_no']} · Issued {_fmt_fecha(m['fecha_emision'])}"
                + (f" · Supersedes {m['reemplaza']}" if m.get("reemplaza") else ""), size=8, color=gris, align=TA_RIGHT)]
    t = Table([[logo, titulo]], colWidths=[ancho * 0.45, ancho * 0.55])
    t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                           ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))
    h += [t, Spacer(1, 10 * k)]

    # ---------- tiles: embarque, PO, lotes (los vacíos no se muestran)
    def tile(etq, val, oscuro=True, extra=""):
        c = colors.white if oscuro else colors.black
        return [P(etq, size=7.5, color=colors.HexColor("#DDE4EC") if oscuro else gris),
                P(_esc(val) + (f"<font size=9> {_esc(extra)}</font>" if extra else ""), raw=True, size=17, bold=True,
                  color=c, leading=20)]
    n_lotes = len(m["lotes"])
    lista = []
    if m["embarque"]:
        lista.append(tile("Shipment", m["embarque"]))
    if m["po"]:
        lista.append(tile("Purchase order", f"PO {m['po']}"))
    lista.append(tile("Lots", f"{n_lotes} lot{'s' if n_lotes != 1 else ''}", False, f"· {_miles(m['cajas'])} cases"))
    nt = len(lista)
    tiles = Table([lista], colWidths=[ancho / nt] * nt)
    tiles.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (nt - 2, 0), azul) if nt > 1 else ("BACKGROUND", (0, 0), (0, 0), claro),
        ("BACKGROUND", (nt - 1, 0), (nt - 1, 0), claro),
        ("LEFTPADDING", (0, 0), (-1, -1), 9), ("TOPPADDING", (0, 0), (-1, -1), max(4, 7 * k)),
        ("BOTTOMPADDING", (0, 0), (-1, -1), max(4, 8 * k)), ("LINEAFTER", (0, 0), (nt - 2, 0), 4, colors.white),
    ]))
    h += [tiles, Spacer(1, 8 * k)]

    # ---------- banda de producto (datos del embarque)
    pares = datos_banda(m)
    celdas = [[P(e, size=7, color=gris), P(v, size=8.5)] for e, v in pares]
    while len(celdas) % 4:
        celdas.append("")
    grid = [celdas[i:i + 4] for i in range(0, len(celdas), 4)]
    cab = P(f"<b>{_esc(m['producto'])}</b>"
            + (f"  <font size=8 color='#{GRIS}'>· Spec {_esc(m['ficha'])}</font>" if m["ficha"] else ""), raw=True,
            size=11.5)
    banda = Table([[cab, "", "", ""]] + grid, colWidths=[ancho / 4] * 4)
    banda.setStyle(TableStyle([
        ("SPAN", (0, 0), (-1, 0)), ("BACKGROUND", (0, 0), (-1, -1), claro),
        ("LEFTPADDING", (0, 0), (-1, -1), 9), ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3), ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, 0), max(4, 8 * k)), ("BOTTOMPADDING", (0, -1), (-1, -1), max(4, 8 * k)),
    ]))
    h += [banda, Spacer(1, 10 * k)]

    # ---------- detalle de lotes
    enc_l, filas_l, total_l = tabla_lotes(m)
    data_l = [[P(x, size=7.5, bold=True, color=colors.white, align=1 if i else 0) for i, x in enumerate(enc_l)]]
    for f in filas_l:
        data_l.append([P(x, size=8, bold=(i == 0), align=1 if i else 0) for i, x in enumerate(f)])
    data_l.append([P(x, size=8, bold=True, align=1 if i else 0) for i, x in enumerate(total_l)])
    tl = LongTable(data_l, colWidths=[ancho / len(enc_l)] * len(enc_l), repeatRows=1)
    tl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), azul), ("LINEBELOW", (0, 1), (-1, -2), 0.35, linea),
        ("LINEABOVE", (0, -1), (-1, -1), 0.8, azul), ("BACKGROUND", (0, -1), (-1, -1), claro),
        ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    h += [P("<b>Lot detail</b>", raw=True, size=9.5), Spacer(1, 3), tl, Spacer(1, 10 * k)]

    # ---------- calidad + pesticidas
    fc = filas_calidad(m)
    q_rows = [[P("Parameter", size=7.5, bold=True, color=colors.white), P("Limit", size=7.5, bold=True, color=colors.white),
               P("Result", size=7.5, bold=True, color=colors.white, align=TA_RIGHT)]]
    for par, lim, res in fc:
        q_rows.append([P(par, size=8), P(lim or "—", size=T_CUERPO, color=gris), P(res, size=8, align=TA_RIGHT)])
    if len(q_rows) == 1:
        q_rows.append([P("—", size=8), "", ""])
    largo = any(len(str(l or "")) > 38 for _, l, _ in fc)
    wq = ancho if largo else ancho * 0.52
    qt = Table(q_rows, colWidths=[wq * (0.27 if largo else 0.42), wq * (0.58 if largo else 0.38),
                                  wq * (0.15 if largo else 0.20)], repeatRows=1)
    qt.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), azul), ("LINEBELOW", (0, 1), (-1, -1), 0.4, linea),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 2.5 if k == 1 else 1.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5 if k == 1 else 1.5), ("LEFTPADDING", (0, 0), (-1, -1), 4),
    ]))
    tit_q = P(("<b>Quality</b> <font size=7.5 color='#%s'>(average of all lots)</font>" % GRIS
                  if len(m["lotes"]) > 1 else "<b>Quality</b>"), raw=True, size=9.5)
    pest = Table([[P("PESTICIDES DECLARATION", size=7, bold=True, color=azul)],
                  [P(m["pesticidas"], size=9.5, bold=True, leading=12.5)]], colWidths=[ancho * 0.44])
    pest.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 1.2, azul), ("LEFTPADDING", (0, 0), (-1, -1), 9),
                              ("TOPPADDING", (0, 0), (-1, 0), 8), ("BOTTOMPADDING", (0, -1), (-1, -1), 9)]))
    organo = [P(f"<b>{_esc(par)}:</b> {_esc(txt)}", raw=True, size=8, color=colors.HexColor("#333333"))
              for par, txt in m["organoleptico"]]
    if not m.get("pesticidas"):          # sin declaración de pesticidas: solo organoléptico
        pest = ""
    if largo:
        dos = Table([[pest, organo]], colWidths=[ancho * 0.46, ancho * 0.54])
        dos.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                 ("LEFTPADDING", (1, 0), (1, 0), 12)]))
        h += [dos, Spacer(1, 10 * k), tit_q, Spacer(1, 3), qt]
    else:
        der = ([Spacer(1, 15), pest, Spacer(1, 7)] if pest else [Spacer(1, 15)]) + organo
        dos = Table([[[tit_q, Spacer(1, 3), qt], der]], colWidths=[ancho * 0.54, ancho * 0.46])
        dos.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                 ("RIGHTPADDING", (0, 0), (0, 0), 10), ("RIGHTPADDING", (1, 0), (1, 0), 0)]))
        h += [dos]
    h += [Spacer(1, 12 * k)]

    # ---------- microbiología por lote
    enc, specs, filas, bloques = tabla_micro(m)
    n_series = m["micro_tipo"] == "n_series"
    w_par = col_w_previo(m, enc, ancho)
    tam_enc = _tam_encabezado(enc, w_par, FB)
    fijas = 2 if m["micro_tipo"] == "n_series" else 1
    celdas = [x for fila in specs + filas for x in fila[fijas:]]
    tam = _tam_encabezado([""] + celdas, w_par, F, base=T_CUERPO, minimo=6.5, entero=True)
    data = [[P(x, size=tam_enc, bold=True, color=colors.white, align=1 if i else 0) for i, x in enumerate(enc)]]
    for sr in specs:
        data.append([P(x, size=tam, bold=(i == 0), color=colors.HexColor("#333333"), align=1 if i else 0)
                     for i, x in enumerate(sr)])
    for fila in filas:
        data.append([P(x, size=tam, bold=(i == 0), align=1 if i else 0) for i, x in enumerate(fila)])
    fijos = 2 if n_series else 1
    largo_lote = max((len(str(l["lote"])) for l in m["lotes"]), default=5)
    w_lote = max(0.62, 0.09 * largo_lote + 0.15) * inch
    anchos_fijos = [0.95 * inch, 0.32 * inch] if n_series else [w_lote]
    resto = (ancho - sum(anchos_fijos)) / max(1, len(enc) - fijos)
    col_w = anchos_fijos + [resto] * (len(enc) - fijos)
    nrep = 1 + len(specs)
    estilo = [
        ("BACKGROUND", (0, 0), (-1, 0), azul), ("BACKGROUND", (0, 1), (-1, nrep - 1), claro),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2), ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2), ("LINEBELOW", (0, nrep), (-1, -1), 0.35, linea),
    ]
    for a, b in bloques:
        estilo.append(("NOSPLIT", (0, nrep + a), (-1, nrep + b)))
        if n_series:
            estilo.append(("SPAN", (0, nrep + a), (0, nrep + b)))
            estilo.append(("VALIGN", (0, nrep + a), (0, nrep + b), "TOP"))
            estilo.append(("LINEBELOW", (0, nrep + b), (-1, nrep + b), 0.8, colors.HexColor("#9AA8B6")))
            for c_i, c in enumerate(m["micro_cols"]):
                if not c["n_series"]:
                    estilo.append(("SPAN", (fijos + c_i, nrep + a), (fijos + c_i, nrep + b)))
    mt = LongTable(data, colWidths=col_w, repeatRows=nrep)
    mt.setStyle(TableStyle(estilo))
    titulo_m = "Microbiology by lot" + (" (sampling plan n = 5)" if n_series else "")
    h += [P(f"<b>{titulo_m}</b> <font size=7.5 color='#{GRIS}'>CFU/g unless stated</font>", raw=True, size=9.5),
          Spacer(1, 3), mt, Spacer(1, 8 * k)]

    notas = notas_coa(m)
    p_notas = P(notas, size=7, color=gris)
    # ---------- firma (va junto con la nota: nunca sola en una página)
    firma = ""
    if m["firma_img"] and os.path.exists(m["firma_img"]):
        firma = _imagen_rl(Image, m["firma_img"], 2.3 * inch, (0.95 if k == 1 else 0.62) * inch)
    bloque = Table([[firma, [P("Certified by", size=7, color=gris), P(m["firmante"], size=9.5, bold=True),
                             P(f"{m['cargo']} · {_fmt_fecha(m['fecha_emision'])}", size=8, color=gris)],
                     [P(m["empresa"], size=8, bold=True, align=TA_RIGHT), P(m["direccion"], size=7.5, color=gris,
                                                                           align=TA_RIGHT)]]],
                   colWidths=[2.5 * inch, ancho * 0.33, ancho - 2.5 * inch - ancho * 0.33])
    bloque.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), claro), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                                ("TOPPADDING", (0, 0), (-1, -1), 8 * k), ("BOTTOMPADDING", (0, 0), (-1, -1), 8 * k),
                                ("LEFTPADDING", (0, 0), (-1, -1), 9), ("RIGHTPADDING", (0, 0), (-1, -1), 9)]))
    h.append(KeepTogether([p_notas, Spacer(1, 14 * k), bloque]))
    doc.build(h, canvasmaker=NumCanvas)
    return total_paginas[0]


def generar_pdf(m, ruta):
    """Arma el PDF. Si no cabe en las páginas justas, prueba una versión más compacta
    (menos aire entre bloques, firma más chica) y se queda con la que ocupe menos páginas."""
    import io
    paginas = _armar_pdf(m, ruta)
    if paginas > 1 and _armar_pdf(m, io.BytesIO(), compacto=True) < paginas:
        _armar_pdf(m, ruta, compacto=True)
    return ruta



def col_w_previo(m, enc, ancho_pt):
    """Ancho (pt) de cada columna de parámetro de la tabla micro."""
    n_series = m["micro_tipo"] == "n_series"
    if n_series:
        fijos = (0.95 + 0.32) * 72
        n_fijas = 2
    else:
        largo = max((len(str(l["lote"])) for l in m["lotes"]), default=5)
        fijos = max(0.62, 0.09 * largo + 0.15) * 72
        n_fijas = 1
    return (ancho_pt - fijos) / max(1, len(enc) - n_fijas)


def _tam_encabezado(enc, ancho_col, fuente, base=T_ENC, minimo=5.5, desde=1, entero=False):
    """Tamaño estándar salvo que la palabra más larga no quepa en la columna (solo con muchas columnas)."""
    try:
        from reportlab.pdfbase.pdfmetrics import stringWidth
    except Exception:
        return base
    util = ancho_col - 5
    tam = base
    for t in enc[desde:]:
        for w in ([str(t)] if entero else str(t).split()):
            while tam > minimo and stringWidth(w, fuente, tam) > util:
                tam -= 0.25
    return tam


def _esc(s):
    return _txt_seguro(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _imagen_rl(Image, path, max_w, max_h):
    try:
        from PIL import Image as PILImage
        with PILImage.open(path) as im:
            w, h = im.size
        esc = min(max_w / w, max_h / h)
        img = Image(path, width=w * esc, height=h * esc)
        img.hAlign = "LEFT"
        return img
    except Exception:
        return ""


# =====================================================================
# WORD (python-docx)
# =====================================================================

def generar_docx(m, ruta):
    from docx import Document
    from docx.enum.section import WD_ORIENT  # noqa: F401
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor

    C1, C2 = m.get("color1") or AZUL, m.get("color2") or CLARO
    azul = RGBColor.from_string(C1)
    gris = RGBColor.from_string(GRIS)
    doc = Document()
    est = doc.styles["Normal"]
    est.font.name = "Arial"
    est.font.size = Pt(8.5)
    est.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    est.paragraph_format.space_after = Pt(0)
    est.paragraph_format.space_before = Pt(0)
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    for lado in ("left_margin", "right_margin"):
        setattr(sec, lado, Inches(0.55))
    sec.top_margin, sec.bottom_margin = Inches(0.5), Inches(0.6)
    sec.header_distance, sec.footer_distance = Inches(0.3), Inches(0.3)
    sec.different_first_page_header_footer = True
    ancho = 8.5 - 1.1
    ref = " · ".join(x for x in (m["embarque"], f"PO {m['po']}" if m["po"] else "") if x)

    def sombrear(celda, color):
        tcPr = celda._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), color)
        tcPr.append(shd)

    def bordes(tabla, color=LINEA, interior_h=True, exterior=False):
        tblPr = tabla._tbl.tblPr
        b = OxmlElement("w:tblBorders")
        for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{lado}")
            activo = (lado == "insideH" and interior_h) or (exterior and lado in ("top", "left", "bottom", "right"))
            e.set(qn("w:val"), "single" if activo else "nil")
            e.set(qn("w:sz"), "4")
            e.set(qn("w:color"), color)
            b.append(e)
        tblPr.append(b)

    def texto(celda_o_par, t, size=8.5, bold=False, color=None, align=None, nuevo=False):
        par = celda_o_par
        if hasattr(celda_o_par, "paragraphs"):
            par = celda_o_par.paragraphs[0] if not nuevo else celda_o_par.add_paragraph()
        run = par.add_run("" if t is None else str(t))
        run.font.size = Pt(size)
        run.bold = bold
        if color is not None:
            run.font.color.rgb = color
        if align:
            par.alignment = align
        return par

    def anchos(tabla, lista):
        tabla.autofit = False
        tblPr = tabla._tbl.tblPr
        lay = OxmlElement("w:tblLayout")
        lay.set(qn("w:type"), "fixed")
        tblPr.append(lay)
        grid = tabla._tbl.tblGrid
        for gc, w in zip(grid.findall(qn("w:gridCol")), lista):
            gc.set(qn("w:w"), str(int(w * 1440)))
        for fila in tabla.rows:
            for c, w in zip(fila.cells, lista):
                c.width = Inches(w)

    def campo(par, instr):
        for tipo, txt in (("begin", None), (None, instr), ("separate", None), (None, "1"), ("end", None)):
            r = par.add_run()
            r.font.size = Pt(7.5)
            r.font.color.rgb = gris
            if tipo:
                fc = OxmlElement("w:fldChar")
                fc.set(qn("w:fldCharType"), tipo)
                r._r.append(fc)
            elif txt == instr:
                it = OxmlElement("w:instrText")
                it.set(qn("xml:space"), "preserve")
                it.text = instr
                r._r.append(it)
            else:
                r.text = txt

    def pie(footer):
        control = texto_control(m)
        if control:
            pc = footer.paragraphs[0]
            rc = pc.add_run(control)
            rc.font.size = Pt(7.5)
            rc.font.color.rgb = gris
            p = footer.add_paragraph()
        else:
            p = footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(f"{ref + ' · ' if ref else ''}Page ")
        r.font.size = Pt(7.5)
        r.font.color.rgb = gris
        campo(p, "PAGE")
        r = p.add_run(" of ")
        r.font.size = Pt(7.5)
        r.font.color.rgb = gris
        campo(p, "NUMPAGES")

    pie(sec.first_page_footer)
    pie(sec.footer)

    # encabezado de continuación (hojas 2+)
    hdr = sec.header
    t = hdr.add_table(rows=1, cols=2, width=Inches(ancho))
    anchos(t, [ancho * 0.6, ancho * 0.4])
    texto(t.cell(0, 0), "Certificate of Analysis · continued", 7.5, color=gris)
    texto(t.cell(0, 0), m["producto"], 10.5, bold=True, nuevo=True)
    texto(t.cell(0, 1), ref, 10.5, bold=True, color=azul, align=WD_ALIGN_PARAGRAPH.RIGHT)
    pr = texto(t.cell(0, 1), f"No. {m['coa_no']}", 7.5, color=gris, align=WD_ALIGN_PARAGRAPH.RIGHT, nuevo=True)
    _ = pr

    # encabezado de la primera hoja: logo + título
    h1 = sec.first_page_header
    t = h1.add_table(rows=1, cols=2, width=Inches(ancho))
    anchos(t, [ancho * 0.45, ancho * 0.55])
    if m["logo_img"] and os.path.exists(m["logo_img"]):
        run = t.cell(0, 0).paragraphs[0].add_run()
        try:
            run.add_picture(m["logo_img"], height=Inches(0.55))
        except Exception:
            pass
    texto(t.cell(0, 1), "Certificate of Analysis", 17, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
    texto(t.cell(0, 1), f"No. {m['coa_no']} · Issued {_fmt_fecha(m['fecha_emision'])}"
          + (f" · Supersedes {m['reemplaza']}" if m.get("reemplaza") else ""), 8, color=gris,
          align=WD_ALIGN_PARAGRAPH.RIGHT, nuevo=True)

    # tiles (los vacíos no se muestran)
    n_lotes = len(m["lotes"])
    datos = []
    if m["embarque"]:
        datos.append(("Shipment", m["embarque"], True))
    if m["po"]:
        datos.append(("Purchase order", f"PO {m['po']}", True))
    datos.append(("Lots", f"{n_lotes} lot{'s' if n_lotes != 1 else ''} · {_miles(m['cajas'])} cases", False))
    t = doc.add_table(rows=1, cols=len(datos))
    bordes(t, interior_h=False)
    anchos(t, [ancho / len(datos)] * len(datos))
    for i, (e, v, osc) in enumerate(datos):
        c = t.cell(0, i)
        sombrear(c, C1 if osc else C2)
        texto(c, e, 7.5, color=RGBColor(0xDD, 0xE4, 0xEC) if osc else gris)
        texto(c, v, 15 if osc else 12, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF) if osc else None, nuevo=True)
    doc.add_paragraph()

    # banda de producto
    pares = datos_banda(m)
    nfil = 1 + (len(pares) + 3) // 4
    t = doc.add_table(rows=nfil, cols=4)
    bordes(t, interior_h=False)
    anchos(t, [ancho / 4] * 4)
    c0 = t.cell(0, 0).merge(t.cell(0, 3))
    texto(c0, m["producto"], 11, bold=True)
    if m["ficha"]:
        c0.paragraphs[0].add_run(f"  · Spec {m['ficha']}").font.size = Pt(8)
    for i, (e, v) in enumerate(pares):
        c = t.cell(1 + i // 4, i % 4)
        texto(c, e, 7, color=gris)
        texto(c, v, 8.5, nuevo=True)
    for fila in t.rows:
        for c in fila.cells:
            sombrear(c, C2)
    doc.add_paragraph()

    # detalle de lotes
    enc_l, filas_l, total_l = tabla_lotes(m)
    texto(doc.add_paragraph(), "Lot detail", 9.5, bold=True)
    tl = doc.add_table(rows=2 + len(filas_l), cols=len(enc_l))
    bordes(tl)
    anchos(tl, [ancho / len(enc_l)] * len(enc_l))
    for i, x in enumerate(enc_l):
        sombrear(tl.cell(0, i), C1)
        texto(tl.cell(0, i), x, 7.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF),
              align=WD_ALIGN_PARAGRAPH.CENTER if i else None)
    for j, f in enumerate(filas_l, 1):
        for i, x in enumerate(f):
            texto(tl.cell(j, i), x, 8, bold=(i == 0), align=WD_ALIGN_PARAGRAPH.CENTER if i else None)
    for i, x in enumerate(total_l):
        sombrear(tl.cell(len(filas_l) + 1, i), C2)
        texto(tl.cell(len(filas_l) + 1, i), x, 8, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER if i else None)
    trPr = tl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    doc.add_paragraph()

    # pesticidas + organoléptico
    t = doc.add_table(rows=1, cols=2)
    bordes(t, interior_h=False)
    anchos(t, [ancho * 0.46, ancho * 0.54])
    caja = t.cell(0, 0)
    tcPr = caja._tc.get_or_add_tcPr()
    tb = OxmlElement("w:tcBorders")
    for lado in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{lado}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "12")
        e.set(qn("w:color"), C1)
        tb.append(e)
    tcPr.append(tb)
    if m.get("pesticidas"):
        texto(caja, "PESTICIDES DECLARATION", 7, bold=True, color=azul)
        texto(caja, m["pesticidas"], 9.5, bold=True, nuevo=True)
    else:
        tcPr.remove(tb)
    der = t.cell(0, 1)
    primero = True
    for par, txt in m["organoleptico"]:
        pp = der.paragraphs[0] if primero else der.add_paragraph()
        primero = False
        pp.paragraph_format.left_indent = Inches(0.15)
        r = pp.add_run(f"{par}: ")
        r.bold = True
        r.font.size = Pt(8)
        r = pp.add_run(txt)
        r.font.size = Pt(8)
    doc.add_paragraph()

    # calidad
    p = texto(doc.add_paragraph(), "Quality ", 9.5, bold=True)
    r = p.add_run("(average of all lots)" if len(m["lotes"]) > 1 else "")
    r.font.size = Pt(7.5)
    r.font.color.rgb = gris
    fc = filas_calidad(m)
    q = doc.add_table(rows=1 + max(1, len(fc)), cols=3)
    bordes(q)
    anchos(q, [ancho * 0.30, ancho * 0.55, ancho * 0.15])
    for i, e in enumerate(("Parameter", "Limit", "Result")):
        sombrear(q.cell(0, i), C1)
        texto(q.cell(0, i), e, 7.5, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF),
              align=WD_ALIGN_PARAGRAPH.RIGHT if i == 2 else None)
    for j, (par, lim, res) in enumerate(fc, 1):
        texto(q.cell(j, 0), par, 8)
        texto(q.cell(j, 1), lim or "—", T_CUERPO, color=gris)
        texto(q.cell(j, 2), res, 8, align=WD_ALIGN_PARAGRAPH.RIGHT)
    doc.add_paragraph()

    # microbiología
    enc, specs, filas, bloques = tabla_micro(m)
    n_series = m["micro_tipo"] == "n_series"
    p = doc.add_paragraph()
    r = p.add_run("Microbiology by lot" + (" (sampling plan n = 5)" if n_series else ""))
    r.bold = True
    r.font.size = Pt(9.5)
    r = p.add_run("  CFU/g unless stated")
    r.font.size = Pt(7.5)
    r.font.color.rgb = gris
    nrep = 1 + len(specs)
    mt = doc.add_table(rows=nrep + len(filas), cols=len(enc))
    mt.alignment = WD_TABLE_ALIGNMENT.CENTER
    bordes(mt)
    fijos = 2 if n_series else 1
    aw = [0.95, 0.32] if n_series else [max(0.75, 0.09 * max((len(str(l["lote"])) for l in m["lotes"]), default=5)
                                             + 0.15)]
    resto = (ancho - sum(aw)) / max(1, len(enc) - fijos)
    anchos(mt, aw + [resto] * (len(enc) - fijos))
    tam, tam_enc = T_CUERPO, T_ENC
    try:
        _registrar_fuentes()
        w_par = col_w_previo(m, enc, ancho * 72) - 6
        tam_enc = _tam_encabezado(enc, w_par, _FUENTE[1])
        fijas = 2 if n_series else 1
        celdas = [x for fila in specs + filas for x in fila[fijas:]]
        tam = _tam_encabezado([""] + celdas, w_par, _FUENTE[0], base=T_CUERPO, minimo=6.5, entero=True)
    except Exception:
        pass
    for i, x in enumerate(enc):
        sombrear(mt.cell(0, i), C1)
        texto(mt.cell(0, i), x, tam_enc, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF),
              align=WD_ALIGN_PARAGRAPH.CENTER if i else None)
    for k, sr in enumerate(specs, 1):
        for i, x in enumerate(sr):
            sombrear(mt.cell(k, i), C2)
            texto(mt.cell(k, i), x, tam, bold=(i == 0), align=WD_ALIGN_PARAGRAPH.CENTER if i else None)
    for j, fila in enumerate(filas):
        for i, x in enumerate(fila):
            texto(mt.cell(nrep + j, i), x, tam, bold=(i == 0), align=WD_ALIGN_PARAGRAPH.CENTER if i else None)
    # repetir encabezado + specs en cada hoja; filas que no se parten
    for k, row in enumerate(mt.rows):
        trPr = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        trPr.append(cs)
        if k < nrep:
            th = OxmlElement("w:tblHeader")
            trPr.append(th)
    # mantener juntos los n1-n5 de un lote
    for a, b in bloques:
        for j in range(a, b):
            for c in mt.rows[nrep + j].cells:
                for par in c.paragraphs:
                    par.paragraph_format.keep_with_next = True
    doc.add_paragraph()
    notas = notas_coa(m)
    texto(doc.add_paragraph(), notas, 7, color=gris)
    doc.add_paragraph()

    # firma
    t = doc.add_table(rows=1, cols=3)
    bordes(t, interior_h=False)
    anchos(t, [2.5, ancho * 0.33, ancho - 2.5 - ancho * 0.33])
    for c in t.rows[0].cells:
        sombrear(c, C2)
    if m["firma_img"] and os.path.exists(m["firma_img"]):
        try:
            t.cell(0, 0).paragraphs[0].add_run().add_picture(m["firma_img"], height=Inches(0.9))
        except Exception:
            pass
    texto(t.cell(0, 1), "Certified by", 7, color=gris)
    texto(t.cell(0, 1), m["firmante"], 9.5, bold=True, nuevo=True)
    texto(t.cell(0, 1), f"{m['cargo']} · {_fmt_fecha(m['fecha_emision'])}", 8, color=gris, nuevo=True)
    texto(t.cell(0, 2), m["empresa"], 8, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
    texto(t.cell(0, 2), m["direccion"], 7.5, color=gris, align=WD_ALIGN_PARAGRAPH.RIGHT, nuevo=True)
    for row in t.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    doc.save(ruta)
    return ruta
