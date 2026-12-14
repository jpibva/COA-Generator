"""
COA Nacional — plantilla Word y llenado.

La plantilla es un .docx normal (puedes editar textos, logo o firma en Word) con marcas
{{campo}}. Las tablas de microbiología y de calidad tienen una fila modelo con
{{m_parametro}}/{{m_limite}}/{{m_resultado}} y {{c_parametro}}/{{c_limite}}/{{c_resultado}}
que se repite por cada parámetro.
"""

import copy
import os
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

PESTICIDAS_DEFECTO = "Residuos químicos cumplen con el LMR exigido por el mercado de destino."
PESTICIDAS_ORGANICO = "Producto libre de residuos químicos."
# Nombres científicos que van en cursiva (como en el formato COA-01)
_CURSIVA = ("staphylococcus", "salmonella", "listeria", "escherichia", "bacillus", "clostridium")

FUENTE = "Arial"


# ============================================================
# CREACIÓN DE LA PLANTILLA (réplica del formato COA-01 Rev 01)
# ============================================================

def _bordes(table):
    tbl = table._tbl
    pr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for b in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{b}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    pr.append(borders)


def _anchos(table, cms):
    """Anchos fijos de columna (Word y LibreOffice leen tblGrid y el ancho de cada celda)."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    grid = table._tbl.tblGrid
    for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
        if i < len(cms):
            gc.set(qn("w:w"), str(int(cms[i] * 567)))
    for row in table.rows:
        for i, c in enumerate(row.cells):
            if i < len(cms):
                c.width = Cm(cms[i])


def _run(p, texto, bold=False, size=10, italic=False, underline=False):
    r = p.add_run(texto)
    r.font.name = FUENTE
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FUENTE)
    r.font.size = Pt(size)
    r.bold, r.italic, r.underline = bold, italic, underline
    return r


def _parrafo(doc_or_cell, texto="", bold=False, size=10, align=None, space_after=0, underline=False):
    p = doc_or_cell.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    if align is not None:
        p.alignment = align
    if texto:
        _run(p, texto, bold=bold, size=size, underline=underline)
    return p


def _tabla_resultados(doc, prefijo, anchos):
    t = doc.add_table(rows=2, cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    _bordes(t)
    for i, titulo in enumerate(("Parámetro", "Limite", "Resultados")):
        c = t.rows[0].cells[i]
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 2 else WD_ALIGN_PARAGRAPH.LEFT
        _run(c.paragraphs[0], titulo, bold=True)
    for i, campo in enumerate(("parametro", "limite", "resultado")):
        c = t.rows[1].cells[i]
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 2 else WD_ALIGN_PARAGRAPH.LEFT
        _run(c.paragraphs[0], "{{" + f"{prefijo}_{campo}" + "}}")
    _anchos(t, anchos)
    for row in t.rows:
        row.height = Cm(0.62)
        for c in row.cells:
            c.vertical_alignment = 1
    return t


def crear_plantilla(destino, logo=None, firma=None, firmante=("Víctor Jiménez Riquelme",
                    "Gerente de Aseguramiento", "de Calidad e Inocuidad")):
    """Crea la plantilla COA Nacional. `logo` y `firma` son imágenes opcionales (PNG)."""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)     # carta
    sec.left_margin = sec.right_margin = Cm(3.0)
    sec.top_margin, sec.bottom_margin = Cm(1.5), Cm(2.0)
    normal = doc.styles["Normal"]
    normal.font.name = FUENTE
    normal.font.size = Pt(10)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.line_spacing = 1.0

    # Encabezado: logo | título | Cod / Rev
    h = doc.add_table(rows=2, cols=3)
    _bordes(h)
    h.cell(0, 0).merge(h.cell(1, 0))
    h.cell(0, 1).merge(h.cell(1, 1))
    _anchos(h, (5.0, 8.1, 2.5))
    for row in h.rows:
        row.height = Cm(0.85)
    c_logo = h.cell(0, 0)
    c_logo.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    if logo and os.path.exists(logo):
        c_logo.paragraphs[0].add_run().add_picture(logo, width=Cm(4.2))
    else:
        _run(c_logo.paragraphs[0], "LOGO", bold=True, size=14)
    c_tit = h.cell(0, 1)
    c_tit.vertical_alignment = 1
    c_tit.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    _run(c_tit.paragraphs[0], "CERTIFICADO DE ANÁLISIS", size=14)
    for i, txt in enumerate(("Cod: COA-01", "Rev: 01")):
        h.cell(i, 2).vertical_alignment = 1
        p = h.cell(i, 2).paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _run(p, txt, size=8)

    _parrafo(doc, space_after=6)
    _parrafo(doc, "IDENTIFICACIÓN DEL PRODUCTO", bold=True, size=12, space_after=10)
    for etiqueta, campo in (("Nombre", "nombre"), ("SKU", "sku"), ("Formato", "formato"), ("Nro. de Lote", "lote"),
                            ("Fecha de Fabricación", "fabricacion"), ("Fecha de Caducidad", "caducidad")):
        p = _parrafo(doc)
        _run(p, f"{etiqueta}: ", bold=True)
        _run(p, "{{" + campo + "}}")

    _parrafo(doc, space_after=14)
    _parrafo(doc, " ANÁLISIS MICROBIOLÓGICO", bold=True, size=12, space_after=8)
    _tabla_resultados(doc, "m", (5.6, 3.2, 2.4))

    _parrafo(doc, space_after=4)
    _parrafo(doc, "RESULTADOS DE CALIDAD", bold=True, size=12, space_after=8)
    _parrafo(doc, "Análisis Fisicoquímico", bold=True, underline=True)
    _tabla_resultados(doc, "c", (5.6, 1.6, 2.4))

    _parrafo(doc, space_after=4)
    _parrafo(doc, "DECLARACIONES", bold=True, size=12, space_after=10)
    _parrafo(doc, "Análisis de Pesticidas", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    _parrafo(doc, "{{pesticidas}}", align=WD_ALIGN_PARAGRAPH.CENTER, size=11, space_after=18)
    _parrafo(doc, "Certificado por:", bold=True, space_after=6)

    p = _parrafo(doc)
    p.paragraph_format.left_indent = Cm(1.0)
    if firma and os.path.exists(firma):
        p.add_run().add_picture(firma, width=Cm(4.6))
    else:
        _run(p, "\n\n(firma)\n")
    for i, linea in enumerate(firmante):
        q = _parrafo(doc)
        q.paragraph_format.left_indent = Cm(1.2 if i == 0 else 1.3)
        _run(q, linea, bold=True, size=10 if i < 2 else 9)

    os.makedirs(os.path.dirname(os.path.abspath(destino)), exist_ok=True)
    doc.save(destino)
    return destino


# ============================================================
# LLENADO
# ============================================================

def _reemplazar_en_parrafo(p, valores):
    if "{{" not in p.text:
        return
    for run in p.runs:
        if "{{" in run.text:
            run.text = re.sub(r"\{\{(\w+)\}\}", lambda m: str(valores.get(m.group(1), m.group(0))), run.text)
    if "{{" in p.text:   # marca partida en varios runs: unir en el primero
        txt = re.sub(r"\{\{(\w+)\}\}", lambda m: str(valores.get(m.group(1), "")), p.text)
        for r in p.runs[1:]:
            r.text = ""
        if p.runs:
            p.runs[0].text = txt


def _todos_los_parrafos(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                yield from c.paragraphs


def _llenar_filas(doc, prefijo, filas):
    """Repite la fila modelo ({{prefijo_parametro}}) una vez por parámetro."""
    marca = "{{" + prefijo + "_parametro}}"
    for t in doc.tables:
        for row in t.rows:
            if any(marca in c.text for c in row.cells):
                modelo = row._tr
                for parametro, limite, resultado in filas:
                    nuevo = copy.deepcopy(modelo)
                    modelo.addprevious(nuevo)
                    vals = {f"{prefijo}_parametro": parametro, f"{prefijo}_limite": limite,
                            f"{prefijo}_resultado": resultado}
                    for tc in nuevo.iter(qn("w:p")):
                        from docx.text.paragraph import Paragraph
                        par = Paragraph(tc, t._parent)
                        es_param = marca in par.text
                        _reemplazar_en_parrafo(par, vals)
                        if es_param and parametro.lower().startswith(_CURSIVA):
                            for r in par.runs:
                                r.italic = True
                modelo.getparent().remove(modelo)
                return


def llenar_coa_nacional(plantilla, datos, salida):
    """
    datos: nombre, sku, formato, lote, fabricacion, caducidad, pesticidas,
           micro   = [(parametro, limite, resultado), ...]
           calidad = [(parametro, limite, resultado), ...]
    """
    doc = Document(plantilla)
    _llenar_filas(doc, "m", datos.get("micro", []))
    _llenar_filas(doc, "c", datos.get("calidad", []))
    valores = {k: v for k, v in datos.items() if isinstance(v, str)}
    valores.setdefault("pesticidas", PESTICIDAS_DEFECTO)
    for p in _todos_los_parrafos(doc):
        _reemplazar_en_parrafo(p, valores)
    os.makedirs(os.path.dirname(os.path.abspath(salida)), exist_ok=True)
    doc.save(salida)
    return salida


def nombre_archivo_coa(lote, material):
    """'COA Lote 63221 - 930201434.pdf' (incluye material: un lote puede tener varios productos)."""
    return f"COA Lote {lote} - {material}.pdf"


def _g(v):
    return f"{v:g}" if isinstance(v, (int, float)) else str(v)


def filas_calidad(producto, brix, ph, defectos):
    """
    Arma la tabla de calidad: Brix y pH con los límites del producto (se omiten si el
    producto no tiene límites ni valor) y los defectos de su plantilla.
    defectos: [(parametro, limite, resultado)]
    """
    filas = []
    if brix or producto.get("brix_min") is not None:
        lim = (f"{_g(producto['brix_min'])}°-{_g(producto['brix_max'])}°"
               if producto.get("brix_min") is not None and producto.get("brix_max") is not None else "")
        val = str(brix or "").strip()
        if val and not val.endswith("°"):
            val += "°"
        filas.append(("Promedio Brix", lim, val))
    if ph or producto.get("ph_min") is not None:
        lim = (f"{_g(producto['ph_min'])}-{_g(producto['ph_max'])}"
               if producto.get("ph_min") is not None and producto.get("ph_max") is not None else "")
        filas.append(("Promedio pH", lim, str(ph or "").strip()))
    for parametro, limite, resultado in defectos:
        nombre = parametro if parametro.lower().startswith("defecto") else f"Defectos: {parametro}"
        filas.append((nombre, limite, resultado))
    return filas


def fuera_de_rango(valor, minimo, maximo):
    """True si el valor numérico cae fuera de [minimo, maximo] (None si no se puede evaluar)."""
    m = re.search(r"-?\d+(?:[.,]\d+)?", str(valor or ""))
    if not m or minimo is None or maximo is None:
        return None
    v = float(m.group(0).replace(",", "."))
    return v < minimo or v > maximo
