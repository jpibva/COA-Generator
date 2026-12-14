"""
Armado de los COAs sin interfaz gráfica.

La ventana principal reúne todos los datos de pantalla en "trabajos" (dicts simples)
y este módulo construye cada documento. Así la generación puede correr en un hilo
aparte sin tocar widgets de Tk, y también se puede probar sin abrir la ventana.
"""

from docx import Document

from coa_detect import CAMERICAN_QUALITY_OPTION
from coa_docx import (
    MICRO_TYPE_SIMPLE,
    MICRO_TYPE_SMALL,
    _find_camerican_table,
    detect_micro_table_type,
    duplicate_camerican_tables,
    duplicate_n_series_tables,
    fill_all_tables,
    fill_camerican_brix_ph,
    fill_camerican_defects,
    fill_defects_table,
    fill_lot_table,
    fill_micro_simple,
    fill_micro_small,
    fill_palletized,
    find_micro_tables,
    replace_pesticide_text,
    MICRO_TYPE_N_SERIES,
)
import re


def construir_documento(job):
    """Abre la plantilla del trabajo, la llena y devuelve el Document (sin guardar)."""
    doc = Document(job["template_path"])
    fill_all_tables(doc, job["replacements"])
    if job.get("cam_brix_vals"):
        fill_camerican_brix_ph(doc, job["cam_brix_vals"])
    fill_lot_table(doc, job["lot_data"])
    fill_palletized(doc, job.get("palletized", ""))
    replace_pesticide_text(doc, job["producto"])

    # Calidad — defectos
    if job.get("quality_matrix") is not None:
        fill_camerican_defects(doc, job.get("frutas_cam", []), job["quality_matrix"])
    elif job.get("fmt_calidad") and job.get("quality_values"):
        fill_defects_table(doc, job["fmt_calidad"], job["quality_values"])

    # Microbiología
    if job.get("usar_micro"):
        lotes = job["lot_data"]["Lotes"]
        micro = job.get("micro_per_lote", {})
        tipo = job.get("tipo_micro", "simple")
        if tipo == "camerican":
            duplicate_camerican_tables(doc, lotes, micro)
        elif tipo == "n_series":
            duplicate_n_series_tables(doc, lotes, micro)
            # Tablita HepA/Norovirus — siempre en primera página, nunca duplicar
            for _, table, tipo_tabla in find_micro_tables(doc):
                if tipo_tabla == MICRO_TYPE_SMALL:
                    fill_micro_small(table, lotes, micro)
        else:
            for _, table, tipo_tabla in find_micro_tables(doc):
                if tipo_tabla == MICRO_TYPE_SIMPLE:
                    fill_micro_simple(doc, table, lotes, micro)
                elif tipo_tabla == MICRO_TYPE_SMALL:
                    fill_micro_small(table, lotes, micro)
    return doc


# ============================================================
# REVISIÓN DE PLANTILLA ANTES DE GENERAR
# ============================================================

def _textos_celdas(doc):
    textos = []
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                textos.append(cell.text.strip())
    return textos


def _limpio(txt):
    return re.sub(r"[^a-zA-Z]", "", txt or "").lower()


def revisar_plantilla(template_path, tipo_micro=None, fmt_calidad="", parametros_calidad=(),
                      espera_brix_ph=False):
    """
    Devuelve una lista de problemas de la plantilla (vacía si está bien):
    etiquetas básicas faltantes, tabla micro del tipo esperado, tabla de defectos y
    parámetros de calidad cuyo valor no tendría dónde escribirse.
    """
    try:
        doc = Document(template_path)
    except Exception as e:
        return [f"no se pudo abrir la plantilla ({e})"]

    problemas = []
    celdas = {_limpio(t) for t in _textos_celdas(doc)}
    celdas_low = [t.lower() for t in _textos_celdas(doc)]

    for etiqueta in ("Product Name", "Customer"):
        if _limpio(etiqueta) not in celdas:
            problemas.append(f"falta la etiqueta '{etiqueta}'")
    if not any("lot number" in t or t in ("lot", "lot no") for t in celdas_low):
        problemas.append("falta la etiqueta 'Lot Number'")

    if espera_brix_ph and not any("brix" in t for t in celdas_low):
        problemas.append("no tiene fila de Brix (el valor ingresado no se escribirá)")

    if tipo_micro:
        if tipo_micro == "camerican":
            ok = _find_camerican_table(doc) is not None
        elif tipo_micro == "n_series":
            ok = any(detect_micro_table_type(t) == MICRO_TYPE_N_SERIES for t in doc.tables)
        else:
            ok = any(tipo == MICRO_TYPE_SIMPLE for _, _, tipo in find_micro_tables(doc))
        if not ok:
            problemas.append(f"no tiene tabla de microbiología tipo '{tipo_micro}'")

    if fmt_calidad and fmt_calidad != CAMERICAN_QUALITY_OPTION:
        tabla_defectos = None
        for table in doc.tables:
            if any("defect" in c.text.lower() for row in table.rows for c in row.cells):
                tabla_defectos = table
                break
        if tabla_defectos is None:
            problemas.append("no tiene tabla DEFECTS LIMIT")
        else:
            filas = {_limpio(row.cells[0].text) for row in tabla_defectos.rows if row.cells}
            faltan = [p for p in parametros_calidad if _limpio(p) and _limpio(p) not in filas]
            if faltan:
                problemas.append("la tabla de defectos no tiene: " + ", ".join(faltan[:6])
                                 + (" ..." if len(faltan) > 6 else ""))
    return problemas
