"""Llenado de plantillas Word: tablas de lotes, defectos, microbiología y helpers de formato."""

import copy
import logging
import re
from datetime import datetime

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from coa_config import config
from coa_detect import is_livemore, is_organic, is_special_customer


# ============================================================
# TIPOS DE TABLA MICRO
# ============================================================
MICRO_TYPE_SIMPLE    = "simple"


MICRO_TYPE_CAMERICAN = "camerican"


MICRO_TYPE_N_SERIES  = "n_series"


MICRO_TYPE_SMALL     = "small"


MICRO_TYPE_UNKNOWN   = "unknown"


def detect_micro_table_type(table):
    if not table.rows:
        return MICRO_TYPE_UNKNOWN
    first_row = [c.text.strip().lower() for c in table.rows[0].cells]
    all_text  = " ".join(c.text.strip().lower() for row in table.rows for c in row.cells)
    n_cols    = len(table.columns)
    n_rows    = len(table.rows)

    # Tablita chica: solo HepA/Norovirus, máximo 4 filas, sin TPC
    if n_rows <= 4 and ("hepatitis" in all_text or "norovirus" in all_text) and "total plate" not in all_text:
        return MICRO_TYPE_SMALL
    # Camerican: 4 col con "method" en encabezado (debe ir ANTES de n_series
    # porque Camerican también tiene "lot:" en su encabezado)
    if n_cols == 4 and any("method" in t for t in first_row):
        return MICRO_TYPE_CAMERICAN
    # n_series: tiene "lot:" en encabezado y NO tiene "method"
    if any("lot:" in t for t in first_row):
        return MICRO_TYPE_N_SERIES
    # Simple: 3+ col con microbiology o total plate
    if n_cols >= 3 and ("microbiology" in all_text or "total plate" in all_text):
        return MICRO_TYPE_SIMPLE
    return MICRO_TYPE_UNKNOWN


def find_micro_tables(doc):
    results = []
    for i, table in enumerate(doc.tables):
        all_text = " ".join(c.text.strip().lower() for row in table.rows for c in row.cells)
        if any(kw in all_text for kw in ["microbiology", "total plate", "salmonella", "listeria"]):
            tipo = detect_micro_table_type(table)
            results.append((i, table, tipo))
    return results


# ============================================================
# HELPERS DE FORMATO
# ============================================================

def _set_cell_font(cell, text, font_name, font_size, bold=False,
                   color=None, align=WD_ALIGN_PARAGRAPH.LEFT):
    # Limpiar todos los párrafos existentes en la celda
    tc = cell._tc
    for p_elem in tc.findall(qn("w:p"))[1:]:
        tc.remove(p_elem)
    p = cell.paragraphs[0]
    p.clear()
    p.alignment = align
    run = p.add_run(str(text))
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


# Color azul intermedio — más apagado que celeste, más claro que azul oscuro
AZUL_MICRO = (0, 84, 166)


def set_cell_tahoma_9(cell, value):
    _set_cell_font(cell, value, "Tahoma", 9)


def set_cell_micro_simple_header(cell, lote):
    """Encabezado tabla simple: Calibri 7 centrado. RESULTS\nNROLOTE sin enter al final."""
    texto = f"RESULTS\n{lote}".rstrip()
    _set_cell_font(cell, texto, "Calibri", 7, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)


def set_cell_micro_simple_result(cell, value):
    """Resultado tabla simple: Tahoma 7 centrado."""
    if value:
        _set_cell_font(cell, value, "Tahoma", 7, align=WD_ALIGN_PARAGRAPH.CENTER)


def set_cell_micro_camerican_lot(cell, value):
    """Lot: en Camerican — Calibri 12 centrado."""
    _set_cell_font(cell, value, "Calibri", 12, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)


def set_cell_micro_large_header(cell, value):
    """Encabezado lote n-series — Calibri 14 centrado."""
    _set_cell_font(cell, value, "Calibri", 14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)


def set_cell_micro_large_result(cell, value):
    """Resultado tabla grande — Calibri 10, azul intermedio, centrado."""
    if value:
        _set_cell_font(cell, value, "Calibri", 10, color=AZUL_MICRO, align=WD_ALIGN_PARAGRAPH.CENTER)


# ============================================================
# MAPEO DE PARÁMETROS (con sinónimos desde config)
# ============================================================

def _build_param_map():
    """Construye el mapa sinónimo → clave desde todos los formatos en config."""
    pmap = {}
    for fmt in config["micro_formats"].values():
        for param in fmt["parametros"]:
            clave     = param["clave"]
            sinonimos = param.get("sinonimos", param["nombre"])
            for sin in sinonimos.split(","):
                pmap[sin.strip().lower()] = clave
    return pmap


def _get_param_key(text):
    pmap = _build_param_map()
    t = text.strip().lower()
    # Buscar por coincidencia exacta primero, luego parcial (más largo primero)
    for k in sorted(pmap.keys(), key=len, reverse=True):
        if k in t:
            return pmap[k]
    return None


def _get_micro_value(data, key):
    if key == "YeastMold":
        # Primero buscar si viene como campo único (Camerican)
        direct = data.get("YeastMold", "")
        if direct:
            return direct
        # Si no, combinar Yeast y Mold separados
        y = data.get("Yeast", "")
        m = data.get("Mold", "")
        if y or m:
            return f"{y} / {m}"
        return ""
    return data.get(key, "")


# ============================================================
# LLENADO TABLA SIMPLE (máx 4 lotes por tabla)
# ============================================================

def _add_col_to_table(table):
    """Agrega una columna vacía al final de la tabla."""
    try:
        for row in table.rows:
            last_tc = copy.deepcopy(row.cells[-1]._tc)
            for p in last_tc.findall(qn('w:p')):
                last_tc.remove(p)
            new_p = OxmlElement('w:p')
            new_r = OxmlElement('w:r')
            new_t = OxmlElement('w:t')
            new_t.text = ""
            new_r.append(new_t)
            new_p.append(new_r)
            last_tc.append(new_p)
            row._tr.append(last_tc)
    except Exception as e:
        logging.error(f"Error _add_col_to_table: {e}")


def _clone_table_below(doc, source_table):
    """Clona la tabla LIMPIA y la inserta debajo. Devuelve wrapper de la nueva tabla."""
    src_tbl = source_table._tbl
    sep_p   = OxmlElement('w:p')
    src_tbl.addnext(sep_p)
    new_tbl = copy.deepcopy(src_tbl)
    sep_p.addnext(new_tbl)

    from docx.table import Table as DocxTable
    wrapper = DocxTable(new_tbl, doc)
    # Limpiar TODAS las filas col 2+ (incluyendo encabezado) para evitar datos del lote anterior
    for row in wrapper.rows:
        for cell in row.cells[2:]:
            tc = cell._tc
            for p_elem in tc.findall(qn("w:p"))[1:]:
                tc.remove(p_elem)
            p = cell.paragraphs[0]
            p.clear()
    return wrapper


def fill_micro_simple(doc, source_table, lotes, micro_data_per_lote):
    """Tabla simple: máx 4 lotes por tabla. Clona hacia abajo si hay más."""
    MAX_COLS = 4
    grupos   = [lotes[i:i+MAX_COLS] for i in range(0, len(lotes), MAX_COLS)]

    tablas = [source_table]
    for _ in grupos[1:]:
        tablas.append(_clone_table_below(doc, tablas[-1]))

    for tabla, grupo in zip(tablas, grupos):
        # Encabezado primer lote
        set_cell_micro_simple_header(tabla.rows[0].cells[2], grupo[0])
        # Columnas adicionales
        for lote in grupo[1:]:
            _add_col_to_table(tabla)
            set_cell_micro_simple_header(tabla.rows[0].cells[-1], lote)
        # Llenar resultados
        for row in tabla.rows[1:]:
            key = _get_param_key(row.cells[0].text)
            if not key:
                continue
            for col_idx, lote in enumerate(grupo):
                data   = micro_data_per_lote.get(lote, {})
                val    = _get_micro_value(data, key)
                target = 2 + col_idx
                if target < len(row.cells) and val:
                    set_cell_micro_simple_result(row.cells[target], val)


def fill_micro_small(table, lotes, micro_data_per_lote):
    """
    Tablita HepA/Norovirus: fija en primera página, columnas por lote.
    Siempre "Negative" — no depende del formulario porque estos valores nunca cambian.
    Encabezado: Calibri 7 centrado. Resultados: Tahoma 7 centrado. NUNCA se duplica.
    """
    if not lotes:
        return
    # Encabezado primer lote
    set_cell_micro_simple_header(table.rows[0].cells[2], lotes[0])
    # Agregar columnas para lotes adicionales
    for lote in lotes[1:]:
        _add_col_to_table(table)
        set_cell_micro_simple_header(table.rows[0].cells[-1], lote)
    # Llenar siempre "Negative" por cada lote — valores fijos
    for row in table.rows[1:]:
        if not row.cells[0].text.strip():
            continue
        for col_idx in range(len(lotes)):
            target = 2 + col_idx
            if target < len(row.cells):
                set_cell_micro_simple_result(row.cells[target], "Negative")


# ============================================================
# CAMERICAN: una tabla por lote
# ============================================================

def fill_micro_camerican_single(table, lote, micro_data):
    """
    Tabla Camerican: 4 col → Param | Spec | Result | Method
    Fila encabezado: Lot: | Parameters | RESULT | Method used
    El número de lote va en la fila donde cells[0]="Lot:" — se limpia y reescribe.
    Los resultados van en cells[2] de cada fila de parámetro.
    """
    for row in table.rows:
        if len(row.cells) < 3:
            continue
        cell0     = row.cells[0].text.strip()
        cell0_low = cell0.lower()

        # Fila de encabezado con "Lot:" → limpiar celda completa y escribir lote
        if "lot:" in cell0_low:
            # Limpiar el texto existente (puede tener lote anterior por deepcopy)
            for para in row.cells[0].paragraphs:
                for run in para.runs:
                    run.text = ""
            set_cell_micro_camerican_lot(row.cells[0], f"Lot: {lote}")
            continue

        # Filas de parámetros → buscar por cells[0] y poner en cells[2]
        key = _get_param_key(cell0)
        if not key:
            continue
        val = _get_micro_value(micro_data, key)
        if val:
            # Limpiar celda resultado antes de escribir (evita texto duplicado)
            for para in row.cells[2].paragraphs:
                for run in para.runs:
                    run.text = ""
            set_cell_micro_large_result(row.cells[2], val)


def _find_camerican_table(doc):
    """Busca la tabla Camerican de forma flexible — 4 col con method/result/lot."""
    for i, table in enumerate(doc.tables):
        all_text = " ".join(c.text.strip().lower() for row in table.rows for c in row.cells)
        first_row_text = " ".join(c.text.strip().lower() for c in table.rows[0].cells) if table.rows else ""
        n_cols = len(table.columns)
        # Criterio: tiene "method" O ("result" y "lot") y tiene 4 columnas
        if n_cols == 4 and ("method" in all_text or ("result" in first_row_text and "lot" in first_row_text)):
            if any(kw in all_text for kw in ["total plate", "salmonella", "listeria", "coliforms"]):
                return i
    return None


def duplicate_camerican_tables(doc, lotes, micro_data_per_lote):
    """Una tabla Camerican por lote, salto de página entre ellas."""
    cam_idx = _find_camerican_table(doc)
    if cam_idx is None:
        logging.error("duplicate_camerican_tables: no se encontró tabla Camerican")
        return

    original     = doc.tables[cam_idx]
    insert_after = original._tbl
    fill_micro_camerican_single(original, lotes[0], micro_data_per_lote.get(lotes[0], {}))

    for lote in lotes[1:]:
        pb_p = OxmlElement('w:p')
        pb_r = OxmlElement('w:r')
        pb   = OxmlElement('w:br')
        pb.set(qn('w:type'), 'page')
        pb_r.append(pb)
        pb_p.append(pb_r)
        insert_after.addnext(pb_p)
        # Párrafo espaciador antes de la tabla
        spacer = OxmlElement('w:p')
        pb_p.addnext(spacer)
        new_tbl = copy.deepcopy(original._tbl)
        spacer.addnext(new_tbl)
        from docx.table import Table as DocxTable
        wrapper = DocxTable(new_tbl, doc)
        fill_micro_camerican_single(wrapper, lote, micro_data_per_lote.get(lote, {}))
        insert_after = new_tbl


# ============================================================
# N-SERIES VLM: 5 muestras por parámetro, una tabla por lote
# ============================================================

def fill_micro_n_series_single(table, lote, micro_data):
    """Llena UNA tabla n-series con datos de UN lote."""
    # Encabezado
    set_cell_micro_large_header(table.rows[0].cells[0], f"Lot: {lote}")

    for row in table.rows[1:]:
        cells      = row.cells
        if len(cells) < 3:
            continue
        param_text = cells[0].text.strip().lower()
        n_label    = cells[1].text.strip().lower()

        # Listeria y Salmonella → fila única "None detected"
        if "listeria" in param_text or "salmonella" in param_text:
            set_cell_micro_large_result(cells[1], "None detected")
            continue

        n_match = re.match(r'n(\d+)', n_label)
        if not n_match:
            continue
        n_idx = int(n_match.group(1))  # 1-based

        key = _get_param_key(param_text)
        if not key:
            continue

        # Buscar valor específico de esta n: "TPC_n1", "TPC_n2", etc.
        val_key = f"{key}_n{n_idx}"
        val     = micro_data.get(val_key, "")
        if not val:
            val = micro_data.get(key, "")
        if val:
            set_cell_micro_large_result(cells[2], val)


def duplicate_n_series_tables(doc, lotes, micro_data_per_lote):
    """
    Una tabla n-series por lote, salto de página entre ellas.
    La tablita HepA/Norovirus PERMANECE en su lugar original (primera página).
    """
    n_idx = None
    for i, table in enumerate(doc.tables):
        if detect_micro_table_type(table) == MICRO_TYPE_N_SERIES:
            n_idx = i
            break
    if n_idx is None:
        return

    original     = doc.tables[n_idx]
    insert_after = original._tbl
    fill_micro_n_series_single(original, lotes[0], micro_data_per_lote.get(lotes[0], {}))

    for lote in lotes[1:]:
        pb_p = OxmlElement('w:p')
        pb_r = OxmlElement('w:r')
        pb   = OxmlElement('w:br')
        pb.set(qn('w:type'), 'page')
        pb_r.append(pb)
        pb_p.append(pb_r)
        insert_after.addnext(pb_p)
        # Párrafo espaciador antes de la tabla
        spacer = OxmlElement('w:p')
        pb_p.addnext(spacer)
        new_tbl = copy.deepcopy(original._tbl)
        spacer.addnext(new_tbl)
        from docx.table import Table as DocxTable
        wrapper = DocxTable(new_tbl, doc)
        fill_micro_n_series_single(wrapper, lote, micro_data_per_lote.get(lote, {}))
        insert_after = new_tbl


def fill_palletized(doc, tipo):
    """
    Estructura: Palletized | YES | [celda X] | NO | [celda X] | S. Sheet | [celda X]
    Limpia las 3 celdas de valor y pone X solo en la que corresponde.
    tipo: 'pallet' → celda tras YES, 'floor' → celda tras NO, 'slipsheet' → celda tras S.Sheet
    """
    if not tipo:
        return
    for table in doc.tables:
        for row in table.rows:
            texts = [c.text.strip().upper() for c in row.cells]
            row_joined = " ".join(texts)
            if "YES" in texts and "NO" in texts and ("S.SHEET" in row_joined or "S. SHEET" in row_joined or "SLIP" in row_joined):
                # Encontrar índices de etiquetas y sus celdas de valor (siguiente celda)
                mark_indices = {}
                for i, cell in enumerate(row.cells):
                    ct = cell.text.strip().upper()
                    if ct == "YES"  and i + 1 < len(row.cells):
                        mark_indices["pallet"]    = i + 1
                    elif ct == "NO" and i + 1 < len(row.cells):
                        mark_indices["floor"]     = i + 1
                    elif ("SHEET" in ct or "SLIP" in ct) and i + 1 < len(row.cells):
                        mark_indices["slipsheet"] = i + 1

                # Limpiar todas las celdas de valor y marcar la correcta
                for key, idx in mark_indices.items():
                    val = "X" if key == tipo else ""
                    _set_cell_font(row.cells[idx], val, "Tahoma", 9,
                                   bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
                return


def replace_pesticide_text(doc, producto):
    """
    FIX: Solo reemplaza párrafos que tengan la leyenda completa de pesticidas
    (que contengan 'lmr' o 'mrl' o 'chemical residues').
    NO toca el título 'PESTICIDES ANALYSIS'.
    """
    leyenda = (
        "Product Free From Chemical Residues" if is_organic(producto)
        else "Chemical Pesticides according to LMR's destination market"
    )
    all_paragraphs = list(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                all_paragraphs.extend(cell.paragraphs)
    for p in all_paragraphs:
        p_lower = p.text.lower()
        # Solo reemplazar si tiene la leyenda específica (lmr, mrl o chemical residues)
        # Excluye el título "PESTICIDES ANALYSIS" que solo tiene "pesticid"
        if ("lmr" in p_lower or "mrl" in p_lower or
                ("chemical" in p_lower and "residue" in p_lower)):
            p.clear()
            run = p.add_run(leyenda)
            run.font.name = 'Calibri'
            run.font.size = Pt(11)
            p.alignment   = WD_ALIGN_PARAGRAPH.CENTER
            return


def read_camerican_brix_labels(doc):
    """
    Lee las filas 'Average Brix [fruta]' y 'Average pH' del template Camerican.
    Retorna lista de (label_original, key) donde key es el texto completo de la celda.
    """
    labels = []
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                txt = cell.text.strip()
                low = txt.lower()
                if "average brix" in low or "average ph" in low or "avarage brix" in low:
                    if txt not in [l[0] for l in labels]:
                        labels.append((txt, txt))
    return labels


def _parse_limit_value(txt):
    """Extrae valor numérico de un texto de límite tipo 5.00 %, 10.00%, 2 un, etc."""
    import re as _re2
    txt = txt.strip()
    m = _re2.search(r"(\d+\.?\d*)\s*%", txt)
    if m:
        return float(m.group(1)), "%"
    m = _re2.search(r"(\d+\.?\d*)", txt)
    if m:
        return float(m.group(1)), "num"
    return None, None


def read_camerican_defect_structure(doc):
    """Lee la tabla de defectos de Camerican de forma robusta, ignorando SOLO por el título."""
    for table in doc.tables:
        if len(table.rows) < 2:
            continue
            
        first_row_text = " ".join(c.text.strip().lower() for c in table.rows[0].cells)
        all_text = " ".join(c.text.strip().lower() for row in table.rows for c in row.cells)
        
        # FILTRO INTELIGENTE: Ignorar solo si el encabezado de la tabla es el organoléptico
        if "organoleptic" in first_row_text or "physical &" in first_row_text:
            continue
            
        # Buscar palabras clave de que es una tabla de evaluación
        if not any(kw in all_text for kw in ["defect", "limit", "tolerance", "parameter", "quality"]):
            continue

        header_row = table.rows[0]
        ncols = len(header_row.cells)

        seen = {}
        fruit_cols_left = []
        fruit_cols_right = []
        for ci, cell in enumerate(header_row.cells):
            txt = cell.text.strip()
            # Ignorar palabras genéricas de los encabezados
            if not txt or txt.lower() in ("defects limit", "defect limit", "parameters", "results", "limit", "result", "tolerance"):
                continue
            if txt in seen:
                fruit_cols_right.append((ci, txt))
            else:
                seen[txt] = ci
                fruit_cols_left.append((ci, txt))

        # Si no hay columnas duplicadas, asumimos que es tabla simple (Cereza, Piña, Mango)
        frutas = [t for _, t in fruit_cols_left] if fruit_cols_left else ["Producto"]
        result_col_map = {t: ci for ci, t in fruit_cols_right} if fruit_cols_right else {frutas[0]: ncols - 1}
        limit_col_map = {t: ci for ci, t in fruit_cols_left} if fruit_cols_left else {frutas[0]: 1 if ncols > 2 else 0}
        result_col_start = fruit_cols_right[0][0] if fruit_cols_right else (ncols - 1)

        params = []
        defaults = {}
        limits = {}
        for row in table.rows[1:]:
            if len(row.cells) < 2:
                continue
            p = row.cells[0].text.strip()
            if not p or p.lower() in ("parameters", "% parameters", ""):
                continue
            params.append(p)
            defaults[p] = {}
            limits[p] = {}
            for fruta in frutas:
                rc = result_col_map.get(fruta, ncols - 1)
                if rc < len(row.cells):
                    defaults[p][fruta] = row.cells[rc].text.strip()
                else:
                    defaults[p][fruta] = ""

                lc = limit_col_map.get(fruta, 1)
                if lc < len(row.cells) and lc != rc:
                    lim_txt = row.cells[lc].text.strip()
                    num, tipo = _parse_limit_value(lim_txt)
                    limits[p][fruta] = (num, tipo, lim_txt)
                else:
                    limits[p][fruta] = (None, None, "")

        if params:
            return frutas, params, result_col_start, defaults, limits
            
    return [], [], 1, {}, {}


def fill_camerican_brix_ph(doc, brix_ph_vals):
    """
    Llena las celdas de Brix/pH en el template Camerican.
    brix_ph_vals: dict {label_original: valor}
    """
    for table in doc.tables:
        for row in table.rows:
            for i, cell in enumerate(row.cells[:-1]):
                txt = cell.text.strip()
                if txt in brix_ph_vals:
                    val = brix_ph_vals[txt]
                    set_cell_tahoma_9(row.cells[i + 1], val)


def fill_camerican_defects(doc, frutas, quality_matrix):
    """
    Llena la tabla DEFECTS LIMIT del template Camerican.
    quality_matrix: dict {param: {fruta: valor}}
    Solo escribe en las columnas de resultados (derecha).
    """
    for table in doc.tables:
        all_text = " ".join(c.text.strip().lower()
                            for row in table.rows for c in row.cells)
        if "defect" not in all_text:
            continue
        if len(table.rows) < 2:
            continue

        header_row = table.rows[0]
        ncols = len(header_row.cells)

        # Detectar columnas de resultado (repetidas)
        seen = {}
        result_cols = {}  # fruta → col index
        for ci, cell in enumerate(header_row.cells):
            txt = cell.text.strip()
            if not txt or txt.lower() in ("defects limit", "defect limit", ""):
                continue
            if txt in seen:
                result_cols[txt] = ci
            else:
                seen[txt] = ci

        if not result_cols:
            # fallback: mitad derecha
            mid = ncols // 2
            for j, fruta in enumerate(frutas):
                if mid + j < ncols:
                    result_cols[fruta] = mid + j

        # Llenar filas de parámetros
        for row in table.rows[1:]:
            if not row.cells:
                continue
            param = row.cells[0].text.strip()
            if not param or param.lower() in ("parameters", "% parameters"):
                continue
            param_clean = re.sub(r"[^a-zA-Z]", "", param).lower()
            for fruta, col_idx in result_cols.items():
                # buscar valor en quality_matrix por fruta y parámetro
                fruta_clean = re.sub(r"[^a-zA-Z]", "", fruta).lower()
                val = ""
                for p_key, f_dict in quality_matrix.items():
                    p_clean = re.sub(r"[^a-zA-Z]", "", p_key).lower()
                    if p_clean == param_clean:
                        for f_key, v in f_dict.items():
                            f_key_clean = re.sub(r"[^a-zA-Z]", "", f_key).lower()
                            if f_key_clean == fruta_clean:
                                val = v
                                break
                        break
                if col_idx < len(row.cells):
                    _set_cell_font(row.cells[col_idx], val, "Tahoma", 7,
                                   align=WD_ALIGN_PARAGRAPH.CENTER)
        return


def fill_defects_table(doc, formato_nombre, quality_values):
    """
    Llena la tabla DEFECTS LIMIT con los valores ingresados.
    Soporta 2 columnas (Parameters|Results) y 3 columnas (Parameters|Limit|Results).
    Fuente: Tahoma 7 centrado.
    """
    fmt    = config["quality_formats"].get(formato_nombre, {})
    params = fmt.get("parametros", [])
    ncols  = fmt.get("columnas", 2)
    if not params:
        return

    # Índice de columna de results: col 1 si 2 cols, col 2 si 3 cols
    result_col = ncols - 1

    # Mapa nombre_limpio → valor
    val_map = {re.sub(r"[^a-zA-Z]", "", p).lower(): quality_values.get(p, "")
               for p in quality_values}

    for table in doc.tables:
        all_text = " ".join(c.text.strip().lower()
                            for row in table.rows for c in row.cells)
        if "defect" not in all_text:
            continue
        for row in table.rows:
            if len(row.cells) < 2:
                continue
            label = row.cells[0].text.strip()
            label_clean = re.sub(r"[^a-zA-Z]", "", label).lower()
            if not label_clean or label_clean in ("parameters", "defectslimit"):
                continue
            val = val_map.get(label_clean, "")
            if result_col < len(row.cells):
                _set_cell_font(row.cells[result_col], val, "Tahoma", 7,
                               align=WD_ALIGN_PARAGRAPH.CENTER)
        return  # solo llenar la primera tabla DEFECTS encontrada


def fill_all_tables(doc, replacements):
    """
    Busca etiquetas en CUALQUIER celda de la fila (no solo col 0).
    El valor se escribe en la celda inmediatamente siguiente.
    """
    clean = {re.sub(r"[^a-zA-Z]", "", k).lower(): v for k, v in replacements.items()}
    for table in doc.tables:
        for row in table.rows:
            for i, cell in enumerate(row.cells[:-1]):
                key = re.sub(r"[^a-zA-Z]", "", cell.text.strip()).lower()
                if key and key in clean:
                    set_cell_tahoma_9(row.cells[i + 1], clean[key])


def _parse_fecha(fecha_str):
    """Acepta DD/MM/AAAA, DD-MM-AAAA, DD/MM/AA, DD-MM-AA y AAAA-MM-DD. Devuelve datetime o None."""
    fecha_str = (fecha_str or "").strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y", "%d-%m-%y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(fecha_str, fmt)
        except ValueError:
            continue
    return None


def _sumar_años(dt, años):
    """Suma años de forma segura: 29/02 pasa a 28/02 si el año destino no es bisiesto."""
    try:
        return dt.replace(year=dt.year + años)
    except ValueError:
        return dt.replace(year=dt.year + años, day=28)


def _calcular_exp(fecha_prod_str, años, out_fmt="%d-%m-%Y"):
    """Calcula fecha de expiración dado fecha de producción y años a sumar. '' si no se puede."""
    dt = _parse_fecha(fecha_prod_str)
    if not dt:
        return ""
    return _sumar_años(dt, años).strftime(out_fmt)


def años_vencimiento(cliente, producto_formato=""):
    """3 años para clientes asiáticos especiales, 2 para Livemore, None para el resto."""
    if is_special_customer(cliente):
        return 3
    if is_livemore(cliente, producto_formato):
        return 2
    return None


def fill_lot_table(doc, lot_data):
    """
    Llena la tabla de identificación de lotes.
    lot_data keys: Lotes, Cantidades, Fechas, Cliente, MicroFormato
    
    Manufacture Date: lote / fecha = X cases  (todos)
    Packed Date:      lote / fecha            (todos)
    Lot Number:       lote1, lote2, ...       (todos)
    Quantity:         lote = X cases          (todos)
    Expiration Date:  lote / fecha+2años      (Livemore)
                      lote / fecha+3años      (asiáticos: Inabata, Sun-in, Hanmi)
                      vacío                   (resto)
    """
    lotes     = lot_data.get('Lotes', [])
    cantidades= lot_data.get('Cantidades', [])
    fechas    = lot_data.get('Fechas', [])
    cliente   = lot_data.get('Cliente', '')
    fmt_micro = lot_data.get('MicroFormato', '')

    if not lotes:
        return

    # Calcular líneas por campo
    manuf_lines = []
    packed_lines = []
    exp_lines    = []
    fechas_fmt   = []  # solo fechas formateadas, sin lotes ni cajas
    lot_line     = ", ".join(lotes)
    qty_lines    = []

    livemore  = is_livemore(cliente, fmt_micro)
    años_exp  = años_vencimiento(cliente, fmt_micro)

    for i, lote in enumerate(lotes):
        fecha  = fechas[i] if i < len(fechas) else ""
        cant   = cantidades[i] if i < len(cantidades) else "0"
        try:    cajas = int(float(cant))
        except: cajas = 0

        # Formato fecha para mostrar: DD-MM-YYYY
        fecha_fmt = fecha.replace("/", "-") if fecha else ""

        manuf_lines.append(f"{lote} / {fecha_fmt} = {cajas} cases")
        packed_lines.append(f"{lote} / {fecha_fmt}")
        fechas_fmt.append(fecha_fmt)
        qty_lines.append(f"{lote} = {cajas} cases")

        if años_exp:
            exp_date = _calcular_exp(fecha, años_exp) or "N/A"
            exp_lines.append(f"{lote} / {exp_date}")

    for table in doc.tables:
        for row in table.rows:
            if len(row.cells) < 2:
                continue
            label = row.cells[0].text.strip().lower()

            if "lot number" in label or label == "lot no" or label == "lot":
                set_cell_tahoma_9(row.cells[1], lot_line)

            elif "manufacture" in label and "name" not in label:
                # Livemore: lote / fecha = X cases | Resto: solo fechas separadas por coma
                if livemore:
                    set_cell_tahoma_9(row.cells[1], "\n".join(manuf_lines))
                else:
                    set_cell_tahoma_9(row.cells[1], ", ".join(fechas_fmt))

            elif "packed" in label and "name" not in label:
                set_cell_tahoma_9(row.cells[1], "\n".join(packed_lines))
                # "Expiration date" en la misma fila (col 2) — Livemore y clientes especiales
                if exp_lines and len(row.cells) > 3:
                    label2 = row.cells[2].text.strip().lower()
                    if ("expir" in label2 or "best before" in label2) and exp_lines:
                        set_cell_tahoma_9(row.cells[3], "\n".join(exp_lines))

            elif "production" in label and "name" not in label:
                set_cell_tahoma_9(row.cells[1], "\n".join(packed_lines))

            elif "quantity per date" in label or "qty per" in label:
                set_cell_tahoma_9(row.cells[1], "\n".join(qty_lines))

            elif ("expir" in label or "best before" in label) and exp_lines:
                set_cell_tahoma_9(row.cells[1], "\n".join(exp_lines))


def estilizar_nombre_archivo(embarque, po, producto):
    producto_fmt = re.sub(r"[^a-zA-Z0-9]+", "_", producto.strip())[:40].strip("_")
    po_clean     = re.sub(r'[^0-9A-Za-z]', '', str(po))
    
    # PARCHE 5: Solo agregar el tag PO si realmente existe un número válido
    if po_clean and po_clean.lower() not in ("spo", "sinpo", "na", "none", ""):
        return f"COA_{embarque}_PO{po_clean}_{producto_fmt}.docx"
        
    # Si no hay PO, el nombre queda más limpio sin el "PO" fantasma
    return f"COA_{embarque}_{producto_fmt}.docx"
