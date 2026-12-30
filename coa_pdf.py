"""Extracción de datos desde el packing list en PDF."""

import re

import pdfplumber


def detect_palletized(text):
    """Detecta tipo de carga desde texto del PDF. Devuelve 'pallet', 'floor' o 'slipsheet'."""
    if not text:
        return None
    t = text.strip().lower()
    if any(k in t for k in ["slip sheet", "s. sheet", "s sheet", "slipsheet"]):
        return "slipsheet"
    if any(k in t for k in ["floor", "a piso", "floored"]):
        return "floor"
    if "pallet" in t:
        return "pallet"
    return None


def format_shipment_number(raw):
    if not raw: return "SIN_EMBARQUE"
    numeric = re.sub(r'\D', '', raw)
    return f"E-{numeric.zfill(5)}" if numeric else "SIN_EMBARQUE"


def _parse_pdf_number(txt):
    """
    Convierte números del PDF distinguiendo separador decimal y de miles.
    Soporta formato chileno/europeo (1.234,56) y US (1,234.56):
      '1.200' -> 1200   '1,200' -> 1200   '500,00' -> 500   '500.00' -> 500
      '1.234,5' -> 1234.5   '1,234.50' -> 1234.5   '12,5' -> 12.5
    Un único separador seguido de exactamente 3 dígitos se interpreta como miles.
    """
    t = re.sub(r"[^\d.,]", "", str(txt or ""))
    if not t:
        return 0.0
    if "." in t and "," in t:
        dec = "." if t.rfind(".") > t.rfind(",") else ","
        miles = "," if dec == "." else "."
        t = t.replace(miles, "").replace(dec, ".")
    elif "." in t or "," in t:
        sep = "." if "." in t else ","
        partes = t.split(sep)
        if len(partes) > 2 or len(partes[-1]) == 3:
            t = t.replace(sep, "")
        else:
            t = t.replace(sep, ".")
    try:
        return float(t)
    except ValueError:
        return 0.0


def _parse_pdf_boxes(txt):
    """Cantidad de cajas como texto entero ('500,00' -> '500', '1.200' -> '1200')."""
    return str(int(round(_parse_pdf_number(txt))))


def _parse_pdf_weight(txt):
    """Peso como texto con punto decimal ('1.234,56' -> '1234.56')."""
    val = _parse_pdf_number(txt)
    return f"{val:.2f}".rstrip("0").rstrip(".") if val % 1 else str(int(val))


# Fila de un lote: código, cajas, kilos netos, kilos brutos, producción y (a veces) vencimiento.
# El código puede traer letras (12316VAL): se reconoce por su lugar en la fila, no por su forma.
FILA_LOTE = re.compile(
    r"^[ \t]*(?P<lote>(?=\S*\d)[A-Z0-9][A-Z0-9/._-]*(?:[ \t][A-Z]{1,5})?)[ \t]+(?P<cajas>\d[\d,.]*)[ \t]+(?P<neto>\d[\d,.]*)"
    r"[ \t]+(?P<bruto>\d[\d,.]*)[ \t]+(?P<prod>\d{1,2}[/-]\d{1,2}[/-]\d{2,4})(?:[ \t]+(?P<venc>\d{1,2}[/-]\d{1,2}[/-]\d{2,4}))?",
    re.MULTILINE)


def base_lote(lote):
    """Lote sin el número de sub-lote: 63071-2 -> 63071. Los códigos con letras quedan completos."""
    m = re.fullmatch(r"(\d+)-\d+", str(lote).strip())
    return m.group(1) if m else str(lote).strip()


def _texto_por_posicion(page, tol=3):
    """Arma el texto de la página línea por línea según la posición de cada palabra.
    Algunos PL guardan el texto desordenado por dentro (productos y lotes mezclados);
    ordenar por altura y luego de izquierda a derecha los deja como se ven en pantalla."""
    palabras = page.extract_words(x_tolerance=2, y_tolerance=3, keep_blank_chars=False)
    if not palabras:
        return page.extract_text(x_tolerance=2, y_tolerance=3) or ""
    palabras.sort(key=lambda w: (w["top"], w["x0"]))
    lineas, actual, y_ref = [], [], None
    for w in palabras:
        if y_ref is None or abs(w["top"] - y_ref) <= tol:
            actual.append(w)
            y_ref = w["top"] if y_ref is None else y_ref
        else:
            lineas.append(actual)
            actual, y_ref = [w], w["top"]
    if actual:
        lineas.append(actual)
    texto = []
    for l in lineas:
        t = " ".join(w["text"] for w in sorted(l, key=lambda w: w["x0"]))
        # La "s" de "Kgs" partida en dos renglones se cuela en la fila de un lote, en cualquier posición:
        # 6.098,s40 / s2.116,80 / 1.780,80s / "1.780,80 s 2.116,80". Solo se limpia en filas que parten
        # con un número (lotes), para no tocar nombres de producto.
        if re.match(r"\d", t) or re.search(r"\d\d?[/-]\d\d?[/-]\d{4}", t) and re.match(r"[A-Z]*\d", t):
            t = re.sub(r"(?<![A-Za-z])s(?=[\d.,])", "", t)
            t = re.sub(r"(?<=[\d.,])s(?![A-Za-z])", "", t)
            t = re.sub(r"(?<=\s)s(?=\s)", "", t)
            t = re.sub(r"\s{2,}", " ", t)
        texto.append(t)
    return "\n".join(texto)


def extract_data_from_pdf(pdf_path):
    data = {"general_info": {}, "products": []}
    with pdfplumber.open(pdf_path) as pdf:
        full_text = ""
        for page in pdf.pages:
            full_text += _texto_por_posicion(page) + "\n"
        patterns = {
            "raw_embarque": r"(?:Boarding|Shipment|Embarque)\s*Nº?\s*([A-ZΕΝ\s-]*\d+)",
            "fecha_embarque": r"(?:Ex-Factory|Date|Fecha|Shipment Date)[:\s]+([0-9]{1,2}[-/][0-9]{1,2}[-/][0-9]{2,4})",
            "cliente":      r"Customer:\s*(.*?)(?:\n|Container)",
            "po":           r"PO\s*Number:\s*(\S+)",
            "contenedor":   r"Container\s*Number:\s*([^\n]+)",
            "sello":        r"Seal\s*Number:\s*([^\n]+)",

            "load_type":    r"(?:Load|Carga|Palletized|Tipo de carga)[:\s]+([^\n]+)",
        }
        for key, pattern in patterns.items():
            match = re.search(pattern, full_text, re.IGNORECASE)
            if match:
                data["general_info"][key] = match.group(1).strip()
        match_ex = re.search(r"Ex-Factory[:\s]+([0-9]{1,2}[-/][0-9]{1,2}[-/][0-9]{2,4})", full_text, re.IGNORECASE)
        if match_ex:
            data["general_info"]["fecha_embarque"] = match_ex.group(1).strip()        
        tp = re.search(r"Total\s*Packing\s*:?\s*([\d.,]+)", full_text, re.IGNORECASE)
        if tp:
            data["general_info"]["total_cajas_pl"] = _parse_pdf_boxes(tp.group(1))
        data["general_info"]["embarque"] = format_shipment_number(
            data["general_info"].get("raw_embarque", ""))

        # Detectar TODOS los códigos TZ (Ryan Recorder)
        tz_codes = re.findall(r"TZ\d+", full_text)
        if tz_codes:
            data["general_info"]["recorder"] = " - ".join(tz_codes)
        product_blocks = re.split(r'Product:', full_text, flags=re.IGNORECASE)
        for block in product_blocks[1:]:
            m = re.search(r'^\s*(.*?)\n', block)
            product_name = m.group(1).strip() if m else "Producto Desconocido"
            uw = re.search(r'Net\s*Weight\s*\(unit\).*?\n\s*([\d,.]+)\s*Kgs?\b', block, re.IGNORECASE | re.DOTALL)
            unit_weight = uw.group(1).replace(',', '.') if uw else "0"
            lots = []
            for match in FILA_LOTE.finditer(block):
                lots.append({
                    "producto":         product_name,
                    "lote":             match["lote"].replace(" ", ""),
                    "cantidad":         _parse_pdf_boxes(match["cajas"]),
                    "peso_neto_total":  _parse_pdf_weight(match["neto"]),
                    "peso_bruto_total": _parse_pdf_weight(match["bruto"]),
                    "fecha_produccion": match["prod"],
                    "peso_x_unidad":    unit_weight
                })
            if lots:
                data["products"].extend(lots)
    return data
