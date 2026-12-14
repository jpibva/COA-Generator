"""Detección de cliente, tipo de producto y formatos (micro y calidad)."""

import unicodedata

from coa_config import config
from coa_formats import DEFAULT_BRAND_MAP, DEFAULT_CLIENT_MAP
from coa_storage import normalize_product_name


CAMERICAN_QUALITY_OPTION = "* Plantilla (Camerican) *"


def _fold(text):
    """Minúsculas y sin tildes: 'Arándano' -> 'arandano', 'Piña' -> 'pina'."""
    text = unicodedata.normalize("NFKD", text or "")
    return "".join(ch for ch in text if not unicodedata.combining(ch)).lower()


def _resolve_format_name(nombre, disponibles):
    """Busca un formato por nombre ignorando tildes/espacios: exacto primero, luego prefijo."""
    clave = _fold(nombre).replace(" ", "")
    disponibles = list(disponibles)
    for cand in disponibles:
        if _fold(cand).replace(" ", "") == clave:
            return cand
    for cand in disponibles:
        if _fold(cand).replace(" ", "").startswith(clave[:6]):
            return cand
    return None


def _normalizar_producto(nombre):
    return normalize_product_name(nombre)


# ============================================================
# FUNCIONES GENERALES
# ============================================================

def is_organic(product_name):
    return any(kw in product_name.lower() for kw in ['organic', 'orgánico', 'org.'])


def is_special_customer(customer_name):
    if not customer_name:
        return False
    lower = customer_name.lower()
    return any(c in lower for c in ['inabata', 'sun-in', 'sun in', 'hanmi'])


def is_camerican(cliente):
    """Detecta si el cliente es Camerican."""
    return "camerican" in (cliente or "").lower()


def is_livemore(cliente, producto_formato=""):
    """Detecta si es un COA de Livemore."""
    if not cliente:
        return False
    return "livemore" in cliente.lower() or "livemore" in producto_formato.lower()


# ============================================================
# INTERFAZ PRINCIPAL
# ============================================================

# Mapa cliente → formato microbiologico
# Cada entrada: (keyword_en_cliente_o_producto, formato)
def _detect_micro_format(cliente, producto=""):
    """Detecta formato micro priorizando marcas/productos específicos antes que clientes generales."""
    cliente_low  = (cliente  or '').lower()
    producto_low = (producto or '').lower()

    # 1. Filtros ultra específicos (¡Tienen prioridad máxima!)
    if "great value" in producto_low or "great value" in cliente_low:
        return "VLM Great Value"
    if "trader joe" in cliente_low or "trader joe" in producto_low:
        return "Trader Joe's"
    if "livemore" in cliente_low or "livemore" in producto_low:
        return "Livemore"
    if "camerican" in cliente_low or "camerican" in producto_low:
        return "Camerican"

    def _resolve(fmt_name):
        return _resolve_format_name(fmt_name, config.get('micro_formats', {})) or fmt_name

    # 2. Buscar por MARCA en el producto primero (es más específico que el cliente)
    for entry in config.get('brand_map', DEFAULT_BRAND_MAP):
        if entry['keyword'].lower() in producto_low:
            return _resolve(entry['formato'])

    # 3. Buscar por CLIENTE general solo si no encontró marcas
    for entry in config.get('client_map', DEFAULT_CLIENT_MAP):
        if entry['keyword'].lower() in cliente_low:
            return _resolve(entry['formato'])

    # 4. Fallback por defecto
    micro_keys = list(config.get('micro_formats', {}).keys())
    return micro_keys[0] if micro_keys else ''


# Mapa de palabras clave para auto-deteccion de formato de calidad
QUALITY_KEYWORDS = {
    "Arandano":           ["blueberr", "arandano"],
    "Frutilla":           ["strawberr", "frutilla"],
    "Cereza":             ["cherr", "cereza"],
    "Mora":               ["blackberr", "mora"],
    "Mixes / Berries":    ["berry blend", "mixed berr", "triple berr", "berr blend"],
    "Frambuesa / Crumble":["raspberr crumble", "frambuesa crumble"],
    "Frambuesa":          ["raspberr", "frambuesa"],
    "Mango":              ["mango"],
    "Pina":               ["pineapple", "pina"],
    "Dragon Fruit":       ["dragon fruit", "pitahaya", "pitaya"],
    "Palta":              ["avocado", "palta"],
    "Banana":             ["banana", "platano"],
    "Durazno":            ["peach", "durazno", "nectarin"],
    "Arilos":             ["aril", "pomegranate", "granada"],
}


def _detect_quality_format(producto, cliente=""):
    """Detecta el formato de calidad relacionando el cliente/marca con el producto."""
    prod_low = (producto or "").lower()
    cli_low  = (cliente or "").lower()
    full_text = f"{cli_low} {prod_low}"

    # 1. Clientes / Marcas VLM (Great Value)
    if "vlm" in full_text or "great value" in full_text:
        if any(k in prod_low for k in ["mix", "blend", "berry", "triple", "medley"]):
            return "VLM Mix"
        elif any(k in prod_low for k in ["strawberr", "frutilla"]):
            return "VLM Frutilla"
        elif any(k in prod_low for k in ["blueberr", "arandano"]):
            return "VLM Arándano"
        elif any(k in prod_low for k in ["cherr", "cereza"]):
            return "VLM Cereza"
        elif any(k in prod_low for k in ["blackberr", "mora"]):
            return "VLM Mora"
        elif any(k in prod_low for k in ["raspberr", "frambuesa"]):
            return "VLM Frambuesa"

    # 2. Woodland Partners (WP) y Marcas asociadas
    wp_brands = ["woodland", "food lion", "bowl & basket", "shoprite", "hannaford", "nature's promise"]
    if any(b in full_text for b in wp_brands):
        if any(k in prod_low for k in ["mix", "blend", "berry", "triple"]): return "WP Mix"
        elif any(k in prod_low for k in ["strawberr", "frutilla"]):       return "WP Frutilla"
        elif any(k in prod_low for k in ["blueberr", "arandano"]):        return "WP Arándano"
        elif any(k in prod_low for k in ["cherr", "cereza"]):             return "WP Cereza"
        elif any(k in prod_low for k in ["blackberr", "mora"]):           return "WP Mora"
        elif any(k in prod_low for k in ["raspberr", "frambuesa"]):       return "WP Frambuesa"

    # 3. Woolworths / Macro (WW)
    if any(b in full_text for b in ["woolworths", "macro"]):
        if any(k in prod_low for k in ["mix", "blend", "berry"]):         return "WW Mix"
        elif any(k in prod_low for k in ["strawberr", "frutilla"]):       return "WW Frutilla"
        elif any(k in prod_low for k in ["blueberr", "arandano"]):        return "WW Arándano"

    # 4. Livemore Mix
    if "livemore" in full_text and any(k in prod_low for k in ["mix", "blend", "berry"]):
        return "Livemore Mix"

    # 5. Detección genérica por tipo de fruta
    for fmt_name, kws in sorted(QUALITY_KEYWORDS.items(), key=lambda x: -max(len(k) for k in x[1])):
        for kw in kws:
            if kw in _fold(prod_low):
                return _resolve_format_name(fmt_name, config.get('quality_formats', {})) or fmt_name

    quality_keys = list(config.get('quality_formats', {}).keys())
    return quality_keys[0] if quality_keys else ''



# ============================================================
# ALIAS DE CLIENTES
# ============================================================

def _clave_cliente(nombre):
    return " ".join("".join(ch if ch.isalnum() else " " for ch in _fold(nombre)).split())


def canonical_client(nombre):
    """
    Nombre canónico del cliente según la tabla de alias de Configuración.
    Se usa para las claves de historiales y plantillas aprendidas; el COA sigue
    mostrando el nombre que trae el packing list.
    """
    clave = _clave_cliente(nombre)
    if not clave:
        return nombre or ""
    for entry in config.get("client_aliases", []):
        alias = _clave_cliente(entry.get("alias", ""))
        if alias and (clave == alias or clave.startswith(alias + " ")):
            return entry.get("canonico", "").strip() or nombre
    return nombre
