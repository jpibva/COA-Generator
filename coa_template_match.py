"""Helpers puros para autoselección de templates con lógica estricta."""

import os
import re
import unicodedata
from difflib import SequenceMatcher

# Familias de fruta: raíz en inglés/español. Sirven para detectar mixes y para exigir
# que la plantilla sea de la misma fruta que el producto.
FRUIT_FAMILIES = {
    "frutilla":   ["strawberr", "strawberi", "frutilla", "fresa"],
    "arandano":   ["blueberr", "blueberi", "arandano"],
    "frambuesa":  ["raspberr", "raspberi", "frambuesa"],
    "mora":       ["blackberr", "blackberi", "mora", "zarzamora"],
    "cereza":     ["cherr", "cereza", "guinda"],
    "mango":      ["mango"],
    "pina":       ["pineapple", "pina", "anana"],
    "durazno":    ["peach", "durazno", "nectarin"],
    "palta":      ["avocado", "palta", "guacamole"],
    "banana":     ["banana", "platano"],
    "pitahaya":   ["dragon", "pitahaya", "pitaya"],
    "granada":    ["aril", "pomegranate", "granada"],
    "uva":        ["grape", "uva"],
    "kiwi":       ["kiwi"],
    "manzana":    ["apple", "manzana"],
    "cranberry":  ["cranberr", "cranberi", "arandano rojo"],
}

MIX_KEYWORDS = ["mix", "blend", "medley", "triple", "fiesta", "tropical",
                "mixed", "assorted", "variety", "four berry", "five berry"]
MIX_CONNECTORS = [" & ", " and ", " + ", " con ", " / ", " with ", " y "]

CLIENTES_EXCLUSIVOS = ["camerican", "trader joe", "livemore", "inabata", "woolworths", "vlm"]

# Palabras de corte/estado/empaque que confunden al algoritmo
EXTRA_IGNORE = {"sliced", "diced", "chunks", "halves", "whole", "crumble", "granillo",
                "iqf", "frozen", "organic", "conventional", "template", "docx",
                "bag", "box", "case", "pack", "premium", "select", "fresh"}


def normalize_match_text(text):
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", text.lower()).strip()


def tokenize_match_text(text, ignore=None):
    ignore = ignore or set()
    return [tok for tok in normalize_match_text(text).split() if len(tok) > 2 and tok not in ignore]


def _fuzzy_in(token, words, threshold=0.75):
    """True si `token` aparece tal cual o casi igual (typos) en la lista de palabras."""
    if any(token in w or w in token for w in words if len(w) > 3):
        return True
    if len(token) < 5:
        return False
    return any(SequenceMatcher(None, token, w).ratio() >= threshold for w in words if len(w) >= 4)


def fruit_families(text):
    """Conjunto de familias de fruta presentes en el texto (tolera typos tipo 'strawberies')."""
    norm = normalize_match_text(text)
    words = norm.split()
    found = set()
    for fam, stems in FRUIT_FAMILIES.items():
        for stem in stems:
            if " " in stem:
                if stem in norm:
                    found.add(fam)
                    break
            elif any(w.startswith(stem) or (len(stem) >= 5 and SequenceMatcher(None, stem, w[:len(stem)]).ratio() >= 0.85)
                     for w in words):
                found.add(fam)
                break
    return found


def is_mix_text(text):
    """Mix si tiene palabra clave, conector entre frutas o 2+ familias de fruta."""
    low = " " + (text or "").lower() + " "
    norm = " " + normalize_match_text(text) + " "
    words = norm.split()
    if any(f" {kw} " in norm for kw in MIX_KEYWORDS) or any(w.startswith(("mix", "blend")) for w in words):
        return True
    familias = fruit_families(text)
    if len(familias) >= 2:
        return True
    if familias and any(c in low for c in MIX_CONNECTORS):
        partes = re.split("|".join(re.escape(c) for c in MIX_CONNECTORS), low)
        return sum(1 for p in partes if fruit_families(p)) >= 2
    return False


def _template_is_mix(fname_n):
    return "mix" in fname_n.split() or "blend" in fname_n.split() or "medley" in fname_n.split() \
        or any(w.startswith("mix") for w in fname_n.split()) or len(fruit_families(fname_n)) >= 2


def score_template_candidate(producto, cliente, path, ignore=None):
    """Asigna puntaje a un template. Bloquea falsos positivos, mixes y clientes exclusivos."""
    ignore = ignore or set()
    full_ignore = set(ignore) | EXTRA_IGNORE

    filename = os.path.splitext(os.path.basename(path))[0]
    folder = os.path.dirname(path)

    fname_n = normalize_match_text(filename)
    folder_n = normalize_match_text(folder)
    prod_n = normalize_match_text(producto)
    cliente_n = normalize_match_text(cliente)
    fname_words = fname_n.split()
    folder_words = folder_n.split()

    score = 0

    # Coincidencia exacta del nombre de producto
    if prod_n and prod_n in fname_n:
        score += 20

    prod_tokens = tokenize_match_text(producto, full_ignore)
    for tok in prod_tokens:
        if tok in fname_n:
            score += 5
        elif _fuzzy_in(tok, fname_words):
            score += 4          # typo: 'strawberies' ~ 'strawberry'
        elif tok in folder_n:
            score += 2

    cliente_tokens = tokenize_match_text(cliente, full_ignore)
    for tok in cliente_tokens:
        if tok in folder_n:
            score += 5
        elif tok in fname_n:
            score += 2
        elif _fuzzy_in(tok, folder_words + fname_words, threshold=0.88):
            score += 2

    # REGLA 1: clientes exclusivos — jamás usar la plantilla de otro cliente
    for excl in CLIENTES_EXCLUSIVOS:
        if (excl in folder_n or excl in fname_n) and excl not in cliente_n:
            score -= 500

    # REGLA 2: mix vs fruta pura
    es_prod_mix = is_mix_text(producto)
    es_template_mix = _template_is_mix(fname_n)
    if es_template_mix and not es_prod_mix:
        score -= 500        # fruta pura nunca toma una plantilla de mix
    if es_prod_mix and not es_template_mix:
        score -= 10         # un mix prefiere plantilla de mix

    # REGLA 3: la fruta debe coincidir (solo fruta pura; los mixes ya se tratan arriba)
    fam_prod = fruit_families(producto)
    fam_tpl = fruit_families(fname_n)
    if fam_prod and not es_prod_mix:
        if fam_tpl and not (fam_prod & fam_tpl):
            score -= 200    # plantilla de otra fruta
        elif not fam_tpl:
            score -= 15     # plantilla sin fruta reconocible en el nombre

    # REGLA 4: desempate
    if "template" in fname_n:
        score += 1

    return score
