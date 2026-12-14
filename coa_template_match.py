"""Helpers puros para autoselección de templates con lógica estricta."""

import os
import re
import unicodedata

def normalize_match_text(text):
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", text.lower()).strip()

def tokenize_match_text(text, ignore=None):
    ignore = ignore or set()
    return [tok for tok in normalize_match_text(text).split() if len(tok) > 2 and tok not in ignore]

def score_template_candidate(producto, cliente, path, ignore=None):
    """Asigna puntaje a un template. Bloquea falsos positivos y clientes exclusivos."""
    ignore = ignore or set()
    
    # 1. Ignorar palabras de corte/estado que confunden al algoritmo
    extra_ignore = {"sliced", "diced", "chunks", "halves", "whole", "crumble", 
                    "granillo", "iqf", "frozen", "organic", "conventional"}
    full_ignore = ignore.union(extra_ignore)

    filename = os.path.basename(path)
    folder = os.path.dirname(path)
    
    fname_n = normalize_match_text(filename)
    folder_n = normalize_match_text(folder)
    prod_n = normalize_match_text(producto)
    cliente_n = normalize_match_text(cliente)

    score = 0
    
    # Coincidencia exacta de nombre de producto suma muchísimos puntos
    if prod_n and prod_n in fname_n:
        score += 20
        
    prod_tokens = tokenize_match_text(producto, full_ignore)
    for tok in prod_tokens:
        if tok in fname_n:
            score += 5
        elif tok in folder_n:
            score += 2

    cliente_tokens = tokenize_match_text(cliente, full_ignore)
    for tok in cliente_tokens:
        if tok in folder_n:
            score += 5
        elif tok in fname_n:
            score += 2

    # ---------------------------------------------------------
    # REGLA 1: MURO DE CONTENCIÓN DE CLIENTES EXCLUSIVOS
    # ---------------------------------------------------------
    clientes_exclusivos = ["camerican", "trader joe", "livemore", "inabata", "woolworths", "vlm"]
    
    for excl in clientes_exclusivos:
        # Si la carpeta o el archivo de la plantilla son de un cliente exclusivo...
        if excl in folder_n or excl in fname_n:
            # ...pero el cliente real del PDF NO es ese cliente
            if excl not in cliente_n:
                score -= 500  # Castigo letal. Jamás lo elegirá.

    # ---------------------------------------------------------
    # REGLA 2: BLINDAJE DE MIXES VS FRUTA PURA
    # ---------------------------------------------------------
    # Le enseñamos al código todas las formas en que se puede llamar un mix
    palabras_mix = ["mix", "blend", "medley", "triple", "four", "five", "fiesta", "tropical"]
    es_prod_mix = any(kw in prod_n for kw in palabras_mix)
    
    es_template_mix = "mix" in fname_n or "blend" in fname_n
    
    if es_template_mix and not es_prod_mix:
        score -= 500  # Ej: El template es Mix, pero el producto es "Sliced Peaches". ¡Bloqueado!
        
    if es_prod_mix and not es_template_mix:
        score -= 10   # Si es un mix (Triple Berry) pero la plantilla no dice mix, le bajamos prioridad.

    # ---------------------------------------------------------
    # REGLA 3: DESEMPATE
    # ---------------------------------------------------------
    if "template" in fname_n:
        score += 1

    return score
