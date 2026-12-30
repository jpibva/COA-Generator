"""COA nuevo — base de fichas técnicas, asignación producto→ficha y reglas.

Todo vive en la carpeta COA3 junto al programa:
  specs_db.json        fichas técnicas leídas de los PDF (+ specs de las plantillas antiguas)
  mapeo_productos.json producto del PL -> código de ficha (se elige una sola vez)
  reglas.json          prioridad de specs, excepciones, planes de muestreo, textos
  ajustes.json         firma, logos, dirección, carpeta de fichas
"""
from __future__ import annotations

import copy
import math
import json
import os
import re
import unicodedata
from datetime import datetime

from coa_storage import APP_DIR

DIR = os.path.join(APP_DIR, "COA3")
IMG_DIR = os.path.join(DIR, "imagenes")
F_SPECS = os.path.join(DIR, "specs_db.json")
F_MAPEO = os.path.join(DIR, "mapeo_productos.json")
F_REGLAS = os.path.join(DIR, "reglas.json")
F_AJUSTES = os.path.join(DIR, "ajustes.json")
F_EXCEL = os.path.join(DIR, "Base_Fichas.xlsx")   # base maestra editable

PEST_MRL = "Chemical pesticide residues comply with the MRLs of the destination market."
PEST_FREE = "Product free from chemical residues."

REGLAS_DEFAULT = {
    # De dónde sale la especificación micro cuando la ficha y la plantilla antigua difieren:
    #   "ficha"        -> manda la ficha técnica vigente (documento controlado). Recomendado.
    #   "plantilla"    -> manda la plantilla antigua del cliente.
    #   "mas_estricta" -> la más exigente de las dos.
    "prioridad_micro": "ficha",
    # Excepciones puntuales. cliente: palabra contenida en el nombre del cliente ("*" = todos)
    # ficha: código de ficha o "*"; parametro: clave estándar (tpc, coliforms, ecoli, yeast, mold, ...)
    "excepciones": [
        {"cliente": "woolworths", "ficha": "*", "parametro": "ecoli", "spec": "<10 cfu/g",
         "nota": "El laboratorio informa <10 (decisión QA 16-12-2026)"},
    ],
    # Planes de muestreo por formato micro (parámetros n1-n5)
    "planes_muestreo": {
        "VLM Great Value": {
            "TPC": {"m": "≤10,000", "M": ">100,000", "c": "3"},
            "Coliforms": {"m": "≤100", "M": ">1,000", "c": "2"},
            "Ecoli": {"m": "≤10", "M": ">10", "c": "0"},
            "Mold": {"m": "≤1,000", "M": ">10,000", "c": "2"},
            "Yeast": {"m": "≤1,000", "M": ">10,000", "c": "2"},
            "Listeria": {"m": "ND/125 g", "M": "Positive/125 g", "c": "n=5, c=0"},
            "Salmonella": {"m": "ND/750 g", "M": "Positive/750 g", "c": "n=30, c=0"},
        }
    },
    # Declaración de pesticidas: orgánicos y clientes listados -> "free"; resto -> MRL
    "pesticidas_free_clientes": ["livemore"],
    "texto_pesticidas_mrl": PEST_MRL,
    "texto_pesticidas_free": PEST_FREE,
    "organoleptico": [
        ["Colour", "Typical of mature fruit."],
        ["Flavour and aroma", "Good flavour and aroma, typical of the fruit."],
        ["Texture", "Firm, not soft after defrosting."],
    ],
    "vida_util_meses": 24,
    # Parámetros micro que se agregan al COA según cliente y producto (además del formato micro).
    # productos: basta que el nombre contenga una de esas palabras; excluir: si contiene alguna, no se agrega.
    "parametros_extra": [
        {"cliente": "vlm", "productos": ["strawberr", "raspberr", "blackberr", "blueberr", "berry", "berries",
                                         "mix", "medley", "blend"],
         "excluir": [], "clave": "HepA", "nombre": "Hepatitis A", "clave_std": "hepa",
         "spec": "Negative in 25 g", "resultado": "Negative"},
        {"cliente": "vlm", "productos": ["strawberr", "raspberr", "blackberr", "blueberr", "berry", "berries",
                                         "mix", "medley", "blend"],
         "excluir": [], "clave": "Norovirus", "nombre": "Norovirus", "clave_std": "noro",
         "spec": "Negative in 25 g", "resultado": "Negative"},
    ],
}

AJUSTES_DEFAULT = {
    "firmante": "Víctor Jiménez Riquelme",
    "cargo": "FS&QA Manager",
    "firma_img": "",
    "logo_img": "",
    # Logo por cliente: si el nombre del cliente contiene la palabra, se usa ese logo
    "logos_cliente": [{"cliente": "inabata", "logo": ""}],
    "empresa": "Valle Frío SpA",
    "direccion": "San Manuel, Parcela 2, Guaico Centro, Romeral, Curicó – Chile",
    "carpeta_fichas": r"G:\Mi unidad\3. Proyectos\COAS SPECS",
    "carpeta_salida": r"G:\Mi unidad\1. CoAs\1. EXPORTACIÓN",
    "carpeta_por_cliente": {},
    "mostrar_rangos_fechas": False,
    # Control documental del formato COA (lo asigna Control Documental; vacío = no se imprime)
    "doc_codigo": "", "doc_version": "", "doc_revision": "", "doc_vigencia": "",   # Production / Best before en el recuadro del producto
    "color_principal": "16324F",
    "color_suave": "EEF3F8",
    "formato_word": True,
    "formato_pdf": True,
}

# Cliente -> carpetas de fichas donde buscar primero (sugerencias)
CLIENTE_MARCAS = {
    "camerican": ["amazon", "happy belly", "estandar"],
    "woodland": ["wakefern", "bowl", "whole some pantry", "wholesome", "nature", "food lion", "hannaford"],
    "vlm": ["great value", "james farms", "sysco", "lidl"],
    "woolworths": ["woolworths"],
    "trader": ["trader joe"],
    "kobe": ["kobe bussan"],
    "livemore": ["livemore", "amazon cups"],
    "inabata": ["estandar"],
}
MARCAS_EN_PRODUCTO = ["great value", "happy belly", "amazon", "bowl", "basket", "wholesome", "trader joe",
                      "lidl", "sysco", "james farm", "hannaford", "food lion", "taeq", "qualita", "seiyu",
                      "preserved harvest", "livemore", "nature"]

PREFIJO_FRUTA = [
    ("strawberr", "FT"), ("blueberr", "AR"), ("raspberr", "FB"), ("blackberr", "MR"), ("cherr", "CR"),
    ("mango", "MG"), ("pineapple", "PI"), ("peach", "DR"), ("banana", "BN"), ("avocado", "AV"),
    ("dragon", "DF"), ("pitaya", "DF"), ("aril", "GR"), ("pomegran", "GR"), ("grape", "UV"),
    ("kiwi", "KWS"), ("melon", "ML"), ("papaya", "PA"), ("boysen", "BO"), ("cranberr", "CRA"),
]
PALABRAS_MEZCLA = ["mix", "medley", "blend", "smoothie", "triple", "salad", "explosion", "tango", "fiesta"]


def ruta_img(p):
    """Rutas de imágenes guardadas relativas a la carpeta COA3 (portables entre PCs)."""
    if not p:
        return ""
    return p if os.path.isabs(p) else os.path.join(DIR, p)


def fold(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s.lower()).strip()


def clave_producto(producto):
    return re.sub(r"[^a-z0-9]+", " ", fold(producto)).strip()


def _leer(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return copy.deepcopy(default)


def _guardar(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


class Store:
    """Acceso a la base de fichas, mapeos, reglas y ajustes."""

    def __init__(self):
        self.recargar()

    def recargar(self):
        db = _leer(F_SPECS, {"fichas": [], "plantillas": [], "actualizado": ""})
        self.aviso_excel = ""
        if os.path.exists(F_EXCEL):
            mtime = os.path.getmtime(F_EXCEL)
            if db.get("excel_mtime") != mtime:
                # El Excel cambió (o es la primera vez): se lee y se deja en caché para abrir rápido
                try:
                    fichas, plantillas = leer_excel(F_EXCEL)
                    db = {"fichas": fichas, "plantillas": plantillas or db.get("plantillas", []),
                          "actualizado": datetime.fromtimestamp(mtime).strftime("%d-%m-%Y %H:%M"),
                          "excel_mtime": mtime}
                    _guardar(F_SPECS, db)
                except Exception as e:  # Excel abierto/dañado: seguir con la última copia buena
                    self.aviso_excel = f"No se pudo leer Base_Fichas.xlsx ({e}); se usa la última copia."
        self.fichas = {f["codigo"]: f for f in db.get("fichas", []) if f.get("codigo")}
        self.plantillas = db.get("plantillas", [])
        self.actualizado = db.get("actualizado", "")
        self.mapeo = _leer(F_MAPEO, {})
        reglas = _leer(F_REGLAS, REGLAS_DEFAULT)
        for k, v in REGLAS_DEFAULT.items():
            reglas.setdefault(k, copy.deepcopy(v))
        self.reglas = reglas
        aj = _leer(F_AJUSTES, AJUSTES_DEFAULT)
        for k, v in AJUSTES_DEFAULT.items():
            aj.setdefault(k, copy.deepcopy(v))
        self.ajustes = aj

    # ---------------------------------------------------------------- guardar
    def guardar_db(self, excel=True):
        """Guarda la base. Con excel=True reescribe también Base_Fichas.xlsx (la base maestra).

        Devuelve "" si todo salió bien o un mensaje si el Excel no se pudo escribir (p. ej. está abierto).
        """
        aviso = ""
        mtime = None
        for f in self.fichas.values():   # una sola forma: parámetro + límite tal cual se imprime
            ed = f.pop("limites_editados", {}) or {}
            if ed or any(d.get("clave") or d.get("fruta") or d.get("detalle") for d in f.get("defectos", [])):
                prev = {d.get("parametro"): d for d in f.get("defectos", [])}
                f["defectos"] = [{"clave": "", "parametro": d["parametro"], "parametro_original": d["parametro"],
                                  "fruta": "", "detalle": "", "limite": ed.get(d["parametro"], d["limite"]),
                                  "revisar": "" if d["parametro"] in ed else prev.get(d["parametro"], {}).get("revisar", ""),
                                  "detalle_ficha": prev.get(d["parametro"], {}).get("detalle_ficha", "")}
                                 for d in defectos_para_coa(f)]
                for nombre, lim in ed.items():
                    if not any(d["parametro"] == nombre for d in f["defectos"]):
                        f["defectos"].append({"clave": "", "parametro": nombre, "parametro_original": nombre,
                                              "fruta": "", "detalle": "", "limite": lim})
        if excel:
            try:
                exportar_excel(self.fichas.values(), self.plantillas, F_EXCEL)
                mtime = os.path.getmtime(F_EXCEL)
            except PermissionError:
                aviso = "Base_Fichas.xlsx está abierto: el cambio quedó guardado, pero ciérralo para que se escriba."
            except Exception as e:
                aviso = f"No se pudo escribir Base_Fichas.xlsx: {e}"
        _guardar(F_SPECS, {"fichas": sorted(self.fichas.values(), key=lambda f: f["codigo"]),
                           "plantillas": self.plantillas,
                           "actualizado": self.actualizado,
                           "excel_mtime": mtime if mtime else _leer(F_SPECS, {}).get("excel_mtime")})
        return aviso

    def guardar_mapeo(self):
        _guardar(F_MAPEO, self.mapeo)

    def guardar_reglas(self):
        _guardar(F_REGLAS, self.reglas)

    def guardar_ajustes(self):
        _guardar(F_AJUSTES, self.ajustes)

    # ---------------------------------------------------------------- mapeo
    def ficha_de(self, producto):
        cod = self.mapeo.get(clave_producto(producto))
        return self.fichas.get(cod) if cod else None

    def asignar(self, producto, codigo):
        self.mapeo[clave_producto(producto)] = codigo
        self.guardar_mapeo()

    def quitar(self, producto_clave):
        self.mapeo.pop(producto_clave, None)
        self.guardar_mapeo()

    # ---------------------------------------------------------------- sugerencias
    def sugerir(self, cliente, producto, limite=40):
        """Fichas ordenadas de más a menos probable para un producto del PL."""
        cli, prod = fold(cliente), fold(producto)
        organico = bool(re.search(r"\borg(anic|\.)", prod))
        marcas_cli = next((v for k, v in CLIENTE_MARCAS.items() if k in cli), [])
        marcas_prod = [m for m in MARCAS_EN_PRODUCTO if m in prod]
        prefijos = [p for k, p in PREFIJO_FRUTA if k in prod]
        es_mezcla = any(w in prod for w in PALABRAS_MEZCLA) or len(set(prefijos)) > 1
        tok_prod = set(re.findall(r"[a-z]{3,}", prod))
        envase = set(re.findall(r"(\d+(?:[.,]\d+)?)\s*(?:x\s*)?(\d+(?:[.,]\d+)?)?\s*(oz|kg|lb|g)\b", prod))
        out = []
        for f in self.fichas.values():
            nombre = fold(f.get("producto", "") + " " + os.path.basename(f.get("archivo", "")))
            carpeta = fold(f.get("archivo", ""))
            s = 0.0
            if marcas_prod and any(m in carpeta or m in nombre for m in marcas_prod):
                s += 8
            if marcas_cli and any(m in carpeta for m in marcas_cli):
                s += 5
            cod = f["codigo"]
            if es_mezcla:
                if cod.startswith(("MB", "MF")):
                    s += 4
            elif prefijos and any(cod.startswith(p) and not (p == "CR" and cod.startswith("CRA")) for p in prefijos):
                s += 6
            elif prefijos:
                s -= 6
            s += 3 if bool(f.get("organico")) == organico else -4
            comunes = tok_prod & set(re.findall(r"[a-z]{3,}", nombre))
            s += 0.7 * len(comunes)
            if ("slice" in prod) != ("slice" in nombre):
                s -= 2
            for n1, n2, u in envase:
                if re.search(rf"{re.escape(n1)}\s*(x\s*)?{re.escape(n2) if n2 else ''}\s*{u}", nombre):
                    s += 3
            if any(w in nombre for w in ("pulp", "juice", "jugo", "imperfect", "dirty", "grade b")):
                s -= 3
            out.append((s, f))
        out.sort(key=lambda x: (-x[0], x[1]["codigo"]))
        return [f for _, f in out[:limite]]

    # ---------------------------------------------------------------- reglas
    def _plantilla_de(self, cliente, ficha):
        """Plantilla antigua más parecida (mismo cliente, misma fruta, orgánico igual)."""
        cli = fold(cliente)
        cand = [p for p in self.plantillas if fold(p["cliente"]).split()[0] in cli]
        if not cand:
            return None
        cod = ficha["codigo"] if ficha else ""
        org = bool(ficha.get("organico")) if ficha else False

        def puntaje(p):
            s = 2 if bool(p.get("organico")) == org else 0
            pre = next((pp for k, pp in PREFIJO_FRUTA if k in fold(p["producto"])), "MB")
            if cod.startswith(pre):
                s += 3
            return s
        cand.sort(key=puntaje, reverse=True)
        return cand[0]

    def spec_micro(self, cliente, ficha, clave_std):
        """Devuelve (spec, origen) para un parámetro micro según las reglas."""
        from coa_fichas import NOMBRES_MICRO  # noqa: F401  (solo para documentar claves)
        cli = fold(cliente)
        cod = ficha["codigo"] if ficha else ""
        for exc in self.reglas.get("excepciones", []):
            c_ok = exc.get("cliente", "*") in ("*", "") or fold(exc["cliente"]) in cli
            f_ok = exc.get("ficha", "*") in ("*", "", cod)
            if c_ok and f_ok and exc.get("parametro") == clave_std:
                return exc.get("spec", ""), "Excepción: " + exc.get("nota", "")
        sf = spec_en_ficha(ficha, clave_std)
        pl = self._plantilla_de(cliente, ficha)
        sp = (pl or {}).get("micro", {}).get(clave_std, "")
        prio = self.reglas.get("prioridad_micro", "ficha")
        if prio == "plantilla" and sp:
            return sp, "Plantilla"
        if prio == "mas_estricta" and sf and sp:
            a, b = _valor(sf), _valor(sp)
            if a is not None and b is not None:
                return (sf, "Ficha (más estricta)") if a <= b else (sp, "Plantilla (más estricta)")
        if sf:
            return sf, "Ficha " + cod
        if sp:
            return sp, "Plantilla (la ficha no lo trae)"
        return "", ""

    def parametros_extra(self, cliente, producto):
        """Parámetros micro adicionales que aplican a este cliente/producto (ej. virus en berries VLM)."""
        cli, prod = fold(cliente), fold(producto)
        out = []
        for p in self.reglas.get("parametros_extra", []):
            c = fold(p.get("cliente", ""))
            if c not in ("", "*") and c not in cli:
                continue
            if p.get("productos") and not any(fold(k) in prod for k in p["productos"]):
                continue
            if any(fold(k) in prod for k in p.get("excluir", [])):
                continue
            out.append(p)
        return out

    def formato_completo(self, cliente, producto, formato):
        """El formato micro más los parámetros que una regla agrega a este cliente y producto.

        Es la lista que se muestra, se exige y se imprime: lo que sale en el COA siempre se vio en pantalla.
        """
        fmt = dict(formato or {})
        params = list(fmt.get("parametros", []))
        claves = {p["clave"] for p in params} | {clave_std_param(p) for p in params}
        for x in self.parametros_extra(cliente, producto) if params else []:
            if x["clave"] not in claves and x.get("clave_std") not in claves:
                params.append({"nombre": x["nombre"], "clave": x["clave"], "defecto": x.get("resultado", ""),
                               "spec": x.get("spec", ""), "ingresar": False, "n_series": False, "sinonimos": "",
                               "por_regla": True})
        fmt["parametros"] = params
        return fmt

    def texto_pesticidas(self, cliente, ficha, producto=""):
        cli = fold(cliente)
        org = bool(ficha and ficha.get("organico")) or bool(re.search(r"\borganic\b", fold(producto)))
        if org or any(fold(c) in cli for c in self.reglas.get("pesticidas_free_clientes", [])):
            return self.reglas.get("texto_pesticidas_free", PEST_FREE)
        return self.reglas.get("texto_pesticidas_mrl", PEST_MRL)

    def logo_para(self, cliente):
        cli = fold(cliente)
        for item in self.ajustes.get("logos_cliente", []):
            if item.get("cliente") and fold(item["cliente"]) in cli and item.get("logo"):
                return ruta_img(item["logo"])
        return ruta_img(self.ajustes.get("logo_img", ""))

    # ---------------------------------------------------------------- actualizar fichas
    def actualizar_desde_carpeta(self, carpeta, progreso=None, cancelar=None, solo_nuevas=True):
        """Lee los PDF vigentes de la carpeta (ignora obsoletos/word/proveedores).

        solo_nuevas=True: lee solo las fichas cuyo código no está en la base (segundos, no minutos).
        """
        from pathlib import Path

        from coa_fichas import CODIGO, leer_ficha
        excl = re.compile(r"obsolet|inactiv|pendiente|[\\/]word|en word|nutri|etiqueta|anexo|auditor|respaldo|"
                          r"proveedor|referencia|embalaje|aib|instructivo|flowchat|cuaderno|peruano", re.I)
        raiz = Path(carpeta)
        rutas = [p for p in raiz.rglob("*.pdf")
                 if not p.name.startswith("~$") and not excl.search(str(p.relative_to(raiz)))
                 and CODIGO.search(p.name)]
        if solo_nuevas:
            rutas = [p for p in rutas if CODIGO.search(p.name).group(1).upper() not in self.fichas]
        nuevas = {}
        for i, p in enumerate(rutas, 1):
            if cancelar and cancelar():
                break
            if progreso:
                progreso(i, len(rutas), p.name)
            f = leer_ficha(p, raiz)
            if f.get("codigo") and not f.get("error"):
                completar_ficha(f, p)
                nuevas[f["codigo"]] = f
        for f in nuevas.values():
            f["defectos"] = [dict(d, clave="", fruta="", detalle="") for d in defectos_para_coa(f)]
        self.fichas.update(nuevas)
        self.actualizado = datetime.now().strftime("%d-%m-%Y %H:%M")
        self.ultimo_aviso = self.guardar_db()
        return sorted(nuevas)


# ---------------------------------------------------------------- utilidades de fichas
ORGANO = re.compile(r"^(appearance|texture|flavou?r|aroma|colou?r description|taste|odou?r)", re.I)


def completar_ficha(f, ruta=None):
    if not f.get("producto") and ruta is not None:
        nombre = re.sub(r"^[0-9a-f]{8}-", "", os.path.splitext(os.path.basename(str(ruta)))[0])
        nombre = re.sub(r"^[A-Z]{2,3}\d{4}[_\s-]*", "", nombre).replace("_", " ")
        f["producto"] = re.sub(r"\s+", " ", nombre).strip()
    f["defectos"] = [d for d in f.get("defectos", []) if not ORGANO.match(d.get("parametro_original", ""))]
    return f


def spec_en_ficha(ficha, clave_std):
    if not ficha:
        return ""
    specs = {m.get("clave"): m.get("spec", "") for m in ficha.get("micro", []) if m.get("clave")}
    if clave_std in specs:
        return specs[clave_std]
    if clave_std in ("yeast", "mold") and "yeast_mold" in specs:
        return specs["yeast_mold"]
    if clave_std == "yeast_mold":
        return specs.get("yeast") or specs.get("mold") or ""
    if clave_std == "listeria":
        return specs.get("listeria_mono", "")
    if clave_std == "listeria_mono":
        return specs.get("listeria", "")
    if clave_std in ("noro_gi", "noro_gii"):
        return specs.get("noro", "")
    return ""


def _valor(spec):
    t = (spec or "").replace(" ", "")
    m = re.search(r"(\d{1,3}(?:[.,]\d{3})+|\d+(?:[.,]\d+)?)", t)
    if not m:
        return None
    n = m.group(1)
    if re.fullmatch(r"\d{1,3}(?:[.,]\d{3})+", n):
        return float(re.sub(r"[.,]", "", n))
    return float(n.replace(",", "."))


CLAVE_FORMATO = {  # clave del formato micro del programa -> clave estándar
    "TPC": "tpc", "Coliforms": "coliforms", "Ecoli": "ecoli", "Yeast": "yeast", "Mold": "mold",
    "YeastMold": "yeast_mold", "Staph": "saureus", "Salmonella": "salmonella", "Listeria": "listeria",
    "HepA": "hepa", "Norovirus": "noro", "NorovirusGI": "noro_gi", "NorovirusGII": "noro_gii",
    "STEC": "stec", "EcoliO157": "ecoli_o157",
}


def clave_std_param(param):
    """Clave estándar de un parámetro de formato micro del programa."""
    if param.get("clave") in CLAVE_FORMATO:
        k = CLAVE_FORMATO[param["clave"]]
        if k == "listeria" and "monocyt" in fold(param.get("nombre", "")):
            return "listeria_mono"
        return k
    from coa_fichas import NOMBRES_MICRO, canon
    return canon(param.get("nombre", ""), NOMBRES_MICRO)[0] or fold(param.get("clave", ""))


def defectos_para_coa(ficha):
    """Lista [{parametro, limite}] agrupando por parámetro estándar (mezclas: 'Fruta: límite; ...')."""
    if not ficha:
        return []
    orden, grupos = [], {}
    frutas = {(d.get("fruta") or "").strip().lower() for d in ficha.get("defectos", []) if d.get("fruta")}
    una_fruta = len(frutas) <= 1
    for d in ficha.get("defectos", []):
        clave = d.get("clave") or ""
        if clave in ("caliber",):
            continue
        nombre = d.get("parametro") or d.get("parametro_original")
        k = clave or nombre
        lim = re.sub(r"\s+", " ", d.get("limite", "")).strip()
        lim = re.sub(r"\s*/\s*Ningun[oa]\b", "", lim, flags=re.I)
        if not lim or re.fullmatch(r"n\.?\s*a\.?", lim, re.I):
            continue
        if k not in grupos:
            grupos[k] = {"parametro": nombre, "partes": []}
            orden.append(k)
        fruta = "" if una_fruta else (d.get("fruta") or "").strip()
        det = (d.get("detalle") or "").strip()
        if fruta:
            txt = f"{fruta.title()}: {lim}"
        elif det and clave == "stem" and len(grupos[k]["partes"]) >= 0 and len(det) < 70:
            txt = f"{lim} ({_corto(det)})"
        else:
            txt = lim
        if txt not in grupos[k]["partes"]:
            grupos[k]["partes"].append(txt)
    return [{"parametro": grupos[k]["parametro"], "limite": "; ".join(grupos[k]["partes"])} for k in orden]


def _corto(det):
    det = det.split(" / ")[0]
    return re.sub(r"\s+", " ", det).strip().rstrip(".")


def plantillas_desde_carpeta(carpeta):
    """Specs micro de las plantillas .docx antiguas (respaldo cuando la ficha no trae un parámetro)."""
    from pathlib import Path

    from coa_fichas import NOMBRES_MICRO, canon
    from coa_importar_plantillas import importar
    pls, _ = importar(Path(carpeta))
    out = []
    for p in pls:
        micro = {}
        for m in p.micro:
            clave = canon(m["parametro"], NOMBRES_MICRO)[0]
            if clave and m.get("spec"):
                micro.setdefault(clave, m["spec"])
        out.append({"cliente": p.cliente, "producto": p.producto, "organico": p.organico, "micro": micro})
    return out


# ---------------------------------------------------------------- Excel maestro
HOJA_INFO = [
    "BASE DE FICHAS TÉCNICAS — COA nuevo",
    "",
    "Este Excel es la base maestra: el programa lo lee al iniciar (solo si cambió) y lo usa para todos los COA.",
    "Puedes corregir límites, agregar fichas o parámetros directamente aquí. Guarda y cierra antes de usar el programa.",
    "",
    "Hoja Fichas: una fila por ficha (Código único). Orgánico: Sí / No.",
    "Hoja Defectos: una fila por parámetro. El Orden define cómo aparecen en el COA. Límite = texto tal cual se imprime.",
    "  Columna Revisar: filas que conviene mirar (lectura automática dudosa). Filtra por ella, corrige el Límite",
    "  mirando la columna 'Detalle en la ficha' y borra el texto de Revisar cuando esté OK.",
    "Hoja Micro: Clave = nombre estándar (tpc, coliforms, ecoli, saureus, yeast, mold, yeast_mold, salmonella,",
    "            listeria, listeria_mono, hepa, noro, stec). Especificación = texto de la ficha.",
    "Hoja Plantillas_Micro: specs de las plantillas antiguas; solo se usan si la ficha no trae el parámetro.",
    "",
    "Para fichas nuevas: deja el PDF en la carpeta de fichas y usa 'Agregar fichas nuevas' en el programa,",
    "o escribe las filas a mano aquí.",
]


def exportar_excel(fichas, plantillas, ruta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    info = wb.active
    info.title = "Leeme"
    for i, linea in enumerate(HOJA_INFO, 1):
        info.cell(row=i, column=1, value=linea).font = Font(bold=(i == 1), size=12 if i == 1 else 10)
    info.column_dimensions["A"].width = 120
    hojas = {
        "Fichas": ["Código", "Producto", "Carpeta / marca", "Orgánico", "Revisión", "Brix", "pH", "Archivo PDF"],
        "Defectos": ["Código", "Orden", "Parámetro", "Límite", "Revisar", "Detalle en la ficha (referencia)"],
        "Micro": ["Código", "Clave", "Parámetro", "Especificación"],
        "Plantillas_Micro": ["Cliente", "Producto", "Orgánico", "Clave", "Especificación"],
    }
    ws = {}
    for nombre, cab in hojas.items():
        w = wb.create_sheet(nombre)
        w.append(cab)
        ws[nombre] = w
    for f in sorted(fichas, key=lambda x: x["codigo"]):
        carpeta = re.split(r"[\\/]", f.get("archivo", ""))[0]
        ws["Fichas"].append([f["codigo"], f.get("producto", ""), f.get("marca") or carpeta,
                             "Sí" if f.get("organico") else "No", f.get("revision", ""), f.get("brix", ""),
                             f.get("ph", ""), f.get("archivo", "")])
        editados = f.get("limites_editados", {})
        extra = {d.get("parametro"): d for d in f.get("defectos", [])}
        for i, d in enumerate(defectos_para_coa(f), 1):
            e = extra.get(d["parametro"], {})
            ws["Defectos"].append([f["codigo"], i, d["parametro"], editados.get(d["parametro"], d["limite"]),
                                   e.get("revisar", ""), e.get("detalle_ficha", "")])
        vistos = set()
        for m in f.get("micro", []):
            k = m.get("clave") or ""
            if (k, m.get("spec")) in vistos:
                continue
            vistos.add((k, m.get("spec")))
            ws["Micro"].append([f["codigo"], k, m.get("parametro") or m.get("parametro_original", ""),
                                m.get("spec", "")])
    for p in plantillas or []:
        for k, v in p.get("micro", {}).items():
            ws["Plantillas_Micro"].append([p["cliente"], p["producto"], "Sí" if p.get("organico") else "No", k, v])
    azul = PatternFill("solid", fgColor="16324F")
    anchos = {"Fichas": [10, 45, 32, 9, 15, 10, 10, 60], "Defectos": [10, 7, 34, 60, 30, 70],
              "Micro": [10, 14, 30, 45], "Plantillas_Micro": [14, 34, 9, 14, 30]}
    for nombre, w in ws.items():
        for c in w[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = azul
        w.freeze_panes = "A2"
        w.auto_filter.ref = w.dimensions
        for i, a in enumerate(anchos[nombre]):
            w.column_dimensions[chr(65 + i)].width = a
        for fila in w.iter_rows(min_row=2):
            for c in fila:
                c.alignment = Alignment(vertical="top", wrap_text=nombre == "Defectos")
    tmp = ruta + ".tmp.xlsx"
    wb.save(tmp)
    os.replace(tmp, ruta)


def leer_excel(ruta):
    """Lee Base_Fichas.xlsx -> (lista de fichas, lista de plantillas)."""
    from openpyxl import load_workbook
    wb = load_workbook(ruta, read_only=True, data_only=True)

    def filas(nombre):
        if nombre not in wb.sheetnames:
            return []
        it = wb[nombre].iter_rows(values_only=True)
        next(it, None)
        return [["" if v is None else str(v).strip() for v in r] for r in it if r and any(v not in (None, "") for v in r)]

    def si(v):
        return S_SI.match(v or "") is not None

    fichas = {}
    for r in filas("Fichas"):
        r += [""] * 8
        cod = r[0].upper()
        if not cod:
            continue
        fichas[cod] = {"codigo": cod, "producto": r[1], "marca": r[2], "organico": si(r[3]), "revision": r[4],
                       "brix": r[5], "ph": r[6], "archivo": r[7] or r[2], "defectos": [], "micro": []}
    defs = sorted((r + [""] * 6 for r in filas("Defectos")), key=lambda r: (r[0], _orden(r[1])))
    for r in defs:
        f = fichas.get(r[0].upper())
        if f and r[2]:
            f["defectos"].append({"clave": "", "parametro": r[2], "parametro_original": r[2], "fruta": "",
                                  "detalle": "", "limite": r[3], "revisar": r[4] if len(r) > 4 else "",
                                  "detalle_ficha": r[5] if len(r) > 5 else ""})
    for r in filas("Micro"):
        r += [""] * 4
        f = fichas.get(r[0].upper())
        if f and (r[1] or r[2]):
            clave = r[1]
            if not clave:
                from coa_fichas import NOMBRES_MICRO, canon
                clave = canon(r[2], NOMBRES_MICRO)[0]
            f["micro"].append({"clave": clave, "parametro": r[2] or clave, "parametro_original": r[2],
                               "spec": r[3]})
    plantillas = {}
    for r in filas("Plantillas_Micro"):
        r += [""] * 5
        k = (r[0], r[1], si(r[2]))
        plantillas.setdefault(k, {"cliente": r[0], "producto": r[1], "organico": si(r[2]), "micro": {}})
        if r[3]:
            plantillas[k]["micro"][r[3]] = r[4]
    wb.close()
    return list(fichas.values()), list(plantillas.values())


S_SI = re.compile(r"^\s*(s[ií]|si|yes|y|x|true|1)\s*$", re.I)


def _orden(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 9999


# ---------------------------------------------------------------- mezclas: límite promedio
_NUM_UNIDAD = re.compile(r"(\d+(?:[.,]\d+)?)\s*(%|un(?:its?|idades?)?\b|units?\b|pcs?\b)?", re.I)


def _norm_unidad(u):
    u = (u or "").lower()
    if u == "%":
        return "%"
    if u.startswith(("un", "pc")):
        return "un"
    return u


def promedio_limite(texto):
    """'Mangos: 10%; Strawberries: 3%; Cherries: 5%' -> ('6%', True).

    Promedia los límites de cada ingrediente cuando todos usan la misma unidad (%, unidades) y
    no traen fracciones de pulgada. Los 'N.A.' no cuentan. Si todos dicen 'None' -> 'None'.
    Devuelve (texto, se_promedio).
    """
    if not texto or ";" not in texto:
        return texto, False
    crudas = [p.strip() for p in texto.split(";") if p.strip()]
    # Solo es una mezcla si CADA valor trae el ingrediente adelante ("Blueberries: 3%").
    # "3% (light/dark); 0% (green)" o "10%; 3%" son sub-criterios de UNA fruta: no se promedian.
    if len(crudas) < 2 or not all(re.match(r"[^:;\d%]+:\s*\S", p) for p in crudas):
        return texto, False
    partes = [p.split(":", 1)[1].strip() for p in crudas]
    partes = [p for p in partes if p and not re.fullmatch(r"n\.?\s*a\.?", p, re.I)]
    if not partes:
        return texto, False
    if all(re.fullmatch(r"(none|ninguno)", p, re.I) for p in partes):
        return "None", True
    valores, unidades = [], set()
    for p in partes:
        if re.search(r"\d\s*/\s*\d", p):          # 1/16", 2 pits/30 lb, etc.: no se promedia
            return texto, False
        if re.fullmatch(r"none|ninguno", p, re.I):
            valores.append(0.0)
            continue
        nums = _NUM_UNIDAD.findall(p)
        if len(nums) != 1:
            return texto, False
        n, u = nums[0]
        valores.append(float(n.replace(",", ".")))
        unidades.add(_norm_unidad(u) or "%")
    if unidades != {"%"}:      # solo porcentajes: '1 unit per bag' no se promedia
        return texto, False
    unidad = "%"
    prom = sum(valores) / len(valores)
    prom = math.floor(prom * 2 + 0.5) / 2          # al 0,5 más cercano: 5,3 -> 5,5 ; 5,2 -> 5 ; 2,25 -> 2,5
    num = f"{prom:.1f}".rstrip("0").rstrip(".")
    return (f"{num}%" if unidad == "%" else f"{num} un"), True


def mejorar_firma(origen, destino, factor=8):
    """Agranda una firma escaneada de baja resolución y suaviza los bordes (fondo transparente).

    Solo usa Pillow. Pensado para firmas pequeñas (< 800 px de ancho).
    """
    from PIL import Image, ImageFilter
    im = Image.open(origen).convert("RGBA")
    r, g, b, a = im.split()
    if a.getextrema() == (255, 255):            # sin transparencia: usar lo oscuro como tinta
        gris = im.convert("L")
        a = gris.point(lambda v: 255 - v)
    caja = a.point(lambda v: 255 if v > 12 else 0).getbbox()
    if caja:
        x0, y0, x1, y1 = caja
        caja = (max(0, x0 - 4), max(0, y0 - 4), min(im.width, x1 + 4), min(im.height, y1 + 4))
        im, a = im.crop(caja), a.crop(caja)
    # color de la tinta = promedio de los píxeles bien opacos
    px = [p for p, al in zip(im.getdata(), a.getdata()) if al > 150] or [(26, 36, 133, 255)]
    color = tuple(sum(p[i] for p in px) // len(px) for i in range(3))
    a = a.point(lambda v: int(255 * (v / 255) ** 0.55))                       # levantar trazos tenues
    a = a.resize((a.width * factor, a.height * factor), Image.BICUBIC)
    a = a.filter(ImageFilter.GaussianBlur(factor * 0.4))

    def curva(v):
        t = min(1.0, max(0.0, (v / 255 - 0.40) / 0.22))
        return int(255 * t * t * (3 - 2 * t))
    a = a.point(curva)
    out = Image.new("RGBA", a.size, color + (0,))
    out.putalpha(a)
    out.save(destino)
    return destino
