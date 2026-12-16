"""Importador de plantillas COA (.docx) -> especificaciones por cliente/producto.

Lee todas las plantillas de una carpeta (Cliente/Template_Producto.docx,
y Cliente/Org/... para orgánicos) y extrae, sin modificar nada:
  - Microbiología: parámetro, especificación, resultado por defecto, método
    y, en planes de muestreo (VLM n1-n5), m, M y c.
  - Defectos: parámetro, límite (si la plantilla lo trae) y valor por defecto.
  - Físico-químico / organoléptico: textos fijos (color, sabor, textura).
  - Declaración de pesticidas, tipo de producto, país de origen.
  - Alertas: cosas que conviene revisar antes de cargar a la base.

Uso:
    python coa_importar_plantillas.py <carpeta_templates> <salida.xlsx>
"""
from __future__ import annotations

import re
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import docx

# ---------------------------------------------------------------- utilidades


def _txt(s: str) -> str:
    s = (s or "").replace("\n", " ").replace("\t", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", " ", s.lower()).strip()


def filas(tabla):
    """Filas como lista de celdas de texto, sin repetir celdas combinadas."""
    out = []
    for r in tabla.rows:
        celdas, prev = [], None
        for c in r.cells:
            if c._tc is prev:
                continue
            prev = c._tc
            celdas.append(_txt(c.text))
        out.append(celdas)
    return out


def filas_crudas(tabla):
    return [[_txt(c.text) for c in r.cells] for r in tabla.rows]


_NUM = re.compile(r"(\d{1,3}(?:[.,]\d{3})+|\d+(?:[.,]\d+)?)")


def parse_spec(spec: str):
    """'<50.000 cfu/g' -> ('<', 50000.0, 'cfu/g'). Cualitativos -> (None, None, '')."""
    s = spec.replace("≤", "<=").replace("≥", ">=")
    m = re.match(r"\s*(<=|>=|<|>|=)?\s*" + _NUM.pattern + r"\s*(.*)$", s)
    if not m:
        return None, None, ""
    op, num, unidad = m.group(1) or "=", m.group(2), m.group(3).strip()
    if re.fullmatch(r"\d{1,3}(?:[.,]\d{3})+", num):
        valor = float(re.sub(r"[.,]", "", num))
    else:
        valor = float(num.replace(",", "."))
    return op, valor, unidad


# ---------------------------------------------------------------- modelo


@dataclass
class Plantilla:
    cliente: str
    producto: str
    organico: bool
    archivo: str
    micro: list = field(default_factory=list)
    defectos: list = field(default_factory=list)
    fisico: list = field(default_factory=list)
    datos: dict = field(default_factory=dict)
    alertas: list = field(default_factory=list)


def _producto_desde_nombre(nombre: str) -> str:
    base = Path(nombre).stem
    base = re.sub(r"^Template_", "", base, flags=re.I)
    return _txt(base.replace("_", " "))


# ---------------------------------------------------------------- extracción


def _es(cabecera: str, *claves) -> bool:
    n = _norm(cabecera)
    return all(k in n for k in claves)


def _micro_simple(rows, pl):
    for r in rows[1:]:
        if len(r) < 2 or not r[0]:
            continue
        pl.micro.append({
            "parametro": r[0], "spec": r[1],
            "resultado_defecto": r[2] if len(r) > 2 else "",
            "metodo": "", "m": "", "M": "", "c": "", "plan": "simple",
        })


def _micro_con_metodo(rows, pl):
    for r in rows[1:]:
        if len(r) < 2 or not r[0]:
            continue
        pl.micro.append({
            "parametro": r[0], "spec": r[1],
            "resultado_defecto": r[2] if len(r) > 2 else "",
            "metodo": r[3] if len(r) > 3 else "",
            "m": "", "M": "", "c": "", "plan": "simple",
        })


def _micro_plan_n(rows, pl):
    vistos = set()
    for r in rows[1:]:
        if not r or not r[0]:
            continue
        param = r[0]
        if len(r) >= 7 and re.fullmatch(r"n\d+", r[1].lower()):
            m_, M_, c_, met = r[3], r[4], r[5], r[6]
            plan = "n=5"
            defecto = r[2]
        else:  # patógenos: una sola fila
            defecto, m_, M_, c_ = (r + [""] * 6)[1:5]
            met = r[5] if len(r) > 5 else ""
            plan = c_ or "presencia/ausencia"
        if param in vistos:
            continue
        vistos.add(param)
        pl.micro.append({
            "parametro": param, "spec": m_, "resultado_defecto": defecto,
            "metodo": met, "m": m_, "M": M_, "c": c_, "plan": plan,
        })


def _defectos(rows, pl):
    cab = rows[0]
    con_limite = len(cab) >= 3 or any(len(r) >= 3 for r in rows[2:])
    for r in rows[1:]:
        if not r or not r[0] or _norm(r[0]) in ("parameters", "parametros"):
            continue
        if con_limite and len(r) >= 3:
            pl.defectos.append({"parametro": r[0], "limite": r[1],
                                "resultado_defecto": r[2]})
        else:
            pl.defectos.append({"parametro": r[0], "limite": "",
                                "resultado_defecto": r[1] if len(r) > 1 else ""})


def _fisico(pares, pl):
    for k, v in pares:
        if not k or _norm(k).startswith("physical"):
            continue
        if any(p["parametro"] == k for p in pl.fisico):
            continue
        pl.fisico.append({"parametro": k, "texto_fijo": v})


def analizar(ruta: Path, raiz: Path) -> Plantilla:
    rel = ruta.relative_to(raiz)
    partes = rel.parts
    cliente = partes[0]
    organico = "Org" in partes[1:-1] or "organic" in ruta.stem.lower()
    pl = Plantilla(cliente, _producto_desde_nombre(ruta.name), organico, str(rel))
    d = docx.Document(str(ruta))

    for t in d.tables:
        rows = filas(t)
        if not rows:
            continue
        cab = " | ".join(rows[0])
        crudas = filas_crudas(t)
        if _es(cab, "accept") or any(_es(" ".join(r), "accept m") for r in rows[:1]):
            _micro_plan_n(rows, pl)
        elif _es(cab, "microbiolog"):
            _micro_simple(rows, pl)
        elif _es(cab, "lot") and _es(cab, "method"):
            _micro_con_metodo(rows, pl)
        elif _es(cab, "defects"):
            _defectos(rows, pl)
        elif _es(cab, "lot identification"):
            ncol = len(crudas[0])
            for r in crudas[1:]:
                if len(r) >= 2 and r[1]:
                    pl.datos.setdefault(r[0], r[1])
                if _es(cab, "physical") and ncol >= 4:
                    _fisico([(r[2], r[3])], pl)
                elif ncol >= 4 and r[2] and r[3]:
                    pl.datos.setdefault(r[2], r[3])
        elif _es(cab, "physical"):
            _fisico([(r[0], r[1] if len(r) > 1 else "") for r in rows[1:]], pl)

    textos = [_txt(p.text) for p in d.paragraphs if _txt(p.text)]
    for i, tx in enumerate(textos):
        if _es(tx, "pesticides analysis") and i + 1 < len(textos):
            pl.datos["Pesticides declaration"] = textos[i + 1]
    _alertas(pl)
    return pl


# ---------------------------------------------------------------- alertas


def _alertas(pl: Plantilla):
    for m in pl.micro:
        op, val, _ = parse_spec(m["spec"])
        res = m["resultado_defecto"]
        if val is not None and op in ("<", "<=") and res.startswith("<"):
            _, lim_res, _ = parse_spec(res)
            if lim_res is not None and lim_res > val:
                pl.alertas.append(
                    f"{m['parametro']}: el resultado por defecto '{res}' es mayor "
                    f"que la especificación '{m['spec']}' (límite de detección del "
                    f"método por sobre el límite del cliente)")
        if not m["spec"]:
            pl.alertas.append(f"{m['parametro']}: sin especificación")
    if pl.defectos and not any(d["limite"] for d in pl.defectos):
        pl.alertas.append("Defectos sin límites en la plantilla (hay que cargarlos)")
    if not pl.micro:
        pl.alertas.append("No se encontró tabla de microbiología")
    if not pl.datos.get("Pesticides declaration"):
        pl.alertas.append("No se encontró declaración de pesticidas")


# ---------------------------------------------------------------- comparaciones


def comparar_organicos(plantillas):
    """Diferencias de spec micro entre convencional y orgánico del mismo producto."""
    idx = {(p.cliente, _norm(p.producto), p.organico): p for p in plantillas}
    out = []
    for (cli, prod, org), p in idx.items():
        if org:
            continue
        o = idx.get((cli, prod, True))
        if not o:
            continue
        a = {_norm(m["parametro"]): m["spec"] for m in p.micro}
        b = {_norm(m["parametro"]): m["spec"] for m in o.micro}
        for k in sorted(set(a) | set(b)):
            if a.get(k) != b.get(k):
                out.append((cli, p.producto, k, a.get(k, "—"), b.get(k, "—")))
    return out


# ---------------------------------------------------------------- salida Excel


def a_excel(plantillas, salida: Path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    hojas = {
        "Productos": ["Cliente", "Producto", "Orgánico", "Tipo producto",
                      "País de origen", "Declaración pesticidas",
                      "N° parámetros micro", "N° defectos", "Plan micro", "Archivo"],
        "Microbiologia": ["Cliente", "Producto", "Orgánico", "Parámetro",
                          "Especificación", "Operador", "Límite numérico",
                          "Unidad", "Resultado por defecto", "m", "M", "c",
                          "Plan", "Método"],
        "Defectos": ["Cliente", "Producto", "Orgánico", "Parámetro",
                     "Límite", "Resultado por defecto"],
        "Organoleptico": ["Cliente", "Producto", "Orgánico", "Parámetro",
                          "Texto fijo"],
        "Alertas": ["Cliente", "Producto", "Orgánico", "Alerta"],
        "Conv vs Organico": ["Cliente", "Producto", "Parámetro",
                             "Spec convencional", "Spec orgánico"],
    }
    ws0 = wb.active
    ws0.title = "Productos"
    libros = {"Productos": ws0}
    for nombre in list(hojas)[1:]:
        libros[nombre] = wb.create_sheet(nombre)
    for nombre, cab in hojas.items():
        libros[nombre].append(cab)

    si = lambda b: "Sí" if b else "No"
    for p in sorted(plantillas, key=lambda x: (x.cliente, x.producto, x.organico)):
        tipo = next((v for k, v in p.datos.items() if _es(k, "product type")), "")
        pais = next((v for k, v in p.datos.items() if _es(k, "country")), "")
        planes = sorted({m["plan"] for m in p.micro if m["plan"] == "n=5"}) or ["simple"]
        libros["Productos"].append([
            p.cliente, p.producto, si(p.organico), tipo, pais,
            p.datos.get("Pesticides declaration", ""), len(p.micro),
            len(p.defectos), ", ".join(planes), p.archivo])
        for m in p.micro:
            op, val, uni = parse_spec(m["spec"])
            libros["Microbiologia"].append([
                p.cliente, p.producto, si(p.organico), m["parametro"], m["spec"],
                op or "", val if val is not None else "", uni,
                m["resultado_defecto"], m["m"], m["M"], m["c"], m["plan"],
                m["metodo"]])
        for dft in p.defectos:
            libros["Defectos"].append([p.cliente, p.producto, si(p.organico),
                                       dft["parametro"], dft["limite"],
                                       dft["resultado_defecto"]])
        for f in p.fisico:
            libros["Organoleptico"].append([p.cliente, p.producto, si(p.organico),
                                            f["parametro"], f["texto_fijo"]])
        for a in p.alertas:
            libros["Alertas"].append([p.cliente, p.producto, si(p.organico), a])
    for fila in comparar_organicos(plantillas):
        libros["Conv vs Organico"].append(list(fila))

    cab_fill = PatternFill("solid", fgColor="16324F")
    for ws in libros.values():
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = cab_fill
            c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for i, col in enumerate(ws.columns, 1):
            ancho = max((len(str(c.value or "")) for c in col), default=8)
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, ancho + 2), 60)
    wb.save(salida)


def importar(carpeta: Path):
    plantillas, errores = [], []
    for ruta in sorted(carpeta.rglob("*.docx")):
        if ruta.name.startswith("~$"):
            continue
        try:
            plantillas.append(analizar(ruta, carpeta))
        except Exception as e:  # plantilla dañada o con formato raro
            errores.append((str(ruta.relative_to(carpeta)), repr(e)))
    return plantillas, errores


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    pls, errs = importar(Path(sys.argv[1]))
    a_excel(pls, Path(sys.argv[2]))
    print(f"{len(pls)} plantillas leídas, {len(errs)} con error")
    for e in errs:
        print("  ERROR", *e)
