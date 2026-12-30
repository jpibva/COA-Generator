"""Generador COA — borradores (trabajo en curso) y registro de COAs emitidos."""
from __future__ import annotations

import csv
import getpass
import json
import os
import re
from datetime import datetime

import coa3_specs as S

DIR_BORRADORES = os.path.join(S.DIR, "borradores")
F_REGISTRO = os.path.join(S.DIR, "Registro_COAs.xlsx")
F_PENDIENTE = os.path.join(S.DIR, "registro_pendiente.csv")
COLUMNAS = ["Fecha emisión", "N° COA", "Revisión", "Reemplaza a", "Cliente", "Embarque", "PO", "Producto",
            "Ficha", "Lotes", "N° lotes", "Cajas", "Kg netos", "Archivo", "Emitido por", "Origen", "Motivo", "Fuera de límite"]


# =====================================================================
# BORRADORES
# =====================================================================

def _serial(o):
    if isinstance(o, datetime):
        return {"__dt__": o.strftime("%Y-%m-%d")}
    if isinstance(o, set):
        return sorted(o)
    raise TypeError(type(o))


def _deserial(d):
    if isinstance(d, dict) and set(d) == {"__dt__"}:
        return datetime.strptime(d["__dt__"], "%Y-%m-%d")
    return d


def clave_borrador(embarque, productos):
    base = embarque.strip() or ("manual " + (productos[0] if productos else "sin producto"))
    return re.sub(r"[^A-Za-z0-9_-]+", "_", S.fold(base)).strip("_")[:80] or "borrador"


def _con_dato(d):
    return any(str(v or "").strip() for v in (d or {}).values())


def tiene_trabajo(d):
    """True si el borrador tiene algún resultado digitado (calidad o microbiología)."""
    d = d or {}
    return (any(str(f.get("resultado") or "").strip() for c in d.get("calidad", {}).values()
                for f in (c or {}).get("orden", []))
            or any(_con_dato(r) for lotes in d.get("micro", {}).values() for r in (lotes or {}).values()))


def faltan_micro(formato, resultados):
    """Nombres de los parámetros que hay que digitar y siguen vacíos en un lote."""
    r, out = resultados or {}, []
    con_dato = _con_dato(r)
    for p in (formato or {}).get("parametros", []):
        # los que traen valor por defecto solo faltan si el lote ya tiene micro y quedaron en blanco
        if not p.get("ingresar") and not (con_dato and p.get("defecto")):
            continue
        k = p["clave"]
        if p.get("n_series") and (formato or {}).get("tipo") == "n_series":
            llenos = sum(1 for n in range(1, 6) if str(r.get(f"{k}_n{n}") or "").strip())
            if llenos < 5:
                out.append(p["nombre"] + (f" ({llenos} de 5)" if llenos else ""))
        elif not str(r.get(k) or "").strip():
            out.append(p["nombre"])
    return out


def completar_defecto(formato, lotes):
    """Pone el valor por defecto de los parámetros en blanco, en los lotes que ya tienen micro.

    Sirve al pasar a un formato con más parámetros (por ejemplo, de Estándar a Sysco).
    """
    if (formato or {}).get("tipo") == "n_series":
        return
    for r in (lotes or {}).values():
        if _con_dato(r):
            for p in formato.get("parametros", []):
                if p.get("defecto") and not str(r.get(p["clave"]) or "").strip():
                    r[p["clave"]] = p["defecto"]


def formato_vigente(nombre, formatos, renombrados=None):
    """Nombre actual de un formato, siguiendo los cambios de nombre. '' si ya no existe."""
    vistos = set()
    while nombre not in formatos and nombre in (renombrados or {}) and nombre not in vistos:
        vistos.add(nombre)
        nombre = renombrados[nombre]
    return nombre if nombre in formatos else ""


def avance(estado, producto, formatos):
    """Cuánto falta de un producto: (calidad con resultado, filas de calidad, lotes con micro completa, lotes)."""
    orden = [f for f in ((estado.get("calidad", {}).get(producto) or {}).get("orden", [])) if f.get("parametro")]
    lotes = [str(l["lote"]) for l in estado.get("lotes", {}).get(producto, [])]
    mic = estado.get("micro", {}).get(producto) or {}
    fmt = formatos.get(estado.get("formatos", {}).get(producto, ""), {})
    listos = sum(1 for l in lotes if _con_dato(mic.get(l)) and not faltan_micro(fmt, mic.get(l)))
    return sum(1 for f in orden if str(f.get("resultado") or "").strip()), len(orden), listos, len(lotes)


def _respaldar(clave):
    """Copia el borrador a 'anteriores' antes de que se pise con uno sin resultados."""
    import shutil
    carpeta = os.path.join(DIR_BORRADORES, "anteriores")
    os.makedirs(carpeta, exist_ok=True)
    shutil.copy2(os.path.join(DIR_BORRADORES, clave + ".json"),
                 os.path.join(carpeta, f"{clave}_{datetime.now():%Y%m%d-%H%M%S}.json"))


def guardar_borrador(clave, estado):
    os.makedirs(DIR_BORRADORES, exist_ok=True)
    if not tiene_trabajo(estado) and tiene_trabajo(leer_borrador(clave)):
        _respaldar(clave)
    estado = dict(estado, guardado=datetime.now().strftime("%d-%m-%Y %H:%M"))
    ruta = os.path.join(DIR_BORRADORES, clave + ".json")
    tmp = ruta + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, default=_serial)
    os.replace(tmp, ruta)
    return ruta


def leer_borrador(clave):
    ruta = os.path.join(DIR_BORRADORES, clave + ".json")
    try:
        with open(ruta, encoding="utf-8") as f:
            return json.load(f, object_hook=_deserial)
    except (OSError, ValueError):
        return None


def listar_borradores(formatos=None, anteriores=False):
    """[(clave, resumen)] del más reciente al más antiguo. anteriores=True lista los respaldos."""
    out, pre = [], "anteriores/" if anteriores else ""
    carpeta = os.path.join(DIR_BORRADORES, "anteriores") if anteriores else DIR_BORRADORES
    if not os.path.isdir(carpeta):
        return out
    for nombre in os.listdir(carpeta):
        if not nombre.endswith(".json"):
            continue
        ruta = os.path.join(carpeta, nombre)
        try:
            with open(ruta, encoding="utf-8") as f:
                d = json.load(f)
            info = d.get("info", {})
            av = [avance(d, p, formatos or {}) for p in d.get("productos", [])]
        except (OSError, ValueError, AttributeError, TypeError, KeyError):
            continue
        cal, filas, mic, lotes = (sum(x[i] for x in av) for i in range(4))
        sin_calidad = sum(1 for x in av if not x[1])
        out.append((os.path.getmtime(ruta), pre + nombre[:-5], {
            "guardado": d.get("guardado", ""), "cliente": info.get("cliente", ""),
            "embarque": info.get("embarque", ""), "productos": d.get("productos", []),
            "emitido": d.get("emitido", ""),
            "calidad": (f"{cal}/{filas}" if filas else "—") + (f" (sin datos: {sin_calidad})" if sin_calidad and filas else ""),
            "micro": f"{mic}/{lotes}" if lotes else "—",
            "completo": bool(av) and not sin_calidad and cal == filas and mic == lotes > 0}))
    out.sort(reverse=True, key=lambda x: x[:2])
    return [(c, r) for _, c, r in out]


def emitidos_por_embarque():
    """{embarque: fecha del último COA emitido}, según el registro."""
    try:
        return {f["Embarque"].strip(): f["Fecha emisión"] for f in leer_registro() if f["Embarque"].strip()}
    except Exception:
        return {}


def borrar_borrador(clave):
    try:
        os.remove(os.path.join(DIR_BORRADORES, clave + ".json"))
    except OSError:
        pass


# =====================================================================
# REEMISIÓN
# =====================================================================

def siguiente_revision(destino, nombre_base):
    """Revisión que corresponde al generar 'nombre_base' en 'destino' (1 si no existe ninguno)."""
    try:
        archivos = os.listdir(destino)
    except OSError:
        return 1
    rev = 0
    patron = re.compile(re.escape(nombre_base) + r"(?: Rev(\d+))?\.(pdf|docx)$", re.I)
    for a in archivos:
        m = patron.match(a)
        if m:
            rev = max(rev, int(m.group(1) or 1))
    return rev + 1


# =====================================================================
# REGISTRO DE COAs EMITIDOS
# =====================================================================

def registrar(filas):
    """Agrega filas al registro Excel. Si está abierto, las deja en espera y avisa (devuelve el aviso)."""
    pendientes = _leer_pendientes()
    todas = pendientes + [[str(f.get(c, "")) for c in COLUMNAS] for f in filas]
    try:
        _escribir_excel(todas)
    except Exception as e:                 # abierto, dañado o sin permiso: el COA ya salió, la fila no se puede perder
        with open(F_PENDIENTE, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f).writerows(todas)
        if isinstance(e, PermissionError):
            return ("Registro_COAs.xlsx está abierto: los datos quedaron en espera y se agregarán "
                    "la próxima vez que generes con el Excel cerrado.")
        return (f"No se pudo escribir Registro_COAs.xlsx ({e}).\n\nLos datos quedaron en espera. Si el Excel está dañado, "
                "repónlo desde ☰ Más → Respaldos.")
    if pendientes:
        try:
            os.remove(F_PENDIENTE)
        except OSError:
            pass
    return ""


def leer_registro():
    """Todos los COAs emitidos como [{columna: texto}], en orden de emisión (incluye los que están en espera)."""
    from openpyxl import load_workbook
    filas = []
    if os.path.exists(F_REGISTRO):
        wb = load_workbook(F_REGISTRO, read_only=True)
        it = wb.active.iter_rows(values_only=True)
        cab = [str(c or "").strip() for c in next(it, [])]
        for v in it:
            if any(x not in (None, "") for x in v):
                filas.append(dict(zip(cab, v)))
        wb.close()
    filas += [dict(zip(COLUMNAS, v)) for v in _leer_pendientes()]
    return [{c: "" if f.get(c) is None else str(f[c]) for c in COLUMNAS} for f in filas]


def vigentes(filas):
    """Solo el último registro de cada N° COA, sin los que ya fueron reemplazados por una revisión nueva."""
    ultimo = {f["N° COA"]: i for i, f in enumerate(filas)}
    reemplazados = {f["Reemplaza a"] for f in filas if f["Reemplaza a"]}
    return [f for i, f in enumerate(filas) if ultimo[f["N° COA"]] == i and f["N° COA"] not in reemplazados]


def _leer_pendientes():
    try:
        with open(F_PENDIENTE, encoding="utf-8-sig") as f:
            return [r for r in csv.reader(f) if r]
    except OSError:
        return []


def _escribir_excel(filas):
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill
    os.makedirs(S.DIR, exist_ok=True)
    if os.path.exists(F_REGISTRO):
        wb = load_workbook(F_REGISTRO)
        ws = wb.active
        for i, c in enumerate(COLUMNAS, 1):            # registros anteriores a la v4.2: les faltan las columnas nuevas
            if not ws.cell(1, i).value:
                ws.cell(1, i, c)._style = ws.cell(1, 1)._style
                ws.column_dimensions[ws.cell(1, i).column_letter].width = 40
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Registro"
        ws.append(COLUMNAS)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="16324F")
        for col, w in zip("ABCDEFGHIJKLMNOPQR", (16, 22, 9, 22, 28, 12, 12, 40, 9, 40, 9, 9, 11, 60, 14, 10, 40, 40)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
    for f in filas:
        ws.append(f)
    ws.auto_filter.ref = ws.dimensions
    tmp = F_REGISTRO + ".tmp.xlsx"
    wb.save(tmp)
    try:
        os.replace(tmp, F_REGISTRO)
    except PermissionError:
        os.remove(tmp)
        raise


def usuario():
    try:
        return getpass.getuser()
    except Exception:
        return ""
