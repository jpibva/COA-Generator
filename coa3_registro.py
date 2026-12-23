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
            "Ficha", "Lotes", "N° lotes", "Cajas", "Kg netos", "Archivo", "Emitido por", "Origen"]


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


def guardar_borrador(clave, estado):
    os.makedirs(DIR_BORRADORES, exist_ok=True)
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


def listar_borradores():
    """[(clave, resumen)] del más reciente al más antiguo."""
    out = []
    if not os.path.isdir(DIR_BORRADORES):
        return out
    for nombre in os.listdir(DIR_BORRADORES):
        if not nombre.endswith(".json"):
            continue
        clave = nombre[:-5]
        ruta = os.path.join(DIR_BORRADORES, nombre)
        try:
            with open(ruta, encoding="utf-8") as f:
                d = json.load(f)
        except (OSError, ValueError):
            continue
        info = d.get("info", {})
        out.append((os.path.getmtime(ruta), clave, {
            "guardado": d.get("guardado", ""), "cliente": info.get("cliente", ""),
            "embarque": info.get("embarque", ""), "productos": d.get("productos", []),
            "emitido": d.get("emitido", "")}))
    out.sort(reverse=True)
    return [(c, r) for _, c, r in out]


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
    except PermissionError:
        with open(F_PENDIENTE, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f).writerows(todas)
        return ("Registro_COAs.xlsx está abierto: los datos quedaron en espera y se agregarán "
                "la próxima vez que generes con el Excel cerrado.")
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
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Registro"
        ws.append(COLUMNAS)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="16324F")
        for col, w in zip("ABCDEFGHIJKLMNOP", (16, 22, 9, 22, 28, 12, 12, 40, 9, 40, 9, 9, 11, 60, 14, 10)):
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
