"""Cliente del Apps Script (apps_script/Codigo.gs) que lee y escribe la hoja del COA Nacional."""

import base64
import json
import os
import urllib.error
import urllib.request


class ErrorPuente(RuntimeError):
    pass


def _num(v):
    try:
        return float(str(v).replace(",", ".")) if str(v).strip() != "" else None
    except ValueError:
        return None


def producto_desde_hoja(fila):
    """Fila del 'Maestro de Productos' (dict por encabezado) -> dict interno."""
    vu = _num(fila.get("Vida útil (meses)", ""))
    return {
        "material": str(fila.get("N° Material", "")).strip(),
        "nombre": fila.get("Denominación del Producto", "").strip(),
        "formato": fila.get("Formato", "").strip(),
        "vida_util": int(vu) if vu else None,
        "brix_min": _num(fila.get("Brix mín", "")), "brix_max": _num(fila.get("Brix máx", "")),
        "ph_min": _num(fila.get("pH mín", "")), "ph_max": _num(fila.get("pH máx", "")),
        "plantilla_defectos": fila.get("Plantilla Defectos", "").strip(),
        "formato_micro": fila.get("Formato Micro", "").strip(),
    }


def producto_a_hoja(p):
    def f(v):
        return "" if v is None else (int(v) if float(v).is_integer() else v)
    return {
        "N° Material": p["material"], "Denominación del Producto": p["nombre"],
        "Formato": p.get("formato", ""), "Vida útil (meses)": p.get("vida_util") or "",
        "Brix mín": f(p.get("brix_min")), "Brix máx": f(p.get("brix_max")),
        "pH mín": f(p.get("ph_min")), "pH máx": f(p.get("ph_max")),
        "Plantilla Defectos": p.get("plantilla_defectos", ""), "Formato Micro": p.get("formato_micro", ""),
    }


def agrupar_parametros(filas, clave):
    """Filas de 'Plantillas Defectos' / 'Formatos Micro Nacional' -> {nombre: [{parametro, limite, defecto}]}."""
    out = {}
    for r in filas:
        nombre = r.get(clave, "").strip()
        if nombre and r.get("Parámetro", "").strip():
            out.setdefault(nombre, []).append({
                "parametro": r["Parámetro"].strip(), "limite": r.get("Límite", "").strip(),
                "defecto": r.get("Resultado por defecto", "").strip(),
            })
    return out


class PuenteSheets:
    def __init__(self, url, clave, timeout=90):
        if not url or not clave:
            raise ErrorPuente("Falta configurar la URL y la clave del Apps Script (pestaña Nacional > Conexión).")
        self.url, self.clave, self.timeout = url.strip(), clave.strip(), timeout

    def _post(self, accion, **datos):
        body = json.dumps(dict(datos, accion=accion, clave=self.clave)).encode("utf-8")
        req = urllib.request.Request(self.url, data=body, headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                txt = resp.read().decode("utf-8", errors="replace")
        except urllib.error.URLError as e:
            raise ErrorPuente(f"No se pudo conectar con Google: {e}") from e
        try:
            data = json.loads(txt)
        except ValueError:
            if "accounts.google.com" in txt or "<html" in txt.lower():
                raise ErrorPuente("Google pidió iniciar sesión: la implementación del Apps Script debe tener "
                                  "acceso 'Cualquier usuario'.")
            raise ErrorPuente(f"Respuesta inesperada del Apps Script: {txt[:200]}")
        if not data.get("ok"):
            raise ErrorPuente(data.get("error", "Error desconocido en el Apps Script"))
        return data

    def leer(self):
        d = self._post("leer")
        return {
            "registro": d.get("registro", []),
            "maestro": [producto_desde_hoja(r) for r in d.get("maestro", []) if r.get("N° Material")],
            "defectos": agrupar_parametros(d.get("defectos", []), "Plantilla"),
            "micro": agrupar_parametros(d.get("micro", []), "Formato"),
        }

    def agregar_registro(self, filas):
        campos = ("material", "nombre", "lote", "fabricacion", "caducidad")
        return self._post("agregar_registro", filas=[{k: f[k] for k in campos} for f in filas])["agregadas"]

    def guardar_producto(self, producto):
        return self._post("guardar_producto", producto=producto_a_hoja(producto))["fila"]

    def marcar(self, material, lote, **campos):
        return self._post("marcar", material=material, lote=lote, campos=campos)["fila"]

    def subir_coa(self, material, lote, pdf_path, apto=True, observaciones=None):
        with open(pdf_path, "rb") as f:
            contenido = base64.b64encode(f.read()).decode("ascii")
        datos = dict(material=material, lote=lote, nombre_archivo=os.path.basename(pdf_path),
                     pdf_base64=contenido, apto=bool(apto))
        if observaciones is not None:
            datos["observaciones"] = observaciones
        return self._post("subir_coa", **datos)
