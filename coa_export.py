"""Exportación opcional de COAs .docx a .pdf y armado de la carpeta de salida."""

import os
import re
import shutil
import subprocess
import sys


def carpeta_embarque(base, embarque, cliente):
    """Subcarpeta tipo 'E-00123_Woodland Partners' dentro de la carpeta de destino."""
    cliente_limpio = re.sub(r'[\\/*?:"<>|]+', "", cliente or "").strip()[:40]
    nombre = f"{embarque}_{cliente_limpio}".strip("_ ") or "SIN_EMBARQUE"
    path = os.path.join(base, nombre)
    os.makedirs(path, exist_ok=True)
    return path


def _soffice_path():
    for cand in ("soffice", "libreoffice"):
        found = shutil.which(cand)
        if found:
            return found
    for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(cand):
            return cand
    return None


def _convert_with_word(docx_path, pdf_path):
    """Usa Microsoft Word por COM (Windows con pywin32). Devuelve True si funcionó."""
    try:
        import win32com.client  # type: ignore
    except ImportError:
        return False
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(os.path.abspath(docx_path), ReadOnly=True)
        doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17)  # 17 = wdFormatPDF
        doc.Close(False)
        return os.path.exists(pdf_path)
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass


def _convert_with_soffice(docx_path, pdf_path):
    soffice = _soffice_path()
    if not soffice:
        return False
    outdir = os.path.dirname(os.path.abspath(pdf_path))
    flags = {"creationflags": 0x08000000} if sys.platform == "win32" else {}  # sin ventana de consola
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", outdir,
                    os.path.abspath(docx_path)], check=True, timeout=120,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, **flags)
    generado = os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    if os.path.abspath(generado) != os.path.abspath(pdf_path) and os.path.exists(generado):
        os.replace(generado, pdf_path)
    return os.path.exists(pdf_path)


def docx_to_pdf(docx_path):
    """
    Convierte el .docx a .pdf junto al original. Intenta Word (Windows) y luego
    LibreOffice. Devuelve la ruta del PDF o lanza RuntimeError con el motivo.
    """
    pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
    errores = []
    for metodo in (_convert_with_word, _convert_with_soffice):
        try:
            if metodo(docx_path, pdf_path):
                return pdf_path
        except Exception as e:  # sigue con el siguiente método
            errores.append(f"{metodo.__name__}: {e}")
    detalle = "; ".join(errores) or "no se encontró Microsoft Word (pywin32) ni LibreOffice"
    raise RuntimeError(f"No se pudo convertir a PDF ({detalle}).")
