import json
import os
import tempfile
import threading
import unittest
from http.server import BaseHTTPRequestHandler, HTTPServer

from docx import Document

from coa_nacional_doc import crear_plantilla, filas_calidad, fuera_de_rango, llenar_coa_nacional, nombre_archivo_coa
from coa_nacional_sheets import ErrorPuente, PuenteSheets


class DocTests(unittest.TestCase):
    def test_plantilla_y_llenado(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl = crear_plantilla(os.path.join(tmp, "p.docx"))
            prod = {"brix_min": 13, "brix_max": 16, "ph_min": 3.2, "ph_max": 4.8}
            datos = {"nombre": "MANGO X", "sku": "930202921", "formato": "1 x 10 kg", "lote": "62161",
                     "fabricacion": "14-09-2026", "caducidad": "14-09-2028",
                     "micro": [("E. coli", "<10 ufc/g", "<10"), ("Salmonella spp.", "Negativo en 25g", "Negativo")],
                     "calidad": filas_calidad(prod, "14.1", "4.25", [("Material Extraño", "0.00", "0.00")])}
            out = llenar_coa_nacional(tpl, datos, os.path.join(tmp, "o.docx"))
            doc = Document(out)
            texto = "\n".join(p.text for p in doc.paragraphs)
            celdas = [c.text for t in doc.tables for r in t.rows for c in r.cells]
            self.assertIn("Nro. de Lote: 62161", texto)
            self.assertNotIn("{{", texto + "".join(celdas))
            self.assertIn("13°-16°", celdas)
            self.assertIn("14.1°", celdas)
            self.assertIn("Defectos: Material Extraño", celdas)
            filas_micro = [r for r in doc.tables[1].rows]
            self.assertEqual(len(filas_micro), 3)                       # encabezado + 2 parámetros
            salm = doc.tables[1].rows[2].cells[0].paragraphs[0].runs[0]
            self.assertTrue(salm.italic)                                 # nombre científico en cursiva

    def test_helpers(self):
        self.assertEqual(nombre_archivo_coa("63221", "930201434"), "COA Lote 63221 - 930201434.pdf")
        self.assertTrue(fuera_de_rango("17.2°", 13, 16))
        self.assertFalse(fuera_de_rango("4,25", 3.2, 4.8))
        self.assertIsNone(fuera_de_rango("", 3.2, 4.8))


class _FakeScript(BaseHTTPRequestHandler):
    recibido = []

    def do_POST(self):
        req = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        _FakeScript.recibido.append(req)
        if req["clave"] != "k":
            resp = {"ok": False, "error": "Clave incorrecta"}
        elif req["accion"] == "leer":
            resp = {"ok": True, "registro": [{"material": "1", "lote": "63221"}],
                    "maestro": [{"N° Material": "1", "Denominación del Producto": "MANGO", "Brix mín": "13",
                                 "Brix máx": "16", "Vida útil (meses)": "24", "Plantilla Defectos": "General"}],
                    "defectos": [{"Plantilla": "General", "Parámetro": "Material Extraño", "Límite": "0.00",
                                  "Resultado por defecto": "0.00"}],
                    "micro": []}
        else:
            resp = {"ok": True, "agregadas": len(req.get("filas", []))}
        body = json.dumps(resp).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *a):
        pass


class PuenteTests(unittest.TestCase):
    def test_cliente(self):
        srv = HTTPServer(("127.0.0.1", 0), _FakeScript)
        threading.Thread(target=srv.serve_forever, daemon=True).start()
        try:
            url = f"http://127.0.0.1:{srv.server_port}/exec"
            datos = PuenteSheets(url, "k").leer()
            self.assertEqual(datos["maestro"][0]["brix_min"], 13.0)
            self.assertEqual(datos["maestro"][0]["vida_util"], 24)
            self.assertEqual(datos["defectos"]["General"][0]["parametro"], "Material Extraño")
            n = PuenteSheets(url, "k").agregar_registro([{"material": "1", "nombre": "M", "lote": "63231",
                                                          "fabricacion": "19-11-2026", "caducidad": "19-11-2028",
                                                          "pallets": 2}])
            self.assertEqual(n, 1)
            self.assertNotIn("pallets", _FakeScript.recibido[-1]["filas"][0])
            with self.assertRaises(ErrorPuente):
                PuenteSheets(url, "mala").leer()
        finally:
            srv.shutdown()


if __name__ == "__main__":
    unittest.main()
