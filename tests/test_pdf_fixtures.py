"""Extracción sobre packing lists de prueba (datos ficticios, ver fixtures/generar_fixtures.py)."""
import os
import unittest

try:
    from coa_pdf import detect_palletized, extract_data_from_pdf
except ImportError:  # pdfplumber no instalado
    extract_data_from_pdf = None

from coa_template_match import is_mix_text

FIX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")


@unittest.skipIf(extract_data_from_pdf is None, "pdfplumber no instalado")
class PackingListFixtureTests(unittest.TestCase):
    def test_un_producto_formato_chileno(self):
        d = extract_data_from_pdf(os.path.join(FIX, "PL_un_producto_CL.pdf"))
        gi = d["general_info"]
        self.assertEqual(gi["embarque"], "E-01234")
        self.assertEqual(gi["cliente"], "Cliente Demo Foods")
        self.assertEqual(gi["po"], "4500001111")
        self.assertEqual(gi["recorder"], "TZ0012345")
        self.assertEqual(detect_palletized(gi["load_type"]), "pallet")
        filas = {p["lote"]: p for p in d["products"]}
        self.assertEqual(filas["51001"]["cantidad"], "1200")        # 1.200 = mil doscientas
        self.assertEqual(filas["51002"]["cantidad"], "600")         # 600,00 no es 60000
        self.assertEqual(filas["51001"]["peso_bruto_total"], "12840.5")
        self.assertEqual(filas["51001-2"]["fecha_produccion"], "05/01/2026")

    def test_dos_productos_formato_us(self):
        d = extract_data_from_pdf(os.path.join(FIX, "PL_dos_productos_US.pdf"))
        gi = d["general_info"]
        self.assertEqual(gi["embarque"], "E-02345")
        self.assertEqual(gi["recorder"], "TZ0099887 - TZ0099888")
        self.assertEqual(detect_palletized(gi["load_type"]), "slipsheet")
        productos = sorted({p["producto"] for p in d["products"]})
        self.assertEqual(productos, ["Bowl & Basket Triple Berry Blend 48 oz", "Organic Blueberries 3 lb"])
        filas = {p["lote"]: p for p in d["products"]}
        self.assertEqual(filas["52001"]["cantidad"], "1000")        # 1,000 = mil
        self.assertEqual(filas["52002"]["cantidad"], "250")         # 250.00 no es 25000
        self.assertEqual(filas["52001"]["peso_neto_total"], "1360")
        self.assertEqual(filas["52002"]["fecha_produccion"], "02-03-26")

    def test_marca_con_ampersand_no_es_mix(self):
        self.assertTrue(is_mix_text("Bowl & Basket Triple Berry Blend 48 oz"))
        self.assertFalse(is_mix_text("Bowl & Basket Blueberries 48 oz"))


if __name__ == "__main__":
    unittest.main()
