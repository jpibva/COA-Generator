import os
import tempfile
import unittest

try:
    from docx import Document
    from coa_generacion import construir_documento, revisar_plantilla
except ImportError:  # python-docx no instalado
    Document = None


def _plantilla(path, con_micro=True, con_defectos=True):
    doc = Document()
    t = doc.add_table(rows=4, cols=4)
    for i, a in enumerate(["Product Name", "Customer", "Lot Number", "Packed Date"]):
        t.rows[i].cells[0].text = a
    t.rows[3].cells[2].text = "Expiration Date"
    if con_defectos:
        d = doc.add_table(rows=3, cols=2)
        d.rows[0].cells[0].text = "DEFECTS LIMIT"
        d.rows[1].cells[0].text = "Stem / Stalks"
        d.rows[2].cells[0].text = "Blocked"
    if con_micro:
        m = doc.add_table(rows=3, cols=3)
        m.rows[0].cells[0].text = "Microbiology"
        m.rows[1].cells[0].text = "Total Plate Count"
        m.rows[2].cells[0].text = "Salmonella sp."
    doc.save(path)


@unittest.skipIf(Document is None, "python-docx no instalado")
class GeneracionTests(unittest.TestCase):
    def test_construir_documento(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl = os.path.join(tmp, "Template_Strawberry.docx")
            _plantilla(tpl)
            job = {
                "producto": "IQF Strawberries", "template_path": tpl,
                "replacements": {"Product Name": "IQF Strawberries", "Customer": "Inabata Korea"},
                "lot_data": {"Lotes": ["53221", "53222"], "Cantidades": ["600", "1200"],
                             "Fechas": ["29/02/2024", "01/03/2024"], "Cliente": "Inabata Korea"},
                "fmt_calidad": "Frutilla", "quality_values": {"Stem / Stalks": "0.10", "Blocked": "0.00"},
                "usar_micro": True, "tipo_micro": "simple",
                "micro_per_lote": {"53221": {"TPC": "100"}, "53222": {"TPC": "200"}},
            }
            doc = construir_documento(job)
            textos = [c.text for t in doc.tables for r in t.rows for c in r.cells]
            self.assertIn("IQF Strawberries", textos)
            self.assertIn("53221, 53222", textos)
            self.assertTrue(any("28-02-2027" in x for x in textos))   # 29/02 + 3 años (Inabata)
            self.assertIn("0.10", textos)
            self.assertIn("200", textos)

    def test_revisar_plantilla(self):
        with tempfile.TemporaryDirectory() as tmp:
            ok = os.path.join(tmp, "ok.docx")
            _plantilla(ok)
            self.assertEqual(revisar_plantilla(ok, "simple", "Frutilla", ["Stem / Stalks"]), [])
            mala = os.path.join(tmp, "mala.docx")
            _plantilla(mala, con_micro=False)
            problemas = revisar_plantilla(mala, "simple", "Frutilla", ["Stem / Stalks", "Foreign Material"])
            self.assertTrue(any("microbiología" in p for p in problemas))
            self.assertTrue(any("Foreign Material" in p for p in problemas))


if __name__ == "__main__":
    unittest.main()
