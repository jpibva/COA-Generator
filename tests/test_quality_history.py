import tempfile
import unittest
from pathlib import Path

from coa_storage import (
    find_quality_matches,
    load_coa_registry,
    load_quality_history,
    registrar_coa,
    save_quality_record,
)

DATOS = {"formato": "Frutilla", "brix_ph": {"brix": "7.1", "ph": "3.4"},
         "defectos": {"Stem / Stalks": "0.10", "Extra manual": "1"}}


class QualityHistoryTests(unittest.TestCase):
    def test_exacto_solo_con_misma_combinacion_de_lotes(self):
        with tempfile.TemporaryDirectory() as tmp:
            f = str(Path(tmp) / "Historial_Calidad.json")
            save_quality_record("Woodland Partners", "IQF Strawberries 4 lb", ["53221", "53222"], DATOS, f)
            h = load_quality_history(f)
            exacto, parciales = find_quality_matches(h, "woodland partners ", "IQF Strawberries", ["53222", "53221"])
            self.assertEqual(exacto["brix_ph"]["brix"], "7.1")
            self.assertEqual(parciales, [])
            exacto, parciales = find_quality_matches(h, "Woodland Partners", "IQF Strawberries", ["53221", "53999"])
            self.assertIsNone(exacto)
            self.assertEqual(len(parciales), 1)
            exacto, parciales = find_quality_matches(h, "Otro Cliente", "IQF Strawberries", ["53221", "53222"])
            self.assertIsNone(exacto)
            self.assertEqual(parciales, [])


class RegistryTests(unittest.TestCase):
    def test_registro_con_ruta_y_lectura(self):
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            self.skipTest("openpyxl no instalado")
        with tempfile.TemporaryDirectory() as tmp:
            registrar_coa([["01/01/2026 10:00", "E-00001", "Cli", "PO1", "Prod", "53221", 100,
                            "COA.docx", str(Path(tmp) / "COA.docx")]], tmp)
            registrar_coa([["02/01/2026 10:00", "E-00002", "Cli", "PO2", "Prod", "53222", 50,
                            "COA2.docx", str(Path(tmp) / "COA2.docx")]], tmp)
            filas = load_coa_registry(tmp)
            self.assertEqual([f["Embarque"] for f in filas], ["E-00002", "E-00001"])
            self.assertTrue(filas[0]["Ruta Archivo"].endswith("COA2.docx"))


if __name__ == "__main__":
    unittest.main()
