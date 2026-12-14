import tempfile
import unittest
from pathlib import Path

from coa_storage import (
    export_micro_history_xlsx,
    load_config,
    load_micro_history,
    save_micro_history_record,
)

try:
    import openpyxl  # noqa: F401
    OPENPYXL = True
except ImportError:
    OPENPYXL = False


@unittest.skipUnless(OPENPYXL, "openpyxl no instalado")
class MicroSQLiteTests(unittest.TestCase):
    def test_migracion_desde_excel_y_exportacion(self):
        config = load_config()
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = str(Path(tmp) / "Historial_Microbiologia.xlsx")
            db = str(Path(tmp) / "Historial_Microbiologia.db")
            # historial antiguo en Excel
            save_micro_history_record("Cliente Demo", "Blueberry 400g", "L1", {"TPC": "100"}, config,
                                      formato_nombre="Estándar", history_file=xlsx)
            # primer uso de SQLite: migra el Excel solo
            h = load_micro_history(db)
            self.assertEqual(h[("cliente demo", "blueberry", "L1")]["TPC"], "100")
            # nuevo resultado y actualización del mismo lote (una sola fila por formato)
            save_micro_history_record("Cliente Demo", "Blueberry 400g", "L1", {"TPC": "250", "Yeast": "5"}, config,
                                      formato_nombre="Estándar", history_file=db)
            save_micro_history_record("Cliente Demo", "Blueberry 400g", "L2", {"TPC": "300"}, config,
                                      formato_nombre="Estándar", history_file=db)
            h = load_micro_history(db)
            self.assertEqual(h[("cliente demo", "blueberry", "L1")]["TPC"], "250")
            self.assertEqual(h[("cliente demo", "blueberry", "L1")]["Yeast"], "5")
            self.assertIn(("cliente demo", "blueberry", "L2"), h)
            # exportación a Excel con el formato de siempre
            out = str(Path(tmp) / "export.xlsx")
            self.assertEqual(export_micro_history_xlsx(out, db), 2)
            import openpyxl
            ws = openpyxl.load_workbook(out)["Estándar"]
            self.assertEqual(ws.max_row, 3)
            self.assertEqual([c.value for c in ws[1]][:4], ["Cliente", "Producto", "Lote", "TPC"])


if __name__ == "__main__":
    unittest.main()
