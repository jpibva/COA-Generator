import unittest

try:
    import Generador_COA as g
except Exception as exc:  # entorno sin Tk/PIL
    g = None
    _err = exc


@unittest.skipIf(g is None, "Generador_COA no importable en este entorno")
class PdfNumberTests(unittest.TestCase):
    def test_boxes(self):
        casos = {"500": "500", "500,00": "500", "500.00": "500", "1.200": "1200",
                 "1,200": "1200", "1.200,00": "1200", "1,200.00": "1200"}
        for txt, esperado in casos.items():
            self.assertEqual(g._parse_pdf_boxes(txt), esperado, txt)

    def test_weights(self):
        casos = {"1.234,56": "1234.56", "1,234.56": "1234.56", "12,5": "12.5",
                 "10.000": "10000", "9.072,00": "9072"}
        for txt, esperado in casos.items():
            self.assertEqual(g._parse_pdf_weight(txt), esperado, txt)


@unittest.skipIf(g is None, "Generador_COA no importable en este entorno")
class FechaTests(unittest.TestCase):
    def test_formatos_aceptados(self):
        for txt in ("05/03/2026", "05-03-2026", "05/03/26", "05-03-26"):
            self.assertEqual(g._calcular_exp(txt, 2), "05-03-2028", txt)

    def test_bisiesto(self):
        self.assertEqual(g._calcular_exp("29/02/2024", 3), "28-02-2027")

    def test_invalida(self):
        self.assertEqual(g._calcular_exp("sin fecha", 3), "")

    def test_años_por_cliente(self):
        self.assertEqual(g.años_vencimiento("INABATA KOREA"), 3)
        self.assertEqual(g.años_vencimiento("Livemore Inc"), 2)
        self.assertIsNone(g.años_vencimiento("Woodland Partners"))


@unittest.skipIf(g is None, "Generador_COA no importable en este entorno")
class FormatoCalidadTests(unittest.TestCase):
    def test_tildes(self):
        disponibles = ["Arilos", "Arándano", "Piña", "Frambuesa", "Frambuesa / Crumble"]
        self.assertEqual(g._resolve_format_name("Arandano", disponibles), "Arándano")
        self.assertEqual(g._resolve_format_name("Pina", disponibles), "Piña")
        self.assertEqual(g._resolve_format_name("Frambuesa / Crumble", disponibles), "Frambuesa / Crumble")


if __name__ == "__main__":
    unittest.main()


@unittest.skipIf(g is None, "Generador_COA no importable en este entorno")
class AliasTests(unittest.TestCase):
    def setUp(self):
        self._prev = g.config.get("client_aliases")
        g.config["client_aliases"] = [{"alias": "woodland partners", "canonico": "Woodland Partners"},
                                      {"alias": "WP Foods", "canonico": "Woodland Partners"}]

    def tearDown(self):
        g.config["client_aliases"] = self._prev or []

    def test_alias(self):
        self.assertEqual(g.canonical_client("WOODLAND PARTNERS, LLC"), "Woodland Partners")
        self.assertEqual(g.canonical_client("wp foods"), "Woodland Partners")
        self.assertEqual(g.canonical_client("Woodlands Inc"), "Woodlands Inc")

    def test_historial_calidad_con_alias(self):
        from coa_storage import find_quality_matches
        h = {"k": {"cliente": "Woodland Partners LLC", "producto": "IQF Strawberries", "lotes": ["1", "2"],
                   "fecha": "01/01/2026 10:00", "brix_ph": {}, "defectos": {}}}
        exacto, _ = find_quality_matches(h, "WP Foods", "IQF Strawberries", ["2", "1"],
                                         normalizar_cliente=g.canonical_client)
        self.assertIsNotNone(exacto)
