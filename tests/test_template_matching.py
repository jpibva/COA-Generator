import unittest

from coa_template_match import is_mix_text, score_template_candidate


class TemplateMatchingTests(unittest.TestCase):
    def test_exact_product_and_client_score_higher_than_generic_candidate(self):
        exact = score_template_candidate(
            "Organic Strawberry",
            "Trader Joe's",
            "/templates/Trader Joes/Template_Organic_Strawberry.docx",
            {"organic", "template"},
        )
        generic = score_template_candidate(
            "Organic Strawberry",
            "Trader Joe's",
            "/templates/General/Template_Mix.docx",
            {"organic", "template"},
        )
        self.assertGreater(exact, generic)

    def test_mix_template_is_penalized_for_non_mix_product(self):
        regular = score_template_candidate(
            "Blueberry",
            "Woodland Partners",
            "/templates/Woodland/Template_Blueberry.docx",
            {"template"},
        )
        mix = score_template_candidate(
            "Blueberry",
            "Woodland Partners",
            "/templates/Woodland/Template_Mix.docx",
            {"template"},
        )
        self.assertGreater(regular, mix)

    def test_typo_en_producto_igual_encuentra_su_fruta(self):
        ok = score_template_candidate("Sliced Strawberies 4lb", "Woodland Partners",
                                      "/t/Woodland/Template_Strawberry.docx")
        otra = score_template_candidate("Sliced Strawberies 4lb", "Woodland Partners",
                                        "/t/Woodland/Template_Blueberry.docx")
        self.assertGreater(ok, 4)
        self.assertGreater(ok, otra)

    def test_mix_prefiere_plantilla_mix(self):
        mix = score_template_candidate("Triple Berry Blend", "Woodland Partners", "/t/Woodland/Template_Mix.docx")
        pura = score_template_candidate("Triple Berry Blend", "Woodland Partners", "/t/Woodland/Template_Strawberry.docx")
        self.assertGreater(mix, pura)

    def test_cliente_exclusivo_bloqueado(self):
        s = score_template_candidate("Strawberry", "Woodland Partners", "/t/Camerican/Template_Strawberry.docx")
        self.assertLess(s, 0)

    def test_deteccion_mix(self):
        self.assertTrue(is_mix_text("Strawberries & Blueberries"))
        self.assertTrue(is_mix_text("IQF Triple Berry Blend"))
        self.assertFalse(is_mix_text("Sliced Strawberies 4lb"))


if __name__ == "__main__":
    unittest.main()
