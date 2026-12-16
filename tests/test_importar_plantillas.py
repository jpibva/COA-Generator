from coa_importar_plantillas import parse_spec


def test_parse_spec_miles_con_punto():
    assert parse_spec("<50.000 cfu/g") == ("<", 50000.0, "cfu/g")


def test_parse_spec_menor_igual():
    assert parse_spec("≤ 10000 CFU/g") == ("<=", 10000.0, "CFU/g")


def test_parse_spec_cualitativo():
    assert parse_spec("Negative in 25g") == (None, None, "")
