from coa_importar_plantillas import parse_spec


def test_parse_spec_miles_con_punto():
    assert parse_spec("<50.000 cfu/g") == ("<", 50000.0, "cfu/g")


def test_parse_spec_menor_igual():
    assert parse_spec("≤ 10000 CFU/g") == ("<=", 10000.0, "CFU/g")


def test_parse_spec_cualitativo():
    assert parse_spec("Negative in 25g") == (None, None, "")


def test_canon_nombres():
    from coa_fichas import NOMBRES_DEFECTOS, NOMBRES_MICRO, canon
    assert canon("Aerobic plate count / Aerobios Mesófilos", NOMBRES_MICRO)[0] == "tpc"
    assert canon("Total Coliforms", NOMBRES_MICRO)[0] == "coliforms"
    assert canon("Escherichia coli", NOMBRES_MICRO)[0] == "ecoli"
    assert canon("Damage caused by mold, mechanical action, or insect", NOMBRES_DEFECTOS)[0] == "damage_combo"
    assert canon("Overmature and crushed", NOMBRES_DEFECTOS)[0] == "overmature"


def test_misma_spec():
    from coa_base_specs import misma_spec
    assert misma_spec("Negative in 125g", "None detected/125g")
    assert misma_spec("<100.000 cfu/g", "<100,000 cfu/g")
    assert not misma_spec("<50.000 cfu/g", "<100,000 cfu/g")
