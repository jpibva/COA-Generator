import os

import coa3_doc as D
import coa3_specs as S


def test_corto_spec():
    assert D.corto_spec("<50.000 cfu/g") == "<50,000"
    assert D.corto_spec("Negative in 25g") == "Neg./25 g"
    assert D.corto_spec("< 10,000 CFU/g combined yeast and mold") == "<10,000 (Y+M)"


def test_excepcion_woolworths():
    st = S.Store.__new__(S.Store)
    st.reglas = dict(S.REGLAS_DEFAULT)
    st.plantillas = []
    ficha = {"codigo": "FT0198", "micro": [{"clave": "ecoli", "spec": "<3 cfu/g"}]}
    spec, origen = st.spec_micro("WOOLWORTHS LTD", ficha, "ecoli")
    assert spec == "<10 cfu/g" and origen.startswith("Excepción")
    spec, _ = st.spec_micro("OTRO CLIENTE", ficha, "ecoli")
    assert spec == "<3 cfu/g"


def test_defectos_una_fruta_sin_prefijo():
    f = {"defectos": [{"clave": "color", "parametro": "Color variation", "parametro_original": "Color",
                       "fruta": "Cherries", "limite": "5%"},
                      {"clave": "fm", "parametro": "Foreign matter", "parametro_original": "Foreign",
                       "fruta": "Cherries", "limite": "None / Ninguno"}]}
    assert S.defectos_para_coa(f) == [{"parametro": "Color variation", "limite": "5%"},
                                      {"parametro": "Foreign matter", "limite": "None"}]


def test_pdf_y_docx_muchos_lotes(tmp_path):
    import datetime
    lotes = [{"lote": f"6{100 + i:03d}1", "cajas": 100, "neto": 1000, "bruto": 1100,
              "produccion": datetime.datetime(2026, 6, 1) + datetime.timedelta(days=i),
              "vencimiento": None, "peso_unidad": "10"} for i in range(60)]
    m = {"coa_no": "COA-E000001-01", "fecha_emision": datetime.datetime(2026, 12, 16), "cliente": "TEST",
         "producto": "IQF STRAWBERRIES", "embarque": "E-000001", "po": "1", "contenedor": "", "sello": "",
         "recorder": "", "carga": "", "ficha": "FT0001", "ficha_rev": "", "lotes": lotes, "cajas": 6000,
         "neto": 60000, "bruto": 66000, "peso_unidad": "10", "rango_prod": None, "rango_venc": None,
         "calidad": [{"parametro": "Stem", "limite": "1 un", "resultado": "0"}], "brix": {}, "ph": {},
         "organoleptico": [], "pesticidas": "x", "micro_tipo": "simple",
         "micro_cols": [{"clave": "TPC", "nombre": "Total Plate Count", "clave_std": "tpc", "spec": "<50,000",
                         "origen": "", "n_series": False}],
         "micro_res": {l["lote"]: {"TPC": "10"} for l in lotes}, "firmante": "A", "cargo": "B", "firma_img": "",
         "logo_img": "", "empresa": "E", "direccion": "D"}
    D.generar_pdf(m, str(tmp_path / "a.pdf"))
    D.generar_docx(m, str(tmp_path / "a.docx"))
    import pdfplumber
    with pdfplumber.open(str(tmp_path / "a.pdf")) as pdf:
        assert len(pdf.pages) >= 2
        assert "61591" in pdf.pages[-1].extract_text() or "61591" in "".join(p.extract_text() for p in pdf.pages)
    assert os.path.getsize(tmp_path / "a.docx") > 0


def test_excel_ida_y_vuelta(tmp_path):
    fichas = [{"codigo": "FT0001", "producto": "IQF Strawberries", "marca": "Estándar", "organico": True,
               "revision": "May 2026", "brix": "7 - 12", "ph": "3.2 - 4.0", "archivo": "x.pdf",
               "defectos": [{"clave": "", "parametro": "Stem", "parametro_original": "Stem", "fruta": "",
                             "detalle": "", "limite": "1 un"}],
               "micro": [{"clave": "tpc", "parametro": "Total Plate Count", "spec": "<100,000 cfu/g"}]}]
    ruta = str(tmp_path / "b.xlsx")
    S.exportar_excel(fichas, [{"cliente": "VLM", "producto": "Mix", "organico": False,
                               "micro": {"hepa": "Negative"}}], ruta)
    f, p = S.leer_excel(ruta)
    assert f[0]["codigo"] == "FT0001" and f[0]["organico"] is True
    assert f[0]["defectos"][0]["limite"] == "1 un"
    assert f[0]["micro"][0]["spec"] == "<100,000 cfu/g"
    assert p[0]["micro"]["hepa"] == "Negative"


def test_promedio_redondeado_a_medio():
    assert S.promedio_limite("A: 10%; B: 3%; C: 5%")[0] == "6%"
    assert S.promedio_limite("A: 3%; B: 3%; C: 2 %; D: 2%; E: 1%")[0] == "2%"      # 2,2 -> 2
    assert S.promedio_limite("A: 5%; B: 4%; C: 5%; D: 3%; E: 1%")[0] == "3.5%"    # 3,6 -> 3,5
    assert S.promedio_limite("A: 5%; B: 5.6%")[0] == "5.5%"                         # 5,3 -> 5,5


def test_fmt_resultado():
    import coa3_doc as D
    assert D.fmt_resultado("°Brix", "12º") == "12"
    assert D.fmt_resultado("Insect damage", "0.00 %") == "0%"
    assert D.fmt_resultado("Color", "1,30%") == "1.3%"
    assert D.fmt_resultado("Color", "2.5%") == "2.5%"
    assert D.fmt_resultado("Stem", "1") == "1"
    assert D.fmt_resultado("Foreign matter", "None") == "None"


def test_texto_por_posicion_ordena_pl_desordenado():
    """Algunos PL guardan el texto desordenado; se debe leer según la posición en la página."""
    from coa_pdf import _texto_por_posicion

    class Pagina:
        def extract_words(self, **kw):
            w = lambda t, x, y: {"text": t, "x0": x, "top": y}
            # orden interno revuelto, como en los PL E-10192 / E-10193
            return [w("63201", 69, 470), w("Product:", 63, 416), w("63091", 69, 327), w("Product:", 63, 284),
                    w("1.680", 120, 327), w("6.098,s40", 200, 327), w("PEACHES", 110, 284),
                    w("BERRY", 110, 416), w("240", 120, 470)]

        def extract_text(self, **kw):
            return ""

    t = _texto_por_posicion(Pagina()).splitlines()
    assert t == ["Product: PEACHES", "63091 1.680 6.098,40", "Product: BERRY", "63201 240"]


def test_porcentaje_segun_limite():
    import coa3_doc as D
    assert D.es_porcentaje("3%") and not D.es_porcentaje("1 unit / 1 lb")
    assert D.fmt_resultado("Color", "0", "2%") == "0%"
    assert D.fmt_resultado("Color", "1,5", "2%") == "1.5%"
    assert D.fmt_resultado("Stem", "0", "1 unit") == "0"


def test_no_promedia_subcriterios_de_una_fruta():
    """'3% (light/dark); 0% (green)' son dos criterios del arándano, no ingredientes de un mix."""
    assert S.promedio_limite("3% (light/dark); 0% (green)") == ("3% (light/dark); 0% (green)", False)
    assert S.promedio_limite("10%; 3%") == ("10%; 3%", False)
    assert S.promedio_limite("Blueberries: 2%; Raspberries: 3%") == ("2.5%", True)


def test_revisor_sugerencias():
    import coa3_revisor as V
    sug, mot = V.analizar("Overmature / crushed", "10%; 3%")
    assert sug == "10% (overmature); 3% (crushed)" and mot
    sug, mot = V.analizar("Extraneous vegetable matter", "1 unit 1/16´´sq")
    assert sug == "1 unit 1/16″ sq"
    sug, mot = V.analizar("Stem", "Máximo 1 unidad por caja")
    assert "per case" in sug and "Max." in sug
    assert V.analizar("Color variation", "3%") == ("3%", [])
    assert V.analizar("Mould damage", "A: 1%; B: 2%", es_mezcla=True)[1] == []
    defs = [{"parametro": "Color variation", "parametro_original": "Inmature fruits", "limite": "5%"},
            {"parametro": "Color variation", "parametro_original": "Uncolored Fruits", "limite": "1%"}]
    assert V.etiquetas_de_ficha(defs, "Color variation", ["5%", "1%"]) == "5% (immature); 1% (uncolored)"


def test_s_suelta_de_kgs_en_cualquier_posicion():
    """E-10191: la 's' de 'Kgs' quedó antes del número ('s2.116,80') y se perdía el lote."""
    from coa_pdf import _texto_por_posicion

    class Pagina:
        def extract_words(self, **kw):
            w = lambda t, x, y: {"text": t, "x0": x, "top": y}
            return [w("62931", 69, 327), w("560", 120, 327), w("1.780,80", 200, 327), w("s2.116,80", 280, 327),
                    w("20/10/2026", 380, 327), w("62921", 69, 338), w("280", 120, 338), w("890,40s", 200, 338),
                    w("s", 250, 338), w("1.058,40", 280, 338), w("19/10/2026", 380, 338)]

        def extract_text(self, **kw):
            return ""

    assert _texto_por_posicion(Pagina()).splitlines() == [
        "62931 560 1.780,80 2.116,80 20/10/2026", "62921 280 890,40 1.058,40 19/10/2026"]


def test_ordenar_tablas():
    import coa3_tablas as T
    o = lambda v, d=False: [x for x, _ in T.ordenar([(x, x) for x in v], d)]
    assert o(["Mango", "ápio", "Banana", ""]) == ["ápio", "Banana", "Mango", ""]
    assert o(["Mango", "—", "Banana"], True) == ["Mango", "Banana", "—"]
    assert o(["21-12-2026 08:43", "02-01-2027 10:00", "17-12-2026 15:40"]) == [
        "17-12-2026 15:40", "21-12-2026 08:43", "02-01-2027 10:00"]
    assert o(["March 2025", "December 2024", "May 2026"]) == ["December 2024", "March 2025", "May 2026"]
    assert o(["22,848", "280", "4.560"]) == ["280", "4.560", "22,848"]
    assert o(["E-10191", "E-9999"]) == ["E-9999", "E-10191"]
    assert T.calza("berry walmart", "Triple BERRY", "SPECS WALMART") and not T.calza("mango", "berry")


def test_buscar_pl(tmp_path):
    import coa3_tablas as T
    for n in ("PL E-10191.pdf", "PL E-10191 rial.pdf", "PL E-10192.pdf", "PL E-101910.pdf", "nota 10191.txt"):
        (tmp_path / n).write_bytes(b"")
    nombres = lambda q: sorted(os.path.basename(r) for r, _ in T.buscar_pl(str(tmp_path), q))
    assert nombres("10191") == nombres("E-010191") == ["PL E-10191 rial.pdf", "PL E-10191.pdf"]
    assert nombres("rial") == ["PL E-10191 rial.pdf"]
    assert nombres("99999") == nombres("") == []


def test_calculadora_de_valores():
    import coa3_revisor as V
    assert V.partir("5%; 1%") == ["5%", "1%"] and V.partir("1% 0%") == ["1%", "0%"]
    assert V.partir("1 unit per bag") == ["1 unit per bag"]
    assert V.promediar(["5%", "1%"]) == ("3%", "")
    assert V.promediar(["5%", "0%"]) == ("2.5%", "")
    assert V.promediar(["1%", "1%", "2%", "0,5%"], redondear=False) == ("1.12%", "")
    assert V.promediar(["1%", "0"]) == ("0.5%", "")
    assert V.promediar(["Max. 5%", "Max.2%"]) == ("Max. 3.5%", "")
    assert V.promediar(["5%", "4 un"])[0] == "" and "distintas" in V.promediar(["5%", "4 un"])[1]
    assert V.promediar(["1/16″ sq"])[0] == ""
    assert V.valores_de("3% (light/dark); 0% (green)")[1] == {"texto": "0%", "valor": 0.0, "unidad": "%",
                                                              "etiqueta": "green"}
    assert V.con_etiquetas([("5%", "immature"), ("1%", "")]) == "5% (immature); 1%"
    assert "sin etiqueta" in V.analizar("Color variation", "5% 0%")[1][0]
    assert V.analizar("Damage (mechanical / sun)", "2%; 1%")[0] == "2% (mechanical); 1% (sun)"


FMT = {"tipo": "simple", "parametros": [{"clave": "TPC", "nombre": "TPC", "ingresar": True},
                                        {"clave": "Salm", "nombre": "Salmonella", "defecto": "Negative"}]}


def test_micro_completa_no_cuenta_valores_por_defecto():
    import coa3_registro as R
    assert R.faltan_micro(FMT, {"TPC": "", "Salm": "Negative"}) == ["TPC"]
    assert R.faltan_micro(FMT, {"TPC": "200", "Salm": "Negative"}) == []
    assert R.faltan_micro(FMT, {"TPC": "200"}) == ["Salmonella"] and R.faltan_micro(FMT, {}) == ["TPC"]
    serie = {"tipo": "n_series", "parametros": [{"clave": "TPC", "nombre": "TPC", "ingresar": True, "n_series": True}]}
    assert R.faltan_micro(serie, {f"TPC_n{i}": "10" for i in range(1, 4)}) == ["TPC (3 de 5)"]
    est = {"productos": ["P"], "lotes": {"P": [{"lote": "1"}, {"lote": "2"}]}, "formatos": {"P": "F"},
           "calidad": {"P": {"orden": [{"parametro": "Stem", "resultado": "0"}, {"parametro": "pH", "resultado": ""}]}},
           "micro": {"P": {"1": {"TPC": "200", "Salm": "Negative"}, "2": {"TPC": "", "Salm": "Negative"}}}}
    assert R.avance(est, "P", {"F": FMT}) == (1, 2, 1, 2)


def test_borrador_con_trabajo_se_respalda_antes_de_pisarlo(tmp_path, monkeypatch):
    import coa3_registro as R
    monkeypatch.setattr(R, "DIR_BORRADORES", str(tmp_path))
    con = {"productos": ["P"], "calidad": {"P": {"orden": [{"parametro": "Stem", "resultado": "0"}]}}, "micro": {}}
    R.guardar_borrador("e-1", con)
    R.guardar_borrador("e-1", con)
    assert R.listar_borradores(anteriores=True) == []
    R.guardar_borrador("e-1", {"productos": ["P"], "calidad": {}, "micro": {}})
    (clave, _), = R.listar_borradores(anteriores=True)
    assert R.leer_borrador(clave)["calidad"] == con["calidad"]
    assert len(R.listar_borradores()) == 1


def test_registro_vigente():
    import coa3_registro as R
    f = lambda n, r="": {"N° COA": n, "Reemplaza a": r}
    filas = [f("A-01"), f("A-01"), f("B-01"), f("B-01-R02", "B-01")]
    assert R.vigentes(filas) == [filas[1], filas[3]] and R.vigentes(filas)[0] is filas[1]


def test_temas_se_leen_y_se_aplican():
    import tkinter as tk
    from tkinter import ttk

    import pytest
    import coa_tema as Z
    for nombre in Z.TEMAS:
        c = Z.paleta(nombre)
        for k in ("fg", "nota", "info", "ok", "aviso", "mal"):
            assert min(Z.contraste(c[k], c[f]) for f in ("bg", "campo", "alt")) >= 4.5, (nombre, k)
        assert Z.contraste(c["accent"], c["accent_txt"]) >= 4.5, nombre
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("sin pantalla")
    try:
        for w in (ttk.Button, ttk.Entry, ttk.Combobox, ttk.Checkbutton, ttk.Radiobutton, ttk.Treeview, ttk.Notebook,
                  ttk.Labelframe, ttk.Scrollbar, ttk.Progressbar, tk.Text, tk.Menu):
            x = w(root)
            if w is not tk.Menu:
                x.pack()
        for nombre in list(Z.TEMAS) * 2:
            Z.aplicar(root, nombre)
            root.update()
    finally:
        root.destroy()


def test_lotes_con_letras():
    """E-10217: el lote '12316VAL' no se reconocía porque se exigían 5 dígitos."""
    import coa3_doc as D
    from coa_pdf import FILA_LOTE, base_lote
    texto = ("Product: BLACKBERRIES\n12316VAL 3.640 16.525,60 18.709,60 23/11/2026 23/11/2028\n"
             "63071-2 280 1.016,40 1.200,00 03/11/2026\nVF-2210 10 100,00 110,00 01/11/2026 01/11/2028\n"
             "Total: 3.640 Cases 16.525,60 Kgs 18.709,60 Kgs\nEx-Factory: 07/12/2026\n4,54 Kgs")
    assert [(m["lote"], m["cajas"], m["venc"]) for m in FILA_LOTE.finditer(texto)] == [
        ("12316VAL", "3.640", "23/11/2028"), ("63071-2", "280", None), ("VF-2210", "10", "01/11/2028")]
    assert [base_lote(x) for x in ("63071-2", "12316VAL", "VF-2210", "63071")] == ["63071", "12316VAL", "VF-2210", "63071"]
    fila = lambda lote: {"producto": "P", "lote": lote, "cantidad": "5", "fecha_produccion": "23/11/2026"}
    assert [(x["lote"], x["cajas"]) for x in D.agrupar_lotes([fila("63071-1"), fila("63071-2"), fila("12316VAL")], "P")] == [
        ("12316VAL", 5), ("63071", 10)]


def test_sysco_lleva_hepatitis_y_norovirus():
    import coa3_registro as R
    from coa_detect import _detect_micro_format
    from coa_formats import DEFAULT_MICRO_FORMATS as F
    assert _detect_micro_format("SYSCO MERCHANDISING AND SUPPLY", "BLACKBERRIES SYSCO 2X5LB") == "Sysco"
    claves = [p["clave"] for p in F["Sysco"]["parametros"]]
    assert claves == [p["clave"] for p in F["Estándar"]["parametros"]] + ["HepA", "Norovirus"]
    lotes = {"12316VAL": {"TPC": "2800", "Salmonella": "Absence"}, "2": {}}
    R.completar_defecto(F["Sysco"], lotes)
    assert lotes["12316VAL"]["HepA"] == lotes["12316VAL"]["Norovirus"] == "Negative"
    assert lotes["12316VAL"]["Salmonella"] == "Absence" and lotes["2"] == {}
