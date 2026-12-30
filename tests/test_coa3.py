import json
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


# ------------------------------------------------------------------ v4.2: controles antes y después de emitir
def test_fuera_de_limite():
    import coa3_control as C
    fm, fc = C.fuera_micro, C.fuera_calidad
    assert fm("<5.000 cfu/g", "100000") and fm("<5,000 cfu/g", "6500") and not fm("<100,000 cfu/g", "2800")
    assert fm("<10 cfu/g", "<10") is False and fm("<10 cfu/g", "10") is True and fm("<100 cfu/g", "NE: 1,0x10^1") is False
    assert fm("Negative in 25g", "Absence") is False and fm("Absent / 25g", "Positive") is True
    assert fm("(1,000 – 5,000) cfu/g < 5,000 CFU/g combined yeast and mold", "4999") is False
    assert fm("", "5") is None and fm("<10 cfu/g", "") is None and fm("Negative in 25g", "<10") is None
    assert fc("5%", "32.5%") and fc("5%", "5%") is False and fc("5%; 1%", "4.3%") is False and fc("2.5%", "4.6%")
    assert fc("180 to 550 units / lb (454g)", "0") and fc("7 - 13", "10,8") is False and fc("3.2 – 4.0", "4.6")
    assert fc(">8", "12º") is False and fc(">17", "16") and fc("12+-2", "14") is False
    assert fc("None", "None") is False and fc("None", "2") and fc("1/440 Lb.", "0") is False
    assert fc("1/32″", "1") is None and fc("N/A", "3") is None


def _fila(no, prod, lotes="1", **k):
    import coa3_registro as R
    return {**dict.fromkeys(R.COLUMNAS, ""), "N° COA": no, "Producto": prod, "Lotes": lotes, **k}


def test_numeracion_desde_el_registro():
    import coa3_control as C
    reg = [_fila("COA-E010191-01", "MANGO (PERU)"), _fila("COA-E010191-01", "MANGO"), _fila("COA-E010191-02", "FRESA"),
           _fila("COA-E010191-02-R02", "FRESA"), _fila("COA-E0101-01", "OTRO")]
    n = C.numerar(reg, "COA-E010191", ["FRESA", "KIWI", "MANGO (PERU)"])      # otro orden, uno nuevo
    assert (n["FRESA"]["base"], n["FRESA"]["rev"], n["FRESA"]["anterior"]) == ("COA-E010191-02", 2, "COA-E010191-02-R02")
    assert (n["KIWI"]["base"], n["KIWI"]["rev"]) == ("COA-E010191-03", 0)
    assert (n["MANGO (PERU)"]["base"], n["MANGO (PERU)"]["rev"]) == ("COA-E010191-01", 1)
    assert C.numerar([], "COA-E1", ["A", "B"])["B"]["base"] == "COA-E1-02" and C.numero("COA-E1-02", 3) == "COA-E1-02-R03"
    man = [_fila("COA-M261230-01", "MANGO", Cliente="Uno")]
    assert C.numerar(man, "COA-M261230", ["MANGO"], manual=True, cliente="Dos")["MANGO"]["base"] == "COA-M261230-02"
    assert C.numerar(man, "COA-M261230", ["MANGO"], manual=True, cliente="Uno")["MANGO"]["rev"] == 1


def test_formato_renombrado_se_sigue():
    import coa3_registro as R
    ren = {"A": "B", "B": "C", "X": "Y", "Y": "X"}
    assert R.formato_vigente("A", {"C": {}}, ren) == "C" and R.formato_vigente("X", {"C": {}}, ren) == ""


def test_parametros_de_regla_se_exigen_y_no_se_inventan():
    import coa3_doc as D
    import coa3_registro as R
    import coa3_specs as S
    from coa_formats import DEFAULT_MICRO_FORMATS as F
    st = S.Store()
    st.reglas = json.loads(json.dumps(S.REGLAS_DEFAULT))
    gv = F["VLM Great Value"]
    completo = st.formato_completo("VLM Foods", "BERRY MEDLEY GREAT VALUE", gv)
    assert [p["clave"] for p in completo["parametros"]][-2:] == ["HepA", "Norovirus"] and len(gv["parametros"]) == 7
    assert "Hepatitis A" in R.faltan_micro(completo, {"Listeria": "None detected"})
    lotes = [{"lote": "1", "cajas": 1, "neto": 1, "bruto": 1, "produccion": None, "vencimiento": None}]
    m = D.construir_modelo(store=st, info={"cliente": "VLM Foods"}, producto="BERRY MEDLEY GREAT VALUE", lotes=lotes, ficha=None,
                           formato_nombre="VLM Great Value", formato=gv, micro_resultados={}, calidad=[], brix={}, ph={}, coa_no="X")
    assert m["micro_res"] == {} and m["micro_cols"][-1]["spec"].replace(" ", "") == "Negativein25g"
    vlm = st.formato_completo("VLM Foods", "STRAWBERRIES", F["VLM Kit Estándar"])
    assert [p["clave"] for p in vlm["parametros"]].count("HepA") == 1


def test_pegar_micro_desde_excel():
    import coa3_control as C
    from coa_formats import DEFAULT_MICRO_FORMATS as F
    prods = {"FRESA": ["63071", "63081"], "MANGO": ["63071"]}
    fm = {"FRESA": F["Estándar"], "MANGO": F["Estándar"]}
    t = "Lote\tProducto\tRecuento total\tLevaduras\tMohos\tpH\n63071-2\tFRESA\t2.800\t740\t\t3\n63081\tFRESA\t<10\t20\t30\t4\n99999\tFRESA\t1\t1\t1\t1"
    c, av, no = C.leer_pegado(t, prods, fm)
    assert c == {("FRESA", "63071"): {"TPC": "2.800", "Yeast": "740"}, ("FRESA", "63081"): {"TPC": "<10", "Yeast": "20", "Mold": "30"}}
    assert no == ["pH"] and any("99999" in a for a in av)
    # al revés: parámetros hacia abajo; el lote repetido en dos productos va al que está abierto
    c, av, _ = C.leer_pegado("Parámetro\t63071\t63081\nTotal Plate Count\t5\t6\nE. coli\t<10\t<10", prods, fm, "FRESA")
    assert c[("FRESA", "63071")] == {"TPC": "5", "Ecoli": "<10"} and ("MANGO", "63071") not in c
    c, av, _ = C.leer_pegado("Lote\tTPC\n63071\t5", prods, fm)
    assert not c and "varios productos" in av[0]
    # n1 a n5: cinco filas por lote, con la celda del lote combinada
    gv = {"KIT": F["VLM Great Value"]}
    t = "Lot\tn\tTPC\tSalmonella\n555\tn1\t10\tNone detected\n" + "\n".join(f"\tn{i}\t{i}0\t" for i in range(2, 6))
    c, _, _ = C.leer_pegado(t, {"KIT": ["555"]}, gv)
    assert c[("KIT", "555")] == {**{f"TPC_n{i}": f"{i}0" for i in range(1, 6)}, "Salmonella": "None detected"}
    assert C.leer_pegado("hola", prods, fm)[0] == {}


def test_comparar_lotes_y_buscar_lote(tmp_path, monkeypatch):
    from datetime import datetime
    import coa3_control as C
    monkeypatch.setattr(C, "DIR_EMITIDOS", str(tmp_path / "emitidos"))
    f = datetime(2026, 10, 19)
    a = {"P": [{"lote": "1", "cajas": 111, "neto": 5, "bruto": 6, "produccion": f}]}
    b = {"P": [{"lote": "1", "cajas": 280.0, "neto": 5.0, "bruto": 6, "produccion": f}, {"lote": "2", "cajas": 1}], "Q": [{"lote": "9", "cajas": 1}]}
    assert C.comparar_lotes(a, b) == [("P", "1", "Cajas", "111", "280"), ("P", "2", "Lote", "no estaba", "1 cajas"),
                                      ("Q", "", "Producto", "no estaba", "nuevo")]
    assert C.comparar_lotes(b, b) == []
    reg = [_fila("COA-E1-01", "P", "630712, 63071", Embarque="E-1"), _fila("COA-E1-01-R02", "P", "63071", Embarque="E-1", **{"Reemplaza a": "COA-E1-01"})]
    borr = [{"info": {"embarque": "E-2"}, "lotes": {"P": [{"lote": "63071", "cajas": 3}]}}, {"info": {"embarque": "E-1"}, "lotes": {"P": [{"lote": "63071", "cajas": 3}]}}]
    r = C.buscar_lote("63071-2", reg, borr)
    assert [x["Estado"] for x in r] == ["Vigente", "Borrador, sin emitir", "Reemplazado"] and r[1]["Embarque"] == "E-2"


def test_respaldo_y_restauracion(tmp_path, monkeypatch):
    import coa3_control as C
    import coa3_specs as S
    d = tmp_path / "COA3"
    (d / "borradores").mkdir(parents=True)
    (d / "reglas.json").write_text("bueno")
    (d / "borradores" / "a.json").write_text("viejo")
    (tmp_path / "config.json").write_text("cfg")
    monkeypatch.setattr(S, "DIR", str(d))
    monkeypatch.setattr(S, "APP_DIR", str(tmp_path))
    monkeypatch.setattr(C, "DIR_RESPALDOS", str(tmp_path / "R"))
    assert C.respaldo_diario() and not C.respaldo_diario()
    (d / "reglas.json").write_text("malo")
    (d / "borradores" / "a.json").write_text("nuevo")
    assert C.restaurar(C.listar_respaldos()[0][0], ["ajustes"]) == 2
    assert (d / "reglas.json").read_text() == "bueno" and (d / "borradores" / "a.json").read_text() == "nuevo"
    assert len(C.listar_respaldos()) == 2


def test_registro_antiguo_recibe_columnas_nuevas(tmp_path, monkeypatch):
    from openpyxl import Workbook, load_workbook
    import coa3_registro as R
    ruta = tmp_path / "Registro.xlsx"
    wb = Workbook()
    wb.active.append(R.COLUMNAS[:16])
    wb.active.append(["x"] * 16)
    wb.save(ruta)
    monkeypatch.setattr(R, "F_REGISTRO", str(ruta))
    monkeypatch.setattr(R, "F_PENDIENTE", str(tmp_path / "p.csv"))
    assert R.registrar([_fila("COA-E1-01", "P", Motivo="cajas")]) == ""
    assert [c.value for c in load_workbook(ruta).active[1]] == R.COLUMNAS and R.leer_registro()[1]["Motivo"] == "cajas"
    ruta.write_text("dañado")
    assert "en espera" in R.registrar([_fila("COA-E1-02", "P")]) and (tmp_path / "p.csv").exists()
