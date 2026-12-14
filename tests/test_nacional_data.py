"""COA Nacional: fechas, lotes, nombres y filas nuevas (datos ficticios)."""
import datetime as dt
import os
import tempfile
import unittest

from coa_nacional_data import (
    Mapeador, aprender_de_registro, calcular_nuevos, clave_nombre, formato_desde_nombre,
    leer_despachos, lote_desde_fecha, normalizar_fecha, sumar_meses,
)

MAESTRO = [
    {"material": "900001", "nombre": "ARANDANOS IQF BOU 10X1KG"},
    {"material": "900002", "nombre": "FRUTILLAS ENTERAS IQF BOU 10X1KG"},
    {"material": "900003", "nombre": "MANGO PURE BOU S/S C/A 10X1KG", "vida_util": 36},
]


class FechaLoteTests(unittest.TestCase):
    def test_lote(self):
        self.assertEqual(lote_desde_fecha(dt.date(2026, 11, 18)), "63221")
        self.assertEqual(lote_desde_fecha(dt.date(2026, 9, 14)), "62571")
        self.assertEqual(lote_desde_fecha(dt.date(2027, 1, 5)), "70051")

    def test_fechas_en_cualquier_formato(self):
        ref = dt.date(2026, 11, 24)
        esperado = dt.date(2026, 11, 18)
        for v in ("18/11/26", "18-11-2026", "18.11.2026", "2026-11-18", "18-nov-2026",
                  "18 NOV 26", 46344, dt.datetime(2026, 11, 18), "18/11", " 18-11 "):
            self.assertEqual(normalizar_fecha(v, referencia=ref), esperado, repr(v))
        # sin año y posterior a la carga -> año anterior
        self.assertEqual(normalizar_fecha("28/12", referencia=dt.date(2027, 1, 3)), dt.date(2026, 12, 28))
        self.assertIsNone(normalizar_fecha("pendiente"))
        self.assertIsNone(normalizar_fecha("31/02/2026"))

    def test_sumar_meses(self):
        self.assertEqual(sumar_meses(dt.date(2026, 11, 18), 24), dt.date(2028, 11, 18))
        self.assertEqual(sumar_meses(dt.date(2024, 2, 29), 36), dt.date(2027, 2, 28))

    def test_formato(self):
        self.assertEqual(formato_desde_nombre("MANGO CUBO 10MM IQF VALLE FRIO 1X10KG"), "1 x 10 kg")
        self.assertEqual(formato_desde_nombre("PULPA MANGO COOK GREEN 6X333 GRS."), "6 x 333 g")


class NombresTests(unittest.TestCase):
    def test_clave_nombre(self):
        self.assertEqual(clave_nombre("ARANDANO IQF BOU 10X1 KG."), clave_nombre("ARANDANOS IQF BOU 10X1KG"))
        self.assertEqual(clave_nombre("CHIRIMOYA S/S C/A 10 X 1 KG"), clave_nombre("FRUTA CONG CHIRIMOYA S/S C/A 10X1KG"))

    def test_mapeador(self):
        m = Mapeador(MAESTRO)
        accion, cands = m.resolver("ARANDANO IQF BOU 10X1 KG")
        self.assertEqual(accion, "confirmar")
        self.assertEqual(cands[0][1], "900001")          # sugerencia correcta, pero se confirma
        m.aprender("ARANDANO IQF BOU 10X1 KG", "900001")
        self.assertEqual(m.resolver("ARANDANO IQF BOU 10X1 KG.")[0:2], ("material", "900001"))
        m.ignorar("FRAMBUESA C/CHOC LIVEMORE 12X150")
        self.assertEqual(m.resolver("FRAMBUESA C/CHOC LIVEMORE 12X150")[0], "ignorar")


def _despacho(producto, fecha, carga=None, problema=""):
    return {"fila": 1, "producto": producto, "fecha_pallet": fecha, "fecha_carga": carga or fecha,
            "problema": problema, "desde": "ROMERAL", "pallet": 1, "cajas": 70, "fecha_original": fecha}


class NuevosTests(unittest.TestCase):
    def test_aprende_y_calcula_nuevos(self):
        f1, f2 = dt.date(2026, 11, 17), dt.date(2026, 11, 18)
        desp = [_despacho("ARANDANO IQF BOU 10X1 KG", f1), _despacho("ARANDANO IQF BOU 10X1 KG", f1),
                _despacho("ARANDANO IQF BOU 10X1 KG", f2), _despacho("ARANDANO IQF BOU 10X1 KG", f2),
                _despacho("MANGO PURE BOU S/S C/A  10X1KG", f2),
                _despacho("FRUTILLA IQF BOU 10X1 KG", None, problema="sin fecha"),
                _despacho("PRODUCTO RARO 1X1", f2)]
        registro = [{"material": "900001", "nombre": "ARANDANOS IQF BOU 10X1KG", "lote": "63211"}]
        aprendidos = aprender_de_registro(desp, registro, minimo=2)
        self.assertEqual(aprendidos, {clave_nombre("ARANDANO IQF BOU 10X1 KG"): "900001"})
        m = Mapeador(MAESTRO, aprendidos)
        m.aprender("MANGO PURE BOU S/S C/A 10X1KG", "900003")
        m.aprender("FRUTILLA IQF BOU 10X1 KG", "900002")
        nuevos, por_confirmar, problemas = calcular_nuevos(desp, m, registro, MAESTRO)
        self.assertEqual([(n["material"], n["lote"], n["pallets"]) for n in nuevos],
                         [("900001", "63221", 2), ("900003", "63221", 1)])   # 63211 ya estaba
        self.assertEqual(nuevos[1]["caducidad"], "18-11-2029")              # vida útil 36 meses
        self.assertIn("PRODUCTO RARO 1X1", por_confirmar)
        self.assertEqual(len(problemas), 1)
        nuevos, _, _ = calcular_nuevos(desp, m, registro, MAESTRO, desde=dt.date(2026, 11, 19))
        self.assertEqual(nuevos, [])


class LecturaExcelTests(unittest.TestCase):
    def test_lee_tabla_con_fechas_mezcladas(self):
        import openpyxl
        from openpyxl.worksheet.table import Table
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "despachos.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Detalle de Carga"
            ws.append(["Desde", "Fecha de Carga", "Semana", "N° de pallet", "Fecha de Pallet", "Producto", "Cantidad de Cajas"])
            ws.append(["ROMERAL", dt.datetime(2026, 11, 24), 48, 1, dt.datetime(2026, 11, 18), "ARANDANO IQF BOU 10X1 KG", 70])
            ws.append(["ROMERAL", dt.datetime(2026, 11, 24), 48, 2, "18/11/2026", "FRUTILLA IQF BOU 10X1 KG", 70])
            ws.append(["ROMERAL", dt.datetime(2026, 11, 24), 48, 3, "17-11", "FRUTILLA IQF BOU 10X1 KG", 70])
            ws.append(["ROMERAL", dt.datetime(2026, 11, 24), 48, 4, None, "FRUTILLA IQF BOU 10X1 KG", 70])
            ws.append(["ROMERAL", dt.datetime(2026, 11, 24), 48, 5, "30/11/2026", "MANGO PURE", 70])
            ws.add_table(Table(displayName="Tabla2", ref="A1:G6"))
            wb.save(path)
            desp, _ = leer_despachos(path)
        self.assertEqual([d["fecha_pallet"] for d in desp][:3],
                         [dt.date(2026, 11, 18), dt.date(2026, 11, 18), dt.date(2026, 11, 17)])
        self.assertEqual(desp[3]["problema"], "sin fecha")
        self.assertIn("posterior a la carga", desp[4]["problema"])


if __name__ == "__main__":
    unittest.main()
