"""
Genera packing lists de prueba con datos FICTICIOS (clientes, contenedores y lotes
inventados) que imitan la estructura de los PL reales.

Uso:  python tests/fixtures/generar_fixtures.py   (requiere reportlab)

Si agregas un PL real, anonimízalo antes: reemplaza cliente, PO, contenedor, sello
y cualquier RUT o dirección por datos ficticios.
"""
import os

from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

AQUI = os.path.dirname(os.path.abspath(__file__))

CASOS = {
    # Formato chileno: miles con punto, decimales con coma, fechas con barra
    "PL_un_producto_CL.pdf": [
        "PACKING LIST", "Shipment Nº 1234", "Customer: Cliente Demo Foods", "Container Number: DEMU1234567",
        "Seal Number: SL-0001", "PO Number: 4500001111", "Ex-Factory: 10/02/2026", "Load: Pallet",
        "", "Product: IQF Strawberries Sliced 4 x 2.5 kg",
        "Net Weight (unit)", "10,00 Kgs",
        "Lot  Boxes  Net  Gross  Date",
        "51001 1.200 12.000,00 12.840,50 05/01/2026",
        "51002 600,00 6.000,00 6.420,25 06/01/2026",
        "51001-2 120 1.200,00 1.284,05 05/01/2026",
        "TZ0012345",
    ],
    # Formato US, fechas con guion, dos productos, slip sheet y dos registradores
    "PL_dos_productos_US.pdf": [
        "PACKING LIST", "Shipment Nº E-02345", "Customer: Woodland Demo Partners LLC",
        "Container Number: TEST7654321", "Seal Number: SL-0002", "PO Number: PO-77",
        "Ex-Factory: 15-03-2026", "Load: Slip Sheet",
        "", "Product: Bowl & Basket Triple Berry Blend 48 oz",
        "Net Weight (unit)", "1.36 Kgs",
        "52001 1,000 1,360.00 1,500.00 01-03-2026",
        "52002 250.00 340.00 375.00 02-03-26",
        "", "Product: Organic Blueberries 3 lb",
        "Net Weight (unit)", "1.36 Kgs",
        "52010 800 1,088.00 1,200.00 03-03-2026",
        "TZ0099887 TZ0099888",
    ],
}


def generar():
    for nombre, lineas in CASOS.items():
        path = os.path.join(AQUI, nombre)
        c = canvas.Canvas(path, pagesize=letter, invariant=1)
        y = 750
        for linea in lineas:
            c.drawString(50, y, linea)
            y -= 16
        c.save()
        print("generado", path)


if __name__ == "__main__":
    generar()
