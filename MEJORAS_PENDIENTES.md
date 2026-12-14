# Mejoras

## Aplicadas en la versión 2.7

| # | Mejora | Estado |
|---|---|---|
| 1 | Selector de productos al cargar el PL, botón ✖ para quitar plantilla, omisión silenciosa | Hecho |
| 2 | Eliminar `agregar_micro_a_coa` | Hecho |
| 3 | Vencimientos: +3 años clientes asiáticos, +2 Livemore; fechas con `/` o `-`, años de 2 dígitos, 29 de febrero | Hecho |
| 4 | Parsers de cajas y pesos (decimales vs miles, formato US y chileno) y fechas con guiones | Hecho |
| 5 | Sesión completa (fecha, productos, plantillas quitadas, calidad, Brix/pH, defectos, matriz Camerican) y micro ya digitada | Hecho |
| 6 | Carga automática al elegir el PDF, botón ⚡ Recientes, Paso 2 = Elegir Productos / Recargar | Hecho |
| 7 | `Historial_Calidad.json`: precarga solo con la misma combinación de lotes; explorador 🔍 Historial Calidad | Hecho |
| 8 | Plantillas aprendidas (ver/olvidar en Configuración) y matching con typos, familias de fruta y bloqueo de mixes | Hecho |
| 9 | Exportar también en PDF y subcarpeta por embarque (opcionales, desactivadas por defecto) | Hecho |
| 10 | 🔎 Buscar Embarques sobre `Registro_COAs.xlsx` (abre .docx/.pdf; el registro ahora guarda la ruta) | Hecho |
| 11 | Bug Camerican, Abrir COA, rutas en APP_DIR, temas, sin inyección forzada de formatos, limpieza | Hecho |

Extras detectados en la revisión:
- La detección de formato de calidad no encontraba "Arándano" ni "Piña" (tildes) y caía al primer formato.
- Un formato borrado en el editor ya no reaparece al reiniciar.
- Las flechas ya no se capturan dentro de los combobox.
- El log de errores ya no se borra en cada arranque.

## Próximas ideas

Ver la sección de propuestas en el Pull Request de la versión 2.7.
