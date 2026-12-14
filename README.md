# COA-Generator

Herramienta interna en Python/Tkinter para generar certificados de análisis (COA) a partir de packing lists en PDF, plantillas `.docx` y resultados de microbiología y calidad.

## Uso

**Ejecutable (Windows):** descarga `GeneradorCOA.exe` desde la pestaña *Releases* y déjalo en una carpeta junto a `iconos/` e `ico.ico` (opcionales). Los archivos de trabajo se crean en esa misma carpeta.

**Desde el código:**

```
pip install -r requirements.txt
python Generador_COA.py
```

Opcional, para exportar a PDF en Windows con Word: `pip install pywin32` (si no, se usa LibreOffice si está instalado).

## Estructura

| Archivo | Contenido |
|---|---|
| `Generador_COA.py` | Ventana principal |
| `coa_config.py` | Versión, carpeta del programa, configuración compartida y log rotativo |
| `coa_pdf.py` | Extracción del packing list |
| `coa_docx.py` | Llenado de plantillas Word |
| `coa_generacion.py` | Armado de cada COA sin interfaz (se usa en segundo plano) y revisión de plantillas |
| `coa_detect.py` | Detección de cliente, formatos y alias de clientes |
| `coa_dialogs.py` | Microbiología, editores de formatos y selector de productos |
| `coa_busquedas.py` | Exploradores del historial de calidad y de COAs emitidos |
| `coa_template_match.py` | Puntaje para autoselección de plantillas |
| `coa_export.py` | Exportación a PDF y subcarpeta por embarque |
| `coa_storage.py` | Configuración, historiales, registro, sesión y backups |
| `coa_formats.py` | Formatos micro y de calidad por defecto |
| `tests/` | Pruebas automáticas y packing lists de prueba con datos ficticios |

## Archivos de trabajo (no se versionan)

Se crean junto al programa: `config.json`, `session.json`, `Historial_Microbiologia.db` (SQLite; el `.xlsx` anterior se migra solo la primera vez y se puede exportar desde Configuración), `Historial_Calidad.json`, `Registro_COAs.xlsx`, `error_log.txt` (rotativo, 1 MB × 3) y `_backups/`. Antes de sobrescribir cualquiera de ellos se guarda un backup en `_backups/`.

## Pruebas y versiones

```
pip install -r requirements-dev.txt
python -m pytest tests
```

GitHub Actions corre las pruebas en cada push y Pull Request. Para publicar una versión con su `.exe`, crea un tag (`git tag v2.8 && git push origin v2.8`) o ejecuta el workflow a mano desde *Actions*.
