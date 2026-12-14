# COA-Generator

Herramienta interna en Python/Tkinter para generar certificados de análisis (COA) a partir de packing lists en PDF, plantillas `.docx` y resultados de microbiología y calidad.

## Requisitos

```
pip install pdfplumber python-docx openpyxl pillow
```

Ejecutar con `python Generador_COA.py`.

## Estructura

- `Generador_COA.py`: interfaz principal y lógica de generación.
- `coa_formats.py`: formatos microbiológicos y de calidad por defecto, y mapeos cliente/marca.
- `coa_storage.py`: configuración, historiales, registro de COAs, sesión y backups rotativos.
- `coa_template_match.py`: puntaje para autoselección de plantillas.
- `tests/`: pruebas automáticas (`python -m pytest tests`).
- `MEJORAS_PENDIENTES.md`: mejoras acordadas.

## Archivos de trabajo (no se versionan)

`config.json`, `session.json`, `Historial_Microbiologia.xlsx`, `Registro_COAs.xlsx`, `error_log.txt` y la carpeta `_backups/` se crean junto al programa y quedan fuera del repositorio (ver `.gitignore`). Antes de sobrescribir cualquiera de ellos se guarda un backup en `_backups/`.
