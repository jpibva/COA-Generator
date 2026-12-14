# COA Nacional — instalación (una sola vez)

## 1. Apps Script en la hoja de Google

1. Abre **Registro de COA y Microbiología Venta Nacional** → *Extensiones* → *Apps Script*.
2. Borra lo que haya en `Código.gs`, pega todo el contenido de `apps_script/Codigo.gs` y guarda (💾).
3. Arriba, elige la función **`configurar`** y presiona **▶ Ejecutar**. Acepta los permisos
   (Google avisará que la app "no está verificada": *Configuración avanzada → Ir a … (no seguro)*;
   es tu propio script).
4. Abajo, en *Registro de ejecución*, aparece `CLAVE para el programa: …` → cópiala.
5. *Implementar* → *Nueva implementación* → engranaje → **Aplicación web**:
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
   - *Implementar* → copia la **URL** que termina en `/exec`.

> Si tu organización no permite "Cualquier usuario", avísame: hay una alternativa por carpeta de Drive.

Cada vez que cambie `Codigo.gs`: *Implementar* → *Gestionar implementaciones* → ✏ → *Versión: nueva* → *Implementar* (la URL se mantiene).

## 2. Programa

1. Copia `COA_Nacional.docx` (plantilla con logo y firma) a la carpeta `plantillas_nacional` junto al programa.
2. Pestaña **Nacional** → **⚙ Conexión y archivos**:
   - URL y Clave del paso anterior → **Probar conexión**.
   - Excel de despachos: si lo sincronizas con OneDrive, elige ese archivo. Si lo descargas, no hace
     falta: el programa toma el `Detalle_Despachos*.xlsx` más reciente de *Descargas*.
3. **📦 Maestro de productos** → filtro *Solo sin límites* → completa Brix/pH de cada producto.

## Hojas que usa el programa

| Hoja | Para qué |
|---|---|
| Registro | Una fila por material + lote. El programa agrega los lotes nuevos arriba y, al emitir, sube el PDF y marca Micro / COA / Apto. |
| Maestro de Productos | Columnas D–K: Formato, Vida útil, Brix mín/máx, pH mín/máx, Plantilla Defectos, Formato Micro. |
| Plantillas Defectos | Plantilla, Parámetro, Límite, Resultado por defecto (una fila por defecto). |
| Formatos Micro Nacional | Formato, Parámetro, Límite, Resultado por defecto. Agrega aquí "Kit 11" o "VLM n5" si algún lote lo requiere. |
