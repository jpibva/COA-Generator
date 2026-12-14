/**
 * Puente entre el Generador de COAs (pestaña Nacional) y la hoja
 * "Registro de COA y Microbiología Venta Nacional".
 *
 * Instalación (una sola vez):
 *   1. En la hoja: Extensiones > Apps Script. Pega este archivo completo y guarda.
 *   2. Ejecuta la función `configurar` (botón ▶). Acepta los permisos.
 *      En "Registro de ejecución" aparece la CLAVE: cópiala.
 *   3. Implementar > Nueva implementación > tipo "Aplicación web":
 *        Ejecutar como: Yo        Quién tiene acceso: Cualquier usuario
 *      Copia la URL que termina en /exec.
 *   4. En el programa: pestaña Nacional > Configurar conexión: pega URL y CLAVE.
 *
 * La clave evita que otra persona con la URL pueda escribir en la hoja.
 */

const HOJA_REGISTRO = 'Registro';
const HOJA_MAESTRO = 'Maestro de Productos';
const HOJA_DEFECTOS = 'Plantillas Defectos';
const HOJA_MICRO = 'Formatos Micro Nacional';
const CARPETA_COAS = '1EIwFeBCX4KALad4ilE9Yji6DbWIrzIFl';   // carpeta de Drive con los PDF de COA

// Columnas del Registro (1 = A)
const C = { MATERIAL: 1, NOMBRE: 2, LOTE: 3, FAB: 4, CAD: 5, MICRO: 6, COA_DISP: 7, APTO: 8, COA: 9, OBS: 10 };

// Columnas del Maestro
const MAESTRO_COLS = ['N° Material', 'Denominación del Producto', 'Total Lotes Registrados', 'Formato',
  'Vida útil (meses)', 'Brix mín', 'Brix máx', 'pH mín', 'pH máx', 'Plantilla Defectos', 'Formato Micro'];

function configurar() {
  const props = PropertiesService.getScriptProperties();
  let clave = props.getProperty('CLAVE');
  if (!clave) {
    clave = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('CLAVE', clave);
  }
  DriveApp.getFolderById(CARPETA_COAS);          // fuerza el permiso de Drive
  Logger.log('CLAVE para el programa: ' + clave);
}

function doGet() {
  return _json({ ok: true, mensaje: 'Puente COA Nacional activo' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const clave = PropertiesService.getScriptProperties().getProperty('CLAVE');
    if (!clave || req.clave !== clave) return _json({ ok: false, error: 'Clave incorrecta' });
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      switch (req.accion) {
        case 'leer': return _json(Object.assign({ ok: true }, leerTodo()));
        case 'agregar_registro': return _json({ ok: true, agregadas: agregarRegistro(req.filas || []) });
        case 'guardar_producto': return _json({ ok: true, fila: guardarProducto(req.producto) });
        case 'subir_coa': return _json(Object.assign({ ok: true }, subirCoa(req)));
        case 'marcar': return _json({ ok: true, fila: marcar(req.material, req.lote, req.campos || {}) });
        default: return _json({ ok: false, error: 'Acción desconocida: ' + req.accion });
      }
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return _json({ ok: false, error: String(err && err.stack || err) });
  }
}

function _json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function _txt(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd-MM-yyyy');
  return v === null || v === undefined ? '' : String(v).trim();
}

function _tabla(nombre) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const head = vals[0].map(_txt);
  return vals.slice(1).filter(r => r.some(x => x !== '')).map(r => {
    const o = {};
    head.forEach((h, i) => { if (h) o[h] = _txt(r[i]); });
    return o;
  });
}

function leerTodo() {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_REGISTRO);
  const n = Math.max(sh.getLastRow() - 1, 0);
  const vals = n ? sh.getRange(2, 1, n, C.OBS).getValues() : [];
  const links = n ? sh.getRange(2, C.COA, n, 1).getRichTextValues() : [];
  const registro = [];
  vals.forEach((r, i) => {
    if (r[C.MATERIAL - 1] === '' && r[C.LOTE - 1] === '') return;
    const rt = links[i][0];
    registro.push({
      fila: i + 2, material: _txt(r[0]), nombre: _txt(r[1]), lote: _txt(r[2]),
      fabricacion: _txt(r[3]), caducidad: _txt(r[4]), micro: _txt(r[5]), coa_disponible: _txt(r[6]),
      apto: _txt(r[7]), coa: _txt(r[8]), coa_url: rt ? (rt.getLinkUrl() || '') : '', observaciones: _txt(r[9]),
    });
  });
  return {
    registro: registro,
    maestro: _tabla(HOJA_MAESTRO),
    defectos: _tabla(HOJA_DEFECTOS),
    micro: _tabla(HOJA_MICRO),
  };
}

/** Inserta las filas nuevas al inicio del Registro (lo más nuevo arriba), sin duplicar material+lote. */
function agregarRegistro(filas) {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_REGISTRO);
  const existentes = new Set(leerTodo().registro.map(r => r.material + '|' + r.lote));
  const nuevas = filas.filter(f => !existentes.has(String(f.material) + '|' + String(f.lote)));
  if (!nuevas.length) return 0;
  // Respetar el tipo de dato que ya usa la hoja (número/texto, fecha/texto)
  const muestra = sh.getRange(2, 1, 1, C.CAD).getValues()[0];
  const comoMaterial = v => (typeof muestra[0] === 'number' ? Number(v) : String(v));
  const comoLote = v => (typeof muestra[2] === 'number' ? Number(v) : String(v));
  const comoFecha = v => {
    if (!(muestra[3] instanceof Date)) return v;
    const p = String(v).split('-');
    return new Date(Number(p[2]), Number(p[1]) - 1, Number(p[0]));
  };
  sh.insertRowsAfter(1, nuevas.length);     // dentro de la tabla: la tabla se extiende
  const data = nuevas.map(f => [comoMaterial(f.material), f.nombre, comoLote(f.lote),
    comoFecha(f.fabricacion), comoFecha(f.caducidad)]);
  sh.getRange(2, 1, data.length, 5).setValues(data);
  if (muestra[3] instanceof Date) {
    sh.getRange(2, C.FAB, data.length, 2).setNumberFormat(sh.getRange(2 + data.length, C.FAB).getNumberFormat());
  }
  return nuevas.length;
}

function _filaRegistro(material, lote) {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_REGISTRO);
  const n = Math.max(sh.getLastRow() - 1, 0);
  const vals = n ? sh.getRange(2, 1, n, C.LOTE).getValues() : [];
  for (let i = 0; i < vals.length; i++) {
    if (_txt(vals[i][0]) === String(material) && _txt(vals[i][2]) === String(lote)) return i + 2;
  }
  return 0;
}

/** campos: {micro: 'Si'|'No', coa: 'Si'|'No', apto: 'Si'|'No', observaciones: '...'} */
function marcar(material, lote, campos) {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_REGISTRO);
  const fila = _filaRegistro(material, lote);
  if (!fila) throw new Error('No está en el Registro: ' + material + ' / ' + lote);
  if (campos.micro) sh.getRange(fila, C.MICRO).setValue(campos.micro);
  if (campos.coa) sh.getRange(fila, C.COA_DISP).setValue(campos.coa);
  if (campos.apto) sh.getRange(fila, C.APTO).setValue(campos.apto);
  if (campos.observaciones !== undefined) sh.getRange(fila, C.OBS).setValue(campos.observaciones);
  return fila;
}

/** Sube el PDF a la carpeta de COAs (reemplaza uno con el mismo nombre) y lo enlaza en el Registro. */
function subirCoa(req) {
  const carpeta = DriveApp.getFolderById(CARPETA_COAS);
  const nombre = req.nombre_archivo;
  const anteriores = carpeta.getFilesByName(nombre);
  while (anteriores.hasNext()) anteriores.next().setTrashed(true);
  const blob = Utilities.newBlob(Utilities.base64Decode(req.pdf_base64), 'application/pdf', nombre);
  const archivo = carpeta.createFile(blob);
  const url = archivo.getUrl();
  const fila = marcar(req.material, req.lote, {
    micro: 'Si', coa: 'Si', apto: req.apto ? 'Si' : 'No',
    observaciones: req.observaciones,
  });
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_REGISTRO);
  sh.getRange(fila, C.COA).setRichTextValue(
    SpreadsheetApp.newRichTextValue().setText(nombre).setLinkUrl(url).build());
  return { fila: fila, url: url, id: archivo.getId() };
}

/** Crea o actualiza un producto del Maestro (clave: N° Material). */
function guardarProducto(p) {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_MAESTRO);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(_txt);
  MAESTRO_COLS.forEach(col => {                  // agrega columnas que falten
    if (head.indexOf(col) < 0) { head.push(col); sh.getRange(1, head.length).setValue(col); }
  });
  const n = Math.max(sh.getLastRow() - 1, 0);
  const mats = n ? sh.getRange(2, 1, n, 1).getValues().map(r => _txt(r[0])) : [];
  let fila = mats.indexOf(String(p['N° Material'])) + 2;
  if (fila < 2) {
    // Fila nueva bajo el último material. "Total Lotes Registrados" (col C) es una fórmula
    // MAP en C2 que se extiende sola: no se escribe nada ahí.
    fila = mats.filter(String).length + 2;
  }
  head.forEach((col, i) => {
    if (col === 'Total Lotes Registrados' || !(col in p)) return;
    const v = p[col];
    sh.getRange(fila, i + 1).setValue(col === 'N° Material' && /^\d+$/.test(String(v)) && typeof sh.getRange(2, 1).getValue() === 'number' ? Number(v) : v);
  });
  return fila;
}
