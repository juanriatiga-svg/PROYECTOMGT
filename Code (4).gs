// ═══════════════════════════════════════════════════════════════
//  Invercomer del Caribe — Google Apps Script
//  Backend de guardado/lectura para el Levantamiento Técnico
// ═══════════════════════════════════════════════════════════════
//
//  INSTALACIÓN (sigue EXACTAMENTE estos pasos):
//
//  1. Ve a sheets.google.com → crea una hoja nueva en blanco
//  2. Extensiones → Apps Script
//  3. Borra TODO el código que aparece por defecto (Ctrl+A, Delete)
//  4. Pega este archivo completo
//  5. Guarda con Ctrl+S (nómbralo como quieras, ej "Invercomer Backend")
//  6. Arriba a la derecha: botón azul "Implementar" → "Nueva implementación"
//  7. Click en el ícono ⚙️ junto a "Seleccionar tipo" → elige "Aplicación web"
//  8. Configuración:
//     - Descripción: (opcional) "v1"
//     - Ejecutar como: Yo (tu correo)
//     - Quién tiene acceso: Cualquier usuario
//  9. Click "Implementar"
//  10. Google pedirá autorizar permisos → "Autorizar acceso" → elige tu cuenta
//      → puede salir advertencia "Google no verificó esta app" → click
//      "Configuración avanzada" → "Ir a [nombre del proyecto] (no seguro)" → "Permitir"
//  11. Copia la URL que aparece (termina en /exec) — ESA es la URL a usar
//
//  VERIFICACIÓN: pega esa URL directo en una pestaña del navegador.
//  Debe mostrar: {"status":"ok","mensaje":"Invercomer Sheets API activa"}
//  Si no muestra eso, repite desde el paso 6 (nueva implementación, no editar la vieja).
//
//  CADA VEZ que cambies este código, debes crear una NUEVA implementación
//  (Implementar → Administrar implementaciones → ✏️ editar → cambia versión
//  a "Nueva versión" → Implementar). Actualizar el código sin esto NO aplica
//  los cambios a la URL que ya estás usando.
// ═══════════════════════════════════════════════════════════════

const SHEET_RESUMEN = 'RESUMEN';
const SHEET_RAW = '_RAW_DATA';
const HEADERS = ['Sede', 'Módulo', 'Campo', 'Valor', 'Última Actualización'];

// ───────────────────────────────────────────────────────────────
// doPost: recibe datos del formulario y los guarda
// ───────────────────────────────────────────────────────────────
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut({ success: false, error: 'No se recibió contenido (postData vacío)' });
    }

    const payload = JSON.parse(e.postData.contents);
    const stores = payload.stores;
    const rows = payload.rows;
    const fullData = payload.fullData;
    const timestamp = payload.timestamp || new Date().toISOString();

    if (!stores || !Array.isArray(stores) || !rows || !Array.isArray(rows)) {
      return jsonOut({ success: false, error: 'Payload inválido: faltan stores o rows como arrays' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Hoja RESUMEN
    writeSheetRows(ss, SHEET_RESUMEN, rows);

    // Una hoja por tienda
    stores.forEach(function(sede) {
      const sedeRows = rows.filter(function(r){ return r[0] === sede; });
      writeSheetRows(ss, sede, sedeRows);
    });

    // Respaldo JSON completo (para recarga exacta)
    if (fullData) {
      let raw = ss.getSheetByName(SHEET_RAW);
      if (!raw) raw = ss.insertSheet(SHEET_RAW);
      raw.clearContents();
      raw.getRange(1,1,1,3).setValues([['TIMESTAMP','STORES_JSON','DATA_JSON']]);
      raw.getRange(2,1,1,3).setValues([[timestamp, JSON.stringify(stores), JSON.stringify(fullData)]]);
      try { raw.hideSheet(); } catch(e2) {}
    }

    // LOG
    let log = ss.getSheetByName('LOG');
    if (!log) {
      log = ss.insertSheet('LOG');
      log.getRange(1,1,1,4).setValues([['Fecha','Sedes','Filas','Timestamp']]);
    }
    log.appendRow([new Date().toLocaleString('es-CO'), stores.join(', '), rows.length, timestamp]);

    return jsonOut({ success: true, filas: rows.length, sedes: stores.length, mensaje: 'Guardado correctamente' });

  } catch (err) {
    return jsonOut({ success: false, error: String(err), stack: err.stack || '' });
  }
}

// ───────────────────────────────────────────────────────────────
// doGet: estado de salud + carga de datos guardados
// ───────────────────────────────────────────────────────────────
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'status';

    if (action === 'load') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const raw = ss.getSheetByName(SHEET_RAW);
      if (!raw) {
        return jsonOut({ success: false, error: 'Aún no hay datos guardados (no existe _RAW_DATA)' });
      }
      const timestamp = raw.getRange(2,1).getValue();
      const storesJson = raw.getRange(2,2).getValue();
      const dataJson = raw.getRange(2,3).getValue();
      if (!dataJson) {
        return jsonOut({ success: false, error: 'Respaldo vacío en _RAW_DATA' });
      }
      return jsonOut({
        success: true,
        timestamp: timestamp,
        stores: JSON.parse(storesJson),
        data: JSON.parse(dataJson)
      });
    }

    if (action === 'test') {
      return jsonOut({ success: true, mensaje: 'Test OK', hora: new Date().toLocaleString('es-CO') });
    }

    return jsonOut({ status: 'ok', mensaje: 'Invercomer Sheets API activa' });

  } catch (err) {
    return jsonOut({ success: false, error: String(err) });
  }
}

// ───────────────────────────────────────────────────────────────
// Helper: escribe filas en una hoja (la crea si no existe)
// ───────────────────────────────────────────────────────────────
function writeSheetRows(ss, sheetName, rows) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);
  sheet.clearContents();
  sheet.getRange(1,1,1,HEADERS.length).setValues([HEADERS]);
  const hdr = sheet.getRange(1,1,1,HEADERS.length);
  hdr.setBackground('#0b1a2e');
  hdr.setFontColor('#00c9a7');
  hdr.setFontWeight('bold');
  sheet.setFrozenRows(1);
  if (rows.length > 0) {
    sheet.getRange(2,1,rows.length,HEADERS.length).setValues(rows);
  }
  try {
    for (let i = 1; i <= HEADERS.length; i++) sheet.autoResizeColumn(i);
    sheet.setColumnWidth(4, 280);
  } catch(e) {}
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
