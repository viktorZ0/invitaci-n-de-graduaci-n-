/**
 * Confirmaciones de asistencia – Graduación de Ximena
 *
 * Pega este código en Google Sheets → Extensiones → Apps Script
 * y publícalo como "Aplicación web" (las instrucciones están en el chat).
 * Cada confirmación del formulario de la invitación se guarda como una fila nueva.
 */

const NOMBRE_HOJA = 'Confirmaciones';
const MAX_PERSONAS = 2;

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000); // evita que dos confirmaciones al mismo tiempo se pisen

  try {
    const hoja = obtenerHoja_();
    const p = (e && e.parameter) || {};

    const asiste = p.asiste === 'Sí' ? 'Sí' : 'No';
    let personas = parseInt(p.personas, 10);
    if (isNaN(personas) || personas < 1) personas = 1;
    if (personas > MAX_PERSONAS) personas = MAX_PERSONAS;
    if (asiste === 'No') personas = 0;

    hoja.appendRow([
      new Date(),
      limpiar_(p.nombre, 80),
      asiste,
      personas,
      limpiar_(p.mensaje, 400),
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

/** Crea la hoja con encabezados y el total la primera vez. */
function obtenerHoja_() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = libro.getSheetByName(NOMBRE_HOJA);
  if (!hoja) {
    hoja = libro.insertSheet(NOMBRE_HOJA);
    hoja.appendRow(['Fecha y hora', 'Nombre', '¿Asiste?', 'Personas', 'Mensaje para Ximena']);
    hoja.getRange('A1:E1').setFontWeight('bold').setBackground('#f3c3d0');
    hoja.setFrozenRows(1);
    hoja.setColumnWidth(2, 200);
    hoja.setColumnWidth(5, 320);
    hoja.getRange('G1').setValue('Total de personas que asisten').setFontWeight('bold');
    hoja.getRange('G2').setFormula('=SUM(D2:D)').setFontWeight('bold').setFontSize(14);
  }
  return hoja;
}

/** Recorta el texto y evita que se interprete como fórmula de la hoja. */
function limpiar_(valor, max) {
  const texto = String(valor || '').trim().slice(0, max);
  return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
}
