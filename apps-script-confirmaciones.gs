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
    hoja.getRange('H1').setFormula('=SUM(D2:D)').setFontWeight('bold').setFontSize(14);
  }
  return hoja;
}

/** Recorta el texto y evita que se interprete como fórmula de la hoja. */
function limpiar_(valor, max) {
  const texto = String(valor || '').trim().slice(0, max);
  return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
}

/**
 * Ejecutar UNA vez desde el editor (▶ Ejecutar → darFormato).
 * Bordes, filas alternadas en rosa y blanco, encabezados centrados y mensaje en varias líneas.
 * El formato se aplica a las primeras 300 filas, así las confirmaciones nuevas ya llegan con él.
 */
function darFormato() {
  const hoja = obtenerHoja_();
  const FILAS = 300;
  const tabla = hoja.getRange(1, 1, FILAS, 5);

  hoja.getBandings().forEach(function (b) { b.remove(); });
  tabla.applyRowBanding(SpreadsheetApp.BandingTheme.PINK, true, false);
  tabla.setBorder(true, true, true, true, true, true, '#c98a9c', SpreadsheetApp.BorderStyle.SOLID);

  hoja.getRange(1, 1, 1, 5)
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#b05876')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#814d5d', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  hoja.setRowHeight(1, 34);

  hoja.getRange(2, 1, FILAS - 1, 5).setVerticalAlignment('middle');
  hoja.getRange(2, 1, FILAS - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  hoja.getRange(2, 3, FILAS - 1, 2).setHorizontalAlignment('center');
  hoja.getRange(2, 5, FILAS - 1, 1).setWrap(true);

  hoja.setColumnWidth(1, 140);
  hoja.setColumnWidth(2, 220);
  hoja.setColumnWidth(3, 90);
  hoja.setColumnWidth(4, 90);
  hoja.setColumnWidth(5, 340);

  hoja.getRange('G2').clearContent().clearFormat();
  hoja.getRange('G1').setValue('Total de personas que asisten');
  hoja.getRange('H1').setFormula('=SUM(D2:D)');
  hoja.getRange('G1:H1')
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#814d5d', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  hoja.getRange('G1').setBackground('#b05876').setFontColor('#ffffff').setWrap(true);
  hoja.getRange('H1').setBackground('#fbe3ea').setFontColor('#6f3b4b').setFontSize(16);
  hoja.setColumnWidth(7, 170);
  hoja.setColumnWidth(8, 80);
}
