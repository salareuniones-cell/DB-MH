/**
 * Dashboard Medic Home — Backend Google Apps Script (versión modular)
 *
 * Estructura del proyecto en Apps Script:
 *   Código.gs       → este archivo
 *   DB Visual.html → marco principal y secciones administrativas
 *   DB Reservas.html → agenda de salas y reserva
 *   DB Carrusel.html → web embebida y Modo TV
 *
 * Planilla: pestaña "Datos", columnas A=clave, B=json.
 */

const SHEET_NAME = 'Datos';

function ensureSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['clave', 'json']);
  }
  return sh;
}

/** Incluye un HTML parcial dentro de DB Visual. */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/** Único punto de entrada HTTP. */
function doGet(e) {
  e = e || {};

  if (e.parameter && e.parameter.action === 'all') {
    return getAllData_(e);
  }

  return HtmlService.createTemplateFromFile('DB Visual')
    .evaluate()
    .setTitle('Dashboard Medic Home')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Lectura JSON/JSONP de todas las claves con datos reales. */
function getAllData_(e) {
  const output = {};
  const rows = ensureSheet_().getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const key = rows[i][0];
    if (!key) continue;

    let parsed;
    try { parsed = JSON.parse(rows[i][1]); }
    catch (err) { parsed = rows[i][1]; }

    if (Array.isArray(parsed) && parsed.length === 0) continue;
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed) && Object.keys(parsed).length === 0) continue;
    if (parsed === '') continue;

    output[key] = parsed;
  }

  const json = JSON.stringify(output);
  const callback = e.parameter && e.parameter.callback;

  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

/** Escritura: claves generales o reserva puntual con bloqueo. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');

    if (body.action === 'reserve' && body.booking) {
      return reserve_(body.booking);
    }

    if (!body.key) return response_({ ok:false, error:'Falta la clave de datos.' });
    writeKey_(body.key, body.data);
    cleanEmptyRows_();
    return response_({ ok:true });
  } catch (error) {
    return response_({ ok:false, error:String(error) });
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}

function reserve_(booking) {
  if (!booking.room || !booking.date || !booking.start || !booking.end || !booking.who) {
    return response_({ ok:false, error:'Completa sala, fecha, horas y solicitante.' });
  }

  const reservations = readKey_('mdh_reservations') || [];
  const conflict = reservations.find(r =>
    r.room === booking.room && r.date === booking.date &&
    r.start < booking.end && r.end > booking.start
  );
  if (conflict) return response_({ ok:false, error:`Horario ocupado: ${conflict.start}–${conflict.end}.` });

  booking.id = booking.id || Utilities.getUuid();
  booking.createdAt = new Date().toISOString();
  reservations.push(booking);
  writeKey_('mdh_reservations', reservations);
  cleanEmptyRows_();
  return response_({ ok:true, booking });
}

function readKey_(key) {
  const rows = ensureSheet_().getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) {
      try { return JSON.parse(rows[i][1]); } catch (err) { return null; }
    }
  }
  return null;
}

function writeKey_(key, data) {
  const sheet = ensureSheet_();
  const rows = sheet.getDataRange().getValues();
  let row = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) { row = i + 1; break; }
  }
  if (row < 0) row = sheet.getLastRow() + 1;
  sheet.getRange(row, 1).setValue(key);
  sheet.getRange(row, 2).setValue(JSON.stringify(data));
}

/** Elimina filas de prueba vacías después de un guardado real. */
function cleanEmptyRows_() {
  const sheet = ensureSheet_();
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    const raw = rows[i][1];
    let empty = raw === '' || raw === null;
    if (!empty) {
      try {
        const parsed = JSON.parse(raw);
        empty = (Array.isArray(parsed) && parsed.length === 0) ||
                (parsed && typeof parsed === 'object' && !Array.isArray(parsed) && Object.keys(parsed).length === 0);
      } catch (err) {}
    }
    if (empty) sheet.deleteRow(i + 1);
  }
}

function response_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Utilidad opcional: desde el editor, ejecutar para borrar datos de prueba. */
function limpiarPruebas() {
  const sh = ensureSheet_();
  sh.clearContents();
  sh.appendRow(['clave', 'json']);
}
