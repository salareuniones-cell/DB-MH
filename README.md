# 🏥 Dashboard Medic Home

Panel administrativo e informativo para uso institucional, desarrollado con **Google Apps Script + Google Sheets**.

## ✨ Características
- 🎂 **Cumpleaños** — Visualización del día y mes, totalmente editable
- 📅 **Agenda de salas** — 3 salas con horarios disponibles, vista diaria y semanal
- 📰 **Noticias y avisos** — Publicación de comunicados internos
- 🔗 **Accesos directos** — Enlaces a Vitalera, Ficha Clínica y otros sistemas
- 📺 **Modo TV / Carrusel automático** — Para pantallas corporativas
- 🔧 **Panel de administración completo** — Todo personalizable sin tocar código
- 📊 **Resumen Vitalera** — KPIs del área clínica

## 🛠 Tecnologías
- **Backend:** Google Apps Script
- **Base de datos:** Google Sheets
- **Frontend:** HTML5 + Tailwind CSS + JavaScript Vanilla
- **Integración opcional:** Google Calendar (reservas de salas), Google Forms (carga de datos)

## 📥 Instalación
1. Crea una hoja de cálculo en Google Sheets
2. Ve a **Extensiones → Apps Script**
3. Copia el contenido de `backend/medicHome.gs` en el archivo `Código.gs`
4. Crea los archivos HTML con el contenido de la carpeta `frontend/`
5. Ve a **Implementar → Aplicación web**
   - Ejecutar como: `Yo`
   - Quién tiene acceso: `Cualquier persona`
6. Copia la URL generada y ábrela en tu navegador

## 📝 Uso
- **🔧 Administrador:** Gestiona cumpleaños, noticias, salas, enlaces y apariencia
- **📺 Modo TV:** Activa el carrusel automático para pantallas corporativas
- **⚙ Configuración:** Conecta con Google Calendar y otras APIs desde el panel de admin

## 📂 Estructura de datos en Google Sheets
| Clave | Descripción |
|-------|-------------|
| `mdh_config` | Configuración general del dashboard |
| `mdh_people` | Listado de cumpleaños del equipo |
| `mdh_reservations` | Reservas de las salas de reuniones |
| `mdh_links` | Enlaces a sistemas externos |
| `mdh_news` | Noticias y avisos internos |
| `mdh_rooms` | Datos de las 3 salas de reuniones |
| `mdh_sections` | Visibilidad y orden de cada módulo |
| `mdh_tv` | Configuración del modo TV / carrusel |
| `mdh_logo` | Logo personalizado de la institución |

---

## 📄 Archivo 2: `backend/medicHome.gs`

```javascript
/**
 * Dashboard Medic Home — Backend Google Apps Script
 * ---------------------------------------------------
 * Fuente de datos: Google Sheets con pestaña "Datos"
 * Columna A: clave  |  Columna B: contenido JSON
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

function doGet(e) {
  e = e || {};
  if (e.parameter.action === 'all') {
    return getAllData_(e);
  }
  return HtmlService
    .createTemplateFromFile('DB Visual')
    .evaluate()
    .setTitle('Dashboard Medic Home')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getAllData_(e) {
  const out = {};
  const sh = ensureSheet_();
  const rows = sh.getDataRange().getValues();
  
  for (let i = 1; i < rows.length; i++) {
    const key = rows[i][0];
    if (!key) continue;
    try {
      const parsed = JSON.parse(rows[i][1]);
      if (Array.isArray(parsed) && parsed.length === 0) continue;
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed) && Object.keys(parsed).length === 0) continue;
      if (parsed === '') continue;
      out[key] = parsed;
    } catch (err) {
      out[key] = rows[i][1];
    }
  }
  
  const json = JSON.stringify(out);
  const cb = e.parameter.callback;
  if (cb) {
    return ContentService.createTextOutput(`${cb}(${json})`)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse(e.postData.contents || '{}');
    
    if (body.action === 'reserve') {
      return reserve_(body.booking);
    }
    if (!body.key) {
      return response_({ ok: false, error: 'Falta la clave de datos.' });
    }
    
    writeKey_(body.key, body.data);
    return response_({ ok: true });
    
  } catch (err) {
    return response_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function reserve_(booking) {
  if (!booking || !booking.room || !booking.date || !booking.start || !booking.end || !booking.who) {
    return response_({ ok: false, error: 'Faltan datos obligatorios de la reserva.' });
  }
  
  const reservations = readKey_('mdh_reservations') || [];
  const conflict = reservations.find(r =>
    r.room === booking.room &&
    r.date === booking.date &&
    r.start < booking.end &&
    r.end > booking.start
  );
  
  if (conflict) {
    return response_({ 
      ok: false, 
      error: `Horario ocupado: ${conflict.start}–${conflict.end} con ${conflict.who}` 
    });
  }
  
  booking.id = Utilities.getUuid();
  booking.createdAt = new Date().toISOString();
  reservations.push(booking);
  writeKey_('mdh_reservations', reservations);
  
  return response_({ ok: true, booking: booking });
}

function readKey_(key) {
  const sh = ensureSheet_();
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) {
      try { return JSON.parse(rows[i][1]); }
      catch { return null; }
    }
  }
  return null;
}

function writeKey_(key, data) {
  const sh = ensureSheet_();
  const rows = sh.getDataRange().getValues();
  let row = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) { row = i + 1; break; }
  }
  if (row < 0) row = sh.getLastRow() + 1;
  sh.getRange(row, 1).setValue(key);
  sh.getRange(row, 2).setValue(JSON.stringify(data));
}

function response_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
