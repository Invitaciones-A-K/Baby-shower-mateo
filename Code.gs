/**
 * Baby Shower de Mateo Luciano — confirmaciones y lista de regalos
 * Pega este código en Extensiones → Apps Script de tu hoja de Google Sheets
 * (reemplaza todo lo anterior) y publica una NUEVA VERSIÓN de la implementación.
 */
const HOJA = 'Baby Shower';     // confirmaciones de asistencia
const HOJA_REGALOS = 'Regalos'; // reservas de regalos

// 🔒 Clave para ver el contador. Solo tú la conoces (no está en la invitación).
const CLAVE = 'mateo-a25eaf';

/* ---------------- utilidades ---------------- */
function hoja_(nombre, encabezados) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.appendRow(encabezados);
    sh.setFrozenRows(1);
  }
  return sh;
}
const hojaConfirmaciones_ = () => hoja_(HOJA, ['Fecha', 'Nombre', 'Personas', 'ID']);
const hojaRegalos_ = () => hoja_(HOJA_REGALOS, ['Fecha', 'Regalo', 'Código', 'Nombre', 'ID']);

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Evita que un texto como "=FORMULA()" se ejecute en la hoja
function limpio_(t, max) {
  t = String(t || '').trim().slice(0, max || 60);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

/* ---------------- confirmaciones ---------------- */
function conteo_() {
  const sh = hojaConfirmaciones_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return { invitados: 0, confirmaciones: 0 };
  const filas = sh.getRange(2, 3, n, 1).getValues();
  let invitados = 0;
  filas.forEach(r => { invitados += Number(r[0]) || 0; });
  return { invitados: invitados, confirmaciones: n };
}

function confirmar_(d) {
  const nombre = limpio_(d.nombre);
  const personas = Math.min(Math.max(parseInt(d.personas, 10) || 1, 1), 3);
  const id = String(d.id || '').slice(0, 40);
  if (!nombre) return { ok: false };
  const sh = hojaConfirmaciones_();
  const last = sh.getLastRow();
  const fila = [new Date(), nombre, personas, id];
  // Si la misma persona vuelve a confirmar, se actualiza su fila (no se cuenta doble)
  if (id && last > 1) {
    const ids = sh.getRange(2, 4, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === id) { sh.getRange(i + 2, 1, 1, 4).setValues([fila]); return { ok: true }; }
    }
  }
  sh.appendRow(fila);
  return { ok: true };
}

/* ---------------- regalos ---------------- */
// Cuántas reservas tiene cada regalo y cuáles son de esta persona (nunca devuelve nombres)
function estadoRegalos_(id) {
  const sh = hojaRegalos_();
  const n = sh.getLastRow() - 1;
  const reservas = {}, mias = [];
  if (n > 0) {
    sh.getRange(2, 3, n, 3).getValues().forEach(r => {   // Código, Nombre, ID
      const cod = String(r[0]); if (!cod) return;
      reservas[cod] = (reservas[cod] || 0) + 1;
      if (id && r[2] === id) mias.push(cod);
    });
  }
  return { ok: true, reservas: reservas, mias: mias };
}

function reservar_(d) {
  const cod = limpio_(d.codigo, 40), regalo = limpio_(d.regalo, 80), nombre = limpio_(d.nombre);
  const id = String(d.id || '').slice(0, 40);
  const cupos = Math.min(Math.max(parseInt(d.cupos, 10) || 1, 1), 20);
  if (!cod || !nombre || !id) return { ok: false, motivo: 'datos' };
  const est = estadoRegalos_(id);
  if (est.mias.indexOf(cod) >= 0) return Object.assign(est, { ok: true });           // ya lo tenía
  if ((est.reservas[cod] || 0) >= cupos) return Object.assign(est, { ok: false, motivo: 'agotado' });
  hojaRegalos_().appendRow([new Date(), regalo, cod, nombre, id]);
  return estadoRegalos_(id);
}

function cancelar_(d) {
  const cod = String(d.codigo || ''), id = String(d.id || '').slice(0, 40);
  const sh = hojaRegalos_();
  const n = sh.getLastRow() - 1;
  if (n > 0 && cod && id) {
    const filas = sh.getRange(2, 3, n, 3).getValues();
    for (let i = filas.length - 1; i >= 0; i--) {
      if (String(filas[i][0]) === cod && filas[i][2] === id) { sh.deleteRow(i + 2); break; }
    }
  }
  return estadoRegalos_(id);
}

/* ---------------- entradas web ---------------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.accion === 'regalos') return json_(estadoRegalos_(String(p.id || '')));
  // El contador de invitados solo responde con la clave correcta
  if (p.k !== CLAVE) return json_({ ok: false });
  return json_(conteo_());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.accion === 'reservar') return json_(reservar_(d));
    if (d.accion === 'cancelar') return json_(cancelar_(d));
    return json_(confirmar_(d));
  } finally {
    lock.releaseLock();
  }
}
