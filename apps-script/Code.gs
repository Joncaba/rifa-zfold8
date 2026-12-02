/**
 * Rifa Galaxy Z Fold 8 — base de datos en Google Sheets.
 *
 * Instalación (una sola vez):
 * 1. Desde un navegador (no la app de Sheets) abre https://script.google.com y crea un "Proyecto nuevo".
 *    (También funciona desde una hoja: Extensiones > Apps Script.)
 * 2. Borra lo que haya, pega este archivo completo y guarda.
 * 3. Arriba elige la función "configurar" y toca Ejecutar. Acepta los permisos.
 *    Se crea la hoja "Rifa Galaxy Z Fold 8 - Boletos" en tu Google Drive.
 * 4. Implementar > Nueva implementación > tipo "Aplicación web".
 *    Ejecutar como: Yo. Quién tiene acceso: Cualquier usuario. Implementar.
 * 5. Copia la URL de la aplicación web (termina en /exec) y pásasela a Claude.
 *
 * Para marcar un boleto como pagado o liberarlo, cambia la columna "Estado" en la hoja.
 * Los apartados que vencen sin pago (o que liberas a mano) quedan guardados en la pestaña "Historial".
 *
 * Para actualizar el script después: pega el código nuevo, guarda, ejecuta "agregarHistorial" una vez
 * (acepta los permisos nuevos si los pide),
 * y luego Implementar > Administrar implementaciones > lápiz > Versión: "Nueva versión" > Implementar.
 * Así la dirección /exec sigue siendo la misma.
 */

const HOJA = 'Boletos';
const TOTAL = 100;
const HORAS = 24;
const PRECIO = 300;
const PAGINA = 'https://joncaba.github.io/rifa-zfold8/';
const COL = {num: 1, estado: 2, nombre: 3, tel: 4, apartado: 5, vence: 6, pagado: 7, wa: 8};

function libro() {
  const activo = SpreadsheetApp.getActive();
  if (activo) return activo;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('HOJA_ID');
  if (id) return SpreadsheetApp.openById(id);
  const nuevo = SpreadsheetApp.create('Rifa Galaxy Z Fold 8 - Boletos');
  props.setProperty('HOJA_ID', nuevo.getId());
  return nuevo;
}

/** La pestaña de boletos; si no existe todavía, la crea. */
function hojaBoletos() {
  const sh = libro().getSheetByName(HOJA);
  if (sh) return sh;
  configurar();
  return libro().getSheetByName(HOJA);
}

function configurar() {
  const ss = libro();
  ss.setSpreadsheetTimeZone('America/Mexico_City');
  const sh = ss.getSheetByName(HOJA) || ss.insertSheet(HOJA, 0);
  sh.clear();
  sh.getRange(1, 1, 1, 8).setValues([['Número', 'Estado', 'Nombre', 'Teléfono', 'Apartado el', 'Vence', 'Pagado el', 'WhatsApp']])
    .setFontWeight('bold').setBackground('#16171a').setFontColor('#ffffff');
  const filas = [];
  for (let n = 0; n < TOTAL; n++) filas.push([String(n).padStart(2, '0'), 'libre', '', '', '', '', '', '']);
  sh.getRange(2, COL.num, TOTAL, 1).setNumberFormat('@');
  sh.getRange(2, COL.tel, TOTAL, 1).setNumberFormat('@');
  sh.getRange(2, 1, TOTAL, 8).setValues(filas);
  const formulas = [];
  for (let r = 2; r < TOTAL + 2; r++) {
    formulas.push(['=IF(D' + r + '="","",HYPERLINK("https://wa.me/52"&RIGHT(REGEXREPLACE(D' + r + ',"\\D",""),10)&"?text="&ENCODEURL(' +
      'IF(B' + r + '="pagado","Hola "&C' + r + '&", recibí tu pago de $' + PRECIO + ' del boleto "&A' + r + '&" de la rifa del Galaxy Z Fold 8. ¡Gracias y mucha suerte! ' + PAGINA + '",' +
      '"Hola "&C' + r + '&", te recuerdo que tu boleto "&A' + r + '&" de la rifa del Galaxy Z Fold 8 está apartado hasta el "&TEXT(F' + r + ',"dd/mm hh:mm")&". Son $' + PRECIO + ' en efectivo. Si no se paga antes, se libera.")),' +
      'IF(B' + r + '="pagado","Enviar confirmación","Enviar recordatorio")))']);
  }
  sh.getRange(2, COL.wa, TOTAL, 1).setFormulas(formulas);
  sh.getRange(2, COL.apartado, TOTAL, 3).setNumberFormat('dd/mm/yyyy hh:mm');
  sh.getRange(2, COL.estado, TOTAL, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['libre', 'apartado', 'pagado'], true).build());
  const rango = sh.getRange(2, 1, TOTAL, 8);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$B2="pagado"').setBackground('#d7f5e3').setRanges([rango]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$B2="apartado"').setBackground('#fff1c2').setRanges([rango]).build(),
  ]);
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, 8, 130);
  hojaHistorial();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('liberarVencidos').timeBased().everyHours(1).create();
  if (!SpreadsheetApp.getActive()) ScriptApp.newTrigger('alEditar').forSpreadsheet(ss).onEdit().create();
  Logger.log('Hoja de boletos: ' + ss.getUrl());
}

function alEditar(e) { onEdit(e); }

/** Cuando cambias el Estado a mano en la hoja, llena o limpia las fechas. */
function onEdit(e) {
  const r = e.range, sh = r.getSheet();
  if (sh.getName() !== HOJA || r.getColumn() !== COL.estado || r.getRow() < 2 || r.getNumRows() !== 1) return;
  const fila = r.getRow(), v = String(e.value || '').toLowerCase(), ahora = new Date();
  if (v === 'pagado') sh.getRange(fila, COL.pagado).setValue(ahora);
  else if (v === 'apartado') {
    sh.getRange(fila, COL.apartado, 1, 3).setValues([[ahora, new Date(ahora.getTime() + HORAS * 3600e3), '']]);
  } else if (v === 'libre') {
    const f = sh.getRange(fila, 1, 1, 7).getValues()[0];
    if (f[COL.nombre - 1] || f[COL.tel - 1]) guardarHistorial(f, 'Liberado a mano (antes: ' + (e.oldValue || '') + ')');
    sh.getRange(fila, COL.nombre, 1, 5).clearContent();
  }
}

function hojaHistorial() {
  const ss = libro();
  let h = ss.getSheetByName('Historial');
  if (!h) {
    h = ss.insertSheet('Historial');
    h.getRange(1, 1, 1, 7).setValues([['Número', 'Nombre', 'Teléfono', 'Apartado el', 'Venció el', 'Motivo', 'Registrado el']])
      .setFontWeight('bold').setBackground('#16171a').setFontColor('#ffffff');
    h.setFrozenRows(1);
    h.getRange('A:A').setNumberFormat('@'); h.getRange('C:C').setNumberFormat('@');
    h.getRange('D:E').setNumberFormat('dd/mm/yyyy hh:mm'); h.getRange('G:G').setNumberFormat('dd/mm/yyyy hh:mm');
    h.setColumnWidths(1, 7, 140);
  }
  return h;
}

function guardarHistorial(f, motivo) {
  hojaHistorial().appendRow([String(f[COL.num - 1]), f[COL.nombre - 1], String(f[COL.tel - 1]), f[COL.apartado - 1], f[COL.vence - 1], motivo, new Date()]);
}

function liberarVencidos() {
  const sh = hojaBoletos();
  const datos = sh.getRange(2, 1, TOTAL, 7).getValues(), ahora = Date.now();
  datos.forEach((f, i) => {
    const vence = f[COL.vence - 1];
    if (f[COL.estado - 1] === 'apartado' && vence instanceof Date && vence.getTime() < ahora) {
      guardarHistorial(f, 'Venció sin pago');
      sh.getRange(i + 2, COL.estado).setValue('libre');
      sh.getRange(i + 2, COL.nombre, 1, 5).clearContent();
    }
  });
}

function corto(n) {
  const p = String(n || '').trim().split(/\s+/);
  return p.length > 1 && p[1] ? p[0] + ' ' + p[1][0].toUpperCase() + '.' : (p[0] || '');
}

function estadoPublico() {
  const datos = hojaBoletos().getRange(2, 1, TOTAL, 6).getValues();
  const boletos = {};
  datos.forEach(f => {
    const e = f[COL.estado - 1];
    if (e === 'apartado' || e === 'pagado') {
      const b = {e: e === 'pagado' ? 'pa' : 'ap', n: corto(f[COL.nombre - 1])};
      if (e === 'apartado' && f[COL.vence - 1] instanceof Date) b.v = f[COL.vence - 1].toISOString();
      boletos[Number(f[COL.num - 1])] = b;
    }
  });
  return boletos;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const lock = LockService.getScriptLock();
  if (lock.tryLock(10000)) { try { liberarVencidos(); } finally { lock.releaseLock(); } }
  return json({ok: true, horas: HORAS, boletos: estadoPublico()});
}

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return json({ok: false, error: 'datos'}); }
  if (p.accion === 'admin_lista' || p.accion === 'admin_cambiar') return admin(p);
  if (p.accion !== 'apartar') return json({ok: false, error: 'accion'});
  const nombre = String(p.nombre || '').trim().slice(0, 60);
  const tel = String(p.telefono || '').replace(/\D/g, '').slice(-13);
  const nums = [...new Set((p.numeros || []).map(Number))].filter(n => Number.isInteger(n) && n >= 0 && n < TOTAL);
  if (!nombre || tel.length < 10 || !nums.length || nums.length > 20) return json({ok: false, error: 'datos'});
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({ok: false, error: 'ocupado'});
  try {
    liberarVencidos();
    const sh = hojaBoletos();
    const estados = sh.getRange(2, COL.estado, TOTAL, 1).getValues();
    const ocupados = nums.filter(n => estados[n][0] !== 'libre');
    if (ocupados.length) return json({ok: false, error: 'ocupados', ocupados, boletos: estadoPublico()});
    const ahora = new Date(), vence = new Date(ahora.getTime() + HORAS * 3600e3);
    nums.forEach(n => sh.getRange(n + 2, COL.estado, 1, 6).setValues([['apartado', nombre, tel, ahora, vence, '']]));
    return json({ok: true, vence: vence.toISOString(), boletos: estadoPublico()});
  } finally {
    lock.releaseLock();
  }
}

/** El organizador se identifica con la misma clave de GitHub que usa en la página (#admin). */
const REPO = 'Joncaba/rifa-zfold8';
function esOrganizador(token) {
  token = String(token || '');
  if (token.length < 20) return false;
  const llave = 'org_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  const cache = CacheService.getScriptCache();
  if (cache.get(llave) === '1') return true;
  const r = UrlFetchApp.fetch('https://api.github.com/repos/' + REPO, {headers: {Authorization: 'Bearer ' + token, 'User-Agent': 'rifa'}, muteHttpExceptions: true});
  if (r.getResponseCode() !== 200) return false;
  const j = JSON.parse(r.getContentText());
  const ok = !!(j.permissions && j.permissions.push);
  if (ok) cache.put(llave, '1', 21600);
  return ok;
}

function listaPrivada() {
  const datos = hojaBoletos().getRange(2, 1, TOTAL, 7).getValues(), out = {};
  datos.forEach(f => {
    if (f[COL.estado - 1] === 'libre' && !f[COL.nombre - 1]) return;
    const fecha = v => v instanceof Date ? v.toISOString() : '';
    out[Number(f[COL.num - 1])] = {estado: f[COL.estado - 1], nombre: f[COL.nombre - 1], telefono: String(f[COL.tel - 1]),
      apartado: fecha(f[COL.apartado - 1]), vence: fecha(f[COL.vence - 1]), pagado: fecha(f[COL.pagado - 1])};
  });
  return out;
}

function admin(p) {
  if (!esOrganizador(p.token)) return json({ok: false, error: 'clave'});
  if (p.accion === 'admin_lista') return json({ok: true, boletos: estadoPublico(), privados: listaPrivada()});
  const n = Number(p.numero), estado = String(p.estado || '');
  if (!Number.isInteger(n) || n < 0 || n >= TOTAL || ['libre', 'apartado', 'pagado'].indexOf(estado) < 0) return json({ok: false, error: 'datos'});
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({ok: false, error: 'ocupado'});
  try {
    const sh = hojaBoletos(), fila = n + 2, ahora = new Date();
    const f = sh.getRange(fila, 1, 1, 7).getValues()[0];
    const nombre = String(p.nombre || '').trim().slice(0, 60);
    const tel = String(p.telefono || '').replace(/\D/g, '').slice(-13);
    if (estado === 'libre') {
      if (f[COL.nombre - 1] || f[COL.tel - 1]) guardarHistorial(f, 'Liberado desde la página (antes: ' + f[COL.estado - 1] + ')');
      sh.getRange(fila, COL.estado).setValue('libre');
      sh.getRange(fila, COL.nombre, 1, 5).clearContent();
    } else {
      const antes = f[COL.estado - 1];
      let ap = f[COL.apartado - 1], ve = f[COL.vence - 1], pa = f[COL.pagado - 1];
      if (estado === 'apartado' && antes !== 'apartado') { ap = ahora; ve = new Date(ahora.getTime() + HORAS * 3600e3); pa = ''; }
      if (estado === 'pagado' && antes !== 'pagado') { pa = ahora; if (!ap) ap = ahora; }
      sh.getRange(fila, COL.estado, 1, 6).setValues([[estado, nombre, tel, ap, ve, pa]]);
    }
    return json({ok: true, boletos: estadoPublico(), privados: listaPrivada()});
  } finally {
    lock.releaseLock();
  }
}

/** Ejecútala una vez si ya tenías el script instalado antes del historial. */
function agregarHistorial() { hojaHistorial(); }
