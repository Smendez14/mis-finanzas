/**
 * Mis finanzas: backend en Google Sheets.
 * Pegá este archivo en Extensiones > Apps Script de la planilla "Mis finanzas (datos de la app)".
 * Después: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 * Y corré la función "configurar" una vez para obtener tu link de configuración.
 */
const APP_URL = 'https://smendez14.github.io/mis-finanzas/';
// URL de la implementación (Implementar > Administrar las implementaciones > URL de App web, termina en /exec)
const WEB_URL = 'https://script.google.com/macros/s/AKfycbwmzOHDG9BEKhI3W3yQbmRxjQxXW682xaT41Mnmj5l0HQei9E2ueHm8BdRczlh6zIFKfg/exec';
const COLS = {
  Movimientos: ['id','fecha','tipo','monto','moneda','fx','usd','cat','viaje','padres','cuenta','dest','montoDest','nota','ts'],
  Cartera: ['ticker','cantidad','precio','moneda','act']
};
const KEY = { Movimientos: 'id', Cartera: 'ticker' };

function ss_() { return SpreadsheetApp.getActive(); }
function sh_(n) {
  let s = ss_().getSheetByName(n);
  if (!s) { s = ss_().insertSheet(n); if (COLS[n]) s.appendRow(COLS[n]); }
  return s;
}
function token_() {
  const p = PropertiesService.getScriptProperties();
  let t = p.getProperty('TOKEN');
  if (!t) { t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); p.setProperty('TOKEN', t); }
  return t;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** Corré esta función una vez (botón Ejecutar). Deja el link de configuración en la pestaña Resumen (celda A30): abrilo desde el celular. */
function configurar() {
  const url = WEB_URL;
  const link = APP_URL + '#setup=' + encodeURIComponent(url) + '~' + token_();
  const s = sh_('Resumen');
  s.getRange('A29').setValue('Link para conectar el celular (abrilo en Safari; no lo compartas):');
  s.getRange('A30').setValue(link);
  Logger.log('Listo: el link quedó en Resumen!A30');
}

function rows_(n) {
  const v = sh_(n).getDataRange().getValues();
  const h = v.shift() || [];
  const tz = ss_().getSpreadsheetTimeZone();
  return v.filter(r => r[0] !== '' && r[0] !== null).map(r => {
    const o = {};
    h.forEach((k, i) => {
      let x = r[i];
      if (x instanceof Date) x = Utilities.formatDate(x, tz, 'yyyy-MM-dd');
      if (x === '') return;
      o[k] = x;
    });
    return o;
  });
}
function cfg_() {
  const v = sh_('Config').getRange('A1').getValue();
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}

function doGet(e) {
  if (!e || !e.parameter || e.parameter.t !== token_()) return out_({ error: 'token' });
  return out_({ ok: true, mov: rows_('Movimientos'), cart: rows_('Cartera'), cfg: cfg_() });
}

function upsert_(n, obj) {
  const s = sh_(n), cols = COLS[n], key = String(obj[KEY[n]]);
  const row = cols.map(k => obj[k] === undefined || obj[k] === null ? '' : obj[k]);
  const f = s.getRange('A:A').createTextFinder(key).matchEntireCell(true).findNext();
  if (f && f.getRow() > 1) s.getRange(f.getRow(), 1, 1, cols.length).setValues([row]);
  else s.appendRow(row);
}
function del_(n, key) {
  const s = sh_(n);
  const f = s.getRange('A:A').createTextFinder(String(key)).matchEntireCell(true).findNext();
  if (f && f.getRow() > 1) s.deleteRow(f.getRow());
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'json' }); }
  if (b.t !== token_()) return out_({ error: 'token' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    (b.ops || []).forEach(op => {
      if (op.op === 'putMov') upsert_('Movimientos', op.data);
      else if (op.op === 'delMov') del_('Movimientos', op.id);
      else if (op.op === 'putCart') upsert_('Cartera', op.data);
      else if (op.op === 'delCart') del_('Cartera', op.id);
      else if (op.op === 'putCfg') sh_('Config').getRange('A1').setValue(JSON.stringify(op.data));
    });
  } finally { lock.releaseLock(); }
  return out_({ ok: true, n: (b.ops || []).length });
}
