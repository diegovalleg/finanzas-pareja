/**
 * Finanzas en pareja: guarda los gastos de la app en esta hoja de Google Sheets.
 * Pega este código en Extensiones > Apps Script (reemplaza todo) y cambia la CLAVE.
 * Luego: Implementar > Nueva implementación > Aplicación web,
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier persona.
 */
const CLAVE = 'CAMBIA-ESTA-CLAVE';   // la misma que escribirán Diego y Ali en la app

const COLS = ['id', 'fecha', 'ambiente', 'tipo', 'persona', 'categoria', 'monto', 'detalle', 'creado'];
const NOMBRES = { casa: 'Casa', diego: 'Diego', ali: 'Ali', gasto: 'Gasto', aporte: 'Aporte' };

function doGet(e) {
  if ((e.parameter.clave || '') !== CLAVE) return salida_({ error: 'clave' });
  return salida_({ movs: leerMovs_(), cfg: leerCfg_() });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return salida_({ error: 'formato' }); }
  if (b.clave !== CLAVE) return salida_({ error: 'clave' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.op === 'set') guardarMov_(b.m);
    else if (b.op === 'del') borrarMov_(String(b.id));
    else if (b.op === 'cfg') guardarCfg_(b.cfg || {});
    else return salida_({ error: 'op' });
    return salida_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function salida_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hoja_(nombre, encabezado) {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(nombre);
  if (!h) {
    h = ss.insertSheet(nombre);
    h.appendRow(encabezado);
    h.setFrozenRows(1);
    h.getRange(1, 1, 1, encabezado.length).setFontWeight('bold');
  }
  return h;
}
const movsHoja_ = () => hoja_('Movimientos', COLS);
const cfgHoja_ = () => hoja_('Ajustes', ['clave', 'valor']);

function texto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v);
}

function leerMovs_() {
  const v = movsHoja_().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[0]) continue;
    out.push({
      id: String(r[0]), fecha: texto_(r[1]),
      amb: texto_(r[2]).toLowerCase(), tipo: texto_(r[3]).toLowerCase(), persona: texto_(r[4]).toLowerCase(),
      cat: texto_(r[5]), monto: Number(r[6]) || 0, desc: texto_(r[7]), creado: Number(r[8]) || 0
    });
  }
  return out;
}

function fila_(m) {
  return [String(m.id), String(m.fecha), NOMBRES[m.amb] || m.amb, NOMBRES[m.tipo] || m.tipo,
          NOMBRES[m.persona] || m.persona, m.cat || '', Number(m.monto) || 0, m.desc || '', Number(m.creado) || Date.now()];
}

function buscar_(h, id) {
  const ids = h.getRange(1, 1, Math.max(h.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 1;
  return 0;
}

function guardarMov_(m) {
  if (!m || !m.id) return;
  const h = movsHoja_();
  const n = buscar_(h, String(m.id));
  const rango = n ? h.getRange(n, 1, 1, COLS.length) : h.getRange(h.getLastRow() + 1, 1, 1, COLS.length);
  rango.offset(0, 1, 1, 1).setNumberFormat('@'); // la fecha se guarda como texto AAAA-MM-DD
  rango.setValues([fila_(m)]);
}

function borrarMov_(id) {
  const h = movsHoja_();
  const n = buscar_(h, id);
  if (n) h.deleteRow(n);
}

function leerCfg_() {
  const v = cfgHoja_().getDataRange().getValues();
  const o = {};
  for (let i = 1; i < v.length; i++) if (v[i][0]) o[String(v[i][0])] = Number(v[i][1]) || 0;
  return o;
}

function guardarCfg_(c) {
  const h = cfgHoja_();
  const filas = Object.keys(c).map(k => [k, Number(c[k]) || 0]);
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 2).clearContent();
  if (filas.length) h.getRange(2, 1, filas.length, 2).setValues(filas);
}
