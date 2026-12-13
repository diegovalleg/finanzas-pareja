/**
 * Finanzas en pareja: guarda los gastos de la app en esta hoja de Google Sheets.
 * Pega este código en Extensiones > Apps Script (reemplaza todo) y cambia la CLAVE.
 * Luego: Implementar > Nueva implementación > Aplicación web,
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier persona.
 * Si ya estaba publicado: Implementar > Administrar implementaciones > lápiz > Nueva versión.
 */
const CLAVE = 'CAMBIA-ESTA-CLAVE';   // la misma que escribirán Diego y Ali en la app (larga, mejor)

const COLS = ['id', 'fecha', 'ambiente', 'tipo', 'persona', 'categoria', 'monto', 'detalle', 'creado', 'pago_fijo'];
const FCOLS = ['id', 'nombre', 'ambiente', 'categoria', 'monto', 'dia', 'desde', 'creado', 'fechas_cambiadas'];
const NOMBRES = { casa: 'Casa', diego: 'Diego', ali: 'Ali', gasto: 'Gasto', aporte: 'Aporte' };

// Abrir la URL en el navegador solo confirma que el script funciona. No muestra datos.
function doGet() {
  return ContentService.createTextOutput('Finanzas en pareja: el script está funcionando.');
}

// Todo pasa por POST: así la clave nunca va en la URL.
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return salida_({ error: 'formato' }); }
  if (CLAVE === 'CAMBIA-ESTA-CLAVE') return salida_({ error: 'configura' });
  if (!b || b.clave !== CLAVE) return salida_({ error: 'clave' });

  if (b.op === 'get') return salida_({ movs: leerMovs_(), cfg: leerCfg_(), fijos: leerFijos_() });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return salida_({ error: 'ocupado' });
  try {
    if (b.op === 'set') guardarMov_(b.m);
    else if (b.op === 'del') borrarMov_(String(b.id));
    else if (b.op === 'cfg') guardarCfg_(b.cfg || {});
    else if (b.op === 'fset') guardarFijo_(b.f);
    else if (b.op === 'fdel') borrarFijo_(String(b.id));
    else return salida_({ error: 'op' });
    SpreadsheetApp.flush();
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
const movsHoja_ = () => {
  const h = hoja_('Movimientos', COLS);
  // Hojas creadas con la versión anterior: agrega la columna nueva si falta.
  if (h.getLastColumn() < COLS.length) h.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
  return h;
};
const fijosHoja_ = () => {
  const h = hoja_('Pagos fijos', FCOLS);
  if (h.getLastColumn() < FCOLS.length) h.getRange(1, 1, 1, FCOLS.length).setValues([FCOLS]).setFontWeight('bold');
  return h;
};
const cfgHoja_ = () => hoja_('Ajustes', ['clave', 'valor']);

function texto_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v);
}

// Lee montos escritos a mano en la hoja: "12,50", "S/ 1,250.50", "1.250,50", "1,250".
function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  let s = String(v == null ? '' : v).replace(/[^\d.,-]/g, '');
  const c = s.lastIndexOf(','), p = s.lastIndexOf('.');
  if (c > p && !(p < 0 && /,\d{3}$/.test(s))) s = s.replace(/\./g, '').replace(',', '.');
  else s = s.replace(/,/g, '');
  return Number(s) || 0;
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
      cat: texto_(r[5]), monto: Math.round(num_(r[6]) * 100) / 100, desc: texto_(r[7]), creado: Number(r[8]) || 0,
      fijo: texto_(r[9])
    });
  }
  return out;
}

function fila_(m) {
  return [String(m.id), String(m.fecha), NOMBRES[m.amb] || m.amb, NOMBRES[m.tipo] || m.tipo,
          NOMBRES[m.persona] || m.persona, m.cat || '', num_(m.monto), m.desc || '', Number(m.creado) || Date.now(), m.fijo || ''];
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
  rango.offset(0, 0, 1, 2).setNumberFormat('@'); // id y fecha (AAAA-MM-DD) se guardan como texto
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
  for (let i = 1; i < v.length; i++) if (v[i][0]) o[String(v[i][0])] = num_(v[i][1]);
  return o;
}

function guardarCfg_(c) {
  const h = cfgHoja_();
  const filas = Object.keys(c).map(k => [k, num_(c[k])]);
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 2).clearContent();
  if (filas.length) h.getRange(2, 1, filas.length, 2).setValues(filas);
}

// ===== Pagos fijos (alquiler, luz, agua, internet…) =====
function leerFijos_() {
  const v = fijosHoja_().getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[0]) continue;
    out.push({
      id: String(r[0]), nombre: texto_(r[1]), amb: texto_(r[2]).toLowerCase(), cat: texto_(r[3]),
      monto: Math.round(num_(r[4]) * 100) / 100, dia: Math.min(Math.max(Math.round(num_(r[5])) || 1, 1), 31),
      desde: texto_(r[6]), creado: Number(r[7]) || 0, fechas: json_(r[8])
    });
  }
  return out;
}

function guardarFijo_(f) {
  if (!f || !f.id) return;
  const h = fijosHoja_();
  const n = buscar_(h, String(f.id));
  const rango = n ? h.getRange(n, 1, 1, FCOLS.length) : h.getRange(h.getLastRow() + 1, 1, 1, FCOLS.length);
  rango.offset(0, 0, 1, 1).setNumberFormat('@');
  rango.offset(0, 6, 1, 1).setNumberFormat('@'); // "desde" (AAAA-MM) como texto
  rango.offset(0, 8, 1, 1).setNumberFormat('@'); // fechas cambiadas por mes, en texto
  rango.setValues([[String(f.id), f.nombre || '', NOMBRES[f.amb] || f.amb, f.cat || '', num_(f.monto),
                    Number(f.dia) || 1, String(f.desde || ''), Number(f.creado) || Date.now(),
                    JSON.stringify(f.fechas || {})]]);
}

// Fechas cambiadas solo para un mes: {"2026-12": "2026-12-28"}
function json_(v) {
  try { const o = JSON.parse(texto_(v) || '{}'); return o && typeof o === 'object' ? o : {}; } catch (e) { return {}; }
}

function borrarFijo_(id) {
  const h = fijosHoja_();
  const n = buscar_(h, id);
  if (n) h.deleteRow(n);
}
