/**
 * Finanzas en pareja: guarda los gastos de la app en esta hoja de Google Sheets.
 * Pega este código en Extensiones > Apps Script (reemplaza todo) y cambia la CLAVE.
 * Luego: Implementar > Nueva implementación > Aplicación web,
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier persona.
 * Si ya estaba publicado: Implementar > Administrar implementaciones > lápiz > Nueva versión.
 */
const CLAVE = 'CAMBIA-ESTA-CLAVE';   // la misma que escribirán Diego y Ali en la app (larga, mejor)

// ===== Avisos de pagos fijos (notificación en el iPhone y/o correo) =====
// Los pagos de la casa avisan a los dos; los personales, solo al dueño.
// Notificación en el celular con la app gratuita ntfy: cada uno se suscribe a SU tema.
// Inventen nombres largos y difíciles de adivinar (quien sepa el nombre puede leer los avisos).
const NTFY = { diego: 'TEMA_DE_DIEGO', ali: 'TEMA_DE_ALI' };
// Correo (opcional). Déjalo así si solo quieren la notificación.
const CORREOS = { diego: 'CORREO_DE_DIEGO@gmail.com', ali: 'CORREO_DE_ALI@gmail.com' };
const HORA_AVISO = 8;          // hora del aviso (0 a 23), en la zona horaria del proyecto
const AVISAR_DIAS_ANTES = 0;   // 0 = solo el mismo día · 1 = también el día anterior
const APP_URL = 'https://diegovalleg.github.io/finanzas-pareja/#casa';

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

// ===== Avisos por correo =====
// 1) Llena CORREOS arriba.  2) En el editor elige la función activarAvisos y pulsa Ejecutar (una sola vez).
// Desde ahí, todos los días a la HORA_AVISO revisa qué pagos fijos vencen y manda el correo.

function activarAvisos() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'avisarPagos')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('avisarPagos').timeBased().everyDays(1).atHour(HORA_AVISO).create();
  Logger.log('Avisos activados: todos los días a las ' + HORA_AVISO + ':00 (' + Session.getScriptTimeZone() + ').');
}

function desactivarAvisos() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'avisarPagos')
    .forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('Avisos desactivados.');
}

// Manda ahora un aviso de prueba con los próximos pagos pendientes, sin esperar al día.
function probarAviso() { avisarPagos(true); }

// Prueba solo la notificación (no depende de los pagos). Mira el resultado en "Registro de ejecución".
function probarNotificacion() {
  Object.keys(NTFY).forEach(k => {
    const tema = NTFY[k];
    if (!tema || tema.indexOf('TEMA_DE_') === 0) { Logger.log(k + ': falta poner su tema en NTFY (línea 15).'); return; }
    const r = UrlFetchApp.fetch('https://ntfy.sh', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ topic: tema, title: 'Prueba de Finanzas en pareja', message: 'Si ves esto, las notificaciones funcionan.', click: APP_URL, tags: ['white_check_mark'] })
    });
    Logger.log(k + ' (' + tema + '): ntfy respondió ' + r.getResponseCode() + (r.getResponseCode() === 200 ? ' — enviada.' : ' — ' + r.getContentText()));
  });
}

function avisarPagos(prueba) {
  const tz = Session.getScriptTimeZone();
  const hoy = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const objetivos = [hoy];
  for (let i = 1; i <= AVISAR_DIAS_ANTES; i++) objetivos.push(sumarDias_(hoy, i));

  const movs = leerMovs_();
  const pendientes = [];
  // Se revisa este mes y el anterior (por si una fecha se cambió hacia este mes).
  [mesDe_(hoy, -1), mesDe_(hoy, 0), mesDe_(hoy, 1)].forEach(ym => {
    leerFijos_().forEach(f => {
      if ((f.desde || '') > ym) return;
      const fecha = (f.fechas && f.fechas[ym]) || (ym + '-' + pad_(Math.min(f.dia || 1, ultimoDia_(ym))));
      const pagado = movs.some(m => m.fijo === f.id && m.fecha.slice(0, 7) === ym);
      if (!pagado) pendientes.push({ f: f, fecha: fecha });
    });
  });

  const aAvisar = prueba
    ? pendientes.filter(x => x.fecha >= hoy).sort((a, b) => a.fecha.localeCompare(b.fecha)).slice(0, 5)
    : pendientes.filter(x => objetivos.indexOf(x.fecha) >= 0);
  Logger.log('Hoy: ' + hoy + ' · pagos fijos en la hoja: ' + leerFijos_().length + ' · pendientes: ' + pendientes.length + ' · a avisar: ' + aAvisar.length);
  if (!aAvisar.length) { Logger.log(prueba ? 'No hay pagos pendientes próximos: crea un pago fijo en la app (y ábrela para que se suba a la hoja).' : 'Hoy no vence ningún pago pendiente.'); return; }

  // Agrupar por persona: casa -> los dos; personal -> solo el dueño.
  const porPersona = { diego: [], ali: [] };
  aAvisar.forEach(x => {
    if (x.f.amb === 'casa') { porPersona.diego.push(x); porPersona.ali.push(x); }
    else if (porPersona[x.f.amb]) porPersona[x.f.amb].push(x);
  });

  Object.keys(porPersona).forEach(k => {
    const lista = porPersona[k];
    if (!lista.length) return;
    notificar_(k, lista, hoy, prueba);
    const correo = CORREOS[k];
    if (!correo || correo.indexOf('CORREO_DE_') === 0) return;
    const total = lista.reduce((s, x) => s + (Number(x.f.monto) || 0), 0);
    const deHoy = lista.filter(x => x.fecha === hoy);
    const asunto = prueba ? 'Prueba: próximos pagos (' + soles_(total) + ')'
      : deHoy.length === lista.length
        ? (lista.length === 1 ? 'Hoy vence: ' + lista[0].f.nombre + ' ' + soles_(total) : 'Hoy vencen ' + lista.length + ' pagos (' + soles_(total) + ')')
        : 'Pagos por vencer (' + soles_(total) + ')';
    const filas = lista.map(x =>
      '<tr><td style="padding:10px 12px;border-bottom:1px solid #e2e8e9">' +
        '<b style="font-size:16px">' + esc_(x.f.nombre) + '</b><br>' +
        '<span style="color:#5b6b6f;font-size:13px">' + (x.f.amb === 'casa' ? 'Casa' : (x.f.amb === 'diego' ? 'Diego' : 'Ali')) +
        ' · ' + (x.fecha === hoy ? '<b style="color:#9a5b00">vence hoy</b>' : 'vence el ' + fechaLarga_(x.fecha)) + '</span></td>' +
      '<td style="padding:10px 12px;border-bottom:1px solid #e2e8e9;text-align:right;font-weight:800;font-size:16px;white-space:nowrap">' + soles_(x.f.monto) + '</td></tr>'
    ).join('');
    const html =
      '<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;color:#0f1a1c">' +
      '<div style="background:#0b6b6b;color:#fff;border-radius:16px;padding:18px 20px">' +
        '<div style="font-size:13px;opacity:.85">Finanzas en pareja · ' + fechaLarga_(hoy) + '</div>' +
        '<div style="font-size:28px;font-weight:800;margin-top:4px">' + soles_(total) + '</div>' +
        '<div style="font-size:14px;opacity:.9">' + (prueba ? 'Próximos pagos pendientes' : 'por pagar ' + (deHoy.length === lista.length ? 'hoy' : 'pronto')) + '</div></div>' +
      '<table style="width:100%;border-collapse:collapse;margin:12px 0">' + filas + '</table>' +
      '<a href="' + APP_URL + '" style="display:block;text-align:center;background:#0b6b6b;color:#fff;text-decoration:none;font-weight:700;padding:14px;border-radius:12px">Abrir la app y pagar</a>' +
      '<p style="font-size:12px;color:#5b6b6f;text-align:center">Si ya pagaste, regístralo en la app con el botón Pagar y no te volverá a avisar.</p></div>';
    MailApp.sendEmail({ to: correo, subject: asunto, htmlBody: html, name: 'Finanzas en pareja' });
  });
}

// Notificación al iPhone/Android por ntfy.sh
function notificar_(k, lista, hoy, prueba) {
  const tema = NTFY[k];
  if (!tema || tema.indexOf('TEMA_DE_') === 0) { Logger.log(k + ': sin tema de ntfy, no se notifica.'); return; }
  const total = lista.reduce((s, x) => s + (Number(x.f.monto) || 0), 0);
  const todosHoy = lista.every(x => x.fecha === hoy);
  const titulo = prueba ? 'Prueba: próximos pagos'
    : lista.length === 1 ? (todosHoy ? 'Hoy vence: ' : 'Por vencer: ') + lista[0].f.nombre
    : (todosHoy ? 'Hoy vencen ' : 'Por vencer: ') + lista.length + ' pagos';
  const cuerpo = lista.map(x => x.f.nombre + ' · ' + soles_(x.f.monto) + (x.f.amb === 'casa' ? ' (casa)' : '') +
    (x.fecha === hoy ? '' : ' · ' + fechaLarga_(x.fecha))).join('\n') +
    (lista.length > 1 ? '\nTotal: ' + soles_(total) : '') + '\nToca para abrir la app.';
  const r = UrlFetchApp.fetch('https://ntfy.sh', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ topic: tema, title: titulo, message: cuerpo, click: APP_URL,
                              tags: ['moneybag'], priority: todosHoy && !prueba ? 4 : 3 })
  });
  Logger.log(k + ': notificación ' + (r.getResponseCode() === 200 ? 'enviada' : 'falló (' + r.getResponseCode() + '): ' + r.getContentText()));
}

function pad_(n) { return String(n).padStart(2, '0'); }
function ultimoDia_(ym) { const p = ym.split('-').map(Number); return new Date(p[0], p[1], 0).getDate(); }
function mesDe_(fecha, delta) { const p = fecha.split('-').map(Number); const d = new Date(p[0], p[1] - 1 + delta, 1); return d.getFullYear() + '-' + pad_(d.getMonth() + 1); }
function sumarDias_(fecha, n) { const p = fecha.split('-').map(Number); const d = new Date(p[0], p[1] - 1, p[2] + n); return d.getFullYear() + '-' + pad_(d.getMonth() + 1) + '-' + pad_(d.getDate()); }
function fechaLarga_(fecha) {
  const p = fecha.split('-').map(Number), d = new Date(p[0], p[1] - 1, p[2]);
  const dias = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
  const meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'setiembre', 'octubre', 'noviembre', 'diciembre'];
  return dias[d.getDay()] + ' ' + p[2] + ' de ' + meses[p[1] - 1];
}
function soles_(n) {
  const v = (Math.round((Number(n) || 0) * 100) / 100).toFixed(2).split('.');
  return 'S/ ' + v[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '.' + v[1];
}
function esc_(t) { return String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
