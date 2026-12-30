/**
 * Finanzas en pareja: guarda los gastos de la app en esta hoja de Google Sheets.
 * Pega este código en Extensiones > Apps Script (reemplaza todo) y cambia la CLAVE.
 * Luego: Implementar > Nueva implementación > Aplicación web,
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier persona.
 * Si ya estaba publicado: Implementar > Administrar implementaciones > lápiz > Nueva versión.
 */
const CLAVE = 'CAMBIA-ESTA-CLAVE';   // la misma que escribirán Diego y Ali en la app (larga, mejor)

// ===== Avisos de pagos fijos =====
// Notificación en el iPhone desde la propia app: en la app, Ajustes › "Activar notificaciones".
// Luego ejecuta activarAvisos una vez (aquí en el editor) para que revise todos los días.
// Correo (opcional). Déjalo así si solo quieren la notificación.
const CORREOS = { diego: 'CORREO_DE_DIEGO@gmail.com', ali: 'CORREO_DE_ALI@gmail.com' };
const HORA_AVISO = 8;          // hora del aviso (0 a 23), en la zona horaria del proyecto
const AVISAR_DIAS_ANTES = 3;   // avisa desde 3 días antes hasta el día de pago (0 = solo el mismo día)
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
  // La app, al recibir una notificación, pregunta qué mostrar (solo con un aparato ya registrado).
  if (b && b.op === 'paviso') return salida_(mensajePush_(String(b.endpoint || '')));
  if (CLAVE === 'CAMBIA-ESTA-CLAVE') return salida_({ error: 'configura' });
  if (!b || b.clave !== CLAVE) return salida_({ error: 'clave' });

  if (b.op === 'get') return salida_({ movs: leerMovs_(), cfg: leerCfg_(), fijos: leerFijos_() });
  if (b.op === 'pkey') return salida_({ key: vapidPublica_() });
  if (b.op === 'psub') { guardarSuscripcion_(b.sub, b.persona); return salida_({ ok: true }); }
  if (b.op === 'punsub') { borrarSuscripcion_(String(b.endpoint || '')); return salida_({ ok: true }); }
  if (b.op === 'ptest') return salida_(pushPrueba_(String(b.endpoint || '')));

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return salida_({ error: 'ocupado' });
  let nuevo = false;
  try {
    if (b.op === 'set') nuevo = guardarMov_(b.m);
    else if (b.op === 'del') borrarMov_(String(b.id));
    else if (b.op === 'cfg') guardarCfg_(b.cfg || {});
    else if (b.op === 'fset') guardarFijo_(b.f);
    else if (b.op === 'fdel') borrarFijo_(String(b.id));
    else return salida_({ error: 'op' });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  // Aviso al otro cuando se registra algo nuevo de la casa. Si falla, el gasto ya quedó guardado.
  if (nuevo && b.m.amb === 'casa') {
    try { avisarMovimiento_(b.m, b.por); } catch (err) { console.error('Aviso de movimiento: ' + err); }
  }
  return salida_({ ok: true });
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

// Devuelve true si es un movimiento nuevo (no una edición ni un reintento).
function guardarMov_(m) {
  if (!m || !m.id) return false;
  const h = movsHoja_();
  const n = buscar_(h, String(m.id));
  const rango = n ? h.getRange(n, 1, 1, COLS.length) : h.getRange(h.getLastRow() + 1, 1, 1, COLS.length);
  rango.offset(0, 0, 1, 2).setNumberFormat('@'); // id y fecha (AAAA-MM-DD) se guardan como texto
  rango.setValues([fila_(m)]);
  return !n;
}

// Notifica a los celulares del otro: quién, cuánto, en qué y cuánto queda en la cuenta.
function avisarMovimiento_(m, por) {
  const autor = por === 'ali' || por === 'diego' ? por : m.persona;
  const subs = suscripciones_();
  const eps = Object.keys(subs).filter(ep => subs[ep].persona !== autor);
  if (!eps.length) return;
  const aporte = m.tipo === 'aporte';
  const saldo = leerMovs_().filter(x => x.amb === 'casa')
    .reduce((s, x) => s + (x.tipo === 'aporte' ? x.monto : -x.monto), 0);
  const titulo = (NOMBRES[autor] || 'Alguien') + (aporte ? ' depositó ' : ' registró un gasto de ') + soles_(m.monto);
  const motivo = aporte ? (m.desc || 'Aporte a la cuenta de la casa') : (m.desc ? m.desc + ' · ' + m.cat : m.cat);
  const cuerpo = motivo + '\nSaldo en la cuenta de la casa: ' + (saldo < 0 ? '-' : '') + soles_(Math.abs(saldo));
  eps.forEach(ep => {
    guardarMensaje_(ep, titulo, cuerpo, 'mov-' + m.id);
    enviarPush_(ep);
  });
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

// Prueba la notificación en todos los celulares activados. Mira el resultado en "Registro de ejecución".
function probarNotificacion() {
  const subs = suscripciones_(), eps = Object.keys(subs);
  if (!eps.length) { Logger.log('Ningún celular activado. En la app: Ajustes › Activar notificaciones.'); return; }
  eps.forEach(ep => Logger.log((subs[ep].persona || '?') + ': ' + JSON.stringify(pushPrueba_(ep))));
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
      const cada = Math.max(1, Number(f.fechas && f.fechas._cada) || 1); // cada 2, 3, 6 o 12 meses
      if (cada > 1 && mesesEntre_(f.desde || ym, ym) % cada !== 0) return;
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

  notificar_(aAvisar, hoy, prueba);

  // Agrupar por persona: casa -> los dos; personal -> solo el dueño.
  const porPersona = { diego: [], ali: [] };
  aAvisar.forEach(x => {
    if (x.f.amb === 'casa') { porPersona.diego.push(x); porPersona.ali.push(x); }
    else if (porPersona[x.f.amb]) porPersona[x.f.amb].push(x);
  });

  Object.keys(porPersona).forEach(k => {
    const lista = porPersona[k];
    if (!lista.length) return;
    const correo = CORREOS[k];
    if (!correo || correo.indexOf('CORREO_DE_') === 0) return;
    const total = lista.reduce((s, x) => s + (Number(x.f.monto) || 0), 0);
    const deHoy = lista.filter(x => x.fecha === hoy);
    const asunto = prueba ? 'Prueba: próximos pagos (' + soles_(total) + ')'
      : deHoy.length === lista.length
        ? (lista.length === 1 ? 'Hoy vence: ' + lista[0].f.nombre + ' ' + soles_(total) : 'Hoy vencen ' + lista.length + ' pagos (' + soles_(total) + ')')
        : (lista.length === 1 ? lista[0].f.nombre + ' ' + cuando_(lista[0].fecha, hoy) + ' (' + soles_(total) + ')' : 'Pagos por vencer (' + soles_(total) + ')');
    const filas = lista.map(x =>
      '<tr><td style="padding:10px 12px;border-bottom:1px solid #e2e8e9">' +
        '<b style="font-size:16px">' + esc_(x.f.nombre) + '</b><br>' +
        '<span style="color:#5b6b6f;font-size:13px">' + (x.f.amb === 'casa' ? 'Casa' : (x.f.amb === 'diego' ? 'Diego' : 'Ali')) +
        ' · ' + (x.fecha <= sumarDias_(hoy, 1) ? '<b style="color:#9a5b00">' + cuando_(x.fecha, hoy) + '</b>' : cuando_(x.fecha, hoy)) + '</span></td>' +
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

// ===== Notificaciones Web Push (desde la propia app) =====
// Por cada celular activado arma su aviso (casa + lo suyo) y le manda un "toque" vacío.
// La app, al despertar, pide el texto con op 'paviso' y muestra la notificación.
function notificar_(items, hoy, prueba) {
  const subs = suscripciones_(), eps = Object.keys(subs);
  if (!eps.length) { Logger.log('Notificaciones: ningún celular activado.'); return; }
  eps.forEach(ep => {
    const quien = subs[ep].persona;
    const lista = items.filter(x => x.f.amb === 'casa' || !quien || x.f.amb === quien);
    if (!lista.length) return;
    lista.sort((a, b) => a.fecha.localeCompare(b.fecha));
    const total = lista.reduce((s, x) => s + (Number(x.f.monto) || 0), 0);
    const titulo = prueba ? 'Prueba: próximos pagos'
      : lista.length === 1 ? lista[0].f.nombre + ' ' + cuando_(lista[0].fecha, hoy)
      : (lista.some(x => x.fecha === hoy) ? 'Pagos por vencer (uno vence hoy)' : lista.length + ' pagos por vencer');
    const cuerpo = lista.length === 1
      ? soles_(lista[0].f.monto) + (lista[0].f.amb === 'casa' ? ' · casa' : '') + ' · ' + fechaLarga_(lista[0].fecha) + '\nToca para abrir la app y pagar.'
      : lista.map(x => x.f.nombre + ' · ' + soles_(x.f.monto) + (x.f.amb === 'casa' ? ' (casa)' : '') +
        ' · ' + cuando_(x.fecha, hoy)).join('\n') + '\nTotal: ' + soles_(total);
    guardarMensaje_(ep, titulo, cuerpo);
    Logger.log((quien || '?') + ': ' + JSON.stringify(enviarPush_(ep)));
  });
}

function suscripciones_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('push_subs') || '{}'); } catch (e) { return {}; }
}
function guardarSuscripcion_(sub, persona) {
  if (!sub || !/^https:\/\//.test(sub.endpoint || '')) return;
  const subs = suscripciones_();
  subs[sub.endpoint] = { persona: persona === 'ali' ? 'ali' : persona === 'diego' ? 'diego' : '', t: Date.now() };
  PropertiesService.getScriptProperties().setProperty('push_subs', JSON.stringify(subs));
}
function borrarSuscripcion_(ep) {
  const subs = suscripciones_(); delete subs[ep];
  PropertiesService.getScriptProperties().setProperty('push_subs', JSON.stringify(subs));
  const m = mensajes_(); delete m[ep];
  PropertiesService.getScriptProperties().setProperty('push_msgs', JSON.stringify(m));
}
function mensajes_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('push_msgs') || '{}'); } catch (e) { return {}; }
}
function guardarMensaje_(ep, title, body, tag) {
  const m = mensajes_(); m[ep] = { title: title, body: body, tag: tag || 'pagos', t: Date.now() };
  PropertiesService.getScriptProperties().setProperty('push_msgs', JSON.stringify(m));
}
function mensajePush_(ep) {
  if (!suscripciones_()[ep]) return { error: 'desconocido' };
  const m = mensajes_()[ep];
  if (m && Date.now() - m.t < 36 * 3600 * 1000) return { title: m.title, body: m.body, tag: m.tag };
  return { title: 'Finanzas en pareja', body: 'Tienes pagos por revisar. Toca para abrir la app.' };
}
function pushPrueba_(ep) {
  if (!suscripciones_()[ep]) return { error: 'desconocido' };
  guardarMensaje_(ep, 'Prueba de Finanzas en pareja', 'Si ves esto, las notificaciones funcionan.');
  return enviarPush_(ep);
}

// Envía un push vacío firmado con VAPID (ES256). Si el aparato ya no existe (404/410) se borra.
function enviarPush_(ep) {
  const aud = ep.match(/^https:\/\/[^/]+/)[0];
  const jwt = jwtVapid_(aud);
  const r = UrlFetchApp.fetch(ep, {
    method: 'post', muteHttpExceptions: true, payload: '',
    headers: { TTL: '86400', Authorization: 'vapid t=' + jwt + ', k=' + vapidPublica_() }
  });
  const code = r.getResponseCode();
  if (code === 404 || code === 410) borrarSuscripcion_(ep);
  return { code: code, ok: code >= 200 && code < 300, detalle: code >= 300 ? r.getContentText().slice(0, 200) : '' };
}

function jwtVapid_(aud) {
  const enc = o => b64u_(Utilities.newBlob(JSON.stringify(o)).getBytes());
  const datos = enc({ typ: 'JWT', alg: 'ES256' }) + '.' +
    enc({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'https://diegovalleg.github.io/finanzas-pareja/' });
  const firma = firmarES256_(Utilities.newBlob(datos).getBytes(), vapidPrivada_());
  return datos + '.' + b64u_(firma);
}

// --- Claves VAPID: se crean solas la primera vez y quedan guardadas en el proyecto.
function vapidPrivada_() {
  const pr = PropertiesService.getScriptProperties();
  let h = pr.getProperty('vapid_d');
  if (!h) {
    let d = B0_;
    while (d <= B0_ || d >= EC_.n) {
      const semilla = [1, 2, 3, 4].map(() => Utilities.getUuid()).join('') + Date.now() + Math.random();
      d = bytesAInt_(sha256_(Utilities.newBlob(semilla).getBytes())) % EC_.n;
    }
    h = d.toString(16);
    pr.setProperty('vapid_d', h);
    pr.deleteProperty('vapid_pub');
  }
  return BigInt('0x' + h);
}
function vapidPublica_() {
  const pr = PropertiesService.getScriptProperties();
  let k = pr.getProperty('vapid_pub');
  if (!k) {
    const P = ecMul_(vapidPrivada_(), [EC_.Gx, EC_.Gy]);
    k = b64u_([4].concat(intABytes_(P[0], 32), intABytes_(P[1], 32)));
    pr.setProperty('vapid_pub', k);
  }
  return k;
}

// --- Curva P-256 y firma ECDSA determinística (RFC 6979), con BigInt.
// (Apps Script no acepta números escritos como 0n, por eso se usan estas constantes.)
const B0_ = BigInt(0), B1_ = BigInt(1), B2_ = BigInt(2), B3_ = BigInt(3);
const EC_ = {
  p: BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
  n: BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
  Gx: BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
  Gy: BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')
};
function modp_(a, m) { const r = a % m; return r < B0_ ? r + m : r; }
function invp_(a, m) { // inverso con Euclides extendido
  let t = B0_, nt = B1_, r = m, nr = modp_(a, m);
  while (nr !== B0_) { const q = r / nr; [t, nt] = [nt, t - q * nt]; [r, nr] = [nr, r - q * nr]; }
  return modp_(t, m);
}
function ecAdd_(P, Q) {
  const p = EC_.p;
  if (!P) return Q; if (!Q) return P;
  let l;
  if (P[0] === Q[0]) {
    if (modp_(P[1] + Q[1], p) === B0_) return null;
    l = modp_((B3_ * P[0] * P[0] - B3_) * invp_(B2_ * P[1], p), p);
  } else {
    l = modp_((Q[1] - P[1]) * invp_(Q[0] - P[0], p), p);
  }
  const x = modp_(l * l - P[0] - Q[0], p);
  return [x, modp_(l * (P[0] - x) - P[1], p)];
}
function ecMul_(k, P) {
  let R = null, A = P;
  while (k > B0_) { if (k & B1_) R = ecAdd_(R, A); A = ecAdd_(A, A); k >>= B1_; }
  return R;
}
function firmarES256_(msg, d) {
  const n = EC_.n, h = sha256_(msg), z = modp_(bytesAInt_(h), n);
  const x = intABytes_(d, 32), hz = intABytes_(z, 32);
  let V = new Array(32).fill(1), K = new Array(32).fill(0);
  K = hmac_(K, V.concat([0], x, hz)); V = hmac_(K, V);
  K = hmac_(K, V.concat([1], x, hz)); V = hmac_(K, V);
  while (true) {
    V = hmac_(K, V);
    const k = bytesAInt_(V);
    if (k > B0_ && k < n) {
      const r = modp_(ecMul_(k, [EC_.Gx, EC_.Gy])[0], n);
      const s = modp_(invp_(k, n) * (z + r * d), n);
      if (r !== B0_ && s !== B0_) return intABytes_(r, 32).concat(intABytes_(s, 32));
    }
    K = hmac_(K, V.concat([0])); V = hmac_(K, V);
  }
}
function sha256_(b) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, b).map(x => x & 255); }
function hmac_(key, val) { return Utilities.computeHmacSha256Signature(val.map(sb_), key.map(sb_)).map(x => x & 255); }
function sb_(x) { x = x & 255; return x > 127 ? x - 256 : x; }
function bytesAInt_(b) { return BigInt('0x' + (b.map(x => ((x & 255) + 256).toString(16).slice(1)).join('') || '0')); }
function intABytes_(v, len) { let h = v.toString(16); h = h.padStart(len * 2, '0'); const out = []; for (let i = 0; i < len; i++) out.push(parseInt(h.substr(i * 2, 2), 16)); return out; }
function b64u_(b) { return Utilities.base64EncodeWebSafe(b.map(sb_)).replace(/=+$/, ''); }

// "vence hoy", "vence mañana", "vence en 3 días (lunes 15)"
function cuando_(fecha, hoy) {
  if (fecha === hoy) return 'vence hoy';
  if (fecha === sumarDias_(hoy, 1)) return 'vence mañana';
  for (let i = 2; i <= 31; i++) if (fecha === sumarDias_(hoy, i)) return 'vence en ' + i + ' días (' + fechaLarga_(fecha).split(' de ')[0] + ')';
  return 'vence el ' + fechaLarga_(fecha);
}
function mesesEntre_(a, b) { const x = a.split('-').map(Number), y = b.split('-').map(Number); return (y[0] - x[0]) * 12 + (y[1] - x[1]); }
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
