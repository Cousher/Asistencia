/**
 * Asistencia en puesto
 * Aplicación web de Google Apps Script vinculada a una Hoja de cálculo.
 *
 * Hojas que usa:
 *   Padrón        Legajo | Apellido y nombre | Área | Sub área | Tarea | Turno (TM/TT, opcional) | Reporta a
 *                 (se lee por el título de cada columna, así que el orden puede cambiarse)
 *   Supervisores  Nombre | PIN | Activo (SI/NO) | También ve a (opcional, nombres separados por coma)
 *   Asistencia    la completa la aplicación (no editar a mano mientras se usa)
 *   Resumen       totales del día por área y sub área (elegir fecha en B1 y turno en E1)
 *                 K1: correos para el reporte (separados por coma); N1: hora del envío automático o No
 *   Analistas     Nombre | Email | PIN | Activo: acceso al panel web de RR. HH. (link de la app + ?vista=rrhh)
 *   Listados      listados por período (detalle, por colaborador, ausentes, HHEE) para exportar y mandar por mail
 *
 * Primera vez: ejecutar la función configurar() desde el editor.
 */

const TZ = 'America/Argentina/Buenos_Aires';
const HHEE_MAX = 12;
const H_PADRON = 'Padrón';
const H_SUP = 'Supervisores';
const H_ASIS = 'Asistencia';
const H_RES = 'Resumen';
const H_LIS = 'Listados';
const H_ANA = 'Analistas';
const DIAS_SESION = 60;
const MAX_SESIONES_USR = 5;
const CACHE_PADRON_KEY = 'padron_v1';
const CACHE_PADRON_SEG = 60;
const COLS_ASIS = ['ID', 'Fecha', 'Turno', 'Legajo', 'Apellido y nombre', 'Área', 'Sub área',
  'Estado', 'HHEE (hs)', 'Observación', 'Supervisor', 'Hora registro', 'Última modificación', 'Tarea'];

/* ---------------- Página ---------------- */

function doGet(e) {
  const rrhh = e && e.parameter && e.parameter.vista === 'rrhh';
  return HtmlService.createHtmlOutputFromFile(rrhh ? 'Panel' : 'Index')
    .setTitle(rrhh ? 'Panel RR. HH.' : 'Asistencia en puesto')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/* ---------------- Preparar la hoja ---------------- */

function configurar() {
  const ss = SpreadsheetApp.getActive();
  try { if (ss.getSpreadsheetTimeZone() !== TZ) ss.setSpreadsheetTimeZone(TZ); } catch (e) { }
  const s = hoja_(ss, H_SUP, ['Nombre', 'PIN', 'Activo', 'También ve a']);
  s.getRange('B:B').setNumberFormat('@');
  if (s.getLastRow() < 2) s.getRange(2, 1, 1, 3).setValues([['Supervisor de ejemplo', '1234', 'NO']]);
  if (!s.getRange('D1').getValue()) s.getRange('D1').setValue('También ve a').setFontWeight('bold');

  const p = hoja_(ss, H_PADRON, ['Legajo', 'Apellido y nombre', 'Área', 'Sub área', 'Tarea', 'Turno', 'Reporta a']);
  let c = columnasPadron_(p);
  [['tar', 'Tarea'], ['tur', 'Turno'], ['rep', 'Reporta a']].forEach(([k, titulo]) => {
    if (c[k] < 0) {
      p.getRange(1, p.getLastColumn() + 1).setValue(titulo).setFontWeight('bold');
      c = columnasPadron_(p);
    }
  });
  p.getRange(2, c.rep + 1, Math.max(p.getMaxRows() - 1, 1), 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(s.getRange('A2:A'), true).setAllowInvalid(true)
    .setHelpText('Elegí el supervisor tal como figura en la pestaña Supervisores.').build());

  const a = hoja_(ss, H_ASIS, COLS_ASIS);
  if (!a.getRange('N1').getValue()) a.getRange('N1').setValue('Tarea').setFontWeight('bold');
  a.getRange('A:A').setNumberFormat('@');
  a.getRange('B:B').setNumberFormat('dd/mm/yyyy');
  a.getRange('I:I').setNumberFormat('0.0');
  a.getRange('L:L').setNumberFormat('@');
  a.getRange('M:M').setNumberFormat('dd/mm/yyyy hh:mm');
  a.hideColumns(1);

  hojaResumen_(ss);
  const activadores = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  if (activadores.indexOf('actualizarResumenAutomatico') < 0) {
    ScriptApp.newTrigger('actualizarResumenAutomatico').timeBased().everyMinutes(10).create();
  }
  if (activadores.indexOf('envioAutomatico') < 0) {
    ScriptApp.newTrigger('envioAutomatico').timeBased().everyHours(1).create();
  }
  prepararEnvio_(hojaResumen_(ss));
  prepararListados_(ss);
  const an = hoja_(ss, H_ANA, ['Nombre', 'Email', 'PIN', 'Activo']);
  an.getRange('C:C').setNumberFormat('@');
  if (an.getLastRow() < 2) an.getRange(2, 1, 1, 4).setValues([['Analista de ejemplo', 'analista@ejemplo.com', '5678', 'NO']]);
  invalidarCachePadron_();
  actualizarResumenConLock_();
  ss.toast('Hojas listas. El resumen se actualiza solo cada 10 minutos.', 'Asistencia', 6);
}

function hoja_(ss, nombre, cab) {
  let h = ss.getSheetByName(nombre);
  if (!h) h = ss.insertSheet(nombre);
  if (h.getLastRow() === 0) {
    h.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}

/* ---------------- Supervisores y PIN ---------------- */

function supervisores_() {
  const h = SpreadsheetApp.getActive().getSheetByName(H_SUP);
  if (!h || h.getLastRow() < 2) return [];
  return h.getRange(2, 1, h.getLastRow() - 1, 4).getDisplayValues()
    .filter(r => r[0].trim() && !/^no$/i.test(r[2].trim()))
    .map(r => ({ nombre: r[0].trim(), pin: r[1].trim(), tambien: r[3].trim() }));
}

// Todos los nombres de la pestaña Supervisores, activos o no: { clave normalizada: { nombre, activo } }
function nombresSupervisores_() {
  const h = SpreadsheetApp.getActive().getSheetByName(H_SUP);
  const m = new Map();
  if (!h || h.getLastRow() < 2) return m;
  h.getRange(2, 1, h.getLastRow() - 1, 3).getDisplayValues().forEach(r => {
    const n = r[0].trim();
    if (n && !m.has(normTxt_(n))) m.set(normTxt_(n), { nombre: n, activo: !/^no$/i.test(r[2].trim()) });
  });
  return m;
}

function listarSupervisores() {
  return supervisores_().map(s => s.nombre).sort((a, b) => a.localeCompare(b, 'es'));
}

// Acepta la sesión (token) o, para celulares con la versión anterior, nombre y PIN.
// Devuelve el supervisor: { nombre, pin, tambien }.
function validar_(cred) {
  if (cred && cred.token) {
    const raw = PropertiesService.getScriptProperties().getProperty('ses_' + cred.token);
    if (!raw) throw new Error('SESION: Tu sesión venció. Ingresá de nuevo con tu PIN.');
    const ses = JSON.parse(raw);
    if (ses.r === 'rrhh') throw new Error('SESION: Ingresá con tu usuario de supervisor.');
    const s = supervisores_().find(x => x.nombre === ses.n);
    if (!s) throw new Error('SESION: Ese supervisor no está habilitado.');
    if (hash_([s.nombre, s.pin]) !== ses.h) throw new Error('SESION: Tu PIN cambió. Ingresá de nuevo.');
    if (Date.now() - ses.c > DIAS_SESION * 864e5) throw new Error('SESION: Tu sesión venció. Ingresá de nuevo con tu PIN.');
    return s;
  }
  return validarPin_(cred);
}

function validarPin_(cred) {
  if (!cred || !cred.nombre) throw new Error('SESION: Ingresá con tu nombre y PIN.');
  const cache = CacheService.getScriptCache();
  const k = 'fallos_' + Utilities.base64EncodeWebSafe(String(cred.nombre)).slice(0, 200);
  const fallos = Number(cache.get(k) || 0);
  if (fallos >= 5) throw new Error('SESION: Demasiados intentos con PIN incorrecto. Esperá 10 minutos.');
  const s = supervisores_().find(x => x.nombre === cred.nombre);
  if (!s || !s.pin || s.pin !== String(cred.pin || '').trim()) {
    cache.put(k, String(fallos + 1), 600);
    throw new Error(s ? 'SESION: PIN incorrecto.' : 'SESION: Ese supervisor no está habilitado.');
  }
  cache.remove(k);
  return s;
}

// Con el PIN correcto entrega un token de sesión: el celular guarda el token, nunca el PIN.
// Si RR. HH. cambia el PIN o desactiva al supervisor, la sesión deja de valer.
function ingresar(cred) {
  const s = validarPin_(cred);
  const props = PropertiesService.getScriptProperties();
  limpiarSesiones_(props, 'sup', s.nombre);
  const token = Utilities.getUuid();
  props.setProperty('ses_' + token, JSON.stringify({ n: s.nombre, h: hash_([s.nombre, s.pin]), c: Date.now() }));
  return { nombre: s.nombre, token: token };
}

function salir(cred) {
  if (cred && cred.token) PropertiesService.getScriptProperties().deleteProperty('ses_' + cred.token);
  return true;
}

function limpiarSesiones_(props, rol, usuario) {
  const todas = props.getProperties();
  const propias = [];
  Object.keys(todas).forEach(k => {
    if (k.indexOf('ses_') !== 0) return;
    try {
      const ses = JSON.parse(todas[k]);
      if (Date.now() - ses.c > DIAS_SESION * 864e5) { props.deleteProperty(k); return; }
      const rSes = ses.r === 'rrhh' ? 'rrhh' : 'sup';
      if (usuario && rSes === rol && ses.n === usuario) propias.push({ k: k, c: ses.c || 0 });
    } catch (e) {
      props.deleteProperty(k);
    }
  });
  if (propias.length >= MAX_SESIONES_USR) {
    propias.sort((a, b) => a.c - b.c);
    propias.slice(0, propias.length - MAX_SESIONES_USR + 1).forEach(x => props.deleteProperty(x.k));
  }
}

/* ---------------- Padrón ---------------- */

function invalidarCachePadron_() {
  try { CacheService.getScriptCache().remove(CACHE_PADRON_KEY); } catch (e) { }
}

// Devuelve [legajo, nombre, área, sub área, turno, reporta a, tarea] leyendo cada dato por el título de su columna
function padron_() {
  const cache = CacheService.getScriptCache();
  try {
    const cached = cache.get(CACHE_PADRON_KEY);
    if (cached) {
      const parsed = JSON.parse(cached);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (e) { }

  const h = SpreadsheetApp.getActive().getSheetByName(H_PADRON);
  if (!h || h.getLastRow() < 2) return [];
  const c = columnasPadron_(h);
  if (c.leg < 0) return [];
  const g = (r, i) => (i >= 0 ? String(r[i] || '').trim() : '');
  const pad = h.getRange(2, 1, h.getLastRow() - 1, h.getLastColumn()).getDisplayValues()
    .map(r => [g(r, c.leg).replace(/[.\s]/g, ''), g(r, c.nom), g(r, c.area), g(r, c.sub),
      turno_(g(r, c.tur)), g(r, c.rep), g(r, c.tar)])
    .filter(r => r[0]);
  try {
    const raw = JSON.stringify(pad);
    if (raw.length < 95000) cache.put(CACHE_PADRON_KEY, raw, CACHE_PADRON_SEG);
  } catch (e) { }
  return pad;
}

function columnasPadron_(h) {
  const n = Math.max(h.getLastColumn(), 1);
  const cab = h.getRange(1, 1, 1, n).getDisplayValues()[0].map(normTxt_);
  const f = re => cab.findIndex(x => re.test(x));
  return {
    leg: f(/^(legajo|leg\b|nro)/), nom: f(/nombre|apellido/), area: f(/^area/), sub: f(/^sub ?area/),
    tar: f(/^(tarea|puesto)/), tur: f(/^turno/), rep: f(/^reporta/)
  };
}

function normTxt_(x) {
  return String(x || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
}

function turno_(t) {
  t = String(t).trim().toUpperCase();
  if (/^(TM|M|MAÑANA|MANANA)$/.test(t)) return 'TM';
  if (/^(TT|T|TARDE)$/.test(t)) return 'TT';
  return '';
}

function hash_(o) {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(o), Utilities.Charset.UTF_8));
}

/* ---------------- Lectura del día ---------------- */

function datosDelDia(cred, fecha, hashPadron) {
  const sup = validar_(cred);
  const yo = sup.nombre;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error('Fecha no válida.');
  const pad = padron_();
  const hp = hash_(pad);
  const tambien = sup.tambien ? sup.tambien.split(/[,;]/).map(x => x.trim()).filter(Boolean) : [];
  return {
    yo: yo,
    cubre: [yo].concat(tambien),
    hoy: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    hashPadron: hp,
    padron: hp === hashPadron ? null : pad,
    registros: registrosDe_(fecha)
  };
}

function registrosDe_(fecha) {
  const h = SpreadsheetApp.getActive().getSheetByName(H_ASIS);
  if (!h || h.getLastRow() < 2) return [];
  const hallados = h.getRange(2, 1, h.getLastRow() - 1, 1)
    .createTextFinder(fecha + '|').matchCase(true).findAll();
  if (!hallados.length) return [];
  // Agrupa las filas en tramos cercanos, para no leer miles de filas de otros días
  const filas = hallados.map(r => r.getRow()).sort((a, b) => a - b);
  const tramos = [];
  filas.forEach(f => {
    const u = tramos[tramos.length - 1];
    if (u && f - u[1] <= 20) u[1] = f; else tramos.push([f, f]);
  });
  let vals = [];
  tramos.forEach(t => { vals = vals.concat(h.getRange(t[0], 1, t[1] - t[0] + 1, COLS_ASIS.length).getDisplayValues()); });
  return vals.filter(r => r[0].indexOf(fecha + '|') === 0).map(r => {
    const id = r[0].split('|');
    return {
      leg: id[2], turno: id[1], sup: r[10],
      e: r[7] === 'Ausente' ? 'A' : 'P',
      h: Number(String(r[8]).replace(',', '.')) || 0,
      o: r[9], t: r[11], n: r[4] === '(fuera del padrón)' ? '' : r[4],
      nom: r[4], area: r[5], sub: r[6]
    };
  });
}

/* ---------------- Guardado ---------------- */

function guardarLote(cred, ops) {
  const yo = validar_(cred).nombre;
  if (!Array.isArray(ops) || !ops.length) return { ok: [] };

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const h = SpreadsheetApp.getActive().getSheetByName(H_ASIS);
    if (!h) throw new Error('Falta la hoja Asistencia. Ejecutá configurar().');
    const pmap = new Map(padron_().map(p => [p[0], p]));
    const supId = yo.replace(/\|/g, '/');
    const idAFila = new Map();
    const lastRow = h.getLastRow();
    if (lastRow >= 2) {
      const ids = h.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < ids.length; i++) {
        if (ids[i][0]) idAFila.set(ids[i][0], i + 2);
      }
    }

    const ok = [];
    const nuevas = [];
    const actualizaciones = new Map();
    const borrados = new Set();
    const ahora = new Date();

    ops.slice(0, 50).forEach(op => {
      const valida = op && /^\d{4}-\d{2}-\d{2}$/.test(op.fecha) && /^(TM|TT)$/.test(op.turno) &&
        /^[A-Za-z0-9-]{1,20}$/.test(String(op.leg));
      if (!valida) { if (op && op.qid) ok.push(op.qid); return; }

      const id = [op.fecha, op.turno, op.leg, supId].join('|');
      const enLote = nuevas.findIndex(x => x[0] === id);
      const fila = enLote >= 0 ? 0 : (idAFila.get(id) || 0);

      if (op.borrar) {
        if (enLote >= 0) nuevas.splice(enLote, 1);
        else if (fila) { actualizaciones.delete(fila); borrados.add(fila); }
        ok.push(op.qid);
        return;
      }

      const p = pmap.get(String(op.leg));
      const f = op.fecha.split('-').map(Number);
      const hhee = op.e === 'P' ? Math.max(0, Math.min(HHEE_MAX, Number(op.h) || 0)) : 0;
      const valores = [
        id,
        new Date(Date.UTC(f[0], f[1] - 1, f[2], 15)),
        op.turno,
        /^\d+$/.test(op.leg) ? Number(op.leg) : op.leg,
        p ? celdaSegura_(p[1]) : (textoSeguro_(op.n, 80) || '(fuera del padrón)'),
        p ? celdaSegura_(p[2]) : '',
        p ? celdaSegura_(p[3]) : '',
        op.e === 'A' ? 'Ausente' : 'Presente',
        hhee || '',
        textoSeguro_(op.o, 300),
        celdaSegura_(yo),
        horaRegistro_(op.t),
        ahora,
        p ? celdaSegura_(p[6]) : ''
      ];

      if (enLote >= 0) nuevas[enLote] = valores;
      else if (fila) { borrados.delete(fila); actualizaciones.set(fila, valores); }
      else nuevas.push(valores);
      ok.push(op.qid);
    });

    actualizaciones.forEach((valores, fila) => {
      h.getRange(fila, 1, 1, valores.length).setValues([valores]);
    });
    if (nuevas.length) h.getRange(h.getLastRow() + 1, 1, nuevas.length, COLS_ASIS.length).setValues(nuevas);
    Array.from(borrados).sort((a, b) => b - a).forEach(fila => h.deleteRow(fila));
    return { ok: ok };
  } finally {
    lock.releaseLock();
  }
}

function horaRegistro_(t) {
  if (!t) return '';
  const d = new Date(t);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, TZ, 'HH:mm');
}

function celdaSegura_(v) {
  return typeof v === 'string' && /^[\s\t\r\n]*[=+\-@]/.test(v) ? "'" + v : v;
}

// Un texto que empieza con = + - @ (aun con espacios o tabulaciones previas) se guarda como texto, no como fórmula
function textoSeguro_(s, max) {
  const txt = String(s || '').trim().slice(0, max);
  return /^[\s\t\r\n]*[=+\-@]/.test(txt) ? "'" + txt : txt;
}

/* ---------------- Resumen diario ---------------- */

const FUERA = '(fuera del padrón)';
const SIN_SUP = 'Sin supervisor asignado';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Asistencia')
    .addItem('Ver resumen de hoy', 'resumenDeHoy')
    .addItem('Actualizar resumen', 'menuActualizarResumen')
    .addSeparator()
    .addItem('Enviar reporte por mail', 'enviarReportePorMail')
    .addSeparator()
    .addItem('Generar listado', 'generarListado')
    .addItem('Enviar listado por mail', 'enviarListadoPorMail')
    .addToUi();
}

function onEdit(e) {
  if (!e || !e.range) return;
  const nombreHoja = e.range.getSheet().getName();
  if (nombreHoja === H_PADRON) {
    invalidarCachePadron_();
    return;
  }
  if (nombreHoja !== H_RES) return;
  const r1 = e.range.getRow(), r2 = e.range.getLastRow();
  const c1 = e.range.getColumn(), c2 = e.range.getLastColumn();
  if (r1 <= 1 && r2 >= 1 && ((c1 <= 2 && c2 >= 2) || (c1 <= 5 && c2 >= 5))) {
    actualizarResumenConLock_();
  }
}

function actualizarResumenAutomatico() {
  const hora = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  if (hora < 4) return; // de madrugada no hace falta
  actualizarResumenConLock_();
}

function menuActualizarResumen() {
  SpreadsheetApp.getUi();
  actualizarResumenConLock_();
}

function resumenDeHoy() {
  SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  const h = hojaResumen_(ss);
  actualizarResumenConLock_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
  ss.setActiveSheet(h);
}

function fechaComoCelda_(iso) {
  const f = iso.split('-').map(Number);
  return new Date(Date.UTC(f[0], f[1] - 1, f[2], 15));
}

function hojaResumen_(ss) {
  let h = ss.getSheetByName(H_RES);
  if (h) return h;
  h = ss.insertSheet(H_RES, 0);
  h.getRange('A1').setValue('Fecha');
  h.getRange('B1').setValue(fechaComoCelda_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')))
    .setNumberFormat('dd/mm/yyyy')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
  h.getRange('D1').setValue('Turno');
  h.getRange('E1').setValue('Ambos')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Ambos', 'TM', 'TT'], true).setAllowInvalid(false).build());
  h.getRange('G1').setValue('Actualizado');
  h.getRange('A1:H1').setFontWeight('bold');
  h.getRange('B1').setBackground('#FCEDD2');
  h.getRange('E1').setBackground('#FCEDD2');
  h.setFrozenRows(1);
  [110, 230, 150, 150, 90, 230, 160, 120].forEach((w, i) => h.setColumnWidth(i + 1, w));
  return h;
}

// Evita que el activador, un cambio de fecha y el envío por mail escriban el Resumen al mismo tiempo
function actualizarResumenConLock_(fechaForzada, turnoForzado) {
  let lock = null;
  try { lock = LockService.getDocumentLock(); } catch (e) { lock = null; }
  if (lock && !lock.tryLock(20000)) return null;
  try { return actualizarResumen_(fechaForzada, turnoForzado); } finally { if (lock) lock.releaseLock(); }
}

function actualizarResumen_(fechaForzada, turnoForzado) {
  const ss = SpreadsheetApp.getActive();
  const h = hojaResumen_(ss);

  let fecha;
  if (fechaForzada && /^\d{4}-\d{2}-\d{2}$/.test(fechaForzada)) {
    fecha = fechaForzada;
    h.getRange('B1').setValue(fechaComoCelda_(fecha));
  } else {
    let fv = h.getRange('B1').getValue();
    if (!(fv instanceof Date)) {
      fv = fechaComoCelda_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
      h.getRange('B1').setValue(fv);
    }
    fecha = Utilities.formatDate(fv, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }

  let turno;
  if (turnoForzado) {
    turno = /^(TM|TT)$/.test(turnoForzado) ? turnoForzado : 'Ambos';
    h.getRange('E1').setValue(turno);
  } else {
    const tSel = String(h.getRange('E1').getValue());
    turno = /^(TM|TT)$/.test(tSel) ? tSel : 'Ambos';
  }

  const d = calcularResumen_(fecha, turno);
  const t = d.t, totHs = d.totHs, titFecha = d.titFecha, filasArea = d.filasArea, negritas = d.negritas,
    filasSup = d.filasSup, ausentes = d.ausentes, hhee = d.hhee, filasSin = d.filasSin, dobles = d.dobles, avisos = d.avisos;

  // Escribir
  h.getRange(2, 1, Math.max(h.getMaxRows() - 1, 1), h.getMaxColumns()).clear();
  let r = 3;
  r = bloque_(h, r, 'Totales del ' + titFecha,
    ['Dotación', 'Presentes', 'Ausentes', 'Sin registrar', '% presentismo', '% ausentismo', 'HHEE (hs)', 'Dobles registros'],
    [[t.d, t.p, t.a, t.s, t.d ? t.p / t.d : '', t.d ? t.a / t.d : '', totHs, dobles.length]],
    { pct: [5, 6], dec: [7] });
  if (avisos.length) {
    const r0 = r;
    r = bloque_(h, r, '⚠ Revisar Reporta a en el Padrón (' + avisos.length + ')',
      ['Reporta a', 'Problema', 'Personas', 'Legajos'], avisos, {});
    h.getRange(r0, 1).setFontColor('#B42318');
  }
  r = bloque_(h, r, 'Por área y sub área',
    ['Área', 'Sub área', 'Dotación', 'Presentes', 'Ausentes', 'Sin registrar', '% presentismo', 'HHEE (hs)'],
    filasArea, { pct: [7], dec: [8], negritas: negritas });
  r = bloque_(h, r, 'Por supervisor (presentes y ausentes según quién registró; sin registrar según Reporta a)',
    ['Supervisor', 'Dotación', 'Presentes', 'Ausentes', 'Sin registrar', '% presentismo', 'HHEE (hs)'],
    filasSup, { pct: [6], dec: [7] });
  r = bloque_(h, r, 'Ausentes (' + ausentes.length + ')',
    ['Legajo', 'Apellido y nombre', 'Área', 'Sub área', 'Turno', 'Observación', 'Supervisor', 'Tarea'], ausentes, {});
  r = bloque_(h, r, 'Horas extra (' + String(Math.round(totHs * 10) / 10).replace('.', ',') + ' hs)',
    ['Legajo', 'Apellido y nombre', 'Área', 'Sub área', 'Turno', 'Observación', 'Supervisor', 'HHEE (hs)'], hhee, { dec: [8] });
  r = bloque_(h, r, 'Sin registrar (' + filasSin.length + ')',
    ['Legajo', 'Apellido y nombre', 'Área', 'Sub área', 'Turno en padrón', 'Reporta a', 'Tarea'], filasSin, {});
  if (dobles.length) {
    r = bloque_(h, r, 'Dobles registros o contradictorios (' + dobles.length + ')',
      ['Legajo', 'Apellido y nombre', 'Área', 'Sub área', 'Turno', 'Estados', 'Supervisores'], dobles, {});
  }
  h.getRange('H1').setValue(new Date()).setNumberFormat('dd/mm/yyyy hh:mm');
  return d;
}

// Cálculo del resumen de un día (fecha yyyy-MM-dd, turno TM/TT/Ambos). Lo usan la hoja Resumen, el mail y el panel.
function calcularResumen_(fecha, turno) {
  const pad = padron_();
  const pmap = new Map(pad.map(p => [p[0], p]));
  const sups = nombresSupervisores_();
  // Nombre tal como figura en Supervisores, para que "Ralle" del padrón y "RALLE" del registro sean la misma fila
  const canon = n => { const x = sups.get(normTxt_(n)); return x ? x.nombre : String(n || '').trim(); };
  const regs = registrosDe_(fecha).filter(r => turno === 'Ambos' || r.turno === turno);

  // Un colaborador cuenta una sola vez aunque lo hayan registrado dos supervisores
  const porLeg = new Map();
  regs.forEach(r => { if (!porLeg.has(r.leg)) porLeg.set(r.leg, []); porLeg.get(r.leg).push(r); });

  const unidades = [], ausentes = [], hhee = [], dobles = [];
  porLeg.forEach((lista, leg) => {
    const p = pmap.get(leg);
    const nom = p ? p[1] : (lista[0].nom || FUERA);
    const area = p ? (p[2] || 'Sin área') : FUERA;
    const sub = p ? p[3] : '';
    const tarea = p ? p[6] : '';
    const presente = lista.some(r => r.e === 'P');
    const porTurno = {};
    lista.forEach(r => { porTurno[r.turno] = Math.max(porTurno[r.turno] || 0, r.e === 'P' ? (r.h || 0) : 0); });
    const turnos = Object.keys(porTurno).sort();
    const hs = turnos.reduce((s, k) => s + porTurno[k], 0);
    // Supervisor que tomó la asistencia; si fueron dos, el que lo marcó presente (o el primero)
    const quien = (presente ? lista.find(r => r.e === 'P') : lista[0]).sup;
    const rep = quien ? canon(quien) : (p && p[5] ? canon(p[5]) : SIN_SUP);
    unidades.push({ area: area, sub: sub, rep: rep, e: presente ? 'P' : 'A', h: presente ? hs : 0 });
    if (!presente) ausentes.push([num_(leg), nom, area, sub, turnos.join(' y '), unir_(lista.map(r => r.o)), unir_(lista.map(r => r.sup)), tarea]);
    // Deduplica HHEE por colaborador y turno para que la tabla coincida con el total de horas extra
    turnos.forEach(t => {
      if (porTurno[t] > 0) {
        const conH = lista.filter(r => r.turno === t && r.e === 'P' && r.h > 0);
        hhee.push([num_(leg), nom, area, sub, t, unir_(conH.map(r => r.o)), unir_(conH.map(r => r.sup)), porTurno[t]]);
      }
      const del = lista.filter(r => r.turno === t);
      if (del.length > 1) {
        dobles.push([num_(leg), nom, area, sub, t,
          del.map(r => r.e === 'P' ? 'Presente' : 'Ausente').join(' / '), del.map(r => r.sup).join(' / ')]);
      }
    });
    // Presente en un turno y ausente en el otro: cuenta como presente, pero se avisa
    const estados = new Set(lista.map(r => r.e));
    if (turnos.length > 1 && estados.size > 1) {
      dobles.push([num_(leg), nom, area, sub, turnos.join(' y '),
        lista.map(r => r.turno + ': ' + (r.e === 'P' ? 'Presente' : 'Ausente')).join(' / '), unir_(lista.map(r => r.sup))]);
    }
  });

  const sinReg = pad.filter(p => !porLeg.has(p[0]) && (turno === 'Ambos' || !p[4] || p[4] === turno));
  sinReg.forEach(p => unidades.push({ area: p[2] || 'Sin área', sub: p[3], rep: p[5] ? canon(p[5]) : SIN_SUP, e: 'S', h: 0 }));

  // Por supervisor: presentes, ausentes y HHEE según quién los registró;
  // los sin registrar, según la columna Reporta a del padrón
  const porSup = new Map();
  unidades.forEach(u => { if (!porSup.has(u.rep)) porSup.set(u.rep, []); porSup.get(u.rep).push(u); });
  const filasSup = ordenar_(Array.from(porSup.keys())).map(k => [k].concat(filaConteo_(cuenta_(porSup.get(k)))));

  // Por área y sub área
  const porArea = new Map();
  unidades.forEach(u => {
    if (!porArea.has(u.area)) porArea.set(u.area, new Map());
    const m = porArea.get(u.area);
    if (!m.has(u.sub || '')) m.set(u.sub || '', []);
    m.get(u.sub || '').push(u);
  });
  const filasArea = [], negritas = [];
  ordenar_(Array.from(porArea.keys())).forEach(a => {
    const subs = porArea.get(a);
    const todas = [].concat.apply([], Array.from(subs.values()));
    negritas.push(filasArea.length);
    filasArea.push([a, 'Total área'].concat(filaConteo_(cuenta_(todas))));
    const claves = ordenar_(Array.from(subs.keys()));
    if (!(claves.length === 1 && claves[0] === '')) {
      claves.forEach(s => filasArea.push(['', s || 'Sin sub área'].concat(filaConteo_(cuenta_(subs.get(s))))));
    }
  });

  const porAreaNombre = (x, y) => cmpArea_(x[2], y[2]) || String(x[1]).localeCompare(String(y[1]), 'es');
  ausentes.sort(porAreaNombre); hhee.sort(porAreaNombre); dobles.sort(porAreaNombre);
  const filasSin = sinReg.map(p => [num_(p[0]), p[1], p[2] || 'Sin área', p[3], p[4], p[5], p[6]]).sort(porAreaNombre);

  // Avisos: nombres de Reporta a que no están en Supervisores o que están desactivados
  const malos = new Map();
  pad.forEach(p => {
    if (!p[5]) return;
    const x = sups.get(normTxt_(p[5]));
    if (x && x.activo) return;
    const k = normTxt_(p[5]);
    if (!malos.has(k)) malos.set(k, { nombre: p[5], motivo: x ? 'Está en Supervisores con Activo = NO' : 'No está en la pestaña Supervisores', legs: [] });
    malos.get(k).legs.push(p[0] + ' ' + p[1]);
  });
  const avisos = Array.from(malos.values())
    .sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'))
    .map(m => [m.nombre, m.motivo, m.legs.length, m.legs.join(' / ')]);

  const t = cuenta_(unidades);
  const totHs = hhee.length ? unidades.reduce((s, u) => s + u.h, 0) : 0;
  const titFecha = fechaTxt_(fecha) + (turno === 'Ambos' ? ', ambos turnos' : ', turno ' + turno);

  return { titFecha: titFecha, t: t, totHs: totHs, dobles: dobles, filasArea: filasArea, negritas: negritas,
    filasSup: filasSup, ausentes: ausentes, hhee: hhee, filasSin: filasSin, avisos: avisos };
}

function cuenta_(us) {
  const c = { d: us.length, p: 0, a: 0, s: 0, h: 0 };
  us.forEach(u => { if (u.e === 'P') { c.p++; c.h += u.h; } else if (u.e === 'A') c.a++; else c.s++; });
  return c;
}
function filaConteo_(c) { return [c.d, c.p, c.a, c.s, c.d ? c.p / c.d : '', c.h]; }
function num_(leg) { return /^\d+$/.test(leg) ? Number(leg) : leg; }
function unir_(xs) { return Array.from(new Set(xs.map(x => String(x || '').trim()).filter(Boolean))).join(' / '); }
function cmpArea_(a, b) {
  const peso = x => x === FUERA ? 2 : (x === 'Sin área' || x === SIN_SUP ? 1 : 0);
  return peso(a) - peso(b) || String(a).localeCompare(String(b), 'es');
}
function ordenar_(xs) { return xs.slice().sort(cmpArea_); }

function bloque_(h, r, titulo, cab, filas, o) {
  h.getRange(r, 1).setValue(titulo).setFontWeight('bold').setFontSize(12);
  r++;
  h.getRange(r, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#2F4858').setFontColor('#FFFFFF');
  r++;
  if (!filas.length) {
    h.getRange(r, 1).setValue('Sin casos.').setFontColor('#5A6873');
    return r + 2;
  }
  const datos = filas.map(f => { const x = f.slice(0, cab.length).map(celdaSegura_); while (x.length < cab.length) x.push(''); return x; });
  h.getRange(r, 1, datos.length, cab.length).setValues(datos);
  (o.pct || []).forEach(c => h.getRange(r, c, datos.length, 1).setNumberFormat('0.0%'));
  (o.dec || []).forEach(c => h.getRange(r, c, datos.length, 1).setNumberFormat('0.0'));
  (o.negritas || []).forEach(i => h.getRange(r + i, 1, 1, cab.length).setFontWeight('bold').setBackground('#EDF1F2'));
  return r + datos.length + 2;
}

/* ---------------- Reporte por mail ---------------- */

const HORAS_ENVIO = ['No'].concat(Array.from({ length: 19 }, (_, i) => String(i + 5).padStart(2, '0') + ' hs'));

// Celdas de configuración en la fila 1 de Resumen (actualizarResumen nunca las borra)
function prepararEnvio_(h) {
  if (!h.getRange('J1').getValue()) h.getRange('J1').setValue('Enviar reporte a').setFontWeight('bold');
  if (!h.getRange('M1').getValue()) h.getRange('M1').setValue('Envío automático').setFontWeight('bold');
  h.getRange('K1').setBackground('#FCEDD2').setNote('Uno o más correos, separados por coma.');
  const n1 = h.getRange('N1');
  if (!n1.getValue()) n1.setValue('No');
  n1.setBackground('#FCEDD2').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(HORAS_ENVIO, true).setAllowInvalid(false).build())
    .setNote('Hora a la que sale el reporte del día, todos los días. Llega dentro de esa hora (por ejemplo, entre 15:00 y 15:59).');
  h.setColumnWidth(10, 130); h.setColumnWidth(11, 280); h.setColumnWidth(13, 130); h.setColumnWidth(14, 90);
}

function destinatarios_(h) {
  return String(h.getRange('K1').getValue()).split(/[,;\s]+/).map(x => x.trim())
    .filter(x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
}

function verificarCuotaMail_(cantDest) {
  const disp = MailApp.getRemainingDailyQuota();
  if (disp < Math.max(1, cantDest || 1)) {
    throw new Error('Se alcanzó el límite diario de correos de Google (' + disp + ' disponibles). Probá mañana.');
  }
}

// Desde el menú
function enviarReportePorMail() {
  const ui = SpreadsheetApp.getUi();
  const h = hojaResumen_(SpreadsheetApp.getActive());
  prepararEnvio_(h);
  if (!destinatarios_(h).length) {
    ui.alert('Escribí al menos un correo en la celda K1 de la hoja Resumen.');
    return;
  }
  try {
    const n = enviarReporte_();
    SpreadsheetApp.getActive().toast('Reporte enviado a ' + n + ' destinatario(s).', 'Asistencia', 6);
  } catch (err) {
    ui.alert('No se pudo enviar el reporte: ' + err.message);
  }
}

// Activador de cada hora: envía una sola vez por día, en la hora elegida en N1 (siempre día de hoy y ambos turnos)
function envioAutomatico() {
  const h = SpreadsheetApp.getActive().getSheetByName(H_RES);
  if (!h) return;
  const m = String(h.getRange('N1').getValue()).match(/^(\d{1,2})/);
  if (!m) return;
  const ahora = new Date();
  if (Number(Utilities.formatDate(ahora, TZ, 'H')) !== Number(m[1])) return;
  const hoy = Utilities.formatDate(ahora, TZ, 'yyyy-MM-dd');
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ultimoEnvio') === hoy) return;
  if (!destinatarios_(h).length) return;
  enviarReporte_({ fecha: hoy, turno: 'Ambos' });
  props.setProperty('ultimoEnvio', hoy);
}

function enviarReporte_(opts) {
  const ss = SpreadsheetApp.getActive();
  const h = hojaResumen_(ss);
  const dest = destinatarios_(h);
  if (!dest.length) throw new Error('Escribí al menos un correo en la celda K1 de la hoja Resumen.');
  verificarCuotaMail_(dest.length);
  const d = actualizarResumenConLock_(opts && opts.fecha, opts && opts.turno);
  if (!d) throw new Error('El resumen se está actualizando. Probá de nuevo en un minuto.');
  const t = d.t;
  const pct = x => (x === '' || x == null) ? '' : String(Math.round(x * 1000) / 10).replace('.', ',') + ' %';
  const hs = x => String(Math.round((Number(x) || 0) * 10) / 10).replace('.', ',');

  const caja = (n, txt, color) => '<td style="padding:10px 14px;border:1px solid #D2DADE;text-align:left">' +
    '<div style="font-size:24px;font-weight:bold;color:' + color + '">' + n + '</div>' +
    '<div style="font-size:12px;color:#5A6873">' + txt + '</div></td>';

  let html = '<div style="font-family:Arial,Helvetica,sans-serif;color:#14202A;max-width:760px">' +
    '<h2 style="margin:0 0 4px;color:#2F4858">Asistencia en puesto</h2>' +
    '<p style="margin:0 0 16px;color:#5A6873">' + escHtml_(d.titFecha) + '</p>' +
    '<table style="border-collapse:collapse;margin-bottom:8px"><tr>' +
    caja(t.p, 'Presentes', '#14724A') + caja(t.a, 'Ausentes', '#B42318') +
    caja(t.s, 'Sin registrar', '#14202A') + caja(hs(d.totHs), 'HHEE (hs)', '#8F5400') +
    '</tr></table>' +
    '<p style="margin:0 0 20px;font-size:13px;color:#5A6873">Dotación ' + t.d + '. Presentismo ' + pct(t.d ? t.p / t.d : '') +
    ', ausentismo ' + pct(t.d ? t.a / t.d : '') + (d.dobles.length ? '. Dobles registros: ' + d.dobles.length : '') + '.</p>';

  if (d.avisos.length) {
    html += '<p style="margin:0 0 8px;padding:10px 12px;background:#FDECEA;border-left:4px solid #B42318;font-size:13px">' +
      '<b>Revisar Reporta a en el Padrón.</b> Hay nombres que no coinciden con un supervisor activo.</p>';
    html += tablaHtml_('Reporta a para revisar (' + d.avisos.length + ')', ['Reporta a', 'Problema', 'Personas', 'Legajos'], d.avisos);
  }
  html += tablaHtml_('Por área y sub área',
    ['Área', 'Sub área', 'Dotación', 'Presentes', 'Ausentes', 'Sin registrar', '% presentismo', 'HHEE'],
    d.filasArea.map(f => [f[0], f[1], f[2], f[3], f[4], f[5], pct(f[6]), hs(f[7])]), d.negritas);
  html += tablaHtml_('Por supervisor (presentes y ausentes según quién registró; sin registrar según Reporta a)',
    ['Supervisor', 'Dotación', 'Presentes', 'Ausentes', 'Sin registrar', '% presentismo', 'HHEE'],
    d.filasSup.map(f => [f[0], f[1], f[2], f[3], f[4], pct(f[5]), hs(f[6])]));
  html += tablaHtml_('Ausentes (' + d.ausentes.length + ')',
    ['Legajo', 'Apellido y nombre', 'Área', 'Tarea', 'Observación', 'Registró'],
    d.ausentes.map(f => [f[0], f[1], [f[2], f[3]].filter(Boolean).join(' / '), f[7], f[5], f[6]]));
  html += tablaHtml_('Horas extra (' + hs(d.totHs) + ' hs)',
    ['Legajo', 'Apellido y nombre', 'Área', 'Turno', 'HHEE', 'Observación', 'Registró'],
    d.hhee.map(f => [f[0], f[1], [f[2], f[3]].filter(Boolean).join(' / '), f[4], hs(f[7]), f[5], f[6]]));
  html += tablaHtml_('Sin registrar (' + d.filasSin.length + ')',
    ['Legajo', 'Apellido y nombre', 'Área', 'Tarea', 'Reporta a'],
    d.filasSin.map(f => [f[0], f[1], [f[2], f[3]].filter(Boolean).join(' / '), f[6], f[5]]));

  html += '<p style="margin:24px 0"><a href="' + ss.getUrl() + '" style="background:#2F4858;color:#ffffff;padding:11px 18px;' +
    'text-decoration:none;border-radius:6px;font-weight:bold">Abrir la planilla</a></p>' +
    '<p style="font-size:12px;color:#5A6873">Mensaje automático del sistema de Asistencia en puesto. ' +
    'Generado a las ' + Utilities.formatDate(new Date(), TZ, 'HH:mm') + ' hs.</p></div>';

  MailApp.sendEmail({ to: dest.join(','), subject: 'Asistencia en puesto: ' + d.titFecha, htmlBody: html, name: 'Asistencia en puesto' });
  return dest.length;
}

function tablaHtml_(titulo, cab, filas, negritas) {
  const MAX = 100;
  const neg = new Set(negritas || []);
  const td = 'padding:6px 8px;border-bottom:1px solid #D2DADE;font-size:13px;vertical-align:top';
  let out = '<h3 style="margin:22px 0 8px;font-size:16px;color:#2F4858">' + escHtml_(titulo) + '</h3>';
  if (!filas.length) return out + '<p style="font-size:13px;color:#5A6873;margin:0">Sin casos.</p>';
  out += '<table style="border-collapse:collapse;width:100%"><tr>' +
    cab.map(c => '<th style="' + td + ';background:#2F4858;color:#ffffff;text-align:left">' + escHtml_(c) + '</th>').join('') + '</tr>';
  filas.slice(0, MAX).forEach((f, i) => {
    const extra = neg.has(i) ? ';font-weight:bold;background:#EDF1F2' : '';
    out += '<tr>' + f.map(v => '<td style="' + td + extra + '">' + escHtml_(v) + '</td>').join('') + '</tr>';
  });
  out += '</table>';
  if (filas.length > MAX) out += '<p style="font-size:12px;color:#5A6873">Y ' + (filas.length - MAX) + ' más en la planilla.</p>';
  return out;
}

function escHtml_(v) {
  return String(v == null ? '' : v).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

/* ---------------- Listados por período ---------------- */

const TIPOS_LISTADO = ['Por colaborador', 'Detalle', 'Solo ausentes', 'Solo HHEE'];
const MAX_DIAS_LISTADO = 120;
const FILA_LISTADO = 7;

function prepararListados_(ss) {
  let h = ss.getSheetByName(H_LIS);
  if (!h) {
    h = ss.insertSheet(H_LIS, 1);
    const hoy = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    h.getRange('A1:F4').setValues([
      ['Desde', fechaComoCelda_(hoy.slice(0, 8) + '01'), 'Hasta', fechaComoCelda_(hoy), 'Tipo', 'Por colaborador'],
      ['Turno', 'Ambos', 'Área', 'Todas', 'Sub área', 'Todas'],
      ['Tarea', 'Todas', 'Supervisor', 'Todos', '', ''],
      ['Enviar a', '', '', '', 'Envío', 'Excel adjunto']
    ]);
    ['A1', 'C1', 'E1', 'A2', 'C2', 'E2', 'A3', 'C3', 'A4', 'E4'].forEach(a => h.getRange(a).setFontWeight('bold'));
    ['B1', 'D1', 'F1', 'B2', 'D2', 'F2', 'B3', 'D3', 'B4', 'F4'].forEach(a => h.getRange(a).setBackground('#FCEDD2'));
    h.getRange('B1').setNumberFormat('dd/mm/yyyy');
    h.getRange('D1').setNumberFormat('dd/mm/yyyy');
    h.getRange('B4').setNote('Uno o más correos, separados por coma.');
    h.setFrozenRows(FILA_LISTADO);
    [100, 230, 150, 150, 140, 150, 140, 90, 70, 230, 140, 70, 140].forEach((w, i) => h.setColumnWidth(i + 1, w));
  }
  const fecha = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build();
  h.getRange('B1').setDataValidation(fecha);
  h.getRange('D1').setDataValidation(fecha);
  const lista = (r, xs) => {
    const v = xs.length <= 500 ? SpreadsheetApp.newDataValidation().requireValueInList(xs, true).setAllowInvalid(true).build() : null;
    h.getRange(r).setDataValidation(v);
  };
  const pad = padron_();
  const unicos = xs => Array.from(new Set(xs.filter(Boolean))).sort((a, b) => a.localeCompare(b, 'es'));
  lista('F1', TIPOS_LISTADO);
  lista('B2', ['Ambos', 'TM', 'TT']);
  lista('D2', ['Todas'].concat(unicos(pad.map(p => p[2]))));
  lista('F2', ['Todas'].concat(unicos(pad.map(p => p[3]))));
  lista('B3', ['Todas'].concat(unicos(pad.map(p => p[6]))));
  lista('D3', ['Todos'].concat(unicos(pad.map(p => p[5]).concat(supervisores_().map(x => x.nombre)))));
  lista('F4', ['Excel adjunto', 'Link a Drive']);
  return h;
}

// Registros de un rango de fechas (yyyy-MM-dd), leyendo solo los tramos de filas necesarios
function registrosRango_(desde, hasta) {
  const h = SpreadsheetApp.getActive().getSheetByName(H_ASIS);
  if (!h || h.getLastRow() < 2) return [];
  const ids = h.getRange(2, 1, h.getLastRow() - 1, 1).getDisplayValues();
  const tramos = [];
  ids.forEach((r, i) => {
    const f = String(r[0]).slice(0, 10);
    if (r[0].length <= 10 || f < desde || f > hasta) return;
    const fila = i + 2, u = tramos[tramos.length - 1];
    if (u && fila - u[1] <= 20) u[1] = fila; else tramos.push([fila, fila]);
  });
  let vals = [];
  tramos.forEach(t => { vals = vals.concat(h.getRange(t[0], 1, t[1] - t[0] + 1, COLS_ASIS.length).getDisplayValues()); });
  return vals.filter(r => { const f = r[0].slice(0, 10); return r[0].length > 10 && f >= desde && f <= hasta; }).map(r => {
    const id = r[0].split('|');
    return {
      fecha: id[0], turno: id[1], leg: id[2], sup: r[10],
      e: r[7] === 'Ausente' ? 'A' : 'P',
      h: Number(String(r[8]).replace(',', '.')) || 0,
      o: r[9], hora: r[11], nom: r[4], area: r[5], sub: r[6], tarea: r[13] || ''
    };
  });
}

// Lee los filtros de la pestaña Listados y arma el listado. Devuelve null si otro proceso está escribiendo.
function generarListado_() {
  const ss = SpreadsheetApp.getActive();
  const h = prepararListados_(ss);
  const v = h.getRange('A1:F4').getValues();
  const tzHoja = ss.getSpreadsheetTimeZone();
  if (!(v[0][1] instanceof Date) || !(v[0][3] instanceof Date)) throw new Error('Completá las fechas Desde (B1) y Hasta (D1).');
  let desde = Utilities.formatDate(v[0][1], tzHoja, 'yyyy-MM-dd');
  let hasta = Utilities.formatDate(v[0][3], tzHoja, 'yyyy-MM-dd');
  if (desde > hasta) { const x = desde; desde = hasta; hasta = x; }
  const dias = Math.round((Date.parse(hasta) - Date.parse(desde)) / 864e5) + 1;
  if (dias > MAX_DIAS_LISTADO) throw new Error('El período no puede superar ' + MAX_DIAS_LISTADO + ' días. Partilo en dos listados.');

  const tipo = TIPOS_LISTADO.indexOf(String(v[0][5])) >= 0 ? String(v[0][5]) : 'Por colaborador';
  const turno = /^(TM|TT)$/.test(String(v[1][1])) ? String(v[1][1]) : 'Ambos';
  const todo = x => !x || /^tod[oa]s$/i.test(String(x).trim());
  const f = {
    area: todo(v[1][3]) ? '' : String(v[1][3]).trim(),
    sub: todo(v[1][5]) ? '' : String(v[1][5]).trim(),
    tarea: todo(v[2][1]) ? '' : String(v[2][1]).trim(),
    sup: todo(v[2][3]) ? '' : String(v[2][3]).trim()
  };
  const L = calcularListado_({ desde: desde, hasta: hasta, tipo: tipo, turno: turno, f: f });

  let lock = null;
  try { lock = LockService.getDocumentLock(); } catch (e) { lock = null; }
  if (lock && !lock.tryLock(20000)) return null;
  try {
    const cab = L.cab, formatos = L.formatos, tipo = L.tipo, filtros = L.filtros;
    // Volcar en la pestaña
    h.getRange(FILA_LISTADO, 1, Math.max(h.getMaxRows() - FILA_LISTADO + 1, 1), h.getMaxColumns()).clear();
    h.getRange(FILA_LISTADO, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#2F4858').setFontColor('#FFFFFF');
    if (L.filas.length) {
      h.getRange(FILA_LISTADO + 1, 1, L.filas.length, cab.length).setValues(L.filas);
      Object.keys(formatos).forEach(c => h.getRange(FILA_LISTADO + 1, Number(c), L.filas.length, 1).setNumberFormat(formatos[c]));
    }
    h.getRange('A5').setValue(tipo + ' del ' + fechaTxt_(desde) + ' al ' + fechaTxt_(hasta) + ', ' + filtros + ': ' +
      L.filas.length + ' filas. Generado el ' + Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm') + '.')
      .setFontColor('#5A6873');
    return L;
  } finally {
    if (lock) lock.releaseLock();
  }
}

// Cálculo de un listado. p = { desde, hasta (yyyy-MM-dd), tipo, turno, f: { area, sub, tarea, sup } }
function calcularListado_(p) {
  const desde = p.desde, hasta = p.hasta, tipo = p.tipo, turno = p.turno, f = p.f;
  const igual = (a, b) => normTxt_(a) === normTxt_(b);
  const pad = padron_();
  const pmap = new Map(pad.map(p => [p[0], p]));
  const datos = (leg, r) => {
    const p = pmap.get(leg);
    return p ? { nom: p[1], area: p[2] || 'Sin área', sub: p[3], tarea: p[6], rep: p[5] }
      : { nom: (r && r.nom) || FUERA, area: FUERA, sub: '', tarea: '', rep: r ? r.sup : '' };
  };
  const pasa = d => (!f.area || igual(d.area, f.area)) && (!f.sub || igual(d.sub, f.sub)) &&
    (!f.tarea || igual(d.tarea, f.tarea)) && (!f.sup || igual(d.rep, f.sup));

  const regs = registrosRango_(desde, hasta).filter(r => turno === 'Ambos' || r.turno === turno);
  const ordenar = (a, b) => cmpArea_(a.d.area, b.d.area) || String(a.d.nom).localeCompare(String(b.d.nom), 'es');
  let cab, filas, formatos;

  if (tipo === 'Por colaborador') {
    // Solo cuenta como día con toma de asistencia las fechas en las que hubo actividad en el grupo filtrado
    const diasToma = new Set(regs.filter(r => pasa(datos(r.leg, r))).map(r => r.fecha));
    const porLeg = new Map();
    regs.forEach(r => { if (!porLeg.has(r.leg)) porLeg.set(r.leg, []); porLeg.get(r.leg).push(r); });
    const legs = pad.filter(p => turno === 'Ambos' || !p[4] || p[4] === turno).map(p => p[0]);
    porLeg.forEach((_, leg) => { if (!pmap.has(leg) || legs.indexOf(leg) < 0) legs.push(leg); });
    const items = [];
    Array.from(new Set(legs)).forEach(leg => {
      const lista = porLeg.get(leg) || [];
      const d = datos(leg, lista[0]);
      if (!pasa(d)) return;
      const porDia = {};
      lista.forEach(r => { (porDia[r.fecha] = porDia[r.fecha] || []).push(r); });
      let pres = 0, aus = 0, hs = 0;
      const obs = [];
      Object.keys(porDia).sort().forEach(fe => {
        const del = porDia[fe];
        if (del.some(r => r.e === 'P')) {
          pres++;
          const maxTurno = {};
          del.forEach(r => { if (r.e === 'P') maxTurno[r.turno] = Math.max(maxTurno[r.turno] || 0, r.h); });
          hs += Object.keys(maxTurno).reduce((a, k) => a + maxTurno[k], 0);
        } else aus++;
        const o = unir_(del.map(r => r.o));
        if (o) obs.push(fe.slice(8, 10) + '/' + fe.slice(5, 7) + ': ' + o);
      });
      items.push({ d: d, fila: [num_(leg), d.nom, d.area, d.sub, d.tarea, d.rep, pres, aus,
        Math.max(diasToma.size - Object.keys(porDia).length, 0), Math.round(hs * 10) / 10, obs.join('; ')] });
    });
    items.sort(ordenar);
    cab = ['Legajo', 'Apellido y nombre', 'Área', 'Sub área', 'Tarea', 'Reporta a', 'Días presente', 'Días ausente',
      'Días sin registrar', 'HHEE (hs)', 'Observaciones'];
    filas = items.map(x => x.fila);
    formatos = { 10: '0.0' };
  } else {
    const items = [];
    regs.forEach(r => {
      if (tipo === 'Solo ausentes' && r.e !== 'A') return;
      if (tipo === 'Solo HHEE' && !(r.e === 'P' && r.h > 0)) return;
      const d = datos(r.leg, r);
      if (!pasa(d)) return;
      items.push({ d: d, r: r, fila: [fechaComoCelda_(r.fecha), r.turno, num_(r.leg), d.nom, d.area, d.sub, d.tarea,
        r.e === 'P' ? 'Presente' : 'Ausente', r.e === 'P' && r.h ? r.h : '', r.o, r.sup, r.hora, d.rep] });
    });
    items.sort((a, b) => a.r.fecha.localeCompare(b.r.fecha) || a.r.turno.localeCompare(b.r.turno) || ordenar(a, b));
    cab = ['Fecha', 'Turno', 'Legajo', 'Apellido y nombre', 'Área', 'Sub área', 'Tarea', 'Estado', 'HHEE (hs)',
      'Observación', 'Registró', 'Hora', 'Reporta a'];
    filas = items.map(x => x.fila);
    formatos = { 1: 'dd/mm/yyyy', 9: '0.0' };
  }

  const filtros = [turno === 'Ambos' ? 'ambos turnos' : 'turno ' + turno]
    .concat(f.area ? ['área ' + f.area] : [], f.sub ? ['sub área ' + f.sub] : [],
      f.tarea ? ['tarea ' + f.tarea] : [], f.sup ? ['supervisor ' + f.sup] : []).join(', ');
  return { tipo: tipo, desde: desde, hasta: hasta, filtros: filtros, cab: cab, filas: filas.map(x => x.map(celdaSegura_)), formatos: formatos };
}

function fechaTxt_(iso) { return iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4); }

// Desde el menú
function generarListado() {
  const ui = SpreadsheetApp.getUi();
  try {
    const L = generarListado_();
    if (!L) { ui.alert('Hay otro proceso escribiendo en la planilla. Probá de nuevo en un minuto.'); return; }
    SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName(H_LIS));
    SpreadsheetApp.getActive().toast(L.filas.length + ' filas.', 'Listado generado', 5);
  } catch (err) {
    ui.alert(err.message);
  }
}

function enviarListadoPorMail() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  const h = prepararListados_(ss);
  const dest = String(h.getRange('B4').getValue()).split(/[,;\s]+/).map(x => x.trim())
    .filter(x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
  if (!dest.length) { ui.alert('Escribí al menos un correo en la celda B4 de la hoja Listados.'); return; }
  const comoLink = String(h.getRange('F4').getValue()) === 'Link a Drive';
  try {
    verificarCuotaMail_(dest.length);
    const L = generarListado_();
    if (!L) { ui.alert('Hay otro proceso escribiendo en la planilla. Probá de nuevo en un minuto.'); return; }
    const arch = crearArchivoListado_(L, true);
    const opciones = {
      to: dest.join(','),
      subject: 'Asistencia en puesto: ' + L.tipo.toLowerCase() + ' del ' + fechaTxt_(L.desde) + ' al ' + fechaTxt_(L.hasta),
      htmlBody: mailListado_(L, comoLink ? arch.url : ''),
      name: 'Asistencia en puesto'
    };
    if (comoLink) dest.forEach(m => { try { arch.file.addViewer(m); } catch (e) { } });
    else opciones.attachments = [excel_(arch.id, arch.nombre)];
    MailApp.sendEmail(opciones);
    ss.toast('Listado enviado a ' + dest.length + ' destinatario(s). Copia guardada en Drive.', 'Asistencia', 6);
  } catch (err) {
    ui.alert('No se pudo enviar el listado: ' + err.message);
  }
}

// Crea el archivo del listado en Drive. Si conservar es false, se usa solo para exportar a Excel y luego se descarta.
function crearArchivoListado_(L, conservar) {
  const nombre = L.tipo.replace(/\s+/g, '_') + '_' + L.desde + '_al_' + L.hasta;
  const nuevo = SpreadsheetApp.create(nombre);
  const hoja = nuevo.getSheets()[0];
  hoja.setName('Listado');
  hoja.getRange(1, 1, 1, L.cab.length).setValues([L.cab]).setFontWeight('bold').setBackground('#2F4858').setFontColor('#FFFFFF');
  if (L.filas.length) {
    hoja.getRange(2, 1, L.filas.length, L.cab.length).setValues(L.filas);
    Object.keys(L.formatos).forEach(c => hoja.getRange(2, Number(c), L.filas.length, 1).setNumberFormat(L.formatos[c]));
  }
  hoja.setFrozenRows(1);
  hoja.autoResizeColumns(1, L.cab.length);
  SpreadsheetApp.flush();
  const file = DriveApp.getFileById(nuevo.getId());
  if (conservar !== false) file.moveTo(carpetaListados_());
  return { id: nuevo.getId(), url: nuevo.getUrl(), file: file, nombre: nombre };
}

function carpetaListados_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('carpetaListados');
  if (id) { try { const c = DriveApp.getFolderById(id); if (!c.isTrashed()) return c; } catch (e) { } }
  const c = DriveApp.createFolder('Listados de asistencia');
  props.setProperty('carpetaListados', c.getId());
  return c;
}

function excel_(id, nombre) {
  const resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) throw new Error('No se pudo generar el Excel (código ' + resp.getResponseCode() + ').');
  return resp.getBlob().setName(nombre + '.xlsx');
}

function mailListado_(L, url) {
  let resumen = '';
  if (L.tipo === 'Por colaborador') {
    const suma = i => L.filas.reduce((a, f) => a + (Number(f[i]) || 0), 0);
    resumen = '<p style="margin:0 0 12px">' + L.filas.length + ' colaboradores. Días presente: ' + suma(6) +
      '. Días ausente: ' + suma(7) + '. HHEE: ' + String(Math.round(suma(9) * 10) / 10).replace('.', ',') + ' hs.</p>';
  } else {
    resumen = '<p style="margin:0 0 12px">' + L.filas.length + ' registros.</p>';
  }
  return '<div style="font-family:Arial,Helvetica,sans-serif;color:#14202A;max-width:640px">' +
    '<h2 style="margin:0 0 4px;color:#2F4858">' + escHtml_(L.tipo) + '</h2>' +
    '<p style="margin:0 0 16px;color:#5A6873">Del ' + fechaTxt_(L.desde) + ' al ' + fechaTxt_(L.hasta) + ', ' + escHtml_(L.filtros) + '.</p>' +
    resumen +
    (url ? '<p style="margin:20px 0"><a href="' + url + '" style="background:#2F4858;color:#ffffff;padding:11px 18px;' +
      'text-decoration:none;border-radius:6px;font-weight:bold">Abrir el listado</a></p>'
      : '<p style="margin:0 0 12px">El listado va adjunto en Excel.</p>') +
    '<p style="font-size:12px;color:#5A6873">Mensaje automático del sistema de Asistencia en puesto. ' +
    'Contiene datos personales de uso interno de RR. HH.; no lo reenvíes fuera del área.</p></div>';
}

/* ---------------- Panel web de RR. HH. (link de la app + ?vista=rrhh) ---------------- */

function analistas_() {
  const h = SpreadsheetApp.getActive().getSheetByName(H_ANA);
  if (!h || h.getLastRow() < 2) return [];
  return h.getRange(2, 1, h.getLastRow() - 1, 4).getDisplayValues()
    .filter(r => r[1].trim() && !/^no$/i.test(r[3].trim()))
    .map(r => ({ nombre: r[0].trim() || r[1].trim(), email: r[1].trim().toLowerCase(), pin: r[2].trim() }));
}

function ingresarRrhh(cred) {
  const email = String(cred && cred.email || '').trim().toLowerCase();
  if (!email) throw new Error('SESION: Ingresá tu email y tu PIN.');
  const cache = CacheService.getScriptCache();
  const k = 'fallosR_' + Utilities.base64EncodeWebSafe(email).slice(0, 200);
  const fallos = Number(cache.get(k) || 0);
  if (fallos >= 5) throw new Error('SESION: Demasiados intentos con PIN incorrecto. Esperá 10 minutos.');
  const a = analistas_().find(x => x.email === email);
  if (!a || !a.pin || a.pin !== String(cred.pin || '').trim()) {
    cache.put(k, String(fallos + 1), 600);
    throw new Error('SESION: Email o PIN incorrecto.');
  }
  cache.remove(k);
  const props = PropertiesService.getScriptProperties();
  limpiarSesiones_(props, 'rrhh', a.email);
  const token = Utilities.getUuid();
  props.setProperty('ses_' + token, JSON.stringify({ r: 'rrhh', n: a.email, h: hash_([a.email, a.pin]), c: Date.now() }));
  return { nombre: a.nombre, token: token };
}

function validarRrhh_(cred) {
  const raw = cred && cred.token ? PropertiesService.getScriptProperties().getProperty('ses_' + cred.token) : null;
  if (!raw) throw new Error('SESION: Tu sesión venció. Ingresá de nuevo.');
  const ses = JSON.parse(raw);
  if (ses.r !== 'rrhh') throw new Error('SESION: Este panel es solo para RR. HH.');
  const a = analistas_().find(x => x.email === ses.n);
  if (!a) throw new Error('SESION: Tu usuario no está habilitado.');
  if (hash_([a.email, a.pin]) !== ses.h) throw new Error('SESION: Tu PIN cambió. Ingresá de nuevo.');
  if (Date.now() - ses.c > DIAS_SESION * 864e5) throw new Error('SESION: Tu sesión venció. Ingresá de nuevo.');
  return a;
}

function panelInicio(cred) {
  const a = validarRrhh_(cred);
  const pad = padron_();
  const unicos = xs => Array.from(new Set(xs.filter(Boolean))).sort((x, y) => x.localeCompare(y, 'es'));
  return {
    nombre: a.nombre, email: a.email,
    hoy: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    tipos: TIPOS_LISTADO, maxDias: MAX_DIAS_LISTADO,
    // [área, sub área, tarea] de cada persona, para encadenar los filtros en la página
    combos: unicos(pad.map(p => JSON.stringify([p[2], p[3], p[6]]))).map(x => JSON.parse(x)),
    supervisores: unicos(pad.map(p => p[5]).concat(supervisores_().map(x => x.nombre)))
  };
}

function panelResumen(cred, fecha, turno) {
  validarRrhh_(cred);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(fecha))) throw new Error('Fecha no válida.');
  return calcularResumen_(fecha, /^(TM|TT)$/.test(turno) ? turno : 'Ambos');
}

function paramsWeb_(q) {
  q = q || {};
  let desde = String(q.desde || ''), hasta = String(q.hasta || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(desde) || !/^\d{4}-\d{2}-\d{2}$/.test(hasta)) throw new Error('Completá las fechas Desde y Hasta.');
  if (desde > hasta) { const x = desde; desde = hasta; hasta = x; }
  if (Math.round((Date.parse(hasta) - Date.parse(desde)) / 864e5) + 1 > MAX_DIAS_LISTADO) {
    throw new Error('El período no puede superar ' + MAX_DIAS_LISTADO + ' días. Partilo en dos listados.');
  }
  const t = x => String(x || '').trim().slice(0, 100);
  return {
    desde: desde, hasta: hasta,
    tipo: TIPOS_LISTADO.indexOf(q.tipo) >= 0 ? q.tipo : 'Por colaborador',
    turno: /^(TM|TT)$/.test(q.turno) ? q.turno : 'Ambos',
    f: { area: t(q.area), sub: t(q.sub), tarea: t(q.tarea), sup: t(q.sup) }
  };
}

// Las fechas viajan como texto y se quita la marca que evita fórmulas en la hoja
function filaWeb_(f) {
  return f.map(v => v instanceof Date ? Utilities.formatDate(v, TZ, 'dd/MM/yyyy')
    : (typeof v === 'string' && /^'[\s\t\r\n]*[=+\-@]/.test(v) ? v.slice(1) : v));
}

function panelListado(cred, q) {
  validarRrhh_(cred);
  const L = calcularListado_(paramsWeb_(q));
  return { tipo: L.tipo, desde: L.desde, hasta: L.hasta, filtros: L.filtros, cab: L.cab,
    total: L.filas.length, filas: L.filas.slice(0, 500).map(filaWeb_) };
}

function panelExcel(cred, q) {
  validarRrhh_(cred);
  const L = calcularListado_(paramsWeb_(q));
  const arch = crearArchivoListado_(L, false);
  try {
    const blob = excel_(arch.id, arch.nombre);
    return { nombre: arch.nombre + '.xlsx', base64: Utilities.base64Encode(blob.getBytes()) };
  } finally {
    try { arch.file.setTrashed(true); } catch (e) { }
  }
}

function panelMail(cred, q) {
  const a = validarRrhh_(cred);
  verificarCuotaMail_(1);
  const L = calcularListado_(paramsWeb_(q));
  const arch = crearArchivoListado_(L, false);
  try {
    MailApp.sendEmail({
      to: a.email,
      subject: 'Asistencia en puesto: ' + L.tipo.toLowerCase() + ' del ' + fechaTxt_(L.desde) + ' al ' + fechaTxt_(L.hasta),
      htmlBody: mailListado_(L, ''),
      attachments: [excel_(arch.id, arch.nombre)],
      name: 'Asistencia en puesto'
    });
    return { email: a.email };
  } finally {
    try { arch.file.setTrashed(true); } catch (e) { }
  }
}
