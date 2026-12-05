/**
 * LLUVIBANCO · Centro Lluvia
 * Backend de la app de Lluvimonedas (Google Apps Script + Google Sheets).
 *
 * 1. Pega este archivo en Extensiones > Apps Script de tu hoja "Lluvimonedas".
 * 2. Ejecuta la función  configurar  una vez (crea las pestañas y los 14 niños).
 * 3. Implementar > Nueva implementación > Aplicación web
 *      Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 * 4. Copia la URL que termina en /exec y pégala en index.html (API_URL).
 */

const HOJA_NINOS = 'Niños';
const HOJA_MOV   = 'Movimientos';
const HOJA_CAT   = 'Catálogo';
const HOJA_CONF  = 'Config';
const ID_BOTE    = 'BOTE';

/* ======================= CONFIGURACIÓN INICIAL ======================= */

function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const conf = crearHoja_(ss, HOJA_CONF, ['Clave', 'Valor', 'Para qué sirve']);
  if (conf.getLastRow() < 2) {
    conf.getRange(2, 1, 4, 3).setValues([
      ['PIN', '12345678', 'PIN del panel de educadores (de 4 a 8 números)'],
      ['SUELDO_DIARIO', 20, 'LM por cada día que viene el niño. El sueldo es semanal: días × esto (5 días = 100)'],
      ['NOMBRE_CENTRO', 'Centro Lluvia', 'Nombre que sale en la app'],
      ['META_BOTE', 400, 'Meta final del Bote Común'],
    ]);
    conf.getRange('B2').setNumberFormat('@'); // el PIN como texto
  }

  const ninos = crearHoja_(ss, HOJA_NINOS, ['ID', 'Nombre', 'Código tarjeta', 'Activo', 'Días/semana']);
  if (ninos.getLastRow() < 2) {
    const filas = [];
    for (let i = 1; i <= 14; i++) filas.push(['N' + i, 'Niño ' + i, nuevoToken_(), true, 5]);
    ninos.getRange(2, 1, filas.length, 5).setValues(filas);
  }

  crearHoja_(ss, HOJA_MOV, ['Fecha', 'ID niño', 'Nombre', 'Tipo', 'Concepto', 'Emoji', 'Importe', 'ID movimiento']);

  const cat = crearHoja_(ss, HOJA_CAT, ['Tipo', 'Concepto', 'Importe', 'Emoji']);
  if (cat.getLastRow() < 2) {
    const c = CATALOGO_INICIAL.map(x => [x[0], x[1], x[2], x[3]]);
    cat.getRange(2, 1, c.length, 4).setValues(c);
  }

  // Quita la "Hoja 1" vacía si existe
  const h1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (h1 && ss.getSheets().length > 1 && h1.getLastRow() === 0) ss.deleteSheet(h1);

  Logger.log('¡Lluvibanco configurado! Ahora: Implementar > Nueva implementación > Aplicación web.');
}

const CATALOGO_INICIAL = [
  // ⭐ Pluses (devengos)
  ['plus', 'Plus de limpieza', 1, '🧽'],
  ['plus', 'Plus orden', 1, '📦'],
  ['plus', 'Plus buenos modales', 1, '🙋'],
  ['plus', 'Plus hacer caso a la primera', 1, '👂'],
  ['plus', 'Plus merienda', 1, '🍎'],
  ['plus', 'Plus compañerismo', 2, '🤝'],
  ['plus', 'Plus esfuerzo', 3, '💪'],
  ['plus', 'Plus semana limpia', 5, '🌈'],
  ['plus', 'Insignia conseguida', 3, '🏅'],
  ['plus', 'Reto de la semana', 2, '🎯'],
  ['plus', 'Lluvi-reparación', 1, '🔄'],
  // 🟡 Multas amarillas (−5)
  ['multa', 'Palabrota', -5, '🤬'],
  ['multa', 'No cumplir una norma', -5, '📏'],
  ['multa', 'Mal uso del agua', -5, '🚰'],
  ['multa', 'Correr dentro del centro', -5, '🏃'],
  ['multa', 'Estar en el centro con juguetes sin permiso', -5, '🧸'],
  ['multa', 'No lavarse las manos con jabón', -5, '🧼'],
  ['multa', 'Gritar en la hora de deberes', -5, '📢'],
  ['multa', 'Jugar con la comida o tirarla', -5, '🍞'],
  // 🟠 Multas naranjas (−10)
  ['multa', 'No traer agenda o deberes', -10, '🎒'],
  ['multa', 'Coger cosas de otro sin permiso', -10, '👜'],
  ['multa', 'Insultar a un compañero', -10, '🗯️'],
  ['multa', 'Burlarse de un compañero', -10, '🤭'],
  ['multa', 'Mal uso del baño', -10, '🚽'],
  ['multa', 'Faltar al respeto a un educador', -10, '🙅'],
  ['multa', 'No hacer la tarea', -10, '📝'],
  ['multa', 'Salir de la sala sin permiso', -10, '🚪'],
  ['multa', 'Romper material', -10, '🔨'],
  // 🔴 Multa roja (−15)
  ['multa', 'Empujar o pegar a un compañero', -15, '✋'],
  ['multa', 'Tirar cosas a alguien', -15, '🥏'],
  ['multa', 'Incidencia: toda la semana sin sueldo', 0, '🚨'],
  // 💧 Premios Gota (15)
  ['tienda', 'Chuche sorpresa', -15, '🍬'],
  ['tienda', 'Vaso extra de refresco', -15, '🥤'],
  ['tienda', 'Dado de la suerte', -15, '🍀'],
  ['tienda', 'Pegatina brillante', -15, '⭐'],
  ['tienda', 'Dibujo para colorear', -15, '🖍️'],
  ['tienda', 'Elegir juego de mesa', -15, '🎲'],
  ['tienda', 'Carta del comodín', -15, '🃏'],
  // ⛈️ Premios Tormenta (30)
  ['tienda', 'Traer un juguete un viernes', -30, '🧸'],
  ['tienda', 'El próximo sorteo del mando te toca a ti', -30, '🎮'],
  ['tienda', 'Ir delante en el coche', -30, '🚗'],
  ['tienda', 'Nota para casa', -30, '✉️'],
  ['tienda', 'Escribir en la pizarra', -30, '🖊️'],
  ['tienda', '10 minutos extra de juego', -30, '⏱️'],
  ['tienda', 'Juego especial del armario', -30, '🧩'],
  ['tienda', 'Deberes con un amigo', -30, '👥'],
  ['tienda', 'Repartir la merienda', -30, '🧃'],
  // 🌈 Premios Arcoíris (las salidas se añaden desde la app, con su precio)
  ['tienda', 'Cofre misterioso', -35, '🎁'],
];

// Ejecuta esta función una vez para pasar al SUELDO SEMANAL (20 LM por día que viene, máx. 100)
function pasarASueldoSemanal() {
  const conf = hoja_(HOJA_CONF), filas = conf.getDataRange().getValues();
  for (let i = 1; i < filas.length; i++) if (filas[i][0] === 'SUELDO_DIARIO') {
    conf.getRange(i + 1, 2).setValue(20);
    conf.getRange(i + 1, 3).setValue('LM por cada día que viene el niño. El sueldo es semanal: días × esto (5 días = 100)');
  }
  const ni = hoja_(HOJA_NINOS);
  ni.getRange(1, 5).setValue('Días/semana').setFontWeight('bold').setBackground('#1E63C9').setFontColor('#FFFFFF');
  const n = ni.getLastRow() - 1;
  if (n > 0) {
    const r = ni.getRange(2, 5, n, 1), v = r.getValues();
    r.setValues(v.map(x => [x[0] === '' ? 5 : x[0]]));
  }
  invalidar_();
  Logger.log('Sueldo semanal activado: 20 LM por día, días por niño en la columna E de Niños.');
}

// Ejecuta esta función una vez para poner los precios nuevos en la pestaña Catálogo.
// Las salidas que hayáis añadido desde la app se conservan.
function actualizarCatalogo() {
  const sh = hoja_(HOJA_CAT);
  const salidas = sh.getDataRange().getValues().slice(1).filter(f => String(f[0]) === 'salida');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
  const filas = CATALOGO_INICIAL.map(x => [x[0], x[1], x[2], x[3]]).concat(salidas.map(f => [f[0], f[1], f[2], f[3]]));
  sh.getRange(2, 1, filas.length, 4).setValues(filas);
  invalidar_();
  Logger.log('Catálogo actualizado: ' + filas.length + ' filas (' + salidas.length + ' salidas conservadas).');
}

/* ============================ ENTRADA WEB ============================ */

function doGet(e) {
  return responder_(() => manejar_((e && e.parameter) || {}));
}

function doPost(e) {
  let datos = {};
  try { datos = JSON.parse(e.postData.contents); } catch (err) {}
  return responder_(() => manejar_(datos));
}

function responder_(fn) {
  let salida;
  try {
    salida = Object.assign({ ok: true }, fn());
  } catch (err) {
    salida = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(salida))
    .setMimeType(ContentService.MimeType.JSON);
}

function manejar_(d) {
  const accion = d.action;

  // Lo único que se puede pedir sin PIN: la ficha de UN niño con su código secreto.
  if (accion === 'familia') return familia_(d.t);

  comprobarPin_(d.pin);
  switch (accion) {
    case 'login':      return { centro: conf_('NOMBRE_CENTRO') };
    case 'estado':     return estado_();
    case 'historial':  return historial_(d.id);
    case 'movimiento': return conLock_(() => tras_(movimiento_(d), d.id));
    case 'sueldo':     return conLock_(() => tras_(sueldo_(d.pagos || d.ids || []), null));
    case 'deshacerSueldo': return conLock_(() => tras_(deshacerSueldoSemana_(d.id), null));
    case 'deshacer':   return conLock_(() => tras_(deshacer_(d.id), d.id));
    case 'bote':       return conLock_(() => tras_(bote_(d), d.id));
    case 'nino':       return conLock_(() => { guardarNino_(d); invalidar_(); return estado_(); });
    case 'catalogo':   return conLock_(() => { catalogo_(d); invalidar_(); return estado_(); });
    case 'horario':    return conLock_(() => { cambiarHorario_(d.horario); invalidar_(); return estado_(); });
    case 'limpiar':    return conLock_(() => tras_(limpiar_(d.id), d.id));
    case 'recuperar':  return conLock_(() => tras_(recuperar_(d.id, d.limpieza), d.id));
    case 'papelera':   return papelera_();
    case 'vaciar':     return conLock_(() => { vaciar_(d.limpieza); invalidar_(); return papelera_(); });
  }
  throw new Error('Acción desconocida');
}

/* ======================== VELOCIDAD (CACHÉ) ======================== */
// Cada respuesta se guarda unos minutos en la caché de Google. Cualquier cambio
// (desde la app o editando la hoja a mano) cambia la "versión" y la caché se renueva.

const MEMO = {};   // lecturas de la hoja dentro de una misma petición

function version_() { return CacheService.getScriptCache().get('ver') || '0'; }

function invalidar_() {
  CacheService.getScriptCache().put('ver', Date.now() + '-' + Math.random().toString(36).slice(2, 8), 21600);
  delete MEMO.ninos; delete MEMO.movs; delete MEMO.conf; delete MEMO.cat;
}

function conCache_(clave, fn) {
  const c = CacheService.getScriptCache();
  const k = clave + '_' + version_();
  const guardado = c.get(k);
  if (guardado) return JSON.parse(guardado);
  const valor = fn();
  try { c.put(k, JSON.stringify(valor), 300); } catch (e) {}
  return valor;
}

// Tras apuntar algo, devuelve también el estado y el historial: así la app hace una sola llamada.
function tras_(resultado, id) {
  invalidar_();
  const r = Object.assign({}, resultado, { estado: estado_() });
  if (id) r.movimientos = historial_(id).movimientos;
  return r;
}

// Si alguien edita la hoja a mano (precios, nombres...), la app lo ve al momento.
function onEdit(e) { invalidar_(); }

/* ============================== SEGURIDAD ============================ */

function comprobarPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fallos = Number(cache.get('fallos') || 0);
  if (fallos >= 10) throw new Error('Demasiados intentos. Espera 10 minutos.');
  if (String(pin || '') !== String(conf_('PIN'))) {
    cache.put('fallos', String(fallos + 1), 600);
    throw new Error('PIN incorrecto');
  }
}

function conLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* =============================== DATOS =============================== */

function hoja_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }

function conf_(clave) {
  if (!MEMO.conf) {
    MEMO.conf = {};
    hoja_(HOJA_CONF).getDataRange().getValues().slice(1).forEach(f => { MEMO.conf[f[0]] = f[1]; });
  }
  return MEMO.conf.hasOwnProperty(clave) ? MEMO.conf[clave] : null;
}

// Guarda (o crea) una fila de la pestaña Config
function setConf_(clave, valor, descripcion) {
  const sh = hoja_(HOJA_CONF), filas = sh.getDataRange().getValues();
  for (let i = 1; i < filas.length; i++) if (String(filas[i][0]) === clave) { sh.getRange(i + 1, 2).setValue(valor); delete MEMO.conf; return; }
  sh.appendRow([clave, valor, descripcion || '']);
  delete MEMO.conf;
}

// HORARIOS: en Navidad, Carnavales, Semana Santa y Verano todos los niños vienen los 5 días
const HORARIOS = {
  curso:       { nombre: 'Curso (de tarde)',         emoji: '📚' },
  navidad:     { nombre: 'Navidad (de mañana)',      emoji: '🎄' },
  carnavales:  { nombre: 'Carnavales (de mañana)',   emoji: '🎭' },
  semanasanta: { nombre: 'Semana Santa (de mañana)', emoji: '🐣' },
  verano:      { nombre: 'Verano',                   emoji: '☀️' },
};
function horario_() {
  const h = String(conf_('HORARIO') || 'curso').toLowerCase().replace(/\s/g, '');
  return HORARIOS[h] ? h : 'curso';
}
function cambiarHorario_(h) {
  h = String(h || '').toLowerCase();
  if (!HORARIOS[h]) throw new Error('Horario no válido');
  setConf_('HORARIO', h, 'Horario actual: curso, navidad, carnavales, semanasanta o verano. Fuera del curso todos vienen 5 días');
}
// ICL: Impuesto Colaborativo Lluvia. Un % del sueldo que va al Bote Común (por defecto 5 %)
function icl_() {
  const v = conf_('ICL');
  return v === '' || v === null || v === undefined || isNaN(Number(v)) ? 5 : Math.max(0, Math.min(100, Number(v)));
}

const DIAS_SEM = 'LMXJV';
// Deja solo letras válidas (L M X J V), sin repetir y en orden. Devuelve null si la celda está vacía.
function limpiarDias_(v) {
  if (v === '' || v === undefined || v === null) return null;
  const t = String(v).toUpperCase();
  if (t === '-') return '';
  return DIAS_SEM.split('').filter(l => t.indexOf(l) >= 0).join('');
}
function ninos_() {
  if (MEMO.ninos) return MEMO.ninos;
  const filas = hoja_(HOJA_NINOS).getDataRange().getValues().slice(1);
  return MEMO.ninos = filas
    .filter(f => f[0] !== '' && f[3] !== false && String(f[3]).toUpperCase() !== 'FALSE')
    .map(f => {
      const dias = Math.max(0, Math.min(5, f[4] === '' || f[4] === undefined ? 5 : Number(f[4]) || 0));
      // columna F: los días que viene (L M X J V). Si está vacía, se toman los primeros según el número de días
      const guardado = limpiarDias_(f[5]);
      const diasSem = guardado !== null ? guardado : DIAS_SEM.slice(0, dias);
      const diasCurso = guardado !== null ? guardado.length : dias;
      // fuera del curso (Navidad, Carnavales, Semana Santa, Verano) todos vienen los 5 días
      const vacaciones = horario_() !== 'curso';
      return { id: String(f[0]), nombre: String(f[1]), token: String(f[2]), dias: vacaciones ? 5 : diasCurso, diasSem: vacaciones ? DIAS_SEM : diasSem, diasSemCurso: diasSem };
    });
}

function movs_() {
  if (MEMO.movs) return MEMO.movs;
  const filas = hoja_(HOJA_MOV).getDataRange().getValues().slice(1);
  return MEMO.movs = filas.filter(f => f[1] !== '').map(f => ({
    fecha: f[0] instanceof Date ? f[0] : new Date(f[0]),
    id: String(f[1]), tipo: String(f[3]), concepto: String(f[4]),
    emoji: String(f[5]), importe: Number(f[6]) || 0, mid: String(f[7]),
  }));
}

function saldo_(movs, id) {
  return movs.filter(m => m.id === id).reduce((s, m) => s + m.importe, 0);
}

function lunes_() {
  const d = new Date();
  d.setHours(0, 0, 0, 0);
  d.setDate(d.getDate() - ((d.getDay() + 6) % 7));
  return d;
}

function hoyStr_(fecha) {
  return Utilities.formatDate(fecha, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function plusAsistencia_() {
  const v = conf_('PLUS_ASISTENCIA');
  return v === '' || v === null || v === undefined || isNaN(Number(v)) ? 10 : Number(v);
}
function esIncidencia_(concepto) { return /^incidencia/i.test(String(concepto || '')); }
function conIncidencia_(movs, id) {
  const desde = lunes_();
  return movs.some(m => m.id === id && m.tipo === 'multa' && esIncidencia_(m.concepto) && m.fecha >= desde);
}
function sueldoSemana_(movs, id) {
  const desde = lunes_();
  return movs.filter(m => m.id === id && m.tipo === 'sueldo' && m.fecha >= desde).reduce((a, m) => a + m.importe, 0);
}
function semana_(movs, id) {
  const desde = lunes_();
  const r = { ganado: 0, multas: 0, gastado: 0 };
  movs.filter(m => m.id === id && m.fecha >= desde).forEach(m => {
    if (m.tipo === 'sueldo' || m.tipo === 'plus') r.ganado += m.importe;
    else if (m.tipo === 'multa') r.multas += -m.importe;
    else if (m.tipo === 'tienda' || m.tipo === 'bote') r.gastado += -m.importe;
  });
  return r;
}

function serial_(m) {
  return { fecha: m.fecha.toISOString(), tipo: m.tipo, concepto: m.concepto, emoji: m.emoji, importe: m.importe };
}

function anotar_(id, nombre, tipo, concepto, emoji, importe, mid) {
  mid = mid || Utilities.getUuid().slice(0, 8);
  hoja_(HOJA_MOV).appendRow([new Date(), id, nombre, tipo, concepto, emoji, importe, mid]);
  delete MEMO.movs;
  return mid;
}

function nuevoToken_() {
  const c = 'abcdefghijkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 10; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return s;
}

function buscarNino_(id) {
  const n = ninos_().find(x => x.id === id);
  if (!n) throw new Error('Niño no encontrado');
  return n;
}

/* ============================== ACCIONES ============================= */

function familia_(t) {
  t = String(t || '');
  if (!/^[a-z0-9]{6,20}$/i.test(t)) throw new Error('Tarjeta no reconocida');
  const r = conCache_('fam_' + t, () => {
    const n = ninos_().find(x => x.token === t);
    return n ? familiaDatos_(n) : { noExiste: true };
  });
  if (r.noExiste) throw new Error('Tarjeta no reconocida');
  return r;
}

function familiaDatos_(n) {
  const movs = movs_();
  const propios = movs.filter(m => m.id === n.id).sort((a, b) => b.fecha - a.fecha).slice(0, 40);
  return {
    centro: conf_('NOMBRE_CENTRO'),
    nombre: n.nombre,
    saldo: saldo_(movs, n.id),
    semana: semana_(movs, n.id),
    movimientos: propios.map(serial_),
    bote: saldo_(movs, ID_BOTE),
    metaBote: Number(conf_('META_BOTE')) || 400,
  };
}

function estado_() {
  return conCache_('estado', estadoDatos_);
}

function estadoDatos_() {
  const movs = movs_();
  const hoy = hoyStr_(new Date());
  const pagadosHoy = {};
  movs.forEach(m => { if (m.tipo === 'sueldo' && hoyStr_(m.fecha) === hoy) pagadosHoy[m.id] = true; });
  const catalogo = hoja_(HOJA_CAT).getDataRange().getValues().slice(1)
    .filter(f => f[1] !== '')
    .map(f => ({ tipo: String(f[0]), concepto: String(f[1]), importe: Number(f[2]) || 0, emoji: String(f[3]) }));
  return {
    centro: conf_('NOMBRE_CENTRO'),
    sueldoDiario: Number(conf_('SUELDO_DIARIO')) || 20,
    plusAsistencia: plusAsistencia_(),
    icl: icl_(),
    horario: horario_(),
    bote: saldo_(movs, ID_BOTE),
    metaBote: Number(conf_('META_BOTE')) || 400,
    catalogo: catalogo,
    ninos: ninos_().map(n => ({
      id: n.id, nombre: n.nombre, token: n.token,
      saldo: saldo_(movs, n.id), semana: semana_(movs, n.id), pagadoHoy: !!pagadosHoy[n.id], sinSueldo: conIncidencia_(movs, n.id),
      dias: n.dias, diasSem: n.diasSem, diasSemCurso: n.diasSemCurso, cobradoSemana: cobradoSemana_(movs, n.id), pagadoSemana: pagadoSemana_(movs, n.id),
    })),
  };
}

function historial_(id) {
  return conCache_('his_' + id, () => {
    const movs = movs_().filter(m => m.id === String(id)).sort((a, b) => b.fecha - a.fecha).slice(0, 60);
    return { movimientos: movs.map(serial_) };
  });
}

function movimiento_(d) {
  const n = buscarNino_(d.id);
  const tipo = String(d.tipo || 'ajuste');
  let importe = Math.round(Number(d.importe) || 0);
  const concepto = String(d.concepto || 'Movimiento').slice(0, 80);
  const emoji = String(d.emoji || '💧').slice(0, 8);
  const movsAhora = movs_();
  const actual = saldo_(movsAhora, n.id);
  let aviso = '';
  if (tipo === 'multa' && esIncidencia_(concepto)) {
    // Incidencia: se quita el sueldo ya cobrado esta semana y no cobra más hasta el lunes
    importe = -sueldoSemana_(movsAhora, n.id);
    aviso = n.nombre + ' se queda sin sueldo toda la semana';
  }

  if (importe < 0 && actual + importe < 0) {
    if (tipo === 'tienda') throw new Error(n.nombre + ' solo tiene ' + actual + ' LM');
    importe = -actual; // la cuenta nunca baja de 0
    if (!aviso) aviso = actual === 0
      ? n.nombre + ' está a 0 LM: toca una tarea de ayuda en lugar de la multa'
      : 'Solo se han podido quitar ' + actual + ' LM (la cuenta no baja de 0)';
  }
  anotar_(n.id, n.nombre, tipo, concepto, emoji, importe);
  return { saldo: actual + importe, aviso: aviso };
}

// Sueldo SEMANAL: cada niño cobra (días que viene × SUELDO_DIARIO), como mucho 5 días. Una vez por semana.
function cobradoSemana_(movs, id) {
  const desde = lunes_();
  return movs.filter(m => m.id === id && m.tipo === 'sueldo' && /^(Sueldo de la semana|Asistencia completa|ICL)/.test(m.concepto) && m.fecha >= desde).reduce((a, m) => a + m.importe, 0);
}
function pagadoSemana_(movs, id) {
  const desde = lunes_();
  return movs.some(m => m.id === id && m.tipo === 'sueldo' && /^Sueldo de la semana/.test(m.concepto) && m.fecha >= desde);
}
function sueldo_(pagos) {
  const porDia = Number(conf_('SUELDO_DIARIO')) || 20;
  const plusAsis = plusAsistencia_();
  const pct = icl_();
  const movs = movs_();
  const pagados = [], yaPagados = [], sinSueldo = [];
  let totalIcl = 0;
  pagos.forEach(p => {
    const id = typeof p === 'object' ? p.id : p;
    const n = buscarNino_(id);
    // los días salen de lo que tiene apuntado el niño (menú de días L M X J V)
    const dias = Math.max(0, Math.min(5, n.dias || 0));
    if (conIncidencia_(movs, id)) { sinSueldo.push(n.nombre); return; }
    if (movs.some(m => m.id === id && m.tipo === 'sueldo' && /^Sueldo de la semana/.test(m.concepto) && m.fecha >= lunes_())) { yaPagados.push(n.nombre); return; }
    if (!dias) return;
    // el máximo (días × sueldo diario) es si la semana ha sido perfecta; el monitor puede pagar menos
    const max = dias * porDia;
    const pedido = typeof p === 'object' && p.importe !== undefined && p.importe !== null ? Number(p.importe) : max;
    const importe = Math.max(0, Math.min(max, Math.round(pedido) || 0));
    anotar_(n.id, n.nombre, 'sueldo', 'Sueldo de la semana (' + dias + (dias === 1 ? ' día)' : ' días)') + (importe < max ? ' · de ' + max : ''), '💧', importe);
    // ICL: el 5 % del sueldo va al Bote Común (100 → 5, 80 → 4, 60 → 3…)
    const icl = Math.round(importe * pct / 100);
    if (icl > 0) { anotar_(n.id, n.nombre, 'sueldo', 'ICL · Impuesto Colaborativo Lluvia (' + pct + '%)', '🏛️', -icl); totalIcl += icl; }
    // plus por venir todos los días que le tocan
    if (typeof p === 'object' && p.asistencia) anotar_(n.id, n.nombre, 'sueldo', 'Asistencia completa: vino todos sus días', '🌟', plusAsis);
    pagados.push(n.nombre);
  });
  if (totalIcl > 0) anotar_(ID_BOTE, 'Bote Común', 'bote', 'ICL de la semana (' + pagados.length + (pagados.length === 1 ? ' niño)' : ' niños)'), '🏛️', totalIcl);
  delete MEMO.ninos;
  return { pagados: pagados, yaPagados: yaPagados, sinSueldo: sinSueldo, icl: totalIcl };
}

// Quita el sueldo (y la estrella de asistencia) pagado ESTA semana, para poder volver a pagarlo.
// Sin id = a todos los niños; con id = solo a ese niño.
function deshacerSueldoSemana_(id) {
  const sh = hoja_(HOJA_MOV), filas = sh.getDataRange().getValues(), desde = lunes_();
  const borrar = [], nombres = {};
  let iclNinos = 0;
  for (let i = 1; i < filas.length; i++) {
    const f = filas[i], fecha = f[0] instanceof Date ? f[0] : new Date(f[0]);
    if (fecha < desde) continue;
    if (String(f[3]) === 'sueldo' && /^(Sueldo de la semana|Asistencia completa|ICL)/.test(String(f[4])) && (!id || String(f[1]) === String(id))) {
      borrar.push(i + 1); nombres[String(f[2])] = true;
      if (/^ICL/.test(String(f[4]))) iclNinos += -Number(f[6]) || 0;
    } else if (!id && String(f[1]) === ID_BOTE && /^ICL de la semana/.test(String(f[4]))) {
      borrar.push(i + 1); // el ICL que fue al Bote también se quita
    }
  }
  for (let k = borrar.length - 1; k >= 0; k--) sh.deleteRow(borrar[k]);
  delete MEMO.movs;
  // si solo se deshace un niño, se le quita su ICL al Bote
  if (id && iclNinos > 0) anotar_(ID_BOTE, 'Bote Común', 'bote', 'ICL devuelto (' + Object.keys(nombres).join(', ') + ')', '🏛️', -iclNinos);
  return { borrados: borrar.length, ninos: Object.keys(nombres) };
}
// Ejecutar a mano desde el editor: vuelve a dejar el sueldo de esta semana sin pagar
function reactivarSueldoSemana() {
  const r = deshacerSueldoSemana_();
  invalidar_();
  Logger.log('Sueldo de la semana reactivado: ' + r.borrados + ' movimientos quitados (' + r.ninos.join(', ') + ')');
}

function deshacer_(id) {
  const sh = hoja_(HOJA_MOV);
  const filas = sh.getDataRange().getValues();
  for (let i = filas.length - 1; i >= 1; i--) {
    if (String(filas[i][1]) === String(id)) {
      const mid = String(filas[i][7]);
      const concepto = String(filas[i][4]);
      sh.deleteRow(i + 1);
      delete MEMO.movs;
      // Si era una donación al Bote, quita también la parte del Bote
      const vinculadas = sh.getDataRange().getValues();
      for (let j = vinculadas.length - 1; j >= 1; j--) {
        if (String(vinculadas[j][7]) === mid + '-b') { sh.deleteRow(j + 1); break; }
      }
      return { deshecho: concepto };
    }
  }
  throw new Error('No hay nada que deshacer');
}

function bote_(d) {
  const cantidad = Math.round(Number(d.cantidad) || 0);
  if (!cantidad) throw new Error('Cantidad no válida');
  if (d.id) {
    // Un niño mete Lluvimonedas de su cuenta en el Bote Común
    const n = buscarNino_(d.id);
    if (cantidad < 0) throw new Error('Cantidad no válida');
    const actual = saldo_(movs_(), n.id);
    if (actual < cantidad) throw new Error(n.nombre + ' solo tiene ' + actual + ' LM');
    const mid = anotar_(n.id, n.nombre, 'bote', 'Al Bote Común', '🏆', -cantidad);
    anotar_(ID_BOTE, 'Bote Común', 'bote', 'Donación de ' + n.nombre, '🏆', cantidad, mid + '-b');
    return { saldo: actual - cantidad, bote: saldo_(movs_(), ID_BOTE) };
  }
  // El educador suma (o canjea, con número negativo) Lluvimonedas del Bote
  const enBote = saldo_(movs_(), ID_BOTE);
  // el Bote nunca baja de 0: no se puede canjear más de lo que hay
  if (cantidad < 0 && enBote + cantidad < 0) throw new Error(enBote > 0 ? 'En el Bote solo hay ' + enBote + ' LM' : 'El Bote está vacío');
  const concepto = String(d.concepto || (cantidad > 0 ? 'Extra del educador' : 'Premio de grupo')).slice(0, 80);
  anotar_(ID_BOTE, 'Bote Común', 'bote', concepto, cantidad > 0 ? '⭐' : '🎉', cantidad);
  return { bote: saldo_(movs_(), ID_BOTE) };
}

// Ejecutar a mano si el Bote se quedó en negativo: lo deja en 0 con un ajuste
function arreglarBote() {
  const enBote = saldo_(movs_(), ID_BOTE);
  if (enBote < 0) anotar_(ID_BOTE, 'Bote Común', 'bote', 'Ajuste: el Bote no puede ser negativo', '🔧', -enBote);
  invalidar_();
  Logger.log(enBote < 0 ? 'Bote arreglado: estaba en ' + enBote + ' y ahora está en 0' : 'El Bote estaba bien: ' + enBote + ' LM');
}

// Borra todo el historial de un niño (su saldo vuelve a 0).
// Lo borrado NO se pierde: se mueve a la pestaña "Papelera" y se puede recuperar.
const HOJA_PAPELERA = 'Papelera';
function limpiar_(id) {
  const n = buscarNino_(id);
  const sh = hoja_(HOJA_MOV);
  const filas = sh.getDataRange().getValues();
  const cab = filas[0].slice(0, 8);
  const quedan = [], fuera = [];
  filas.slice(1).forEach(f => {
    if (f[1] === '') return;
    (String(f[1]) === String(id) ? fuera : quedan).push(f.slice(0, 8));
  });
  if (!fuera.length) throw new Error(n.nombre + ' no tiene nada que limpiar');
  const pap = crearHoja_(SpreadsheetApp.getActiveSpreadsheet(), HOJA_PAPELERA, cab.concat(['Borrado el', 'ID limpieza']));
  const lid = 'L' + Utilities.getUuid().slice(0, 8);
  const ahora = new Date();
  pap.getRange(pap.getLastRow() + 1, 1, fuera.length, 10).setValues(fuera.map(f => f.concat([ahora, lid])));
  reescribir_(sh, quedan);
  return { limpiados: fuera.length, limpieza: lid };
}
// Devuelve a Movimientos lo último que se limpió de ese niño
function recuperar_(id, limpieza) {
  const n = buscarNino_(id);
  const pap = hoja_(HOJA_PAPELERA);
  if (!pap) throw new Error('No hay nada que recuperar');
  const filas = pap.getDataRange().getValues().slice(1).filter(f => f[1] !== '');
  const deEse = filas.filter(f => String(f[1]) === String(id) && (!limpieza || String(f[9]) === String(limpieza)));
  if (!deEse.length) throw new Error('No hay nada que recuperar de ' + n.nombre);
  const lid = String(deEse[deEse.length - 1][9]);
  const volver = deEse.filter(f => String(f[9]) === lid).map(f => f.slice(0, 8));
  const sh = hoja_(HOJA_MOV);
  sh.getRange(sh.getLastRow() + 1, 1, volver.length, 8).setValues(volver);
  // ordenar por fecha para que el historial quede bien
  const todas = sh.getDataRange().getValues().slice(1).filter(f => f[1] !== '').map(f => f.slice(0, 8));
  todas.sort((a, b) => new Date(a[0]) - new Date(b[0]));
  reescribir_(sh, todas);
  reescribir_(pap, filas.filter(f => String(f[9]) !== lid).map(f => f.slice(0, 10)), 10);
  return { recuperados: volver.length };
}
// Lista de limpiezas guardadas en la Papelera, de la más nueva a la más vieja
function papelera_() {
  return conCache_('papelera', () => {
    const pap = hoja_(HOJA_PAPELERA);
    if (!pap) return { limpiezas: [] };
    const nombres = {}; ninos_().forEach(n => nombres[n.id] = n.nombre);
    const grupos = {};
    pap.getDataRange().getValues().slice(1).filter(f => f[1] !== '').forEach(f => {
      const lid = String(f[9]);
      if (!grupos[lid]) grupos[lid] = { limpieza: lid, id: String(f[1]), nombre: nombres[String(f[1])] || String(f[2]), existe: !!nombres[String(f[1])], borrado: f[8] instanceof Date ? f[8].toISOString() : String(f[8]), total: 0, movimientos: [] };
      const g = grupos[lid];
      g.total += Number(f[6]) || 0;
      g.movimientos.push({ fecha: f[0] instanceof Date ? f[0].toISOString() : String(f[0]), tipo: String(f[3]), concepto: String(f[4]), emoji: String(f[5]), importe: Number(f[6]) || 0 });
    });
    const lista = Object.keys(grupos).map(k => grupos[k]);
    lista.forEach(g => { g.cantidad = g.movimientos.length; g.movimientos.sort((a, b) => new Date(b.fecha) - new Date(a.fecha)); g.movimientos = g.movimientos.slice(0, 40); });
    lista.sort((a, b) => new Date(b.borrado) - new Date(a.borrado));
    return { limpiezas: lista };
  });
}
// Borra para siempre una limpieza de la Papelera
function vaciar_(limpieza) {
  const pap = hoja_(HOJA_PAPELERA);
  if (!pap || !limpieza) throw new Error('No encuentro eso en la Papelera');
  const filas = pap.getDataRange().getValues().slice(1).filter(f => f[1] !== '');
  const quedan = filas.filter(f => String(f[9]) !== String(limpieza));
  if (quedan.length === filas.length) throw new Error('No encuentro eso en la Papelera');
  reescribir_(pap, quedan.map(f => f.slice(0, 10)), 10);
}

function reescribir_(sh, filas, cols) {
  cols = cols || 8;
  const ultima = sh.getLastRow();
  if (ultima > 1) sh.getRange(2, 1, ultima - 1, cols).clearContent();
  if (filas.length) sh.getRange(2, 1, filas.length, cols).setValues(filas);
  delete MEMO.movs;
}

function catalogo_(d) {
  const sh = hoja_(HOJA_CAT);
  const concepto = String(d.concepto || '').trim().slice(0, 60);
  if (!concepto) throw new Error('Escribe el nombre');
  if (d.op === 'add') {
    const precio = Math.abs(Math.round(Number(d.importe) || 0));
    if (!precio) throw new Error('Pon un precio');
    sh.appendRow(['salida', concepto, -precio, String(d.emoji || '🚌').slice(0, 8)]);
    return;
  }
  if (d.op === 'del') {
    const filas = sh.getDataRange().getValues();
    for (let i = filas.length - 1; i >= 1; i--) {
      if (String(filas[i][0]) === 'salida' && String(filas[i][1]) === concepto) { sh.deleteRow(i + 1); return; }
    }
    throw new Error('No encuentro esa salida');
  }
  throw new Error('Operación no válida');
}

function guardarNino_(d) {
  const sh = hoja_(HOJA_NINOS);
  const filas = sh.getDataRange().getValues();
  const nombre = String(d.nombre || '').trim().slice(0, 40);
  if (d.id) {
    for (let i = 1; i < filas.length; i++) {
      if (String(filas[i][0]) === String(d.id)) {
        if (nombre) sh.getRange(i + 1, 2).setValue(nombre);
        if (d.nuevoToken) sh.getRange(i + 1, 3).setValue(nuevoToken_());
        if (d.baja) sh.getRange(i + 1, 4).setValue(false);
        if (d.dias !== undefined) sh.getRange(i + 1, 5).setValue(Math.max(0, Math.min(5, Math.round(Number(d.dias)) || 0)));
        if (d.diasSem !== undefined) {
          const ds = limpiarDias_(String(d.diasSem) || '-') || '';
          if (String(filas[0][5] || '') === '') sh.getRange(1, 6).setValue('Días que viene (L M X J V)').setFontWeight('bold').setBackground('#1E63C9').setFontColor('#FFFFFF');
          sh.getRange(i + 1, 6).setValue(ds || '-');
          sh.getRange(i + 1, 5).setValue(ds.length);
        }
        return {};
      }
    }
    throw new Error('Niño no encontrado');
  }
  if (!nombre) throw new Error('Escribe un nombre');
  let max = 0;
  filas.slice(1).forEach(f => { const k = Number(String(f[0]).replace('N', '')); if (k > max) max = k; });
  sh.appendRow(['N' + (max + 1), nombre, nuevoToken_(), true, 5]);
  return {};
}

/* ============================== UTILIDADES =========================== */

function crearHoja_(ss, nombre, cabecera) {
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, cabecera.length).setValues([cabecera])
      .setFontWeight('bold').setBackground('#1E63C9').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  }
  return sh;
}
