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
  // 🟡 Multas leves (−1)
  ['multa', 'Palabrota', -5, '🤬'],
  ['multa', 'No cumplir una norma', -5, '📏'],
  ['multa', 'Mal uso del agua', -5, '🚰'],
  ['multa', 'Correr dentro del centro', -5, '🏃'],
  ['multa', 'Estar en el centro con juguetes sin permiso', -5, '🧸'],
  ['multa', 'No lavarse las manos con jabón', -5, '🧼'],
  ['multa', 'Gritar en la hora de deberes', -5, '📢'],
  ['multa', 'Jugar con la comida o tirarla', -5, '🍞'],
  // 🟠 Multas graves (−3)
  ['multa', 'No traer agenda o deberes', -10, '🎒'],
  ['multa', 'Coger cosas de otro sin permiso', -10, '👜'],
  ['multa', 'Insultar a un compañero', -10, '🗯️'],
  ['multa', 'Burlarse de un compañero', -10, '🤭'],
  ['multa', 'Mal uso del baño', -10, '🚽'],
  ['multa', 'Faltar al respeto a un educador', -10, '🙅'],
  ['multa', 'No hacer la tarea', -10, '📝'],
  ['multa', 'Salir de la sala sin permiso', -10, '🚪'],
  ['multa', 'Romper material', -10, '🔨'],
  // 🔴 Multas muy graves (−5)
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

// Cambia las multas de la pestaña Catálogo a los valores nuevos: leves −5 → −1, graves −10 → −3, muy graves −15 → −5.
// Solo se aplica una vez (queda apuntado en Config como MULTAS_V2): ejecutarla otra vez no hace nada.
function ponerValoresNuevosMultas() {
  if (conf_('MULTAS_V2')) { Logger.log('Las multas ya tenían los valores nuevos'); return 0; }
  const sh = hoja_(HOJA_CAT), filas = sh.getDataRange().getValues();
  const mapa = { '-5': -1, '-10': -3, '-15': -5 };
  let cambiadas = 0;
  for (let i = 1; i < filas.length; i++) {
    const v = mapa[String(Number(filas[i][2]))];
    if (String(filas[i][0]) === 'multa' && v !== undefined) { sh.getRange(i + 1, 3).setValue(v); cambiadas++; }
  }
  setConf_('MULTAS_V2', 'sí', 'Las multas ya tienen los valores nuevos (leves −1, graves −3, muy graves −5)');
  invalidar_();
  Logger.log('Multas cambiadas: ' + cambiadas);
  return cambiadas;
}

// Vuelve a poner las multas con los valores de antes (lo pidió Carla, dic 2026): leves −1 → −5, graves −3 → −10, muy graves −5 → −15.
// Se cambian todas de una vez (así ninguna se convierte dos veces). Solo se aplica una vez (queda apuntado en Config como MULTAS_V3).
function volverMultasAntiguas() {
  if (conf_('MULTAS_V3')) { Logger.log('Las multas ya tenían los valores de antes'); return 0; }
  const sh = hoja_(HOJA_CAT), filas = sh.getDataRange().getValues();
  const mapa = { '-1': -5, '-3': -10, '-5': -15 };
  let cambiadas = 0;
  const raras = [];
  for (let i = 1; i < filas.length; i++) {
    if (String(filas[i][0]) !== 'multa' || Number(filas[i][2]) === 0) continue;
    const v = mapa[String(Number(filas[i][2]))];
    if (v !== undefined) { sh.getRange(i + 1, 3).setValue(v); cambiadas++; }
    else raras.push(filas[i][1] + ' (' + filas[i][2] + ')');
  }
  setConf_('MULTAS_V3', 'sí', 'Las multas volvieron a los valores de antes (leves −5, graves −10, muy graves −15)');
  invalidar_();
  Logger.log('Multas cambiadas: ' + cambiadas + (raras.length ? ' · sin tocar (valor distinto): ' + raras.join(', ') : ''));
  const L = limites_();
  if (L.multaMax && L.multaMax < 15) Logger.log('OJO: en el admin (Límites) hay puesto un máximo por multa de ' + L.multaMax + ' LM: las multas de más se quedarán en ' + L.multaMax);
  return cambiadas;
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
  if (accion === 'imagen') return imagen_(String(d.k || ''));

  comprobarPin_(d.pin);
  aplicarProgramados_();
  if (ESCRIBEN.indexOf(accion) >= 0) { const m = mant_('panel'); if (m && !adminValido_(d.adm)) throw new Error('🚧 ' + m); }
  switch (accion) {
    case 'login':      return { centro: conf_('NOMBRE_CENTRO') };
    case 'estado':     return estado_();
    case 'historial':  return historial_(d.id);
    case 'fotos':      return fotos_();
    case 'foto':       return conLock_(() => { guardarFoto_(d.id, d.foto); invalidar_(); return { estado: estado_(), fotos: fotos_().fotos }; });
    case 'diario':     return diario_(d.dias);
    case 'nominas':    return nominas_(d.atras);
    case 'version':    return { servidor: SERVIDOR_VER };
    case 'grupo':      return conLock_(() => grupo_(d));
    case 'adminSesiones': comprobarAdmin_(d.adm); return { sesiones: sesionesAdmin_(d.adm) };
    case 'adminEchar': comprobarAdmin_(d.adm); return { echados: echarAdmins_(d.adm), sesiones: sesionesAdmin_(d.adm) };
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
    case 'lluvi':      return lluvi_(d);
    case 'cambio':     return conLock_(() => { const hecho = aplicarCambio_(d.cambio); invalidar_(); return { hecho: hecho, estado: estado_() }; });
    case 'lluviClave': return lluviClave_(d.clave);
    case 'lluviCalentar': lluviSistema_(''); lluviKey_(); return { listo: true };
    case 'adminHay':   return adminHay_();
    case 'adminEntrar': return adminEntrar_(d.codigo, d.aparato);
    case 'adminSalir': return adminSalir_(d.adm);
    case 'adminDatos': comprobarAdmin_(d.adm); return conLock_(() => adminDatos_());
    case 'adminGuardar': comprobarAdmin_(d.adm); return conLock_(() => { const r = adminGuardar_(d.cambios, d.huellas); invalidar_(); return Object.assign(r, { estado: estado_(), datos: adminDatos_() }); });
    case 'adminCodigo': comprobarAdmin_(d.adm); const rc = adminCodigo_(d.nuevo); logAdmin_('🔑 Código', 'Se cambió el código de administrador'); return rc;
    case 'adminImagen': comprobarAdmin_(d.adm); return conLock_(() => { guardarImagen_(String(d.k || ''), d.data); invalidar_(); return { img: imgHuellas_(), estado: estado_() }; });
    case 'adminCopia':  comprobarAdmin_(d.adm); return conLock_(() => { const id = hacerCopia_(String(d.motivo || 'Manual')); logAdmin_('💾 Copia', 'Copia hecha a mano: ' + id); return { id: id, copias: copiasLista_() }; });
    case 'adminVolver': comprobarAdmin_(d.adm); return conLock_(() => { const antes = restaurarCopia_(d.id); invalidar_(); return { antes: antes, estado: estado_(), datos: adminDatos_() }; });
    case 'adminBorrarCopia': comprobarAdmin_(d.adm); return conLock_(() => { borrarCopia_(d.id); return { copias: copiasLista_() }; });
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
  delete MEMO.ninos; delete MEMO.movs; delete MEMO.conf; delete MEMO.cat; delete MEMO.extra;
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
  const dadas = revisarInsignias_();
  if (dadas && resultado && !resultado.aviso) resultado.aviso = dadas === 1 ? '🏅 ¡Insignia nueva conseguida!' : '🏅 ¡' + dadas + ' insignias nuevas!';
  copiaAuto_();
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
  for (let i = 1; i < filas.length; i++) if (String(filas[i][0]) === clave) { sh.getRange(i + 1, 2).setValue(valor); delete MEMO.conf; delete MEMO.extra; return; }
  sh.appendRow([clave, valor, descripcion || '']);
  delete MEMO.conf; delete MEMO.extra;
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
      return { id: String(f[0]), nombre: String(f[1]), token: String(f[2]), dias: vacaciones ? 5 : diasCurso, diasSem: vacaciones ? DIAS_SEM : diasSem, diasSemCurso: diasSem, foto: /^data:image\//.test(String(f[6] || '')) ? String(f[6]) : '' };
    });
}

function movs_() {
  if (MEMO.movs) return MEMO.movs;
  const filas = hoja_(HOJA_MOV).getDataRange().getValues().slice(1);
  return MEMO.movs = filas.filter(f => f[1] !== '').map(f => ({
    fecha: f[0] instanceof Date ? f[0] : new Date(f[0]),
    id: String(f[1]), nombre: String(f[2]), tipo: String(f[3]), concepto: String(f[4]),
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
  const cerrada = mant_('familias');
  if (cerrada) return { mant: cerrada, centro: conf_('NOMBRE_CENTRO'), app: appAjustes_(), img: imgHuellas_() };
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
    foto: n.foto || '',
    saldo: saldo_(movs, n.id),
    semana: semana_(movs, n.id),
    movimientos: propios.map(serial_),
    bote: saldo_(movs, ID_BOTE),
    metaBote: Number(conf_('META_BOTE')) || 400,
    app: appAjustes_(),
    img: imgHuellas_(),
    avisos: avisosPara_('familias', n.id),
    codigo: (() => { const c = codigo_(); return c.familias && (c.css || c.js || c.html) ? c : null; })(),
    dia: diaEspecial_(),
    retos: (() => { const hechos = retosHechos_(movs.filter(m => m.id === n.id)); return extra_().retos.filter(x => x.activo).map(x => ({ nombre: x.nombre, emoji: x.emoji, texto: x.texto, premio: x.premio, hecho: hechos.indexOf(x.nombre) >= 0 })); })(),
    insignias: insigniasFamilia_(movs.filter(m => m.id === n.id)),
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
    lluvi: !!lluviKey_(),
    app: appAjustes_(),
    extra: extraPanel_(),
    codigo: (() => { const c = codigo_(); return c.panel && (c.css || c.js || c.html) ? c : null; })(),
    img: imgHuellas_(),
    dia: diaEspecial_(),
    bote: saldo_(movs, ID_BOTE),
    metaBote: Number(conf_('META_BOTE')) || 400,
    catalogo: catalogo,
    ninos: ninos_().map(n => ({
      id: n.id, nombre: n.nombre, token: n.token,
      saldo: saldo_(movs, n.id), semana: semana_(movs, n.id), pagadoHoy: !!pagadosHoy[n.id], sinSueldo: conIncidencia_(movs, n.id),
      dias: n.dias, diasSem: n.diasSem, diasSemCurso: n.diasSemCurso, cobradoSemana: cobradoSemana_(movs, n.id), pagadoSemana: pagadoSemana_(movs, n.id),
      fotoV: n.foto ? huellaFoto_(n.foto) : '',
      ins: insigniasDe_(movs.filter(m => m.id === n.id)),
    })),
  };
}

function historial_(id) {
  return conCache_('his_' + id, () => {
    const movs = movs_().filter(m => m.id === String(id)).sort((a, b) => b.fecha - a.fecha).slice(0, 60);
    return { movimientos: movs.map(serial_) };
  });
}

// Todo lo que se ha apuntado en los últimos días, de todos los niños (para el Historial día a día)
function diario_(dias) {
  dias = Math.max(1, Math.min(60, Math.round(Number(dias) || 7)));
  return conCache_('diario_' + dias, () => {
    const desde = new Date();
    desde.setHours(0, 0, 0, 0);
    desde.setDate(desde.getDate() - (dias - 1));
    const todos = movs_();
    const lista = todos.filter(m => m.fecha >= desde).sort((a, b) => b.fecha - a.fecha).slice(0, 2500)
      .map(m => ({ f: m.fecha.toISOString(), id: m.id, n: m.nombre, t: m.tipo, c: m.concepto, e: m.emoji, i: m.importe }));
    return { diario: lista, dias: dias, hayMas: todos.some(m => m.fecha < desde) };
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
  const L = limites_(), hoy = hoyStr_(new Date()), lun = lunes_();
  const deEse = movsAhora.filter(m => m.id === n.id);
  if (tipo === 'multa' && importe < 0 && L.multasDia && deEse.filter(m => m.tipo === 'multa' && m.importe < 0 && hoyStr_(m.fecha) === hoy).length >= L.multasDia)
    throw new Error(n.nombre + ' ya tiene ' + L.multasDia + (L.multasDia === 1 ? ' multa' : ' multas') + ' hoy (es el máximo)');
  if (tipo === 'tienda' && L.comprasDia && deEse.filter(m => m.tipo === 'tienda' && m.importe < 0 && hoyStr_(m.fecha) === hoy).length >= L.comprasDia)
    throw new Error(n.nombre + ' ya ha comprado ' + L.comprasDia + (L.comprasDia === 1 ? ' vez' : ' veces') + ' hoy (es el máximo)');
  if (tipo === 'tienda' && L.comprasSemana && deEse.filter(m => m.tipo === 'tienda' && m.importe < 0 && m.fecha >= lun).length >= L.comprasSemana)
    throw new Error(n.nombre + ' ya ha comprado ' + L.comprasSemana + (L.comprasSemana === 1 ? ' vez' : ' veces') + ' esta semana (es el máximo)');
  if (tipo === 'plus' && ES_RETO.test(concepto) && deEse.some(m => m.concepto === concepto && m.fecha >= lun))
    throw new Error(n.nombre + ' ya ha conseguido este reto esta semana');
  if (tipo === 'multa' && L.multaMax && importe < -L.multaMax) { importe = -L.multaMax; aviso = 'Como mucho se quitan ' + L.multaMax + ' LM por multa'; }
  if (tipo === 'plus' && L.plusMax && importe > L.plusMax) { importe = L.plusMax; aviso = 'Como mucho se dan ' + L.plusMax + ' LM por plus'; }
  if ((tipo === 'plus' || tipo === 'ajuste') && importe > 0 && L.saldoMax && actual + importe > L.saldoMax) {
    if (actual >= L.saldoMax) throw new Error(n.nombre + ' ya tiene el máximo: ' + L.saldoMax + ' LM');
    importe = L.saldoMax - actual; aviso = n.nombre + ' ha llegado al máximo de ' + L.saldoMax + ' LM';
  }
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
  const especial = diaEspecial_(), mult = especial.sueldo || 1, L = limites_();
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
    const max = Math.round(dias * porDia * mult);
    const pedido = typeof p === 'object' && p.importe !== undefined && p.importe !== null ? Number(p.importe) : max;
    let importe = Math.max(0, Math.min(max, Math.round(pedido) || 0));
    if (L.saldoMax) importe = Math.max(0, Math.min(importe, L.saldoMax - saldo_(movs, n.id)));
    anotar_(n.id, n.nombre, 'sueldo', 'Sueldo de la semana (' + dias + (dias === 1 ? ' día)' : ' días)') + (importe < max ? ' · de ' + max : '') + (mult > 1 ? ' · ×' + mult + ' ' + especial.nombres[0] : ''), '💧', importe);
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
    // las insignias se dan solas: «Deshacer» se salta su apunte y quita lo último que apuntó el profe
    if (String(filas[i][1]) === String(id) && !/^I/.test(String(filas[i][7]))) {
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

/* ============================ FOTOS DE PERFIL ============================ */
// Cada niño puede tener una foto o un avatar (columna G de Niños), guardado como imagen pequeña (192×192).
// El estado solo lleva una "huella" de la foto; las fotos se piden aparte y la app las guarda en el móvil.
function huellaFoto_(s) {
  let h = 0;
  for (let i = 0; i < s.length; i += 7) h = (h * 31 + s.charCodeAt(i)) % 1000000007;
  return s.length.toString(36) + '-' + h.toString(36);
}
function fotos_() {
  const r = {};
  ninos_().forEach(n => { if (n.foto) r[n.id] = n.foto; });
  return { fotos: r };
}
function guardarFoto_(id, foto) {
  foto = String(foto || '');
  if (foto && !/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(foto)) throw new Error('Esa imagen no vale');
  if (foto.length > 45000) throw new Error('La imagen es demasiado grande');
  const sh = hoja_(HOJA_NINOS), filas = sh.getDataRange().getValues();
  if (String(filas[0][6] || '') === '') sh.getRange(1, 7).setValue('Foto (la pone la app)').setFontWeight('bold').setBackground('#1E63C9').setFontColor('#FFFFFF');
  for (let i = 1; i < filas.length; i++) {
    if (String(filas[i][0]) === String(id)) { sh.getRange(i + 1, 7).setValue(foto); return; }
  }
  throw new Error('Niño no encontrado');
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

/* ======================= CAMBIOS (con confirmación) ======================= */
// Lluvi PROPONE cambios (catálogo, horario, niños, ajustes) y el profe los confirma con un botón.
// La acción 'cambio' (con PIN) es la que los aplica de verdad.

const TIPOS_CAT = { plus: 'plus', pluses: 'plus', multa: 'multa', multas: 'multa', tienda: 'tienda', premio: 'tienda', premios: 'tienda', salida: 'salida', salidas: 'salida' };
const AJUSTES = {
  SUELDO_DIARIO: { nombre: 'Sueldo por día que viene', min: 1, max: 50, unidad: ' LM' },
  ICL: { nombre: 'ICL (impuesto al Bote)', min: 0, max: 50, unidad: ' %' },
  META_BOTE: { nombre: 'Meta final del Bote', min: 50, max: 5000, unidad: ' LM' },
};
const signoCat_ = (tipo, lm) => (tipo === 'plus' ? 1 : -1) * Math.abs(Math.round(Number(lm) || 0));
const fmtLM_ = v => (v > 0 ? '+' : v < 0 ? '−' : '') + Math.abs(v);

function filaCatalogo_(tipo, concepto) {
  const sh = hoja_(HOJA_CAT), filas = sh.getDataRange().getValues();
  const mismos = t => tipo === 'tienda' || tipo === 'salida' ? (t === 'tienda' || t === 'salida') : t === tipo;
  for (let i = 1; i < filas.length; i++) if (mismos(String(filas[i][0])) && String(filas[i][1]) === concepto) return { sh, i, fila: filas[i] };
  return null;
}

// Comprueba lo que propone Lluvi y lo deja listo para confirmar. NO cambia nada.
function prepararCambio_(a) {
  const que = String(a.que || '').toLowerCase();
  if (que === 'catalogo') {
    const op = String(a.operacion || '').toLowerCase();
    const tipo = TIPOS_CAT[String(a.tipo || '').toLowerCase()];
    if (!tipo) throw new Error('Di el tipo: plus, multa, tienda o salida');
    if (op === 'cambiar_valores') {
      // varios cambios de valor a la vez (ej. 5→1, 10→3, 15→5): se aplican juntos, sin pisarse
      let pares = Array.isArray(a.valores) ? a.valores : [];
      if (!pares.length && a.de_lm !== undefined) pares = [{ de_lm: a.de_lm, a_lm: a.a_lm }];
      const mapa = [];
      pares.forEach(x => { const de = signoCat_(tipo, x.de_lm), aa = signoCat_(tipo, x.a_lm); if (de && aa && de !== aa && !mapa.some(m => m.de === de)) mapa.push({ de: de, a: aa }); });
      if (!mapa.length) throw new Error('Di de cuánto a cuánto (en LM)');
      if (mapa.some(m => Math.abs(m.a) > 500)) throw new Error('Como mucho 500 LM');
      const cat = catalogoActual_().filter(c => c.tipo === tipo || (tipo === 'tienda' && c.tipo === 'salida'));
      const partes = mapa.map(m => { const n = cat.filter(c => c.importe === m.de).length; return n ? fmtLM_(m.de) + ' → ' + fmtLM_(m.a) + ' (' + n + ')' : ''; }).filter(Boolean);
      if (!partes.length) throw new Error('No hay ningún ' + tipo + ' con esos valores');
      const nombre = tipo === 'multa' ? 'multas' : tipo === 'plus' ? 'pluses' : 'premios';
      return { accion: 'cambio', emoji: tipo === 'plus' ? '⭐' : tipo === 'multa' ? '⚠️' : '🛍️', titulo: 'Cambiar valores', descripcion: 'Valores de las ' + nombre + ': ' + partes.join(' · '), cambio: { que: 'catalogo', op: 'valores', tipo: tipo, mapa: mapa } };
    }
    if (op === 'anadir') {
      const concepto = String(a.concepto || '').trim().slice(0, 60);
      const imp = signoCat_(tipo, a.lm);
      if (!concepto) throw new Error('Falta el nombre');
      if (!imp && !(tipo === 'multa' && /incidencia/i.test(concepto))) throw new Error('Di cuántas LM vale (de 1 a 500)');
      if (Math.abs(imp) > 500) throw new Error('Como mucho 500 LM');
      if (filaCatalogo_(tipo, concepto)) throw new Error('Ya existe "' + concepto + '"');
      const emoji = String(a.emoji || (tipo === 'plus' ? '⭐' : tipo === 'multa' ? '⚠️' : tipo === 'salida' ? '🚌' : '🎁')).slice(0, 8);
      return { accion: 'cambio', emoji: emoji, titulo: 'Añadir ' + tipo, descripcion: 'Nuevo ' + tipo + ': ' + emoji + ' ' + concepto + ' (' + fmtLM_(imp) + ' LM)', cambio: { que: 'catalogo', op: 'anadir', tipo: tipo, concepto: concepto, importe: imp, emoji: emoji } };
    }
    const c = buscarCatalogo_(tipo === 'tienda' || tipo === 'salida' ? ['tienda', 'salida'] : [tipo], a.concepto);
    if (!c) throw new Error('No encuentro "' + a.concepto + '" en el catálogo');
    if (op === 'quitar') {
      return { accion: 'cambio', emoji: '🗑️', titulo: 'Quitar del catálogo', descripcion: 'Quitar ' + c.emoji + ' ' + c.concepto + ' (' + fmtLM_(c.importe) + ' LM)', cambio: { que: 'catalogo', op: 'quitar', tipo: c.tipo, concepto: c.concepto } };
    }
    if (op === 'editar') {
      const imp = a.lm !== undefined && a.lm !== null && a.lm !== '' ? signoCat_(c.tipo, a.lm) : c.importe;
      if (Math.abs(imp) > 500) throw new Error('Como mucho 500 LM');
      const nombre = String(a.nuevo_nombre || '').trim().slice(0, 60) || c.concepto;
      const emoji = String(a.emoji || '').slice(0, 8) || c.emoji;
      if (imp === c.importe && nombre === c.concepto && emoji === c.emoji) throw new Error('No hay nada que cambiar');
      const partes = [];
      if (nombre !== c.concepto) partes.push('nombre «' + nombre + '»');
      if (imp !== c.importe) partes.push(fmtLM_(c.importe) + ' → ' + fmtLM_(imp) + ' LM');
      if (emoji !== c.emoji) partes.push('emoji ' + emoji);
      return { accion: 'cambio', emoji: emoji, titulo: 'Cambiar ' + c.tipo, descripcion: c.emoji + ' ' + c.concepto + ': ' + partes.join(', '), cambio: { que: 'catalogo', op: 'editar', tipo: c.tipo, concepto: c.concepto, nuevo: nombre, importe: imp, emoji: emoji } };
    }
    throw new Error('Operación no válida (cambiar_valores, anadir, editar o quitar)');
  }
  if (que === 'horario') {
    const h = sinTildes_(a.horario).replace(/\s/g, '');
    if (!HORARIOS[h]) throw new Error('Horario no válido: curso, navidad, carnavales, semanasanta o verano');
    return { accion: 'cambio', emoji: HORARIOS[h].emoji, titulo: 'Cambiar horario', descripcion: 'Horario: ' + HORARIOS[h].nombre, cambio: { que: 'horario', horario: h } };
  }
  if (que === 'nino_dias') {
    const n = buscarNinoNombre_(a.nino);
    const ds = limpiarDias_(String(a.dias_semana || '').toUpperCase());
    if (!ds) throw new Error('Di qué días viene con letras: L M X J V (ej. LXV)');
    return { accion: 'cambio', emoji: '📅', titulo: 'Días de ' + n.nombre, descripcion: n.nombre + ' viene: ' + ds.split('').join(' ') + ' (' + ds.length + ' días)', cambio: { que: 'nino', id: n.id, diasSem: ds } };
  }
  if (que === 'nino_nombre') {
    const n = buscarNinoNombre_(a.nino);
    const nombre = String(a.nuevo_nombre || '').trim().slice(0, 40);
    if (!nombre) throw new Error('Falta el nombre nuevo');
    return { accion: 'cambio', emoji: '✏️', titulo: 'Cambiar nombre', descripcion: n.nombre + ' pasa a llamarse ' + nombre, cambio: { que: 'nino', id: n.id, nombre: nombre } };
  }
  if (que === 'nino_nuevo') {
    const nombre = String(a.nuevo_nombre || a.nino || '').trim().slice(0, 40);
    if (!nombre) throw new Error('Falta el nombre');
    return { accion: 'cambio', emoji: '👧', titulo: 'Añadir niño', descripcion: 'Añadir a ' + nombre + ' (viene 5 días; luego se puede cambiar)', cambio: { que: 'nino', nombre: nombre } };
  }
  if (que === 'ajuste') {
    const clave = String(a.ajuste || '').toUpperCase();
    const def = AJUSTES[clave];
    if (!def) throw new Error('Ajuste no válido: SUELDO_DIARIO, ICL o META_BOTE');
    const v = Math.round(Number(a.valor));
    if (isNaN(v) || v < def.min || v > def.max) throw new Error(def.nombre + ': entre ' + def.min + ' y ' + def.max);
    const antes = clave === 'ICL' ? icl_() : Number(conf_(clave)) || (clave === 'META_BOTE' ? 400 : 20);
    return { accion: 'cambio', emoji: '⚙️', titulo: 'Cambiar ajuste', descripcion: def.nombre + ': ' + antes + def.unidad + ' → ' + v + def.unidad, cambio: { que: 'ajuste', clave: clave, valor: v } };
  }
  throw new Error('No sé cambiar eso. Puedo cambiar el catálogo, el horario, los días o el nombre de un niño, añadir un niño y el sueldo por día, el ICL o la meta del Bote');
}

// Aplica un cambio ya confirmado por el profe (lo llama la acción 'cambio', con PIN)
function aplicarCambio_(c) {
  c = c || {};
  if (c.que === 'catalogo') {
    const tipo = TIPOS_CAT[String(c.tipo || '')];
    if (!tipo) throw new Error('Tipo no válido');
    if (c.op === 'valores') {
      const mapa = {};
      (Array.isArray(c.mapa) ? c.mapa : []).forEach(m => { const de = Math.round(Number(m.de)), a = Math.round(Number(m.a)); if (de && a && Math.abs(a) <= 500) mapa[de] = a; });
      if (!Object.keys(mapa).length) throw new Error('Valores no válidos');
      const sh = hoja_(HOJA_CAT), filas = sh.getDataRange().getValues(); // se leen una vez: todos los cambios van a la vez
      let n = 0;
      for (let i = 1; i < filas.length; i++) {
        const t = String(filas[i][0]), v = mapa[Number(filas[i][2])];
        if ((t === tipo || (tipo === 'tienda' && t === 'salida')) && v !== undefined) { sh.getRange(i + 1, 3).setValue(v); n++; }
      }
      if (!n) throw new Error('Ya no hay ninguno con esos valores');
      return 'Cambiados ' + n;
    }
    if (c.op === 'anadir') {
      const concepto = String(c.concepto || '').trim().slice(0, 60);
      if (!concepto) throw new Error('Falta el nombre');
      if (filaCatalogo_(tipo, concepto)) throw new Error('Ya existe "' + concepto + '"');
      hoja_(HOJA_CAT).appendRow([tipo, concepto, signoCat_(tipo, c.importe), String(c.emoji || '⭐').slice(0, 8)]);
      return 'Añadido';
    }
    const f = filaCatalogo_(tipo, String(c.concepto || ''));
    if (!f) throw new Error('Ya no existe "' + c.concepto + '" en el catálogo');
    if (c.op === 'quitar') { f.sh.deleteRow(f.i + 1); return 'Quitado'; }
    if (c.op === 'editar') {
      const nombre = String(c.nuevo || c.concepto).trim().slice(0, 60);
      if (nombre !== c.concepto && filaCatalogo_(tipo, nombre)) throw new Error('Ya existe "' + nombre + '"');
      const imp = Math.round(Number(c.importe));
      if (isNaN(imp) || Math.abs(imp) > 500) throw new Error('Valor no válido');
      f.sh.getRange(f.i + 1, 2, 1, 3).setValues([[nombre, String(f.fila[0]) === 'plus' ? Math.abs(imp) : -Math.abs(imp), String(c.emoji || f.fila[3]).slice(0, 8)]]);
      return 'Cambiado';
    }
    throw new Error('Operación no válida');
  }
  if (c.que === 'horario') { cambiarHorario_(c.horario); return 'Horario cambiado'; }
  if (c.que === 'nino') {
    if (c.id) {
      const d = { id: c.id };
      if (c.nombre) d.nombre = c.nombre;
      if (c.diasSem) d.diasSem = c.diasSem;
      guardarNino_(d);
      return 'Niño actualizado';
    }
    guardarNino_({ nombre: c.nombre });
    return 'Niño añadido';
  }
  if (c.que === 'ajuste') {
    const def = AJUSTES[c.clave];
    const v = Math.round(Number(c.valor));
    if (!def || isNaN(v) || v < def.min || v > def.max) throw new Error('Ajuste no válido');
    setConf_(c.clave, v, def.nombre);
    return 'Ajuste cambiado';
  }
  throw new Error('Cambio no válido');
}

/* ================================ LLUVI =============================== */
// Lluvi es la ayudante con IA de los profes. Funciona con Gemini (la IA gratis de Google).
// La clave de Gemini se pega UNA vez desde la app (💧 Lluvi) y se guarda en las
// Propiedades del script, nunca en la hoja ni en la web.
// Lluvi puede LEER los datos, pero NO apunta nada: solo PROPONE apuntes y el profe
// los confirma con el botón "Apuntar" (que usa las acciones de siempre).

// Primero los "lite": contestan en 1-2 segundos y casi nunca están saturados
const LLUVI_MODELOS = ['gemini-flash-lite-latest', 'gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-2.5-flash-lite', 'gemini-3.8-flash', 'gemini-3.7-flash', 'gemini-flash-latest', 'gemini-2.5-flash'];
const DIAS_ES = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
const MESES_ES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

function lluviKey_() { return PropertiesService.getScriptProperties().getProperty('GEMINI_KEY') || ''; }

function lluviClave_(clave) {
  clave = String(clave || '').trim();
  // Las claves nuevas de Google empiezan por "AQ." y las antiguas por "AIza"
  if (!/^[A-Za-z0-9._\-]{20,300}$/.test(clave)) throw new Error('Esa clave no parece buena: copia la clave entera de Google AI Studio (sin espacios)');
  // Se prueba pidiendo la lista de modelos (es rápido) y de paso se elige el mejor modelo disponible
  const modelo = elegirModeloLluvi_(clave);
  const pr = PropertiesService.getScriptProperties();
  pr.setProperty('GEMINI_KEY', clave);
  if (modelo) pr.setProperty('LLUVI_MODELO_AUTO', modelo);
  CacheService.getScriptCache().remove('lluvi_modelo2');
  invalidar_();
  return { listo: true, modelo: modelo, estado: estado_() };
}

// Pide a Google los modelos que puede usar esta clave y elige el mejor "flash"
function elegirModeloLluvi_(clave) {
  const t0 = Date.now();
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', {
    method: 'get', muteHttpExceptions: true, headers: { 'x-goog-api-key': clave },
  });
  const code = res.getResponseCode();
  let j = {};
  try { j = JSON.parse(res.getContentText()); } catch (e) {}
  console.log('Lluvi · lista de modelos: ' + code + ' en ' + (Date.now() - t0) + ' ms');
  if (code === 400 || code === 401 || code === 403) throw new Error('Google no acepta la clave' + (j.error && j.error.message ? ' (' + String(j.error.message).slice(0, 120) + ')' : '') + '. Comprueba que la has copiado entera');
  if (code !== 200) throw new Error('Google no responde ahora mismo (error ' + code + '). Prueba en un momento');
  return mejorModelo_((j.models || []).filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0).map(m => String(m.name).replace(/^models\//, '')));
}

// De una lista de nombres de modelo, el mejor para Lluvi: el "gemini-X.Y-flash" estable más nuevo
function mejorModelo_(nombres) {
  const raros = /(image|tts|live|audio|embed|vision|robotics|transcribe|translate|thinking|exp|preview|-\d{3}$)/;
  // el "flash-lite" estable más nuevo: rápido y de sobra para Lluvi
  const flash = nombres.map(n => ({ n: n, m: n.match(/^gemini-(\d+(?:\.\d+)?)-flash-lite$/) }))
    .filter(x => x.m && !raros.test(x.n)).sort((a, b) => Number(b.m[1]) - Number(a.m[1]));
  if (flash.length) return flash[0].n;
  if (nombres.indexOf('gemini-flash-lite-latest') >= 0) return 'gemini-flash-lite-latest';
  const cualquiera = nombres.find(n => /flash/.test(n) && !/(image|tts|live|audio|embed)/.test(n));
  return cualquiera || '';
}

// Ejecuta esta función UNA vez desde el editor para dar permiso a Lluvi de hablar con Google.
function probarLluvi() {
  const clave = lluviKey_();
  if (!clave) { Logger.log('Permiso dado ✅. Ahora pega la clave de Gemini desde la app (botón 💧 Lluvi).'); return; }
  const r = lluvi_({ mensajes: [{ rol: 'user', texto: '¡Hola Lluvi! Preséntate en una frase.' }] });
  Logger.log('Lluvi dice: ' + r.texto);
}

// Compara la velocidad de los modelos "lite" con preguntas de verdad (no apunta nada)
function velocidadModelos() {
  const clave = lluviKey_(), sistema = lluviSistema_('');
  const nino = (ninos_()[0] || {}).nombre || 'Alan';
  const preguntas = ['Ponle un plus de orden a ' + nino, '¿Qué multa es correr dentro?', 'Dame una idea de reto para esta semana'];
  ['gemini-flash-lite-latest', 'gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-2.5-flash-lite'].forEach(modelo => {
    const tiempos = preguntas.map(q => {
      const t0 = Date.now();
      const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + modelo + ':generateContent', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': clave },
        payload: JSON.stringify({ systemInstruction: { parts: [{ text: sistema }] }, contents: [{ role: 'user', parts: [{ text: q }] }], tools: LLUVI_HERRAMIENTAS, generationConfig: { temperature: 0.6, maxOutputTokens: 1500 } }) });
      return (r.getResponseCode() === 200 ? '' : r.getResponseCode() + ':') + (Date.now() - t0);
    });
    Logger.log('🏁 ' + modelo + ': ' + tiempos.join(' · ') + ' ms');
  });
}

// Cronometra a Lluvi de principio a fin con unas preguntas de prueba (no apunta ni cambia nada)
function cronoLluvi() {
  const nino = (ninos_()[0] || {}).nombre || 'Hamma';
  ['¿Cuánto tiene ' + nino + '?', 'Ponle un plus de orden a ' + nino, '¿Qué multa es correr dentro?'].forEach(q => {
    const t0 = Date.now();
    const r = lluvi_({ mensajes: [{ rol: 'user', texto: q }] });
    Logger.log('⏱️ «' + q + '»: ' + (Date.now() - t0) + ' ms · ' + (r.propuestas.length ? r.propuestas.length + ' propuesta(s) · ' : '') + r.texto.slice(0, 80));
  });
}

// Mide cuánto tarda Gemini con cada modelo (para ver por qué Lluvi va lenta). Ejecutar desde el editor.
function diagnosticoLluvi() {
  const clave = lluviKey_();
  if (!clave) return Logger.log('No hay clave guardada');
  const pr = PropertiesService.getScriptProperties();
  Logger.log('Modelo elegido: ' + pr.getProperty('LLUVI_MODELO_AUTO') + ' · en caché: ' + CacheService.getScriptCache().get('lluvi_modelo'));
  let t0 = Date.now();
  const lista = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { muteHttpExceptions: true, headers: { 'x-goog-api-key': clave } });
  const nombres = ((JSON.parse(lista.getContentText()).models) || []).map(m => String(m.name).replace('models/', '')).filter(n => /flash/.test(n));
  Logger.log('Lista: ' + lista.getResponseCode() + ' en ' + (Date.now() - t0) + ' ms → ' + nombres.join(', '));
  const sistema = lluviSistema_('');
  const pruebas = [pr.getProperty('LLUVI_MODELO_AUTO'), 'gemini-flash-latest', 'gemini-flash-lite-latest'].filter((m, i, a) => m && a.indexOf(m) === i);
  pruebas.forEach(modelo => {
    [null, 'low'].forEach(nivel => {
      const cuerpo = { systemInstruction: { parts: [{ text: sistema }] }, contents: [{ role: 'user', parts: [{ text: '¿Qué multa es correr dentro?' }] }], tools: LLUVI_HERRAMIENTAS, generationConfig: { maxOutputTokens: 1500 } };
      if (nivel) cuerpo.generationConfig.thinkingConfig = { thinkingLevel: nivel };
      t0 = Date.now();
      const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + modelo + ':generateContent', { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': clave }, payload: JSON.stringify(cuerpo) });
      let j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
      const u = j.usageMetadata || {};
      Logger.log(modelo + (nivel ? ' (pensar: ' + nivel + ')' : '') + ': ' + r.getResponseCode() + ' en ' + (Date.now() - t0) + ' ms · tokens entrada ' + u.promptTokenCount + ', pensando ' + (u.thoughtsTokenCount || 0) + ', salida ' + u.candidatesTokenCount + (j.error ? ' · ' + String(j.error.message).slice(0, 160) : ''));
    });
  });
}

// Llama a Gemini probando los modelos de la lista hasta que uno funcione
function llamarGemini_(cuerpo, clave) {
  clave = clave || lluviKey_();
  if (!clave) throw new Error('Lluvi todavía no tiene su clave de Gemini');
  const cache = CacheService.getScriptCache();
  const propio = String(conf_('LLUVI_MODELO') || '').trim();
  const bueno = cache.get('lluvi_modelo2');
  const auto = PropertiesService.getScriptProperties().getProperty('LLUVI_MODELO_AUTO') || '';
  // los modelos que han dicho "estoy saturado" hace poco se saltan durante 5 minutos
  const ocupados = cache.getAll(LLUVI_MODELOS.concat([propio, bueno, auto]).filter(Boolean).map(m => 'lluvi_ocupado_' + m));
  let lista = [propio, bueno, auto].concat(LLUVI_MODELOS).filter((m, i, a) => m && a.indexOf(m) === i);
  const libres = lista.filter(m => !ocupados['lluvi_ocupado_' + m]);
  if (libres.length) lista = libres;
  let ultimo = '', claveMala = false;
  const inicio = Date.now();
  for (let i = 0; i < lista.length; i++) {
    if (Date.now() - inicio > 100000) break; // no dejar al profe esperando eternamente
    const t0 = Date.now();
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + lista[i] + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': clave }, payload: JSON.stringify(cuerpo),
    });
    const code = res.getResponseCode();
    let j = {};
    try { j = JSON.parse(res.getContentText()); } catch (e) {}
    console.log('Lluvi · ' + lista[i] + ': ' + code + ' en ' + (Date.now() - t0) + ' ms' + (code !== 200 && j.error ? ' · ' + String(j.error.message || '').slice(0, 150) : ''));
    if (code === 200) { cache.put('lluvi_modelo2', lista[i], 21600); return j; }
    if (code === 429 || code === 503 || code >= 500) { cache.put('lluvi_ocupado_' + lista[i], '1', 300); if (bueno === lista[i]) cache.remove('lluvi_modelo2'); }
    const msg = String((j.error && j.error.message) || '');
    ultimo = msg;
    if (code === 429) {
      if (i < lista.length - 1) continue; // otro modelo puede tener cupo
      throw new Error('Lluvi está descansando: se ha gastado el uso gratis por ahora. Prueba en un minuto 💤');
    }
    if (code === 400 && /api key|API_KEY/i.test(msg)) throw new Error('La clave de Gemini no funciona. Pégala otra vez desde 💧 Lluvi');
    // 401/403: la clave o este modelo no valen para este proyecto: se prueba el siguiente modelo
    if (code === 401 || code === 403) { claveMala = true; continue; }
    if (code === 404 || (code === 400 && /model|not (found|supported)/i.test(msg))) continue; // modelo que no existe: se prueba el siguiente
    if (code >= 500) continue;
    throw new Error('Gemini: ' + (msg || ('error ' + code)));
  }
  if (claveMala) throw new Error('Google no acepta la clave de Gemini' + (ultimo ? ' (' + ultimo.slice(0, 120) + ')' : '') + '. Prueba a crear otra en aistudio.google.com/apikey');
  throw new Error('Lluvi no ha podido conectar con Gemini' + (ultimo ? ' (' + ultimo.slice(0, 120) + ')' : ''));
}

function sinTildes_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim();
}

function buscarNinoNombre_(nombre) {
  const q = sinTildes_(nombre);
  if (!q) throw new Error('Falta el nombre del niño');
  const ninos = ninos_();
  let r = ninos.filter(n => sinTildes_(n.nombre) === q || n.id.toLowerCase() === q);
  if (!r.length) r = ninos.filter(n => sinTildes_(n.nombre).split(' ')[0] === q.split(' ')[0]);
  if (!r.length) r = ninos.filter(n => sinTildes_(n.nombre).indexOf(q) >= 0 || q.indexOf(sinTildes_(n.nombre)) >= 0);
  if (!r.length) throw new Error('No hay ningún niño que se llame "' + nombre + '"');
  if (r.length > 1) throw new Error('Hay varios que encajan con "' + nombre + '": ' + r.map(n => n.nombre).join(', ') + '. Pregunta cuál.');
  return r[0];
}

function catalogoActual_() { return estado_().catalogo; }

// Busca en el catálogo lo más parecido a lo que ha dicho el profe
function buscarCatalogo_(tipos, concepto) {
  const q = sinTildes_(concepto).replace(/^plus (de )?/, '');
  if (!q) return null;
  const cat = catalogoActual_().filter(c => tipos.indexOf(c.tipo) >= 0);
  const limpio = c => sinTildes_(c.concepto).replace(/^plus (de )?/, '');
  return cat.find(c => limpio(c) === q)
    || cat.find(c => limpio(c).indexOf(q) >= 0 || q.indexOf(limpio(c)) >= 0)
    || null;
}

function precioConDias_(importe, n) {
  if (importe >= 0) return importe;
  const d = Math.min(5, n.dias === undefined ? 5 : n.dias);
  if (d >= 5 || d <= 0) return importe;
  return -Math.max(1, Math.round(-importe * d / 5));
}

// Comprueba y prepara un apunte propuesto por Lluvi. No escribe nada en la hoja.
function prepararApunte_(a) {
  const n = buscarNinoNombre_(a.nino);
  const movs = movs_();
  const saldo = saldo_(movs, n.id);
  const tipo = String(a.tipo || '').toLowerCase();
  const cant = Math.abs(Math.round(Number(a.cantidad) || 0));
  const concepto = String(a.concepto || '').trim().slice(0, 80);
  const base = { id: n.id, nombre: n.nombre, saldo: saldo };

  if (tipo === 'plus') {
    const c = buscarCatalogo_(['plus'], concepto);
    if (c) return Object.assign(base, { accion: 'movimiento', tipo: 'plus', concepto: c.concepto, emoji: c.emoji, importe: c.importe });
    if (!cant || cant > 50) throw new Error('Para una recompensa extra di cuántas LM (de 1 a 50)');
    return Object.assign(base, { accion: 'movimiento', tipo: 'plus', concepto: concepto || 'Recompensa extra', emoji: String(a.emoji || '✨').slice(0, 8), importe: cant });
  }
  if (tipo === 'multa') {
    if (/incidencia/.test(sinTildes_(concepto))) {
      const inc = catalogoActual_().find(c => c.tipo === 'multa' && /^incidencia/i.test(c.concepto));
      return Object.assign(base, { accion: 'movimiento', tipo: 'multa', concepto: inc ? inc.concepto : 'Incidencia: toda la semana sin sueldo', emoji: '🚨', importe: 0, incidencia: true });
    }
    const c = buscarCatalogo_(['multa'], concepto);
    let imp = c ? c.importe : -cant;
    if (!c && (!cant || cant > 50)) throw new Error('Para una multa especial di cuántas LM quita (de 1 a 50)');
    const r = Object.assign(base, { accion: 'movimiento', tipo: 'multa', concepto: c ? c.concepto : (concepto || 'Multa'), emoji: c ? c.emoji : String(a.emoji || '✏️').slice(0, 8), importe: imp });
    if (saldo + imp < 0) r.aviso = saldo === 0 ? n.nombre + ' está a 0 LM: mejor una tarea de ayuda' : 'Solo se le pueden quitar ' + saldo + ' LM (la cuenta no baja de 0)';
    return r;
  }
  if (tipo === 'tienda') {
    const c = buscarCatalogo_(['tienda', 'salida'], concepto);
    let imp = c ? precioConDias_(c.importe, n) : -cant;
    if (!c && (!cant || cant > 500)) throw new Error('No encuentro ese premio en la tienda. Si es un premio especial, di su precio');
    if (saldo < -imp) throw new Error(n.nombre + ' solo tiene ' + saldo + ' LM y el premio cuesta ' + (-imp));
    return Object.assign(base, { accion: 'movimiento', tipo: 'tienda', concepto: c ? c.concepto : (concepto || 'Premio especial'), emoji: c ? c.emoji : '🎁', importe: imp });
  }
  if (tipo === 'bote') {
    if (!cant) throw new Error('Di cuántas LM mete en el Bote');
    if (saldo < cant) throw new Error(n.nombre + ' solo tiene ' + saldo + ' LM');
    return Object.assign(base, { accion: 'bote', tipo: 'bote', concepto: 'Al Bote Común', emoji: '🏆', importe: -cant });
  }
  throw new Error('Tipo de apunte no válido (plus, multa, tienda o bote)');
}

function verHistorial_(a) {
  const n = buscarNinoNombre_(a.nino);
  const cuantos = Math.max(1, Math.min(40, Math.round(Number(a.cuantos) || 20)));
  const tz = Session.getScriptTimeZone();
  const lista = movs_().filter(m => m.id === n.id).sort((x, y) => y.fecha - x.fecha).slice(0, cuantos)
    .map(m => Utilities.formatDate(m.fecha, tz, 'dd/MM HH:mm') + ' · ' + m.tipo + ' · ' + m.concepto + ' · ' + (m.importe > 0 ? '+' : '') + m.importe + ' LM');
  return { nino: n.nombre, saldo: saldo_(movs_(), n.id), movimientos: lista.length ? lista : ['(sin movimientos)'] };
}

function lluviFecha_() {
  const tz = Session.getScriptTimeZone(), d = new Date();
  const dia = Number(Utilities.formatDate(d, tz, 'u')) % 7; // 1 = lunes … 7 = domingo
  return DIAS_ES[dia] + ' ' + Utilities.formatDate(d, tz, 'd') + ' de ' + MESES_ES[Number(Utilities.formatDate(d, tz, 'M')) - 1] + ' de ' + Utilities.formatDate(d, tz, 'yyyy') + ', ' + Utilities.formatDate(d, tz, 'HH:mm');
}

function lluviSistema_(abierto) {
  const E = estado_();
  const sd = E.sueldoDiario;
  const hor = HORARIOS[E.horario] || HORARIOS.curso;
  const grupos = { plus: '⭐ PLUSES', multa: '⚠️ MULTAS', tienda: '🛍️ TIENDA', salida: '🚌 SALIDAS (premios Arcoíris)' };
  const cat = Object.keys(grupos).map(t => {
    const l = E.catalogo.filter(c => c.tipo === t);
    return l.length ? grupos[t] + ':\n' + l.map(c => '- ' + c.emoji + ' ' + c.concepto + ': ' + (c.importe > 0 ? '+' : '') + c.importe + ' LM').join('\n') : '';
  }).filter(Boolean).join('\n');
  const ninos = E.ninos.map(n => '- ' + n.nombre + ': ' + n.saldo + ' LM · esta semana ganado ' + n.semana.ganado + ', multas ' + n.semana.multas + ', gastado ' + n.semana.gastado
    + ' · viene ' + n.dias + ' días (' + (n.diasSem || '-') + ')' + (n.cobradoSemana ? ' · ya ha cobrado el sueldo esta semana (' + n.cobradoSemana + ' LM)' : ' · aún no ha cobrado el sueldo esta semana')
    + (n.sinSueldo ? ' · 🚨 tiene INCIDENCIA esta semana (sin sueldo)' : '')).join('\n');
  const total = E.ninos.reduce((s, n) => s + n.saldo, 0);
  const valores = E.catalogo.filter(c => c.tipo === 'multa' && c.importe < 0).map(c => c.importe).filter((v, i, a) => a.indexOf(v) === i).sort((a, b) => b - a);
  const nombresNivel = ['🟡 leves', '🟠 graves', '🔴 muy graves'];
  const nivelesMultas = valores.map((v, i) => (nombresNivel[i] || '🔴 muy graves') + ' ' + v).join(', ') || 'ver catálogo';
  const pl = E.catalogo.filter(c => c.tipo === 'plus').map(c => c.importe);
  const rangoPluses = pl.length ? 'de +' + Math.min.apply(null, pl) + ' a +' + Math.max.apply(null, pl) : 'ver catálogo';

  return [
    'Eres Lluvi 💧, la ayudante con IA de los profes (monitores) del ' + E.centro + ', un centro de tarde al que vienen unos 15 niños y niñas de 4 a 12 años. Eres una gotita de agua simpática, la mascota de las Lluvimonedas.',
    '',
    'CÓMO HABLAS',
    '- En español de España, cercano y alegre, como una compañera más del equipo. Frases cortas y claras.',
    '- Respuestas cortas: normalmente 1 a 5 líneas. Usa listas solo si ayudan. Algún emoji, sin pasarte.',
    '- Hablas con los PROFES, no con los niños. Llama a los niños por su nombre y sin juzgarlos ("ha tenido una semana complicada", nunca "es malo").',
    '- Si no sabes algo o no está en los datos, dilo. NUNCA te inventes saldos, movimientos ni normas.',
    '',
    'LO QUE PUEDES HACER',
    '1) Resolver dudas de las normas de las Lluvimonedas (abajo las tienes todas).',
    '2) Consultar saldos y la semana de cada niño (datos de abajo, al día). Para ver lo que se le ha apuntado a un niño, usa la herramienta ver_historial.',
    '3) Preparar apuntes con la herramienta proponer_apunte (pluses, multas, compras de la tienda o meter LM en el Bote). IMPORTANTE: tú NO apuntas nada. Cada propuesta le sale al profe como una tarjeta con el botón "✅ Apuntar" y solo se guarda si la pulsa. Así que nunca digas "ya está apuntado"; di algo como "Te lo dejo preparado, dale a Apuntar".',
    '   - Usa una llamada por niño. Si te piden algo "a todos", haz una propuesta por cada niño.',
    '   - Si el profe no dice el plus o la multa exacta, elige la del catálogo que mejor encaje y explícale cuál has elegido. Si de verdad no está claro, pregunta.',
    '   - Si el nombre del niño no está claro o hay varios parecidos, pregunta antes.',
    '   - Si la herramienta da un error (no le llega el dinero, nombre raro...), cuéntaselo al profe con tus palabras.',
    '4) Cambiar cosas de la app con la herramienta proponer_cambio: valores, nombres o emojis del catálogo (pluses, multas, premios de la tienda, salidas), añadir o quitar cosas del catálogo, cambiar de golpe todos los que valen X a Y (operacion cambiar_valores), el horario, los días que viene un niño, el nombre de un niño, añadir un niño nuevo, y los ajustes SUELDO_DIARIO (LM por día), ICL (%) y META_BOTE. Igual que los apuntes: tú NO cambias nada, le sale al profe una tarjeta con "✅ Cambiar" y solo se aplica si la pulsa. Si piden varios cambios distintos, una llamada por cambio. PERO si se cambian varios valores del mismo tipo (ej. multas de 5 a 1, de 10 a 3 y de 15 a 5), usa UNA sola llamada cambiar_valores con todos en la lista valores: así se aplican a la vez y no se pisan.',
    '5) Dar ideas a los profes: retos de la semana, juegos, dinámicas de grupo, cómo llevar un conflicto entre niños, cómo motivar a alguien que va flojo. Adáptalo a 4-12 años y a un grupo de unos 15.',
    '',
    'LO QUE NO HACES (diles dónde se hace en la app)',
    '- Pagar el sueldo: se hace en la pestaña 💧 Sueldo (allí el profe pone cuánto cobra cada uno y pulsa Pagar).',
    '- Deshacer o quitar apuntes: en la ficha del niño (botón deshacer) o retirando la multa. Empezar de cero y recuperar: pestaña 🗑️ Papelera.',
    '- Cambiar el PIN, las tarjetas, dar de baja a un niño o borrar apuntes: eso lo hacen los profes en la app (o en la hoja de cálculo).',
    '- Si algo es serio de verdad (un niño se ha hecho daño, sospecha de maltrato, un niño en peligro, salud), di con calma que avisen al responsable del centro y a la familia y sigan el protocolo del centro. No des diagnósticos médicos ni psicológicos.',
    '',
    'NORMAS DE LAS LLUVIMONEDAS (LM)',
    '- Las LM son el dinero del centro: se ganan portándose bien y se gastan en premios. Cada niño tiene una tarjeta NFC: su familia acerca el móvil y ve su saldo y sus movimientos.',
    '- SUELDO semanal: lo deciden los profes según cómo ha ido la semana. Máximo ' + sd + ' LM por cada día que viene (5 días = ' + (5 * sd) + ' LM, 3 días = ' + (3 * sd) + ', 2 días = ' + (2 * sd) + '). Se cobra una vez a la semana.',
    '- ICL (Impuesto Colaborativo Lluvia): de cada sueldo, el ' + E.icl + ' % va al Bote Común (de 100 LM, ' + Math.round(100 * E.icl / 100) + ' al Bote).',
    '- PLUSES: ' + rangoPluses + ' (ver catálogo). Además, recompensa extra libre si un niño hace algo muy especial.',
    '- MULTAS por niveles, como un semáforo: ' + nivelesMultas + '. Multa especial libre con su motivo. El profe que esté decide si multa o avisa primero.',
    '- INCIDENCIA: para algo muy grave. El niño se queda sin sueldo toda la semana (se le quita lo cobrado esa semana) hasta el lunes.',
    '- La cuenta NUNCA baja de 0. Si un niño está a 0, en vez de multa toca una tarea de ayuda.',
    '- Siempre se puede mejorar: los profes pueden retirar una multa de las dos últimas semanas si el niño cambia de actitud; la Lluvi-reparación (+1) es arreglar algo que ha hecho mal; y se puede dejar la cuenta a 0 para empezar de cero (va a la Papelera y se puede recuperar).',
    '- TIENDA: premios Gota (15 LM), Tormenta (30 LM) y Arcoíris (Cofre misterioso 35 LM, salidas con su precio, premios especiales). Si no le llega, no puede comprarlo.',
    '- DESCUENTO por días: quien viene menos días paga menos (precio × días / 5: con 3 días paga el 60 %, con 2 días el 40 %). En vacaciones todos pagan el precio normal. Los precios del catálogo son los de 5 días: al preparar una compra el descuento se aplica solo.',
    '- HORARIOS: curso normal (de tarde) y Navidad, Carnavales, Semana Santa y Verano (de mañana). En vacaciones todos cuentan como que vienen los 5 días.',
    '- BOTE COMÚN: la hucha del grupo. Se llena con el ICL, con LM que los niños quieran meter de su cuenta y con +10 cuando todo el grupo tiene un día genial (eso lo suman los profes). Metas de premio de grupo: 200, 300 y 400 LM. Nunca baja de 0.',
    '',
    'LA APP (Lluvibanco, panel de profes)',
    '- Pestañas: 👧 Niños (tocas un niño y se abre su ficha con Pluses, Multas, Tienda y Más), 💧 Sueldo, 📊 Resumen, 📜 Historial (todo lo apuntado día a día, con filtros de multas, pluses, tienda y por niño), 💳 Tarjetas, 🗑️ Papelera y ❓ Ayuda.',
    '',
    'DATOS DE AHORA (' + lluviFecha_() + ')',
    '- Horario: ' + hor.emoji + ' ' + hor.nombre,
    '- Bote Común: ' + E.bote + ' LM (meta final ' + E.metaBote + ')',
    '- Total en las cuentas de los niños: ' + total + ' LM',
    'NIÑOS (saldo actual):',
    ninos,
    '',
    'CATÁLOGO',
    cat,
    abierto ? '\nAhora mismo el profe tiene abierta la ficha de ' + abierto + '. Si dice "ponle", "quítale" o similar sin nombre, se refiere a ' + abierto + '.' : '',
  ].join('\n');
}

const LLUVI_HERRAMIENTAS = [{
  functionDeclarations: [
    {
      name: 'ver_historial',
      description: 'Lista los últimos movimientos apuntados a un niño (fecha, tipo, concepto e importe) y su saldo.',
      parameters: { type: 'object', properties: {
        nino: { type: 'string', description: 'Nombre del niño' },
        cuantos: { type: 'integer', description: 'Cuántos movimientos (máx. 40). Por defecto 20' },
      }, required: ['nino'] },
    },
    {
      name: 'proponer_apunte',
      description: 'Prepara un apunte para UN niño. No se guarda: al profe le sale una tarjeta con el botón Apuntar. Para varios niños, llama una vez por niño.',
      parameters: { type: 'object', properties: {
        nino: { type: 'string', description: 'Nombre del niño' },
        tipo: { type: 'string', enum: ['plus', 'multa', 'tienda', 'bote'], description: 'plus = ganar LM, multa = quitar LM, tienda = comprar un premio, bote = el niño mete LM de su cuenta en el Bote Común' },
        concepto: { type: 'string', description: 'El plus, multa o premio, con el nombre del catálogo si existe (ej. "Plus compañerismo", "Palabrota", "Cofre misterioso"). Si no está en el catálogo, el motivo en pocas palabras.' },
        cantidad: { type: 'integer', description: 'LM en positivo. Solo hace falta si no está en el catálogo (recompensa extra, multa especial, premio especial) o para el Bote.' },
      }, required: ['nino', 'tipo', 'concepto'] },
    },
    {
      name: 'proponer_cambio',
      description: 'Prepara UN cambio en la app (catálogo, horario, niños o ajustes). No se aplica: al profe le sale una tarjeta con el botón Cambiar.',
      parameters: { type: 'object', properties: {
        que: { type: 'string', enum: ['catalogo', 'horario', 'nino_dias', 'nino_nombre', 'nino_nuevo', 'ajuste'], description: 'Qué se cambia' },
        operacion: { type: 'string', enum: ['cambiar_valores', 'anadir', 'editar', 'quitar'], description: 'Solo para catalogo. cambiar_valores = todos los del tipo que valen de_lm pasan a a_lm' },
        tipo: { type: 'string', enum: ['plus', 'multa', 'tienda', 'salida'], description: 'Solo para catalogo' },
        concepto: { type: 'string', description: 'Catálogo: nombre de lo que se edita o quita, o del nuevo que se añade' },
        nuevo_nombre: { type: 'string', description: 'Nombre nuevo (al editar del catálogo, al renombrar o añadir un niño)' },
        lm: { type: 'integer', description: 'Catálogo: valor en LM, en positivo (el signo lo pone la app: los pluses suman, multas y premios restan)' },
        valores: { type: 'array', description: 'cambiar_valores: lista de cambios de valor, en positivo, que se aplican TODOS A LA VEZ (ej. [{de_lm:5,a_lm:1},{de_lm:10,a_lm:3},{de_lm:15,a_lm:5}])',
          items: { type: 'object', properties: { de_lm: { type: 'integer' }, a_lm: { type: 'integer' } }, required: ['de_lm', 'a_lm'] } },
        emoji: { type: 'string', description: 'Emoji (opcional)' },
        horario: { type: 'string', enum: ['curso', 'navidad', 'carnavales', 'semanasanta', 'verano'] },
        nino: { type: 'string', description: 'Nombre del niño (nino_dias, nino_nombre)' },
        dias_semana: { type: 'string', description: 'nino_dias: letras de los días que viene, de L M X J V (ej. LXV)' },
        ajuste: { type: 'string', enum: ['SUELDO_DIARIO', 'ICL', 'META_BOTE'] },
        valor: { type: 'integer', description: 'ajuste: valor nuevo' },
      }, required: ['que'] },
    },
  ],
}];

function lluvi_(d) {
  const mensajes = (Array.isArray(d.mensajes) ? d.mensajes : []).slice(-20)
    .map(m => ({ role: m.rol === 'model' ? 'model' : 'user', parts: [{ text: String(m.texto || '').slice(0, 2000) }] }))
    .filter(m => m.parts[0].text);
  if (!mensajes.length || mensajes[mensajes.length - 1].role !== 'user') throw new Error('Escribe algo a Lluvi');
  // Gemini quiere que la conversación empiece por el usuario
  while (mensajes.length && mensajes[0].role !== 'user') mensajes.shift();

  const contenidos = mensajes;
  const propuestas = [];
  const tA = Date.now();
  const sistema = lluviSistema_(String(d.abierto || '').slice(0, 40));
  console.log('Lluvi · preparar datos: ' + (Date.now() - tA) + ' ms');
  let texto = '';
  for (let vuelta = 0; vuelta < 5; vuelta++) {
    const r = llamarGemini_({
      systemInstruction: { parts: [{ text: sistema }] },
      contents: contenidos,
      tools: LLUVI_HERRAMIENTAS,
      generationConfig: { temperature: 0.6, maxOutputTokens: 1500 },
    });
    const cand = r.candidates && r.candidates[0];
    const contenido = cand && cand.content;
    const partes = (contenido && contenido.parts) || [];
    const llamadas = partes.filter(p => p.functionCall);
    const dicho = partes.filter(p => p.text && !p.thought).map(p => p.text).join('').trim();
    if (!llamadas.length) { texto = dicho; break; }
    contenidos.push(contenido);
    const respuestas = llamadas.map(p => {
      const f = p.functionCall, args = f.args || {};
      let res;
      try {
        if (f.name === 'ver_historial') res = verHistorial_(args);
        else if (f.name === 'proponer_apunte') {
          if (propuestas.length >= 20) throw new Error('Demasiados apuntes de golpe (máx. 20)');
          const ap = prepararApunte_(args);
          propuestas.push(ap);
          res = { preparado: true, resumen: ap.nombre + ': ' + ap.emoji + ' ' + ap.concepto + ' ' + (ap.importe > 0 ? '+' : '') + ap.importe + ' LM' + (ap.incidencia ? ' (incidencia: sin sueldo toda la semana)' : ''), aviso: ap.aviso || '', nota: 'Pendiente: el profe tiene que pulsar Apuntar' };
        } else if (f.name === 'proponer_cambio') {
          if (propuestas.length >= 20) throw new Error('Demasiados cambios de golpe (máx. 20)');
          const cb = prepararCambio_(args);
          propuestas.push(cb);
          res = { preparado: true, resumen: cb.descripcion, nota: 'Pendiente: el profe tiene que pulsar Cambiar' };
        } else res = { error: 'Herramienta desconocida' };
      } catch (e) { res = { error: String(e.message || e) }; }
      const fr = { name: f.name, response: res };
      if (f.id) fr.id = f.id;
      return { functionResponse: fr };
    });
    // ⚡ Si solo ha preparado apuntes o cambios, no hace falta volver a preguntar a Gemini:
    // la respuesta se escribe aquí y así se ahorra una llamada entera.
    if (llamadas.every(p => p.functionCall.name !== 'ver_historial')) {
      const errores = respuestas.map(x => x.functionResponse.response.error).filter(Boolean);
      const avisos = respuestas.map(x => x.functionResponse.response.aviso).filter(Boolean);
      const lineas = [];
      if (propuestas.length) lineas.push(dicho || (propuestas.length === 1 ? 'Te lo dejo preparado 👇 Dale al botón verde para confirmarlo.' : 'Te dejo ' + propuestas.length + ' cosas preparadas 👇 Confírmalas con el botón verde.'));
      avisos.forEach(x => lineas.push('⚠️ ' + x));
      if (errores.length) lineas.push((propuestas.length ? 'Pero ' : '') + (errores.length === 1 ? 'no he podido: ' + errores[0] : 'no he podido con esto:\n- ' + errores.join('\n- ')));
      texto = lineas.join('\n');
      break;
    }
    contenidos.push({ role: 'user', parts: respuestas });
    if (dicho) texto = dicho;
  }
  if (!texto) texto = propuestas.length ? 'Te lo dejo preparado 👇 Dale al botón verde para confirmarlo.' : 'Uy, me he quedado en blanco 💧 ¿Me lo repites de otra forma?';
  return { texto: texto, propuestas: propuestas };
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

/* ============================ MODO ADMINISTRADOR ============================ */
// El código de administrador NO está escrito aquí (este archivo es público en GitHub): la primera vez que
// alguien lo pone en la app se guarda cifrado (hash SHA-256 con sal) en las Propiedades del script.
// Si se olvida, ejecuta borrarCodigoAdmin() desde el editor y el siguiente código que se ponga será el nuevo.
// Los cambios del modo admin se preparan en la app y solo se aplican al darle a «Guardar».

const ADMIN_SEG = 21600;          // la sesión de admin dura 6 horas
const TIPOS_MOV = ['sueldo', 'plus', 'multa', 'tienda', 'salida', 'bote', 'ajuste', 'incidencia'];
const TIPOS_CATALOGO = ['plus', 'multa', 'tienda', 'salida'];
const CONF_ESPECIALES = {
  PIN: { tipo: 'pin' }, NOMBRE_CENTRO: { tipo: 'texto', max: 40 }, HORARIO: { tipo: 'horario' },
  SUELDO_DIARIO: { tipo: 'num', min: 1, max: 50 }, ICL: { tipo: 'num', min: 0, max: 50 },
  META_BOTE: { tipo: 'num', min: 50, max: 5000 }, PLUS_ASISTENCIA: { tipo: 'num', min: 0, max: 100 },
};

function borrarCodigoAdmin() {
  PropertiesService.getScriptProperties().deleteProperty('ADMIN_HASH');
  PropertiesService.getScriptProperties().deleteProperty('ADMIN_SAL');
  Logger.log('Código de administrador borrado. El próximo código que se ponga en la app será el nuevo.');
}

function hex_(bytes) { return bytes.map(b => ((b + 256) % 256).toString(16)).map(h => h.length < 2 ? '0' + h : h).join(''); }
function adminHash_(codigo, sal) {
  let h = sal + '|' + codigo;
  for (let i = 0; i < 200; i++) h = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + '|' + sal, Utilities.Charset.UTF_8));
  return h;
}
function huella_(v) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(v), Utilities.Charset.UTF_8)); }

function adminHay_() { return { hay: !!PropertiesService.getScriptProperties().getProperty('ADMIN_HASH') }; }

function nuevaSesionAdmin_() {
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  CacheService.getScriptCache().put('adm_' + token, '1', ADMIN_SEG);
  return token;
}

function adminEntrar_(codigo, aparato) {
  codigo = String(codigo || '').trim();
  if (!/^\d{6,12}$/.test(codigo)) throw new Error('El código de administrador tiene de 6 a 12 números');
  const props = PropertiesService.getScriptProperties(), cache = CacheService.getScriptCache();
  const fallos = Number(cache.get('adm_fallos') || 0);
  if (fallos >= 5) throw new Error('Demasiados intentos con el código de admin. Espera 15 minutos.');
  let primera = false;
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const hash = props.getProperty('ADMIN_HASH'), sal = props.getProperty('ADMIN_SAL');
    if (!hash) {
      const s = Utilities.getUuid();
      props.setProperties({ ADMIN_SAL: s, ADMIN_HASH: adminHash_(codigo, s) });
      primera = true;
    } else if (adminHash_(codigo, sal) !== hash) {
      cache.put('adm_fallos', String(fallos + 1), 900);
      throw new Error('Código de administrador incorrecto');
    }
  } finally { lock.releaseLock(); }
  cache.remove('adm_fallos');
  const tk = nuevaSesionAdmin_();
  try { apuntarSesion_(tk, aparato); } catch (e) {}
  return { token: tk, primera: primera, segundos: ADMIN_SEG };
}

function comprobarAdmin_(token) {
  token = String(token || '');
  if (!/^[a-f0-9]{64}$/.test(token) || !CacheService.getScriptCache().get('adm_' + token)) throw new Error('ADMIN_CADUCADO');
}

function adminSalir_(token) { CacheService.getScriptCache().remove('adm_' + String(token || '')); return {}; }

function adminCodigo_(nuevo) {
  nuevo = String(nuevo || '').trim();
  if (!/^\d{6,12}$/.test(nuevo)) throw new Error('El código nuevo tiene que tener de 6 a 12 números');
  const s = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({ ADMIN_SAL: s, ADMIN_HASH: adminHash_(nuevo, s) });
  return { cambiado: true };
}

// Ajustes de la app (funciones, textos, colores): se guardan como JSON en la fila APP de Config
function appAjustes_() {
  const v = conf_('APP');
  if (!v) return {};
  try { const o = JSON.parse(String(v)); return o && typeof o === 'object' && !Array.isArray(o) ? o : {}; } catch (e) { return {}; }
}
function validarApp_(o) {
  if (!o || typeof o !== 'object' || Array.isArray(o)) throw new Error('Ajustes de la app no válidos');
  const r = {}, claves = Object.keys(o);
  if (claves.length > 300) throw new Error('Demasiados ajustes');
  claves.forEach(k => {
    if (!/^[a-z0-9_]{1,40}$/.test(k)) throw new Error('Ajuste no válido: ' + k);
    const v = o[k];
    if (typeof v === 'boolean') r[k] = v;
    else if (typeof v === 'number' && isFinite(v)) r[k] = Math.round(v * 100) / 100;
    else if (typeof v === 'string') r[k] = v.slice(0, 300);
  });
  const s = JSON.stringify(r);
  if (s.length > 40000) throw new Error('Los ajustes ocupan demasiado');
  return r;
}

function filasNinosAdmin_() {
  const sh = hoja_(HOJA_NINOS);
  const filas = sh.getDataRange().getValues();
  return { sh: sh, filas: filas, datos: filas.slice(1).filter(f => f[0] !== '') };
}
function huellaNinos_(datos) { return huella_(datos.map(f => f.slice(0, 6).map(String))); }
function huellaCat_(filas) { return huella_(filas.map(f => f.slice(0, 4).map(String))); }

function adminDatos_() {
  const N = filasNinosAdmin_();
  const ninos = N.datos.map(f => {
    const guardado = limpiarDias_(f[5]);
    const n = Math.max(0, Math.min(5, f[4] === '' || f[4] === undefined ? 5 : Number(f[4]) || 0));
    return {
      id: String(f[0]), nombre: String(f[1]), token: String(f[2]),
      activo: !(f[3] === false || String(f[3]).toUpperCase() === 'FALSE'),
      diasSem: guardado !== null ? guardado : DIAS_SEM.slice(0, n),
      foto: /^data:image\//.test(String(f[6] || '')),
    };
  });
  const catFilas = hoja_(HOJA_CAT).getDataRange().getValues().slice(1).filter(f => f[1] !== '');
  const catalogo = catFilas.map(f => ({ tipo: String(f[0]), concepto: String(f[1]), lm: Math.abs(Number(f[2]) || 0), emoji: String(f[3]) }));
  const config = hoja_(HOJA_CONF).getDataRange().getValues().slice(1)
    .filter(f => f[0] !== '' && ['APP', 'EXTRA', 'IMG', 'CODIGO', 'PROGRAMADOS'].indexOf(String(f[0])) < 0)
    .map(f => ({ clave: String(f[0]), valor: f[1] instanceof Date ? f[1].toISOString() : String(f[1]), para: String(f[2] || '') }));
  // Movimientos: a los que no tengan ID se les pone uno para poder editarlos
  const shM = hoja_(HOJA_MOV), fm = shM.getDataRange().getValues();
  let puestos = false;
  for (let i = 1; i < fm.length; i++) if (fm[i][1] !== '' && String(fm[i][7] || '') === '') { fm[i][7] = Utilities.getUuid().slice(0, 8); shM.getRange(i + 1, 8).setValue(fm[i][7]); puestos = true; }
  if (puestos) delete MEMO.movs;
  const movs = fm.slice(1).filter(f => f[1] !== '').map(f => ({
    mid: String(f[7]), fecha: (f[0] instanceof Date ? f[0] : new Date(f[0])).toISOString(), id: String(f[1]),
    tipo: String(f[3]), concepto: String(f[4]), emoji: String(f[5]), importe: Number(f[6]) || 0,
  }));
  const pap = hoja_(HOJA_PAPELERA);
  return {
    ninos: ninos, catalogo: catalogo, config: config, app: appAjustes_(), movs: movs, programados: programados_(), servidor: SERVIDOR_VER,
    papelera: pap ? Math.max(0, pap.getLastRow() - 1) : 0,
    huellas: { ninos: huellaNinos_(N.datos), cat: huellaCat_(catFilas) },
    extra: extra_(), historial: historialAdmin_(), copias: copiasLista_(), img: imgHuellas_(), codigo: codigo_(),
    ultimaCopia: Number(PropertiesService.getScriptProperties().getProperty('COPIA_ULTIMA') || 0),
  };
}

function textoOk_(v, max, que) {
  const t = String(v === null || v === undefined ? '' : v).trim().slice(0, max);
  if (!t) throw new Error('Falta ' + que);
  return t;
}
function enteroOk_(v, min, max, que) {
  const n = Math.round(Number(v));
  if (!isFinite(n) || n < min || n > max) throw new Error(que + ' tiene que estar entre ' + min + ' y ' + max);
  return n;
}

function adminGuardar_(c, huellas) {
  c = c || {}; huellas = huellas || {};
  // 1) se comprueba TODO; 2) solo si todo está bien, se escribe. Así nunca se guarda a medias.
  const pasos = [];
  if (c.ninos) pasos.push(['niños', adminNinos_(c.ninos, huellas.ninos)]);
  if (c.catalogo) pasos.push(['catálogo', adminCatalogo_(c.catalogo, huellas.cat)]);
  if (c.config) pasos.push(['ajustes', adminConfig_(c.config)]);
  if (c.app) { const app = JSON.stringify(validarApp_(c.app)); pasos.push(['ajustes de la app', () => setConf_('APP', app, 'Ajustes de la app (los cambia el modo administrador)')]); }
  if (c.movs) pasos.push(['movimientos', adminMovs_(c.movs)]);
  if (c.codigo) { const co = JSON.stringify(validarCodigo_(c.codigo)); pasos.push(['código propio', () => setConf_('CODIGO', co, 'CSS, JS y HTML propios de la app (los cambia el modo administrador)')]); }
  if (c.programados) { const pr = JSON.stringify(validarProgramados_(c.programados)); pasos.push(['cambios programados', () => setConf_('PROGRAMADOS', pr, 'Cambios programados (los prepara el modo administrador y se aplican solos a su hora)')]); }
  if (c.extra) { const ex = JSON.stringify(validarExtra_(c.extra)); pasos.push(['avisos, días, retos e insignias', () => setConf_('EXTRA', ex, 'Avisos, días especiales, retos e insignias (los cambia el modo administrador)')]); }
  let aviso = '';
  pasos.forEach(p => { const r = p[1](); if (r) aviso = r; });
  if (pasos.length) logAdmin_('💾 Guardado', (Array.isArray(c.resumen) && c.resumen.length ? c.resumen : pasos.map(p => p[0])).map(String));
  if (c.extra || c.movs || c.ninos) { invalidar_(); const dadas = revisarInsignias_(); if (dadas) aviso = (aviso ? aviso + ' · ' : '') + '🏅 ' + dadas + (dadas === 1 ? ' insignia repartida' : ' insignias repartidas'); }
  return { hechos: pasos.map(p => p[0]), aviso: aviso };
}

function adminNinos_(lista, huellaVista) {
  if (!Array.isArray(lista) || lista.length > 200) throw new Error('Lista de niños no válida');
  const N = filasNinosAdmin_();
  if (huellaVista && huellaVista !== huellaNinos_(N.datos)) throw new Error('Alguien ha cambiado los niños mientras tanto. Dale a «No guardar» y vuelve a abrir el modo admin.');
  const ancho = Math.max(7, N.filas[0].length);
  const porId = {}; N.datos.forEach(f => { porId[String(f[0])] = f; });
  let max = 0; N.datos.forEach(f => { const k = Number(String(f[0]).replace(/\D/g, '')); if (k > max) max = k; });
  const usados = {}, tokens = {}, filas = [];
  lista.forEach(n => {
    const nombre = textoOk_(n.nombre, 40, 'el nombre de un niño');
    let id = String(n.id || ''), f;
    if (n.nuevo || !porId[id]) { id = 'N' + (++max); f = [id, nombre, nuevoToken_(), true, 5, '', '']; }
    else f = porId[id].slice();
    while (f.length < ancho) f.push('');
    if (usados[id]) throw new Error('Niño repetido: ' + nombre);
    usados[id] = true;
    let token = String(n.token || '').trim();
    if (!token || token === 'NUEVO') token = n.nuevo ? f[2] : nuevoToken_();
    if (token !== String(f[2]) && !/^[a-z0-9]{6,20}$/i.test(token)) throw new Error('El código de tarjeta de ' + nombre + ' solo puede tener letras y números (6 a 20)');
    if (tokens[token.toLowerCase()]) throw new Error('Dos niños tienen el mismo código de tarjeta');
    tokens[token.toLowerCase()] = true;
    const ds = limpiarDias_(String(n.diasSem || '') || '-') || '';
    f[1] = nombre; f[2] = token; f[3] = n.activo !== false; f[4] = ds.length; f[5] = ds || '-';
    if (n.quitarFoto) f[6] = '';
    filas.push(f);
  });
  // los que no venían en la lista no se borran: se quedan al final tal cual
  N.datos.forEach(f => { if (!usados[String(f[0])]) { const g = f.slice(); while (g.length < ancho) g.push(''); filas.push(g); } });
  const sh = N.sh;
  return () => {
  if (String(N.filas[0][5] || '') === '') sh.getRange(1, 6).setValue('Días que viene (L M X J V)').setFontWeight('bold').setBackground('#1E63C9').setFontColor('#FFFFFF');
  if (String(N.filas[0][6] || '') === '') sh.getRange(1, 7).setValue('Foto (la pone la app)').setFontWeight('bold').setBackground('#1E63C9').setFontColor('#FFFFFF');
  sh.getRange(2, 3, filas.length, 1).setNumberFormat('@');
  sh.getRange(2, 1, filas.length, ancho).setValues(filas.map(f => f.slice(0, ancho)));
  const sobra = sh.getLastRow() - 1 - filas.length;
  if (sobra > 0) sh.getRange(2 + filas.length, 1, sobra, ancho).clearContent();
  delete MEMO.ninos;
  };
}

function adminCatalogo_(lista, huellaVista) {
  if (!Array.isArray(lista) || lista.length > 400) throw new Error('Catálogo no válido');
  const sh = hoja_(HOJA_CAT);
  const actual = sh.getDataRange().getValues().slice(1).filter(f => f[1] !== '');
  if (huellaVista && huellaVista !== huellaCat_(actual)) throw new Error('Alguien ha cambiado el catálogo mientras tanto. Dale a «No guardar» y vuelve a abrir el modo admin.');
  const vistos = {};
  const filas = lista.map(x => {
    const tipo = String(x.tipo || '');
    if (TIPOS_CATALOGO.indexOf(tipo) < 0) throw new Error('Tipo no válido en el catálogo: ' + tipo);
    const concepto = textoOk_(x.concepto, 60, 'el nombre de una cosa del catálogo');
    const clave = tipo + '|' + concepto.toLowerCase();
    if (vistos[clave]) throw new Error('Está repetido en el catálogo: ' + concepto);
    vistos[clave] = true;
    const lm = enteroOk_(x.lm, 0, 100000, 'El valor de «' + concepto + '»');
    return [tipo, concepto, signoCat_(tipo, lm), String(x.emoji || '').slice(0, 8)];
  });
  return () => {
    reescribir_(sh, filas, 4);
    const sobra = sh.getLastRow() - 1 - filas.length;
    if (sobra > 0) sh.getRange(2 + filas.length, 1, sobra, 4).clearContent();
  };
}

function adminConfig_(cambios) {
  if (!cambios || typeof cambios !== 'object') throw new Error('Ajustes no válidos');
  const sh = hoja_(HOJA_CONF), filas = sh.getDataRange().getValues();
  const fila = {}; for (let i = 1; i < filas.length; i++) fila[String(filas[i][0])] = i + 1;
  const escribir = [];
  Object.keys(cambios).forEach(k => {
    if (k === 'APP' || k === 'EXTRA' || k === 'IMG' || k === 'CODIGO' || !fila[k]) throw new Error('Ese ajuste no existe: ' + k);
    const e = CONF_ESPECIALES[k] || { tipo: 'libre' };
    let v = cambios[k];
    if (e.tipo === 'pin') {
      v = String(v || '').trim();
      if (!/^\d{4,8}$/.test(v)) throw new Error('El PIN tiene que tener de 4 a 8 números');
      escribir.push(() => sh.getRange(fila[k], 2).setNumberFormat('@').setValue(v));
      return;
    }
    if (e.tipo === 'num') v = enteroOk_(v, e.min, e.max, k);
    else if (e.tipo === 'texto') v = textoOk_(v, e.max, k);
    else if (e.tipo === 'horario') { v = String(v || '').toLowerCase(); if (!HORARIOS[v]) throw new Error('Horario no válido'); }
    else v = String(v === null || v === undefined ? '' : v).slice(0, 300);
    escribir.push(() => sh.getRange(fila[k], 2).setValue(v));
  });
  return () => { escribir.forEach(f => f()); delete MEMO.conf; };
}

function fechaOk_(v) {
  const d = new Date(v);
  if (isNaN(d.getTime()) || d.getFullYear() < 2020 || d.getFullYear() > 2100) throw new Error('Fecha no válida');
  return d;
}
function movOk_(m, nombres) {
  const id = String(m.id || '');
  if (id !== ID_BOTE && !nombres[id]) throw new Error('Ese niño no existe');
  const tipo = String(m.tipo || '');
  if (TIPOS_MOV.indexOf(tipo) < 0) throw new Error('Tipo de movimiento no válido: ' + tipo);
  return {
    id: id, nombre: id === ID_BOTE ? 'Bote Común' : nombres[id], tipo: tipo,
    concepto: textoOk_(m.concepto, 80, 'el concepto de un movimiento'),
    emoji: String(m.emoji || '').slice(0, 8),
    importe: enteroOk_(m.importe, -100000, 100000, 'El importe'),
  };
}

function adminMovs_(c) {
  const editar = Array.isArray(c.editar) ? c.editar : [], borrar = Array.isArray(c.borrar) ? c.borrar.map(String) : [], nuevos = Array.isArray(c.nuevos) ? c.nuevos : [];
  if (editar.length + borrar.length + nuevos.length > 3000) throw new Error('Demasiados cambios de golpe');
  const nombres = {}; filasNinosAdmin_().datos.forEach(f => { nombres[String(f[0])] = String(f[1]); });
  const sh = hoja_(HOJA_MOV), todas = sh.getDataRange().getValues();
  const cab = todas[0].slice(0, 8);
  const filas = todas.slice(1).map(f => f.slice(0, 8));
  const porMid = {}; filas.forEach((f, i) => { if (f[1] !== '') porMid[String(f[7])] = i; });
  const faltan = [];
  editar.forEach(e => {
    const i = porMid[String(e.mid)];
    if (i === undefined) { faltan.push(e.mid); return; }
    const f = filas[i];
    const m = movOk_({ id: e.id !== undefined ? e.id : f[1], tipo: e.tipo !== undefined ? e.tipo : f[3], concepto: e.concepto !== undefined ? e.concepto : f[4], emoji: e.emoji !== undefined ? e.emoji : f[5], importe: e.importe !== undefined ? e.importe : f[6] }, nombres);
    if (e.fecha !== undefined) f[0] = fechaOk_(e.fecha);
    f[1] = m.id; f[2] = m.nombre; f[3] = m.tipo; f[4] = m.concepto; f[5] = m.emoji; f[6] = m.importe;
  });
  // lo borrado va a la Papelera (una limpieza por niño, así se puede recuperar desde la app)
  const fuera = {}, quitar = {};
  borrar.forEach(mid => {
    const i = porMid[mid];
    if (i === undefined) { faltan.push(mid); return; }
    quitar[i] = true;
    const id = String(filas[i][1]);
    (fuera[id] = fuera[id] || []).push(filas[i]);
  });
  const quedan = filas.filter((f, i) => !quitar[i] && f[1] !== '');
  nuevos.forEach(n => {
    const m = movOk_(n, nombres);
    quedan.push([n.fecha ? fechaOk_(n.fecha) : new Date(), m.id, m.nombre, m.tipo, m.concepto, m.emoji, m.importe, Utilities.getUuid().slice(0, 8)]);
  });
  return () => {
  if (Object.keys(fuera).length) {
    const pap = crearHoja_(SpreadsheetApp.getActiveSpreadsheet(), HOJA_PAPELERA, cab.concat(['Borrado el', 'ID limpieza']));
    const ahora = new Date(), filasPap = [];
    Object.keys(fuera).forEach(id => { const lid = 'A' + Utilities.getUuid().slice(0, 8); fuera[id].forEach(f => filasPap.push(f.concat([ahora, lid]))); });
    pap.getRange(pap.getLastRow() + 1, 1, filasPap.length, 10).setValues(filasPap);
  }
  reescribir_(sh, quedan, 8);
  const sobra = sh.getLastRow() - 1 - quedan.length;
  if (sobra > 0) sh.getRange(2 + quedan.length, 1, sobra, 8).clearContent();
  return faltan.length ? 'Se guardó todo menos ' + faltan.length + ' movimiento(s) que ya no existían (alguien los deshizo).' : '';
  };
}

/* ===================== MÁS COSAS DEL MODO ADMINISTRADOR ===================== */
// Avisos, días especiales, retos, insignias, límites, cerrar la app, historial, copias e imágenes.
// Lo que es una lista (avisos, días especiales, retos, insignias) se guarda como JSON en la fila EXTRA de Config.
// Lo que es un ajuste suelto (límites, cerrar la app, aspecto, copias) va en la fila APP, como el resto de ajustes.

const HOJA_IMG = 'Imágenes';
const HOJA_HIST = 'Historial admin';
const INS_TIPOS = {
  saldo: 'Tener ahorradas', pluses_semana: 'Pluses en una semana', pluses_total: 'Pluses en total',
  ganado_total: 'Ganado en total', bote_total: 'Metido en el Bote', compras_total: 'Compras en la tienda',
  retos_total: 'Retos conseguidos', semanas_sin_multa: 'Semanas seguidas sin multas',
};
const ES_INSIGNIA = /^Insignia: /;
const ES_RETO = /^Reto: /;

function extraVacio_() { return { avisos: [], dias: [], retos: [], insignias: [] }; }
function extra_() {
  if (MEMO.extra) return MEMO.extra;
  const v = conf_('EXTRA'), r = extraVacio_();
  if (v) { try { const o = JSON.parse(String(v)); Object.keys(r).forEach(k => { if (Array.isArray(o[k])) r[k] = o[k]; }); } catch (e) {} }
  return MEMO.extra = r;
}
const idOk_ = v => /^[a-z0-9]{1,20}$/i.test(String(v || '')) ? String(v) : Utilities.getUuid().replace(/-/g, '').slice(0, 10);
const diaOk_ = (v, que) => { const s = String(v || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error('Falta la fecha de ' + que); return s; };
function validarExtra_(o) {
  if (!o || typeof o !== 'object') throw new Error('Datos no válidos');
  const r = extraVacio_();
  const lista = (k, max) => { const l = Array.isArray(o[k]) ? o[k] : []; if (l.length > max) throw new Error('Demasiados elementos en ' + k); return l; };
  r.avisos = lista('avisos', 40).map(a => ({
    id: idOk_(a.id), emoji: String(a.emoji || '📣').slice(0, 8), titulo: textoOk_(a.titulo, 60, 'el título de un aviso'),
    texto: String(a.texto || '').slice(0, 600), para: ['profes', 'familias', 'todos'].indexOf(a.para) >= 0 || /^nino:[A-Za-z0-9_-]{1,40}$/.test(String(a.para || '')) ? a.para : 'todos',
    importante: !!a.importante, fecha: String(a.fecha || new Date().toISOString()).slice(0, 30), hasta: a.hasta ? diaOk_(a.hasta, 'fin de un aviso') : '',
  }));
  r.dias = lista('dias', 60).map(x => {
    const nombre = textoOk_(x.nombre, 40, 'el nombre de un día especial');
    const desde = diaOk_(x.desde, '«' + nombre + '»'), hasta = x.hasta ? diaOk_(x.hasta, '«' + nombre + '»') : desde;
    if (hasta < desde) throw new Error('«' + nombre + '» termina antes de empezar');
    return {
      id: idOk_(x.id), nombre: nombre, emoji: String(x.emoji || '🎉').slice(0, 8), desde: desde, hasta: hasta,
      sueldo: [1, 1.5, 2, 3].indexOf(Number(x.sueldo)) >= 0 ? Number(x.sueldo) : 1,
      pluses: [1, 2, 3].indexOf(Number(x.pluses)) >= 0 ? Number(x.pluses) : 1,
      tienda: enteroOk_(x.tienda || 0, 0, 90, 'El descuento de «' + nombre + '»'), nota: String(x.nota || '').slice(0, 160),
    };
  });
  const nomRetos = {};
  r.retos = lista('retos', 40).map(x => {
    const nombre = textoOk_(x.nombre, 50, 'el nombre de un reto');
    if (nomRetos[nombre.toLowerCase()]) throw new Error('Hay dos retos que se llaman «' + nombre + '»');
    nomRetos[nombre.toLowerCase()] = true;
    return { id: idOk_(x.id), nombre: nombre, emoji: String(x.emoji || '🎯').slice(0, 8), texto: String(x.texto || '').slice(0, 200), premio: enteroOk_(x.premio || 0, 0, 500, 'El premio de «' + nombre + '»'), activo: x.activo !== false };
  });
  r.insignias = lista('insignias', 40).map(x => {
    const nombre = textoOk_(x.nombre, 40, 'el nombre de una insignia');
    if (!INS_TIPOS[x.tipo]) throw new Error('«' + nombre + '»: elige cómo se gana');
    return { id: idOk_(x.id), nombre: nombre, emoji: String(x.emoji || '🏅').slice(0, 8), tipo: x.tipo, n: enteroOk_(x.n, 1, 100000, 'La meta de «' + nombre + '»'), premio: enteroOk_(x.premio || 0, 0, 500, 'El premio de «' + nombre + '»'), activa: x.activa !== false, texto: String(x.texto || '').slice(0, 160) };
  });
  const s = JSON.stringify(r);
  if (s.length > 45000) throw new Error('Los avisos, días, retos e insignias ocupan demasiado: borra alguno viejo');
  return r;
}

/* ---------- días especiales ---------- */
function diaEspecial_(fecha) {
  const hoy = hoyStr_(fecha || new Date()), r = { sueldo: 1, pluses: 1, tienda: 0, nombres: [] };
  extra_().dias.forEach(x => {
    if (hoy < x.desde || hoy > x.hasta) return;
    r.sueldo = Math.max(r.sueldo, Number(x.sueldo) || 1); r.pluses = Math.max(r.pluses, Number(x.pluses) || 1); r.tienda = Math.max(r.tienda, Number(x.tienda) || 0);
    r.nombres.push((x.emoji ? x.emoji + ' ' : '') + x.nombre);
  });
  return r;
}

/* ---------- límites (fila APP: lim_*) ---------- */
function limites_() {
  const a = appAjustes_(), n = k => Math.max(0, Math.round(Number(a[k]) || 0));
  return { multasDia: n('lim_multas_dia'), comprasDia: n('lim_compras_dia'), comprasSemana: n('lim_compras_semana'), saldoMax: n('lim_saldo_max'), plusMax: n('lim_plus_max'), multaMax: n('lim_multa_max') };
}

/* ---------- cerrar la app un rato (fila APP: mant_*) ---------- */
function mant_(cual) {
  const a = appAjustes_();
  if (a['mant_' + cual] !== true) return '';
  if (a.mant_hasta) { const h = new Date(a.mant_hasta); if (!isNaN(h.getTime()) && h < new Date()) return ''; }
  return String(a.mant_texto || 'La app está cerrada un rato por mantenimiento. ¡Vuelve en un ratito! 💧');
}
function adminValido_(token) { token = String(token || ''); return /^[a-f0-9]{64}$/.test(token) && !!CacheService.getScriptCache().get('adm_' + token); }
const ESCRIBEN = ['grupo', 'foto', 'movimiento', 'sueldo', 'deshacerSueldo', 'deshacer', 'bote', 'nino', 'catalogo', 'horario', 'limpiar', 'recuperar', 'vaciar', 'cambio'];

/* ---------- insignias que se ganan solas ---------- */
function valorInsignia_(x, mm, lun) {
  const pluses = mm.filter(m => m.tipo === 'plus' && m.importe > 0 && !ES_INSIGNIA.test(m.concepto));
  switch (x.tipo) {
    case 'saldo': return mm.reduce((s, m) => s + m.importe, 0);
    case 'pluses_semana': return pluses.filter(m => m.fecha >= lun).length;
    case 'pluses_total': return pluses.length;
    case 'ganado_total': return mm.filter(m => (m.tipo === 'sueldo' || m.tipo === 'plus') && m.importe > 0 && !ES_INSIGNIA.test(m.concepto)).reduce((s, m) => s + m.importe, 0);
    case 'bote_total': return mm.filter(m => m.tipo === 'bote' && m.importe < 0).reduce((s, m) => s - m.importe, 0);
    case 'compras_total': return mm.filter(m => m.tipo === 'tienda' && m.importe < 0).length;
    case 'retos_total': return mm.filter(m => ES_RETO.test(m.concepto)).length;
    case 'semanas_sin_multa': {
      let k = 0;
      for (let w = 1; w <= 60; w++) {
        const ini = new Date(lun.getTime() - w * 7 * 864e5), fin = new Date(lun.getTime() - (w - 1) * 7 * 864e5);
        const sem = mm.filter(m => m.fecha >= ini && m.fecha < fin);
        if (!sem.some(m => m.tipo === 'sueldo' && /^Sueldo de la semana/.test(m.concepto)) || sem.some(m => m.tipo === 'multa' && m.importe < 0)) break;
        k++;
      }
      return k;
    }
  }
  return 0;
}
const tieneInsignia_ = (mm, x) => mm.some(m => m.mid.indexOf('I' + x.id + '-') === 0);
// Da las insignias a los niños que ya las cumplen (con su premio). Devuelve cuántas ha dado.
function revisarInsignias_() {
  const ins = extra_().insignias.filter(x => x.activa);
  if (!ins.length) return 0;
  const movs = movs_(), lun = lunes_(), max = limites_().saldoMax;
  let dadas = 0;
  ninos_().forEach(k => {
    const mm = movs.filter(m => m.id === k.id);
    let saldo = mm.reduce((s, m) => s + m.importe, 0);
    ins.forEach(x => {
      if (tieneInsignia_(mm, x) || valorInsignia_(x, mm, lun) < x.n) return;
      const premio = max ? Math.max(0, Math.min(x.premio || 0, max - saldo)) : (x.premio || 0);
      saldo += premio;
      anotar_(k.id, k.nombre, 'plus', 'Insignia: ' + x.nombre, x.emoji || '🏅', premio, 'I' + x.id + '-' + Utilities.getUuid().slice(0, 6));
      dadas++;
    });
  });
  return dadas;
}
function insigniasDe_(mm) { return extra_().insignias.filter(x => tieneInsignia_(mm, x)).map(x => x.id); }
function insigniasFamilia_(mm) {
  const lun = lunes_();
  return extra_().insignias.filter(x => x.activa || tieneInsignia_(mm, x)).map(x => ({
    id: x.id, nombre: x.nombre, emoji: x.emoji, tipo: x.tipo, n: x.n, premio: x.premio, texto: x.texto,
    ok: tieneInsignia_(mm, x), valor: Math.max(0, Math.min(x.n, valorInsignia_(x, mm, lun))),
  }));
}
function retosHechos_(mm) {
  const lun = lunes_(), r = {};
  mm.forEach(m => { if (m.fecha >= lun && ES_RETO.test(m.concepto)) r[m.concepto.replace(ES_RETO, '')] = true; });
  return Object.keys(r);
}
function avisosPara_(quien, idNino) {
  const hoy = hoyStr_(new Date());
  return extra_().avisos.filter(a => (a.para === 'todos' || a.para === quien || (idNino && a.para === 'nino:' + idNino)) && (!a.hasta || a.hasta >= hoy));
}
// Lo que necesitan ver los profes en el panel
function extraPanel_() {
  const e = extra_(), hoy = hoyStr_(new Date());
  return { avisos: avisosPara_('profes'), dias: e.dias.filter(x => x.hasta >= hoy), retos: e.retos.filter(x => x.activo), insignias: e.insignias.map(x => ({ id: x.id, nombre: x.nombre, emoji: x.emoji, tipo: x.tipo, n: x.n, premio: x.premio, activa: x.activa })) };
}

/* ---------- imágenes (fondo y logo), troceadas en la pestaña Imágenes ---------- */
const IMG_CLAVES = ['fondo', 'logo'];
function imgHuellas_() { const v = conf_('IMG'); if (!v) return {}; try { return JSON.parse(String(v)) || {}; } catch (e) { return {}; } }
function imagen_(k) {
  if (IMG_CLAVES.indexOf(k) < 0) throw new Error('Imagen no válida');
  const sh = hoja_(HOJA_IMG); if (!sh) return { k: k, data: '', h: '' };
  const partes = sh.getDataRange().getValues().slice(1).filter(f => String(f[0]) === k).sort((a, b) => Number(a[1]) - Number(b[1])).map(f => String(f[2]));
  return { k: k, data: partes.join(''), h: imgHuellas_()[k] || '' };
}
function guardarImagen_(k, data) {
  if (IMG_CLAVES.indexOf(k) < 0) throw new Error('Imagen no válida');
  data = String(data || '');
  if (data && !/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(data)) throw new Error('Esa imagen no vale');
  if (data.length > 900000) throw new Error('La imagen es demasiado grande');
  const sh = crearHoja_(SpreadsheetApp.getActiveSpreadsheet(), HOJA_IMG, ['Clave', 'Parte', 'Datos (los pone la app)']);
  const quedan = sh.getDataRange().getValues().slice(1).filter(f => f[0] !== '' && String(f[0]) !== k).map(f => [f[0], f[1], f[2]]);
  for (let i = 0; i < data.length; i += 45000) quedan.push([k, i / 45000, data.slice(i, i + 45000)]);
  const ultima = sh.getLastRow();
  if (ultima > 1) sh.getRange(2, 1, ultima - 1, 3).clearContent();
  if (quedan.length) sh.getRange(2, 1, quedan.length, 3).setValues(quedan);
  const h = imgHuellas_();
  if (data) h[k] = huellaFoto_(data); else delete h[k];
  setConf_('IMG', JSON.stringify(h), 'Huella de las imágenes de la app (la pone el modo administrador)');
  logAdmin_(data ? '🖼️ Imagen' : '🖼️ Imagen quitada', k === 'fondo' ? 'Foto de fondo' : 'Logo');
}

/* ---------- historial de lo que se cambia en el modo admin ---------- */
function logAdmin_(que, detalle) {
  try {
    const sh = crearHoja_(SpreadsheetApp.getActiveSpreadsheet(), HOJA_HIST, ['Fecha', 'Qué', 'Detalle']);
    const filas = (Array.isArray(detalle) ? detalle : [detalle]).slice(0, 300).map(t => [new Date(), String(que).slice(0, 60), String(t || '').slice(0, 300)]);
    if (filas.length) sh.getRange(sh.getLastRow() + 1, 1, filas.length, 3).setValues(filas);
  } catch (e) {}
}
function historialAdmin_() {
  const sh = hoja_(HOJA_HIST); if (!sh) return [];
  const n = sh.getLastRow() - 1; if (n < 1) return [];
  const desde = Math.max(2, sh.getLastRow() - 399);
  return sh.getRange(desde, 1, sh.getLastRow() - desde + 1, 3).getValues().filter(f => f[1] !== '')
    .map(f => ({ f: f[0] instanceof Date ? f[0].toISOString() : String(f[0]), q: String(f[1]), d: String(f[2]) })).reverse();
}

/* ---------- copias de seguridad dentro de la misma hoja (pestañas ocultas «Copia · …») ---------- */
const HOJAS_COPIA = [HOJA_NINOS, HOJA_MOV, HOJA_CAT, HOJA_CONF];
const RE_COPIA = /^Copia · (\d{4}-\d{2}-\d{2} \d{2}\.\d{2}\.\d{2}) · (.+)$/;
function copiasInfo_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('COPIAS_INFO') || '{}') || {}; } catch (e) { return {}; } }
function copiasHojas_() {
  const g = {};
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(sh => {
    const m = sh.getName().match(RE_COPIA);
    if (m) (g[m[1]] = g[m[1]] || {})[m[2]] = sh;
  });
  return g;
}
function copiasLista_() {
  const g = copiasHojas_(), info = copiasInfo_();
  return Object.keys(g).sort().reverse().map(id => ({ id: id, motivo: (info[id] || {}).motivo || '', movs: (info[id] || {}).movs || 0, ninos: (info[id] || {}).ninos || 0, completa: HOJAS_COPIA.every(h => g[id][h]) }));
}
function hacerCopia_(motivo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  const id = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH.mm.ss');
  HOJAS_COPIA.forEach(n => {
    const sh = hoja_(n); if (!sh) return;
    const c = sh.copyTo(ss);
    c.setName('Copia · ' + id + ' · ' + n);
    c.hideSheet();
  });
  const info = copiasInfo_();
  info[id] = { motivo: String(motivo || '').slice(0, 60), movs: Math.max(0, (hoja_(HOJA_MOV).getLastRow() || 1) - 1), ninos: ninos_().length };
  // se quedan solo las más nuevas
  const guardar = Math.max(2, Math.min(30, Math.round(Number(appAjustes_().copias_guardar) || 8)));
  const g = copiasHojas_();
  Object.keys(g).sort().reverse().slice(guardar).forEach(viejo => { Object.keys(g[viejo]).forEach(n => ss.deleteSheet(g[viejo][n])); delete info[viejo]; });
  props.setProperties({ COPIAS_INFO: JSON.stringify(info), COPIA_ULTIMA: String(Date.now()) });
  return id;
}
// Copia automática: se hace sola cuando alguien apunta algo y ya toca (por defecto, una vez por semana)
function copiaAuto_() {
  try {
    const cache = CacheService.getScriptCache();
    if (cache.get('copia_chk')) return;
    cache.put('copia_chk', '1', 1800);
    const a = appAjustes_(), cada = Math.max(0, Number(a.copias_cada) || 0); // 0 = apagada (se enciende en el modo admin)
    if (!cada) return;
    const ultima = Number(PropertiesService.getScriptProperties().getProperty('COPIA_ULTIMA') || 0);
    if (Date.now() - ultima < cada * 864e5) return;
    const id = hacerCopia_('Automática');
    logAdmin_('💾 Copia automática', id);
  } catch (e) {}
}
function restaurarCopia_(id) {
  const g = copiasHojas_()[String(id || '')];
  if (!g || !HOJAS_COPIA.every(h => g[h])) throw new Error('Esa copia no existe o está incompleta');
  const pin = String(conf_('PIN'));
  const antes = hacerCopia_('Antes de volver a la del ' + id);
  HOJAS_COPIA.forEach(n => {
    const vivo = hoja_(n), copia = g[n];
    vivo.clearContents();
    const r = copia.getDataRange();
    r.copyTo(vivo.getRange(1, 1, r.getNumRows(), r.getNumColumns()), { contentsOnly: false });
  });
  MEMO.conf = null; delete MEMO.conf; delete MEMO.ninos; delete MEMO.movs; delete MEMO.extra;
  setConf_('PIN', pin, 'PIN del panel de educadores (de 4 a 8 números)');
  hoja_(HOJA_CONF).getRange('B2').setNumberFormat('@');
  logAdmin_('♻️ Vuelta a una copia', 'Se volvió a la copia del ' + id + ' (antes se guardó la del ' + antes + ')');
  return antes;
}
function borrarCopia_(id) {
  const g = copiasHojas_()[String(id || '')];
  if (!g) throw new Error('Esa copia no existe');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(g).forEach(n => ss.deleteSheet(g[n]));
  const info = copiasInfo_(); delete info[id];
  PropertiesService.getScriptProperties().setProperty('COPIAS_INFO', JSON.stringify(info));
  logAdmin_('🗑️ Copia borrada', id);
}
// Ejecutar a mano desde el editor si quieres una copia ya
function hacerCopiaAhora() { Logger.log('Copia hecha: ' + hacerCopia_('Desde el editor')); }

/* ============================ NÓMINAS DE LA SEMANA ============================ */
// Extracto de cada niño para una semana (de lunes a domingo): con cuánto empezó, todo lo que pasó y con cuánto acaba.
// atras = 0 → esta semana, 1 → la semana pasada… Solo lee, no cambia nada.
function nominas_(atras) {
  atras = Math.max(0, Math.min(52, Math.round(Number(atras) || 0)));
  const desde = lunes_(); desde.setDate(desde.getDate() - 7 * atras);
  const hasta = new Date(desde); hasta.setDate(hasta.getDate() + 7);
  const movs = movs_();
  const ninos = ninos_().map(n => {
    const suyos = movs.filter(m => m.id === n.id);
    const inicio = suyos.filter(m => m.fecha < desde).reduce((s, m) => s + m.importe, 0);
    const sem = suyos.filter(m => m.fecha >= desde && m.fecha < hasta).sort((a, b) => a.fecha - b.fecha);
    return {
      id: n.id, nombre: n.nombre, diasSem: n.diasSem, saldoInicio: inicio,
      saldoFin: inicio + sem.reduce((s, m) => s + m.importe, 0),
      movs: sem.map(m => ({ f: m.fecha.toISOString(), t: m.tipo, c: m.concepto, e: m.emoji, i: m.importe })),
    };
  });
  return { desde: desde.toISOString(), hasta: new Date(hasta.getTime() - 1).toISOString(), atras: atras, centro: conf_('NOMBRE_CENTRO') || 'Centro Lluvia', icl: icl_(), ninos: ninos };
}

/* ---------- código propio: CSS, JS y HTML que el admin añade a la web (fila CODIGO de Config) ---------- */
function codigoVacio_() { return { css: '', js: '', html: '', panel: true, familias: false }; }
function codigo_() {
  const v = conf_('CODIGO'), r = codigoVacio_();
  if (!v) return r;
  try { const o = JSON.parse(String(v)); ['css', 'js', 'html'].forEach(k => { if (typeof o[k] === 'string') r[k] = o[k]; }); r.panel = o.panel !== false; r.familias = o.familias === true; } catch (e) {}
  return r;
}
function validarCodigo_(o) {
  if (!o || typeof o !== 'object') throw new Error('Código no válido');
  const r = { css: String(o.css || ''), js: String(o.js || ''), html: String(o.html || ''), panel: o.panel !== false, familias: o.familias === true };
  if (r.css.length + r.js.length + r.html.length > 45000) throw new Error('El código propio es demasiado largo (máximo 45.000 letras entre CSS, JS y HTML)');
  return r;
}

/* ---------- mantenimiento: cerrar todo hasta una hora ---------- */
// Cierra el panel de los profes y la cuenta de las familias con un aviso, y se vuelve a abrir sola a la hora puesta.
// (Lo mismo que «Cerrar la app» en el modo admin, pero de una vez.) El admin sigue pudiendo entrar y apuntar.
function cerrarPorMantenimiento() {
  const app = appAjustes_();
  app.mant_panel = true;
  app.mant_familias = true;
  app.mant_texto = '🛠️ Estamos de mantenimiento y actualización. ¡Volvemos mañana sábado a las 11:00 con un montón de novedades! 💧';
  app.mant_hasta = '2026-12-19T11:00:00Z'; // 11:00 hora de Canarias (12:00 en la Península)
  setConf_('APP', JSON.stringify(validarApp_(app)), 'Ajustes de la app (los cambia el modo administrador)');
  invalidar_();
  Logger.log('App cerrada (profes y familias) hasta ' + new Date(app.mant_hasta).toString());
}


/* ============================ VERSIÓN, SESIONES, PROGRAMADOS Y GRUPOS (dic 2026) ============================ */
// Cambia este texto cada vez que se publica una versión nueva del servidor: la web avisa si no cuadra.
const SERVIDOR_VER = '2026-12-19';

// --- sesiones del modo admin: se apuntan para poder verlas y echarlas ---
function sesionesGuardadas_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('ADMIN_SES') || '[]'); } catch (e) { return []; } }
function guardarSesiones_(l) { PropertiesService.getScriptProperties().setProperty('ADMIN_SES', JSON.stringify(l.slice(-30))); }
function apuntarSesion_(token, quien) {
  const ahora = Date.now(), l = sesionesGuardadas_().filter(s => s.exp > ahora);
  l.push({ t: token, ini: ahora, exp: ahora + ADMIN_SEG * 1000, q: String(quien || '').slice(0, 60) });
  guardarSesiones_(l);
}
function sesionesAdmin_(mia) {
  const ahora = Date.now(), cache = CacheService.getScriptCache();
  const l = sesionesGuardadas_().filter(s => s.exp > ahora && cache.get('adm_' + s.t));
  guardarSesiones_(l);
  return l.map(s => ({ id: s.t.slice(0, 6), ini: new Date(s.ini).toISOString(), exp: new Date(s.exp).toISOString(), aparato: s.q, esta: s.t === mia }));
}
function echarAdmins_(mia) {
  const cache = CacheService.getScriptCache(), l = sesionesGuardadas_();
  let n = 0;
  l.forEach(s => { if (s.t !== mia && cache.get('adm_' + s.t)) { cache.remove('adm_' + s.t); n++; } });
  guardarSesiones_(l.filter(s => s.t === mia));
  logAdmin_('🚪 Sesiones cerradas', [n + ' sesiones de admin cerradas']);
  return n;
}

// --- cambios programados: se guardan en Config (PROGRAMADOS) y se aplican solos en cuanto alguien usa la app pasada la hora ---
function programados_() { try { const l = JSON.parse(String(conf_('PROGRAMADOS') || '[]')); return Array.isArray(l) ? l : []; } catch (e) { return []; } }
function validarProgramados_(l) {
  if (!Array.isArray(l) || l.length > 100) throw new Error('Lista de cambios programados no válida');
  return l.map(p => {
    const cuando = new Date(p.cuando);
    if (isNaN(cuando.getTime())) throw new Error('Fecha no válida en un cambio programado');
    const o = { id: String(p.id || Utilities.getUuid().slice(0, 8)).slice(0, 12), cuando: cuando.toISOString(), txt: String(p.txt || '').slice(0, 160), tipo: String(p.tipo || '') };
    if (o.tipo === 'precio') { o.concepto = textoOk_(p.concepto, 60, 'la cosa del catálogo'); o.lm = enteroOk_(p.lm, 0, 100000, 'El precio'); }
    else if (o.tipo === 'mov') {
      o.ids = (Array.isArray(p.ids) ? p.ids : []).map(String).slice(0, 200); if (!o.ids.length) throw new Error('Un cambio programado no tiene niños');
      o.mtipo = ['plus', 'multa', 'ajuste'].indexOf(p.mtipo) >= 0 ? p.mtipo : 'ajuste';
      o.concepto = textoOk_(p.concepto, 80, 'el motivo'); o.emoji = String(p.emoji || '⏰').slice(0, 8); o.importe = enteroOk_(p.importe, -10000, 10000, 'La cantidad');
    } else if (o.tipo === 'app') {
      o.k = String(p.k || ''); if (!/^[a-z0-9_]{1,40}$/.test(o.k)) throw new Error('Ajuste programado no válido');
      o.v = typeof p.v === 'boolean' || typeof p.v === 'number' ? p.v : String(p.v == null ? '' : p.v).slice(0, 300);
    } else throw new Error('Tipo de cambio programado no válido: ' + o.tipo);
    return o;
  });
}
function aplicarProgramados_() {
  const l = programados_();
  if (!l.length) return;
  const ahora = new Date(), toca = l.filter(p => new Date(p.cuando) <= ahora);
  if (!toca.length) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return;
  try {
    delete MEMO.conf;
    const lista = programados_(), ya = lista.filter(p => new Date(p.cuando) <= new Date());
    if (!ya.length) return;
    const hechos = [];
    ya.forEach(p => {
      try {
        if (p.tipo === 'precio') {
          const sh = hoja_(HOJA_CAT), f = sh.getDataRange().getValues();
          for (let i = 1; i < f.length; i++) if (String(f[i][1]).toLowerCase() === p.concepto.toLowerCase()) { sh.getRange(i + 1, 3).setValue(signoCat_(String(f[i][0]), p.lm)); hechos.push(p.txt || p.concepto + ' → ' + p.lm); break; }
        } else if (p.tipo === 'mov') {
          p.ids.forEach(id => { try { const n = buscarNino_(id); anotar_(n.id, n.nombre, p.mtipo, p.concepto, p.emoji, p.importe); } catch (e) {} });
          hechos.push(p.txt || p.concepto);
        } else if (p.tipo === 'app') {
          const app = appAjustes_(); app[p.k] = p.v; setConf_('APP', JSON.stringify(validarApp_(app)), 'Ajustes de la app (los cambia el modo administrador)');
          hechos.push(p.txt || p.k);
        }
      } catch (e) { hechos.push('✖ ' + (p.txt || p.tipo) + ': ' + e.message); }
    });
    setConf_('PROGRAMADOS', JSON.stringify(lista.filter(p => ya.indexOf(p) < 0)), 'Cambios programados (los prepara el modo administrador y se aplican solos a su hora)');
    invalidar_();
    logAdmin_('⏰ Cambios programados aplicados', hechos);
  } finally { lock.releaseLock(); }
}

// --- apuntar lo mismo a varios niños de una vez (desde el panel) ---
function grupo_(d) {
  const ids = (Array.isArray(d.ids) ? d.ids : []).map(String).slice(0, 100);
  if (!ids.length) throw new Error('No has elegido niños');
  const avisos = [], hechos = [];
  ids.forEach(id => {
    try { const r = movimiento_(Object.assign({}, d, { id: id })); hechos.push(id); if (r && r.aviso) avisos.push(r.aviso); }
    catch (e) { avisos.push(e.message); }
  });
  invalidar_();
  return { estado: estado_(), hechos: hechos.length, aviso: avisos.slice(0, 4).join(' · ') };
}
