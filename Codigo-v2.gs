/**
 * GIMNASIO UPCN SANTA FE - Servidor v2 (Google Apps Script)
 * Control de ingreso por DNI con usuarios, claves, bloqueo por intentos,
 * registro de cambios y avisos por correo.
 *
 * Todos los derechos reservados. Este código es propiedad de su autor y no puede
 * copiarse, modificarse ni redistribuirse sin autorización escrita.
 *
 * La planilla de Google es la base de datos: hojas "Alumnos", "Ingresos" y "Auditoría".
 * Los usuarios y sus claves NO están en la planilla: se guardan aparte, dentro del script.
 */

var TZ = 'America/Argentina/Buenos_Aires';
var ID_PLANILLA = '';   // Dejar vacío si el script está DENTRO de la planilla. Si es un proyecto aparte, pegar acá el ID de la planilla.

var HOJA_ALUMNOS = 'Alumnos';
var HOJA_INGRESOS = 'Ingresos';
var HOJA_AUDIT = 'Auditoría';
var COLS = ['DNI', 'Apellido', 'Nombre', 'N° de socio', 'Afiliado', 'Mes de pago', 'Teléfono', 'Email', 'Fecha de nacimiento', 'Observaciones'];
var COLS_ING = ['Fecha', 'Hora', 'DNI', 'Apellido', 'Nombre', 'N° de socio', 'Resultado', 'Equipo'];
var COLS_AUD = ['Fecha', 'Hora', 'Usuario', 'Acción', 'Detalle'];
var RES_TXT = {pagado: 'AL DÍA', impago: 'IMPAGO', no_encontrado: 'NO REGISTRADO'};
var RES_KEY = {'AL DÍA': 'pagado', 'IMPAGO': 'impago', 'NO REGISTRADO': 'no_encontrado'};

var MAX_INTENTOS = 5;            // intentos de clave fallidos antes de bloquear
var BLOQUEO_SEG = 900;           // duración del bloqueo (15 min)
var SESION_ADMIN_SEG = 1800;     // la sesión de administración vence a los 30 min sin uso
var SESION_KIOSK_DIAS = 30;      // la sesión del equipo de recepción dura 30 días
var NF_MAX = 20;                 // DNI inexistentes permitidos cada 10 min (frena el rastreo de DNI)
var NF_VENTANA_MS = 600000;
var MIN_CLAVE = 8;

/* ============ INSTALACIÓN (se ejecuta una sola vez a mano) ============ */
function configurar() {
  var ss = ssBase_();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('SS_ID', ss.getId());

  var a = ss.getSheetByName(HOJA_ALUMNOS);
  if (!a) {
    var hojas = ss.getSheets();
    if (hojas.length === 1 && hojas[0].getLastRow() === 0) { a = hojas[0]; a.setName(HOJA_ALUMNOS); }
    else a = ss.insertSheet(HOJA_ALUMNOS);
  }
  var ing = ss.getSheetByName(HOJA_INGRESOS) || ss.insertSheet(HOJA_INGRESOS);
  var aud = ss.getSheetByName(HOJA_AUDIT) || ss.insertSheet(HOJA_AUDIT);
  prepararHoja_(a, COLS, '#0F3F6B');
  prepararHoja_(ing, COLS_ING, '#3F9ACF');
  prepararHoja_(aud, COLS_AUD, '#D3293C');

  var dueno = '';
  try { dueno = Session.getEffectiveUser().getEmail(); } catch (e) {}
  if (!props.getProperty('AVISOS') && dueno) props.setProperty('AVISOS', dueno);

  var us = leerUsuarios_();
  var creado = false;
  if (Object.keys(us).length === 0) {
    var temp = claveTemporal_();
    us['admin'] = nuevoUsuario_('Administrador', 'admin', temp, true);
    guardarUsuarios_(us);
    creado = true;
    Logger.log('==============================================');
    Logger.log('USUARIO: admin');
    Logger.log('CLAVE TEMPORAL: ' + temp);
    Logger.log('(el sistema te pide cambiarla la primera vez que entres)');
    Logger.log('==============================================');
    avisar_('Instalación completa', 'El sistema quedó instalado.\n\nUsuario: admin\nClave temporal: ' + temp + '\n\nAl entrar por primera vez el sistema te pide elegir una clave nueva.');
  }

  var hay = false, t = ScriptApp.getProjectTriggers();
  for (var i = 0; i < t.length; i++) if (t[i].getHandlerFunction() === 'resumenDiario') hay = true;
  if (!hay) ScriptApp.newTrigger('resumenDiario').timeBased().everyDays(1).atHour(21).inTimezone(TZ).create();

  Logger.log(creado ? 'Listo. Se creó el usuario "admin" (ver arriba la clave temporal).' : 'Listo. Planilla verificada (los usuarios existentes no se tocaron).');
}

function ssBase_() {
  var ss = ID_PLANILLA ? SpreadsheetApp.openById(ID_PLANILLA) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No encuentro la planilla. Si el script es un proyecto aparte, pegá el ID de la planilla en ID_PLANILLA (arriba de todo).');
  return ss;
}

function prepararHoja_(sh, cols, color) {
  sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setFontColor('#FFFFFF').setBackground(color);
  sh.setFrozenRows(1);
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), cols.length).setNumberFormat('@');
}

/* ============ ENTRADA WEB ============ */
function doGet() {
  return salida_({ok: true, sistema: 'Gimnasio UPCN Santa Fe'});
}

function doPost(e) {
  var res;
  try {
    var p = JSON.parse(e.postData.contents);
    res = manejar_(p);
  } catch (err) {
    res = {ok: false, error: 'Error del servidor: ' + err};
  }
  return salida_(res);
}

function salida_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function manejar_(p) {
  var a = String(p.accion || '');
  if (a === 'ping') return {ok: true, mes: mesActual_()};
  if (a === 'login') return login_(p);

  var s = sesion_(p.token);
  if (!s) return {ok: false, auth: false, error: 'Sesión vencida. Volvé a iniciar sesión.'};
  if (a === 'logout') return logout_(p.token, s);
  if (a === 'cambiarClave') return conLock_(function () { return cambiarClave_(s, p); });
  if (s.user.c) return {ok: false, debeCambiar: true, error: 'Tenés que elegir una clave nueva antes de continuar.'};

  if (a === 'ingreso') return conLock_(function () { return ingreso_(p.dni, s); });

  // Todo lo demás es solo para administración (token de administración + rol admin)
  var admin = (String(p.token).charAt(0) === 'a' && s.rol === 'admin');
  var soloAdmin = {listar: 1, guardar: 1, pago: 1, borrar: 1, importar: 1, ficha: 1, ingresos: 1, auditoria: 1,
    usuarios: 1, usuarioGuardar: 1, avisosGet: 1, avisosSet: 1, resumenAhora: 1};
  if (!soloAdmin[a]) return {ok: false, error: 'Acción desconocida'};
  if (!admin) return {ok: false, forbidden: true, error: 'No tenés permisos para esta acción.'};

  switch (a) {
    case 'listar': return {ok: true, socios: publicos_(leerAlumnos_().socios), mes: mesActual_()};
    case 'guardar': return conLock_(function () { return guardar_(p, s); });
    case 'pago': return conLock_(function () { return pago_(p, s); });
    case 'borrar': return conLock_(function () { return borrar_(p, s); });
    case 'importar': return conLock_(function () { return importar_(p, s); });
    case 'ficha': return ficha_(p.dni);
    case 'ingresos': return ingresos_(p);
    case 'auditoria': return auditoria_();
    case 'usuarios': return usuarios_();
    case 'usuarioGuardar': return conLock_(function () { return usuarioGuardar_(p, s); });
    case 'avisosGet': return {ok: true, avisos: PropertiesService.getScriptProperties().getProperty('AVISOS') || ''};
    case 'avisosSet': return conLock_(function () { return avisosSet_(p, s); });
    case 'resumenAhora': return conLock_(function () { return resumen_(true); });
  }
  return {ok: false, error: 'Acción desconocida'};
}

function conLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/* ============ UTILIDADES ============ */
function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (!id) throw new Error('Falta ejecutar la función "configurar" una vez.');
  return SpreadsheetApp.openById(id);
}
function hojaAlumnos_() { return ss_().getSheetByName(HOJA_ALUMNOS); }
function hojaIngresos_() { return ss_().getSheetByName(HOJA_INGRESOS); }
function hojaAudit_() { return ss_().getSheetByName(HOJA_AUDIT); }
function mesActual_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM'); }
function ahoraTxt_() {
  var d = new Date();
  return {f: Utilities.formatDate(d, TZ, 'yyyy-MM-dd'), h: Utilities.formatDate(d, TZ, 'HH:mm:ss')};
}

function limpiar_(v) {
  return String(v === null || v === undefined ? '' : v).replace(/\D/g, '');
}
function txt_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'dd/MM/yyyy');
  return String(v).trim();
}
function esAfiliado_(v) {
  var n = String(v === null || v === undefined ? '' : v).toLowerCase().trim();
  if (n === '') return true;
  if (/^(no|n|0|false|falso)$/.test(n) || /^no\b/.test(n) || /particular|externo/.test(n)) return false;
  return true;
}
function mes_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM');
  var s = String(v === null || v === undefined ? '' : v).trim();
  var m = /^(\d{4})-(\d{1,2})/.exec(s);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2);
  m = /^(\d{1,2})[\/\-.](\d{4})$/.exec(s);
  if (m) return m[2] + '-' + ('0' + m[1]).slice(-2);
  return '';
}
function fechaIso_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v === null || v === undefined ? '' : v).trim();
}
function horaTxt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'HH:mm:ss');
  return String(v === null || v === undefined ? '' : v).trim();
}
function unir_(a, b) {
  var o = {}, k;
  for (k in a) o[k] = a[k];
  for (k in b) o[k] = b[k];
  return o;
}
function asegurar_(sh, filas, cols) {
  if (sh.getMaxRows() < filas) sh.insertRowsAfter(sh.getMaxRows(), filas - sh.getMaxRows() + 200);
  if (sh.getMaxColumns() < cols) sh.insertColumnsAfter(sh.getMaxColumns(), cols - sh.getMaxColumns());
}
function nombreCompleto_(s) { return s.apellido + ', ' + s.nombre + ' (DNI ' + s.dni + ')'; }

/* ============ USUARIOS, CLAVES Y SESIONES ============ */
function leerUsuarios_() {
  var raw = PropertiesService.getScriptProperties().getProperty('USUARIOS');
  try { return raw ? JSON.parse(raw) : {}; } catch (e) { return {}; }
}
function guardarUsuarios_(u) {
  PropertiesService.getScriptProperties().setProperty('USUARIOS', JSON.stringify(u));
}
function normUsuario_(v) {
  return String(v === null || v === undefined ? '' : v).toLowerCase().trim();
}
function usuarioValido_(u) { return /^[a-z0-9._-]{3,30}$/.test(u); }
function bytesAHex_(bytes) {
  var o = '';
  for (var i = 0; i < bytes.length; i++) { var b = bytes[i]; if (b < 0) b += 256; o += ('0' + b.toString(16)).slice(-2); }
  return o;
}
function hash_(clave, sal) {
  var h = sal + '|' + clave;
  for (var i = 0; i < 50; i++) h = bytesAHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + sal, Utilities.Charset.UTF_8));
  return h;
}
function nuevoUsuario_(nombre, rol, clave, debeCambiar) {
  var sal = Utilities.getUuid().replace(/-/g, '');
  return {n: nombre, r: rol, s: sal, h: hash_(clave, sal), a: true, c: !!debeCambiar};
}
function claveTemporal_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 12);
}
function claveValida_(clave, usuario) {
  if (String(clave).length < MIN_CLAVE) return 'La clave debe tener al menos ' + MIN_CLAVE + ' caracteres.';
  if (normUsuario_(clave) === usuario) return 'La clave no puede ser igual al usuario.';
  return '';
}

function tokenOk_(t) { return typeof t === 'string' && /^[ak]\.[0-9a-f]{64}$/.test(t); }

function crearSesion_(usuario, tipo) {
  var token = (tipo === 'admin' ? 'a.' : 'k.') + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var props = PropertiesService.getScriptProperties();
  if (tipo === 'admin') {
    CacheService.getScriptCache().put('S_' + token, usuario, SESION_ADMIN_SEG);
  } else {
    var ahora = Date.now(), todas = props.getProperties();
    for (var k in todas) {
      if (k.indexOf('S_k.') === 0) { try { if (JSON.parse(todas[k]).e < ahora) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); } }
    }
    props.setProperty('S_' + token, JSON.stringify({u: usuario, e: ahora + SESION_KIOSK_DIAS * 86400000}));
  }
  return token;
}

function sesion_(token) {
  if (!tokenOk_(token)) return null;
  var usuario = null;
  if (token.charAt(0) === 'a') {
    usuario = CacheService.getScriptCache().get('S_' + token);
    if (usuario) CacheService.getScriptCache().put('S_' + token, usuario, SESION_ADMIN_SEG);   // se renueva con el uso
  } else {
    var raw = PropertiesService.getScriptProperties().getProperty('S_' + token);
    if (raw) { try { var o = JSON.parse(raw); if (o.e > Date.now()) usuario = o.u; } catch (e) {} }
  }
  if (!usuario) return null;
  var us = leerUsuarios_(), x = us[usuario];
  if (!x || !x.a) return null;
  if (token.charAt(0) === 'a' && x.r !== 'admin') return null;
  return {usuario: usuario, rol: x.r, user: x};
}

function logout_(token, s) {
  if (token.charAt(0) === 'a') CacheService.getScriptCache().remove('S_' + token);
  else PropertiesService.getScriptProperties().deleteProperty('S_' + token);
  return {ok: true};
}

function login_(p) {
  var u = normUsuario_(p.usuario), clave = String(p.clave === undefined || p.clave === null ? '' : p.clave);
  var tipo = p.tipo === 'admin' ? 'admin' : 'kiosk';
  if (!u || !clave) return {ok: false, error: 'Ingresá usuario y clave.'};
  var cache = CacheService.getScriptCache(), kf = 'F_' + u;
  var fallos = parseInt(cache.get(kf) || '0', 10);
  if (fallos >= MAX_INTENTOS) return {ok: false, bloqueado: true, error: 'Usuario bloqueado por intentos fallidos. Esperá 15 minutos.'};
  var us = leerUsuarios_(), x = us[u];
  var ok = !!(x && x.a && x.h === hash_(clave, x.s));
  if (!ok) {
    Utilities.sleep(700);
    fallos++;
    cache.put(kf, String(fallos), BLOQUEO_SEG);
    conLock_(function () { auditar_(u || '?', 'Intento de ingreso fallido', 'Clave o usuario incorrectos (' + tipo + ', intento ' + fallos + ' de ' + MAX_INTENTOS + ').', fallos >= MAX_INTENTOS); });
    if (fallos >= MAX_INTENTOS) return {ok: false, bloqueado: true, error: 'Usuario bloqueado por intentos fallidos. Esperá 15 minutos.'};
    return {ok: false, error: 'Usuario o clave incorrectos.'};
  }
  cache.remove(kf);
  if (tipo === 'admin' && x.r !== 'admin') return {ok: false, error: 'Ese usuario no tiene permisos de administración.'};
  var token = crearSesion_(u, tipo);
  conLock_(function () { auditar_(u, 'Inicio de sesión', tipo === 'admin' ? 'Entró a Administración.' : 'Inició sesión en un equipo de ingreso.', false); });
  return {ok: true, token: token, usuario: u, nombre: x.n, rol: x.r, debeCambiar: !!x.c, mes: mesActual_()};
}

function cambiarClave_(s, p) {
  var us = leerUsuarios_(), x = us[s.usuario];
  if (!x || x.h !== hash_(String(p.actual === undefined ? '' : p.actual), x.s)) return {ok: false, error: 'La clave actual no es correcta.'};
  var m = claveValida_(p.nueva, s.usuario);
  if (m) return {ok: false, error: m};
  if (String(p.nueva) === String(p.actual)) return {ok: false, error: 'La clave nueva tiene que ser distinta de la actual.'};
  var n = nuevoUsuario_(x.n, x.r, String(p.nueva), false);
  x.s = n.s; x.h = n.h; x.c = false;
  guardarUsuarios_(us);
  auditar_(s.usuario, 'Cambio de clave', 'El usuario cambió su propia clave.', true);
  return {ok: true};
}

function usuarios_() {
  var us = leerUsuarios_(), out = [];
  for (var k in us) out.push({usuario: k, nombre: us[k].n, rol: us[k].r, activo: !!us[k].a, debeCambiar: !!us[k].c});
  out.sort(function (a, b) { return a.usuario < b.usuario ? -1 : 1; });
  return {ok: true, usuarios: out};
}

function usuarioGuardar_(p, s) {
  var u = normUsuario_(p.usuario);
  if (!usuarioValido_(u)) return {ok: false, error: 'El usuario debe tener entre 3 y 30 letras, números, punto, guion o guion bajo (sin espacios).'};
  var rol = p.rol === 'admin' ? 'admin' : 'recepcion';
  var nombre = txt_(p.nombre).slice(0, 60) || u;
  var us = leerUsuarios_(), x = us[u], clave = String(p.clave === undefined || p.clave === null ? '' : p.clave);
  var detalle;
  if (!x) {
    var m = claveValida_(clave, u);
    if (m) return {ok: false, error: m};
    us[u] = nuevoUsuario_(nombre, rol, clave, true);
    detalle = 'Creó el usuario "' + u + '" (' + nombre + ', ' + rol + '). Debe cambiar la clave al entrar.';
  } else {
    var activo = p.activo === undefined ? x.a : !!p.activo;
    if (u === s.usuario && (!activo || rol !== 'admin')) return {ok: false, error: 'No podés desactivarte ni sacarte el permiso de administración a vos mismo.'};
    var ch = [];
    if (nombre !== x.n) { ch.push('nombre'); x.n = nombre; }
    if (rol !== x.r) { ch.push('rol: ' + x.r + ' → ' + rol); x.r = rol; }
    if (activo !== !!x.a) { ch.push(activo ? 'activado' : 'desactivado'); x.a = activo; }
    if (clave) {
      var m2 = claveValida_(clave, u);
      if (m2) return {ok: false, error: m2};
      var n = nuevoUsuario_(x.n, x.r, clave, true);
      x.s = n.s; x.h = n.h; x.c = true;
      ch.push('clave restablecida (debe cambiarla al entrar)');
    }
    var admins = 0;
    for (var k in us) if (us[k].r === 'admin' && us[k].a) admins++;
    if (admins < 1) return {ok: false, error: 'Tiene que quedar al menos un administrador activo.'};
    detalle = 'Modificó el usuario "' + u + '": ' + (ch.length ? ch.join(', ') : 'sin cambios') + '.';
  }
  guardarUsuarios_(us);
  auditar_(s.usuario, 'Usuarios', detalle, true);
  return {ok: true};
}

function avisosSet_(p, s) {
  var lista = String(p.avisos === undefined ? '' : p.avisos).split(/[,;\s]+/).filter(function (x) { return x; });
  if (lista.length > 5) return {ok: false, error: 'Máximo 5 correos.'};
  for (var i = 0; i < lista.length; i++) if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(lista[i])) return {ok: false, error: 'El correo "' + lista[i] + '" no es válido.'};
  PropertiesService.getScriptProperties().setProperty('AVISOS', lista.join(','));
  auditar_(s.usuario, 'Avisos por correo', 'Los avisos ahora se envían a: ' + (lista.join(', ') || '(nadie)'), true);
  return {ok: true, avisos: lista.join(',')};
}

/* ============ REGISTRO DE CAMBIOS Y AVISOS POR CORREO ============ */
function auditar_(usuario, accion, detalle, critico) {
  var t = ahoraTxt_();
  try {
    var sh = hojaAudit_();
    var nf = Math.max(sh.getLastRow(), 1) + 1;
    asegurar_(sh, nf, COLS_AUD.length);
    var r = sh.getRange(nf, 1, 1, COLS_AUD.length);
    r.setNumberFormat('@');
    r.setValues([[t.f, t.h, usuario, accion, String(detalle).slice(0, 1500)]]);
  } catch (e) {}
  if (critico) avisar_(accion, 'Usuario: ' + usuario + '\nFecha: ' + t.f + ' ' + t.h + '\n\n' + detalle);
}

function avisar_(asunto, cuerpo) {
  try {
    var to = PropertiesService.getScriptProperties().getProperty('AVISOS');
    if (!to) return;
    MailApp.sendEmail({to: to, subject: '[Gimnasio UPCN] ' + String(asunto).replace(/[\r\n]+/g, ' '), body: cuerpo});
  } catch (e) {
    try { Logger.log('No se pudo enviar el correo: ' + e); } catch (x) {}
  }
}

function auditoria_() {
  var sh = hojaAudit_(), n = sh.getLastRow();
  if (n <= 1) return {ok: true, registros: []};
  var desde = Math.max(2, n - 299);
  var v = sh.getRange(desde, 1, n - desde + 1, COLS_AUD.length).getValues(), out = [];
  for (var i = 0; i < v.length; i++) out.push({f: fechaIso_(v[i][0]), h: horaTxt_(v[i][1]), u: txt_(v[i][2]), a: txt_(v[i][3]), d: txt_(v[i][4])});
  return {ok: true, registros: out};
}

// Se ejecuta solo todos los días a las 21 h (ver configurar) y también a pedido desde el sistema.
function resumenDiario() { conLock_(function () { return resumen_(false); }); }

function resumen_(manual) {
  var props = PropertiesService.getScriptProperties();
  var sh = hojaAudit_(), n = sh.getLastRow();
  var ult = parseInt(props.getProperty('DIG') || '1', 10);
  if (ult > n) ult = 1;
  var filas = n > ult ? sh.getRange(ult + 1, 1, n - ult, COLS_AUD.length).getValues() : [];
  var hoy = ahoraTxt_().f, hi = hojaIngresos_(), ni = hi.getLastRow(), ok = 0, imp = 0, nf = 0;
  if (ni > 1) {
    var d0 = Math.max(2, ni - 2999);
    var v = hi.getRange(d0, 1, ni - d0 + 1, 7).getValues();
    for (var i = 0; i < v.length; i++) {
      if (fechaIso_(v[i][0]) !== hoy) continue;
      var e = RES_KEY[txt_(v[i][6])];
      if (e === 'pagado') ok++; else if (e === 'impago') imp++; else nf++;
    }
  }
  if (!manual && !filas.length && ok + imp + nf === 0) return {ok: true, enviado: false};
  var cuerpo = 'Resumen del ' + hoy + '\n\nIngresos de hoy: ' + (ok + imp + nf) + '  (al día: ' + ok + ' · con cuota pendiente: ' + imp + ' · DNI no registrado: ' + nf + ')\n\n';
  cuerpo += 'Cambios registrados desde el último resumen: ' + filas.length + '\n';
  var max = Math.min(filas.length, 150);
  for (var j = 0; j < max; j++) cuerpo += '\n' + txt_(filas[j][0]) + ' ' + txt_(filas[j][1]) + ' · ' + txt_(filas[j][2]) + ' · ' + txt_(filas[j][3]) + (txt_(filas[j][4]) ? ' — ' + txt_(filas[j][4]) : '');
  if (filas.length > max) cuerpo += '\n\n(y ' + (filas.length - max) + ' más: están en la hoja "Auditoría" de la planilla)';
  avisar_(manual ? 'Resumen (a pedido)' : 'Resumen diario', cuerpo);
  props.setProperty('DIG', String(n));
  return {ok: true, enviado: true, cambios: filas.length};
}

/* ============ ALUMNOS ============ */
function socioDeFila_(r, extrasNombres, fila) {
  var s = {
    dni: limpiar_(r[0]),
    apellido: txt_(r[1]),
    nombre: txt_(r[2]),
    nroSocio: txt_(r[3]),
    afiliado: esAfiliado_(r[4]),
    mesPago: mes_(r[5]),
    telefono: txt_(r[6]),
    email: txt_(r[7]),
    fechaNac: txt_(r[8]),
    obs: txt_(r[9]),
    extras: {},
    fila: fila
  };
  for (var k = 0; k < extrasNombres.length; k++) {
    var v = txt_(r[COLS.length + k]);
    if (v !== '') s.extras[extrasNombres[k]] = v;
  }
  return s;
}

function leerAlumnos_() {
  var sh = hojaAlumnos_();
  var n = sh.getLastRow();
  var nc = Math.max(sh.getLastColumn(), COLS.length);
  var extrasNombres = [];
  if (n >= 1) {
    var head = sh.getRange(1, 1, 1, nc).getValues()[0];
    for (var i = COLS.length; i < nc; i++) {
      var h = String(head[i] === null || head[i] === undefined ? '' : head[i]).trim();
      if (h) extrasNombres.push(h);
      else break;
    }
  }
  var socios = [];
  if (n > 1) {
    var data = sh.getRange(2, 1, n - 1, COLS.length + extrasNombres.length).getValues();
    for (var j = 0; j < data.length; j++) {
      if (!limpiar_(data[j][0])) continue;
      socios.push(socioDeFila_(data[j], extrasNombres, j + 2));
    }
  }
  return {socios: socios, extrasNombres: extrasNombres};
}

function filaDe_(s, extrasNombres) {
  var fila = [s.dni, s.apellido, s.nombre, s.nroSocio || '', s.afiliado ? 'Sí' : 'No', s.mesPago || '', s.telefono || '', s.email || '', s.fechaNac || '', s.obs || ''];
  for (var k = 0; k < extrasNombres.length; k++) fila.push((s.extras || {})[extrasNombres[k]] || '');
  return fila;
}

function escribirFila_(nroFila, s, extrasNombres) {
  var sh = hojaAlumnos_();
  var n = COLS.length + extrasNombres.length;
  asegurar_(sh, nroFila, n);
  var rango = sh.getRange(nroFila, 1, 1, n);
  rango.setNumberFormat('@');
  rango.setValues([filaDe_(s, extrasNombres)]);
}

function escribirTodo_(socios, extrasNombres) {
  var sh = hojaAlumnos_();
  var n = COLS.length + extrasNombres.length;
  var filas = [];
  for (var i = 0; i < socios.length; i++) filas.push(filaDe_(socios[i], extrasNombres));
  asegurar_(sh, filas.length + 1, n);
  var cab = sh.getRange(1, 1, 1, n);
  cab.setValues([COLS.concat(extrasNombres)]).setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#0F3F6B');
  var ult = sh.getLastRow();
  if (ult > 1) sh.getRange(2, 1, ult - 1, Math.max(sh.getLastColumn(), n)).clearContent();
  if (filas.length) {
    var r = sh.getRange(2, 1, filas.length, n);
    r.setNumberFormat('@');
    r.setValues(filas);
  }
}

function publico_(s) {
  var o = {};
  for (var k in s) if (k !== 'fila') o[k] = s[k];
  return o;
}
function publicos_(lista) {
  var o = [];
  for (var i = 0; i < lista.length; i++) o.push(publico_(lista[i]));
  return o;
}

function diff_(a, b) {
  var campos = [['apellido', 'Apellido'], ['nombre', 'Nombre'], ['dni', 'DNI'], ['nroSocio', 'N° de socio'], ['afiliado', 'Afiliado'],
    ['mesPago', 'Mes de pago'], ['telefono', 'Teléfono'], ['email', 'Email'], ['obs', 'Observaciones']];
  var out = [];
  for (var i = 0; i < campos.length; i++) {
    var k = campos[i][0], x = a[k], y = b[k];
    if (k === 'afiliado') { x = x ? 'Sí' : 'No'; y = y ? 'Sí' : 'No'; }
    if (String(x) !== String(y)) out.push(campos[i][1] + ': "' + x + '" → "' + y + '"');
  }
  return out;
}

function guardar_(p, s0) {
  var s = p.socio || {};
  var dni = limpiar_(s.dni);
  var orig = limpiar_(p.dniOriginal || '');
  if (!txt_(s.nombre) || !txt_(s.apellido) || dni.length < 6 || dni.length > 9) {
    return {ok: false, error: 'Completá nombre, apellido y DNI (mínimo 6 dígitos).'};
  }
  var d = leerAlumnos_();
  var actual = null, i;
  if (orig) {
    for (i = 0; i < d.socios.length; i++) if (d.socios[i].dni === orig) actual = d.socios[i];
    if (!actual) return {ok: false, error: 'Ese alumno ya no existe (lo borraron desde otra computadora). Actualizá el listado.'};
  }
  var nro = txt_(s.nroSocio);
  for (i = 0; i < d.socios.length; i++) {
    var x = d.socios[i];
    if (x !== actual && x.dni === dni) return {ok: false, error: 'Ya existe un alumno con ese DNI (' + x.apellido + ', ' + x.nombre + ').'};
    if (x !== actual && nro && x.nroSocio === nro) return {ok: false, error: 'Ya existe ese N° de socio (' + x.apellido + ', ' + x.nombre + ').'};
  }
  var mes = mesActual_();
  var mesPago;
  if (actual) {
    var antes = !!actual.mesPago && actual.mesPago >= mes;
    if (p.pagado && !antes) mesPago = mes;
    else if (!p.pagado && antes) mesPago = '';
    else mesPago = actual.mesPago;
  } else {
    mesPago = p.pagado ? mes : '';
  }
  var nuevo = {
    dni: dni, apellido: txt_(s.apellido), nombre: txt_(s.nombre), nroSocio: nro,
    afiliado: !!s.afiliado, mesPago: mesPago, telefono: txt_(s.telefono), email: txt_(s.email),
    fechaNac: actual ? actual.fechaNac : '', obs: txt_(s.obs), extras: actual ? actual.extras : {}
  };
  var fila = actual ? actual.fila : Math.max(hojaAlumnos_().getLastRow(), 1) + 1;
  escribirFila_(fila, nuevo, d.extrasNombres);
  if (actual) {
    var cambios = diff_(actual, nuevo);
    if (cambios.length) auditar_(s0.usuario, 'Alumno modificado', nombreCompleto_(actual) + ' — ' + cambios.join('; '), false);
  } else {
    auditar_(s0.usuario, 'Alumno nuevo', nombreCompleto_(nuevo) + (nuevo.afiliado ? ' · afiliado' : ' · no afiliado') + (nuevo.mesPago ? ' · cuota al día' : ' · cuota pendiente'), false);
  }
  return {ok: true, socio: nuevo};
}

function pago_(p, s0) {
  var dni = limpiar_(p.dni);
  var d = leerAlumnos_();
  for (var i = 0; i < d.socios.length; i++) {
    if (d.socios[i].dni === dni) {
      var s = d.socios[i], antes = s.mesPago;
      s.mesPago = p.pagado ? mesActual_() : '';
      escribirFila_(s.fila, s, d.extrasNombres);
      auditar_(s0.usuario, p.pagado ? 'Pago registrado' : 'Pago quitado', nombreCompleto_(s) + ' — mes ' + mesActual_() + (antes ? ' (antes figuraba: ' + antes + ')' : ''), false);
      return {ok: true, socio: publico_(s)};
    }
  }
  return {ok: false, error: 'No se encontró el alumno. Actualizá el listado.'};
}

function borrar_(p, s0) {
  var dni = limpiar_(p.dni);
  var d = leerAlumnos_();
  for (var i = 0; i < d.socios.length; i++) {
    if (d.socios[i].dni === dni) {
      var s = d.socios[i];
      hojaAlumnos_().deleteRow(s.fila);
      auditar_(s0.usuario, 'Alumno borrado', nombreCompleto_(s) + ' · N° socio ' + (s.nroSocio || '—') + ' · último pago: ' + (s.mesPago || '—'), true);
      return {ok: true};
    }
  }
  return {ok: false, error: 'No se encontró el alumno. Actualizá el listado.'};
}

function importar_(p, s0) {
  var registros = p.registros || [];
  if (registros.length > 20000) return {ok: false, error: 'La planilla tiene demasiadas filas (máximo 20.000 por importación).'};
  var actualizar = !!p.actualizar;
  var d = leerAlumnos_();
  var socios = d.socios, extrasNombres = d.extrasNombres.slice();
  var mapa = {}, nros = {}, i, k;
  for (i = 0; i < socios.length; i++) {
    mapa[socios[i].dni] = socios[i];
    if (socios[i].nroSocio) nros[socios[i].nroSocio] = socios[i].dni;
  }
  var nuevos = 0, act = 0, omitidos = 0, nroVacio = 0;
  for (i = 0; i < registros.length; i++) {
    var r = registros[i];
    var dni = limpiar_(r.dni);
    if (dni.length < 6 || dni.length > 9) { omitidos++; continue; }
    var s = mapa[dni];
    if (s && !actualizar) { omitidos++; continue; }
    var nro = r.nroSocio === undefined ? undefined : txt_(r.nroSocio);
    if (nro && nros[nro] && nros[nro] !== dni) { nro = ''; nroVacio++; }
    var ex = r.extras || {};
    for (k in ex) if (extrasNombres.indexOf(k) < 0) extrasNombres.push(k);
    if (s) {
      if (r.nombre) s.nombre = txt_(r.nombre);
      if (r.apellido) s.apellido = txt_(r.apellido);
      if (nro) { s.nroSocio = nro; nros[nro] = dni; }
      if (r.afiliado !== undefined) s.afiliado = !!r.afiliado;
      if (r.conPago) s.mesPago = mes_(r.mesPago);
      if (r.telefono) s.telefono = txt_(r.telefono);
      if (r.email) s.email = txt_(r.email);
      if (r.fechaNac) s.fechaNac = txt_(r.fechaNac);
      if (r.obs) s.obs = txt_(r.obs);
      s.extras = unir_(s.extras, ex);
      act++;
    } else {
      var ns = {
        dni: dni, apellido: txt_(r.apellido), nombre: txt_(r.nombre), nroSocio: nro || '',
        afiliado: r.afiliado === undefined ? true : !!r.afiliado,
        mesPago: r.conPago ? mes_(r.mesPago) : '',
        telefono: txt_(r.telefono), email: txt_(r.email), fechaNac: txt_(r.fechaNac), obs: txt_(r.obs),
        extras: unir_({}, ex)
      };
      socios.push(ns);
      mapa[dni] = ns;
      if (ns.nroSocio) nros[ns.nroSocio] = dni;
      nuevos++;
    }
  }
  escribirTodo_(socios, extrasNombres);
  auditar_(s0.usuario, 'Importación de Excel', 'Archivo "' + txt_(p.archivo).slice(0, 80) + '": ' + nuevos + ' alumnos nuevos, ' + act + ' actualizados, ' + omitidos + ' sin tocar' + (actualizar ? '' : ' (sin actualizar existentes)') + '. Total en la base: ' + socios.length + '.', true);
  return {ok: true, nuevos: nuevos, actualizados: act, omitidos: omitidos, nroVacio: nroVacio};
}

/* ============ INGRESOS ============ */
function ingreso_(dniEntrada, s0) {
  var dni = limpiar_(dniEntrada);
  if (dni.length < 6 || dni.length > 9) return {ok: false, error: 'DNI inválido'};
  var cache = CacheService.getScriptCache();
  var kb = 'NF' + Math.floor(Date.now() / NF_VENTANA_MS);
  var nfCont = parseInt(cache.get(kb) || '0', 10);
  if (nfCont >= NF_MAX) return {ok: false, limite: true, error: 'Demasiadas consultas de DNI no registrados. Esperá unos minutos o avisá a administración.'};

  var sh = hojaAlumnos_();
  var n = sh.getLastRow();
  var socio = null;
  if (n > 1) {
    var col = sh.getRange(2, 1, n - 1, 1).getValues();
    for (var i = 0; i < col.length; i++) {
      if (limpiar_(col[i][0]) === dni) {
        var fila = i + 2;
        var r = sh.getRange(fila, 1, 1, COLS.length).getValues()[0];
        socio = socioDeFila_(r, [], fila);
        break;
      }
    }
  }
  var mes = mesActual_();
  var estado = !socio ? 'no_encontrado' : ((socio.mesPago && socio.mesPago >= mes) ? 'pagado' : 'impago');
  if (estado === 'no_encontrado') {
    cache.put(kb, String(nfCont + 1), NF_VENTANA_MS / 1000 + 60);
    if (nfCont + 1 === NF_MAX) auditar_(s0.usuario, 'Posible rastreo de DNI', 'Se consultaron ' + NF_MAX + ' DNI no registrados en menos de 10 minutos. Las consultas quedaron frenadas unos minutos.', true);
  }
  var t = ahoraTxt_();
  var reg = [t.f, t.h, dni, socio ? socio.apellido : '', socio ? socio.nombre : '', socio ? socio.nroSocio : '', RES_TXT[estado], s0.usuario];
  var hi = hojaIngresos_();
  var nf = Math.max(hi.getLastRow(), 1) + 1;
  asegurar_(hi, nf, COLS_ING.length);
  var rango = hi.getRange(nf, 1, 1, COLS_ING.length);
  rango.setNumberFormat('@');
  rango.setValues([reg]);
  // La pantalla de ingreso recibe lo mínimo: nombre de pila, inicial del apellido y condición.
  return {
    ok: true, estado: estado, mes: mes,
    socio: socio ? {nombre: socio.nombre, inicial: socio.apellido.charAt(0), afiliado: socio.afiliado} : null
  };
}

function leerIngresos_() {
  var sh = hojaIngresos_();
  var n = sh.getLastRow();
  if (n <= 1) return [];
  return sh.getRange(2, 1, n - 1, 7).getValues();
}

function ficha_(dniEntrada) {
  var dni = limpiar_(dniEntrada);
  var v = leerIngresos_(), out = [];
  for (var i = 0; i < v.length; i++) {
    if (limpiar_(v[i][2]) === dni) out.push({f: fechaIso_(v[i][0]), h: horaTxt_(v[i][1]), estado: RES_KEY[txt_(v[i][6])] || 'no_encontrado'});
  }
  return {ok: true, ingresos: out.slice(-2000)};
}

function ingresos_(p) {
  var fecha = p.fecha ? String(p.fecha) : '';
  var v = leerIngresos_(), out = [];
  for (var i = 0; i < v.length; i++) {
    var f = fechaIso_(v[i][0]);
    if (fecha && f !== fecha) continue;
    out.push({f: f, h: horaTxt_(v[i][1]), dni: limpiar_(v[i][2]), apellido: txt_(v[i][3]), nombre: txt_(v[i][4]), nroSocio: txt_(v[i][5]), estado: RES_KEY[txt_(v[i][6])] || 'no_encontrado'});
  }
  var tope = p.todos ? 20000 : 500;
  if (!fecha) out = out.slice(-tope);
  return {ok: true, ingresos: out};
}
