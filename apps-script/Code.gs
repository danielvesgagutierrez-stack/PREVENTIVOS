/**
 * Backend de Preventivos UDES - multiusuario.
 *
 * Un solo Google Sheet (el tuyo) contiene:
 *   - `_USUARIOS`: registro privado de cuentas (oculto).
 *   - Una pestaña por usuario, creada vacía al crear la cuenta.
 *
 * Cada persona entra con usuario + contraseña. La app nunca recibe el enlace
 * del Sheet: todas las lecturas y escrituras pasan por esta Web App, que decide
 * la pestaña según el token de sesión. Así nadie ve la información de otro.
 *
 * Al SUBIR su cronograma (modo: 'cargar') solo se reemplaza la pestaña de ESE
 * usuario; las demás pestañas y `_USUARIOS` no se tocan.
 *
 * 1) Google Sheet → Extensiones → Apps Script → pega este código.
 * 2) Ejecuta setup() una vez y autoriza. Lee el usuario `admin` y su clave
 *    temporal en el registro de ejecución.
 * 3) Implementar > Nueva implementación > Aplicación web >
 *    Ejecutar como: Yo > Acceso: Cualquier persona con el enlace.
 * 4) Pega la URL /exec en la constante URL_WEBAPP de app.js (o en Datos).
 */
const VERSION = '2026-12-11-v46'; // se muestra en Datos para confirmar que está desplegado
const HOJA_USUARIOS = '_USUARIOS';
const SESION_DIAS = 90;
const MAX_INTENTOS = 5;
const BLOQUEO_MIN = 15;
const PEPPER = 'udes-preventivos-2026';
const USUARIOS_HEADERS = ['usuario', 'nombre', 'cedula', 'fecha_expedicion', 'rol', 'hoja',
  'salt', 'pass', 'token_hash', 'token_exp', 'activo', 'intentos', 'bloqueado_hasta',
  'creado', 'actualizado'];
// Columnas (1-based) de la hoja _USUARIOS.
const U = { usuario: 1, nombre: 2, cedula: 3, fecha: 4, rol: 5, hoja: 6, salt: 7,
  pass: 8, tokenHash: 9, tokenExp: 10, activo: 11, intentos: 12, bloqueado: 13,
  creado: 14, actualizado: 15 };
let diagEscritura = { fallos: [] }; // se guarda en doPost y se lee desde la app
const FONDOS = {
  OK: '#92D050',
  NOVEDAD: '#FFC000',
  AUSENTE: '#FF0000',
  ALTA: '#00B0F0',
  PENDIENTE: '#E9EEF4',
};
// Google Sheets permite elegir matices. Estos son los que la gente usa con más
// frecuencia para los mismos estados (azul claro, verde claro, etc.).
const ALIAS = {
  OK: ['#b6d7a8', '#d9ead3', '#93c47d'],
  NOVEDAD: ['#f6b26b', '#f9cb9c', '#ffd966'],
  AUSENTE: ['#e06666', '#f4cccc', '#cc0000'],
  ALTA: ['#6fa8dc', '#9fc5e8', '#cfe2f3', '#3d85c6', '#0b5394', '#a4c2f4', '#4285f4', '#29b6f6'],
  PENDIENTE: ['#efefef', '#f3f3f3', '#e7e6e6'],
};
const INVERSO_COLOR = {};
for (const _k in FONDOS) INVERSO_COLOR[FONDOS[_k].toLowerCase()] = _k;
for (const _k in ALIAS) ALIAS[_k].forEach(function (h) { INVERSO_COLOR[h] = _k; });

function rgbDe(hex) {
  const h = String(hex || '').toLowerCase().replace(/^0x/, '').replace(/^#/, '');
  if (!/^[0-9a-f]{6}$/.test(h)) return null;
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}

/** Traduce el fondo de la celda a estado, aceptando cualquier tono usual. */
function estadoDeColor(hex) {
  const exacto = INVERSO_COLOR[String(hex || '').toLowerCase().replace(/^0x/, '')];
  if (exacto) return exacto;
  const c = rgbDe(hex);
  if (!c) return '';
  const r = c[0], g = c[1], b = c[2];
  // El cronograma original no pinta la columna del serial, así que cualquier
  // azul/verde/rojo/ámbar que ponga ahí el usuario es un cambio intencional.
  // Esto cubre los tonos de la paleta de Google Sheets y los personalizados.
  if (b >= 135 && b - r >= 30 && b - g >= 12) return 'ALTA';
  if (g >= 105 && g - r >= 22 && g - b >= 8) return 'OK';
  if (r >= 170 && g >= 95 && r - b >= 55 && g - b >= 20) return 'NOVEDAD';
  if (r >= 140 && r - g >= 55 && r - b >= 55) return 'AUSENTE';
  let mejor = '', dist = Infinity;
  for (const k in FONDOS) {
    const f = rgbDe(FONDOS[k]);
    const d = Math.sqrt(Math.pow(r - f[0], 2) + Math.pow(g - f[1], 2) + Math.pow(b - f[2], 2));
    if (d < dist) { dist = d; mejor = k; }
  }
  return dist <= 18 ? mejor : '';
}
const HEADERS = [
  'EDIFICIO', 'PISO', 'OFICINA', 'SERIAL UDES', 'TIPO EQUIPO', 'FECHA PROGRAMADA',
  'FECHA EJECUTADA', 'TÉCNICO', 'SEMESTRE', 'TIEMPO EJECUCIÓN', 'FECHA SEGUIMIENTO', 'OBSERVACIONES',
  'SERIAL EQUIPO',
];
const PATRONES = {
  edificio: /edificio|sede|bloque/i,
  piso: /piso|nivel/i,
  oficina: /oficina|dependencia|area/i,
  serial: /serial\s*(udes|inventario)|numero\s*de\s*inventario|n[ií]mero\s*de\s*inventario/i,
  serialEquipo: /serial\s*del\s*equipo|serial\s*equipo|serial\s*de\s*f[aá]brica|service\s*tag/i,
  tipo: /tipo.*equipo|equipo/i,
  programada: /fecha.*programada|programad/i,
  ejecutada: /fecha.*ejecutada|ejecutad/i,
  tecnico: /tecnico|técnico/i,
  semestre: /semestre/i,
  duracion: /tiempo|duracion|duración/i,
  seguimiento: /seguimiento/i,
  observaciones: /observacion|observación|novedad/i,
  // Columna oculta que la app usa para reconocer filas duplicadas (un equipo
  // reubicado conserva su fila original y además se agrega en la nueva área).
  clave: /clave\s*registro|clave\s*de\s*registro/i,
};

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('Preventivos UDES');
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  const h = hojaUsuarios_(ss);
  const reg = buscarUsuario_(ss, 'admin');
  if (reg) {
    try { h.hideSheet(); } catch (err) {}
    return 'Listo. Ya existe la cuenta admin. Si olvidaste su clave, ejecuta restablecerAdmin().\n' + ss.getUrl();
  }
  const clave = claveTemporal_();
  const hoja = crearHojaUsuario_(ss, 'admin');
  const salt = nuevoSalt_();
  const ahora = new Date().toISOString();
  h.appendRow(['admin', 'Administrador', '', '', 'admin', hoja, salt,
    clavePass_(hash_(clave), salt), '', 0, 'SI', 0, 0, ahora, ahora]);
  try { h.hideSheet(); } catch (err) {}
  Logger.log('USUARIO: admin\nCLAVE TEMPORAL: ' + clave + '\nCámbiala al entrar en la app.');
  return 'Listo. La pestaña _USUARIOS quedó creada y oculta.\n\n'
    + 'USUARIO: admin\nCLAVE TEMPORAL: ' + clave + '\n\n'
    + 'Entra a la app con esos datos y cambia la contraseña.\n'
    + 'Los datos actuales del Sheet NO se borraron; cada usuario importa su propio Excel.\n'
    + ss.getUrl();
}

/** Vuelve a generar la clave temporal del administrador (si la olvidó). */
function restablecerAdmin() {
  const ss = abrirSS_();
  let reg = buscarUsuario_(ss, 'admin');
  if (!reg) {
    const h = hojaUsuarios_(ss);
    const hoja = crearHojaUsuario_(ss, 'admin');
    const salt = nuevoSalt_();
    const ahora = new Date().toISOString();
    const clave = claveTemporal_();
    h.appendRow(['admin', 'Administrador', '', '', 'admin', hoja, salt,
      clavePass_(hash_(clave), salt), '', 0, 'SI', 0, 0, ahora, ahora]);
    Logger.log('USUARIO: admin\nCLAVE TEMPORAL: ' + clave);
    return 'USUARIO: admin\nCLAVE TEMPORAL: ' + clave;
  }
  const clave = claveTemporal_();
  const salt = nuevoSalt_();
  guardarUsuario_(reg, { salt: salt, pass: clavePass_(hash_(clave), salt),
    tokenHash: '', tokenExp: 0, intentos: 0, bloqueado: 0 });
  Logger.log('USUARIO: admin\nCLAVE TEMPORAL: ' + clave);
  return 'USUARIO: admin\nCLAVE TEMPORAL: ' + clave + '\nLas sesiones abiertas quedarán cerradas.';
}

/* ---------------- cuentas y sesiones ---------------- */

function abrirSS_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Ejecuta setup() primero');
  return SpreadsheetApp.openById(id);
}

function normalizarAlias_(valor) {
  return String(valor || '').trim().toLowerCase().replace(/\s+/g, '');
}
function soloDigitos_(valor) { return String(valor || '').replace(/\D/g, ''); }

/** Acepta Date, 2026-09-15 o 15/09/2026 y devuelve siempre yyyy-MM-dd. */
function normalizarFecha_(valor) {
  if (valor instanceof Date) return Utilities.formatDate(valor, 'America/Bogota', 'yyyy-MM-dd');
  const t = String(valor || '').trim();
  let m = t.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = t.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return t;
}

function hash_(texto) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    String(texto), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    const n = (b < 0 ? b + 256 : b).toString(16);
    return n.length === 1 ? '0' + n : n;
  }).join('');
}
function nuevoSalt_() { return Utilities.getUuid().replace(/-/g, ''); }
function clavePass_(passHash, salt) { return hash_(salt + ':' + String(passHash || '') + ':' + PEPPER); }
function claveTemporal_() {
  const abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const u = Utilities.getUuid().replace(/-/g, '').toUpperCase();
  let s = '';
  for (let i = 0; i < 8; i++) s += abc.charAt(parseInt(u.charAt(i), 16) % abc.length);
  return 'UDES-' + s;
}

function hojaUsuarios_(ss) {
  let h = ss.getSheetByName(HOJA_USUARIOS);
  if (!h) {
    h = ss.insertSheet(HOJA_USUARIOS);
    h.getRange(1, 1, 1, USUARIOS_HEADERS.length).setValues([USUARIOS_HEADERS])
      .setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
  } else if (h.getLastRow() === 0) {
    h.getRange(1, 1, 1, USUARIOS_HEADERS.length).setValues([USUARIOS_HEADERS])
      .setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
  }
  return h;
}

function usuarios_(ss) {
  const h = hojaUsuarios_(ss);
  const n = h.getLastRow() - 1;
  if (n < 1) return [];
  return h.getRange(2, 1, n, USUARIOS_HEADERS.length).getValues()
    .map(function (fila, i) {
      return { fila: i + 2, hojaH: h, datos: {
        usuario: String(fila[U.usuario - 1] || '').toLowerCase(),
        nombre: String(fila[U.nombre - 1] || ''),
        cedula: soloDigitos_(fila[U.cedula - 1]),
        fecha: normalizarFecha_(fila[U.fecha - 1]),
        rol: String(fila[U.rol - 1] || 'user'),
        hoja: String(fila[U.hoja - 1] || ''),
        salt: String(fila[U.salt - 1] || ''),
        pass: String(fila[U.pass - 1] || ''),
        tokenHash: String(fila[U.tokenHash - 1] || ''),
        tokenExp: Number(fila[U.tokenExp - 1] || 0),
        activo: String(fila[U.activo - 1] || 'SI').toUpperCase(),
        intentos: Number(fila[U.intentos - 1] || 0),
        bloqueado: Number(fila[U.bloqueado - 1] || 0),
      } };
    });
}

function buscarUsuario_(ss, alias) {
  const u = normalizarAlias_(alias);
  if (!u) return null;
  const lista = usuarios_(ss);
  for (let i = 0; i < lista.length; i++) if (lista[i].datos.usuario === u) return lista[i];
  return null;
}

function guardarUsuario_(reg, cambios) {
  const campos = { salt: U.salt, pass: U.pass, tokenHash: U.tokenHash, tokenExp: U.tokenExp,
    activo: U.activo, intentos: U.intentos, bloqueado: U.bloqueado,
    usuario: U.usuario, nombre: U.nombre, cedula: U.cedula, fecha: U.fecha, rol: U.rol };
  Object.keys(cambios).forEach(function (k) {
    if (!campos[k]) return;
    reg.hojaH.getRange(reg.fila, campos[k]).setValue(cambios[k]);
  });
  reg.hojaH.getRange(reg.fila, U.actualizado).setValue(new Date().toISOString());
  Object.keys(cambios).forEach(function (k) { reg.datos[k] = cambios[k]; });
}

function crearHojaUsuario_(ss, alias) {
  const limpio = String(alias || 'usuario').replace(/[\\/?*\[\]:]/g, '').slice(0, 80) || 'usuario';
  let nombre = limpio, n = 2;
  while (ss.getSheetByName(nombre)) nombre = limpio + '-' + (n++);
  ss.insertSheet(nombre);
  return nombre;
}

function nuevoToken_(reg) {
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  guardarUsuario_(reg, { tokenHash: hash_(token),
    tokenExp: Date.now() + SESION_DIAS * 24 * 60 * 60 * 1000 });
  return token;
}

/** Devuelve {ss, reg, datos} para un token válido, o null. */
function sesionDeToken_(token) {
  if (!token) return null;
  let ss;
  try { ss = abrirSS_(); } catch (err) { return null; }
  const h = hash_(token);
  const lista = usuarios_(ss);
  for (let i = 0; i < lista.length; i++) {
    const reg = lista[i];
    if (!reg.datos.tokenHash || reg.datos.tokenHash !== h) continue;
    if (!reg.datos.tokenExp || reg.datos.tokenExp < Date.now()) return null;
    if (reg.datos.activo !== 'SI') return null;
    return { ss: ss, reg: reg, datos: reg.datos };
  }
  return null;
}

function datosSesion_(reg) {
  return { usuario: reg.datos.usuario, nombre: reg.datos.nombre, rol: reg.datos.rol,
    hoja: reg.datos.hoja };
}

function falloIntento_(reg, mensaje) {
  const n = reg.datos.intentos + 1;
  if (n >= MAX_INTENTOS) {
    guardarUsuario_(reg, { intentos: 0, bloqueado: Date.now() + BLOQUEO_MIN * 60000 });
    return { ok: false, error: 'Demasiados intentos. Espera ' + BLOQUEO_MIN
      + ' minutos o pide al administrador que restablezca tu contraseña.' };
  }
  guardarUsuario_(reg, { intentos: n });
  return { ok: false, error: mensaje + ' (' + (MAX_INTENTOS - n) + ' intento(s) restantes)' };
}

function login_(p) {
  const ss = abrirSS_();
  const reg = buscarUsuario_(ss, p.usuario);
  if (!reg) return { ok: false, error: 'Usuario o contraseña incorrectos' };
  if (reg.datos.activo !== 'SI') return { ok: false, error: 'Cuenta desactivada. Contacta al administrador.' };
  if (reg.datos.bloqueado > Date.now()) {
    const min = Math.ceil((reg.datos.bloqueado - Date.now()) / 60000);
    return { ok: false, error: 'Cuenta bloqueada por intentos fallidos. Espera ' + min + ' minuto(s).' };
  }
  if (!p.pass || clavePass_(p.pass, reg.datos.salt) !== reg.datos.pass) {
    return falloIntento_(reg, 'Usuario o contraseña incorrectos');
  }
  guardarUsuario_(reg, { intentos: 0, bloqueado: 0 });
  const token = nuevoToken_(reg);
  return Object.assign({ ok: true, token: token }, datosSesion_(reg));
}

function recuperar_(p) {
  const ss = abrirSS_();
  const reg = buscarUsuario_(ss, p.usuario);
  const generico = { ok: false, error: 'Los datos no coinciden con la cuenta.' };
  if (!reg) return generico;
  if (reg.datos.rol === 'admin') {
    return { ok: false, error: 'La cuenta admin se restablece desde Apps Script con restablecerAdmin().' };
  }
  if (reg.datos.activo !== 'SI') return { ok: false, error: 'Cuenta desactivada. Contacta al administrador.' };
  if (reg.datos.bloqueado > Date.now()) {
    const min = Math.ceil((reg.datos.bloqueado - Date.now()) / 60000);
    return { ok: false, error: 'Cuenta bloqueada. Espera ' + min + ' minuto(s).' };
  }
  const cedulaOk = soloDigitos_(p.cedula) && soloDigitos_(p.cedula) === reg.datos.cedula;
  const fechaOk = normalizarFecha_(p.fecha) && normalizarFecha_(p.fecha) === reg.datos.fecha;
  if (!cedulaOk || !fechaOk) return falloIntento_(reg, 'Los datos no coinciden con la cuenta');
  if (!p.pass) return { ok: false, error: 'Escribe la nueva contraseña' };
  const salt = nuevoSalt_();
  guardarUsuario_(reg, { salt: salt, pass: clavePass_(p.pass, salt),
    intentos: 0, bloqueado: 0, tokenHash: '', tokenExp: 0 });
  return { ok: true, mensaje: 'Contraseña actualizada. Ya puedes entrar.' };
}

function cambiarPass_(ses, p) {
  if (!p.actual || clavePass_(p.actual, ses.reg.datos.salt) !== ses.reg.datos.pass) {
    return { ok: false, error: 'La contraseña actual no es correcta' };
  }
  if (!p.pass) return { ok: false, error: 'Escribe la nueva contraseña' };
  const salt = nuevoSalt_();
  guardarUsuario_(ses.reg, { salt: salt, pass: clavePass_(p.pass, salt),
    tokenHash: '', tokenExp: 0 });
  return { ok: true, relogin: true, mensaje: 'Contraseña cambiada. Entra de nuevo.' };
}

function cerrarSesion_(ses) {
  guardarUsuario_(ses.reg, { tokenHash: '', tokenExp: 0 });
  return { ok: true };
}

function accionAdmin_(ses, p, accion) {
  if (ses.datos.rol !== 'admin') return { ok: false, error: 'Solo el administrador puede hacer esto' };
  const ss = ses.ss;
  if (accion === 'admin_usuarios') {
    return { ok: true, usuarios: usuarios_(ss).map(function (r) {
      return { usuario: r.datos.usuario, nombre: r.datos.nombre, rol: r.datos.rol,
        hoja: r.datos.hoja, activo: r.datos.activo === 'SI',
        bloqueado: r.datos.bloqueado > Date.now(),
        fecha: r.datos.fecha,
        cedula: r.datos.cedula ? '••••' + r.datos.cedula.slice(-4) : '—' };
    }) };
  }
  if (accion === 'admin_crear') return crearUsuario_(ss, p);
  if (accion === 'admin_reset') return resetUsuario_(ss, p);
  if (accion === 'admin_estado') return estadoUsuario_(ses, ss, p);
  if (accion === 'admin_editar') return editarUsuario_(ses, ss, p);
  if (accion === 'admin_rol') return cambiarRol_(ses, ss, p);
  if (accion === 'admin_eliminar') return eliminarUsuario_(ses, ss, p);
  return { ok: false, error: 'Acción no reconocida' };
}

function crearUsuario_(ss, p) {
  const alias = normalizarAlias_(p.usuario);
  if (!/^[a-z0-9._-]{3,30}$/.test(alias)) {
    return { ok: false, error: 'El usuario debe tener 3 a 30 caracteres: letras, números, punto, guion o _' };
  }
  if (buscarUsuario_(ss, alias)) return { ok: false, error: 'Ese usuario ya existe' };
  const cedula = soloDigitos_(p.cedula);
  if (cedula.length < 6) return { ok: false, error: 'Escribe una cédula válida' };
  const fecha = normalizarFecha_(p.fecha);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) return { ok: false, error: 'Escribe la fecha de expedición' };
  const rol = String(p.rol || 'user') === 'admin' ? 'admin' : 'user';
  const hoja = crearHojaUsuario_(ss, alias);
  const salt = nuevoSalt_();
  const ahora = new Date().toISOString();
  hojaUsuarios_(ss).appendRow([alias, String(p.nombre || alias), cedula, fecha, rol, hoja,
    salt, clavePass_(hash_(cedula), salt), '', 0, 'SI', 0, 0, ahora, ahora]);
  return { ok: true, usuario: alias, nombre: String(p.nombre || alias), hoja: hoja,
    rol: rol, claveInicial: cedula,
    mensaje: 'Usuario creado. Su contraseña inicial es la cédula.' };
}

function resetUsuario_(ss, p) {
  const reg = buscarUsuario_(ss, p.usuario);
  if (!reg) return { ok: false, error: 'Ese usuario no existe' };
  const salt = nuevoSalt_();
  if (p.pass) {
    guardarUsuario_(reg, { salt: salt, pass: clavePass_(p.pass, salt),
      intentos: 0, bloqueado: 0, tokenHash: '', tokenExp: 0 });
    return { ok: true, usuario: reg.datos.usuario, mensaje: 'Contraseña restablecida.' };
  }
  if (!reg.datos.cedula) return { ok: false, error: 'La cuenta no tiene cédula registrada. Escribe una contraseña nueva.' };
  guardarUsuario_(reg, { salt: salt, pass: clavePass_(hash_(reg.datos.cedula), salt),
    intentos: 0, bloqueado: 0, tokenHash: '', tokenExp: 0 });
  return { ok: true, usuario: reg.datos.usuario, claveInicial: reg.datos.cedula,
    mensaje: 'Contraseña restablecida a la cédula.' };
}

function estadoUsuario_(ses, ss, p) {
  const reg = buscarUsuario_(ss, p.usuario);
  if (!reg) return { ok: false, error: 'Ese usuario no existe' };
  if (reg.datos.usuario === ses.datos.usuario) return { ok: false, error: 'No puedes desactivar tu propia cuenta' };
  const activo = String(p.activo) === '1' || String(p.activo).toLowerCase() === 'true' ? 'SI' : 'NO';
  guardarUsuario_(reg, activo === 'SI' ? { activo: 'SI', intentos: 0, bloqueado: 0 }
    : { activo: 'NO', tokenHash: '', tokenExp: 0 });
  return { ok: true, usuario: reg.datos.usuario, activo: activo === 'SI' };
}

function adminsActivos_(ss, excepto) {
  return usuarios_(ss).filter(function (r) {
    return r.datos.rol === 'admin' && r.datos.activo === 'SI'
      && (!excepto || r.datos.usuario !== excepto);
  }).length;
}

function validarAliasUsuario_(alias) {
  if (!/^[a-z0-9._-]{3,30}$/.test(alias)) {
    return 'El usuario debe tener 3 a 30 caracteres: letras, números, punto, guion o _';
  }
  return '';
}

/** Corrige nombre, cédula, fecha, alias o rol de una cuenta ya creada. */
function editarUsuario_(ses, ss, p) {
  const reg = buscarUsuario_(ss, p.usuario);
  if (!reg) return { ok: false, error: 'Ese usuario no existe' };
  const esPropia = reg.datos.usuario === ses.datos.usuario;
  const cambios = {};

  if (p.nuevoUsuario !== undefined && String(p.nuevoUsuario).trim() !== '') {
    const nuevoAlias = normalizarAlias_(p.nuevoUsuario);
    const malo = validarAliasUsuario_(nuevoAlias);
    if (malo) return { ok: false, error: malo };
    if (nuevoAlias !== reg.datos.usuario) {
      if (buscarUsuario_(ss, nuevoAlias)) return { ok: false, error: 'Ese usuario ya existe' };
      cambios.usuario = nuevoAlias;
    }
  }

  if (p.nombre !== undefined) cambios.nombre = String(p.nombre || '').trim()
    || (cambios.usuario || reg.datos.usuario);

  if (p.cedula !== undefined) {
    const cedula = soloDigitos_(p.cedula);
    if (cedula && cedula.length < 6) return { ok: false, error: 'Escribe una cédula válida' };
    cambios.cedula = cedula;
  }

  if (p.fecha !== undefined) {
    const fecha = normalizarFecha_(p.fecha);
    if (fecha && !/^\d{4}-\d{2}-\d{2}$/.test(fecha)) {
      return { ok: false, error: 'La fecha de expedición no es válida' };
    }
    cambios.fecha = fecha;
  }

  if (p.rol !== undefined) {
    const rol = String(p.rol) === 'admin' ? 'admin' : 'user';
    if (esPropia && rol !== 'admin') {
      return { ok: false, error: 'No puedes quitarte a ti mismo el rol de administrador' };
    }
    if (reg.datos.rol === 'admin' && reg.datos.activo === 'SI' && rol !== 'admin'
      && adminsActivos_(ss, reg.datos.usuario) < 1) {
      return { ok: false, error: 'Debe quedar al menos un administrador activo' };
    }
    cambios.rol = rol;
  }

  if (!Object.keys(cambios).length) return { ok: false, error: 'No hay cambios para guardar' };
  guardarUsuario_(reg, cambios);
  return { ok: true, usuario: cambios.usuario || reg.datos.usuario,
    nombre: cambios.nombre !== undefined ? cambios.nombre : reg.datos.nombre,
    rol: cambios.rol || reg.datos.rol,
    relogin: esPropia && !!cambios.usuario,
    mensaje: 'Datos del usuario actualizados.' };
}

/** Atajo para el botón de rol: alterna administrador / usuario. */
function cambiarRol_(ses, ss, p) {
  const reg = buscarUsuario_(ss, p.usuario);
  if (!reg) return { ok: false, error: 'Ese usuario no existe' };
  const rol = String(p.rol) === 'admin' ? 'admin' : 'user';
  return editarUsuario_(ses, ss, { usuario: reg.datos.usuario, rol: rol });
}

/** Elimina la cuenta. Su pestaña queda como respaldo oculto, no se borra. */
function eliminarUsuario_(ses, ss, p) {
  const reg = buscarUsuario_(ss, p.usuario);
  if (!reg) return { ok: false, error: 'Ese usuario no existe' };
  if (reg.datos.usuario === ses.datos.usuario) {
    return { ok: false, error: 'No puedes eliminar tu propia cuenta' };
  }
  if (reg.datos.rol === 'admin' && reg.datos.activo === 'SI'
    && adminsActivos_(ss, reg.datos.usuario) < 1) {
    return { ok: false, error: 'Debe quedar al menos un administrador activo' };
  }
  const hoja = reg.datos.hoja;
  reg.hojaH.deleteRow(reg.fila);
  let respaldo = '';
  if (hoja && hoja !== HOJA_USUARIOS) {
    const usada = usuarios_(ss).some(function (r) { return r.datos.hoja === hoja; });
    const sh = usada ? null : ss.getSheetByName(hoja);
    if (sh) {
      respaldo = ('~eliminado-' + hoja + '-' + Date.now()).slice(0, 99);
      try { sh.setName(respaldo); } catch (err) { respaldo = ''; }
      try { sh.hideSheet(); } catch (err) {}
    }
  }
  return { ok: true, usuario: reg.datos.usuario, hoja: hoja, respaldo: respaldo,
    mensaje: respaldo ? 'Usuario eliminado. Su pestaña quedó oculta como respaldo.'
      : 'Usuario eliminado.' };
}

function respuesta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function jsonp(callback, obj) {
  return ContentService.createTextOutput(callback + '(' + JSON.stringify(obj) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

/** Guarda el resultado del último envío de ESE usuario (no se mezcla con otros). */
function guardarDiag(obj, usuario) {
  try {
    const clave = 'DIAG_' + (normalizarAlias_(usuario) || 'global');
    PropertiesService.getScriptProperties().setProperty(clave, JSON.stringify(
      Object.assign({ hora: new Date().toISOString(), version: VERSION }, obj)));
  } catch (err) {}
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ses = sesionDeToken_(data.token);
    if (!ses) return respuesta({ ok: false, caducada: true, error: 'Sesión expirada' });
    const ss = ses.ss;
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    let res;
    try {
      // Las acciones del panel admin también escriben: van por POST para no
      // dejar cédula ni contraseñas en la URL de una petición GET.
      if (String(data.accion || '').indexOf('admin_') === 0) {
        res = accionAdmin_(ses, data, String(data.accion));
      } else if (data.modo === 'cargar') {
        res = cargarCronograma(ss, data, ses);
      } else {
        res = escribirEstados(ss, data, ses);
      }
    } finally {
      lock.releaseLock();
    }
    if (String(data.accion || '').indexOf('admin_') === 0) return respuesta(res);
    guardarDiag(Object.assign({ ok: res.ok !== false, modo: data.modo,
      hoja: ses.datos.hoja || '', id: String(ss.getId()).slice(0, 6) + '…' + String(ss.getId()).slice(-4),
      recibidas: (data.filas || []).length }, res, { diag: diagEscritura }), ses.datos.usuario);
    return respuesta(res);
  } catch (err) {
    try { LockService.getScriptLock().releaseLock(); } catch (_) {}
    return respuesta({ ok: false, error: String(err) });
  }
}

/** Reemplaza SOLO la pestaña de este usuario con la hoja del Excel que subió. */
function cargarCronograma(ss, data, ses) {
  const nombre = String(ses && ses.datos && ses.datos.hoja || '').trim();
  if (!nombre || nombre === HOJA_USUARIOS) {
    return { ok: false, error: 'Tu cuenta no tiene una hoja asignada. Pide al administrador que la cree.' };
  }
  const valores = data.valores || [];
  if (!valores.length) return { ok: false, error: 'El Excel no trae filas' };

  // Solo se reemplaza la pestaña de este usuario. Las demás cuentas y
  // _USUARIOS quedan intactas. Primero se renombra la vieja como respaldo:
  // si falla la creación de la nueva, se restaura y no se pierden datos.
  const vieja = ss.getSheetByName(nombre);
  let respaldo = '';
  if (vieja) {
    respaldo = ('~respaldo-' + nombre + '-' + Date.now()).slice(0, 99);
    try { vieja.setName(respaldo); } catch (err) { respaldo = ''; }
  }
  let hoja;
  try { hoja = ss.insertSheet(nombre); }
  catch (err) {
    if (vieja && respaldo) { try { vieja.setName(nombre); } catch (_) {} }
    return { ok: false, error: 'No se pudo crear tu pestaña "' + nombre + '": ' + String(err) };
  }
  if (vieja) { try { ss.deleteSheet(vieja); } catch (err) {} }

  const nFil = valores.length;
  let nCol = 1;
  valores.forEach(function (f) { if (f.length > nCol) nCol = f.length; });

  const columnas = data.columnas || {};
  const colSerial = Number(columnas.serial) + 1;                       // 1-based
  const primeraFilaDatos = Number(columnas.headerRow || 0) + 1;        // índice 0-based
  const vals = [], fondos = [], letras = [], negritas = [], tamanos = [], alineados = [];
  for (let i = 0; i < nFil; i++) {
    const fila = valores[i] || [];
    const rv = [], ff = [], fl = [], fn = [], fs = [], fa = [];
    for (let j = 0; j < nCol; j++) {
      const est = (data.estilos && data.estilos[i] && data.estilos[i][j]) || {};
      let v = fila[j] == null ? '' : fila[j];
      const tipo = data.tipos && data.tipos[i] && data.tipos[i][j];
      if (tipo === 'd' && v) {
        const p = String(v).slice(0, 10).split('-');
        if (p.length === 3) v = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
      }
      rv.push(v);

      const bg = hex6(est.bg);
      ff.push(bg ? '#' + bg : '#ffffff');
      let fg = hex6(est.fg);
      if (!fg) fg = esOscuro(bg) ? 'ffffff' : '000000';
      // El número de inventario siempre en negro; solo cambia el fondo de la celda.
      fl.push((j + 1 === colSerial && i >= primeraFilaDatos) ? '#000000' : '#' + fg);
      fn.push(est.b ? 'bold' : 'normal');
      fs.push(Number(est.sz || 10));
      let al = String(est.al || 'left');
      if (['left', 'center', 'right'].indexOf(al) < 0) al = 'left';
      fa.push(al);
    }
    vals.push(rv); fondos.push(ff); letras.push(fl);
    negritas.push(fn); tamanos.push(fs); alineados.push(fa);
  }

  const rango = hoja.getRange(1, 1, nFil, nCol);
  rango.setValues(vals);
  rango.setBackgrounds(fondos);
  rango.setFontColors(letras);
  rango.setFontWeights(negritas);
  rango.setFontSizes(tamanos);
  rango.setHorizontalAlignments(alineados);

  (data.merges || []).forEach(function (m) {
    try { hoja.getRange(m[0] + 1, m[1] + 1, m[2] - m[0] + 1, m[3] - m[1] + 1).merge(); } catch (err) {}
  });
  (data.cols || []).forEach(function (w, i) {
    if (w) { try { hoja.setColumnWidth(i + 1, Math.round(w)); } catch (err) {} }
  });
  (data.rows || []).forEach(function (h, i) {
    if (h) { try { hoja.setRowHeight(i + 1, Math.round(h)); } catch (err) {} }
  });
  try { hoja.setFrozenRows(Number(data.congelar || 1)); } catch (err) {}

  const aplicadas = aplicarEstados(hoja, data.filas || [], data.columnas);
  return { ok: true, hoja: nombre, filas: nFil, columnas: nCol,
    combinaciones: (data.merges || []).length, estadosAplicados: aplicadas };
}

/** Clave de área sin acentos ni espacios repetidos para comparar Excel y Sheet. */
function normZona(valor) {
  return String(valor || '').replace(/\s+/g, ' ').trim().toUpperCase()
    .replace(/[ÁÀÄÅ]/g, 'A').replace(/[ÉÈË]/g, 'E').replace(/[ÍÌÏ]/g, 'I')
    .replace(/[ÓÒÖ]/g, 'O').replace(/[ÚÙÜ]/g, 'U').replace(/Ñ/g, 'N');
}

/** Normaliza 0xFF92D050 / FF92D050 / 92D050 a 92D050 (o ''). */
function hex6(valor) {
  let h = String(valor || '').replace(/^0x/i, '').toUpperCase();
  if (h.length === 8 && h.slice(0, 2) === 'FF') h = h.slice(2);
  return h.length === 6 ? h : '';
}

function esOscuro(hex) {
  const h = String(hex || '');
  if (h.length !== 6) return false;
  const r = parseInt(h.slice(0, 2), 16), g = parseInt(h.slice(2, 4), 16), b = parseInt(h.slice(4, 6), 16);
  if (isNaN(r) || isNaN(g) || isNaN(b)) return false;
  return (r * 299 + g * 587 + b * 114) / 1000 < 140;
}

/** Escribe los resultados por equipo en la hoja del usuario de la sesión. */
function escribirEstados(ss, data, ses) {
  const nombre = String(ses && ses.datos && ses.datos.hoja || '').trim();
  const hoja = nombre ? ss.getSheetByName(nombre) : null;
  // NUNCA crear hojas aquí ni aceptar el nombre que manda la app: la pestaña
  // sale del registro de usuarios, así nadie puede escribir en la de otro.
  if (!hoja) return { ok: false, error: 'Tu pestaña no existe. Vuelve a subir tu cronograma desde la app.' };
  const aplicadas = aplicarEstados(hoja, data.filas || [], data.columnas);
  return { ok: true, hoja: hoja.getName(), modo: data.modo || 'fila',
    recibidas: (data.filas || []).length, escritas: aplicadas };
}

/** Pinta y llena SOLO los equipos realmente registrados. No toca el resto. */
function aplicarEstados(hoja, filas, columnas) {
  const registrados = (filas || []).filter(function (f) {
    return f.estado && f.estado !== 'PENDIENTE';
  });
  const desmarcar = (filas || []).filter(function (f) { return f.estado === 'PENDIENTE' && f.serial; });
  // Nada de registros = nada de cambios. Así el formato original se mantiene
  // intacto mientras se entra/sale de la app o corre el auto-sync.
  diagEscritura = { filas: registrados.length, existentes: 0, nuevos: 0, areaFallback: 0, fallos: [] };
  if (!registrados.length && !desmarcar.length) return 0;

  const col = detectarColumnas(hoja, columnas);
  const filaEnc = col.filaEncabezado;
  const ancho = Math.max(hoja.getLastColumn(), 12);
  const anchoArea = Math.max(col.edificio, col.piso, col.oficina);

  /**
   * Serial -> fila y área -> ÚLTIMA fila real de esa área.
   * Las columnas combinadas (A2:A50, C2:C20...) solo guardan el valor en la
   * primera fila; se rellena hacia abajo para conocer el área de CADA fila.
   * Se recalcula antes de cada inserción porque insertRowsAfter corre las filas.
   */
  function mapaActual() {
    const ultima = Math.max(hoja.getLastRow(), filaEnc);
    const n = Math.max(ultima - filaEnc, 0);
    const todo = n ? hoja.getRange(filaEnc + 1, 1, n, ancho).getValues() : [];
    const porSerial = {}, porClave = {}, ultimaZona = {}, vacias = {}, zonas = {};
    let ed = '', pi = '', of = '';
    for (let i = 0; i < n; i++) {
      const fila = filaEnc + 1 + i;
      const vE = normZona(todo[i][col.edificio - 1]);
      const vP = normZona(todo[i][col.piso - 1]);
      const vO = normZona(todo[i][col.oficina - 1]);
      if (vE) ed = vE;
      if (vP) pi = vP;
      if (vO) of = vO;
      const zona = [ed, pi, of].join('|');
      const serialTexto = String(todo[i][col.serial - 1] || '').trim();
      const k = serialTexto.replace(/\D/g, '');
      // Solo las filas con equipo real marcan el final del área. Así una fila
      // vacía o un borde combinado no empuja las altas más abajo de lo debido.
      if (serialTexto && zona.replace(/\|/g, '')) {
        ultimaZona[zona] = fila;
        if (zonas[zona]) zonas[zona].ultima = fila;
        else zonas[zona] = { ed: ed, pi: pi, of: of, ultima: fila, zona: zona };
      }
      const claveFila = col.clave ? String(todo[i][col.clave - 1] || '').trim() : '';
      if (claveFila) porClave[claveFila] = fila;
      if (k) porSerial[k] = fila;
      else if (todo[i].every(function (v) { return !String(v || '').trim(); })) {
        // Fila que un sync anterior dejó en blanco: se reutiliza en vez de
        // insertar otra (evita el "doble celda" al guardar de nuevo).
        if (!vacias[zona]) vacias[zona] = [];
        vacias[zona].push(fila);
      }
    }
    return { porSerial: porSerial, porClave: porClave, ultimaZona: ultimaZona,
      vacias: vacias, zonas: Object.keys(zonas).map(function (k) { return zonas[k]; }), ultima: ultima };
  }
  const zonaDe = function (f) {
    return [f.edificio, f.piso, f.oficina].map(normZona).join('|');
  };
  const claveSerial = function (v) { return String(v || '').replace(/\D/g, ''); };

  /**
   * Busca la última fila real del área. Primero exige coincidencia exacta;
   * si la app trae vacío edificio, piso u oficina, acepta una coincidencia
   * única usando solo los campos que sí trae. Si hay duda, devuelve 0 y el
   * alta se va al final, pero nunca a un área equivocada.
   */
  function buscarBase(m, f) {
    const ed = normZona(f.edificio), pi = normZona(f.piso), of = normZona(f.oficina);
    const exacta = [ed, pi, of].join('|');
    if (m.ultimaZona[exacta]) return m.ultimaZona[exacta];
    const valores = { ed: ed, pi: pi, of: of };
    const claves = ['ed', 'pi', 'of'];
    const vacios = claves.filter(function (k) { return !valores[k]; });
    const combinaciones = [claves];
    if (vacios.length === 1) {
      combinaciones.push(claves.filter(function (k) { return k !== vacios[0]; }));
    } else if (vacios.length === 2) {
      combinaciones.push(claves.filter(function (k) { return vacios.indexOf(k) < 0; }));
    }
    for (let c = 0; c < combinaciones.length; c++) {
      const campos = combinaciones[c];
      if (!campos.length || campos.some(function (k) { return !valores[k]; })) continue;
      const candidatas = (m.zonas || []).filter(function (z) {
        return campos.every(function (k) { return z[k] === valores[k]; });
      });
      if (candidatas.length === 1) return candidatas[0].ultima;
    }
    return 0;
  }
  const COLS_ESCRITAS = [col.edificio, col.piso, col.oficina, col.serial, col.tipo,
    col.ejecutada, col.tecnico, col.semestre, col.duracion, col.seguimiento, col.observaciones,
    col.serialEquipo, col.clave];

  /**
   * breakApart() solo funciona si el rango cubre la combinación COMPLETA.
   * Por eso se piden las combinaciones reales con getMergedRanges() y se parte
   * únicamente la que toca la fila que vamos a escribir; después se vuelve a
   * unir el trozo de arriba y el de abajo para conservar el formato.
   */
  // getMergedRanges() es costoso: antes se pedía para CADA fila registrada.
  // Se calcula una vez y solo se refresca cuando una combinación se parte o
  // cuando se inserta una fila (que corre los índices).
  let mergesCache = null;
  function mergesActuales() {
    if (!mergesCache) {
      const n = Math.max(hoja.getLastRow() - filaEnc, 1);
      mergesCache = hoja.getRange(filaEnc + 1, 1, n, ancho).getMergedRanges().map(function (mr) {
        let valor = '';
        try { valor = mr.getValue(); } catch (err) {}
        return { ini: mr.getRow(), fin: mr.getRow() + mr.getNumRows() - 1,
          c0: mr.getColumn(), nc: mr.getNumColumns(), valor: valor };
      });
    }
    return mergesCache;
  }

  function romperCombinadas(fila) {
    try {
      const lista = mergesActuales();
      let toco = false;
      lista.forEach(function (m) {
        if (fila < m.ini || fila > m.fin) return;
        toco = true;
        try { hoja.getRange(m.ini, m.c0, m.fin - m.ini + 1, m.nc).breakApart(); }
        catch (err) { diagEscritura.fallos.push('unir fila ' + fila + ': ' + String(err)); }
        try { if (fila > m.ini) hoja.getRange(m.ini, m.c0, fila - m.ini, m.nc).merge(); } catch (err) {}
        try {
          if (fila < m.fin) {
            const abajo = hoja.getRange(fila + 1, m.c0, m.fin - fila, m.nc);
            abajo.setValue(m.valor); abajo.merge();
          }
        } catch (err) {}
      });
      if (toco) mergesCache = null;
    } catch (err) {
      mergesCache = null;
      // Compatibilidad: si getMergedRanges no está, se parten columnas enteras.
      COLS_ESCRITAS.forEach(function (c) {
        try { hoja.getRange(filaEnc + 1, c, Math.max(hoja.getLastRow() - filaEnc, 1), 1).breakApart(); } catch (e) {}
      });
    }
  }

  function escribir(f, fila) {
    if (f.estado === 'PENDIENTE') {
      romperCombinadas(fila);
      try { hoja.getRange(fila, col.serial).setBackground('#ffffff').setFontColor('#000000'); } catch (err) {}
      return;
    }
    romperCombinadas(fila);
    const campos = [
      [col.edificio, f.edificio], [col.piso, f.piso], [col.oficina, f.oficina],
      [col.serial, f.serial], [col.tipo, f.tipo],
      // FECHA PROGRAMADA no se toca.
      [col.ejecutada, f.fecha], [col.tecnico, f.tecnico], [col.semestre, f.semestre],
      [col.duracion, f.horasTexto || f.horas], [col.seguimiento, ''],
      [col.observaciones, f.observaciones], [col.serialEquipo, f.serialEquipo || ''],
      [col.clave, f.clave || f.serial || ''],
    ];
    // Antes: 11 llamadas setValue por equipo. Ahora: 2 setValues (se salta
    // FECHA PROGRAMADA para no convertir una posible fórmula en texto).
    function aplicarSegmento(pares) {
      if (!pares.length) return;
      let min = Infinity, max = -Infinity;
      pares.forEach(function (p) { min = Math.min(min, p[0]); max = Math.max(max, p[0]); });
      try {
        const rango = hoja.getRange(fila, min, 1, max - min + 1);
        const vals = rango.getValues()[0];
        pares.forEach(function (p) { vals[p[0] - min] = p[1] == null ? '' : p[1]; });
        rango.setValues([vals]);
      } catch (err) {
        pares.forEach(function (p) {
          try { hoja.getRange(fila, p[0]).setValue(p[1] == null ? '' : p[1]); }
          catch (e) { diagEscritura.fallos.push('fila ' + fila + ' col ' + p[0] + ': ' + String(e)); }
        });
      }
    }
    aplicarSegmento(campos.filter(function (p) { return p[0] < col.programada; }));
    aplicarSegmento(campos.filter(function (p) { return p[0] > col.programada; }));
    const fondo = FONDOS[f.estado] || FONDOS.PENDIENTE;
    try {
      hoja.getRange(fila, col.serial).setBackground(fondo).setFontColor('#000000');
    } catch (err) { diagEscritura.fallos.push('fila ' + fila + ' color: ' + String(err)); }

    // Verificación real: si el serial o el color no quedaron, partimos todas
    // las columnas de la zona y repetimos. Así nunca queda una fila en blanco.
    const eco = claveSerial(hoja.getRange(fila, col.serial).getValue());
    const ecoBg = String(hoja.getRange(fila, col.serial).getBackground() || '').toLowerCase();
    if (eco !== claveSerial(f.serial) || ecoBg !== fondo.toLowerCase()) {
      const n = Math.max(hoja.getLastRow() - filaEnc, 1);
      COLS_ESCRITAS.forEach(function (c) {
        try { hoja.getRange(filaEnc + 1, c, n, 1).breakApart(); } catch (err) {}
      });
      mergesCache = null;
      aplicarSegmento(campos.filter(function (p) { return p[0] < col.programada; }));
      aplicarSegmento(campos.filter(function (p) { return p[0] > col.programada; }));
      try { hoja.getRange(fila, col.serial).setBackground(fondo).setFontColor('#000000'); } catch (err) {}
    }
  }

  // 1) Existentes: sus filas NO cambian. Se escriben ANTES de insertar nada,
  //    para que el color y los datos caigan en el serial correcto.
  const mapa = mapaActual();
  const existentes = [], nuevos = [];
  registrados.concat(desmarcar).forEach(function (f) {
    const k = claveSerial(f.serial);
    const claveF = String(f.clave || '').trim();
    // Primero por la clave interna (permite dos filas con el mismo serial);
    // si la fila es del Excel original todavía no tiene clave, se busca por serial.
    if (claveF && mapa.porClave[claveF]) existentes.push({ f: f, fila: mapa.porClave[claveF] });
    else if (!f.nuevaUbicacion && mapa.porSerial[k]) existentes.push({ f: f, fila: mapa.porSerial[k] });
    else if (f.estado !== 'PENDIENTE') nuevos.push(f);
  });
  diagEscritura.existentes = existentes.length;
  diagEscritura.nuevos = nuevos.length;
  existentes.forEach(function (d) { escribir(d.f, d.fila); });

  // 2) Nuevos: primero reutilizan una fila vacía que haya dejado un sync
  //    anterior; si no la hay, se insertan JUSTO DESPUÉS de la última fila de
  //    su área (junto a Antiguo Masira, no al final). Se recalcula el mapa en
  //    cada inserción para no escribir nunca sobre índices viejos.
  nuevos.forEach(function (f) {
    const m = mapaActual();
    const zona = zonaDe(f);
    const libre = (m.vacias[zona] || [])[0];
    if (libre) { escribir(f, libre); return; }
    const base = buscarBase(m, f);
    if (!base) diagEscritura.areaFallback++;
    const destino = base || m.ultima;
    hoja.insertRowsAfter(destino, 1);
    mergesCache = null; // las combinaciones se corrieron con la fila nueva
    escribir(f, destino + 1);
  });

  return registrados.length + desmarcar.length;
}

function detectarColumnas(hoja, datos) {
  const cols = datos || {};
  const ancho = Math.max(hoja.getLastColumn(), 12);
  const maxFilas = Math.min(hoja.getLastRow(), 15);
  let filaEnc = 1;
  for (let r = 1; r <= maxFilas; r++) {
    const valores = hoja.getRange(r, 1, 1, ancho).getValues()[0];
    if (valores.some(function (v) { return /serial/i.test(String(v || '')); })) { filaEnc = r; break; }
  }
  const encontradas = {};
  hoja.getRange(filaEnc, 1, 1, ancho).getValues()[0].forEach(function (valor, i) {
    const texto = String(valor || '');
    for (const clave in PATRONES) {
      if (PATRONES[clave].test(texto) && !encontradas[clave]) encontradas[clave] = i + 1;
    }
  });
  const en = function (clave, defecto) {
    return encontradas[clave] || (typeof cols[clave] === 'number' ? cols[clave] + 1 : defecto);
  };
  // El serial del equipo es una columna opcional nueva: si no existe, se
  // crea al final de la hoja sin dañar el cronograma existente.
  let serialEquipo = encontradas.serialEquipo || (typeof cols.serialEquipo === 'number' ? cols.serialEquipo + 1 : 0);
  if (!serialEquipo) {
    serialEquipo = Math.max(hoja.getLastColumn() + 1, 13);
    try { hoja.getRange(filaEnc, serialEquipo).setValue('SERIAL EQUIPO'); } catch (err) {}
  }
  // Columna interna para reconocer cada fila aunque haya seriales repetidos
  // (equipo reubicado: se conserva la fila original y se agrega otra).
  let claveCol = encontradas.clave || (typeof cols.clave === 'number' ? cols.clave + 1 : 0);
  if (!claveCol) {
    claveCol = Math.max(serialEquipo + 1, hoja.getLastColumn() + 1);
    try {
      hoja.getRange(filaEnc, claveCol).setValue('CLAVE REGISTRO');
      if (hoja.hideColumns) hoja.hideColumns(claveCol);
    } catch (err) {}
  } else {
    try { if (hoja.hideColumns) hoja.hideColumns(claveCol); } catch (err) {}
  }
  return {
    filaEncabezado: filaEnc,
    edificio: en('edificio', 1), piso: en('piso', 2), oficina: en('oficina', 3),
    serial: en('serial', 4), tipo: en('tipo', 5), programada: en('programada', 6),
    ejecutada: en('ejecutada', 7), tecnico: en('tecnico', 8), semestre: en('semestre', 9),
    duracion: en('duracion', 10), seguimiento: en('seguimiento', 11), observaciones: en('observaciones', 12),
    serialEquipo: serialEquipo, clave: claveCol,
  };
}

/** Punto de entrada JSONP: login, recuperación, panel admin y lectura del Sheet. */
function doGet(e) {
  const p = e.parameter || {};
  const cb = /^[A-Za-z_$][\w$]*$/.test(String(p.callback || '')) ? String(p.callback) : 'prevPull';
  try {
    const accion = String(p.accion || 'pull');
    if (accion === 'ping') return jsonp(cb, { ok: true, version: VERSION });
    if (accion === 'login') return jsonp(cb, login_(p));
    if (accion === 'recuperar') return jsonp(cb, recuperar_(p));

    const ses = sesionDeToken_(p.token);
    if (!ses) return jsonp(cb, { ok: false, caducada: true, error: 'Sesión expirada. Entra de nuevo.' });

    if (accion === 'cambiar') return jsonp(cb, cambiarPass_(ses, p));
    if (accion === 'logout') return jsonp(cb, cerrarSesion_(ses));
    if (accion.indexOf('admin_') === 0) return jsonp(cb, accionAdmin_(ses, p, accion));
    if (accion === 'datos') return jsonp(cb, datosIniciales_(ses));
    return jsonp(cb, pullDatos_(ses, p));
  } catch (err) {
    return jsonp(cb, { ok: false, error: String(err) });
  }
}

/** Lee SOLO la pestaña del usuario dueño del token. */
function pullDatos_(ses, p) {
  const nombre = String(ses.datos.hoja || '').trim();
  const hoja = nombre ? ses.ss.getSheetByName(nombre) : null;
  if (!hoja) return { ok: false, error: 'Tu pestaña no existe. Vuelve a subir tu cronograma desde la app.' };
  if (hoja.getLastRow() < 1) {
    return { ok: true, version: VERSION, hoja: nombre, columnas: null, filas: [],
      vacia: true, generado: new Date().toISOString() };
  }
  const col = detectarColumnas(hoja, null);
  const ultima = hoja.getLastRow();
  const filas = [];
  if (ultima > col.filaEncabezado) {
    const ancho = Math.max(hoja.getLastColumn(), 12);
    const rango = hoja.getRange(col.filaEncabezado + 1, 1, ultima - col.filaEncabezado, ancho);
    const vals = rango.getValues();
    const fondos = rango.getBackgrounds();
    let ed = '', pi = '', of = '';
    for (let i = 0; i < vals.length; i++) {
      // Las columnas de área suelen venir combinadas: el valor solo está en
      // la primera fila. Se rellena hacia abajo para ubicar altas nuevas.
      if (String(vals[i][col.edificio - 1] || '').trim()) ed = String(vals[i][col.edificio - 1]).trim();
      if (String(vals[i][col.piso - 1] || '').trim()) pi = String(vals[i][col.piso - 1]).trim();
      if (String(vals[i][col.oficina - 1] || '').trim()) of = String(vals[i][col.oficina - 1]).trim();
      const serial = String(vals[i][col.serial - 1] || '').trim();
      if (!serial) continue;
      const estado = estadoDeColor(fondos[i][col.serial - 1]);
      const fechaRaw = vals[i][col.ejecutada - 1];
      const fecha = fechaRaw instanceof Date
        ? Utilities.formatDate(fechaRaw, 'America/Bogota', 'yyyy-MM-dd HH:mm')
        : String(fechaRaw || '');
      const horasTexto = String(vals[i][col.duracion - 1] || '');
      const observaciones = String(vals[i][col.observaciones - 1] || '');
      // Se envían cambios de color aunque no traigan fecha/observaciones.
      // Si el usuario quitó el color (blanco/sin estado) pero la fila tiene
      // datos de ejecución, la mandamos como PENDIENTE para que la app la
      // desmarque y no la cuente.
      const serialEquipo = col.serialEquipo ? String(vals[i][col.serialEquipo - 1] || '') : '';
      const claveFila = col.clave ? String(vals[i][col.clave - 1] || '').trim() : '';
      const teniaDatos = !!(fecha || horasTexto || observaciones || String(vals[i][col.tecnico - 1] || '').trim() || serialEquipo);
      const filaSheet = col.filaEncabezado + 1 + i;
      if (!estado || estado === 'PENDIENTE') {
        if (teniaDatos) filas.push({ serial: serial, clave: claveFila || serial, serialEquipo: serialEquipo, estado: 'PENDIENTE', edificio: ed, piso: pi, oficina: of, fila: filaSheet, tipo: String(vals[i][col.tipo - 1] || ''), fecha: fecha, tecnico: String(vals[i][col.tecnico - 1] || ''), semestre: String(vals[i][col.semestre - 1] || ''), horasTexto: horasTexto, observaciones: observaciones });
        continue;
      }
      filas.push({
        serial: serial,
        clave: claveFila || serial,
        serialEquipo: serialEquipo,
        estado: estado,
        edificio: ed,
        piso: pi,
        oficina: of,
        fila: filaSheet,
        tipo: String(vals[i][col.tipo - 1] || ''),
        fecha: fecha,
        tecnico: String(vals[i][col.tecnico - 1] || ''),
        semestre: String(vals[i][col.semestre - 1] || ''),
        horasTexto: horasTexto,
        observaciones: observaciones,
      });
    }
  }
  let ultimo = null;
  try {
    ultimo = JSON.parse(PropertiesService.getScriptProperties()
      .getProperty('DIAG_' + normalizarAlias_(ses.datos.usuario)) || 'null');
  } catch (err) {}
  return { ok: true, version: VERSION, ultimo: ultimo,
    hoja: nombre, columnas: col, filas: filas, generado: new Date().toISOString() };
}

/** Columnas del backend (1-based) al formato que entiende la app (0-based). */
function columnasApp_(col) {
  const out = { headerRow: Math.max(0, Number(col.filaEncabezado || 1) - 1) };
  ['edificio', 'piso', 'oficina', 'serial', 'tipo', 'programada', 'ejecutada',
    'tecnico', 'semestre', 'duracion', 'seguimiento', 'observaciones',
    'serialEquipo', 'clave'].forEach(function (k) {
    out[k] = Math.max(0, Number(col[k] || 1) - 1);
  });
  return out;
}

/** Devuelve la pestaña completa (valores + registros) para reconstruir la app
 *  cuando el teléfono se instaló/actualizó y perdió el cronograma local. */
function datosIniciales_(ses) {
  const nombre = String(ses.datos.hoja || '').trim();
  const hoja = nombre ? ses.ss.getSheetByName(nombre) : null;
  if (!hoja) return { ok: false, error: 'Tu pestaña no existe. Pide al administrador que la cree.' };
  const pull = pullDatos_(ses, {});
  const ultima = hoja.getLastRow();
  if (ultima < 1) {
    return { ok: true, version: VERSION, hoja: nombre, valores: [], columnas: null,
      filas: [], vacia: true, generado: new Date().toISOString() };
  }
  const ancho = Math.max(hoja.getLastColumn(), 12);
  const valores = hoja.getRange(1, 1, ultima, ancho).getValues().map(function (fila) {
    return fila.map(function (v) {
      if (v instanceof Date) return Utilities.formatDate(v, 'America/Bogota', 'yyyy-MM-dd HH:mm');
      return v == null ? '' : v;
    });
  });
  return { ok: true, version: VERSION, hoja: nombre,
    columnas: columnasApp_(pull.columnas || detectarColumnas(hoja, null)),
    valores: valores, filas: pull.filas || [], vacia: false,
    generado: pull.generado || new Date().toISOString() };
}
