/**
 * MedExpert · Servicio de datos de los dashboards (acceso con clave por dispensario)
 *
 * Va en el MISMO proyecto de Apps Script que CrearDashboardsDispensarios.gs (usa RAIZ_ID y REGISTRO).
 * La página web le manda el dispensario y la clave que escribió la persona; si la clave coincide con
 * la columna "clave" del registro (o es la clave maestra de MedExpert), devuelve los datos de ese
 * dispensario. Las hojas pueden quedar privadas.
 *
 * Propiedades del script (Configuración del proyecto > Propiedades del script):
 *   CLAVE_MAESTRA  clave del personal de MedExpert: abre todos los dashboards y la lista
 *   ACCESO_SEGURO  "si" cuando la página ya usa este servicio: desde ahí el script deja las hojas privadas
 *
 * Publicar: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario
 * y copiar la URL (/exec) en google-config.js (SERVICIO_URL).
 */
const INTENTOS_MAX = 5;          // claves equivocadas seguidas antes de cada bloqueo
// Bloqueos que van subiendo: 5 min, 10 min, 20 min, 1 h, 5 h y 20 h (se queda en 20 h)
const BLOQUEOS_MIN = [5, 10, 20, 60, 300, 1200];
const OLVIDO_MS = 24 * 3600 * 1000;  // 24 h sin fallos: vuelve a empezar desde 5 min
const CACHE_SEG = 60;

function doGet() {
  return json_({ ok: true, servicio: 'Dashboards MedExpert' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents) } catch (x) { return json_({ error: 'pedido' }) }
  const clave = String(req.clave || '').trim();
  const maestra = PropertiesService.getScriptProperties().getProperty('CLAVE_MAESTRA') || '';
  const esMaestra = !!maestra && iguales_(clave, maestra);
  const publico = c => ({ id: c.id, nombre: c.nombre, logo: c.logo, fondo: c.fondo });

  // Si el enlace corresponde a un dispensario (para mostrar "no existe" sin pedir clave)
  if (req.accion === 'existe') {
    const id = String(req.cliente || '').toLowerCase().slice(0, 80);
    return json_({ existe: leerRegistro_().some(x => x.id === id) });
  }
  if (req.accion === 'clientes') {
    const b = esMaestra ? 0 : bloqueado_('_lista');
    if (b) return json_({ error: 'bloqueado', minutos: b });
    if (!esMaestra) return json_(fallo_('_lista'));
    acierto_('_lista');
    return json_({ clientes: leerRegistro_().map(c => Object.assign(publico(c), { bloqueado: bloqueado_(c.id) })) });
  }
  // Solo con la clave maestra: quita el bloqueo de un dispensario al instante
  if (req.accion === 'desbloquear') {
    const b = esMaestra ? 0 : bloqueado_('_lista');
    if (b) return json_({ error: 'bloqueado', minutos: b });
    if (!esMaestra) return json_(fallo_('_lista'));
    guardarEstado_(String(req.cliente || '').toLowerCase().slice(0, 80), null);
    return json_({ ok: true });
  }
  if (req.accion === 'datos') {
    const id = String(req.cliente || '').toLowerCase().slice(0, 80);
    // La clave maestra entra siempre, aunque el dashboard esté bloqueado, y quita el bloqueo
    const b = esMaestra ? 0 : bloqueado_(id);
    if (b) return json_({ error: 'bloqueado', minutos: b });
    const c = leerRegistro_().find(x => x.id === id);
    // Mismo mensaje si no existe o si la clave no coincide: no revela qué dispensarios hay
    if (!c || !(esMaestra || (c.clave && iguales_(clave, c.clave)))) return json_(fallo_(id));
    acierto_(id);
    return json_({ cliente: publico(c), csv: csvDe_(c.datos), cronograma: cronogramaDe_(c.carpeta) });
  }
  return json_({ error: 'pedido' });
}

function iguales_(a, b) {
  a = String(a); b = String(b);
  let d = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}

// Bloqueo por dispensario con tiempos que suben. Se guarda en las propiedades del script
// (duran más que la caché, que no llega a 20 h).
function estado_(id) {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('bloq_' + id)) || {} } catch (e) { return {} }
}
function guardarEstado_(id, e) {
  const p = PropertiesService.getScriptProperties();
  if (e) p.setProperty('bloq_' + id, JSON.stringify(e)); else p.deleteProperty('bloq_' + id);
}
// Minutos que faltan si está bloqueado; 0 si no
function bloqueado_(id) {
  const e = estado_(id);
  return e.hasta && e.hasta > Date.now() ? Math.ceil((e.hasta - Date.now()) / 60000) : 0;
}
function fallo_(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const ahora = Date.now();
    let e = estado_(id);
    if (e.ultimo && ahora - e.ultimo > OLVIDO_MS) e = {};
    e.fallos = (e.fallos || 0) + 1;
    e.ultimo = ahora;
    let minutos = 0;
    if (e.fallos >= INTENTOS_MAX) {
      e.nivel = Math.min((e.nivel || 0) + 1, BLOQUEOS_MIN.length);
      minutos = BLOQUEOS_MIN[e.nivel - 1];
      e.hasta = ahora + minutos * 60000;
      e.fallos = 0;
    }
    guardarEstado_(id, e);
    return minutos ? { error: 'bloqueado', minutos } : { error: 'clave', quedan: INTENTOS_MAX - e.fallos };
  } finally { lock.releaseLock() }
}
// Clave correcta: borra los fallos de ese dispensario
function acierto_(id) {
  if (PropertiesService.getScriptProperties().getProperty('bloq_' + id)) guardarEstado_(id, null);
}
// Para desbloquear a mano un dispensario: escribir su id y ejecutar
function desbloquear(id) {
  guardarEstado_(String(id || '').toLowerCase(), null);
}

// Lee el registro de clientes (con caché de 1 minuto)
function leerRegistro_() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('registro');
  if (c) return JSON.parse(c);
  const it = DriveApp.getFolderById(RAIZ_ID).getFilesByName(REGISTRO);
  if (!it.hasNext()) return [];
  const v = SpreadsheetApp.openById(it.next().getId()).getSheets()[0].getDataRange().getDisplayValues();
  const cab = v[0].map(s => String(s).trim().toLowerCase());
  const ix = n => cab.indexOf(n);
  const out = v.slice(1).filter(r => r[0] && r[ix('datos')]).map(r => ({
    id: String(r[0]).toLowerCase(),
    nombre: r[ix('nombre')],
    datos: r[ix('datos')],
    carpeta: ix('carpeta') >= 0 ? r[ix('carpeta')] : '',
    logo: ix('logo') >= 0 ? r[ix('logo')] : '',
    fondo: ix('fondo') >= 0 ? r[ix('fondo')] : '',
    clave: ix('clave') >= 0 ? String(r[ix('clave')]).trim() : '',
  }));
  const txt = JSON.stringify(out);
  if (txt.length < 90000) cache.put('registro', txt, CACHE_SEG);
  return out;
}

// Primera hoja de la planilla de datos, como CSV con los valores tal como se ven
function csvDe_(id) {
  const cache = CacheService.getScriptCache();
  const c = cache.get('csv_' + id);
  if (c) return c;
  const v = SpreadsheetApp.openById(id).getSheets()[0].getDataRange().getDisplayValues();
  const q = x => /[",\n\r]/.test(x) ? '"' + String(x).replace(/"/g, '""') + '"' : x;
  const csv = v.map(r => r.map(q).join(',')).join('\n');
  if (csv.length < 90000) cache.put('csv_' + id, csv, CACHE_SEG);
  return csv;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Clave nueva: mayúsculas, minúsculas, números y símbolos (al menos uno de cada uno), sin caracteres
// que se confunden (0/O, 1/l/I). Empieza siempre con letra para que Sheets no la tome como fórmula.
const CLAVE_GRUPOS = ['ABCDEFGHJKMNPQRSTUVWXYZ', 'abcdefghijkmnpqrstuvwxyz', '23456789', '!@#$%&*?'];
// Clave de un dispensario: empieza con la inicial del cliente (Confiteca → C…) y sigue al azar
function claveCliente_(nombre) {
  const ini = String(nombre || '').normalize('NFD').replace(/[^A-Za-z]/g, '').charAt(0).toUpperCase();
  return claveNueva_(10, ini);
}

// Cambia TODAS las claves de los dispensarios por claves nuevas con la inicial del cliente
function renovarTodasLasClaves() {
  const it = DriveApp.getFolderById(RAIZ_ID).getFilesByName(REGISTRO);
  if (!it.hasNext()) return;
  const hoja = SpreadsheetApp.openById(it.next().getId()).getSheets()[0];
  const v = hoja.getDataRange().getValues();
  const col = v[0].map(String).indexOf('clave');
  if (col < 0) return;
  const nuevas = v.slice(1).map(r => [r[0] ? claveCliente_(r[1]) : '']);
  if (nuevas.length) hoja.getRange(2, col + 1, nuevas.length, 1).setValues(nuevas);
  CacheService.getScriptCache().remove('registro');
  Logger.log('Claves nuevas: ' + nuevas.filter(x => x[0]).length);
}

function claveNueva_(largo, inicial) {
  largo = Math.max(8, largo || 10);
  const todos = CLAVE_GRUPOS.join('');
  // Bytes al azar (SHA-256 de UUID aleatorios); se descartan los que darían sesgo al usar el módulo
  let pila = [];
  const elegir = abc => {
    const tope = 256 - (256 % abc.length);
    for (;;) {
      if (!pila.length) pila = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid()).map(b => b + 128);
      const b = pila.pop();
      if (b < tope) return abc[b % abc.length];
    }
  };
  for (;;) {
    let s = inicial || elegir(CLAVE_GRUPOS[0]);
    for (let i = 1; i < largo; i++) s += elegir(todos);
    if (CLAVE_GRUPOS.every(g => [...s].some(c => g.indexOf(c) >= 0))) return s;
  }
}

// Reemplaza las claves con el formato anterior (ABCD-2345) por claves nuevas con símbolos.
// Las claves escritas a mano con otro formato no se tocan.
function renovarClavesAutomaticas() {
  const it = DriveApp.getFolderById(RAIZ_ID).getFilesByName(REGISTRO);
  if (!it.hasNext()) return;
  const hoja = SpreadsheetApp.openById(it.next().getId()).getSheets()[0];
  const v = hoja.getDataRange().getValues();
  const col = v[0].map(String).indexOf('clave');
  if (col < 0) return;
  let n = 0;
  for (let r = 1; r < v.length; r++) {
    if (/^[A-Z2-9]{4}-[A-Z2-9]{4}$/.test(String(v[r][col]))) { hoja.getRange(r + 1, col + 1).setValue(claveCliente_(v[r][1])); n++ }
  }
  CacheService.getScriptCache().remove('registro');
  Logger.log('Claves renovadas: ' + n);
}

// ---------------------------------------------------------------------------
// Cerrar las hojas: quita "Cualquier persona con el enlace" del registro y de todas las hojas
// _Datos_Dashboard y marca ACCESO_SEGURO = si. Ejecutar UNA vez cuando la página ya use claves.
// Los logos siguen públicos.
function cerrarAccesos() {
  PropertiesService.getScriptProperties().setProperty('ACCESO_SEGURO', 'si');
  const raiz = DriveApp.getFolderById(RAIZ_ID);
  let n = 0;
  const cerrar = f => {
    if (f.getSharingAccess() !== DriveApp.Access.PRIVATE) { f.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); n++ }
  };
  for (const it = raiz.getFilesByName(REGISTRO); it.hasNext();) cerrar(it.next());
  for (const cs = raiz.getFolders(); cs.hasNext();) {
    for (const it = cs.next().getFilesByType(MimeType.GOOGLE_SHEETS); it.hasNext();) {
      const f = it.next();
      if (f.getName().indexOf('Datos_Dashboard') >= 0) cerrar(f);
    }
  }
  Logger.log('Hojas cerradas: ' + n);
}

// Crea la clave maestra si aún no hay una y la muestra en el registro de ejecución.
// Para cambiarla: borrar la propiedad CLAVE_MAESTRA y volver a ejecutar.
// renovarClaveMaestra() la cambia directamente por una nueva.
// Clave maestra: 64 caracteres al azar (unos 390 bits). Guárdala en un gestor de contraseñas.
const LARGO_MAESTRA = 64;
function crearClaveMaestra() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CLAVE_MAESTRA')) props.setProperty('CLAVE_MAESTRA', claveNueva_(LARGO_MAESTRA));
  Logger.log('Clave maestra: ' + props.getProperty('CLAVE_MAESTRA'));
}

function renovarClaveMaestra() {
  PropertiesService.getScriptProperties().deleteProperty('CLAVE_MAESTRA');
  crearClaveMaestra();
}
