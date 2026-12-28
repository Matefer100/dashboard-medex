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
const INTENTOS_MAX = 8;          // claves equivocadas seguidas antes de bloquear
const BLOQUEO_SEG = 15 * 60;     // tiempo de bloqueo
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

  if (req.accion === 'clientes') {
    if (bloqueado_('_lista')) return json_({ error: 'bloqueado' });
    if (!esMaestra) { fallo_('_lista'); return json_({ error: 'clave' }) }
    return json_({ clientes: leerRegistro_().map(publico) });
  }
  if (req.accion === 'datos') {
    const id = String(req.cliente || '').toLowerCase().slice(0, 80);
    if (bloqueado_(id)) return json_({ error: 'bloqueado' });
    const c = leerRegistro_().find(x => x.id === id);
    // Mismo mensaje si no existe o si la clave no coincide: no revela qué dispensarios hay
    if (!c || !(esMaestra || (c.clave && iguales_(clave, c.clave)))) { fallo_(id); return json_({ error: 'clave' }) }
    return json_({ cliente: publico(c), csv: csvDe_(c.datos) });
  }
  return json_({ error: 'pedido' });
}

function iguales_(a, b) {
  a = String(a); b = String(b);
  let d = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}

// Cuenta claves equivocadas por dispensario; después de INTENTOS_MAX se bloquea BLOQUEO_SEG
function fallo_(id) {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('fallos_' + id) || 0) + 1;
  cache.put('fallos_' + id, String(n), BLOQUEO_SEG);
}
function bloqueado_(id) {
  return Number(CacheService.getScriptCache().get('fallos_' + id) || 0) >= INTENTOS_MAX;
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
function claveNueva_(largo) {
  largo = Math.max(8, largo || 10);
  const azar = () => {
    const out = [];
    while (out.length < 64) Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid()).forEach(b => out.push(b + 128));
    return out;
  };
  for (;;) {
    const b = azar(), todos = CLAVE_GRUPOS.join('');
    let s = CLAVE_GRUPOS[0][b[0] % CLAVE_GRUPOS[0].length];
    for (let i = 1; i < largo; i++) s += todos[b[i] % todos.length];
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
    if (/^[A-Z2-9]{4}-[A-Z2-9]{4}$/.test(String(v[r][col]))) { hoja.getRange(r + 1, col + 1).setValue(claveNueva_()); n++ }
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
function crearClaveMaestra() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CLAVE_MAESTRA')) props.setProperty('CLAVE_MAESTRA', claveNueva_(16));
  Logger.log('Clave maestra: ' + props.getProperty('CLAVE_MAESTRA'));
}

function renovarClaveMaestra() {
  PropertiesService.getScriptProperties().deleteProperty('CLAVE_MAESTRA');
  crearClaveMaestra();
}
