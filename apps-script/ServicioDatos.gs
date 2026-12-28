/**
 * MedExpert · Servicio de datos de los dashboards (acceso seguro)
 *
 * Va en el MISMO proyecto de Apps Script que CrearDashboardsDispensarios.gs (usa RAIZ_ID y REGISTRO).
 * La página web le manda la credencial de Google de la persona; el servicio comprueba con Google
 * que es auténtica, busca el correo en la columna "correos" del registro y devuelve solo los datos
 * de los dispensarios que esa persona puede ver. Las hojas pueden quedar privadas.
 *
 * Publicar: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario
 * y copiar la URL (/exec) en google-config.js (SERVICIO_URL).
 */

// ID de cliente OAuth creado en Google Cloud (el mismo que GOOGLE_CLIENT_ID de google-config.js).
// Se guarda en la propiedad del script CLIENT_ID. Mientras esté vacía, el acceso seguro está apagado.
const CLIENT_ID = PropertiesService.getScriptProperties().getProperty('CLIENT_ID') || '';
// Las cuentas de este dominio ven todos los dispensarios (personal de MedExpert)
const DOMINIO_INTERNO = 'medexpert.com.ec';
// Correos sueltos que también ven todo (por ejemplo, quien administra las pruebas)
const ADMINS = (PropertiesService.getScriptProperties().getProperty('ADMINS') || '').split(/[\s,;]+/).filter(Boolean);
const CACHE_SEG = 60;

function doGet() {
  return json_({ ok: true, servicio: 'Dashboards MedExpert' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents) } catch (x) { return json_({ error: 'pedido' }) }
  const correo = verificar_(req.token);
  if (!correo) return json_({ error: 'sesion' });

  const clientes = leerRegistro_();
  const todo = correo.endsWith('@' + DOMINIO_INTERNO) || ADMINS.map(s => s.toLowerCase()).includes(correo);
  const puede = c => todo || c.correos.includes(correo);
  const publico = c => ({ id: c.id, nombre: c.nombre, logo: c.logo, fondo: c.fondo });

  if (req.accion === 'clientes') {
    return json_({ correo, clientes: clientes.filter(puede).map(publico) });
  }
  if (req.accion === 'datos') {
    const id = String(req.cliente || '').toLowerCase();
    const c = clientes.find(x => x.id === id);
    // Mismo mensaje si no existe o si no tiene permiso: no revela qué dispensarios hay
    if (!c || !puede(c)) return json_({ error: 'sinpermiso', correo });
    return json_({ correo, cliente: publico(c), csv: csvDe_(c.datos) });
  }
  return json_({ error: 'pedido' });
}

// Comprueba la credencial (ID token) con Google. Devuelve el correo, o '' si no es válida.
function verificar_(token) {
  if (!token || typeof token !== 'string' || token.length > 4096) return '';
  const cache = CacheService.getScriptCache();
  const clave = 'tok_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  const guardado = cache.get(clave);
  if (guardado) return guardado;
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return '';
  const p = JSON.parse(r.getContentText());
  const vence = Number(p.exp) * 1000;
  if (!CLIENT_ID || p.aud !== CLIENT_ID) return '';
  if (['accounts.google.com', 'https://accounts.google.com'].indexOf(p.iss) < 0) return '';
  if (String(p.email_verified) !== 'true' || !p.email) return '';
  if (!(vence > Date.now())) return '';
  const correo = String(p.email).toLowerCase();
  const seg = Math.min(21600, Math.floor((vence - Date.now()) / 1000));
  if (seg > 30) cache.put(clave, correo, seg);
  return correo;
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
    correos: ix('correos') >= 0 ? String(r[ix('correos')]).toLowerCase().split(/[\s,;]+/).filter(Boolean) : [],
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

// ---------------------------------------------------------------------------
// Cerrar las hojas: quita "Cualquier persona con el enlace" del registro y de todas las hojas
// _Datos_Dashboard. Ejecutar UNA vez cuando el acceso seguro ya funcione. Los logos siguen públicos.
function cerrarAccesos() {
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
