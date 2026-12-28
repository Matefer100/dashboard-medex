/**
 * MedExpert · Crear las hojas del dashboard para cada dispensario
 *
 * Copia las 8 hojas de Google de la carpeta "Confiteca" a cada carpeta de cliente
 * dentro de GESTION DISPENSARIOS, borra los datos de ejemplo (deja encabezados,
 * fórmulas y listas), conecta la hoja "<Cliente>_Datos_Dashboard (no editar)"
 * con las 7 planillas del cliente y la comparte como "Cualquier persona con el enlace: Lector".
 *
 * Al final llena la hoja "Clientes_Dashboard (no editar)" en GESTION DISPENSARIOS,
 * que es la lista que lee la página web para saber qué clientes existen.
 *
 * Uso: ejecutar crearDashboards(). Si se corta por tiempo (máx. 6 min), ejecutarlo
 * otra vez: salta las carpetas que ya están listas. También sirve para clientes
 * nuevos o para carpetas D1…D10 renombradas: solo actualiza el nombre.
 */
// Carpeta raíz. Producción: GESTION DISPENSARIOS. En el entorno de pruebas se cambia con la
// propiedad del script RAIZ_ID (Configuración del proyecto > Propiedades del script).
const RAIZ_ID = PropertiesService.getScriptProperties().getProperty('RAIZ_ID') || '1lqgrAuJDiFd6i1e1hVPb6GuIW1eubJiH';
const PLANTILLA = 'Confiteca';                          // carpeta modelo
const REGISTRO = 'Clientes_Dashboard (no editar)';
const SUFIJO_DATOS = '_Datos_Dashboard (no editar)';
const LIMITE_MS = 5 * 60 * 1000;

// Hojas de captura de datos en cada planilla: filas de encabezado que se conservan
// y columnas (1 = A) que tampoco se borran. Solo se borran valores escritos a mano;
// las fórmulas se quedan.
const LIMPIAR = {
  'Restricciones': [['Seguimiento', 4], ['Matriz original', 4], ['Histórico referencial', 5, [1, 4]], ['PPT_CANVA', 20]],
  'Ausentismo': [['BASE_AUSENTISMO', 1], ['RESUMEN_MENSUAL', 1, [1]]],
  'Incidentes': [['Registro_Accidentes', 1]],
  'Vulnerables': [['BASE COLABORADORES', 1]],
  'Inventario': [['PRODUCTOS', 2], ['REGISTRO ENTRADA-SALIDA', 2]],
  'Insumos': [['Mantenimiento preventivo', 6], ['Calibración', 6], ['Lavado de textiles', 6]],
  'Oxigeno': [['Registro', 4]],
};

function crearDashboards() {
  const t0 = Date.now();
  const raiz = DriveApp.getFolderById(RAIZ_ID);
  const carpetas = [];
  for (const it = raiz.getFolders(); it.hasNext();) carpetas.push(it.next());
  carpetas.sort((a, b) => a.getName().localeCompare(b.getName(), 'es'));

  const modelo = carpetas.find(c => c.getName().trim().toLowerCase() === PLANTILLA.toLowerCase());
  if (!modelo) throw new Error('No encuentro la carpeta modelo ' + PLANTILLA);
  // Las hojas modelo pueden estar dentro de la carpeta Confiteca o sueltas en GESTION DISPENSARIOS
  let hojasModelo = hojasDe_(modelo);
  if (!hojasModelo.some(f => f.getName().includes('Datos_Dashboard'))) hojasModelo = hojasDe_(raiz);
  const datosModelo = hojasModelo.find(f => /confiteca/i.test(f.getName()) && f.getName().includes('Datos_Dashboard'));
  if (!datosModelo) throw new Error('No encuentro la hoja Confiteca_Datos_Dashboard');
  const fuentesModelo = hojasModelo.filter(f => f !== datosModelo && areaDe_(f.getName()));
  if (fuentesModelo.length !== 7) throw new Error('Esperaba 7 planillas modelo y encontré ' + fuentesModelo.length + ': ' + fuentesModelo.map(f => f.getName()).join(', '));

  const registro = abrirRegistro_(raiz);
  const filas = [];
  let pendientes = 0;

  for (const carpeta of carpetas) {
    const nombre = carpeta.getName().trim();
    let datos = carpeta.getId() === modelo.getId() ? datosModelo
      : hojasDe_(carpeta).find(f => f.getName().includes('Datos_Dashboard'));
    if (!datos) {
      if (Date.now() - t0 > LIMITE_MS) { pendientes++; continue; }
      datos = copiarCliente_(carpeta, nombre, fuentesModelo, datosModelo);
    }
    filas.push([slug_(nombre), nombre, datos.getId(), carpeta.getId()]);
  }

  // Conserva las columnas extra (color, oscuro, logo, fondo, clave…) que ya estaban en el registro
  const viejo = registro.getDataRange().getValues();
  const cabVieja = (viejo[0] || []).map(String);
  const extras = cabVieja.slice(4).filter(String);
  MARCA_COLS.concat(EXTRA_COLS).forEach(c => { if (!extras.includes(c)) extras.push(c); });
  const previas = {};
  viejo.slice(1).forEach(r => { if (r[0]) previas[r[0]] = r; });
  const completas = filas.map(f => f.concat(extras.map(c => {
    const r = previas[f[0]], i = cabVieja.indexOf(c);
    const v = r && i >= 0 ? r[i] : '';
    // Cada dispensario nuevo recibe su clave de acceso automáticamente
    return c === 'clave' && !String(v).trim() ? claveCliente_(f[1]) : v;
  })));
  const encabezado = ['id', 'nombre', 'datos', 'carpeta'].concat(extras);
  // Escribe encima sin vaciar antes, para que la página nunca lea un registro vacío
  registro.getRange(1, 1, 1, encabezado.length).setValues([encabezado]);
  if (completas.length) registro.getRange(2, 1, completas.length, encabezado.length).setValues(completas);
  const sobra = registro.getLastRow() - (completas.length + 1);
  if (sobra > 0) registro.getRange(completas.length + 2, 1, sobra, registro.getLastColumn()).clearContent();
  SpreadsheetApp.flush();
  Logger.log('Clientes listos: ' + filas.length + (pendientes ? ' · Faltan ' + pendientes + ': vuelve a ejecutar crearDashboards()' : ' · Todo listo'));
}

function copiarCliente_(carpeta, nombre, fuentesModelo, datosModelo) {
  const mapa = {};
  for (const f of fuentesModelo) {
    const copia = f.makeCopy(renombrar_(f.getName(), nombre), carpeta);
    mapa[f.getId()] = copia.getId();
    const ss = SpreadsheetApp.openById(copia.getId());
    const area = areaDe_(f.getName());
    if (area) LIMPIAR[area].forEach(([hoja, enc, guardar]) => limpiar_(ss, hoja, enc, guardar || []));
    if (area === 'Oxigeno') formulasOxigeno_(ss);
    ss.createTextFinder('confiteca').matchCase(false).replaceAllWith(nombre);
  }
  SpreadsheetApp.flush();

  const datos = datosModelo.makeCopy(nombre + SUFIJO_DATOS, carpeta);
  const ss = SpreadsheetApp.openById(datos.getId());
  const celda = ss.getSheets()[0].getRange('A2');
  let formula = celda.getFormula();
  for (const [viejo, nuevo] of Object.entries(mapa)) formula = formula.split(viejo).join(nuevo);
  celda.setFormula(formula);
  for (const id of Object.values(mapa)) permitirImportrange_(datos.getId(), id);
  // Modo abierto: la página lee la hoja directo. Con acceso seguro queda privada.
  if (!accesoSeguro_()) datos.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return datos;
}

function limpiar_(ss, nombreHoja, encabezado, guardar) {
  const sh = ss.getSheetByName(nombreHoja);
  if (!sh) return;
  const filas = sh.getLastRow() - encabezado, cols = sh.getLastColumn();
  if (filas < 1 || cols < 1) return;
  const rango = sh.getRange(encabezado + 1, 1, filas, cols);
  const formulas = rango.getFormulas();
  const valores = rango.getValues();
  const borrar = [];
  for (let r = 0; r < filas; r++) for (let c = 0; c < cols; c++) {
    if (!formulas[r][c] && valores[r][c] !== '' && !guardar.includes(c + 1)) borrar.push(col_(c + 1) + (encabezado + 1 + r));
  }
  for (let i = 0; i < borrar.length; i += 500) sh.getRangeList(borrar.slice(i, i + 500)).clearContent();
}

// Autoriza IMPORTRANGE de la hoja de datos hacia cada planilla (evita el botón "Permitir acceso").
function permitirImportrange_(destino, fuente) {
  UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + destino +
    '/externaldata/addimportrangepermissions?donorDocId=' + fuente, {
    method: 'post', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
  });
}

// true después de cerrarAccesos(): las hojas ya no se comparten con el enlace
function accesoSeguro_() {
  return PropertiesService.getScriptProperties().getProperty('ACCESO_SEGURO') === 'si';
}

function hojasDe_(carpeta) {
  const out = [];
  for (const it = carpeta.getFilesByType(MimeType.GOOGLE_SHEETS); it.hasNext();) {
    const f = it.next();
    // El plan anual es de cada cliente: no es parte del modelo ni se copia a los demás
    if (!/plan[\s_-]*anual|cronograma/i.test(f.getName())) out.push(f);
  }
  return out;
}

function abrirRegistro_(raiz) {
  const it = raiz.getFilesByName(REGISTRO);
  let file;
  if (it.hasNext()) file = it.next();
  else {
    const ss = SpreadsheetApp.create(REGISTRO);
    file = DriveApp.getFileById(ss.getId());
    file.moveTo(raiz);
  }
  if (!accesoSeguro_()) file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return SpreadsheetApp.openById(file.getId()).getSheets()[0];
}

function renombrar_(titulo, nombre) {
  const base = titulo.replace(/^Copia de /i, '').replace(/_PRUEBA/ig, '');
  const t = base.replace(/confiteca/ig, nombre);
  return t === base ? base + ' - ' + nombre : t;
}

function areaDe_(titulo) {
  return Object.keys(LIMPIAR).find(k => titulo.toLowerCase().includes(k.toLowerCase()));
}

function col_(n) {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s;
  return s;
}

function slug_(s) {
  return s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
    .replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
}

// Muestra en el registro el ID de la hoja de clientes (para google-config.js)
function verIdRegistro() {
  const it = DriveApp.getFolderById(RAIZ_ID).getFilesByName(REGISTRO);
  Logger.log(it.hasNext() ? it.next().getId() : 'Aún no existe: ejecuta crearDashboards()');
}

// En Control_Oxigeno, Dashboard!B6:B10 quedaron como valores fijos al pasar de Excel a Sheets
// (12/12/2026, 15/12/2026, 5…). Esto los vuelve a calcular desde la hoja Registro.
function formulasOxigeno_(ss) {
  const sh = ss.getSheetByName('Dashboard');
  if (!sh) return;
  const R = 'Registro!$A$5:$A$204';
  // La hoja usa configuración regional de Ecuador: separador ';'
  const f = [
    ['=IF(COUNT(' + R + ')=0,"Sin registros",MAX(' + R + '))'],
    ['=IF(ISNUMBER(B6),B6+15,"Sin registros")'],
    ['=IF(ISNUMBER(B7),B7-TODAY(),"Sin registros")'],
    ['=IF(NOT(ISNUMBER(B8)),"Sin registros",IF(B8<0,"Vencido",IF(B8<=3,"Por vencer","Al día")))'],
    ['=IF(COUNT(' + R + ')=0,"Sin registros",IFERROR(INDEX(FILTER(Registro!$L$5:$L$204,' + R + '=B6),COUNTIF(' + R + ',B6)),"Sin dato"))'],
  ];
  sh.getRange('B6:B10').setFormulas(f.map(([x]) => [x.replace(/,/g, ';')]));
  sh.getRange('B8').setNumberFormat('0');
}

// Aplica la corrección anterior a todas las planillas Control_Oxigeno de GESTION DISPENSARIOS
function arreglarOxigeno() {
  let n = 0;
  for (const raiz = DriveApp.getFolderById(RAIZ_ID).getFolders(); raiz.hasNext();) {
    const carpeta = raiz.next();
    for (const f = carpeta.getFilesByType(MimeType.GOOGLE_SHEETS); f.hasNext();) {
      const file = f.next();
      if (/Control_Oxigeno/i.test(file.getName())) { formulasOxigeno_(SpreadsheetApp.openById(file.getId())); n++; }
    }
  }
  Logger.log('Planillas de oxígeno corregidas: ' + n);
}

// ---------------------------------------------------------------------------
// Logos y colores de cada empresa
// Columnas del registro: color (principal), oscuro (barra lateral), logo (URL), fondo (detrás del logo).
// Para cambiar un logo: sube a la carpeta del cliente una imagen cuyo nombre empiece por "logo"
// (por ejemplo logo.png) y vuelve a ejecutar ponerMarcas(). Los colores se pueden escribir a mano
// en el registro; ponerMarcas() no pisa un color que ya tenga valor.
const MARCA_COLS = ['color', 'oscuro', 'logo', 'fondo'];
// Columnas que se escriben a mano en el registro y el script nunca borra
const EXTRA_COLS = ['clave'];
// Logos que nos pasó MedExpert (recortados), guardados en el respaldo de GitHub
const R = 'https://raw.githubusercontent.com/Matefer100/dashboard-confiteca/dispensarios/logos/';
const MARCAS = {
  'afese': { color: '#1F3A6B', url: R + 'afese.png' },
  'anefi': { color: '#3A3A3A', oscuro: '#1E1E1E', url: R + 'anefi.png' },
  'condamine': { color: '#1A23A8', url: R + 'condamine.png' },
  'grafandina': { color: '#5E9E78', url: R + 'grafandina.png' },
  'grupo-atlas': { color: '#13934A', url: R + 'grupo-atlas.png' },
  'ilsa': { color: '#C00018', oscuro: '#1E1E1E', url: R + 'ilsa.png' },
  'multiapoyo': { color: '#C8104C', oscuro: '#0D1A6E', url: R + 'multiapoyo.png' },
  'novovasos': { color: '#5B2A86', url: R + 'novovasos.png' },
  'sgf': { color: '#1890D8', oscuro: '#171B36', fondo: 'none', url: 'https://raw.githubusercontent.com/Matefer100/dashboard-confiteca/fd69de1/logos/sgf.png' },
  'technofilms': { color: '#1F4FA0', oscuro: '#0C1244', fondo: 'none', url: R + 'technofilms.png' },
  'confiteca':    { color: '#E63946', url: 'https://www.confiteca.com/Assets/confiteca/confiteca_logo/confiteca_logo.png' },
  'aon':          { color: '#EB0017', oscuro: '#262836', url: 'https://www.aon.com/lib/icons/symbol-defs.svg', svgId: 'aon-logo', svgFill: '#EB0017' },
  'bimbo':        { color: '#0033A0', url: 'https://grupobimbo.com/themes/custom/bimbo/logo.svg' },
  'novacero':     { color: '#00467F', url: 'https://www.novacero.com/wp-content/uploads/2021/06/Logo-4.png' },
  'sigmaplast':   { color: '#0C7CC1', fondo: 'none', url: 'https://static.wixstatic.com/media/ba8196_0555fd63253243be959de6aabc95e43e~mv2.png' },
  'tinflex':      { color: '#1863DC', fondo: 'none', url: 'https://www.tinflex.com/wp-content/uploads/2021/08/log2.png' },
  'swisshotel':   { color: '#C8102E', url: 'https://swissotel.accor.com/content/dam/swissotel/logo_swi.svg' },
  'thoughtworks': { color: '#BD4257', oscuro: '#003D4F', url: 'https://www.thoughtworks.com/etc.clientlibs/thoughtworks/clientlibs/clientlib-site/resources/images/thoughtworks-logo.svg' },
};

function ponerMarcas() {
  const raiz = DriveApp.getFolderById(RAIZ_ID);
  const hoja = abrirRegistro_(raiz);
  const datos = hoja.getDataRange().getValues();
  const cab = datos[0].map(String);
  MARCA_COLS.forEach(c => { if (!cab.includes(c)) cab.push(c); });
  const ix = n => cab.indexOf(n);
  const salida = [cab];
  const avisos = [];
  for (const fila of datos.slice(1)) {
    const r = cab.map((_, i) => fila[i] === undefined ? '' : fila[i]);
    const id = String(r[0]);
    if (!id) continue;
    const m = MARCAS[Object.keys(MARCAS).find(k => id === k || id.indexOf(k + '-') === 0)] || {};
    if (!r[ix('color')] && m.color) r[ix('color')] = m.color;
    if (!r[ix('oscuro')] && m.oscuro) r[ix('oscuro')] = m.oscuro;
    if (!r[ix('fondo')] && m.fondo) r[ix('fondo')] = m.fondo;
    try {
      const carpeta = DriveApp.getFolderById(String(r[ix('carpeta')]));
      let logo = null;
      for (const it = carpeta.getFiles(); it.hasNext();) {
        const f = it.next();
        if (/^logo/i.test(f.getName()) && /^image\//.test(f.getMimeType())) { logo = f; break; }
      }
      // renovar: vuelve a bajar el logo (cuando cambiamos la imagen en el respaldo)
      if (logo && m.renovar && /^logo\./.test(logo.getName())) { logo.setTrashed(true); logo = null; }
      if (!logo && m.url) logo = descargarLogo_(m, carpeta);
      if (logo) {
        logo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        // SVG: Drive lo convierte en miniatura cuadrada con mucho margen, así que va incrustado tal cual
        let svg = '';
        if (logo.getMimeType() === 'image/svg+xml') {
          let x = logo.getBlob().getDataAsString();
          if (!/xmlns=/.test(x)) x = x.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
          svg = 'data:image/svg+xml;base64,' + Utilities.base64Encode(x, Utilities.Charset.UTF_8);
        }
        r[ix('logo')] = svg && svg.length < 45000 ? svg : 'https://drive.google.com/thumbnail?id=' + logo.getId() + '&sz=w600';
      }
    } catch (e) { avisos.push(id + ': ' + e.message); }
    salida.push(r);
  }
  hoja.getRange(1, 1, salida.length, cab.length).setValues(salida);
  SpreadsheetApp.flush();
  Logger.log('Marcas listas: ' + (salida.length - 1) + (avisos.length ? ' · Avisos: ' + avisos.join(' | ') : ''));
  if (avisos.length) avisar_('Avisos de logos', avisos.join('\n'));
}

function descargarLogo_(m, carpeta) {
  const res = UrlFetchApp.fetch(m.url, { muteHttpExceptions: true, followRedirects: true });
  if (res.getResponseCode() !== 200) throw new Error('logo HTTP ' + res.getResponseCode());
  let blob = res.getBlob();
  let ext = (m.url.match(/\.(png|jpe?g|svg|webp)(\?|$)/i) || [, 'png'])[1].toLowerCase();
  if (m.svgId) {
    // Archivo con varios símbolos: se queda solo con el del logo
    const t = res.getContentText();
    const a = t.indexOf('id="' + m.svgId + '"');
    const ini = t.lastIndexOf('<svg', a), fin = t.indexOf('</svg>', a) + 6;
    let svg = t.slice(ini, fin).replace(/class="[^"]*"/, '');
    if (!/viewBox/.test(svg)) svg = svg.replace('<svg', '<svg viewBox="0 0 95 36"');
    if (m.svgFill) svg = svg.replace('<svg', '<svg fill="' + m.svgFill + '"');
    blob = Utilities.newBlob(svg, 'image/svg+xml');
    ext = 'svg';
  }
  if (ext === 'svg') blob.setContentType('image/svg+xml');
  return carpeta.createFile(blob.setName('logo.' + ext));
}

// ---------------------------------------------------------------------------
// Creación automática: un activador revisa GESTION DISPENSARIOS cada 15 minutos.
// Basta con crear (o renombrar) una carpeta de cliente y, si se quiere, subir una imagen "logo".
// Ejecutar instalarActivador() UNA vez; quitarActivador() lo apaga.
const CADA_MINUTOS = 15;

function instalarActivador() {
  quitarActivador();
  ScriptApp.newTrigger('revisarTodo').timeBased().everyMinutes(CADA_MINUTOS).create();
  Logger.log('Activador instalado: revisarTodo() cada ' + CADA_MINUTOS + ' minutos');
}

function quitarActivador() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'revisarTodo')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function revisarTodo() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;            // ya hay una revisión corriendo
  try {
    crearDashboards();
    ponerMarcas();
  } catch (e) {
    avisar_('No se pudo actualizar los dashboards', e && e.stack || String(e));
    throw e;
  } finally {
    lock.releaseLock();
  }
}

// Correo a la cuenta dueña del script, como mucho uno cada 6 horas por el mismo problema
function avisar_(asunto, detalle) {
  const props = PropertiesService.getScriptProperties();
  const clave = 'aviso_' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, detalle)).slice(0, 12);
  const antes = Number(props.getProperty(clave) || 0);
  if (Date.now() - antes < 6 * 3600 * 1000) return;
  props.setProperty(clave, String(Date.now()));
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Dashboards MedExpert: ' + asunto, detalle);
}
