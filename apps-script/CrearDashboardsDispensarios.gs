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
const RAIZ_ID = '1lqgrAuJDiFd6i1e1hVPb6GuIW1eubJiH';   // GESTION DISPENSARIOS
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

  registro.clearContents();
  registro.getRange(1, 1, 1, 4).setValues([['id', 'nombre', 'datos', 'carpeta']]);
  if (filas.length) registro.getRange(2, 1, filas.length, 4).setValues(filas);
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
  datos.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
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

function hojasDe_(carpeta) {
  const out = [];
  for (const it = carpeta.getFilesByType(MimeType.GOOGLE_SHEETS); it.hasNext();) out.push(it.next());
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
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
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
