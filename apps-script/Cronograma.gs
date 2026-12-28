/**
 * MedExpert · Cronograma de actividades (plan anual) de cada dispensario
 *
 * Va en el MISMO proyecto de Apps Script que CrearDashboardsDispensarios.gs y ServicioDatos.gs.
 * Busca en la carpeta del cliente el plan anual (por ejemplo Plan_Anual_Salud_Ocupacional_AFESE_2027.xlsx)
 * y lo lee tal como está, sin convertirlo ni modificarlo. Sirve un Excel, una hoja de Google o un acceso
 * directo de Drive a cualquiera de los dos.
 *
 * Qué necesita el archivo:
 *   - que el nombre contenga "plan anual" o "cronograma"
 *   - una fila de encabezados con los meses (Enero … Diciembre)
 *   - en cada mes: 0 = programada y pendiente · 1 = realizada · R = reprogramada (y un 0 en el mes nuevo) · vacío = sin programación
 *   - opcional: una hoja oculta "BASE" con el plan original. Si alguien borra una casilla o una actividad
 *     del plan, se recupera de ahí y vuelve a contar
 *
 * Si hay varios planes, usa el del año en curso; si no hay, el más próximo hacia adelante; si no, el último.
 */
const MESES_PLAN = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const HOJA_BASE = 'BASE';
const MIME_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// { anio, archivo, tareas: [{ p: proceso, a: actividad, d: detalle, r: responsable, m: [null|0|1|'R' × 12] }] }
// null si el cliente todavía no tiene plan; { error } si lo tiene pero no se pudo leer
function cronogramaDe_(idCarpeta) {
  if (!idCarpeta) return null;
  const cache = CacheService.getScriptCache();
  const k = 'cron_' + idCarpeta;
  const c = cache.get(k);
  if (c) return JSON.parse(c);
  let out = null;
  try {
    out = leerCronograma_(DriveApp.getFolderById(idCarpeta));
  } catch (e) {
    console.error('Cronograma ' + idCarpeta + ': ' + (e && e.stack || e));
    out = { error: 'lectura' };
  }
  const txt = JSON.stringify(out);
  if (txt.length < 45000) cache.put(k, txt, CACHE_SEG);
  return out;
}

function leerCronograma_(carpeta) {
  const candidatos = [];
  for (const it = carpeta.getFiles(); it.hasNext();) {
    let f = it.next();
    const nombre = f.getName();
    if (!esPlan_(nombre)) continue;
    if (f.getMimeType() === MimeType.SHORTCUT) f = DriveApp.getFileById(f.getTargetId());
    const tipo = f.getMimeType();
    if (tipo !== MIME_XLSX && tipo !== MimeType.GOOGLE_SHEETS) continue;
    candidatos.push({ f, nombre, tipo, anio: anioDe_(nombre), fecha: f.getLastUpdated().getTime() });
  }
  if (!candidatos.length) return null;
  const hoy = Number(Utilities.formatDate(new Date(), 'America/Guayaquil', 'yyyy'));
  ordenarPlanes_(candidatos, hoy);
  // Dos planes del mismo año: solo vale el que lleva el nombre del cliente. Sin eso no se muestra ninguno,
  // para no enseñar a un cliente el plan de otro
  let elegidos = candidatos.filter(x => x.anio === candidatos[0].anio);
  if (elegidos.length > 1) {
    const llano = s => s.toLowerCase().normalize('NFD').replace(/[^a-z0-9]/g, '');
    elegidos = elegidos.filter(x => llano(x.nombre).includes(llano(carpeta.getName())));
    if (elegidos.length !== 1) return { error: 'varios planes del mismo año' };
  }
  for (const x of elegidos) {
    const hojas = x.tipo === MIME_XLSX
      ? hojasXlsx_(Utilities.unzip(x.f.getBlob().setContentType('application/zip')))
      : SpreadsheetApp.openById(x.f.getId()).getSheets().map(s => Object.assign(s.getDataRange().getDisplayValues(), { hoja: s.getName() }));
    const base = hojas.find(h => h.hoja === HOJA_BASE);
    for (const filas of hojas) {
      const plan = filas === base ? null : planDe_(filas);
      if (plan && base) plan.tareas = conBase_(plan.tareas, (planDe_(base) || { tareas: [] }).tareas);
      if (plan) return { anio: plan.anio || x.anio || hoy, archivo: x.nombre, tareas: plan.tareas };
    }
  }
  return { error: 'formato' };
}

// "Original · …" es el Excel que ya se pasó a hoja de Google
function esPlan_(nombre) {
  return /plan[\s_-]*anual|cronograma/i.test(nombre) && !/^original\b/i.test(nombre);
}

function anioDe_(s) {
  const m = String(s).match(/(?:^|\D)(20\d\d)(?!\d)/);
  return m ? Number(m[1]) : 0;
}

// Año en curso, luego los próximos (el más cercano primero), luego los pasados (el más reciente primero)
function ordenarPlanes_(l, hoy) {
  const g = a => !a ? 3 : a === hoy ? 0 : a > hoy ? 1 : 2;
  return l.sort((a, b) => g(a.anio) - g(b.anio) || (a.anio > hoy ? a.anio - b.anio : b.anio - a.anio) || b.fecha - a.fecha);
}

// Convierte una hoja (matriz de textos) en tareas; null si no tiene la fila de meses
function planDe_(filas) {
  const limpio = s => String(s === undefined || s === null ? '' : s).replace(/\s+/g, ' ').trim();
  const clave = s => limpio(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace('setiembre', 'septiembre');
  const h = filas.findIndex(r => { const x = r.map(clave); return MESES_PLAN.every(m => x.includes(m)); });
  if (h < 0) return null;
  const cab = filas[h].map(clave);
  const col = re => cab.findIndex(c => re.test(c));
  const cP = col(/^proceso|^programa/), cA = col(/^actividad/), cD = col(/^detalle|^descripcion/), cR = col(/^responsable/);
  const cM = MESES_PLAN.map(m => cab.indexOf(m));
  const de = (r, c) => c < 0 ? '' : limpio(r[c]);
  const tareas = [];
  for (const r of filas.slice(h + 1)) {
    const m = cM.map(c => { const v = de(r, c).replace(',', '.'); return /^r/i.test(v) ? 'R' : v === '' || isNaN(v) ? null : Number(v) >= 1 ? 1 : 0; });
    const t = { p: de(r, cP), a: de(r, cA), d: de(r, cD).slice(0, 220), r: de(r, cR), m };
    if (m.some(v => v !== null) && (t.a || t.d)) tareas.push(t);
  }
  return { anio: anioDe_(filas.slice(0, h).map(r => r.join(' ')).join(' ')), tareas };
}

// Devuelve al plan lo que estaba en el original y alguien borró (una casilla o la actividad entera)
function conBase_(tareas, base) {
  const k = s => s.toLowerCase();
  const libres = tareas.slice(), faltan = [], out = tareas.slice();
  const une = (b, igual) => {
    const i = libres.findIndex(igual);
    if (i < 0) return false;
    const t = libres.splice(i, 1)[0];
    // Los textos vacíos y las casillas vacías vuelven del original
    ['p', 'a', 'd', 'r'].forEach(c => { t[c] = t[c] || b[c]; });
    t.m = t.m.map((v, j) => v === null ? b.m[j] : v);
    return true;
  };
  base.forEach(b => { if (!une(b, t => k(t.p) === k(b.p) && k(t.a) === k(b.a) && k(t.d) === k(b.d))) faltan.push(b); });
  // Si solo borraron un texto, es la misma actividad; si no aparece, la borraron entera
  faltan.forEach(b => { if (!une(b, t => ['p', 'a', 'd'].every(c => !t[c] || k(t[c]) === k(b[c])))) out.push(b); });
  return out;
}

// Lee un .xlsx ya descomprimido: una matriz de textos por hoja, en el orden del libro
function hojasXlsx_(partes) {
  const por = {};
  partes.forEach(b => { por[b.getName().replace(/^\//, '')] = b; });
  const xml = n => por[n] ? por[n].getDataAsString('UTF-8') : '';
  const atr = (s, n) => { const m = s.match(new RegExp('(?:^|\\s)' + n + '="([^"]*)"')); return m ? m[1] : ''; };
  const texto = s => (s.replace(/<(?:\w+:)?rPh[\s>][\s\S]*?<\/(?:\w+:)?rPh>/g, '')
    .match(/<(?:\w+:)?t(?:\s[^>]*)?>[\s\S]*?<\/(?:\w+:)?t>/g) || []).map(t => entidades_(t.replace(/<[^>]*>/g, ''))).join('');
  const comunes = (xml('xl/sharedStrings.xml').match(/<(?:\w+:)?si(?:\s[^>]*)?>[\s\S]*?<\/(?:\w+:)?si>/g) || []).map(texto);
  const rutas = {};
  (xml('xl/_rels/workbook.xml.rels').match(/<(?:\w+:)?Relationship\s[^>]*>/g) || []).forEach(r => {
    const t = atr(r, 'Target');
    rutas[atr(r, 'Id')] = t.charAt(0) === '/' ? t.slice(1) : 'xl/' + t;
  });
  return (xml('xl/workbook.xml').match(/<(?:\w+:)?sheet\s[^>]*>/g) || []).map(s => {
    const filas = [];
    const re = /<(?:\w+:)?c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
    const x = xml(rutas[atr(s, 'r:id')] || '');
    for (let m; (m = re.exec(x));) {
      const ref = atr(m[1], 'r').match(/^([A-Z]+)(\d+)$/);
      if (!ref || !m[2]) continue;
      const tipo = atr(m[1], 't');
      let v;
      if (tipo === 'inlineStr') v = texto(m[2]);
      else {
        const y = m[2].match(/<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/);
        if (!y) continue;
        v = tipo === 's' ? comunes[Number(y[1])] : entidades_(y[1]);
      }
      let c = 0;
      for (const l of ref[1]) c = c * 26 + l.charCodeAt(0) - 64;
      const f = Number(ref[2]) - 1;
      (filas[f] = filas[f] || [])[c - 1] = v;
    }
    return Object.assign(Array.from(filas, r => Array.from(r || [], v => v === undefined ? '' : v)), { hoja: entidades_(atr(s, 'name')) });
  });
}

function entidades_(s) {
  return s.replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}

// Prueba: lee el plan de todos los clientes y muestra el resumen en el registro de ejecución. No cambia nada.
function revisarCronogramas() {
  for (const it = DriveApp.getFolderById(RAIZ_ID).getFolders(); it.hasNext();) {
    const c = it.next();
    let r;
    try { r = leerCronograma_(c) } catch (e) { r = { error: String(e) } }
    const v = r && r.tareas ? [].concat(...r.tareas.map(t => t.m)).filter(x => x !== null) : [];
    Logger.log(c.getName() + ' · ' + (!r ? 'sin plan' : r.error ? 'ERROR ' + r.error
      : r.anio + ' · ' + v.length + ' programadas · ' + v.filter(x => x === 1).length + ' realizadas · ' + v.filter(x => x === 'R').length + ' reprogramadas · ' + r.archivo));
  }
}
