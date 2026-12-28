/**
 * MedExpert · Planes anuales en hojas de Google, bloqueados
 *
 * bloquearPlanes() busca en cada carpeta de cliente el plan anual en Excel y:
 *   1. crea una copia en hoja de Google (Drive no respeta el bloqueo de un Excel)
 *   2. guarda el plan original en una hoja oculta "BASE"
 *   3. bloquea todo menos los meses y las observaciones; en los meses solo se acepta 1, 0 o R
 *   4. deja el Excel en la carpeta con el nombre "Original · …" (no se borra nada)
 * Se puede ejecutar varias veces: salta los planes que ya están bloqueados.
 *
 * La cuenta dueña del archivo siempre puede editar todo; el bloqueo es para los demás.
 * Necesita el servicio avanzado "Drive API" (Servicios > + > Drive API).
 */
const AYUDA_PLAN = '1 = realizada · 0 = pendiente · R = reprogramada (y pon 0 en el mes nuevo)';

function bloquearPlanes() {
  for (const it = DriveApp.getFolderById(RAIZ_ID).getFolders(); it.hasNext();) {
    const c = it.next();
    try { bloquearCarpeta_(c); } catch (e) { Logger.log(c.getName() + ' · ERROR ' + e); }
  }
}

function bloquearCarpeta_(carpeta) {
  const archivos = [];
  for (const it = carpeta.getFiles(); it.hasNext();) {
    const f = it.next();
    if (esPlan_(f.getName())) archivos.push(f);
  }
  const hojas = archivos.filter(f => f.getMimeType() === MimeType.GOOGLE_SHEETS);
  for (const x of archivos.filter(f => f.getMimeType() === MIME_XLSX)) {
    const nombre = x.getName().replace(/\.xlsx$/i, '');
    if (hojas.some(h => h.getName() === nombre)) {
      Logger.log(carpeta.getName() + ' · ya existe la hoja ' + nombre + ', no se toca el Excel');
      continue;
    }
    const id = Drive.Files.copy({ name: nombre, mimeType: MimeType.GOOGLE_SHEETS, parents: [carpeta.getId()] }, x.getId()).id;
    try {
      Logger.log(carpeta.getName() + ' · ' + nombre + ' · ' + bloquearHoja_(SpreadsheetApp.openById(id)));
    } catch (e) {
      DriveApp.getFileById(id).setTrashed(true);   // copia a medias: se descarta y el Excel sigue como estaba
      throw e;
    }
    x.setName('Original · ' + x.getName());
  }
  if (!archivos.length) Logger.log(carpeta.getName() + ' · sin plan');
}

// Protege un plan que ya es hoja de Google. Devuelve un resumen
function bloquearHoja_(ss) {
  const plan = ss.getSheets().find(s => s.getName() !== HOJA_BASE && planDe_(s.getDataRange().getDisplayValues()));
  if (!plan) throw new Error('no tiene la fila de meses');
  const filas = plan.getDataRange().getDisplayValues();
  const cab = filas.map(r => r.map(claveTexto_));
  const h = cab.findIndex(r => MESES_PLAN.every(m => r.includes(m)));
  const col = MESES_PLAN.map(m => cab[h].indexOf(m) + 1);
  if (col.some((c, i) => c !== col[0] + i)) throw new Error('los meses no están en columnas seguidas');
  const f1 = h + 2, n = filas.length - h - 1;
  const meses = plan.getRange(f1, col[0], n, 12);

  if (!ss.getSheetByName(HOJA_BASE)) {
    const b = ss.insertSheet(HOJA_BASE, ss.getNumSheets());
    if (b.getMaxRows() < filas.length) b.insertRowsAfter(b.getMaxRows(), filas.length - b.getMaxRows());
    if (b.getMaxColumns() < filas[0].length) b.insertColumnsAfter(b.getMaxColumns(), filas[0].length - b.getMaxColumns());
    b.getRange(1, 1, filas.length, filas[0].length).setNumberFormat('@').setValues(filas);
    b.hideSheet();
  }
  ss.setActiveSheet(plan);

  meses.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['1', '0', 'R'], true)
    .setAllowInvalid(false).setHelpText(AYUDA_PLAN).build());
  const a = meses.getCell(1, 1).getA1Notation();
  const regla = (formula, color) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setBackground(color).setRanges([meses]).build();
  plan.setConditionalFormatRules([
    // Casilla borrada. Sin comas ni punto y coma, que cambian según el idioma de la hoja (los meses están antes de la columna Z)
    regla('=(' + a + '="")*(INDIRECT("' + HOJA_BASE + '!"&CHAR(64+COLUMN())&ROW())<>"")', '#F4B4B4'),
    regla('=' + a + '&""="1"', '#D9EAD3'),
    regla('=' + a + '&""="R"', '#F9D5C2'),
  ].concat(plan.getConditionalFormatRules()));
  plan.getRange(h + 1, col[0]).setNote(AYUDA_PLAN);

  const libres = [meses];
  const cO = cab[h].findIndex(c => /^observacion/.test(c));
  if (cO >= 0) libres.push(plan.getRange(f1, cO + 1, n, 1));
  ss.getSheets().forEach(s => {
    s.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
    const p = s.protect().setDescription('Bloqueado por MedExpert');
    if (s.getSheetId() === plan.getSheetId()) p.setUnprotectedRanges(libres);
    else if (s.getName() !== HOJA_BASE) {
      const l = libresDe_(s);
      if (l) p.setUnprotectedRanges([l]);
    }
    p.removeEditors(p.getEditors());
    if (p.canDomainEdit()) p.setDomainEdit(false);
  });
  SpreadsheetApp.flush();
  return n + ' filas bloqueadas · se puede editar ' + libres.map(x => x.getA1Notation()).join(' y ');
}

// Lo que se puede cambiar en las otras hojas: el mes de corte (Indicadores) o las fechas (agenda de capacitaciones)
function libresDe_(s) {
  const v = s.getDataRange().getDisplayValues();
  const r = v.findIndex(x => /^mes de corte/.test(claveTexto_(x[0])));
  if (r >= 0) return s.getRange(r + 1, 2, 1, Math.max(1, v[0].length - 1));
  const h = v.slice(0, 10).findIndex(x => x.some(c => /^fecha/.test(claveTexto_(c))));
  if (h < 0 || v.length <= h + 1) return null;
  return s.getRange(h + 2, v[h].findIndex(c => /^fecha/.test(claveTexto_(c))) + 1, v.length - h - 1, 1);
}

// Muestra qué se puede editar en cada plan bloqueado y pone al día las hojas secundarias
function revisarBloqueos() {
  for (const it = DriveApp.getFolderById(RAIZ_ID).getFolders(); it.hasNext();) {
    const c = it.next();
    for (const f = c.getFilesByType(MimeType.GOOGLE_SHEETS); f.hasNext();) {
      const x = f.next();
      if (!esPlan_(x.getName())) continue;
      const ss = SpreadsheetApp.openById(x.getId());
      Logger.log(c.getName() + ' · ' + ss.getSheets().map(s => {
        const p = s.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
        if (!p) return s.getName() + ' SIN BLOQUEO';
        if (s.getName() !== HOJA_BASE && !p.getUnprotectedRanges().length) {
          const l = libresDe_(s);
          if (l) p.setUnprotectedRanges([l]);
        }
        return s.getName() + (s.isSheetHidden() ? ' (oculta)' : '') + ' [' + p.getUnprotectedRanges().map(r => r.getA1Notation()).join(' ') + '] editores ' + p.getEditors().length;
      }).join(' · '));
    }
  }
}

function claveTexto_(s) {
  return String(s === undefined || s === null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace('setiembre', 'septiembre');
}
