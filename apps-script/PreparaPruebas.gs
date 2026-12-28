/**
 * Solo para el ENTORNO DE PRUEBAS (cuenta de Google personal).
 * Arma una copia de juguete de GESTION DISPENSARIOS con las planillas originales de Confiteca
 * que están en la nube personal, sin tocar los originales:
 *
 *   MedExpert dashboards (pruebas)/
 *     Confiteca/        ← copia de las 8 hojas (la de datos apunta a las copias)
 *     Cliente Prueba A/ ← vacía: el activador la llena sola
 *
 * Ejecutar prepararPruebas() una vez. Guarda RAIZ_ID en las propiedades del script.
 */
const ORIGEN_PRUEBAS = '1EN1H_z1FN8rsIODuCFGHrQAIijLqN6Bq';   // carpeta personal con las hojas de Confiteca

function prepararPruebas() {
  const origen = DriveApp.getFolderById(ORIGEN_PRUEBAS);
  const raiz = DriveApp.getRootFolder().createFolder('MedExpert dashboards (pruebas)');
  const conf = raiz.createFolder('Confiteca');
  const hojas = hojasDe_(origen);
  const datos = hojas.find(f => f.getName().includes('Datos_Dashboard'));
  if (!datos) throw new Error('No encuentro la hoja de datos en la carpeta de origen');
  const mapa = {};
  for (const f of hojas) if (f !== datos) mapa[f.getId()] = f.makeCopy(f.getName().replace(/^Copia de /i, ''), conf).getId();
  const copia = datos.makeCopy(datos.getName(), conf);
  const celda = SpreadsheetApp.openById(copia.getId()).getSheets()[0].getRange('A2');
  let formula = celda.getFormula();
  for (const [viejo, nuevo] of Object.entries(mapa)) formula = formula.split(viejo).join(nuevo);
  celda.setFormula(formula);
  for (const id of Object.values(mapa)) permitirImportrange_(copia.getId(), id);
  raiz.createFolder('Cliente Prueba A');
  PropertiesService.getScriptProperties().setProperty('RAIZ_ID', raiz.getId());
  Logger.log('Listo. RAIZ_ID = ' + raiz.getId() + ' · ' + raiz.getUrl());
}
