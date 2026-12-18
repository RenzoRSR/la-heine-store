/*
  LA HEINE STORE · Guarda en una hoja de Google los correos de "Entérate primero".

  CÓMO CONECTARLO (una sola vez, unos 5 minutos):
  1. Crea una hoja nueva en Google Sheets (sheets.new) y ponle de nombre "Correos LA HEINE".
  2. En la hoja: Extensiones > Apps Script. Borra lo que aparece y pega todo este archivo. Guarda.
  3. Implementar > Nueva implementación > tipo "Aplicación web".
       Ejecutar como: Yo
       Quién tiene acceso: Cualquier persona
     Toca Implementar y autoriza con tu cuenta.
  4. Copia la "URL de la aplicación web" (termina en /exec).
  5. En index.html busca  const SUBS_URL = '';  y pega la URL entre las comillas.

  Cada correo queda en una fila: fecha, correo, si autorizó recibir promociones y de dónde vino.
  Los correos repetidos no se guardan dos veces. Para tus promos: Archivo > Descargar > .csv
*/

const HOJA = 'Correos';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = (e && e.parameter) || {};
    const correo = String(p.correo || '').trim().toLowerCase();
    if (correo.length > 120 || !/^[^\s@=+\-][^\s@]*@[^\s@]+\.[^\s@]+$/.test(correo)) return responder('invalido');
    if (p.acepta !== 'si') return responder('invalido');

    const libro = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = libro.getSheetByName(HOJA) || libro.insertSheet(HOJA);
    if (hoja.getLastRow() === 0) hoja.appendRow(['Fecha', 'Correo', 'Autoriza promociones', 'Origen']);

    const filas = hoja.getLastRow() - 1;
    const existentes = filas > 0 ? hoja.getRange(2, 2, filas, 1).getValues().map(f => String(f[0])) : [];
    if (existentes.includes(correo)) return responder('repetido');

    hoja.appendRow([new Date(), correo, 'Sí', 'Web · Entérate primero']);
    return responder('ok');
  } finally {
    lock.releaseLock();
  }
}

function responder(estado) {
  return ContentService.createTextOutput(JSON.stringify({ estado: estado }))
    .setMimeType(ContentService.MimeType.JSON);
}
