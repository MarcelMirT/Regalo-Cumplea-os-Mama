// Recibe los votos de la web y los apunta en la hoja de Google "Votos de mamá".
// Se pega en la hoja: Extensiones > Apps Script. No hace falta tocar nada.
// Cada canal ocupa una fila y siempre muestra la última nota.

var MAX_FILAS = 200;

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var votos = JSON.parse(e.postData.contents).votos;
    if (!Array.isArray(votos) || votos.length > MAX_FILAS || !votos.every(esValido)) {
      return responder({ ok: false, error: 'Datos no válidos' });
    }
    votos.forEach(apuntar);
    SpreadsheetApp.flush();
    return responder({ ok: true });
  } catch (error) {
    return responder({ ok: false, error: String(error) });
  } finally {
    lock.releaseLock();
  }
}

// La dirección es pública, así que solo se acepta lo que envía la web
function esValido(voto) {
  return voto &&
    typeof voto.enlace === 'string' && voto.enlace.length < 300 &&
    /^https:\/\/(www\.youtube\.com|open\.spotify\.com)\//.test(voto.enlace) &&
    typeof voto.canal === 'string' && voto.canal.length < 150 && !/^\s*[=+\-@']/.test(voto.canal) &&
    [0, 1, 2, 3, 4, 5].indexOf(voto.nota) !== -1;
}

// Columnas: Canal | Nota | Última vez | Enlace. Una nota 0 significa que la ha quitado.
function apuntar(voto) {
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var ultima = hoja.getLastRow();
  var enlaces = ultima > 1 ? hoja.getRange(2, 4, ultima - 1, 1).getValues() : [];
  var fila = 0;
  for (var i = 0; i < enlaces.length; i++) {
    if (enlaces[i][0] === voto.enlace) { fila = i + 2; break; }
  }
  if (!fila) {
    if (ultima > MAX_FILAS) throw new Error('La hoja está llena');
    fila = ultima + 1;
  }
  hoja.getRange(fila, 1, 1, 4).setValues([[voto.canal, voto.nota || '', new Date(), voto.enlace]]);
}

function responder(datos) {
  return ContentService.createTextOutput(JSON.stringify(datos))
    .setMimeType(ContentService.MimeType.JSON);
}
