// Recibe los resultados del filtro de casas Felipe Moreno y los guarda en la pestaña "Respuestas".
// Pega este código en Extensiones > Apps Script de la hoja "Resultados filtro casas Felipe Moreno".

const HOJA = 'Respuestas';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA);

    // primera fila libre mirando la columna B (Nombre)
    const nombres = sh.getRange('B:B').getValues();
    let fila = 1;
    for (let i = nombres.length - 1; i >= 0; i--) { if (nombres[i][0] !== '') { fila = i + 1; break; } }
    fila += 1;

    const e4 = d.elecciones; // [Rubí, Topacio, Esmeralda, Zafiro]
    sh.getRange(fila, 1, 1, 5).setValues([[new Date(), d.nombre, d.apellido, d.casa, d.segunda]]);
    // % y puntos se calculan con fórmulas a partir de las elecciones (columnas N a Q)
    sh.getRange(fila, 6, 1, 8).setFormulasR1C1([[
      '=IF(SUM(RC14:RC17)=0,0,RC14/SUM(RC14:RC17))',
      '=IF(SUM(RC14:RC17)=0,0,RC15/SUM(RC14:RC17))',
      '=IF(SUM(RC14:RC17)=0,0,RC16/SUM(RC14:RC17))',
      '=IF(SUM(RC14:RC17)=0,0,RC17/SUM(RC14:RC17))',
      '=Resumen!R3C2-RC14',
      '=Resumen!R3C2-RC15',
      '=Resumen!R3C2-RC16',
      '=Resumen!R3C2-RC17'
    ]]);
    sh.getRange(fila, 14, 1, 4).setValues([e4]);
    sh.getRange(fila, 18, 1, d.respuestas.length).setValues([d.respuestas]);

    return ContentService.createTextOutput(JSON.stringify({ ok: true, fila: fila }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// Para comprobar que la implementación funciona: abre la URL en el navegador y debe decir "Funciona".
function doGet() {
  return ContentService.createTextOutput('Funciona');
}
