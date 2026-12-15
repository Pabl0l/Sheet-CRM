/**
 * Ascend CRM — Forzar actualización de datos
 * ---------------------------------------------------------------------------
 * Lee cada hoja de agente y actualiza columnas F (Tipificacion) a U (Comentarios)
 * en la hoja CRM maestra, usando el número de teléfono (columna D) como
 * identificador permanente.
 * Al finalizar, limpia automáticamente el contenido de todas las hojas de agente
 * (solo queda el encabezado en fila 1).
 * Solo se ejecuta por acción del usuario (menú "Ascend CRM").
 */

function actualizarDatosEnCRMMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var lastCRM = shCRM.getLastRow();
  if (lastCRM < PRIMERA_FILA_DATOS) {
    ui.alert('La hoja CRM no tiene datos.');
    return;
  }

  // Indexar CRM por número normalizado -> fila
  var mapaCRM = leerCRMIndexado_(ss);

  var totalActualizados = 0;
  var totalNoEncontrados = 0;
  var totalSinNumero = 0;

  // Obtener hojas de agente dinámicamente (no hardcodeado a AGENTES_EXTENSIONES).
  // Así, al agregar una hoja nueva "Nombre - EXTENSION" se procesa automáticamente.
  var hojasAgente = obtenerHojasAgente_(ss);

  // Acumular todos los cambios de CRM en memoria para escritura en lotes
  var cambiosCRM = []; // { fila, valores: [...] }

  for (var i = 0; i < hojasAgente.length; i++) {
    var hojaInfo = hojasAgente[i];
    var shAgente = hojaInfo.sheet;

    var lastAg = shAgente.getLastRow();
    if (lastAg < PRIMERA_FILA_DATOS) continue;

    // Leer columnas D (4 = CELULAR) a U (21 = COMENTARIOS):
    // índice 0 = D (numero), índice 2 = F (Tipificacion), ..., índice 17 = U
    var datos = shAgente.getRange(
      PRIMERA_FILA_DATOS,
      COL.CELULAR,
      lastAg - PRIMERA_FILA_DATOS + 1,
      21 - COL.CELULAR + 1
    ).getValues();

    for (var k = 0; k < datos.length; k++) {
      var fila = datos[k];
      var numero = normNumero(fila[0]); // columna D
      if (!numero) {
        totalSinNumero++;
        continue;
      }

      var clienteCRM = mapaCRM[numero];
      if (!clienteCRM) {
        totalNoEncontrados++;
        continue;
      }

      // Preparar valores columnas F (6) a U (21) = 16 columnas
      var valores = [];
      for (var c = COL.TIPIFICACION; c <= COL.COMENTARIOS; c++) {
        var v = fila[c - COL.CELULAR];
        valores.push(str_(v !== undefined ? v : ''));
      }

      cambiosCRM.push({ fila: clienteCRM.fila, valores: valores });
      totalActualizados++;
    }
  }

  // Escribir cambios en lotes, agrupando filas contiguas para minimizar llamadas API
  if (cambiosCRM.length > 0) {
    cambiosCRM.sort(function(a, b) { return a.fila - b.fila; });
    var bloqueInicio = null;
    var bloqueFin = null;
    var bloqueValores = [];

    for (var c = 0; c < cambiosCRM.length; c++) {
      var fila = cambiosCRM[c].fila;
      if (bloqueInicio === null) {
        bloqueInicio = fila;
        bloqueFin = fila;
        bloqueValores = [cambiosCRM[c].valores];
      } else if (fila === bloqueFin + 1) {
        bloqueFin = fila;
        bloqueValores.push(cambiosCRM[c].valores);
      } else {
        shCRM.getRange(bloqueInicio, COL.TIPIFICACION, bloqueFin - bloqueInicio + 1, bloqueValores[0].length)
          .setValues(bloqueValores);
        bloqueInicio = fila;
        bloqueFin = fila;
        bloqueValores = [cambiosCRM[c].valores];
      }
    }
    // Escribir último bloque
    if (bloqueInicio !== null) {
      shCRM.getRange(bloqueInicio, COL.TIPIFICACION, bloqueFin - bloqueInicio + 1, bloqueValores[0].length)
        .setValues(bloqueValores);
    }
  }

  SpreadsheetApp.flush();

  // Limpiar hojas de agentes: solo queda el encabezado en fila 1
  var hojasVaciadas = 0;
  var totalFilasBorradas = 0;
  for (var a = 0; a < hojasAgente.length; a++) {
    var shAgente = hojasAgente[a].sheet;
    if (shAgente.getLastRow() > 1) {
      var filas = shAgente.getLastRow() - 1;
      shAgente.getRange(2, 1, filas, shAgente.getLastColumn()).clearContent();
      totalFilasBorradas += filas;
      hojasVaciadas++;
    }
  }
  SpreadsheetApp.flush();

  registrarAuditoria_(ss, 'FORZAR_ACTUALIZACION_DATOS', '', '', '',
    'Actualizados en CRM: ' + totalActualizados + ', no encontrados en CRM: ' + totalNoEncontrados +
    ', filas sin número: ' + totalSinNumero +
    ', hojas de agente procesadas: ' + hojasAgente.length +
    ', hojas limpiadas: ' + hojasVaciadas + ' (' + totalFilasBorradas + ' filas).');

  ui.alert('Forzado actualización de datos completado.\n\n' +
    'Filas actualizadas en CRM (columnas F a U): ' + totalActualizados + '\n' +
    'No encontrados en CRM: ' + totalNoEncontrados + '\n' +
    'Filas sin número de teléfono: ' + totalSinNumero + '\n\n' +
    'Hojas de agente procesadas: ' + hojasAgente.length + '\n' +
    'Hojas de agentes limpiadas (solo encabezado): ' + hojasVaciadas + '\n' +
    'Filas de datos borradas en hojas de agente: ' + totalFilasBorradas);
}
