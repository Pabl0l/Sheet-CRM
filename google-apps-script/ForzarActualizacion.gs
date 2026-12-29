/**
 * Ascend CRM — Limpiar Mal momento y Not interest
 * ---------------------------------------------------------------------------
 * Lee cada hoja de agente y hace dos cosas:
 * 1) Actualiza columnas F (Tipificacion) a U (Comentarios) en la hoja CRM maestra,
 *    usando el número de teléfono (columna D) como identificador permanente.
 * 2) Borra de las hojas de agente las filas tipificadas como "Mal momento" o
 *    "Not interest". Las demás tipificaciones se dejan tal como están.
 * Solo se ejecuta por acción del usuario (menú "Ascend CRM").
 */

/**
 * Ascend CRM — Limpiar Conectados
 * ---------------------------------------------------------------------------
 * Lee cada hoja de agente y hace dos cosas:
 * 1) Actualiza columnas F (Tipificacion) a U (Comentarios) en la hoja CRM maestra,
 *    usando el número de teléfono (columna D) como identificador permanente.
 * 2) Borra de las hojas de agente las filas tipificadas como "Conectado". Las
 *    demás tipificaciones se dejan tal como están.
 * Solo se ejecuta por acción del usuario (menú "Ascend CRM").
 */

function limpiarConectadosMenu(oficina, extension) {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojasAgente = null;
  var lastCRM = 0;
  try {
    var shCRM = getHojaCRM_(ss);
    lastCRM = shCRM.getLastRow();
    if (lastCRM < PRIMERA_FILA_DATOS) {
      ui.alert('La hoja CRM no tiene datos.');
      return;
    }

    // Indexar CRM por número normalizado -> fila
    var mapaCRM = leerCRMIndexado_(ss);

    var totalActualizados = 0;
    var totalNoEncontrados = 0;
    var totalSinNumero = 0;
    var totalPerfiladosRespetados = 0;
    var totalBorradoConectado = 0;

    // Obtener hojas de agente dinámicamente
    hojasAgente = obtenerHojasAgente_(ss);

    // Filtrar por oficina si se especifica (y no es 'todas')
    if (oficina && oficina !== 'todas') {
      var oficinaInterna = oficinaMapaOficina(oficina);
      hojasAgente = hojasAgente.filter(function(h) {
        var idx = h.sheet.getName().lastIndexOf(' - ');
        if (idx === -1) return false;
        var ext = str_(h.sheet.getName().substring(idx + 3));
        return obtenerOficinaPorExtension(ext) === oficinaInterna;
      });
    }

    // Filtrar por agente específico si se especifica
    if (extension) {
      hojasAgente = hojasAgente.filter(function(h) {
        var idx = h.sheet.getName().lastIndexOf(' - ');
        if (idx === -1) return false;
        var ext = str_(h.sheet.getName().substring(idx + 3));
        return ext === extension;
      });
    }

    // Acumular cambios de CRM en memoria para escritura en lotes
    var cambiosCRM = []; // { fila, valores: [...] }

    var totalFilasBorradas = 0;
    var hojasConBorrado = 0;

    for (var i = 0; i < hojasAgente.length; i++) {
      var hojaInfo = hojasAgente[i];
      var shAgente = hojaInfo.sheet;

      var lastAg = shAgente.getLastRow();
      if (lastAg < PRIMERA_FILA_DATOS) continue;

      // Leer TODO el rango de la hoja de agente (A a última columna) para
      // poder reconstruirla en memoria sin usar deleteRows (que es lento en bucle)
      var numCols = shAgente.getLastColumn();
      var datosCompletos = shAgente.getRange(
        PRIMERA_FILA_DATOS,
        1,
        lastAg - PRIMERA_FILA_DATOS + 1,
        numCols
      ).getValues();

      var filasMantener = [];
      var filasBorradasEstaHoja = 0;

      for (var k = 0; k < datosCompletos.length; k++) {
        var filaCompleta = datosCompletos[k];

        var numero = normNumero(str_(filaCompleta[COL_CRM.NUMERO - 1])); // columna D (índice 3)
        if (!numero) {
          // Sin número: mantener la fila, no se borra
          filasMantener.push(filaCompleta);
          totalSinNumero++;
          continue;
        }

        var tipi = str_(filaCompleta[COL_CRM.TIPIFICACION - 1]); // columna F (índice 5)
        var tipiLower = tipi.toLowerCase();

        var esConectado = (tipiLower === 'conectado');

        // Primero: actualizar el CRM para TODAS las filas EXCEPTO las que ya son Perfilado
        // en el CRM (son clientes importantes que no deben cambiarse el estado)
        var clienteCRM = mapaCRM[numero];
        var yaEsPerfiladoEnCRM = clienteCRM && str_(clienteCRM.tipificacion).toLowerCase() === 'perfilado';

        if (clienteCRM && !yaEsPerfiladoEnCRM) {
          // Preparar valores columnas F (6) a U (21) = 16 columnas
          var valores = [];
          for (var c = COL.TIPIFICACION; c <= COL.COMENTARIOS; c++) {
            var v = filaCompleta[c - 1]; // índice 0-based dentro de datosCompletos
            var valor = str_(v !== undefined ? v : '');
            if (c === COL.TIPIFICACION) {
              valor = normalizarEstadoParaEscritura_(valor);
            }
            valores.push(valor);
          }

          cambiosCRM.push({ fila: clienteCRM.fila, valores: valores });
          totalActualizados++;
        } else if (clienteCRM && yaEsPerfiladoEnCRM) {
          totalPerfiladosRespetados++;
        } else {
          totalNoEncontrados++;
        }

        // Segundo: mantener en la hoja de agente solo si NO es Conectado
        if (esConectado) {
          totalBorradoConectado++;
          filasBorradasEstaHoja++;
          // No se agrega a filasMantener -> se borra efectivamente
        } else {
          filasMantener.push(filaCompleta);
        }
      }

      totalFilasBorradas += filasBorradasEstaHoja;
      if (filasBorradasEstaHoja > 0) {
        hojasConBorrado++;
        // Reconstruir hoja en memoria: limpiar rango de datos y escribir solo filas mantenidas
        shAgente.getRange(PRIMERA_FILA_DATOS, 1, shAgente.getLastRow() - 1, numCols).clearContent();
        if (filasMantener.length > 0) {
          shAgente.getRange(PRIMERA_FILA_DATOS, 1, filasMantener.length, filasMantener[0].length)
            .setValues(filasMantener);
        }
      }
    }

    // Escribir cambios en CRM (columnas F a U), agrupando filas contiguas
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
      if (bloqueInicio !== null) {
        shCRM.getRange(bloqueInicio, COL.TIPIFICACION, bloqueFin - bloqueInicio + 1, bloqueValores[0].length)
          .setValues(bloqueValores);
      }
    }

    SpreadsheetApp.flush();

    // Auditoría (resumen técnico)
    try {
      registrarAuditoria_(ss, 'LIMPIAR_CONECTADOS', '', 'asistente', '',
        'Actualizados en CRM: ' + totalActualizados + ', no encontrados en CRM: ' + totalNoEncontrados +
        ', filas sin número: ' + totalSinNumero +
        ', perfilados respetados (no actualizados): ' + totalPerfiladosRespetados +
        ', borrado Conectado: ' + totalBorradoConectado +
        ', hojas de agente procesadas: ' + hojasAgente.length +
        ', hojas con borrado: ' + hojasConBorrado + ' (' + totalFilasBorradas + ' filas totales).' +
        (extension ? ' | Agente específico: ' + extension : ''));
    } catch (e) {}

    // Rellenar países vacíos automáticamente (país basado en prefijo del teléfono)
    var paisResultConectados = rellenarPaisesVacios_(ss);

    var mensajeResumido = 'Limpiar Conectados completado:\n'
      + '• ' + totalBorradoConectado + ' conectado(s) eliminado(s) de la(s) hoja(s) de agente.\n'
      + '• ' + totalActualizados + ' cliente(s) actualizado(s) en el CRM.';

    // Alert nativo de Sheets (aparece sobre el HTML, luego el HTML se cierra)
    try { ui.alert(mensajeResumido); } catch (e) {}

    return {
      ok: true,
      mensaje: mensajeResumido
    };
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'limpiarConectadosMenu', err, {
      hojasAgente: hojasAgente ? hojasAgente.length : 0,
      filasCRM: lastCRM ? lastCRM - 1 : 0
    }));
  }
}

function limpiarMalMomentoYNotInterestMenu(oficina, extension) {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojasAgente = null;
  var lastCRM = 0;
  try {
    var shCRM = getHojaCRM_(ss);
    lastCRM = shCRM.getLastRow();
    if (lastCRM < PRIMERA_FILA_DATOS) {
      ui.alert('La hoja CRM no tiene datos.');
      return;
    }

    // Indexar CRM por número normalizado -> fila
    var mapaCRM = leerCRMIndexado_(ss);

    var totalActualizados = 0;
    var totalNoEncontrados = 0;
    var totalSinNumero = 0;
    var totalPerfiladosRespetados = 0;
    var totalBorradoMalMomento = 0;
    var totalBorradoNotInterest = 0;

    // Obtener hojas de agente dinámicamente
    hojasAgente = obtenerHojasAgente_(ss);

    // Filtrar por oficina si se especifica (y no es 'todas')
    if (oficina && oficina !== 'todas') {
      var oficinaInterna = oficinaMapaOficina(oficina);
      hojasAgente = hojasAgente.filter(function(h) {
        var idx = h.sheet.getName().lastIndexOf(' - ');
        if (idx === -1) return false;
        var ext = str_(h.sheet.getName().substring(idx + 3));
        return obtenerOficinaPorExtension(ext) === oficinaInterna;
      });
    }

    // Filtrar por agente específico si se especifica
    if (extension) {
      hojasAgente = hojasAgente.filter(function(h) {
        var idx = h.sheet.getName().lastIndexOf(' - ');
        if (idx === -1) return false;
        var ext = str_(h.sheet.getName().substring(idx + 3));
        return ext === extension;
      });
    }

    // Acumular cambios de CRM en memoria para escritura en lotes
    var cambiosCRM = []; // { fila, valores: [...] }

    var totalFilasBorradas = 0;
    var hojasConBorrado = 0;

    for (var i = 0; i < hojasAgente.length; i++) {
      var hojaInfo = hojasAgente[i];
      var shAgente = hojaInfo.sheet;

      var lastAg = shAgente.getLastRow();
      if (lastAg < PRIMERA_FILA_DATOS) continue;

      // Leer TODO el rango de la hoja de agente (A a última columna) para
      // poder reconstruirla en memoria sin usar deleteRows (que es lento en bucle)
      var numCols = shAgente.getLastColumn();
      var datosCompletos = shAgente.getRange(
        PRIMERA_FILA_DATOS,
        1,
        lastAg - PRIMERA_FILA_DATOS + 1,
        numCols
      ).getValues();

      var filasMantener = [];
      var filasBorradasEstaHoja = 0;

      for (var k = 0; k < datosCompletos.length; k++) {
        var filaCompleta = datosCompletos[k];

        var numero = normNumero(str_(filaCompleta[COL_CRM.NUMERO - 1])); // columna D (índice 3)
        if (!numero) {
          // Sin número: mantener la fila, no se borra
          filasMantener.push(filaCompleta);
          totalSinNumero++;
          continue;
        }

        var tipi = str_(filaCompleta[COL_CRM.TIPIFICACION - 1]); // columna F (índice 5)
        var tipiLower = tipi.toLowerCase();

        var esMalMomento = (tipiLower === 'mal momento');
        var esNotInterest = (tipiLower === 'not interest');

        // Primero: actualizar el CRM para TODAS las filas EXCEPTO las que ya son Perfilado
        // en el CRM (son clientes importantes que no deben cambiarse el estado)
        var clienteCRM = mapaCRM[numero];
        var yaEsPerfiladoEnCRM = clienteCRM && str_(clienteCRM.tipificacion).toLowerCase() === 'perfilado';

        if (clienteCRM && !yaEsPerfiladoEnCRM) {
          // Preparar valores columnas F (6) a U (21) = 16 columnas
          var valores = [];
          for (var c = COL.TIPIFICACION; c <= COL.COMENTARIOS; c++) {
            var v = filaCompleta[c - 1]; // índice 0-based dentro de datosCompletos
            var valor = str_(v !== undefined ? v : '');
            // La columna F (Tipificacion) tiene validacion de datos (dropdown),
            // normalizamos el valor para que coincida exactamente con un valor
            // permitido y evitar error "Haz clic e introduce un valor de la lista".
            if (c === COL.TIPIFICACION) {
              valor = normalizarEstadoParaEscritura_(valor);
            }
            valores.push(valor);
          }

          cambiosCRM.push({ fila: clienteCRM.fila, valores: valores });
          totalActualizados++;
        } else if (clienteCRM && yaEsPerfiladoEnCRM) {
          // Cliente ya es Perfilado en CRM: no se actualiza, se respeta su estado
          totalPerfiladosRespetados++;
        } else {
          totalNoEncontrados++;
        }

        // Segundo: mantener en la hoja de agente solo si NO es Mal momento ni Not interest
        if (esMalMomento || esNotInterest) {
          if (esMalMomento) {
            totalBorradoMalMomento++;
          } else {
            totalBorradoNotInterest++;
          }
          filasBorradasEstaHoja++;
          // No se agrega a filasMantener -> se borra efectivamente
        } else {
          filasMantener.push(filaCompleta);
        }
      }

      totalFilasBorradas += filasBorradasEstaHoja;
      if (filasBorradasEstaHoja > 0) {
        hojasConBorrado++;
        // Reconstruir hoja en memoria: limpiar rango de datos y escribir solo filas mantenidas
        shAgente.getRange(PRIMERA_FILA_DATOS, 1, shAgente.getLastRow() - 1, numCols).clearContent();
        if (filasMantener.length > 0) {
          shAgente.getRange(PRIMERA_FILA_DATOS, 1, filasMantener.length, filasMantener[0].length)
            .setValues(filasMantener);
        }
      }
    }

    // Escribir cambios en CRM (columnas F a U), agrupando filas contiguas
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

    // Auditoría (resumen)
    try {
      registrarAuditoria_(ss, 'LIMPIAR_MAL_MOMENTO_NOT_INTEREST', '', 'asistente', '',
        'Actualizados en CRM: ' + totalActualizados + ', no encontrados en CRM: ' + totalNoEncontrados +
        ', filas sin número: ' + totalSinNumero +
        ', perfilados respetados (no actualizados): ' + totalPerfiladosRespetados +
        ', borrado Mal momento: ' + totalBorradoMalMomento +
        ', borrado Not interest: ' + totalBorradoNotInterest +
        ', hojas de agente procesadas: ' + hojasAgente.length +
        ', hojas con borrado: ' + hojasConBorrado + ' (' + totalFilasBorradas + ' filas totales).');
    } catch (e) {}

    // Rellenar países vacíos automáticamente (país basado en prefijo del teléfono)
    var paisResultMalMomento = rellenarPaisesVacios_(ss);

    var mensajeResumido = 'Limpiar Mal momento y Not interest completado:\n'
      + '• ' + (totalBorradoMalMomento + totalBorradoNotInterest) + ' fila(s) eliminada(s) de la(s) hoja(s) de agente.\n'
      + '• ' + totalActualizados + ' cliente(s) actualizado(s) en el CRM.';

    // Alert nativo de Sheets (aparece sobre el HTML, luego el HTML se cierra)
    try { ui.alert(mensajeResumido); } catch (e) {}

    return {
      ok: true,
      mensaje: mensajeResumido
    };
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'limpiarMalMomentoYNotInterestMenu', err, {
      hojasAgente: hojasAgente ? hojasAgente.length : 0,
      filasCRM: lastCRM ? lastCRM - 1 : 0
    }));
  }
}

/**
 * Wrapper para llamada desde HTML: limpiarMalMomentoYNotInterest(oficina, extension).
 */
function limpiarMalMomentoYNotInterest(oficina, extension) {
  return limpiarMalMomentoYNotInterestMenu(oficina, extension);
}

/**
 * Devuelve el nombre de oficina tal cual (FTD/RETE son los mismos interna y externamente).
 */
function oficinaMapaOficina(oficinaUI) {
  var mapa = { 'FTD': 'FTD', 'RETE': 'RETE' };
  return mapa[oficinaUI] || oficinaUI;
}

/**
 * Wrapper: ejecuta limpiarConectadosMenu con oficina y/o agente específico.
 * Llamado desde el HTML de SeleccionarOficina_LimpiarConectados.
 * @param {string|null} oficina 'FTD', 'RETE', o null para todas
 * @param {string|null} extension extensión del agente específico, o null para todos
 */
function limpiarConectados(oficina, extension) {
  // Si oficina es 'todas', pasar null para no filtrar por oficina
  var oficinaInterna = oficina && oficina !== 'todas' ? oficina : null;
  return limpiarConectadosMenu(oficinaInterna, extension);
}

/**
 * Obtiene resumen de una oficina para mostrar en el HTML de Limpiar Conectados.
 * @param {string} oficinaInterna 'FTD' o 'RETE'
 * @return {Object} { totalAgentes, totalConectados }
 */
function obtenerResumenOficinaConectados(oficinaInterna) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojasAgente = obtenerHojasAgente_(ss);
  var totalAgentes = 0;
  var totalConectados = 0;

  for (var i = 0; i < hojasAgente.length; i++) {
    var hojaInfo = hojasAgente[i];
    var shAgente = hojaInfo.sheet;
    var nombreHoja = shAgente.getName();
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx === -1) continue;
    var ext = str_(nombreHoja.substring(idx + 3));
    if (obtenerOficinaPorExtension(ext) !== oficinaInterna) continue;

    totalAgentes++;

    var lastAg = shAgente.getLastRow();
    if (lastAg < PRIMERA_FILA_DATOS) continue;

    var datos = shAgente.getRange(
      PRIMERA_FILA_DATOS,
      COL.TIPIFICACION,
      lastAg - PRIMERA_FILA_DATOS + 1,
      1
    ).getValues();

    for (var k = 0; k < datos.length; k++) {
      var tipi = str_(datos[k][0]).toLowerCase();
      if (tipi === 'conectado') totalConectados++;
    }
  }

  return {
    totalAgentes: totalAgentes,
    totalConectados: totalConectados
  };
}

/**
 * Wrapper: ejecuta limpiarConectadosMenu para un agente específico.
 * Llamado desde el HTML de SeleccionarOficina_LimpiarConectados.
 */
function limpiarConectadosConAgente(extension) {
  return limpiarConectadosMenu(null, extension);
}
