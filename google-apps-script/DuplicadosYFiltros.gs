/**
 * Ascend CRM — Detección de duplicados y filtros (movimiento por estado)
 * ---------------------------------------------------------------------------
 * Duplicados en CRM y en hojas de agentes, mover filas por estado,
 * organizar lista, mezclar clientes, limpiar/borrar hojas de agentes.
 */

// =========================================================================
// 9. FILTROS (movimiento por estado, organizar, duplicados)
// =========================================================================

var COLOR_ROJO = '#ED5845';
var COLOR_AMARILLO = '#FFF2CC';
var COLOR_VERDE = '#A6CC9B';

var ORDEN_ESTADOS = ['perfilado', 'followup', 'abierto', 'en curso', 'conectado', 'mal momento', 'not interest', 'nuevo'];
var ORDEN_ORGANIZAR = ['perfilado', 'followup', 'abierto', 'en curso', 'conectado', 'nuevo', 'mal momento', 'not interest'];
var ESTADOS_MAL_MOMENTO = ['mal momento', 'not interest', 'not interes'];
var ESTADO_CONECTADO = 'conectado';

// =========================================================================
// 9.x. ORGANIZAR LISTA POR ESTADO (submenú: Hoja actual / Todos los agentes / CRM)
// =========================================================================

/**
 * Helper central: organiza UNA hoja por prioridad de estado (ORDEN_ORGANIZAR).
 * No muestra alertas; devuelve { filasOrdenadas } o lanza error.
 * - Si la hoja es CRM, usa hoja temporal para evitar pérdida de datos.
 * - Si no, reescribe en directo por lotes.
 */
function _organizarHojaPorEstado_(ss, hoja) {
    var nombreHoja = hoja.getName();

    // Columnas reales de datos: B(2)..W(23). Columna A (1) se ignora.
    var COL_INICIO = 2;   // B
    var COL_FIN = COL_CRM.ASESOR_ASIGNADO; // W = 23
    var numCols = COL_FIN - COL_INICIO + 1; // 22 columnas
    var idxNumero = COL_CRM.NUMERO - COL_INICIO;   // 2 (columna D dentro de B..W)
    var idxEstado = COL_CRM.TIPIFICACION - COL_INICIO; // 4 (columna F dentro de B..W)

    var n = hoja.getLastRow() - 1;

    // 1. Leer todos los datos de una sola vez (1 llamada a la API)
    var datos = hoja.getRange(2, COL_INICIO, n, numCols).getValues();

    // 2. Separar filas con número de teléfono de las filas vacías.
    var filasConDatos = [];
    var filasVacias = [];
    for (var i = 0; i < n; i++) {
      if (str_(datos[i][idxNumero])) {
        filasConDatos.push(i);
      } else {
        filasVacias.push(i);
      }
    }

    if (filasConDatos.length === 0) {
      return { filasOrdenadas: 0 };
    }

    // =====================================================================
    // ESTRATEGIA CRM: hoja temporal para evitar duplicados y pérdida de datos
    // =====================================================================
    if (nombreHoja === HOJA_CRM) {
      // Agrupar filas con datos por estado según ORDEN_ORGANIZAR.
      // Cada estado conserva el orden relativo original de sus filas.
      var grupos = {};
      for (var x = 0; x < filasConDatos.length; x++) {
        var i = filasConDatos[x];
        var estado = String(datos[i][idxEstado] || '').toLowerCase();
        if (!grupos[estado]) grupos[estado] = [];
        grupos[estado].push(i);
      }

      // Construir orden final: primero los estados en ORDEN_ORGANIZAR,
      // luego los estados desconocidos, y por último las filas vacías.
      var ordenIndices = [];
      for (var o = 0; o < ORDEN_ORGANIZAR.length; o++) {
        var estado = ORDEN_ORGANIZAR[o];
        if (grupos[estado]) {
          for (var g = 0; g < grupos[estado].length; g++) {
            ordenIndices.push(grupos[estado][g]);
          }
        }
      }
      // Estados no reconocidos (no están en ORDEN_ORGANIZAR)
      for (var est in grupos) {
        var yaAgregado = false;
        for (var o = 0; o < ORDEN_ORGANIZAR.length; o++) {
          if (ORDEN_ORGANIZAR[o] === est) { yaAgregado = true; break; }
        }
        if (!yaAgregado) {
          for (var g = 0; g < grupos[est].length; g++) {
            ordenIndices.push(grupos[est][g]);
          }
        }
      }
      // Filas vacías al final
      for (var v = 0; v < filasVacias.length; v++) {
        ordenIndices.push(filasVacias[v]);
      }

      // Construir matriz ordenada en memoria (cada fila aparece exactamente una vez)
      var datosOrdenados = [];
      for (var k = 0; k < ordenIndices.length; k++) {
        datosOrdenados.push(datos[ordenIndices[k]]);
      }

      // Escribir primero en una hoja temporal. Solo si se completa sin errores,
      // se borra CRM y se copia la temporal sobre CRM. Así, si se interrumpe
      // antes de tocar CRM, el CRM original queda intacto.
      var hojaTemp = null;
      try {
        var nombreTemp = 'Temp_Organizar_CRM_' + new Date().getTime();
        hojaTemp = ss.insertSheet(nombreTemp);

        // Escribir en temporal en lotes pequeños (evita timeout de 30s)
        var TAMANO_LOTE = 3000;
        for (var loteIni = 0; loteIni < datosOrdenados.length; loteIni += TAMANO_LOTE) {
          var loteFin = Math.min(loteIni + TAMANO_LOTE, datosOrdenados.length);
          var loteDatos = datosOrdenados.slice(loteIni, loteFin);
          hojaTemp.getRange(loteIni + 1, 1, loteDatos.length, numCols).setValues(loteDatos);
          SpreadsheetApp.flush();
        }

        // La temporal está completa y verificada. Ahora actualizar CRM.
        // 3a. Borrar datos existentes de CRM (filas 2..última, columnas B..W)
        var filasCRM = hoja.getLastRow() - 1;
        if (filasCRM > 0) {
          hoja.getRange(2, COL_INICIO, filasCRM, numCols).clearContent();
        }

        // 3b. Escribir datos ordenados al CRM en lotes pequeños (desde memoria,
        //     no se lee de la temporal de vuelta, evitando getValues/setValues masivos)
        var TAMANO_LOTE = 3000;
        for (var loteIni = 0; loteIni < datosOrdenados.length; loteIni += TAMANO_LOTE) {
          var loteFin = Math.min(loteIni + TAMANO_LOTE, datosOrdenados.length);
          var loteDatos = datosOrdenados.slice(loteIni, loteFin);
          hoja.getRange(2 + loteIni, COL_INICIO, loteDatos.length, numCols).setValues(loteDatos);
          SpreadsheetApp.flush();
        }

        // 3c. Limpiar filas sobrantes si el CRM quedó más corto
        var filasExistentes = hoja.getLastRow() - 1;
        var filasNuevas = datosOrdenados.length;
        if (filasExistentes > filasNuevas) {
          hoja.getRange(2 + filasNuevas, COL_INICIO, filasExistentes - filasNuevas, numCols).clearContent();
        }

        // Éxito: borrar hoja temporal
        ss.deleteSheet(hojaTemp);
        hojaTemp = null;

        SpreadsheetApp.flush();
        return { filasOrdenadas: filasConDatos.length };
      } catch (errTemp) {
        // Si falló algo con la temporal, NO la borramos para que los datos
        // se puedan recuperar manualmente. CRM no se tocó si falló antes
        // del borrado; si falló después del borrado, la temporal tiene los datos.
        throw errTemp;
      } finally {
        if (hojaTemp) {
          // Quedó una hoja temporal por error intermedio; no se borra automáticamente
          // para evitar pérdida de datos. El usuario puede revisarla y borrarla manualmente.
        }
      }
    }
    // =====================================================================
    // ESTRATEGIA hojas de agente: orden directo por prioridad, en lotes
    // =====================================================================
    else {
      var filasConOrden = [];
      for (var x = 0; x < filasConDatos.length; x++) {
        var i = filasConDatos[x];
        var valorF = String(datos[i][idxEstado] || '').toLowerCase();
        var orden = ORDEN_ORGANIZAR.indexOf(valorF);
        if (orden === -1) orden = 999; // estados desconocidos van al final
        filasConOrden.push({ orden: orden, indice: i });
      }

      // Ordenar por prioridad (menor número = primero)
      filasConOrden.sort(function (a, b) { return a.orden - b.orden; });

      // Construir matriz ordenada: cada fila aparece exactamente una vez
      var datosOrdenadosAgente = [];
      for (var k = 0; k < filasConOrden.length; k++) {
        datosOrdenadosAgente.push(datos[filasConOrden[k].indice]);
      }
      for (var v = 0; v < filasVacias.length; v++) {
        datosOrdenadosAgente.push(datos[filasVacias[v]]);
      }

      // Escribir en lotes pequeños para evitar timeout
      var TAMANO_LOTE = 3000;
      for (var loteIni = 0; loteIni < datosOrdenadosAgente.length; loteIni += TAMANO_LOTE) {
        var loteFin = Math.min(loteIni + TAMANO_LOTE, datosOrdenadosAgente.length);
        var loteDatos = datosOrdenadosAgente.slice(loteIni, loteFin);
        hoja.getRange(2 + loteIni, COL_INICIO, loteDatos.length, numCols).setValues(loteDatos);
        SpreadsheetApp.flush();
      }

      // Limpiar filas sobrantes al final
      var filasOcupadas = datosOrdenadosAgente.length;
      var filasSobrantes = n - filasOcupadas;
      if (filasSobrantes > 0) {
        hoja.getRange(2 + filasOcupadas, COL_INICIO, filasSobrantes, numCols).clearContent();
      }

      SpreadsheetApp.flush();
      return { filasOrdenadas: filasConDatos.length };
    }
}

/**
 * Menú: Organizar lista por estado > Hoja actual.
 * Organiza la hoja activa por prioridad de estado.
 */
function organizarListaHojaActualMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getActiveSheet();
  var nombreHoja = hoja.getName();
  try {
    // No organizar hojas del sistema ni de resumen.
    if (nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
        || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES
        || nombreHoja === HOJA_ERRORES || nombreHoja === HOJA_DATOS) {
      ui.alert('No se puede organizar la hoja "' + nombreHoja + '".\n\nUsa esta opción desde la hoja CRM, una hoja de agente ("Nombre - EXTENSION") o "Todos los agentes".');
      return;
    }

    if (hoja.getLastRow() < 2) {
      ui.alert('La hoja "' + nombreHoja + '" no tiene datos para organizar.');
      return;
    }

    var res = _organizarHojaPorEstado_(ss, hoja);
    if (res.filasOrdenadas === 0) {
      ui.alert('No hay filas con datos para organizar en la hoja "' + nombreHoja + '".');
      return;
    }

    SpreadsheetApp.flush();
    registrarAuditoria_(ss, 'ORGANIZAR_LISTA', '', 'asistente', '',
      'Hoja "' + nombreHoja + '" organizada por prioridad de estado (' + res.filasOrdenadas + ' fila(s)).');
    ui.alert('Lista organizada por prioridad de estado.\n\nFilas ordenadas: ' + res.filasOrdenadas + '\nHoja: ' + nombreHoja);
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'organizarListaHojaActualMenu', err, {
      hoja: nombreHoja,
      ultimaFila: hoja.getLastRow()
    }));
  }
}

/**
 * Menú: Organizar lista por estado > Todos los agentes.
 * Organiza todas las hojas de agente ("Nombre - EXTENSION") por prioridad de estado.
 */
function organizarListaTodosAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    // Detectar hojas de agente (patrón "Nombre - EXTENSION" con extensión no vacía)
    var hojas = ss.getSheets();
    var hojasAgente = [];
    for (var s = 0; s < hojas.length; s++) {
      var sh = hojas[s];
      var nombreHoja = sh.getName();
      var idx = nombreHoja.lastIndexOf(' - ');
      if (idx !== -1) {
        var ext = str_(nombreHoja.substring(idx + 3));
        if (ext) hojasAgente.push(sh);
      }
    }

    if (hojasAgente.length === 0) {
      ui.alert('No se encontraron hojas de agente ("Nombre - EXTENSION") en este spreadsheet.');
      return;
    }

    var organizadas = 0;
    var filasTotales = 0;
    var omitidas = [];

    for (var h = 0; h < hojasAgente.length; h++) {
      var hojaA = hojasAgente[h];
      var nombreA = hojaA.getName();
      if (hojaA.getLastRow() < 2) {
        omitidas.push(nombreA + ' (sin datos)');
        continue;
      }
      var res = _organizarHojaPorEstado_(ss, hojaA);
      if (res.filasOrdenadas > 0) {
        organizadas++;
        filasTotales += res.filasOrdenadas;
      } else {
        omitidas.push(nombreA + ' (sin filas con teléfono)');
      }
      SpreadsheetApp.flush();
    }

    registrarAuditoria_(ss, 'ORGANIZAR_LISTA_AGENTES', '', 'asistente', '',
      'Hojas de agente organizadas: ' + organizadas + ' (' + filasTotales + ' fila(s) en total).');

    var msg = 'Hojas de agente organizadas: ' + organizadas + ' de ' + hojasAgente.length + '\nFilas ordenadas en total: ' + filasTotales;
    if (omitidas.length > 0) {
      msg += '\n\nOmitidas:\n• ' + omitidas.join('\n• ');
    }
    ui.alert(msg);
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'organizarListaTodosAgentesMenu', err, {}));
  }
}

/**
 * Menú: Organizar lista por estado > CRM.
 * Organiza la hoja CRM por prioridad de estado (usa hoja temporal por seguridad).
 */
function organizarListaCRMMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var hojaCRM = ss.getSheetByName(HOJA_CRM);
    if (!hojaCRM) {
      ui.alert('No existe la hoja "' + HOJA_CRM + '" en este spreadsheet.');
      return;
    }
    if (hojaCRM.getLastRow() < 2) {
      ui.alert('La hoja "' + HOJA_CRM + '" no tiene datos para organizar.');
      return;
    }

    var res = _organizarHojaPorEstado_(ss, hojaCRM);
    if (res.filasOrdenadas === 0) {
      ui.alert('No hay filas con datos para organizar en la hoja "' + HOJA_CRM + '".');
      return;
    }

    SpreadsheetApp.flush();
    registrarAuditoria_(ss, 'ORGANIZAR_CRM', '', 'asistente', '',
      'CRM organizado por prioridad de estado (' + res.filasOrdenadas + ' fila(s)).');
    ui.alert('CRM organizado por prioridad de estado.\n\nFilas procesadas: ' + res.filasOrdenadas + '\nHoja: ' + HOJA_CRM);
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'organizarListaCRMMenu', err, {}));
  }
}

// =========================================================================
// 9.5. LIMPIAR HOJAS DE AGENTES (mantener las hojas, vaciar datos)
// =========================================================================

/**
 * Limpia el contenido de datos de las hojas de agentes (mantiene las hojas y encabezados)
 * y libera la columna "Asesor asignado" en la hoja CRM para que esos clientes
 * queden disponibles para una nueva distribución.
 */
function limpiarHojasAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var shCRM = getHojaCRM_(ss);

    // Contar clientes actualmente asignados en CRM
    var clientesAsignados = 0;
    if (shCRM.getLastRow() >= 2) {
      var ucolCRM = shCRM.getLastColumn();
      var datosCRM = shCRM.getRange(2, 1, shCRM.getLastRow() - 1, ucolCRM).getValues();
      for (var i = 0; i < datosCRM.length; i++) {
        if (str_(datosCRM[i][COL_CRM.ASESOR_ASIGNADO - 1]) !== '') {
          clientesAsignados++;
        }
      }
    }

    if (clientesAsignados === 0) {
      ui.alert('No hay clientes asignados a ningún agente. No hay nada que limpiar.');
      return;
    }

    var confirmacion = ui.alert(
      'Limpiar hojas de agentes',
      'Esto vaciará el contenido de las 7 hojas de agentes y liberará ' +
      clientesAsignados + ' cliente(s) en la hoja CRM.\n\n' +
      'Los clientes seguirán en CRM pero quedarán SIN asignar.\n' +
      'Las hojas de agentes se mantendrán (solo se vacían sus datos).\n\n¿Estás seguro?',
      ui.ButtonSet.YES_NO
    );

    if (confirmacion !== ui.Button.YES) return;

    var hojasVaciadas = 0;
    var totalFilasBorradas = 0;
    var numerosHojaAVaciar = []; // números de teléfono de hojas que se vaciarán

    // 1. Vaciar cada hoja de agente (mantener encabezados en fila 1)
    // Se procesan todas las hojas con formato "Nombre - EXTENSION",
    // sin depender de una lista hardcodeada de extensiones.
    var hojas = ss.getSheets();
    for (var s = 0; s < hojas.length; s++) {
      var sh = hojas[s];
      var nombreHoja = sh.getName();
      // Ignorar hojas del sistema
      if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
          || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES || nombreHoja === HOJA_ERRORES) continue;
      var idx = nombreHoja.lastIndexOf(' - ');
      if (idx !== -1) {
        var ext = str_(nombreHoja.substring(idx + 3));
        if (ext) {
          // Es una hoja de agente
          if (sh.getLastRow() > 1) {
            // Recolectar números antes de vaciar, para limpiar W en CRM después
            var datosHoja = sh.getRange(2, COL_CRM.NUMERO, sh.getLastRow() - 1, 1).getValues();
            for (var dh = 0; dh < datosHoja.length; dh++) {
              var numHoja = normNumero(str_(datosHoja[dh][0]));
              if (numHoja) numerosHojaAVaciar.push(numHoja);
            }
            var filas = sh.getLastRow() - 1;
            sh.getRange(2, 1, filas, sh.getLastColumn()).clearContent();
            totalFilasBorradas += filas;
          }
          hojasVaciadas++;
        }
      }
    }

    // 2. Limpiar columna W (Asesor asignado) en CRM para clientes que estaban
    //    en hojas de agente vaciadas. Evita huérfanos: asesor asignado en W
    //    pero sin hoja de agente activa (rompería la regla de una sola asignación).
    if (numerosHojaAVaciar.length > 0) {
      var lastCRM = shCRM.getLastRow();
      if (lastCRM >= 2) {
        var datosCRM = shCRM.getRange(2, COL_CRM.NUMERO, lastCRM - 1, COL_CRM.ASESOR_ASIGNADO - COL_CRM.NUMERO + 1).getValues();
        var cambiosW = []; // { fila, valor: '' }
        for (var i = 0; i < datosCRM.length; i++) {
          var numCRM = normNumero(str_(datosCRM[i][0]));
          var asesorActual = str_(datosCRM[i][COL_CRM.ASESOR_ASIGNADO - COL_CRM.NUMERO]);
          if (numCRM && asesorActual && numerosHojaAVaciar.indexOf(numCRM) !== -1) {
            cambiosW.push({ fila: 2 + i, valor: '' });
          }
        }
        if (cambiosW.length > 0) {
          cambiosW.sort(function(a, b) { return a.fila - b.fila; });
          var bloqueInicio = null;
          var bloqueFin = null;
          var bloqueValores = [];
          for (var c = 0; c < cambiosW.length; c++) {
            var fila = cambiosW[c].fila;
            if (bloqueInicio === null) {
              bloqueInicio = fila;
              bloqueFin = fila;
              bloqueValores = [['']];
            } else if (fila === bloqueFin + 1) {
              bloqueFin = fila;
              bloqueValores.push(['']);
            } else {
              shCRM.getRange(bloqueInicio, COL_CRM.ASESOR_ASIGNADO, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
              bloqueInicio = fila;
              bloqueFin = fila;
              bloqueValores = [['']];
            }
          }
          if (bloqueInicio !== null) {
            shCRM.getRange(bloqueInicio, COL_CRM.ASESOR_ASIGNADO, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
          }
        }
      }
    }

    SpreadsheetApp.flush();

    // 3. Registrar auditoría
    registrarAuditoria_(ss, 'LIMPIAR_HOJAS_AGENTES', '', 'asistente', '',
      'Se vaciaron ' + hojasVaciadas + ' hoja(s) de agente (' + totalFilasBorradas + ' fila(s) de datos). ' +
      'Columna W de CRM limpiada para ' + numerosHojaAVaciar.length + ' número(s) de teléfono (huérfanos).');

    ui.alert(
      '✅ Hojas de agentes limpiadas.\n\n' +
      'Hojas vaciadas: ' + hojasVaciadas + '\n' +
      'Filas de datos borradas: ' + totalFilasBorradas + '\n\n' +
      'Columna W (Asesor asignado) en CRM limpiada para clientes huérfanos.\n' +
      'Los clientes con Tipificación != "Nuevo" ya no aparecen en futuras distribuciones.\n' +
    'Ya puedes volver a usar "Distribuir a agentes" para los clientes que sigan como "Nuevo".'
  );
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'limpiarHojasAgentesMenu', err, {
      hojasVaciadas: hojasVaciadas ? hojasVaciadas : 0,
      filasBorradas: totalFilasBorradas ? totalFilasBorradas : 0
    }));
  }
}

// =========================================================================
// 9.6. DETECTAR DUPLICADOS ENTRE HOJAS DE AGENTES
// =========================================================================

/**
 * Menú: detecta duplicados de teléfono SOLO entre las hojas de agentes
 * (no toca CRM ni Perfilados). Muestra un diálogo con los teléfonos
 * que aparecen en más de una hoja de agente.
 */
function detectarDuplicadosEntreAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var resultado = detectarDuplicadosEntreAgentesServidor(ss);
    var html = HtmlService.createHtmlOutputFromFile('DuplicadosEntreAgentes')
      .setWidth(700)
      .setHeight(500);
    // Pasar los resultados como parámetro mediante PropertiesService temporal
    var scriptProps = PropertiesService.getScriptProperties();
    scriptProps.setProperty('dup_entre_agentes_json', JSON.stringify(resultado));
    ui.showModalDialog(html, 'Duplicados entre hojas de agentes');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'detectarDuplicadosEntreAgentesMenu', err, {}));
  }
}

/**
 * Detecta teléfonos duplicados solo entre hojas de agentes (no CRM, no Perfilados).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Object} { totalHojas, totalTelefonos, totalDuplicados, grupos: [{numero, hojas: [{nombre, extension}], count}] }
 */
function detectarDuplicadosEntreAgentesServidor(ss) {
  var hojas = ss.getSheets();
  var hojasAgente = [];
  for (var s = 0; s < hojas.length; s++) {
    var sh = hojas[s];
    var nombreHoja = sh.getName();
    // Ignorar hojas del sistema
    if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
        || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      if (ext) {
        hojasAgente.push({ sheet: sh, nombre: nombreHoja, ext: ext });
      }
    }
  }

  // Indexar teléfonos -> lista de hojas donde aparecen
  var mapaTelefonos = {}; // numero normalizado -> [{nombre, extension, fila}]
  var totalTelefonos = 0;

  for (var h = 0; h < hojasAgente.length; h++) {
    var sh = hojasAgente[h].sheet;
    var lastAg = sh.getLastRow();
    if (lastAg < 2) continue;

    // Leer columna D (Numero) y columna B (Nombre) para contexto
    var datos = sh.getRange(2, COL_CRM.NOMBRE, lastAg - 1, COL_CRM.NUMERO).getValues();
    for (var i = 0; i < datos.length; i++) {
      var nombre = str_(datos[i][COL_CRM.NOMBRE - COL_CRM.NOMBRE]);
      var numero = normNumero(str_(datos[i][COL_CRM.NUMERO - COL_CRM.NOMBRE]));
      if (!numero) continue;

      totalTelefonos++;
      if (!mapaTelefonos[numero]) {
        mapaTelefonos[numero] = [];
      }
      mapaTelefonos[numero].push({
        hoja: hojasAgente[h].nombre,
        extension: hojasAgente[h].ext,
        fila: 2 + i,
        nombreCliente: nombre
      });
    }
  }

  // Filtrar solo los que aparecen en más de una hoja
  var grupos = [];
  for (var num in mapaTelefonos) {
    var apariciones = mapaTelefonos[num];
    if (apariciones.length > 1) {
      // Verificar que sean en hojas distintas (un mismo teléfono puede aparecer 2 veces en la misma hoja)
      var hojasDistintas = {};
      for (var a = 0; a < apariciones.length; a++) {
        hojasDistintas[apariciones[a].hoja] = true;
      }
      var clavesHoja = Object.keys(hojasDistintas);
      if (clavesHoja.length > 1) {
        grupos.push({
          numero: num,
          hojas: apariciones,
          count: clavesHoja.length
        });
      }
    }
  }

  // Ordenar por número de hojas (más duplicados primero)
  grupos.sort(function(a, b) { return b.count - a.count; });

  return {
    totalHojas: hojasAgente.length,
    totalTelefonos: totalTelefonos,
    totalDuplicados: grupos.length,
    grupos: grupos
  };
}

/**
 * Wrapper para que el HTML lea los resultados del duplicado desde PropertiesService.
 */
function obtenerDuplicadosEntreAgentesJSON() {
  var scriptProps = PropertiesService.getScriptProperties();
  var json = scriptProps.getProperty('dup_entre_agentes_json');
  scriptProps.deleteProperty('dup_entre_agentes_json');
  return json || null;
}

// =========================================================================
// 9.7. MARCAR DUPLICADOS ENTRE AGENTES
// =========================================================================

/**
 * Menú: marca duplicados de teléfono entre hojas de agentes.
 * El duplicado más importante se marca de verde, los demás de rojo y se mueven al final de su hoja.
 * Solo afecta hojas de agentes, no toca CRM ni Perfilados.
 */
function marcarDuplicadosEntreAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var resultado = marcarDuplicadosEntreAgentesServidor(ss);
    var scriptProps = PropertiesService.getScriptProperties();
    scriptProps.setProperty('marcar_dup_entre_agentes_json', JSON.stringify(resultado));
    var html = HtmlService.createHtmlOutputFromFile('MarcarDuplicadosEntreAgentes')
      .setWidth(700)
      .setHeight(500);
    ui.showModalDialog(html, 'Marcar duplicados entre agentes');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'marcarDuplicadosEntreAgentesMenu', err, {}));
  }
}

/**
 * Marca duplicados de teléfono entre hojas de agentes.
 * - El duplicado más importante (primera hoja alfabéticamente) se marca de VERDE.
 * - Los duplicados menos importantes se marcan de ROJO y se mueven al final de su hoja.
 * Solo afecta hojas de agentes, no CRM ni Perfilados.
 */
function marcarDuplicadosEntreAgentesServidor(ss) {
  var hojas = ss.getSheets();
  var hojasAgente = [];
  for (var s = 0; s < hojas.length; s++) {
    var sh = hojas[s];
    var nombreHoja = sh.getName();
    if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
        || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      if (ext) hojasAgente.push({ sheet: sh, nombre: nombreHoja, ext: ext });
    }
  }

  // Ordenar hojas alfabéticamente para determinar cuál es "más importante"
  hojasAgente.sort(function(a, b) { return a.nombre.localeCompare(b.nombre); });

  // Indexar teléfonos -> lista de apariciones
  var mapaTelefonos = {}; // numero normalizado -> [{hoja, nombre, extension, fila, nombreCliente}]
  var totalTelefonos = 0;

  for (var h = 0; h < hojasAgente.length; h++) {
    var sh = hojasAgente[h].sheet;
    var lastAg = sh.getLastRow();
    if (lastAg < 2) continue;

    var datos = sh.getRange(2, COL_CRM.NOMBRE, lastAg - 1, COL_CRM.NUMERO).getValues();
    for (var i = 0; i < datos.length; i++) {
      var nombreCliente = str_(datos[i][COL_CRM.NOMBRE - COL_CRM.NOMBRE]);
      var numero = normNumero(str_(datos[i][COL_CRM.NUMERO - COL_CRM.NUMERO]));
      if (!numero) continue;

      totalTelefonos++;
      if (!mapaTelefonos[numero]) {
        mapaTelefonos[numero] = [];
      }
      mapaTelefonos[numero].push({
        hoja: hojasAgente[h].nombre,
        nombreHojaObj: hojasAgente[h],
        extension: hojasAgente[h].ext,
        fila: 2 + i,
        nombreCliente: nombreCliente
      });
    }
  }

  // Filtrar solo los que aparecen en más de una hoja DISTINTA
  var grupos = [];
  for (var num in mapaTelefonos) {
    var apariciones = mapaTelefonos[num];
    var hojasDistintas = {};
    for (var a = 0; a < apariciones.length; a++) {
      hojasDistintas[apariciones[a].hoja] = true;
    }
    var clavesHoja = Object.keys(hojasDistintas);
    if (clavesHoja.length > 1) {
      grupos.push({
        numero: num,
        hojas: apariciones,
        count: clavesHoja.length
      });
    }
  }

  // Ordenar por cantidad de hojas (más duplicados primero)
  grupos.sort(function(a, b) { return b.count - a.count; });

  // Colores
  var COLOR_VERDE = '#A6CC9B'; // más importante
  var COLOR_ROJO = '#ED5845';  // menos importante

  var totalMarcadosVerde = 0;
  var totalMarcadosRojo = 0;
  var totalMovidos = 0;

  // Procesar cada grupo de duplicados
  for (var g = 0; g < grupos.length; g++) {
    var grupo = grupos[g];
    var apariciones = grupo.hojas;

    // Ordenar apariciones por nombre de hoja (alfabéticamente)
    apariciones.sort(function(a, b) { return a.hoja.localeCompare(b.hoja); });

    // El primero es el más importante -> VERDE
    var primera = apariciones[0];
    try {
      primera.nombreHojaObj.sheet.getRange(primera.fila, 1, 1, 21).setBackground(COLOR_VERDE);
      totalMarcadosVerde++;
    } catch (e) {}

    // Los demás -> ROJO y marcar para mover al final
    for (var k = 1; k < apariciones.length; k++) {
      var ap = apariciones[k];
      try {
        ap.nombreHojaObj.sheet.getRange(ap.fila, 1, 1, 21).setBackground(COLOR_ROJO);
        totalMarcadosRojo++;
      } catch (e) {}
    }
  }

  // Ahora mover las filas marcadas de rojo al final de cada hoja
  // Recolectar filas a mover por hoja
  var filasMoverPorHoja = {}; // nombreHoja -> [filas]
  for (var g = 0; g < grupos.length; g++) {
    var grupo = grupos[g];
    var apariciones = grupo.hojas;
    for (var k = 1; k < apariciones.length; k++) {
      var ap = apariciones[k];
      if (!filasMoverPorHoja[ap.hoja]) filasMoverPorHoja[ap.hoja] = [];
      filasMoverPorHoja[ap.hoja].push(ap.fila);
    }
  }

  // Para cada hoja, reescribir moviendo filas marcadas al final
  for (var hojaNombre in filasMoverPorHoja) {
    var filasMover = filasMoverPorHoja[hojaNombre].sort(function(a, b) { return b - a; }); // descendente
    var sh = ss.getSheetByName(hojaNombre);
    if (!sh) continue;

    var lastAg = sh.getLastRow();
    if (lastAg < 2) continue;

    var numCols = sh.getLastColumn();
    var datos = sh.getRange(2, 1, lastAg - 1, numCols).getValues();

    var filasMantener = [];
    var filasMoverDatos = [];

    // Identificar qué filas son de mover (por número de fila original)
    var setFilasMover = {};
    for (var fm = 0; fm < filasMover.length; fm++) {
      setFilasMover[filasMover[fm]] = true;
    }

    for (var i = 0; i < datos.length; i++) {
      var filaReal = 2 + i;
      if (setFilasMover[filaReal]) {
        filasMoverDatos.push(datos[i]);
      } else {
        filasMantener.push(datos[i]);
      }
    }

    // Reescribir la hoja: primero las que se mantienen, luego las movidas al final
    sh.getRange(2, 1, filasMantener.length, numCols).setValues(filasMantener);
    if (filasMoverDatos.length > 0) {
      sh.getRange(filasMantener.length + 2, 1, filasMoverDatos.length, numCols).setValues(filasMoverDatos);
    }

    // Limpiar filas sobrantes si la hoja se quedó más corta
    var filasTotalesNuevas = filasMantener.length + filasMoverDatos.length;
    if (filasTotalesNuevas < lastAg - 1) {
      var filasVacias = lastAg - 1 - filasTotalesNuevas;
      sh.getRange(filasTotalesNuevas + 2, 1, filasVacias, numCols).clearContent();
    }

    totalMovidos += filasMoverDatos.length;
  }

  SpreadsheetApp.flush();

  return {
    totalHojas: hojasAgente.length,
    totalTelefonos: totalTelefonos,
    totalGrupos: grupos.length,
    totalMarcadosVerde: totalMarcadosVerde,
    totalMarcadosRojo: totalMarcadosRojo,
    totalMovidos: totalMovidos
  };
}

/**
 * Wrapper para leer resultados desde PropertiesService.
 */
function obtenerMarcarDuplicadosJSON() {
  var scriptProps = PropertiesService.getScriptProperties();
  var json = scriptProps.getProperty('marcar_dup_entre_agentes_json');
  scriptProps.deleteProperty('marcar_dup_entre_agentes_json');
  return json || null;
}
