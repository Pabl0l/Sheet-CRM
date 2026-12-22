/**
 * Ascend CRM — Revolver conectados entre agentes
 * ---------------------------------------------------------------------------
 * Lee los clientes con Tipificación = "Conectado" de las hojas de agentes
 * de una oficina específica y los reparte equitativamente entre los agentes
 * de esa misma oficina.
 *
 * Reglas de negocio:
 * - Solo lee de hojas de agentes (no del CRM).
 * - Solo procesa agentes de la oficina seleccionada (FTD u RETE).
 * - Reparte equitativamente automáticamente (sin input de cantidad).
 * - No asigna a un agente un conectado que ya tenga en su hoja.
 * - En hoja destino: tipi = "Nuevo".
 * - En CRM: columna W = nuevo agente, columna F se mantiene "Conectado".
 * - Registra lote, auditoría e historial de asignaciones.
 */

// ============================================================================
// Menú
// ============================================================================

/**
 * Alias de compatibilidad para tests. Delegar a revolverConectadosEntreAgentesMenu.
 */
function redistribuirConectadosMenu() {
  revolverConectadosEntreAgentesMenu();
}

/**
 * Menú: abre el diálogo HTML para seleccionar oficina y revolver conectados.
 */
function revolverConectadosEntreAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var html = HtmlService.createHtmlOutputFromFile('RedistribuirConectados')
      .setWidth(560)
      .setHeight(420);
    ui.showModalDialog(html, 'Revolver conectados entre agentes');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'revolverConectadosEntreAgentesMenu', err, {
      archivoHTML: 'RedistribuirConectados.html'
    }));
  }
}

/**
 * Obtiene los agentes activos de una oficina con su conteo de conectados.
 * Recibe 'FTD' o 'RETE' y mapea internamente a 'Oficina 1' / 'Oficina 2'.
 */
function obtenerAgentesOficinaConConectadosUI(oficinaUI) {
  var oficinaMapa = { 'FTD': 'Oficina 1', 'RETE': 'Oficina 2' };
  var oficinaInterna = oficinaMapa[oficinaUI];
  if (!oficinaInterna) return [];
  return obtenerAgentesOficinaConConectados(oficinaInterna);
}

// ============================================================================
// Helpers para exclusión de conectados ya asignados
// ============================================================================

/**
 * Devuelve un Set con los números (normalizados) presentes en la hoja del agente.
 * Lee solo la columna D (Numero) en lugar de todo el rango.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sh
 * @return {Set<string>}
 */
function obtenerNumerosHojaSet_(sh) {
  var set = new Set();
  var last = sh.getLastRow();
  if (last < 2) return set;
  var datos = sh.getRange(2, COL_CRM.NUMERO, last - 1, 1).getValues();
  for (var i = 0; i < datos.length; i++) {
    var num = normNumero(str_(datos[i][0]));
    if (num) set.add(num);
  }
  return set;
}

/**
 * Clave normalizada para comparar un agente contra el contenido de columna W.
 */
function claveAgente_(ag) {
  return normalizarClaveAgente(ag.nombre + ' - ' + ag.extension);
}

/**
 * Obtiene los agentes activos de una oficina con el conteo de conectados
 * en sus propias hojas. Se usa para mostrar información en el diálogo HTML.
 * @param {string} oficinaInterna 'Oficina 1' o 'Oficina 2'
 * @return {Array} Array de {nombre, extension, nombreExt, conectadosEnHoja}
 */
function obtenerAgentesOficinaConConectados(oficinaInterna) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var agentes = obtenerAgentesDesdeConfigAgentes_();
  var agentesActivos = agentes.filter(function(a) {
    return a.tieneHoja && obtenerOficinaPorExtension(a.extension) === oficinaInterna;
  });

  var resultado = [];
  for (var a = 0; a < agentesActivos.length; a++) {
    var ag = agentesActivos[a];
    var shAgente = ss.getSheetByName(ag.nombre + ' - ' + ag.extension);
    var conectadosEnHoja = 0;
    if (shAgente) {
      var lastAg = shAgente.getLastRow();
      if (lastAg >= 2) {
        var datos = shAgente.getRange(2, COL_CRM.TIPIFICACION, lastAg - 1, 1).getValues();
        for (var i = 0; i < datos.length; i++) {
          if (str_(datos[i][0]).toLowerCase() === 'conectado') conectadosEnHoja++;
        }
      }
    }
    resultado.push({
      nombre: ag.nombre,
      extension: ag.extension,
      nombreExt: ag.nombre + ' - ' + ag.extension,
      conectadosEnHoja: conectadosEnHoja
    });
  }
  return resultado;
}

/**
 * Ejecuta la revolución de conectados entre agentes de una oficina.
 * Todo el cuerpo está envuelto en un solo try-catch para diagnóstico preciso.
 */
function ejecutarRevolverConectadosServidor(oficina) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pasoActual = 'inicio';
  try {
    // Mapeo de nombres de oficina del UI a los usados internamente
    pasoActual = 'validar_oficina';
    var oficinaMapa = { 'FTD': 'Oficina 1', 'RETE': 'Oficina 2' };
    var oficinaInterna = oficinaMapa[oficina];
    if (!oficinaInterna) {
      return { ok: false, error: 'Oficina no válida: ' + oficina };
    }

    // Obtener agentes activos de esa oficina desde ConfigAgentes
    pasoActual = 'obtener_agentes';
    var agentes = obtenerAgentesDesdeConfigAgentes_();
    var agentesActivos = agentes.filter(function(a) {
      return a.tieneHoja && obtenerOficinaPorExtension(a.extension) === oficinaInterna;
    });
    if (agentesActivos.length === 0) {
      return { ok: false, error: 'No hay agentes activos de la oficina ' + oficina + '.' };
    }

    pasoActual = 'crm_datos';
    var shCRM = getHojaCRM_(ss);
    var numerosPerfilados = obtenerNumerosPerfilados_(ss);
    var last = shCRM.getLastRow();
    if (last < 2) {
      return { ok: false, error: 'La hoja CRM no tiene clientes.' };
    }

    // =========================================================================
    // PASO 1: Pre-cargar números ya presentes en la hoja de cada agente (para no repetir)
    // =========================================================================
    pasoActual = 'paso1_numeros_agente';
    var numerosPorAgente = {};
    for (var a = 0; a < agentesActivos.length; a++) {
      var ag = agentesActivos[a];
      var shAgente = ss.getSheetByName(ag.nombre + ' - ' + ag.extension);
      numerosPorAgente[ag.nombre + ' - ' + ag.extension] = shAgente
        ? obtenerNumerosHojaSet_(shAgente)
        : new Set();
    }

    // =========================================================================
    // PASO 2: Recopilar todos los conectados de las hojas de agente de esta oficina
    // =========================================================================
    pasoActual = 'paso2_recolectar_conectados';
    var hojasAgente = obtenerHojasAgente_(ss);
    var conectados = []; // {numero, nombre, pais, tipi, origenHoja, filaAgente}

    for (var h = 0; h < hojasAgente.length; h++) {
      var sh = hojasAgente[h].sheet;
      var nombreHoja = sh.getName();
      // Verificar que la hoja pertenezca a esta oficina
      var idx = nombreHoja.lastIndexOf(' - ');
      if (idx === -1) continue;
      var extHoja = str_(nombreHoja.substring(idx + 3));
      var oficinaHoja = obtenerOficinaPorExtension(extHoja);
      if (oficinaHoja !== oficinaInterna) continue;

      var lastAg = sh.getLastRow();
      if (lastAg < 2) continue;

      // Leer columnas B (nombre), D (numero), E (pais), F (tipi)
      var datos = sh.getRange(2, COL_CRM.NOMBRE, lastAg - 1, COL_CRM.TIPIFICACION).getValues();
      for (var i = 0; i < datos.length; i++) {
        var tipi = str_(datos[i][COL_CRM.TIPIFICACION - COL_CRM.NOMBRE]);
        var numero = normNumero(str_(datos[i][COL_CRM.NUMERO - COL_CRM.NOMBRE]));
        if (!numero || tipi.toLowerCase() !== 'conectado') continue;
        if (numerosPerfilados.hasOwnProperty(numero)) continue;

        var nombre = str_(datos[i][COL_CRM.NOMBRE - COL_CRM.NOMBRE]);
        var pais = str_(datos[i][COL_CRM.PAIS - COL_CRM.NOMBRE]);

        conectados.push({
          numero: numero,
          nombre: nombre,
          pais: pais,
          tipi: tipi,
          origenHoja: nombreHoja,
          filaAgente: 2 + i
        });
      }
    }

    var totalConectados = conectados.length;
    if (totalConectados === 0) {
      return { ok: false, error: 'No hay clientes con Tipificación "Conectado" en las hojas de agentes de la oficina ' + oficina + '.' };
    }

    // =========================================================================
    // PASO 3: Repartir equitativamente entre agentes de esta oficina
    // =========================================================================
    pasoActual = 'paso3_repartir';
    // Mezclar para reparto aleatorio y justo
    conectados.sort(function() { return 0.5 - Math.random(); });

    var numAgentes = agentesActivos.length;
    var basePorAgente = Math.floor(totalConectados / numAgentes);
    var sobrante = totalConectados % numAgentes;

    var asignaciones = [];
    var idxConectado = 0;
    var totalAsignados = 0;
    var totalNoAsignados = 0;

    for (var a = 0; a < agentesActivos.length; a++) {
      var ag = agentesActivos[a];
      var cupo = basePorAgente + (a < sobrante ? 1 : 0);
      var numsHoja = numerosPorAgente[ag.nombre + ' - ' + ag.extension] || new Set();
      var clientesAgente = [];

      while (idxConectado < conectados.length && clientesAgente.length < cupo) {
        var c = conectados[idxConectado];
        idxConectado++;

        // No asignar a un agente si ese cliente ya estuvo en su hoja
        // (simplemente se salta y queda en el pool de sobrantes para la segunda pasada)
        if (numsHoja.has(c.numero)) {
          continue;
        }

        clientesAgente.push(c);
        totalAsignados++;
        // Actualizar set para no repetir dentro de esta misma ejecución
        numerosPorAgente[ag.nombre + ' - ' + ag.extension].add(c.numero);
      }

      asignaciones.push({ agente: ag, clientes: clientesAgente });
    }

    // Segunda pasada: asignar sobrantes a cualquier agente que no los tenga
    var sobrantes = conectados.slice(idxConectado);
    if (sobrantes.length > 0) {
      for (var s = 0; s < sobrantes.length; s++) {
        var c = sobrantes[s];
        var asignado = false;
        for (var a = 0; a < agentesActivos.length; a++) {
          var ag = agentesActivos[a];
          var numsHoja = numerosPorAgente[ag.nombre + ' - ' + ag.extension] || new Set();
          if (!numsHoja.has(c.numero)) {
            for (var asg = 0; asg < asignaciones.length; asg++) {
              if (asignaciones[asg].agente.nombre === ag.nombre && asignaciones[asg].agente.extension === ag.extension) {
                asignaciones[asg].clientes.push(c);
                numerosPorAgente[ag.nombre + ' - ' + ag.extension].add(c.numero);
                totalAsignados++;
                asignado = true;
                break;
              }
            }
            if (asignado) break;
          }
        }
        if (!asignado) {
          totalNoAsignados++;
        }
      }
    }

    // =========================================================================
    // PASO 4: Escribir en hojas de agentes y actualizar CRM
    // =========================================================================
    pasoActual = 'paso4_escritura';
    var loteId = generarLoteID();
    var BATCH_SIZE = 2000;
    var filasAsignaciones = [];
    var nuevosValoresW = []; // solo columna W se actualiza en CRM (columna F se mantiene "Conectado")
    var filasPorHojaOrigen = {}; // nombreHoja -> [filas a borrar]

    // Leer columna W actual del CRM para preservar valores no cambiados
    pasoActual = 'paso4_datosW';
    var datosW = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, last - 1, 1).getValues();

    for (var ii = 0; ii < datosW.length; ii++) {
      nuevosValoresW.push([str_(datosW[ii][0])]);
    }

    // Mapa numero -> fila en CRM para actualización rápida
    pasoActual = 'paso4_datosBase';
    var colStart = COL_CRM.NOMBRE;
    var colEnd = COL_CRM.TIPIFICACION;
    var numCols = colEnd - colStart + 1;
    var datosBase = shCRM.getRange(2, colStart, last - 1, numCols).getValues();
    var mapaNumeroFilaCRM = {};
    for (var ii = 0; ii < datosBase.length; ii++) {
      var num = normNumero(str_(datosBase[ii][COL_CRM.NUMERO - colStart]));
      if (num) mapaNumeroFilaCRM[num] = 2 + ii;
    }

    for (var a = 0; a < asignaciones.length; a++) {
      var ag = asignaciones[a].agente;
      pasoActual = 'paso4_agente_' + a;
      var shAgente = asegurarHojaAgente_(ss, ag.nombre, ag.extension);
      var filasAgente = [];
      var nombreAgenteTitulo = toTitleCase(ag.nombre);

      for (var c = 0; c < asignaciones[a].clientes.length; c++) {
        var cl = asignaciones[a].clientes[c];

        // Escribir fila en hoja del agente: tipi = "Nuevo"
        filasAgente.push([
          '', cl.nombre || '', '', cl.numero || '', cl.pais || '', 'Nuevo',
          '', '', '', '', '', '', '', '', '', '', '', '', '', '', '',
          ''
        ]);

        // Actualizar CRM: columna W = nuevo agente, columna F se mantiene "Conectado"
        var filaCRM = mapaNumeroFilaCRM[cl.numero];
        if (filaCRM) {
          var filaIdx = filaCRM - 2;
          nuevosValoresW[filaIdx][0] = nombreAgenteTitulo;
        }

        // Historial de asignaciones
        filasAsignaciones.push([
          cl.numero, ag.nombre, oficina, '',
          cl.tipi, 'Revolver conectados', ''
        ]);

        // Rastrear fila de origen para eliminarla después
        if (cl.origenHoja) {
          if (!filasPorHojaOrigen[cl.origenHoja]) {
            filasPorHojaOrigen[cl.origenHoja] = [];
          }
          filasPorHojaOrigen[cl.origenHoja].push(cl.filaAgente);
        }
      }

      if (filasAgente.length > 0) {
        var lastAg = shAgente.getLastRow();
        for (var b = 0; b < filasAgente.length; b += BATCH_SIZE) {
          var loteAg = filasAgente.slice(b, b + BATCH_SIZE);
          try {
            if (loteAg.length > 0 && loteAg[0] && loteAg[0].length > 0) {
              shAgente.getRange(lastAg + 1 + b, 1, loteAg.length, loteAg[0].length).setValues(loteAg);
            }
          } catch (eWrite) {
            throw new Error('Paso: ' + pasoActual + ' - Error escribiendo hoja agente ' + ag.nombre + ' lote ' + b + ': ' + eWrite.message);
          }
        }
        SpreadsheetApp.flush();
      }
    }

    // Escribir solo columna W del CRM
    pasoActual = 'paso4_escritura_CRM_W';
    try {
      if (nuevosValoresW.length === last - 1 && nuevosValoresW.length > 0) {
        shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, last - 1, 1).setValues(nuevosValoresW);
      } else {
        throw new Error('Dimensiones no coinciden: nuevosValoresW.length=' + nuevosValoresW.length + ', last-1=' + (last - 1));
      }
    } catch (eWrite) {
      throw new Error('Paso: ' + pasoActual + ' - Error escribiendo columna W del CRM: ' + eWrite.message);
    }

    // Historial de asignaciones
    pasoActual = 'paso4_historial';
    if (filasAsignaciones.length > 0) {
      var shAsig = getHojaAsignaciones_(ss);
      var lastAsig = shAsig.getLastRow();
      var filaInicio = lastAsig + 1;
      var fechaNow = fechaISO();
      for (var k = 0; k < filasAsignaciones.length; k++) {
        filasAsignaciones[k][3] = fechaNow;
      }
      for (var b = 0; b < filasAsignaciones.length; b += BATCH_SIZE) {
        var loteAsig = filasAsignaciones.slice(b, b + BATCH_SIZE);
        try {
          if (loteAsig.length > 0 && loteAsig[0] && loteAsig[0].length > 0) {
            shAsig.getRange(filaInicio + b, 1, loteAsig.length, loteAsig[0].length).setValues(loteAsig);
          }
        } catch (eWrite) {
          throw new Error('Paso: ' + pasoActual + ' - Error escribiendo historial de asignaciones lote ' + b + ': ' + eWrite.message);
        }
      }
      SpreadsheetApp.flush();
    }

    // Eliminar filas movidas de las hojas de origen (reconstrucción en memoria,
    // una sola escritura por hoja en lugar de N deleteRows individuales)
    pasoActual = 'paso4_eliminar_origen';
    var hojasParaLimpiar = Object.keys(filasPorHojaOrigen);
    for (var h = 0; h < hojasParaLimpiar.length; h++) {
      var nombreHojaOrigen = hojasParaLimpiar[h];
      var filasAMover = filasPorHojaOrigen[nombreHojaOrigen];
      var shOrigen = ss.getSheetByName(nombreHojaOrigen);
      if (!shOrigen) continue;

      var lastAg = shOrigen.getLastRow();
      if (lastAg < 2) continue;

      var numCols = shOrigen.getLastColumn();
      var datos = shOrigen.getRange(2, 1, lastAg - 1, numCols).getValues();

      var setFilasAMover = {};
      for (var fm = 0; fm < filasAMover.length; fm++) {
        setFilasAMover[filasAMover[fm]] = true;
      }

      var filasMantener = [];
      for (var i = 0; i < datos.length; i++) {
        var filaReal = 2 + i;
        if (!setFilasAMover[filaReal]) {
          filasMantener.push(datos[i]);
        }
      }

      // Escribir filas válidas desde la fila 2
      shOrigen.getRange(2, 1, shOrigen.getLastRow() - 1, numCols).clearContent();
      if (filasMantener.length > 0) {
        shOrigen.getRange(2, 1, filasMantener.length, filasMantener[0].length).setValues(filasMantener);
      }

      // Limpiar filas sobrantes si la hoja se quedó más corta
      var filasTotalesNuevas = filasMantener.length;
      if (filasTotalesNuevas < lastAg - 1) {
        var filasVacias = lastAg - 1 - filasTotalesNuevas;
        shOrigen.getRange(filasTotalesNuevas + 2, 1, filasVacias, numCols).clearContent();
      }
      SpreadsheetApp.flush();
    }

    // Actualizar conteos
    pasoActual = 'paso4_conteos';
    try { actualizarConteosAgentes(ss); } catch (e) {}
    try { actualizarTotalConectadosCRM(ss); } catch (e) {}

    pasoActual = 'paso4_lote_auditoria';
    try {
      registrarLote_(ss, loteId, 'Revolver conectados (' + oficina + ')', totalConectados, totalAsignados, totalNoAsignados, 'Revolver');
    } catch (eLote) {
      throw new Error('Paso: ' + pasoActual + ' - Error registrando lote: ' + eLote.message);
    }
    try {
      registrarAuditoria_(ss, 'REVOLVER_CONECTADOS', loteId, 'asistente', '',
        'Revolvidos ' + totalAsignados + ' cliente(s) conectado(s) entre ' + agentesActivos.length + ' agente(s) de oficina ' + oficina + '. No asignados: ' + totalNoAsignados + '.');
    } catch (eAud) {
      throw new Error('Paso: ' + pasoActual + ' - Error registrando auditoría: ' + eAud.message);
    }

    var mensaje = 'Se encontraron ' + totalConectados + ' cliente(s) con Tipificación "Conectado" en las hojas de la oficina ' + oficina + '.\n';
    mensaje += 'Se movieron ' + totalAsignados + ' entre ' + agentesActivos.length + ' agente(s).';
    if (totalNoAsignados > 0) {
      mensaje += '\nNo asignados (todos los agentes ya los tenían): ' + totalNoAsignados;
    }
    if (totalAsignados === 0) {
      mensaje += '\n\nNota: Ningún conectado se movió. Puede ser que ya estén en todas las hojas de agentes o no haya conectados en esta oficina.';
    }

    return {
      ok: true,
      mensaje: mensaje
    };
  } catch (err) {
    var msg = 'Error en paso "' + pasoActual + '": ' + String(err);
    try { registrarAuditoria_(ss, 'ERROR_REVOLVER_CONECTADOS', '', 'sistema', '', msg); } catch (e2) {}
    return { ok: false, error: msg };
  }
}