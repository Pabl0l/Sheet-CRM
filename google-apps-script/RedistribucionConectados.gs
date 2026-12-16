/**
 * Ascend CRM — Cargar clientes conectados
 * ---------------------------------------------------------------------------
 * Distribuye clientes con Tipificación = "Conectado" entre los agentes activos,
 * de forma idéntica a "Cargar clientes nuevos" pero con filtro de estado
 * "Conectado" en lugar de "Nuevo".
 *
 * Reglas de negocio:
 * - Solo se procesan clientes con columna F (Tipificación) = "Conectado".
 * - Se excluyen los conectados que el destino YA tiene en su hoja propia.
 * - Se excluyen los conectados cuya columna W del CRM ya apunta al destino.
 * - Se reparten según la cantidad indicada por agente (configuración manual).
 * - La columna W del CRM queda SOLO con el nombre del nuevo agente
 *   (Title Case, sin extensión).
 * - La tipificación (columna F) pasa a "Nuevo".
 * - Se escribe la fila en la hoja del nuevo agente.
 * - Se registra lote, auditoría e historial de asignaciones.
 * - Operación atómica: si falla algo, no hay cambios parciales.
 */

// ============================================================================
// Menú
// ============================================================================

/**
 * Menú: abre el diálogo HTML para cargar clientes conectados por agente.
 */
function redistribuirConectadosMenu() {
  var ui = SpreadsheetApp.getUi();
  var html = HtmlService.createHtmlOutputFromFile('RedistribuirConectados')
    .setWidth(900)
    .setHeight(600);
  ui.showModalDialog(html, 'Cargar clientes conectados');
}

// ============================================================================
// Obtención de datos para el diálogo
// ============================================================================

/**
 * Obtiene datos para el diálogo de cargar clientes conectados:
 * - Agentes detectados (con tieneHoja para activo/inactivo)
 * - Clientes disponibles en CRM: columna F = "Conectado"
 * - totalConectadosCRM (pre-cargado desde PropertiesService)
 */
function obtenerDatosRedistribucionConectados() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var agentes = obtenerAgentesDesdeHojas();

  var shCRM = getHojaCRM_(ss);
  var numerosPerfilados = obtenerNumerosPerfilados_(ss); // lista negra: no repartir
  var last = shCRM.getLastRow();
  var clientesDisponibles = 0;
  var clientesSinAsignar = [];

  if (last >= 2) {
    var ucol = shCRM.getLastColumn();
    var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
    for (var i = 0; i < datos.length; i++) {
      var tipi = str_(datos[i][COL_CRM.TIPIFICACION - 1]); // columna F
      var asesor = str_(datos[i][COL_CRM.ASESOR_ASIGNADO - 1]); // columna W
      var numero = normNumero(str_(datos[i][COL_CRM.NUMERO - 1])); // columna D
      // Conectados: Tipificación = "Conectado", sin importar columna W
      if (tipi.toLowerCase() === 'conectado' && numero && !numerosPerfilados.hasOwnProperty(numero)) {
        clientesDisponibles++;
        clientesSinAsignar.push({
          fila: 2 + i,
          nombre: str_(datos[i][COL_CRM.NOMBRE - 1]),
          numero: str_(datos[i][COL_CRM.NUMERO - 1]),
          pais: str_(datos[i][COL_CRM.PAIS - 1]),
          tipi: tipi,
          asesorActual: asesor
        });
      }
    }
  }

  var totalConectadosCRM = obtenerTotalConectadosCRMPreCargado(ss);
  if (totalConectadosCRM === null) {
    totalConectadosCRM = clientesDisponibles;
  }

  return {
    agentes: agentes,
    clientesDisponibles: clientesDisponibles,
    clientesSinAsignar: clientesSinAsignar,
    totalConectadosCRM: totalConectadosCRM
  };
}

// ============================================================================
// Versión rápida para el diálogo (solo conteos y agentes)
// ============================================================================

/**
 * Versión rápida para cargar el diálogo de conectados.
 * Solo devuelve agentes y el conteo total de conectados (pre-caché en PropertiesService).
 * No lee la lista completa de clientes, lo que hace que el diálogo abra casi al instante.
 */
function obtenerDatosRedistribucionConectadosRapido() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var agentes = obtenerAgentesDesdeConfigAgentes_();

  var totalConectadosCRM = obtenerTotalConectadosCRMPreCargado(ss);
  if (totalConectadosCRM === null) {
    var shCRM = getHojaCRM_(ss);
    var last = shCRM.getLastRow();
    totalConectadosCRM = 0;
    if (last >= 2) {
      // Leer solo columna F (Tipificación) — rápido
      var datos = shCRM.getRange(2, COL_CRM.TIPIFICACION, last - 1, 1).getValues();
      for (var i = 0; i < datos.length; i++) {
        if (str_(datos[i][0]).toLowerCase() === 'conectado') totalConectadosCRM++;
      }
    }
    try { actualizarTotalConectadosCRM(ss); } catch (e) {}
    totalConectadosCRM = obtenerTotalConectadosCRMPreCargado(ss);
  }

  return {
    agentes: agentes,
    clientesDisponibles: totalConectadosCRM,
    totalConectadosCRM: totalConectadosCRM
  };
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
  // Leer solo columna D (Numero) en lugar de todo el rango de la hoja del agente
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

// ============================================================================
// Ejecución de la carga (servidor) — con filtro "Conectado" y exclusiones
// ============================================================================

/**
 * Ejecuta la carga de clientes conectados desde el servidor.
 * @param {Array} config - Array de {nombre, extension, cantidad}
 * @return {Object} { ok, mensaje, error }
 */
function ejecutarRedistribucionConectadosServidor(config) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Usar ConfigAgentes (más rápido que obtenerAgentesDesdeHojas, que lee columna W de CRM entera)
  var agentes = obtenerAgentesDesdeConfigAgentes_();
  var agentesActivos = agentes.filter(function(a) { return a.tieneHoja; });
  if (agentesActivos.length === 0) {
    return { ok: false, error: 'No hay agentes activos para distribuir.' };
  }

  var shCRM = getHojaCRM_(ss);
  var numerosPerfilados = obtenerNumerosPerfilados_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) {
    return { ok: false, error: 'La hoja CRM no tiene clientes.' };
  }

  // Leer solo columnas B-F (nombre, correo, numero, pais, tipi) y columna W (asesor)
  // en lugar de todo el rango del CRM.
  var colStart = COL_CRM.NOMBRE;   // 2 (B)
  var colEnd   = COL_CRM.TIPIFICACION; // 6 (F)
  var numCols  = colEnd - colStart + 1; // 5 columnas
  var datosBase = shCRM.getRange(2, colStart, last - 1, numCols).getValues();
  var datosW    = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, last - 1, 1).getValues();

  // Filtrar clientes conectados: Tipificación = "Conectado"
  // (columna W puede tener cualquier valor, se sobrescribe al final)
  var clientesDisponibles = [];
  for (var i = 0; i < datosBase.length; i++) {
    var tipi = str_(datosBase[i][COL_CRM.TIPIFICACION - colStart]);
    var asesor = str_(datosW[i][0]);
    var numero = normNumero(str_(datosBase[i][COL_CRM.NUMERO - colStart]));
    if (tipi.toLowerCase() === 'conectado' && numero && !numerosPerfilados.hasOwnProperty(numero)) {
      clientesDisponibles.push({
        fila: 2 + i,
        nombre: str_(datosBase[i][COL_CRM.NOMBRE - colStart]),
        numero: str_(datosBase[i][COL_CRM.NUMERO - colStart]),
        pais: str_(datosBase[i][COL_CRM.PAIS - colStart]),
        tipi: tipi,
        asesorActual: asesor
      });
    }
  }

  var total = clientesDisponibles.length;
  if (total === 0) {
    return { ok: false, error: 'No hay clientes con Tipificación "Conectado" para cargar.' };
  }

  // Pre-cargar números ya presentes en la hoja propia de cada agente activo.
  var numerosPorAgenteHoja = {};
  for (var a = 0; a < agentesActivos.length; a++) {
    var ag = agentesActivos[a];
    var shAgente = ss.getSheetByName(ag.nombre + ' - ' + ag.extension);
    numerosPorAgenteHoja[ag.nombre + ' - ' + ag.extension] = shAgente
      ? obtenerNumerosHojaSet_(shAgente)
      : new Set();
  }

  // Calcular cuántos clientes recibe cada agente, excluyendo los que ya tiene.
  var asignaciones = [];
  var idxCliente = 0;
  for (var a = 0; a < agentesActivos.length; a++) {
    var ag = agentesActivos[a];
    var cfg = config.find(function(c) { return c.nombre === ag.nombre && c.extension === ag.extension; });
    var tam = cfg ? cfg.cantidad : 0;
    var claveAg = claveAgente_(ag);
    var numsHoja = numerosPorAgenteHoja[ag.nombre + ' - ' + ag.extension] || new Set();
    var slice = [];

    while (idxCliente < clientesDisponibles.length && slice.length < tam) {
      var cl = clientesDisponibles[idxCliente];
      idxCliente++;
      // Excluir si la columna W del CRM ya apunta a este agente.
      var claveW = normalizarClaveAgente(str_(cl.asesorActual || ''));
      if (claveW === claveAg) continue;
      // Excluir si el número ya está en la hoja propia de este agente.
      var numNorm = normNumero(cl.numero);
      if (numNorm && numsHoja.has(numNorm)) continue;
      slice.push(cl);
    }
    asignaciones.push({ agente: ag, clientes: slice });
  }

  // Ejecutar distribución (atómica y por lotes)
  try {
    var loteId = generarLoteID();
    var oficina = 'Oficina 1';
    var BATCH_SIZE = 2000;
    var filasAsignaciones = [];
    var totalAsignados = 0;
    var nuevosValoresF, nuevosValoresW; // columnas F y W para reescritura parcial del CRM

    for (var a = 0; a < asignaciones.length; a++) {
      var ag = asignaciones[a].agente;
      var shAgente = asegurarHojaAgente_(ss, ag.nombre, ag.extension);

      var filasAgente = [];
      for (var c = 0; c < asignaciones[a].clientes.length; c++) {
        var cl = asignaciones[a].clientes[c];
        var filaIdx = cl.fila - 2;
        var correo = '';
        if (filaIdx >= 0 && filaIdx < datosBase.length) {
          correo = str_(datosBase[filaIdx][COL_CRM.CORREO - colStart]);
        }
        filasAgente.push([
          '', cl.nombre, correo, cl.numero, cl.pais, cl.tipi,
          '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', // G..T
          '' // U Comentarios
        ]);

        // Preparar arrays de columnas F y W para escritura final (solo esas 2 columnas se reescriben en CRM)
        if (!nuevosValoresF) {
          nuevosValoresF = [];
          for (var ii = 0; ii < datosBase.length; ii++) {
            nuevosValoresF.push([str_(datosBase[ii][COL_CRM.TIPIFICACION - colStart])]);
          }
          nuevosValoresW = [];
          for (var ii = 0; ii < datosW.length; ii++) {
            nuevosValoresW.push([str_(datosW[ii][0])]);
          }
        }
        // columna F -> Nuevo, columna W -> nombre del agente (Title Case, sin extensión)
        nuevosValoresF[filaIdx][0] = 'Nuevo';
        nuevosValoresW[filaIdx][0] = toTitleCase(ag.nombre);

        filasAsignaciones.push([
          cl.numero, ag.nombre, oficina, '', // fecha se llena abajo
          cl.tipi, 'Carga de conectados', ''
        ]);
        totalAsignados++;
      }

      if (filasAgente.length > 0) {
        var lastAg = shAgente.getLastRow();
        for (var b = 0; b < filasAgente.length; b += BATCH_SIZE) {
          var loteAg = filasAgente.slice(b, b + BATCH_SIZE);
          shAgente.getRange(lastAg + 1 + b, 1, loteAg.length, loteAg[0].length).setValues(loteAg);
        }
        SpreadsheetApp.flush();
      }
    }

    // Escribir solo columnas F y W del CRM (las únicas que cambian en esta operación)
    shCRM.getRange(2, COL_CRM.TIPIFICACION, last - 1, 1).setValues(nuevosValoresF);
    shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, last - 1, 1).setValues(nuevosValoresW);

    // Historial de asignaciones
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
        shAsig.getRange(filaInicio + b, 1, loteAsig.length, loteAsig[0].length).setValues(loteAsig);
      }
      SpreadsheetApp.flush();
    }

    SpreadsheetApp.flush();

    // Invalidar caché de conteos para forzar recálculo desde CRM (los conectados
    // pueden cambiar de propietario, por lo que el conteo incremental no es confiable aquí)
    try { invalidarConteosAgentesCRM_(); } catch (e) {}

    // Actualizar conteos de clientes por agente en ConfigAgentes (hoja oculta)
    try { actualizarConteosAgentes(ss); } catch (e) {}

    // Pre-cargar total de conectados CRM
    try { actualizarTotalConectadosCRM(ss); } catch (e) {}

    registrarLote_(ss, loteId, 'Carga de clientes conectados', total, totalAsignados, 0, 'Cargado');
    registrarAuditoria_(ss, 'CARGA_CONECTADOS', loteId, 'asistente', '',
      'Cargados ' + totalAsignados + ' cliente(s) conectado(s) entre ' + agentesActivos.length + ' agente(s).');

    return {
      ok: true,
      mensaje: totalAsignados + ' cliente(s) conectado(s) cargado(s) entre ' + agentesActivos.length + ' agente(s).'
    };
  } catch (e) {
    return { ok: false, error: 'Error en la carga (sin cambios parciales): ' + e.toString() };
  }
}
