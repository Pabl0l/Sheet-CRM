/**
 * Ascend CRM — Panel de control y configuración de agentes
 * ---------------------------------------------------------------------------
 * Panel de control (métricas por estado y agente), configurar agentes,
 * obtener agentes desde hojas y ConfigAgentes, contar clientes por agente,
 * actualizar conteos de agentes, renombrar/crear/eliminar agentes,
 * guardar/obtener configuración de agente en PropertiesService.
 */

// =========================================================================
// 5. PANEL DE CONTROL
// =========================================================================

function panelControlMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) {
    ui.alert('La hoja CRM no tiene datos.');
    return;
  }

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();

  var conteoEstado = {};
  var conteoAgentePorNb = {};
  var total = 0;
  var sinAsignar = 0;

  for (var i = 0; i < datos.length; i++) {
    var tipi = str_(datos[i][5]);
    var asesor = str_(datos[i][22]);
    total++;
    conteoEstado[tipi] = (conteoEstado[tipi] || 0) + 1;
    if (!asesor) {
      sinAsignar++;
    } else {
      var nb = parseNombreExtension(normalizarClaveAgente(asesor)).nombre;
      conteoAgentePorNb[nb] = (conteoAgentePorNb[nb] || 0) + 1;
    }
  }

  var msg = '=== PANEL DE CONTROL ASCEND CRM ===\n\n';
  msg += 'Total clientes en CRM: ' + total + '\n';
  msg += 'Sin asignar: ' + sinAsignar + '\n\n';

  msg += '--- Por Estado ---\n';
  ESTADOS_VALIDOS.forEach(function (e) {
    var c = conteoEstado[e] || 0;
    msg += e + ': ' + c + '\n';
  });

  msg += '\n--- Por Agente (asignados) ---\n';
  var agentes = obtenerAgentesDesdeHojas();
  for (var a = 0; a < agentes.length; a++) {
    var nb = parseNombreExtension(normalizarClaveAgente(agentes[a].nombreExt)).nombre;
    var c = conteoAgentePorNb[nb] || 0;
    var estadoTexto = agentes[a].tieneHoja ? 'Activo' : 'Inactivo';
    msg += agentes[a].nombre + ' - ' + agentes[a].extension + ' [' + estadoTexto + ']: ' + c + '\n';
  }

  // Alertas visuales (texto)
  var alertas = [];
  if (sinAsignar > 0) alertas.push('⚠ ' + sinAsignar + ' cliente(s) sin asignar.');
  for (var a = 0; a < agentes.length; a++) {
    var nb = parseNombreExtension(normalizarClaveAgente(agentes[a].nombreExt)).nombre;
    var c = conteoAgentePorNb[nb] || 0;
    if (agentes[a].tieneHoja && c > agentes[a].capacidad) {
      alertas.push('⚠ ' + agentes[a].nombre + ' excede capacidad (' + c + ' > ' + agentes[a].capacidad + ')');
    }
  }
  if (alertas.length > 0) {
    msg += '\n--- ALERTAS ---\n' + alertas.join('\n');
  } else {
    msg += '\n✓ Sin alertas.';
  }

  ui.alert(msg);
}

// =========================================================================
// 6. CONFIGURAR AGENTES
// =========================================================================

function configurarAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var html = HtmlService.createHtmlOutputFromFile('DistribuirAgentes')
    .setWidth(750)
    .setHeight(520);
  ui.showModalDialog(html, 'Configurar Agentes');
}

/**
 * Obtiene la lista de agentes detectados en las hojas del spreadsheet.
 * Detecta hojas con formato "Nombre - Extensión" que no sean hojas del sistema.
 *
 * @return {Array} Array de {nombre, extension, nombreHoja, clientesCRM, capacidad, activo}
 */
function obtenerAgentesDesdeHojas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  var hojasSistema = [HOJA_CRM, HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES];

  // 1. Detectar agentes desde hojas existentes (formato "Nombre - Extensión")
  var mapaHojas = {};
  for (var i = 0; i < sheets.length; i++) {
    var nombreHoja = sheets[i].getName();
    if (hojasSistema.indexOf(nombreHoja) !== -1) continue;

    var claveNorm = normalizarClaveAgente(nombreHoja);
    var parsed = parseNombreExtension(claveNorm);
    if (!parsed.nombre || !parsed.extension) continue;

    var idx = nombreHoja.lastIndexOf(' - ');
    var nombreOriginal = idx !== -1 ? str_(nombreHoja.substring(0, idx)) : parsed.nombre;
    var extOriginal = idx !== -1 ? str_(nombreHoja.substring(idx + 3)) : parsed.extension;
    var nombreExtOriginal = nombreOriginal + ' - ' + extOriginal;

    mapaHojas[claveNorm] = {
      nombre: nombreOriginal,
      extension: extOriginal,
      nombreExtOriginal: nombreExtOriginal,
      tieneHoja: true
    };
  }

  // 2. Leer conteos desde columna W de CRM (una sola columna, rápido)
  //    Contamos tanto por extensión como por nombre base, ya que en W puede
  //    venir "Jhon Miller - 103" o solo "Jhon Miller".
  var conteosPorExt = {};
  var conteosPorNombreBase = {};
  var shCRM = getHojaCRM_(ss);
  var lastCRM = shCRM.getLastRow();
  var colW = [];
  if (lastCRM >= 2) {
    colW = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, lastCRM - 1, 1).getValues();
    for (var i = 0; i < colW.length; i++) {
      var asesor = str_(colW[i][0]);
      if (!asesor) continue;
      var claveNorm = normalizarClaveAgente(asesor);
      var parsed = parseNombreExtension(claveNorm);
      var ext = str_(parsed.extension);
      var nombreBase = str_(parsed.nombre).toUpperCase();
      if (ext) {
        conteosPorExt[ext] = (conteosPorExt[ext] || 0) + 1;
      }
      if (nombreBase) {
        conteosPorNombreBase[nombreBase] = (conteosPorNombreBase[nombreBase] || 0) + 1;
      }
    }
  }

  // 3. Guardar conteos en ConfigAgentes (hoja oculta) para referencia futura
  try {
    var shConfig = getHojaConfigAgentes_(ss);
    var lastCfg = shConfig.getLastRow();
    if (lastCfg >= 2) {
      var datosCfg = shConfig.getRange(2, 1, lastCfg - 1, 6).getValues();
      var updates = [];
      for (var i = 0; i < datosCfg.length; i++) {
        var ext = str_(datosCfg[i][1]); // columna B = Extensión
        // Primero buscar por extensión directa
        var conteo = conteosPorExt[ext];
        // Si no hay, buscar por nombre base del agente en ConfigAgentes
        if (conteo === undefined || conteo === null) {
          var nombreCfg = str_(datosCfg[i][0]).toUpperCase();
          conteo = conteosPorNombreBase[nombreCfg] || 0;
        } else {
          conteo = conteo || 0;
        }
        // Columna F (índice 5) = Clientes CRM
        if (str_(datosCfg[i][5]) !== String(conteo)) {
          updates.push({ fila: 2 + i, valor: conteo });
        }
      }
      for (var u = 0; u < updates.length; u++) {
        shConfig.getRange(updates[u].fila, 6).setValue(updates[u].valor);
      }
      if (updates.length > 0) SpreadsheetApp.flush();
    }
  } catch (e) {}

  // 4. Detectar agentes que están en columna W de CRM pero no tienen hoja propia
  var nombresEnCRM = {};
  if (lastCRM >= 2) {
    for (var i = 0; i < colW.length; i++) {
      var asesor = str_(colW[i][0]);
      if (asesor) {
        var claveNorm = normalizarClaveAgente(asesor);
        if (!nombresEnCRM[claveNorm]) {
          nombresEnCRM[claveNorm] = asesor;
        }
      }
    }
  }

  // Índice de nombres de hoja por nombre base (sin extensión, normalizado)
  var nombresBaseHojas = {};
  for (var claveNorm in mapaHojas) {
    var parsed = parseNombreExtension(claveNorm);
    if (parsed.nombre) {
      nombresBaseHojas[str_(parsed.nombre).toUpperCase()] = true;
    }
  }

  // Agregar agentes que están en CRM pero no tienen hoja propia
  for (var claveNorm in nombresEnCRM) {
    var valorCRM = nombresEnCRM[claveNorm];
    var parsedCRM = parseNombreExtension(claveNorm);
    var nombreBaseCRM = str_(parsedCRM.nombre).toUpperCase();

    if (nombresBaseHojas[nombreBaseCRM]) {
      continue;
    }

    var idx = valorCRM.lastIndexOf(' - ');
    var nombreOriginal = idx !== -1 ? str_(valorCRM.substring(0, idx)) : valorCRM;
    var extOriginal = idx !== -1 ? str_(valorCRM.substring(idx + 3)) : '';

    mapaHojas[claveNorm] = {
      nombre: nombreOriginal,
      extension: extOriginal,
      nombreExtOriginal: valorCRM,
      tieneHoja: false
    };
  }

  // 5. Construir lista final
  var agentes = [];
  for (var claveNorm in mapaHojas) {
    var a = mapaHojas[claveNorm];
    var config = obtenerConfigAgente_(a.extension);
    var capacidad = config && config.capacidad !== undefined ? config.capacidad : 50;
    var activo = a.tieneHoja === true;

    // Buscar conteo: primero por extensión directa, luego por nombre base
    var clientesContados = conteosPorExt[a.extension];
    if (clientesContados === undefined || clientesContados === null) {
      var nombreBaseAgente = str_(a.nombre).toUpperCase();
      clientesContados = conteosPorNombreBase[nombreBaseAgente] || 0;
    } else {
      clientesContados = clientesContados || 0;
    }

    agentes.push({
      nombre: toTitleCase(a.nombre),
      extension: a.extension,
      nombreExt: a.nombreExtOriginal,
      clientesCRM: clientesContados,
      tieneHoja: a.tieneHoja,
      capacidad: parseInt(capacidad, 10) || 50,
      activo: activo === true || activo === 'true' || activo === '1'
    });
  }

  return agentes;
}

/**
 * Versión rápida: obtiene agentes directamente de ConfigAgentes (hoja oculta).
 * No recorre hojas ni lee columna W del CRM. Ideal para cargar la UI rápido.
 * @return {Array} Array de {nombre, extension, nombreExt, clientesCRM, tieneHoja, activo, capacidad}
 */
function obtenerAgentesDesdeConfigAgentes_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shConfig = getHojaConfigAgentes_(ss);
  var last = shConfig.getLastRow();
  if (last < 2) return [];

  // Índice de extensiones que tienen hoja propia en el spreadsheet (fuente de verdad para activo/inactivo)
  var hojasConExtension = {};
  var hojasSistema = [HOJA_CRM, HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES];
  var sheets = ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var nombreHoja = sheets[s].getName();
    if (hojasSistema.indexOf(nombreHoja) !== -1) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      if (ext) hojasConExtension[ext] = true;
    }
  }

  var datos = shConfig.getRange(2, 1, last - 1, 7).getValues();
  var agentes = [];

  for (var i = 0; i < datos.length; i++) {
    var nombre = str_(datos[i][0]);   // columna A = Nombre
    var extension = str_(datos[i][1]); // columna B = Extensión
    var activoStr = str_(datos[i][4]); // columna E = Activo ('Sí'/'No')
    var clientesCRM = parseInt(str_(datos[i][5]), 10) || 0; // columna F = Clientes CRM

    if (!nombre && !extension) continue;
    if (nombre === 'TOTAL DISPONIBLE') continue;

    // tieneHoja se determina por existencia real de la hoja "Nombre - Extensión",
    // no por la columna E de ConfigAgentes (que puede estar desactualizada).
    var tieneHoja = hojasConExtension[extension] === true;

    agentes.push({
      nombre: toTitleCase(nombre),
      extension: extension,
      nombreExt: nombre + ' - ' + extension,
      clientesCRM: clientesCRM,
      tieneHoja: tieneHoja,
      activo: tieneHoja,
      capacidad: 50
    });
  }

  return agentes;
}

function obtenerAgentesDesdeConfigAgentes() {
  return obtenerAgentesDesdeConfigAgentes_();
}

/**
 * Cuenta cuántos clientes en CRM tienen asignado este agente en columna W.
 */
function contarClientesCRMporAgente(nombreExtension) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return contarClientesCRMporAgente_(ss, nombreExtension);
}

function contarClientesCRMporAgente_(ss, nombreExtension) {
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return 0;

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
  var conteo = 0;

  for (var i = 0; i < datos.length; i++) {
    var asesor = str_(datos[i][COL_CRM.ASESOR_ASIGNADO - 1]);
    if (normalizarClaveAgente(asesor) === normalizarClaveAgente(nombreExtension)) conteo++;
  }
  return conteo;
}

/**
 * Actualiza ConfigAgentes sincronizándola con la columna W del CRM.
 * - Si ConfigAgentes está vacía, la pueble UNA VEZ usando obtenerAgentesDesdeHojas()
 *   (detecta agentes tanto de hojas "Nombre - Extensión" como de columna W del CRM).
 * - Si ConfigAgentes ya tiene datos, actualiza columna G (Clientes CRM) y F (Activo).
 * Se llama después de importar, distribuir, en onOpen y al abrir Distribuir a agentes.
 */
function actualizarConteosAgentes(ss) {
  var shConfig = getHojaConfigAgentes_(ss);
  var lastCfg = shConfig.getLastRow();

  // Asegurar encabezados si la hoja está completamente vacía
  if (lastCfg < 1 || shConfig.getRange(1, 1, 1, 7).getValues()[0].every(function(h) { return str_(h) === ''; })) {
    shConfig.getRange(1, 1, 1, 7).setValues([[
      'Nombre', 'Extensión', 'Oficina', 'Hoja Destino', 'Capacidad Máx', 'Activo', 'Clientes CRM'
    ]]);
    lastCfg = 1;
  }

  // CASO VACÍO: poblar ConfigAgentes una vez usando obtenerAgentesDesdeHojas()
  if (lastCfg < 2) {
    var agentesDesdeHojas = obtenerAgentesDesdeHojas();
    var filasNuevas = [];
    for (var a = 0; a < agentesDesdeHojas.length; a++) {
      var ag = agentesDesdeHojas[a];
      var ext = str_(ag.extension);
      filasNuevas.push([
        ag.nombre,                          // A Nombre (Title Case)
        ext,                                // B Extensión (puede estar vacía para agentes virtuales)
        'Oficina 1',                        // C Oficina
        ext ? (ag.nombre + ' - ' + ext) : ag.nombre, // D Hoja Destino
        50,                                 // E Capacidad Máx
        ag.tieneHoja ? 'Sí' : 'No',         // F Activo
        ag.clientesCRM || 0                 // G Clientes CRM
      ]);
    }
    if (filasNuevas.length > 0) {
      shConfig.getRange(2, 1, filasNuevas.length, 7).setValues(filasNuevas);
      SpreadsheetApp.flush();
    }
    return; // Ya poblada, salir
  }

  // CASO CON DATOS: actualizar conteos y activo de filas existentes
  var datosCfg = shConfig.getRange(2, 1, lastCfg - 1, 6).getValues();

  // Índice de extensiones ya en ConfigAgentes
  var extensionesEnCfg = {};
  for (var i = 0; i < datosCfg.length; i++) {
    var ext = str_(datosCfg[i][1]);
    if (ext) extensionesEnCfg[ext] = true;
  }

  // Detectar qué extensiones tienen hoja propia en el spreadsheet
  var hojasConExtension = {};
  var sheets = ss.getSheets();
  var hojasSistema = [HOJA_CRM, HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES];
  for (var s = 0; s < sheets.length; s++) {
    var nombreHoja = sheets[s].getName();
    if (hojasSistema.indexOf(nombreHoja) !== -1) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      if (ext) hojasConExtension[ext] = true;
    }
  }

  // Contar clientes en CRM. Leer SOLO columna W (Asesor asignado) para ser rápido.
  var shCRM = getHojaCRM_(ss);
  var lastCRM = shCRM.getLastRow();
  var conteosPorExt = {};
  var conteosPorNombreBase = {};

  if (lastCRM >= 2) {
    // Leer solo columna W (índice 23) en lugar de todo el CRM
    var colW = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, lastCRM - 1, 1).getValues();
    for (var i = 0; i < colW.length; i++) {
      var asesor = str_(colW[i][0]);
      if (!asesor) continue;
      var claveNorm = normalizarClaveAgente(asesor);
      var parsed = parseNombreExtension(claveNorm);
      var ext = str_(parsed.extension);
      var nombreBase = str_(parsed.nombre).toUpperCase();
      if (ext) {
        conteosPorExt[ext] = (conteosPorExt[ext] || 0) + 1;
      }
      if (nombreBase) {
        conteosPorNombreBase[nombreBase] = (conteosPorNombreBase[nombreBase] || 0) + 1;
      }
    }
  }

  // Actualizar filas existentes de ConfigAgentes (conteos y activo)
  var cambios = [];
  for (var i = 0; i < datosCfg.length; i++) {
    var ext = str_(datosCfg[i][1]); // columna B = Extensión
    var nombreCfg = str_(datosCfg[i][0]).toUpperCase(); // columna A = Nombre
    // Primero buscar por extensión directa, luego por nombre base (fallback si W solo trae nombre)
    var conteo = null;
    if (conteosPorExt[ext] !== undefined && conteosPorExt[ext] !== null) {
      conteo = conteosPorExt[ext];
    } else if (conteosPorNombreBase[nombreCfg] !== undefined && conteosPorNombreBase[nombreCfg] !== null) {
      conteo = conteosPorNombreBase[nombreCfg];
    }
    // Si no se encontró al agente en columna W del CRM (ni por extensión ni por nombre base),
    // NO sobrescribir la columna "Clientes CRM" de ConfigAgentes: se mantiene el valor existente.
    if (conteo === null) {
      // Solo actualizar la columna Activo (Sí/No) según existencia de hoja
      var tieneHoja = hojasConExtension[ext] === true;
      var activoValor = tieneHoja ? 'Sí' : 'No';
      if (str_(datosCfg[i][4]) !== activoValor) {
        cambios.push({ fila: 2 + i, col: 5, valor: activoValor });
      }
      continue;
    }
    conteo = conteo || 0;
    var tieneHoja = hojasConExtension[ext] === true;
    var activoValor = tieneHoja ? 'Sí' : 'No';

    if (str_(datosCfg[i][5]) !== String(conteo)) {
      cambios.push({ fila: 2 + i, col: 6, valor: conteo });
    }
    if (str_(datosCfg[i][4]) !== activoValor) {
      cambios.push({ fila: 2 + i, col: 5, valor: activoValor });
    }
  }

  // Agregar agentes nuevos que aparecen en columna W pero no están en ConfigAgentes
  // (solo los que tienen extensión, para poder distribuir). Reusa colW ya leído.
  var nombresEnW = {};
  if (lastCRM >= 2) {
    for (var i = 0; i < colW.length; i++) {
      var asesor = str_(colW[i][0]);
      if (!asesor) continue;
      var claveNorm = normalizarClaveAgente(asesor);
      var parsed = parseNombreExtension(claveNorm);
      var nombreBase = str_(parsed.nombre);
      var ext = str_(parsed.extension);
      if (nombreBase && ext && !extensionesEnCfg[ext]) {
        nombresEnW[ext] = { nombre: nombreBase, extension: ext };
        extensionesEnCfg[ext] = true;
      }
    }
  }

  var filasNuevas2 = [];
  for (var ext in nombresEnW) {
    var info = nombresEnW[ext];
    filasNuevas2.push([
      toTitleCase(info.nombre),
      ext,
      'Oficina 1',
      info.nombre + ' - ' + ext,
      hojasConExtension[ext] ? 'Sí' : 'No',
      conteosPorExt[ext] || 0
    ]);
  }

  // Escribir cambios de celdas existentes en lote (setValues, no setValue individual)
  if (cambios.length > 0) {
    // Agrupar cambios por fila para escribir en lote
    var cambiosPorFila = {};
    for (var c = 0; c < cambios.length; c++) {
      var fila = cambios[c].fila;
      if (!cambiosPorFila[fila]) cambiosPorFila[fila] = {};
      cambiosPorFila[fila][cambios[c].col] = cambios[c].valor;
    }
    var filasCambiadas = Object.keys(cambiosPorFila).map(Number).sort(function(a,b){return a-b;});
    for (var f = 0; f < filasCambiadas.length; f++) {
      var fila = filasCambiadas[f];
      var celdas = cambiosPorFila[fila];
      var cols = Object.keys(celdas).map(Number).sort(function(a,b){return a-b;});
      var colInicio = cols[0];
      var colFin = cols[cols.length - 1];
      var nCols = colFin - colInicio + 1;
      var valores = [];
      for (var r = 0; r < 1; r++) {
        var filaVal = [];
        for (var cc = colInicio; cc <= colFin; cc++) {
          filaVal.push(celdas[cc] !== undefined ? celdas[cc] : '');
        }
        valores.push(filaVal);
      }
      shConfig.getRange(fila, colInicio, 1, nCols).setValues(valores);
    }
    SpreadsheetApp.flush();
  }

  // Insertar filas nuevas al final de ConfigAgentes
  if (filasNuevas2.length > 0) {
    var filaInicio = shConfig.getLastRow() + 1;
    shConfig.getRange(filaInicio, 1, filasNuevas2.length, 6).setValues(filasNuevas2);
    SpreadsheetApp.flush();
  }

  // --- Contador precalculado de clientes disponibles (Nuevo + W vacía) ---
  // Se guarda en una fila de resumen de ConfigAgentes para que
  // obtenerDatosDistribucionRapido_() no tenga que escanear el CRM.
  try {
    var clientesDisponibles = 0;
    if (lastCRM >= 2) {
      var colF = shCRM.getRange(2, COL_CRM.TIPIFICACION, lastCRM - 1, 1).getValues();
      var colW = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, lastCRM - 1, 1).getValues();
      for (var i = 0; i < colF.length; i++) {
        var tipi = str_(colF[i][0]).toLowerCase();
        var asesor = str_(colW[i][0]);
        if (tipi === 'nuevo' && !asesor) {
          clientesDisponibles++;
        }
      }
    }
    // Buscar o crear fila de resumen "TOTAL DISPONIBLE"
    var filaResumen = -1;
    var datosCfgCheck = shConfig.getRange(2, 1, shConfig.getLastRow() - 1, 2).getValues();
    for (var i = 0; i < datosCfgCheck.length; i++) {
      if (str_(datosCfgCheck[i][0]) === 'TOTAL DISPONIBLE') {
        filaResumen = 2 + i;
        break;
      }
    }
    if (filaResumen === -1) {
      filaResumen = shConfig.getLastRow() + 1;
      shConfig.getRange(filaResumen, 1).setValue('TOTAL DISPONIBLE');
    }
    shConfig.getRange(filaResumen, 2).setValue(clientesDisponibles);
    SpreadsheetApp.flush();
  } catch (e) {}
}

/**
 * Renombra una hoja de agente (y actualiza el nombre mostrado).
 * Si se cambia el nombre, se renombra la hoja correspondiente.
 */
function renombrarAgente(viejoNombreExt, nuevoNombreExt) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();

  var claveVieja = normalizarClaveAgente(viejoNombreExt);
  var claveNueva = normalizarClaveAgente(nuevoNombreExt);
  var parsedNuevo = parseNombreExtension(claveNueva);
  if (!parsedNuevo.nombre || !parsedNuevo.extension) {
    return { ok: false, error: 'Formato inválido (se esperaba "Nombre - Extensión").' };
  }

  // Buscar la hoja existente por clave normalizada (case-insensitive)
  var shExistente = null;
  for (var i = 0; i < sheets.length; i++) {
    if (normalizarClaveAgente(sheets[i].getName()) === claveVieja) {
      shExistente = sheets[i];
      break;
    }
  }

  var extViejo = str_(claveVieja.substring(claveVieja.lastIndexOf(' - ') + 3));
  var extNuevo = parsedNuevo.extension;

  // Si cambió la extensión, mover configuración de PropertiesService
  if (extViejo !== extNuevo) {
    var configVieja = obtenerConfigAgente_(extViejo);
    if (configVieja) {
      guardarConfigAgente_(extNuevo, configVieja.capacidad, configVieja.activo);
      var scriptProps = PropertiesService.getScriptProperties();
      scriptProps.deleteProperty('agente_config_' + extViejo);
    }
  }

  var nombreExtNuevo = parsedNuevo.nombre + ' - ' + parsedNuevo.extension;

  if (shExistente) {
    // Tiene hoja, renombrarla
    try {
      shExistente.setName(nombreExtNuevo);
      registrarAuditoria_(ss, 'RENOMBRAR_AGENTE', '', 'asistente', '',
        'Agente renombrado de "' + viejoNombreExt + '" a "' + nombreExtNuevo + '".');
      return { ok: true, nuevoNombreExt: nombreExtNuevo };
    } catch (e) {
      return { ok: false, error: e.toString() };
    }
  } else {
    // No tiene hoja, crear la hoja con el nuevo nombre
    try {
      asegurarHojaAgente_(ss, parsedNuevo.nombre, parsedNuevo.extension);
      registrarAuditoria_(ss, 'CREAR_HOJA_AGENTE', '', 'asistente', parsedNuevo.extension,
        'Hoja creada para agente: ' + nombreExtNuevo);
      return { ok: true, nuevoNombreExt: nombreExtNuevo };
    } catch (e) {
      return { ok: false, error: e.toString() };
    }
  }
}

/**
 * Crea una hoja de agente si no existe.
 */
function crearAgente(nombre, extension) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nombreHoja = nombre + ' - ' + extension;
  var claveNueva = normalizarClaveAgente(nombreHoja);

  // Verificar si ya existe una hoja con esa clave (case-insensitive)
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (normalizarClaveAgente(sheets[i].getName()) === claveNueva) {
      return { ok: false, error: 'Ya existe una hoja con el nombre "' + nombreHoja + '".' };
    }
  }

  try {
    asegurarHojaAgente_(ss, nombre, extension);
    registrarAuditoria_(ss, 'CREAR_AGENTE', '', 'asistente', extension,
      'Nuevo agente creado: ' + nombreHoja);
    return { ok: true, nombreHoja: nombreHoja };
  } catch (e) {
    return { ok: false, error: e.toString() };
  }
}

/**
 * Elimina una hoja de agente o solo su configuración si no tiene hoja.
 */
function eliminarAgente(nombreExtension) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();

  var clave = normalizarClaveAgente(nombreExtension);
  var parsed = parseNombreExtension(clave);
  var extension = parsed.extension;

  // Buscar la hoja por clave normalizada
  var shExistente = null;
  for (var i = 0; i < sheets.length; i++) {
    if (normalizarClaveAgente(sheets[i].getName()) === clave) {
      shExistente = sheets[i];
      break;
    }
  }

  try {
    if (shExistente) {
      ss.deleteSheet(shExistente);
    }
    // Borrar configuración de PropertiesService
    if (extension) {
      var scriptProps = PropertiesService.getScriptProperties();
      scriptProps.deleteProperty('agente_config_' + extension);
    }
    registrarAuditoria_(ss, 'ELIMINAR_AGENTE', '', 'asistente', extension,
      'Agente eliminado: ' + nombreExtension);
    return { ok: true };
  } catch (e) {
    return { ok: false, error: e.toString() };
  }
}

/**
 * Versión pública de verAuditoriaMenu se mantiene en este archivo.
 */
function verAuditoriaMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = getHojaAuditoria_(ss);
  sh.showSheet();
  ss.setActiveSheet(sh);
  ui.alert('Hoja "Auditoría" mostrada.\n\n' +
    'Aquí está el registro de todas las operaciones:\n' +
    '- Fecha, Usuario, Acción, LoteID, Agente, Cliente (teléfono), Detalles.\n\n' +
    'Puedes filtrar y exportar desde Google Sheets.');
}

// =========================================================================
// 8. RESPALDO
// =========================================================================

function respaldarMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nombre = ss.getName();
  var fecha = new Date();
  var pad = function (n) { return (n < 10 ? '0' : '') + n; };
  var marca = fecha.getFullYear() + pad(fecha.getMonth() + 1) + pad(fecha.getDate())
    + '_' + pad(fecha.getHours()) + pad(fecha.getMinutes());

  // Copiar el archivo actual (Google Drive) como respaldo
  try {
    var file = DriveApp.getFileById(ss.getId());
    var copia = file.makeCopy('Ascend CRM - Respaldo ' + marca);
    registrarAuditoria_(ss, 'RESPALDO', '', 'asistente', '',
      'Respaldo creado: ' + copia.getName() + ' (ID: ' + copia.getId() + ')');
    ui.alert('Respaldo creado correctamente.\n\nNombre: ' + copia.getName() +
      '\nUbicación: Mi Unidad > Ascend CRM - Respaldos');
  } catch (e) {
    ui.alert('Error al crear respaldo:\n' + e.toString());
  }
}
