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

// =========================================================================
// 6. CONFIGURAR AGENTES (eliminado - redundante con Cargar clientes)
// =========================================================================

/**
 * Obtiene la lista de agentes detectados en las hojas del spreadsheet.
 * Detecta hojas con formato "Nombre - Extensión" que no sean hojas del sistema.
 *
 * @return {Array} Array de {nombre, extension, nombreHoja, clientesCRM, capacidad, activo}
 */
function obtenerAgentesDesdeHojas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shConfig = getHojaConfigAgentes_(ss);
  var lastCfg = shConfig.getLastRow();

  // Si ConfigAgentes tiene datos, leer de ahí (fórmulas CONTAR.SI pre-cargadas)
  // Esto evita leer columna W del CRM (44k filas) en cada llamada
  if (lastCfg >= 2) {
    var agentesCfg = obtenerAgentesDesdeConfigAgentes_();
    // Agregar objeto sheet para compatibilidad con código existente
    var hojasConExtension = {};
    var hojasSistema = [HOJA_CRM, HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES];
    var sheets = ss.getSheets();
    for (var s = 0; s < sheets.length; s++) {
      var nombreHoja = sheets[s].getName();
      if (hojasSistema.indexOf(nombreHoja) !== -1) continue;
      var idx = nombreHoja.lastIndexOf(' - ');
      if (idx !== -1) {
        var ext = str_(nombreHoja.substring(idx + 3));
        if (ext) hojasConExtension[ext] = sheets[s];
      }
    }
    for (var a = 0; a < agentesCfg.length; a++) {
      var ext = agentesCfg[a].extension;
      agentesCfg[a].sheet = hojasConExtension[ext] || null;
    }
    return agentesCfg;
  }

  // FALLBACK: ConfigAgentes está vacía, leer de hojas + columna W del CRM
  // (solo se usa la primera vez para poblar ConfigAgentes)
  var hojasAgente = obtenerHojasAgente_(ss);
  var mapaHojas = {};
  for (var i = 0; i < hojasAgente.length; i++) {
    var hojaInfo = hojasAgente[i];
    var nombreHoja = hojaInfo.sheet.getName();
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
      tieneHoja: true,
      sheet: hojaInfo.sheet
    };
  }

  // Leer conteos desde columna W de CRM
  var conteosPorExt = {};
  var shCRM = getHojaCRM_(ss);
  var lastCRM = shCRM.getLastRow();
  if (lastCRM >= 2) {
    var colW = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, lastCRM - 1, 1).getValues();
    for (var i = 0; i < colW.length; i++) {
      var asesor = str_(colW[i][0]);
      if (!asesor) continue;
      var claveNorm = normalizarClaveAgente(asesor);
      var parsed = parseNombreExtension(claveNorm);
      var ext = str_(parsed.extension);
      if (ext) {
        conteosPorExt[ext] = (conteosPorExt[ext] || 0) + 1;
      }
    }
  }

  // Construir lista final
  var agentes = [];
  for (var claveNorm in mapaHojas) {
    var a = mapaHojas[claveNorm];
    var clientesContados = conteosPorExt[a.extension] || 0;

    agentes.push({
      nombre: toTitleCase(a.nombre),
      extension: a.extension,
      nombreExt: a.nombreExtOriginal,
      oficina: obtenerOficinaPorExtension(a.extension),
      hojaDestino: a.nombreExtOriginal,
      clientesCRM: clientesContados,
      tieneHoja: a.tieneHoja,
      sheet: a.sheet,
      capacidad: 50,
      activo: a.tieneHoja === true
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

  var datos = shConfig.getRange(2, 1, last - 1, 17).getValues();
  var agentes = [];

  for (var i = 0; i < datos.length; i++) {
    var nombre = str_(datos[i][0]);   // columna A = Nombre
    var extension = str_(datos[i][1]); // columna B = Extensión
    var oficina = str_(datos[i][2]);   // columna C = Oficina
    var hojaDestino = str_(datos[i][3]); // columna D = Hoja Destino
    var capacidad = 50; // No hay columna "Capacidad" en ConfigAgentes (columnas A-Q); valor por defecto
    var activoStr = str_(datos[i][4]); // columna E = Activo ('Sí'/'No')
    var clientesCRM = parseInt(str_(datos[i][5]), 10) || 0; // columna F = Clientes CRM (fórmula)
    // Estados: columnas G-M (índices 6-12) = fórmulas de conteo por estado (7 estados, SIN Followup)
    var estados = {};
    var estadosNombres = ['Nuevo', 'Conectado', 'En curso', 'Abierto', 'Mal momento', 'Not interest', 'Perfilado'];
    for (var s = 0; s < estadosNombres.length; s++) {
      estados[estadosNombres[s]] = parseInt(str_(datos[i][6 + s]), 10) || 0;
    }
    // Países: columnas N-Q (índices 13-16) = fórmulas de conteo por país
    var paises = {};
    var paisesNombres = ['Perú', 'México', 'Chile', 'Otros'];
    for (var p = 0; p < paisesNombres.length; p++) {
      paises[paisesNombres[p]] = parseInt(str_(datos[i][13 + p]), 10) || 0;
    }

    if (!nombre && !extension) continue;
    if (nombre === 'TOTAL DISPONIBLE') continue;
    if (nombre === 'TOTAL') continue;

    // tieneHoja se determina por existencia real de la hoja "Nombre - Extensión",
    // no por la columna E de ConfigAgentes (que puede estar desactualizada).
    var tieneHoja = hojasConExtension[extension] === true;

    var esActivo = (activoStr.toLowerCase() === 'sí' || activoStr.toLowerCase() === 'si' ||
      activoStr.toLowerCase() === 'yes' || activoStr === '1' || activoStr.toLowerCase() === 'true');

    agentes.push({
      nombre: toTitleCase(nombre),
      extension: extension,
      nombreExt: nombre + ' - ' + extension,
      oficina: oficina,
      hojaDestino: hojaDestino,
      clientesCRM: clientesCRM,
      paises: paises,
      tieneHoja: tieneHoja,
      activo: esActivo,
      capacidad: capacidad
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
  // Primero intentar leer de ConfigAgentes (fórmula CONTAR.SI pre-cargada)
  var shConfig = getHojaConfigAgentes_(ss);
  var lastCfg = shConfig.getLastRow();
  if (lastCfg >= 2) {
    var datosCfg = shConfig.getRange(2, 1, lastCfg - 1, 6).getValues(); // A=Nombre, B=Extensión, C=Oficina, D=HojaDestino, E=Activo, F=ClientesCRM
    var parsed = parseNombreExtension(nombreExtension);
    var extBuscar = str_(parsed.extension);
    var nombreBuscar = str_(parsed.nombre).toUpperCase();
    
    for (var i = 0; i < datosCfg.length; i++) {
      var extCfg = str_(datosCfg[i][1]);
      var nombreCfg = str_(datosCfg[i][0]).toUpperCase();
      // Buscar por extensión directa o por nombre base
      if (extCfg === extBuscar || nombreCfg === nombreBuscar) {
        var conteo = parseInt(str_(datosCfg[i][5]), 10) || 0; // columna F = Clientes CRM (fórmula)
        if (conteo > 0) return conteo;
      }
    }
  }
  
  // Fallback: leer columna W del CRM (método lento, solo si ConfigAgentes no tiene el dato)
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return 0;
  var claveNorm = normalizarClaveAgente(nombreExtension);
  var conteo = 0;
  var colW = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, last - 1, 1).getValues();
  for (var i = 0; i < colW.length; i++) {
    var asesor = str_(colW[i][0]);
    if (!asesor) continue;
    if (normalizarClaveAgente(asesor) === claveNorm) conteo++;
  }
  return conteo;
}

/**
 * Actualiza ConfigAgentes sincronizándola con la columna W del CRM y conteos por país.
 * - Si ConfigAgentes está vacía, la puebla UNA VEZ usando obtenerAgentesDesdeHojas()
 *   (detecta agentes tanto de hojas "Nombre - Extensión" como de columna W del CRM).
 * - Si ConfigAgentes ya tiene datos, actualiza columnas A-F (datos estáticos).
 *   Las columnas G-R son fórmulas CONTAR.SI/CONTAR.SI.CONJUNTO y NO se sobrescriben.
 * Se llama después de importar, distribuir, en onOpen y al abrir Distribuir a agentes.
 */
function actualizarConteosAgentes(ss) {
  var shConfig = getHojaConfigAgentes_(ss);
  var lastCfg = shConfig.getLastRow();

  // Asegurar encabezados si la hoja está completamente vacía
  if (lastCfg < 1 || shConfig.getRange(1, 1, 1, 7).getValues()[0].every(function(h) { return str_(h) === ''; })) {
    shConfig.getRange(1, 1, 1, ENCABEZADOS_CONFIG_AGENTES.length).setValues([ENCABEZADOS_CONFIG_AGENTES]);
    shConfig.getRange(1, 1, 1, ENCABEZADOS_CONFIG_AGENTES.length)
      .setFontWeight('bold')
      .setBackground('#f1f3f4')
      .setHorizontalAlignment('center');
    lastCfg = 1;
  }

  // CASO VACÍO: poblar ConfigAgentes una vez usando obtenerAgentesDesdeHojas()
  if (lastCfg < 2) {
    var agentesDesdeHojas = obtenerAgentesDesdeHojas();
    var filasNuevas = [];
    for (var a = 0; a < agentesDesdeHojas.length; a++) {
      var ag = agentesDesdeHojas[a];
      var ext = str_(ag.extension);
      var oficina = ag.oficina || obtenerOficinaPorExtension(ext);
      filasNuevas.push([
        ag.nombre,                          // A Nombre (Title Case)
        ext,                                // B Extensión
        oficina,                            // C Oficina
        ext ? (ag.nombre + ' - ' + ext) : ag.nombre, // D Hoja Destino
        ag.tieneHoja ? 'Sí' : 'No',         // E Activo
        '',                                 // F Clientes CRM (fórmula se agrega abajo)
        '', '', '', '', '', '', '', '', '', '', '' // G-Q fórmulas (11 columnas: 7 estados + 4 países)
      ]);
    }
    if (filasNuevas.length > 0) {
      shConfig.getRange(2, 1, filasNuevas.length, ENCABEZADOS_CONFIG_AGENTES.length).setValues(filasNuevas);
      // Ahora agregar fórmulas en G-R para las nuevas filas
      var ultimaFila = shConfig.getLastRow();
      for (var r = 2; r <= ultimaFila; r++) {
        // Saltar fila de TOTAL si existe
        var etiqueta = str_(shConfig.getRange(r, 1).getValue());
        if (etiqueta === 'TOTAL') continue;
        agregarFormulasFilaConfigAgentes_(shConfig, r);
      }
      // Agregar fila de TOTAL al final si no existe
      var tieneTotal = false;
      for (var r = 2; r <= ultimaFila; r++) {
        if (str_(shConfig.getRange(r, 1).getValue()) === 'TOTAL') { tieneTotal = true; break; }
      }
      if (!tieneTotal) {
        var filaTotal = agregarFilaTotalConfigAgentes_(shConfig, ultimaFila);
      }
      // Asegurar que existe la hoja Datos con RESUMEN CRM
      getHojaDatos_(shConfig.getParent());
      SpreadsheetApp.flush();
    }
    return; // Ya poblada, salir
  }

  // CASO CON DATOS: actualizar SOLO columnas A-F (datos estáticos).
  // Columnas G-W son fórmulas y NO se tocan.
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

  // Actualizar filas existentes de ConfigAgentes (solo A-F)
  var cambios = [];
  for (var i = 0; i < datosCfg.length; i++) {
    var ext = str_(datosCfg[i][1]); // columna B = Extensión
    var nombreCfg = str_(datosCfg[i][0]).toUpperCase(); // columna A = Nombre
    var oficinaCfg = str_(datosCfg[i][2]); // columna C = Oficina

    // Determinar oficina correcta si no está definida
    if (!oficinaCfg) {
      oficinaCfg = obtenerOficinaPorExtension(ext);
    }

    var tieneHoja = hojasConExtension[ext] === true;
    var activoValor = tieneHoja ? 'Sí' : 'No';

    // Columna C (índice 3) = Oficina
    if (str_(datosCfg[i][2]) !== oficinaCfg) {
      cambios.push({ fila: 2 + i, col: 3, valor: oficinaCfg });
    }

    // Columna E (índice 5, 0-based = columna 5) = Activo
    if (str_(datosCfg[i][4]) !== activoValor) {
      cambios.push({ fila: 2 + i, col: 6, valor: activoValor });
    }
  }

  // Agregar agentes nuevos que aparecen en columna W pero no están en ConfigAgentes
  var shCRM = getHojaCRM_(ss);
  var lastCRM = shCRM.getLastRow();
  var nombresEnW = {};
  if (lastCRM >= 2) {
    var colW = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, lastCRM - 1, 1).getValues();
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
    var oficina = obtenerOficinaPorExtension(ext);
    filasNuevas2.push([
      toTitleCase(info.nombre),
      ext,
      oficina,
      info.nombre + ' - ' + ext,
      50,
      hojasConExtension[ext] ? 'Sí' : 'No',
      '', '', '', '', '', '', '', '', '', '', '' // G-Q fórmulas (11 columnas)
    ]);
  }

  // Escribir cambios de celdas existentes en lote (setValues, no setValue individual)
  if (cambios.length > 0) {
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
      var filaVal = [];
      for (var cc = colInicio; cc <= colFin; cc++) {
        filaVal.push(celdas[cc] !== undefined ? celdas[cc] : '');
      }
      shConfig.getRange(fila, colInicio, 1, nCols).setValues([filaVal]);
    }
    SpreadsheetApp.flush();
  }

  // Insertar filas nuevas al final de ConfigAgentes (con fórmulas en G-W)
  if (filasNuevas2.length > 0) {
    var filaInicio = shConfig.getLastRow() + 1;
    shConfig.getRange(filaInicio, 1, filasNuevas2.length, ENCABEZADOS_CONFIG_AGENTES.length).setValues(filasNuevas2);
    var ultimaFila = shConfig.getLastRow();
    for (var r = filaInicio; r <= ultimaFila; r++) {
      agregarFormulasFilaConfigAgentes_(shConfig, r);
    }
    SpreadsheetApp.flush();
  }

  // Agregar fila de TOTAL al final si no existe
  var ultimaFilaCfg = shConfig.getLastRow();
  var tieneTotal = false;
  for (var r = 2; r <= ultimaFilaCfg; r++) {
    if (str_(shConfig.getRange(r, 1).getValue()) === 'TOTAL') { tieneTotal = true; break; }
  }
  if (!tieneTotal && ultimaFilaCfg >= 2) {
    var filaTotal = agregarFilaTotalConfigAgentes_(shConfig, ultimaFilaCfg);
  }
  // Asegurar que existe la hoja Datos con RESUMEN CRM
  getHojaDatos_(shConfig.getParent());

  // Pre-cargar total de conectados CRM
  try {
    actualizarTotalConectadosCRM(ss);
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

    // Crear fila automáticamente en ConfigAgentes con fórmulas
    var shConfig = getHojaConfigAgentes_(ss);
    var oficina = obtenerOficinaPorExtension(ext);
    var ultimaFila = shConfig.getLastRow() + 1;
    shConfig.getRange(ultimaFila, 1, 1, ENCABEZADOS_CONFIG_AGENTES.length).setValues([[
      toTitleCase(nombre),
      str_(extension),
      oficina || '',
      nombreHoja,
      'Sí',
      '', // F Clientes CRM (fórmula se agrega abajo)
      '', '', '', '', '', '', '', '', '', '', '' // G-Q fórmulas (11 columnas)
    ]]);
    agregarFormulasFilaConfigAgentes_(shConfig, ultimaFila);
    SpreadsheetApp.flush();

    return { ok: true, nombreHoja: nombreHoja };
  } catch (e) {
    return { ok: false, error: e.toString() };
  }
}

/**
 * Sincroniza ConfigAgentes con las hojas de agente existentes.
 * - Detecta hojas "Nombre - EXTENSION" y las agrega a ConfigAgentes si no están.
 * - Actualiza oficina, hoja destino y activo según corresponda.
 * - Marca como inactivos los agentes de ConfigAgentes que ya no tienen hoja.
 * Se llama desde onOpen y después de operaciones que añaden/quitan hojas de agente.
 */
function sincronizarConfigAgentesConHojas(ss) {
  var shConfig = getHojaConfigAgentes_(ss);
  var lastCfg = shConfig.getLastRow();
  if (lastCfg < 2) return;

  // Detectar hojas de agente existentes
  var hojasConExtension = {};
  var hojasNombres = {};
  var sheets = ss.getSheets();
  var hojasSistema = [HOJA_CRM, HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES];
  for (var s = 0; s < sheets.length; s++) {
    var nombreHoja = sheets[s].getName();
    if (hojasSistema.indexOf(nombreHoja) !== -1) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      var nombre = str_(nombreHoja.substring(0, idx));
      if (ext) {
        hojasConExtension[ext] = true;
        hojasNombres[ext] = nombre;
      }
    }
  }

  // Leer ConfigAgentes existente
  var datosCfg = shConfig.getRange(2, 1, lastCfg - 1, 6).getValues();
  var cambios = [];
  var extensionesVistas = {};

  for (var i = 0; i < datosCfg.length; i++) {
    var ext = str_(datosCfg[i][1]);
    if (!ext) continue;
    extensionesVistas[ext] = true;

    var nombreCfg = str_(datosCfg[i][0]);
    var oficinaCfg = str_(datosCfg[i][2]);
    var hojaDestinoCfg = str_(datosCfg[i][3]);
    var activoCfg = str_(datosCfg[i][5]);

    // Si la hoja ya no existe, marcar como inactivo
    if (!hojasConExtension[ext]) {
      if (activoCfg === 'Sí') {
        cambios.push({ fila: 2 + i, col: 6, valor: 'No' });
      }
      continue;
    }

    // Si existe, verificar si cambió el nombre u oficina
    var nombreActual = hojasNombres[ext] || nombreCfg;
    var oficinaActual = oficinaCfg || obtenerOficinaPorExtension(ext);
    var hojaDestinoActual = nombreActual + ' - ' + ext;

    if (str_(datosCfg[i][0]) !== toTitleCase(nombreActual)) {
      cambios.push({ fila: 2 + i, col: 1, valor: toTitleCase(nombreActual) });
    }
    if (str_(datosCfg[i][2]) !== oficinaActual) {
      cambios.push({ fila: 2 + i, col: 3, valor: oficinaActual });
    }
    if (str_(datosCfg[i][3]) !== hojaDestinoActual) {
      cambios.push({ fila: 2 + i, col: 4, valor: hojaDestinoActual });
    }
    if (activoCfg !== 'Sí') {
      cambios.push({ fila: 2 + i, col: 6, valor: 'Sí' });
    }
  }

  // Agregar hojas de agente que no están en ConfigAgentes
  var filasNuevas = [];
  for (var ext in hojasConExtension) {
    if (!extensionesVistas[ext]) {
      var nombre = hojasNombres[ext] || 'Agente ' + ext;
      var oficina = obtenerOficinaPorExtension(ext);
      filasNuevas.push([
        toTitleCase(nombre),
        ext,
        oficina,
        nombre + ' - ' + ext,
        'Sí',
        '', // G-R fórmulas (12 columnas: 8 estados + 4 países)
        '', '', '', '', '', '', '', '', '', '', ''
      ]);
    }
  }

  // Escribir cambios
  if (cambios.length > 0) {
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
      var filaVal = [];
      for (var cc = colInicio; cc <= colFin; cc++) {
        filaVal.push(celdas[cc] !== undefined ? celdas[cc] : '');
      }
      shConfig.getRange(fila, colInicio, 1, nCols).setValues([filaVal]);
    }
    SpreadsheetApp.flush();
  }

  // Insertar filas nuevas al final de ConfigAgentes (con fórmulas en G-W)
  if (filasNuevas.length > 0) {
    var filaInicio = shConfig.getLastRow() + 1;
    shConfig.getRange(filaInicio, 1, filasNuevas.length, ENCABEZADOS_CONFIG_AGENTES.length).setValues(filasNuevas);
    var ultimaFila = shConfig.getLastRow();
    for (var r = filaInicio; r <= ultimaFila; r++) {
      agregarFormulasFilaConfigAgentes_(shConfig, r);
    }
    SpreadsheetApp.flush();
  }

  // Agregar fila de TOTAL al final si no existe
  var ultimaFilaCfg = shConfig.getLastRow();
  var tieneTotal = false;
  for (var r = 2; r <= ultimaFilaCfg; r++) {
    if (str_(shConfig.getRange(r, 1).getValue()) === 'TOTAL') { tieneTotal = true; break; }
  }
  if (!tieneTotal && ultimaFilaCfg >= 2) {
    var filaTotal = agregarFilaTotalConfigAgentes_(shConfig, ultimaFilaCfg);
  }
  // Asegurar que existe la hoja Datos con RESUMEN CRM
  getHojaDatos_(shConfig.getParent());
}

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
 * Obtiene la lista de agentes disponibles para selección en diálogos.
 * Devuelve array de { nombre, extension, oficina, activo, tieneHoja, clientesCRM, conectados }
 * Ordenado por nombre.
 */
function obtenerListaAgentesParaSeleccionar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shConfig = getHojaConfigAgentes_(ss);
  var lastCfg = shConfig.getLastRow();
  var agentes = [];

  if (lastCfg < 2) return agentes;

  var datosCfg = shConfig.getRange(2, 1, lastCfg - 1, 6).getValues();
  for (var i = 0; i < datosCfg.length; i++) {
    var f = datosCfg[i];
    var nombre = str_(f[0]);
    if (!nombre || nombre === 'TOTAL') continue;

    var extension = str_(f[1]);
    var oficina = str_(f[2]);
    var hojaDestino = str_(f[3]);
    var activoStr = str_(f[4]);
    var clientesCRM = parseInt(f[5], 10) || 0;
    var activo = (activoStr.toLowerCase() === 'sí' || activoStr.toLowerCase() === 'si' ||
                  activoStr.toLowerCase() === 'yes' || activoStr === '1' || activoStr.toLowerCase() === 'true');

    // Determinar si tiene hoja propia
    var tieneHoja = false;
    var sheets = ss.getSheets();
    var hojasSistema = [HOJA_CRM, HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES];
    for (var s = 0; s < sheets.length; s++) {
      var nombreHoja = sheets[s].getName();
      if (hojasSistema.indexOf(nombreHoja) !== -1) continue;
      var idx = nombreHoja.lastIndexOf(' - ');
      if (idx !== -1) {
        var extHoja = str_(nombreHoja.substring(idx + 3));
        if (extHoja === extension) { tieneHoja = true; break; }
      }
    }

    // Contar conectados en la hoja del agente
    var conectados = 0;
    if (tieneHoja) {
      var shAgente = ss.getSheetByName(hojaDestino || (nombre + ' - ' + extension));
      if (shAgente) {
        var lastAg = shAgente.getLastRow();
        if (lastAg >= 2) {
          var datosAgente = shAgente.getRange(2, COL_CRM.TIPIFICACION, lastAg - 1, 1).getValues();
          for (var r = 0; r < datosAgente.length; r++) {
            if (str_(datosAgente[r][0]).toLowerCase() === 'conectado') conectados++;
          }
        }
      }
    }

    agentes.push({
      nombre: nombre,
      extension: extension,
      oficina: oficina || '—',
      activo: activo,
      tieneHoja: tieneHoja,
      clientesCRM: clientesCRM,
      conectados: conectados,
      nombreExt: nombre + ' - ' + extension
    });
  }

  // Ordenar por nombre
  agentes.sort(function(a, b) {
    var na = (a.nombre || '').toLowerCase();
    var nb = (b.nombre || '').toLowerCase();
    if (na < nb) return -1;
    if (na > nb) return 1;
    return 0;
  });

  return agentes;
}

/**
 * Obtiene lista de agentes para selección en diálogos HTML.
 * Lee ÚNICAMENTE de la hoja ConfigAgentes (fórmulas nativas pre-cargadas) para
 * respuesta instantánea, sin leer 44k+ filas del CRM ni leer cada hoja de agente.
 * Si faltan fórmulas en filas existentes, se generan al menos una vez.
 *
 * @returns {Array<{nombre, extension, oficina, activo, tieneHoja, clientesCRM,
 *   conectados, malMomento, notInterest, nuevo, encurso, abierto, perfilado,
 *   peru, mexico, chile, otros, nombreExt, capacidad}>}
 */
function obtenerAgentesParaSeleccionarRapido() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shConfig = getHojaConfigAgentes_(ss);
  var last = shConfig.getLastRow();
  var agentes = [];

  if (last < 2) return agentes;

  // --- Asegurar que todas las filas de agente tengan fórmulas (generar una vez) ---
  try {
    var fCountif = getFuncName_('COUNTIF');
    var fCountifs = getFuncName_('COUNTIFS');
    var sep = getFormulaSep_();
    var filasSinFormula = [];
    var datosCheck = shConfig.getRange(2, 1, last - 1, 6).getValues();
    for (var i = 0; i < datosCheck.length; i++) {
      var nombre = str_(datosCheck[i][0]);
      if (!nombre || nombre === 'TOTAL' || nombre === 'TOTAL DISPONIBLE' || nombre === 'RESUMEN CRM') continue;
      var colF = shConfig.getRange(i + 2, 6).getValue();
      if (colF === '' || colF === null) {
        filasSinFormula.push(i + 2);
      }
    }
    if (filasSinFormula.length > 0) {
      for (var f = 0; f < filasSinFormula.length; f++) {
        agregarFormulasFilaConfigAgentes_(shConfig, filasSinFormula[f]);
      }
      SpreadsheetApp.flush();
    }
  } catch (e) {
    // Si falla la generación de fórmulas, continuar con los datos que haya
  }

  // --- Leer toda ConfigAgentes de una sola vez (columnas A-Q = 17 columnas) ---
  var datos = shConfig.getRange(2, 1, last - 1, 17).getValues();

  // Índice de extensiones que tienen hoja propia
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

  var estadosNombres = ['Nuevo', 'Conectado', 'En curso', 'Abierto', 'Mal momento', 'Not interest', 'Perfilado'];
  var paisesNombres = ['Perú', 'México', 'Chile', 'Otros'];

  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    var nombre = str_(f[0]);
    if (!nombre || nombre === 'TOTAL' || nombre === 'TOTAL DISPONIBLE' || nombre === 'RESUMEN CRM') continue;

    var extension = str_(f[1]);
    var oficina = str_(f[2]);
    var hojaDestino = str_(f[3]);
    var activoStr = str_(f[4]);
    var clientesCRM = parseInt(str_(f[5]), 10) || 0;

    // Estados desde columnas G-M (índices 6-12)
    var estados = {};
    for (var s = 0; s < estadosNombres.length; s++) {
      estados[estadosNombres[s]] = parseInt(str_(f[6 + s]), 10) || 0;
    }

    // Países desde columnas N-Q (índices 13-16)
    var paises = {};
    for (var p = 0; p < paisesNombres.length; p++) {
      paises[paisesNombres[p]] = parseInt(str_(f[13 + p]), 10) || 0;
    }

    var activo = (activoStr.toLowerCase() === 'sí' || activoStr.toLowerCase() === 'si' ||
                  activoStr.toLowerCase() === 'yes' || activoStr === '1' || activoStr.toLowerCase() === 'true');
    var tieneHoja = hojasConExtension[extension] === true;

    agentes.push({
      nombre: toTitleCase(nombre),
      extension: extension,
      nombreExt: nombre + ' - ' + extension,
      oficina: oficina || '—',
      hojaDestino: hojaDestino,
      clientesCRM: clientesCRM,
      conectados: estados['Conectado'] || 0,
      malMomento: estados['Mal momento'] || 0,
      notInterest: estados['Not interest'] || 0,
      nuevo: estados['Nuevo'] || 0,
      encurso: estados['En curso'] || 0,
      abierto: estados['Abierto'] || 0,
      perfilado: estados['Perfilado'] || 0,
      peru: paises['Perú'] || 0,
      mexico: paises['México'] || 0,
      chile: paises['Chile'] || 0,
      otros: paises['Otros'] || 0,
      tieneHoja: tieneHoja,
      activo: activo,
      capacidad: 50
    });
  }

  // Ordenar por nombre
  agentes.sort(function(a, b) {
    var na = (a.nombre || '').toLowerCase();
    var nb = (b.nombre || '').toLowerCase();
    if (na < nb) return -1;
    if (na > nb) return 1;
    return 0;
  });

  return agentes;
}

