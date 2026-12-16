/**
 * Ascend CRM — Menú, eventos y funciones de hoja
 * ---------------------------------------------------------------------------
 * Menú principal de Ascend CRM, onOpen, onEdit maestro (dispatcher),
 * sincronización MicroSIP desde menú y wrapper de lectura de Excel.
 */

// =========================================================================
// onEdit: hoja de agente (sincroniza tipificación/comentarios a CRM)
// =========================================================================

function onEditHojaAgente_(e) {
  if (!e) return;
  var ss = e.source;
  var sh = e.range.getSheet();
  var nombreHoja = sh.getName();

  if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES
      || nombreHoja === HOJA_LOTES || nombreHoja === HOJA_AUDITORIA
      || nombreHoja === HOJA_ASIGNACIONES) return;

  var col = e.range.getColumn();
  // No sincronizar columna A (ignorada) ni columna D (Numero/clave permanente)
  if (col === COL_CRM.A_IGNORADA || col === COL_CRM.CELULAR) return;

  var valorNuevo = str_(e.value);
  var fila = e.range.getRow();
  var celdaNumero = sh.getRange(fila, COL.CELULAR).getValue();
  var numero = str_(celdaNumero);
  if (!numero) return;

  var idx = nombreHoja.lastIndexOf(' - ');
  var extension = idx !== -1 ? str_(nombreHoja.substring(idx + 3)) : '';
  if (!extension) return;

  try {
    var clave = normNumero(numero);
    var shCRM = ss.getSheetByName(HOJA_CRM);
    if (!shCRM) return;
    var last = shCRM.getLastRow();
    if (last < 2) return;

    // Buscar el número en la columna D de CRM usando TextFinder (mucho más rápido que bucle lineal en CRMs grandes)
    var target = -1;
    var estadoAnterior = '';
    var rangeD = shCRM.getRange(2, COL_CRM.NUMERO, last - 1, 1);
    var encontrado = rangeD.createTextFinder(clave).matchEntireCell(false).findNext();
    if (encontrado) {
      target = encontrado.getRow();
      estadoAnterior = str_(shCRM.getRange(target, COL_CRM.TIPIFICACION).getValue());
    }
    if (target > 0) {
      // Sincronizar la columna editada al CRM (misma columna, 1:1)
      if (valorNuevo !== '') {
        shCRM.getRange(target, col).setValue(valorNuevo);
      }

      // Registrar cambio de estado solo si se editó Tipificación
      if (col === COL_CRM.TIPIFICACION && estadoAnterior && estadoAnterior !== valorNuevo) {
        registrarCambioEstado_(ss, numero, estadoAnterior, valorNuevo, extension);
      }

      SpreadsheetApp.flush();
      registrarAuditoria_(ss, 'ONEDIT_SYNC_AGENTE', '', extension, numero,
        'Agente ' + extension + ' editó columna ' + col + ' en su hoja.');
    }
  } catch (err) {
    registrarAuditoria_(ss, 'ONEDIT_SYNC_ERROR', '', extension, numero,
      'Error al sincronizar desde onEdit: ' + String(err));
  }
}

/**
 * onEdit maestro: único punto de entrada para ediciones de celdas.
 * Dispatcha según la hoja editada:
 * - Hoja de agente ("Nombre - EXT") -> sincroniza tipificación/comentarios a CRM
 * - Hoja CRM, columna W (Asesor asignado) -> sincroniza ConfigAgentes
 */
function onEdit(e) {
  if (!e) return;
  var ss = e.source;
  var sh = e.range.getSheet();
  var nombreHoja = sh.getName();

  // 1. Edición en hoja de agente -> propagar a CRM
  if (nombreHoja !== 'CRM' && nombreHoja !== 'ConfigAgentes'
      && nombreHoja !== 'Lotes' && nombreHoja !== 'Auditoría'
      && nombreHoja !== 'Asignaciones') {
    onEditHojaAgente_(e);
  }

  // 2. Edición en columna W de CRM -> sincronizar ConfigAgentes
  if (nombreHoja === 'CRM' && e.range.getColumn() === COL_CRM.ASESOR_ASIGNADO) {
    onEditColumnaW(e);
  }
}

// =========================================================================
// Menú principal
// =========================================================================

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Ascend CRM')
    .addItem('Importar nueva base', 'cargarExcelMenu')
    .addSubMenu(ui.createMenu('Cargar clientes')
      .addItem('Nuevos', 'distribuirMenu')
      .addItem('Conectados', 'redistribuirConectadosMenu'))
    .addItem('Marcar perfilados', 'protegerPerfiladosMenu')
    .addItem('Actualizar datos en CRM', 'actualizarDatosEnCRMMenu')
    .addItem('Organizar lista por estado', 'organizarListaMenu')
    .addItem('Rellenar países vacíos', 'rellenarPaisesVaciosMenu')
    .addSubMenu(ui.createMenu('Verificar Agentes')
      .addItem('Verificar Agentes en Perfilados', 'estandarizarPerfiladosMenu')
      .addItem('Verificar Agentes en CRM', 'estandarizarNombresAsesoresMenu'))
    .addItem('Acerca de Ascend CRM', 'acercaMenu')
    .addToUi();

  // Mantener ConfigAgentes sincronizada con el CRM al abrir la hoja.
  // Solo se pre-carga el contador de conectados (lectura rápida de una sola columna F).
  // actualizarConteosAgentes (que lee columna W entera) se ejecuta solo tras operaciones de distribución/carga.
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    actualizarTotalConectadosCRM(ss);
  } catch (e) {
    // Silencioso: no bloquear la apertura de la hoja
  }
}

function acercaMenu() {
  var ui = SpreadsheetApp.getUi();
  var html = HtmlService.createHtmlOutputFromFile('AcercaDe')
    .setWidth(640)
    .setHeight(560);
  ui.showModalDialog(html, 'Acerca de Ascend CRM');
}

/**
 * Wrapper público para lectura de Excel desde el HTML.
 * Expone la función de servidor a google.script.run.
 */
function subirYLeerExcelWrapper(base64, nombreArchivo) {
  return subirYLeerExcel_(base64, nombreArchivo);
}

/**
 * Menú: empuja los cambios de CRM a las hojas de agentes (y viceversa).
 * En la práctica, WebAppMicroSIP.gs.doPost ya propaga cada cambio de agente a CRM.
 * Esta función asegura consistencia: CRM -> hojas de agentes para clientes
 * ya asignados que puedan tener datos actualizados en CRM.
 */
function sincronizarMicroSIPMenu() {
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

  var sincronizados = 0;
  var sinHoja = 0;

  for (var i = 0; i < datos.length; i++) {
    var asesor = str_(datos[i][COL_CRM.ASESOR_ASIGNADO - 1]); // columna W
    var numero = str_(datos[i][COL_CRM.NUMERO - 1]);  // columna D
    var tipi = str_(datos[i][COL_CRM.TIPIFICACION - 1]);    // columna F
    var comentarios = str_(datos[i][COL_CRM.COMENTARIOS - 1]); // columna U

    if (!asesor || !numero) continue;

    // Extraer extensión del asesor ("Nombre - EXTENSION")
    var idx = asesor.lastIndexOf(' - ');
    var extension = idx !== -1 ? str_(asesor.substring(idx + 3)) : '';
    if (!extension) { sinHoja++; continue; }

    var shAgente = findSheetByExtension_(ss, extension);
    if (!shAgente) { sinHoja++; continue; }

    // Buscar el número en la hoja del agente y actualizar
    var lastAg = shAgente.getLastRow();
    if (lastAg < 2) continue;
    var claves = shAgente.getRange(2, COL_CRM.CELULAR, lastAg - 1, 1).getValues(); // columna D
    var clave = normNumero(numero);
    var target = -1;
    for (var k = 0; k < claves.length; k++) {
      if (normNumero(claves[k][0]) === clave && clave !== '') { target = 2 + k; break; }
    }
    if (target > 0) {
      shAgente.getRange(target, COL_CRM.TIPIFICACION).setValue(tipi);      // F Tipificación
      if (comentarios) shAgente.getRange(target, COL_CRM.COMENTARIOS).setValue(comentarios).setWrap(true); // U
      sincronizados++;
    }
  }

  SpreadsheetApp.flush();
  registrarAuditoria_(ss, 'SINCRONIZAR_MICROSIP', '', 'asistente', '',
    'Sincronizados: ' + sincronizados + ', sin hoja de agente: ' + sinHoja);

  ui.alert('Sincronización completada.\n' +
    'Clientes actualizados en hojas de agentes: ' + sincronizados + '\n' +
    'Sin hoja de agente correspondiente: ' + sinHoja);
}

/**
 * Menú: rellena la columna E (País) en el CRM para clientes que la tengan vacía.
 * Usa detección por prefijo E.164 (código de país). Solo rellena cuando la
 * detección tiene confianza alta (prefijo reconocido). Los números sin prefijo
 * de país se dejan vacíos porque son ambiguos (no se puede saber el país con
 * certeza solo por el largo del número local).
 */
function rellenarPaisesVaciosMenu() {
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

  var cambios = []; // { fila, pais }
  var rellenados = 0;
  var desconocidos = 0;
  var yaTenianPais = 0;
  var sinNumero = 0;

  for (var i = 0; i < datos.length; i++) {
    var fila = datos[i];
    var numero = str_(fila[COL_CRM.NUMERO - 1]);  // columna D
    var paisActual = str_(fila[COL_CRM.PAIS - 1]); // columna E

    if (!numero) { sinNumero++; continue; }
    if (paisActual) { yaTenianPais++; continue; }

    var det = detectarPaisPorTelefono_(numero);
    if (det.confianza === 'alta' && det.pais !== 'Desconocido') {
      cambios.push({ fila: 2 + i, pais: det.pais });
      rellenados++;
    } else {
      desconocidos++;
    }
  }

  // Aplicar cambios en lote, agrupando filas contiguas para minimizar llamadas API
  if (cambios.length > 0) {
    cambios.sort(function(a, b) { return a.fila - b.fila; });
    var bloqueInicio = null;
    var bloqueFin = null;
    var bloqueValores = [];

    for (var c = 0; c < cambios.length; c++) {
      var fila = cambios[c].fila;
      if (bloqueInicio === null) {
        bloqueInicio = fila;
        bloqueFin = fila;
        bloqueValores = [[cambios[c].pais]];
      } else if (fila === bloqueFin + 1) {
        bloqueFin = fila;
        bloqueValores.push([cambios[c].pais]);
      } else {
        shCRM.getRange(bloqueInicio, COL_CRM.PAIS, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
        bloqueInicio = fila;
        bloqueFin = fila;
        bloqueValores = [[cambios[c].pais]];
      }
    }
    // Escribir último bloque
    if (bloqueInicio !== null) {
      shCRM.getRange(bloqueInicio, COL_CRM.PAIS, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
    }
    SpreadsheetApp.flush();
  }

  // Auditoría
  try {
    registrarAuditoria_(ss, 'RELLENAR_PAISES_VACIOS', '', 'asistente', '',
      'Rellenados: ' + rellenados + ', desconocidos: ' + desconocidos +
      ', ya tenían país: ' + yaTenianPais + ', sin número: ' + sinNumero);
  } catch (e) {}

  var msg = 'Países rellenados:\n' +
    '- Total filas de datos: ' + (last - 1) + '\n' +
    '- Ya tenían país: ' + yaTenianPais + '\n' +
    '- Sin número de teléfono: ' + sinNumero + '\n' +
    '- Rellenados automáticamente: ' + rellenados + '\n' +
    '- No se pudo determinar (quedaron vacíos): ' + desconocidos + '\n\n' +
    'Nota: Solo se rellenan números con prefijo de país reconocido\n' +
    '(ej. +52 México, +57 Colombia, +54 Argentina, +1 EEUU/Canadá, etc.).\n' +
    'Los números sin prefijo de país son ambiguos y se dejan vacíos.';
  ui.alert(msg);
}

/**
 * Menú: abre el diálogo HTML para estandarizar nombres de agente en la
 * columna C de la hoja PERFILADOS usando ConfigAgentes como lista estándar.
 */
function estandarizarPerfiladosMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA_PERFILADOS);
  if (!sh || sh.getLastRow() < 2) {
    ui.alert('La hoja PERFILADOS no existe o no tiene datos.');
    return;
  }

  var html = HtmlService.createHtmlOutputFromFile('EstandarizarPerfilados')
    .setWidth(720)
    .setHeight(560);
  ui.showModalDialog(html, 'Estandarizar agentes PERFILADOS');
}
