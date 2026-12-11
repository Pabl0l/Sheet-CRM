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
  if (col === COL.A || col === COL.CELULAR) return;

  var valorNuevo = str_(e.value);
  var fila = e.range.getRow();
  var celdaNumero = sh.getRange(fila, COL.CELULAR).getValue();
  var numero = str_(celdaNumero);
  if (!numero) return;

  var idx = nombreHoja.lastIndexOf(' - ');
  var extension = idx !== -1 ? str_(nombreHoja.substring(idx + 3)) : '';
  if (!extension) return;

  try {
    var clave = norm_(numero);
    var shCRM = ss.getSheetByName(HOJA_CRM);
    if (!shCRM) return;
    var last = shCRM.getLastRow();
    if (last < 2) return;
    var ucol = shCRM.getLastColumn();
    var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
    var target = -1;
    var estadoAnterior = '';
    for (var i = 0; i < datos.length; i++) {
      if (norm_(datos[i][COL.CELULAR - 1]) === clave && clave !== '') {
        target = 2 + i;
        estadoAnterior = str_(datos[i][COL.TIPIFICACION - 1]);
        break;
      }
    }
    if (target > 0) {
      // Sincronizar la columna editada al CRM (misma columna, 1:1)
      if (valorNuevo !== '') {
        shCRM.getRange(target, col).setValue(valorNuevo);
      }

      // Registrar cambio de estado solo si se editó Tipificación
      if (col === COL.TIPIFICACION && estadoAnterior && estadoAnterior !== valorNuevo) {
        registrarCambioEstado_(ss, numero, estadoAnterior, valorNuevo, extension);
      }

      SpreadsheetApp.flush();
      registrarAuditoriaCode_('ONEDIT_SYNC_AGENTE', extension, numero,
        'Agente ' + extension + ' editó columna ' + col + ' en su hoja.');
    }
  } catch (err) {
    registrarAuditoriaCode_('ONEDIT_SYNC_ERROR', extension, numero,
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
    .addItem('Cargar Excel de clientes', 'cargarExcelMenu')
    .addItem('Detectar duplicados (CRM)', 'detectarDuplicadosMenu')
    .addItem('Distribuir a agentes', 'distribuirMenu')
    .addItem('Sincronizar con MicroSIP', 'sincronizarMicroSIPMenu')
    .addItem('Panel de control', 'panelControlMenu')
    .addItem('Auditoría', 'verAuditoriaMenu')
    .addItem('Respaldar base de datos', 'respaldarMenu')
    .addSeparator()
    .addSubMenu(ui.createMenu('Filtros (hojas de agente)')
      .addItem('Mover a Mal momento', 'moverAMalMomentoMenu')
      .addItem('Mover a Conectados', 'moverAConectadosMenu')
      .addItem('Organizar lista por estado', 'organizarListaMenu')
      .addItem('Marcar duplicados por hoja', 'marcarDuplicadosMenu')
      .addItem('Marcar duplicados GENERAL', 'marcarDuplicadosGeneralMenu')
      .addItem('Mezclar clientes (CRM)', 'mezclarClientesMenu')
      .addItem('Limpiar hojas de agentes (mantener hojas)', 'limpiarHojasAgentesMenu'))
    .addSeparator()
    .addItem('Buscar / filtrar clientes', 'buscarClientesMenu')
    .addItem('Reasignar cliente a otro agente', 'reasignarClienteMenu')
    .addItem('Exportar reporte de gestión', 'exportarReporteMenu')
    .addSeparator()
    .addSubMenu(ui.createMenu('Configuración del sistema')
      .addItem('Configurar triggers automáticos', 'configurarTriggersAutomaticos')
      .addItem('Proteger hojas del sistema', 'configurarProteccionHojas'))
    .addSeparator()
    .addSubMenu(ui.createMenu('Estandarización de asesores')
      .addItem('Estandarizar nombres de asesores (CRM)', 'estandarizarNombresAsesoresMenu')
      .addItem('Configurar desplegable de asesores (columna W)', 'configurarDesplegableAsesoresMenu'))
    .addItem('Acerca de Ascend CRM', 'acercaMenu')
    .addToUi();

  // Mantener ConfigAgentes sincronizada con el CRM al abrir la hoja
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    actualizarConteosAgentes(ss);
  } catch (e) {
    // Silencioso: no bloquear la apertura de la hoja
  }
}

function acercaMenu() {
  SpreadsheetApp.getUi().alert(
    'Ascend CRM — Versión 1.0\n\n' +
    'CRM basado en Google Sheets + Google Apps Script.\n' +
    'Integración con MicroSIP para agentes.\n' +
    'Agentes: 7 (extensiones 101-106, 113).\n' +
    'Hoja maestra: CRM.\n' +
    'Regla clave: cada cliente tiene un ID permanente (número de teléfono).'
  );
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
    var asesor = str_(datos[i][22]); // columna W
    var numero = str_(datos[i][3]);  // columna D
    var tipi = str_(datos[i][5]);    // columna F
    var comentarios = str_(datos[i][20]); // columna U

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
    var claves = shAgente.getRange(2, 4, lastAg - 1, 1).getValues(); // columna D
    var clave = normNumero(numero);
    var target = -1;
    for (var k = 0; k < claves.length; k++) {
      if (normNumero(claves[k][0]) === clave && clave !== '') { target = 2 + k; break; }
    }
    if (target > 0) {
      shAgente.getRange(target, 6).setValue(tipi);      // F Tipificación
      if (comentarios) shAgente.getRange(target, 21).setValue(comentarios).setWrap(true); // U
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
