/**
 * Ascend CRM — Hoja Datos
 * ---------------------------------------------------------------------------
 * Hoja que contiene el RESUMEN CRM con fórmulas nativas de Google Sheets.
 * Está separada de ConfigAgentes para evitar que las filas de resumen
 * se interpreten como agentes o se conviertan en hojas de agente automáticamente.
 *
 * Columnas: A=etiqueta, B=valor (fórmula)
 */

// =========================================================================
// 1. CREACIÓN Y CONFIGURACIÓN DE LA HOJA DATOS
// =========================================================================

var HOJA_DATOS = 'Datos';

/**
 * Obtiene (o crea) la hoja "Datos" con la sección RESUMEN CRM.
 */
function getHojaDatos_(ss) {
  var sh = ss.getSheetByName(HOJA_DATOS);
  if (!sh) {
    sh = ss.insertSheet(HOJA_DATOS);
    sh.hideSheet();
    sh.getRange(1, 1, 1, 2).setValues([['Etiqueta', 'Valor']]);
    configurarResumenCRM_(sh);
  }
  return sh;
}

/**
 * Configura la sección RESUMEN CRM en la hoja Datos con fórmulas nativas.
 */
function configurarResumenCRM_(sh) {
  var fCountif = getFuncName_('COUNTIF');
  var fCountifs = getFuncName_('COUNTIFS');
  var fCounta = getFuncName_('COUNTA');
  var sep = getFormulaSep_();

  // Obtener la última fila de agente de ConfigAgentes (no de la hoja Datos)
  var ss = sh.getParent();
  var shConfig = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  var ultimaFilaAgente = 1;
  if (shConfig) {
    ultimaFilaAgente = obtenerUltimaFilaAgente(shConfig);
  }

  var resumenItems = [
    // [etiqueta, fórmula]
    ['Total clientes CRM', '=' + fCounta + '(CRM!D:D)'],
    ['Clientes disponibles (Nuevo + sin asignar)', '=' + fCountifs + '(CRM!F:F' + sep + '"Nuevo"' + sep + 'CRM!W:W' + sep + '""' + ')'],
    ['Total Conectado', '=' + fCountif + '(CRM!F:F' + sep + '"Conectado"' + ')'],
    ['Total En curso', '=' + fCountif + '(CRM!F:F' + sep + '"En curso"' + ')'],
    ['Total Followup/Perfilado', '=' + fCountif + '(CRM!F:F' + sep + '"Perfilado"' + ')'],
    ['Total Abierto', '=' + fCountif + '(CRM!F:F' + sep + '"Abierto"' + ')'],
    ['Total Mal momento', '=' + fCountif + '(CRM!F:F' + sep + '"Mal momento"' + ')'],
    ['Total Not interest', '=' + fCountif + '(CRM!F:F' + sep + '"Not interest"' + ')'],
    ['Total agentes', '=' + fCountifs + '(ConfigAgentes!B2:B' + (ultimaFilaAgente + 1) + sep + 'ConfigAgentes!E2:E' + (ultimaFilaAgente + 1) + sep + '"Sí"' + ')'],
  ];

  var fila = 2;
  sh.getRange(fila, 1).setValue('RESUMEN CRM');
  sh.getRange(fila, 1).setFontWeight('bold');
  sh.getRange(fila, 1).setBackground('#d9ead3');
  sh.getRange(fila, 2).setValue('');
  fila++;

  for (var r = 0; r < resumenItems.length; r++) {
    var item = resumenItems[r];
    sh.getRange(fila, 1).setValue(item[0]);
    sh.getRange(fila, 1).setFontWeight('bold');
    sh.getRange(fila, 2).setFormula(item[1]);
    fila++;
  }

  SpreadsheetApp.flush();
}

/**
 * Obtiene el valor de una métrica del RESUMEN CRM desde la hoja Datos.
 * @param {string} etiqueta - Etiqueta de la métrica (ej: 'Clientes disponibles (Nuevo + sin asignar)')
 * @return {number} Valor numérico o 0 si no se encuentra
 */
function leerResumenCRM_(ss, etiqueta) {
  var sh = getHojaDatos_(ss);
  var last = sh.getLastRow();
  if (last < 2) return 0;

  var datos = sh.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < datos.length; i++) {
    if (str_(datos[i][0]) === etiqueta) {
      return parseInt(str_(datos[i][1]), 10) || 0;
    }
  }
  return 0;
}

/**
 * Obtiene la última fila con datos de agente en ConfigAgentes (para la fórmula de Total agentes).
 * Busca desde la fila 2 hasta encontrar una fila vacía en columna A.
 */
function obtenerUltimaFilaAgente(shConfig) {
  var last = shConfig.getLastRow();
  if (last < 2) return 1;
  var datos = shConfig.getRange(2, 1, last - 1, 1).getValues();
  for (var i = datos.length - 1; i >= 0; i--) {
    if (str_(datos[i][0]) && str_(datos[i][0]) !== 'TOTAL' && str_(datos[i][0]) !== 'RESUMEN CRM') {
      return i + 2;
    }
  }
  return 1;
}

/**
 * Menú: crea la hoja "Datos" con el RESUMEN CRM si no existe.
 * Ejecutar una sola vez si la hoja no aparece en la lista de pestañas.
 */
function crearHojaDatosMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var sh = getHojaDatos_(ss);
    ui.alert(
      '✅ Hoja "Datos" lista.\n\n' +
      'La hoja ya existe o se acaba de crear.\n\n' +
      'Para verla: haz clic derecho en cualquier pestaña de hoja ' +
      'y selecciona "Mostrar hoja" > "Datos".\n\n' +
      'Contiene el RESUMEN CRM con fórmulas nativas (total clientes, clientes disponibles, conteo por estado, etc.).'
    );
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'crearHojaDatosMenu', err, {}));
  }
}