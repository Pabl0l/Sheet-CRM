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
    ['Nuevos Perú', '=' + fCountifs + '(CRM!F:F' + sep + '"Nuevo"' + sep + 'CRM!W:W' + sep + '""' + sep + 'CRM!E:E' + sep + '"Perú"' + ')'],
    ['Nuevos México', '=' + fCountifs + '(CRM!F:F' + sep + '"Nuevo"' + sep + 'CRM!W:W' + sep + '""' + sep + 'CRM!E:E' + sep + '"México"' + ')'],
    ['Nuevos Chile', '=' + fCountifs + '(CRM!F:F' + sep + '"Nuevo"' + sep + 'CRM!W:W' + sep + '""' + sep + 'CRM!E:E' + sep + '"Chile"' + ')'],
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
 * Agrega fórmulas de conteo por país a la hoja Datos si aún no existen.
 * Se llama para asegurar que las fórmulas COUNTIFS por país estén disponibles
 * en hojas Datos creadas antes de esta actualización.
 */
function asegurarFórmulasPaísesDatos_(sh) {
  var fCountifs = getFuncName_('COUNTIFS');
  var sep = getFormulaSep_();

  var last = sh.getLastRow();
  var etiquetasExistentes = {};
  if (last >= 2) {
    var datos = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < datos.length; i++) {
      etiquetasExistentes[str_(datos[i][0])] = true;
    }
  }

  var filasParaAgregar = [];
  if (!etiquetasExistentes['Nuevos Perú']) {
    filasParaAgregar.push(['Nuevos Perú', '=' + fCountifs + '(CRM!F:F' + sep + '"Nuevo"' + sep + 'CRM!W:W' + sep + '""' + sep + 'CRM!E:E' + sep + '"Perú"' + ')']);
  }
  if (!etiquetasExistentes['Nuevos México']) {
    filasParaAgregar.push(['Nuevos México', '=' + fCountifs + '(CRM!F:F' + sep + '"Nuevo"' + sep + 'CRM!W:W' + sep + '""' + sep + 'CRM!E:E' + sep + '"México"' + ')']);
  }
  if (!etiquetasExistentes['Nuevos Chile']) {
    filasParaAgregar.push(['Nuevos Chile', '=' + fCountifs + '(CRM!F:F' + sep + '"Nuevo"' + sep + 'CRM!W:W' + sep + '""' + sep + 'CRM!E:E' + sep + '"Chile"' + ')']);
  }

  if (filasParaAgregar.length > 0) {
    var filaInicio = last + 1;
    sh.getRange(filaInicio, 1, filasParaAgregar.length, 2).setValues(filasParaAgregar);
    SpreadsheetApp.flush();
  }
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

/**
 * Obtiene datos estadísticos para el diálogo Estadísticas.
 * Lee de la hoja "Datos" (RESUMEN CRM) y de "ConfigAgentes" (detalle por agente).
 * Devuelve { resumen: {...}, agentes: [...] }.
 */
function obtenerDatosEstadisticas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var resumen = {
    totalClientes: 0,
    disponibles: 0,
    conectado: 0,
    encurso: 0,
    perfilado: 0,
    abierto: 0,
    malMomento: 0,
    notInterest: 0,
    totalAgentes: 0,
    peru: 0,
    mexico: 0,
    chile: 0,
    otros: 0
  };

  // --- Leer hoja "Datos" (RESUMEN CRM) ---
  var shDatos = ss.getSheetByName(HOJA_DATOS);
  if (shDatos) {
    var lastDatos = shDatos.getLastRow();
    if (lastDatos >= 2) {
      var datosDatos = shDatos.getRange(2, 1, lastDatos - 1, 2).getValues();
      for (var i = 0; i < datosDatos.length; i++) {
        var etiqueta = str_(datosDatos[i][0]);
        var valor = parseInt(str_(datosDatos[i][1]), 10) || 0;
        switch (etiqueta) {
          case 'Total clientes CRM': resumen.totalClientes = valor; break;
          case 'Clientes disponibles (Nuevo + sin asignar)': resumen.disponibles = valor; break;
          case 'Total Conectado': resumen.conectado = valor; break;
          case 'Total En curso': resumen.encurso = valor; break;
          case 'Total Followup/Perfilado': resumen.perfilado = valor; break;
          case 'Total Abierto': resumen.abierto = valor; break;
          case 'Total Mal momento': resumen.malMomento = valor; break;
          case 'Total Not interest': resumen.notInterest = valor; break;
          case 'Total agentes': resumen.totalAgentes = valor; break;
        }
      }
    }
  }

  // --- Leer hoja "ConfigAgentes" (detalle por agente) ---
  var agentes = [];
  var shConfig = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  if (shConfig) {
    var lastConfig = shConfig.getLastRow();
    if (lastConfig >= 2) {
      var datosConfig = shConfig.getRange(2, 1, lastConfig - 1, 17).getValues();
      for (var r = 0; r < datosConfig.length; r++) {
        var f = datosConfig[r];
        var nombre = str_(f[0]);
        if (!nombre || nombre === 'TOTAL') continue; // saltar encabezados vacíos y fila TOTAL

        var activoStr = str_(f[4]);
        var activo = (activoStr.toLowerCase() === 'sí' || activoStr.toLowerCase() === 'si' ||
                      activoStr.toLowerCase() === 'yes' || activoStr === '1' || activoStr.toLowerCase() === 'true');

        agentes.push({
          nombre: nombre,
          extension: str_(f[1]),
          oficina: str_(f[2]),
          activo: activo,
          total: parseInt(f[5], 10) || 0,
          nuevo: parseInt(f[6], 10) || 0,
          conectado: parseInt(f[7], 10) || 0,
          encurso: parseInt(f[8], 10) || 0,
          abierto: parseInt(f[9], 10) || 0,
          malMomento: parseInt(f[10], 10) || 0,
          notInterest: parseInt(f[11], 10) || 0,
          perfilado: parseInt(f[12], 10) || 0,
          peru: parseInt(f[13], 10) || 0,
          mexico: parseInt(f[14], 10) || 0,
          chile: parseInt(f[15], 10) || 0,
          otros: parseInt(f[16], 10) || 0
        });
      }
    }
  }

  return { resumen: resumen, agentes: agentes, clientes: obtenerClientesCRM() };
}

/**
 * Obtiene clientes del CRM con teléfono, país, estado y asesor asignado.
 * Lee columnas D (Numero), E (Pais), F (Tipificacion), W (Asesor asignado).
 * Devuelve array de objetos { numero, pais, estado, asesor }.
 */
function obtenerClientesCRM() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = ss.getSheetByName(HOJA_CRM);
  var clientes = [];
  if (!shCRM) return clientes;

  var last = shCRM.getLastRow();
  if (last < 2) return clientes;

  var datos = shCRM.getRange(2, COL_CRM.NUMERO, last - 1, COL_CRM.ASESOR_ASIGNADO - COL_CRM.NUMERO + 1).getValues();
  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    var numero = str_(f[0]);
    if (!numero) continue;

    clientes.push({
      numero: numero,
      pais: str_(f[1]),
      estado: str_(f[2]),
      asesor: str_(f[3])
    });
  }
  return clientes;
}

/**
 * Menú: abre el diálogo de Estadísticas CRM.
 * Muestra datos de la hoja "Datos" y "ConfigAgentes" con gráficos.
 */
function estadisticasMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var html = HtmlService.createHtmlOutputFromFile('Estadisticas')
      .setWidth(1100)
      .setHeight(700);
    ui.showModalDialog(html, 'Estadísticas CRM');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'estadisticasMenu', err, {
      archivoHTML: 'Estadisticas.html'
    }));
  }
}