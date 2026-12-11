/**
 * Ascend CRM — Exportación de reportes y estandarización de asesores
 * ---------------------------------------------------------------------------
 * Exportación de reporte de gestión (CSV), estandarización de nombres de
 * asesores en columna W, desplegable de asesores, y onEdit de columna W.
 */

// =========================================================================
// 12. EXPORTACIÓN DE REPORTES DE GESTIÓN
// =========================================================================

function exportarReporteMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var shAuditoria = ss.getSheetByName(HOJA_AUDITORIA);
  var shCRM = getHojaCRM_(ss);
  var shAsignaciones = getHojaAsignaciones_(ss);

  var csv = '';
  csv += '=== ASCEND CRM - REPORTE DE GESTIÓN ===\n';
  csv += 'Fecha generada: ' + fechaISO() + '\n';
  csv += '----------------------------------------\n\n';

  // Métricas del CRM
  csv === '' ? '' : null;
  var lastCRM = shCRM.getLastRow();
  var totalClientes = 0;
  var porEstado = {};
  var porAgente = {};
  var sinAsignar = 0;

  if (lastCRM >= 2) {
    var ucol = shCRM.getLastColumn();
    var datos = shCRM.getRange(2, 1, lastCRM - 1, ucol).getValues();
    for (var i = 0; i < datos.length; i++) {
      var f = datos[i];
      var tipi = str_(f[COL_CRM.TIPIFICACION - 1]);
      var asesor = str_(f[COL_CRM.ASESOR_ASIGNADO - 1]);
      totalClientes++;
      porEstado[tipi] = (porEstado[tipi] || 0) + 1;
      if (!asesor) {
        sinAsignar++;
      } else {
        porAgente[asesor] = (porAgente[asesor] || 0) + 1;
      }
    }
  }

  csv += 'MÉTRICAS CRM\n';
  csv += 'Total clientes: ' + totalClientes + '\n';
  csv += 'Sin asignar: ' + sinAsignar + '\n\n';
  csv += 'Por estado:\n';
  ESTADOS_VALIDOS.forEach(function(e) {
    csv += '  ' + e + ': ' + (porEstado[e] || 0) + '\n';
  });
  csv += '\nPor agente:\n';
  var agentes = obtenerAgentesActivos_(ss);
  for (var a = 0; a < agentes.length; a++) {
    var clave = agentes[a].nombre + ' - ' + agentes[a].extension;
    csv += '  ' + agentes[a].nombre + ' (' + agentes[a].extension + '): ' + (porAgente[clave] || 0) + '\n';
  }
  csv += '\n----------------------------------------\n\n';

  // Auditoría
  csv === '' ? '' : null;
  csv === null ? '' : null;
  csv += 'AUDITORÍA (Últimas 500 entradas)\n';
  if (shAuditoria && shAuditoria.getLastRow() >= 2) {
    var lastAud = shAuditoria.getLastRow();
    var datosAud = shAuditoria.getRange(2, 1, lastAud - 1, 7).getValues();
    var inicio = Math.max(0, datosAud.length - 500);
    for (var i = inicio; i < datosAud.length; i++) {
      var f = datosAud[i];
      csv += str_(f[0]) + ' | ' + str_(f[1]) + ' | ' + str_(f[2]) + ' | ' +
             str_(f[3]) + ' | ' + str_(f[4]) + ' | ' + str_(f[5]) + ' | ' + str_(f[6]) + '\n';
    }
  } else {
    csv += '(sin entradas de auditoría)\n';
  }
  csv += '\n----------------------------------------\n\n';

  // Asignaciones
  csv += 'ASIGNACIONES\n';
  if (shAsignaciones && shAsignaciones.getLastRow() >= 2) {
    var lastAsig = shAsignaciones.getLastRow();
    var datosAsig = shAsignaciones.getRange(2, 1, lastAsig - 1, 7).getValues();
    for (var i = 0; i < datosAsig.length; i++) {
      var f = datosAsig[i];
      csv += str_(f[0]) + ' | ' + str_(f[1]) + ' | ' + str_(f[2]) + ' | ' +
             str_(f[3]) + ' | ' + str_(f[4]) + ' | ' + str_(f[5]) + ' | ' + str_(f[6]) + '\n';
    }
  } else {
    csv += '(sin asignaciones registradas)\n';
  }

  // Guardar CSV en Drive y devolver URL
  try {
    var nombreArchivo = 'Ascend CRM - Reporte ' + fechaISO().replace(/[:\s]/g, '_') + '.csv';
    var file = DriveApp.createFile(nombreArchivo, csv, MimeType.CSV);
    var url = file.getUrl();

    registrarAuditoria_(ss, 'EXPORTAR_REPORTE', '', 'asistente', '',
      'Reporte exportado: ' + nombreArchivo);

    var ui = SpreadsheetApp.getUi();
    var html = HtmlService.createHtmlOutput(
      '<h3>Reporte generado</h3>' +
      '<p>Se ha creado el archivo: <b>' + nombreArchivo + '</b></p>' +
      '<p><a href="' + url + '" target="_blank">Descargar reporte (CSV)</a></p>' +
      '<p>El archivo está en tu Google Drive.</p>' +
      '<button onclick="google.script.host.close()">Cerrar</button>'
    ).setWidth(450).setHeight(200);
    ui.showModalDialog(html, 'Reporte exportado');
  } catch (e) {
    ui.alert('Error al exportar reporte:\n' + e.toString());
  }
}

// =========================================================================
// 13. Estandarización de nombres de asesores (columna W del CRM)
// =========================================================================

/**
 * Lista estándar de nombres de asesores (sin extensión).
 */
var ASESORES_ESTANDAR = [
  'Valentina Morretti',
  'Sofia Williams',
  'Jhon Miller',
  'Jose Angel',
  'Paula Johns',
  'Oscar Benavides',
  'Johan Michelson',
  'Laura Zambrano',
  'Carlos Mendoza',
  'Sara Jimenez'
];

function normNombre(nombre) {
  return str_(nombre || '').replace(/\s+/g, ' ').toUpperCase();
}

/**
 * Convierte un nombre a Title Case: primera letra de cada palabra en mayúscula,
 * el resto en minúscula. Ej. "JHON MILLER" -> "Jhon Miller".
 */
function toTitleCase(nombre) {
  var v = str_(nombre || '').toLowerCase();
  return v.replace(/\b\w/g, function(c) { return c.toUpperCase(); });
}

/**
 * Estandariza los valores de la columna W (Asesor asignado) en la hoja CRM.
 * Solo deja el nombre completo, sin extensión.
 * Intenta coincidencias flexibles: "Jhon", "Miller", "JHON MILLER" -> "Jhon Miller".
 */
function estandarizarNombresAsesoresCRM_(ss) {
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return { corregidos: 0, noReconocidos: [], total: 0 };

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
  var cambios = [];
  var noReconocidos = [];
  var corregidos = 0;

  for (var i = 0; i < datos.length; i++) {
    var valorActual = str_(datos[i][COL_CRM.ASESOR_ASIGNADO - 1]);
    if (!valorActual) continue;

    var valorNorm = normNombre(valorActual);
    var asignado = null;

    // 1. Coincidencia exacta normalizada
    for (var a = 0; a < ASESORES_ESTANDAR.length; a++) {
      if (valorNorm === normNombre(ASESORES_ESTANDAR[a])) {
        asignado = ASESORES_ESTANDAR[a];
        break;
      }
    }

    // 2. Coincidencia parcial: el valor del CRM contiene el nombre estándar completo
    if (!asignado) {
      for (var a = 0; a < ASESORES_ESTANDAR.length; a++) {
        var stdNorm = normNombre(ASESORES_ESTANDAR[a]);
        if (valorNorm.indexOf(stdNorm) !== -1) {
          asignado = ASESORES_ESTANDAR[a];
          break;
        }
      }
    }

    // 3. Coincidencia por palabras: el valor del CRM tiene alguna palabra del nombre estándar
    if (!asignado) {
      var matches = [];
      for (var a = 0; a < ASESORES_ESTANDAR.length; a++) {
        var palabras = normNombre(ASESORES_ESTANDAR[a]).split(' ');
        var coincidencias = 0;
        for (var p = 0; p < palabras.length; p++) {
          if (palabras[p] && valorNorm.indexOf(palabras[p]) !== -1) {
            coincidencias++;
          }
        }
        if (coincidencias > 0) matches.push({ nombre: ASESORES_ESTANDAR[a], coincidencias: coincidencias, totalPalabras: palabras.length });
      }
      // Si solo un nombre estándar coincide con al menos una palabra, asignarlo
      if (matches.length === 1) {
        asignado = matches[0].nombre;
      } else if (matches.length > 1) {
        // Elegir el que tenga más coincidencias relativas
        var mejor = matches[0];
        for (var m = 1; m < matches.length; m++) {
          if (matches[m].coincidencias / matches[m].totalPalabras > mejor.coincidencias / mejor.totalPalabras) {
            mejor = matches[m];
          }
        }
        asignado = mejor.nombre;
      }
    }

    if (asignado && asignado !== valorActual) {
      cambios.push({ fila: 2 + i, desde: valorActual, hasta: asignado });
      corregidos++;
    } else if (!asignado) {
      noReconocidos.push({ fila: 2 + i, valor: valorActual });
    }
  }

  // Aplicar cambios en lote
  if (cambios.length > 0) {
    var filaInicio = cambios[0].fila;
    var filaFin = cambios[cambios.length - 1].fila;
    var n = filaFin - filaInicio + 1;
    var valoresW = shCRM.getRange(filaInicio, COL_CRM.ASESOR_ASIGNADO, n, 1).getValues();
    var idxCambios = {};
    for (var c = 0; c < cambios.length; c++) {
      idxCambios[cambios[c].fila] = cambios[c].hasta;
    }
    for (var r = 0; r < n; r++) {
      var filaReal = filaInicio + r;
      if (idxCambios[filaReal] !== undefined) {
        valoresW[r][0] = idxCambios[filaReal];
      }
    }
    shCRM.getRange(filaInicio, COL_CRM.ASESOR_ASIGNADO, n, 1).setValues(valoresW);
    SpreadsheetApp.flush();
  }

  return { corregidos: corregidos, noReconocidos: noReconocidos, total: last - 1 };
}

/**
 * Menú: estandariza los nombres de asesores en la columna W del CRM.
 */
function estandarizarNombresAsesoresMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) {
    ui.alert('La hoja CRM no tiene datos para estandarizar.');
    return;
  }

  var confirm = ui.alert(
    'Estandarizar nombres de asesores',
    'Esto revisará la columna W (Asesor asignado) de la hoja CRM y reemplazará\n' +
    'variaciones (ej. "Jhon", "Miller", "JHON MILLER") por el nombre estándar completo.\n\n' +
    'Nombres estándar:\n• ' + ASESORES_ESTANDAR.join('\n• ') + '\n\n¿Deseas continuar?',
    ui.ButtonSet.OK_CANCEL);

  if (confirm !== ui.Button.OK) return;

  var resultado = estandarizarNombresAsesoresCRM_(ss);
  var msg = 'Estandarización completada.\n\n';
  msg += 'Filas revisadas: ' + resultado.total + '\n';
  msg += 'Nombres corregidos: ' + resultado.corregidos + '\n';

  if (resultado.noReconocidos.length > 0) {
    msg += '\nNo reconocidos (se dejaron igual):\n';
    for (var i = 0; i < resultado.noReconocidos.length && i < 20; i++) {
      msg += '• Fila ' + resultado.noReconocidos[i].fila + ': "' + resultado.noReconocidos[i].valor + '"\n';
    }
    if (resultado.noReconocidos.length > 20) {
      msg += '... y ' + (resultado.noReconocidos.length - 20) + ' más.';
    }
  }

  ui.alert(msg);
}

/**
 * Menú: configura un desplegable (validación de datos) en la columna W del CRM
 * con la lista estándar de asesores.
 */
function configurarDesplegableAsesoresMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) {
    ui.alert('La hoja CRM no tiene datos.');
    return;
  }

  var confirm = ui.alert(
    'Configurar desplegable de asesores',
    'Se aplicará una lista desplegable a la columna W (Asesor asignado) desde la fila 2 hasta la fila ' + last + '.\n\n' +
    'Valores permitidos:\n• ' + ASESORES_ESTANDAR.join('\n• ') + '\n\n¿Deseas continuar?',
    ui.ButtonSet.OK_CANCEL);

  if (confirm !== ui.Button.OK) return;

  try {
    var regla = SpreadsheetApp.newDataValidation()
      .requireValueInList(ASESORES_ESTANDAR, true)
      .setAllowInvalid(false)
      .setHelpText('Selecciona un asesor de la lista estándar')
      .build();

    var n = last - 1;
    shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, n, 1).setDataValidation(regla);
    SpreadsheetApp.flush();

    ui.alert('Desplegable configurado correctamente en la columna W (' + n + ' filas).');
  } catch (e) {
    ui.alert('Error al configurar desplegable:\n' + e.toString());
  }
}

/**
 * onEdit: detecta cambios en la columna W (Asesor asignado) de la hoja CRM
 * y sincroniza automáticamente ConfigAgentes para que los nuevos agentes
 * aparezcan sin intervención manual.
 */
function onEditColumnaW(e) {
  if (!e) return;
  var ss = e.source;
  var sh = e.range.getSheet();
  if (sh.getName() !== HOJA_CRM) return;

  var col = e.range.getColumn();
  if (col !== COL_CRM.ASESOR_ASIGNADO) return;

  var valorNuevo = str_(e.value);
  if (!valorNuevo) return;

  // Sincronizar ConfigAgentes con el CRM (agrega agentes faltantes, actualiza conteos)
  try {
    actualizarConteosAgentes(ss);
  } catch (err) {
    // Silencioso: no interrumpir al usuario por una edición de celda
  }
}
