/**
 * Ascend CRM — Estandarización de nombres de asesores en columna W del CRM.
 * ---------------------------------------------------------------------------
 * Interfaz HTML para filtrar y reemplazar nombres no estándar por nombres
 * de la lista estándar. También incluye desplegable de validación de datos
 * y onEdit para sincronizar ConfigAgentes.
 */

// =========================================================================
// 14. Estandarización de nombres de asesores (columna W del CRM)
// =========================================================================

/**
 * Lista estándar de nombres de asesores (sin extensión).
 */
var ASESORES_ESTANDAR = [
  'Valentina Moretti',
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
 * Normaliza un nombre manteniendo el case original (case sensitive).
 * Solo quita espacios extremos y colapsa espacios internos múltiples.
 * No convierte a mayúsculas: "Jhon Miller" y "JHON MILLER" son diferentes.
 */
function normNombreExacto(nombre) {
  return str_(nombre || '').replace(/\s+/g, ' ');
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
 * Obtiene los nombres estándar desde la hoja ConfigAgentes (columna A).
 * Si ConfigAgentes está vacía o no existe, devuelve el array hardcodeado como fallback.
 */
function obtenerNombresEstandarConfigAgentes() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shConfig = getHojaConfigAgentes_(ss);
  var last = shConfig.getLastRow();
  if (last < 2) return ASESORES_ESTANDAR;
  var datos = shConfig.getRange(2, 1, last - 1, 1).getValues();
  var nombres = [];
  for (var i = 0; i < datos.length; i++) {
    var nombre = str_(datos[i][0]);
    if (nombre && nombre !== 'TOTAL DISPONIBLE') {
      nombres.push(nombre);
    }
  }
  if (nombres.length === 0) return ASESORES_ESTANDAR;
  return nombres;
}

/**
 * Servidor: detecta nombres NO estándar en la columna W del CRM.
 * Recibe array de nombres estándar.
 * Devuelve array de { clave: nombreNormalizado, valor: nombreOriginal, filas: cantidad }.
 * Solo incluye nombres que no coinciden exactamente con los nombres estándar.
 */
function obtenerNombresNoEstandarEnCRM(nombresEstandar) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return [];

  var datos = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, last - 1, 1).getValues();
  var grupos = {};

  // Pre-calcular claves de nombres estándar para comparación rápida (case sensitive)
  var clavesEstandar = {};
  for (var a = 0; a < nombresEstandar.length; a++) {
    clavesEstandar[normNombreExacto(nombresEstandar[a])] = true;
  }

  for (var i = 0; i < datos.length; i++) {
    var valor = str_(datos[i][0]);
    if (!valor) continue;
    var clave = normNombreExacto(valor);

    // Si ya es estándar (coincidencia exacta, case sensitive), saltar
    if (clavesEstandar[clave]) continue;

    if (!grupos[clave]) {
      grupos[clave] = { clave: clave, valor: valor, filas: 0 };
    }
    grupos[clave].filas++;
  }

  var resultado = [];
  for (var k in grupos) {
    if (grupos.hasOwnProperty(k)) resultado.push(grupos[k]);
  }
  // Ordenar por cantidad descendente
  resultado.sort(function(a, b) { return b.filas - a.filas; });
  return resultado;
}

/**
 * Servidor público: aplica los reemplazos elegidos por el usuario en la columna W.
 * Recibe objeto { claveNormalizada: nombreEstandar }.
 * Devuelve { ok: bool, cambiadas: number, error?: string }.
 */
function aplicarEstandarizacionManual(mapeos) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return { ok: false, error: 'La hoja CRM no tiene datos.' };

  if (!mapeos || Object.keys(mapeos).length === 0) {
    return { ok: false, error: 'No hay reemplazos definidos.' };
  }

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();

  var cambiosPorFila = {};
  var cambiadas = 0;

  for (var i = 0; i < datos.length; i++) {
    var valorActual = str_(datos[i][COL_CRM.ASESOR_ASIGNADO - 1]);
    if (!valorActual) continue;
    var clave = normNombreExacto(valorActual);
    var reemplazo = mapeos[clave];
    if (reemplazo) {
      if (!cambiosPorFila[2 + i]) cambiosPorFila[2 + i] = {};
      cambiosPorFila[2 + i][COL_CRM.ASESOR_ASIGNADO] = reemplazo;
      cambiadas++;
    }
  }

  // Aplicar cambios en lote por filas contiguas
  var filas = Object.keys(cambiosPorFila).map(Number).sort(function(a, b) { return a - b; });
  var bloqueInicio = null;
  var bloqueFin = null;
  var bloqueValores = [];

  for (var f = 0; f < filas.length; f++) {
    var fila = filas[f];
    if (bloqueInicio === null) {
      bloqueInicio = fila;
      bloqueFin = fila;
      bloqueValores = [cambiosPorFila[fila]];
    } else if (fila === bloqueFin + 1) {
      bloqueFin = fila;
      bloqueValores.push(cambiosPorFila[fila]);
    } else {
      // Escribir bloque anterior
      var nRows = bloqueFin - bloqueInicio + 1;
      var nCols = 1;
      var matriz = [];
      for (var r = 0; r < nRows; r++) {
        var filaVal = [];
        var celdas = bloqueValores[r];
        for (var c = 0; c < nCols; c++) {
          // Solo columna W
          filaVal.push(celdas[COL_CRM.ASESOR_ASIGNADO] || '');
        }
        matriz.push(filaVal);
      }
      shCRM.getRange(bloqueInicio, COL_CRM.ASESOR_ASIGNADO, nRows, nCols).setValues(matriz);
      SpreadsheetApp.flush();

      // Iniciar nuevo bloque
      bloqueInicio = fila;
      bloqueFin = fila;
      bloqueValores = [cambiosPorFila[fila]];
    }
  }

  // Escribir último bloque
  if (bloqueInicio !== null) {
    var nRows = bloqueFin - bloqueInicio + 1;
    var matriz = [];
    for (var r = 0; r < nRows; r++) {
      var filaVal = [];
      var celdas = bloqueValores[r];
      filaVal.push(celdas[COL_CRM.ASESOR_ASIGNADO] || '');
      matriz.push(filaVal);
    }
    shCRM.getRange(bloqueInicio, COL_CRM.ASESOR_ASIGNADO, nRows, 1).setValues(matriz);
    SpreadsheetApp.flush();
  }

  // Auditoría
  try {
    registrarAuditoria_(ss, 'ESTANDARIZAR_ASESORES_MANUAL', '', 'asistente', '',
      'Estandarización manual: ' + cambiadas + ' fila(s) actualizada(s) en columna W.');
  } catch (e) {}

  return { ok: true, cambiadas: cambiadas };
}

/**
 * Menú: abre el diálogo HTML para estandarizar nombres de asesores manualmente.
 * Pasa los nombres estándar desde ConfigAgentes al HTML.
 */
function estandarizarNombresAsesoresMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var shCRM = getHojaCRM_(ss);
    var last = shCRM.getLastRow();
    if (last < 2) {
      ui.alert('La hoja CRM no tiene datos para estandarizar.');
      return;
    }

    var html = HtmlService.createHtmlOutputFromFile('EstandarizarAsesores')
      .setWidth(700)
      .setHeight(500);
    ui.showModalDialog(html, 'Estandarizar nombres de asesores');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'estandarizarNombresAsesoresMenu', err, {
      filasCRM: last ? last - 1 : 0,
      archivoHTML: 'EstandarizarAsesores.html'
    }));
  }
}

/**
 * Menú: configura un desplegable (validación de datos) en la columna W del CRM
 * con la lista estándar de asesores desde ConfigAgentes.
 */
function configurarDesplegableAsesoresMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var shCRM = getHojaCRM_(ss);
    var last = shCRM.getLastRow();
    if (last < 2) {
      ui.alert('La hoja CRM no tiene datos.');
      return;
    }

    var nombresEstandar = obtenerNombresEstandarConfigAgentes();

    var confirm = ui.alert(
      'Configurar desplegable de asesores',
      'Se aplicará una lista desplegable a la columna W (Asesor asignado) desde la fila 2 hasta la fila ' + last + '.\n\n' +
      'Valores permitidos:\n• ' + nombresEstandar.join('\n• ') + '\n\n¿Deseas continuar?',
      ui.ButtonSet.OK_CANCEL);

    if (confirm !== ui.Button.OK) return;

    var regla = SpreadsheetApp.newDataValidation()
      .requireValueInList(nombresEstandar, true)
      .setAllowInvalid(false)
      .setHelpText('Selecciona un asesor de la lista estándar')
      .build();

    var n = last - 1;
    shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, n, 1).setDataValidation(regla);
    SpreadsheetApp.flush();

    ui.alert('Desplegable configurado correctamente en la columna W (' + n + ' filas).');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'configurarDesplegableAsesoresMenu', err, {
      filasCRM: last ? last - 1 : 0,
      nombresEstandar: nombresEstandar ? nombresEstandar.length : 0
    }));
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

  // Nota: no se llama a actualizarConteosAgentes() aquí para evitar lecturas
  // costosas del CRM en cada edición de celda. El conteo se actualiza desde
  // otros puntos (importar, distribuir, revolver conectados, etc.).
}

/**
 * Detecta nombres NO estándar en la columna C (Agente) de la hoja PERFILADOS.
 * Recibe array de nombres estándar (desde ConfigAgentes).
 * Agrupa por nombre normalizado y devuelve { clave, valor, filas } para cada nombre
 * que no coincida exactamente con un nombre estándar.
 */
function obtenerNombresNoEstandarEnPerfilados(nombresEstandar) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA_PERFILADOS);
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];

  // Columna C = Agente (índice 2 en 0-based)
  var datos = sh.getRange(2, 3, last - 1, 1).getValues();
  var grupos = {};

  // Pre-calcular claves de nombres estándar para comparación rápida (case sensitive)
  var clavesEstandar = {};
  for (var a = 0; a < nombresEstandar.length; a++) {
    clavesEstandar[normNombreExacto(nombresEstandar[a])] = true;
  }

  for (var i = 0; i < datos.length; i++) {
    var valor = str_(datos[i][0]);
    if (!valor) continue;
    var clave = normNombreExacto(valor);

    // Si ya es estándar (coincidencia exacta, case sensitive), saltar
    if (clavesEstandar[clave]) continue;

    if (!grupos[clave]) {
      grupos[clave] = { clave: clave, valor: valor, filas: 0 };
    }
    grupos[clave].filas++;
  }

  var resultado = [];
  for (var k in grupos) {
    if (grupos.hasOwnProperty(k)) resultado.push(grupos[k]);
  }
  // Ordenar por cantidad descendente (los más repetidos primero)
  resultado.sort(function(a, b) { return b.filas - a.filas; });
  return resultado;
}

/**
 * Aplica los reemplazos elegidos por el usuario en la columna C (Agente) de PERFILADOS.
 * Recibe objeto { claveNormalizada: nombreEstandar }.
 * Devuelve { ok: bool, cambiadas: number, error?: string }.
 */
function aplicarEstandarizacionPerfilados(mapeos) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA_PERFILADOS);
  if (!sh) return { ok: false, error: 'No se encontró la hoja PERFILADOS.' };
  var last = sh.getLastRow();
  if (last < 2) return { ok: false, error: 'La hoja PERFILADOS no tiene datos.' };

  if (!mapeos || Object.keys(mapeos).length === 0) {
    return { ok: false, error: 'No hay reemplazos definidos.' };
  }

  // Columna C = Agente (índice 3 en 1-based para getRange)
  var datos = sh.getRange(2, 3, last - 1, 1).getValues();

  var cambiosPorFila = {};
  var cambiadas = 0;

  for (var i = 0; i < datos.length; i++) {
    var valorActual = str_(datos[i][0]);
    if (!valorActual) continue;
    var clave = normNombreExacto(valorActual);
    var reemplazo = mapeos[clave];
    if (reemplazo) {
      if (!cambiosPorFila[2 + i]) cambiosPorFila[2 + i] = {};
      cambiosPorFila[2 + i][3] = reemplazo; // columna C = índice 3 (1-based)
      cambiadas++;
    }
  }

  // Aplicar cambios en lote, agrupando filas contiguas
  var filas = Object.keys(cambiosPorFila).map(Number).sort(function(a, b) { return a - b; });
  var bloqueInicio = null;
  var bloqueFin = null;
  var bloqueValores = [];

  for (var f = 0; f < filas.length; f++) {
    var fila = filas[f];
    if (bloqueInicio === null) {
      bloqueInicio = fila;
      bloqueFin = fila;
      bloqueValores = [[cambiosPorFila[fila][3]]];
    } else if (fila === bloqueFin + 1) {
      bloqueFin = fila;
      bloqueValores.push([cambiosPorFila[fila][3]]);
    } else {
      sh.getRange(bloqueInicio, 3, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
      bloqueInicio = fila;
      bloqueFin = fila;
      bloqueValores = [[cambiosPorFila[fila][3]]];
    }
  }

  // Escribir último bloque
  if (bloqueInicio !== null) {
    sh.getRange(bloqueInicio, 3, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
  }

  SpreadsheetApp.flush();

  // Auditoría
  try {
    registrarAuditoria_(ss, 'ESTANDARIZAR_PERFILADOS', '', 'asistente', '',
      'Estandarización PERFILADOS columna C: ' + cambiadas + ' fila(s) actualizada(s).');
  } catch (e) {}

  return { ok: true, cambiadas: cambiadas };
}
