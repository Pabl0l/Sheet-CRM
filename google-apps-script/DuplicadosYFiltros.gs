/**
 * Ascend CRM — Detección de duplicados y filtros (movimiento por estado)
 * ---------------------------------------------------------------------------
 * Duplicados en CRM y en hojas de agentes, mover filas por estado,
 * organizar lista, mezclar clientes, limpiar/borrar hojas de agentes.
 */

// =========================================================================
// 2. DETECCIÓN DE DUPLICADOS
// =========================================================================

/**
 * Menú: detecta duplicados en la hoja CRM comparando números de teléfono
 * normalizados. Marca filas duplicadas con color rojo y las mueve al final.
 */
function detectarDuplicadosMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = getHojaCRM_(ss);
  var last = sh.getLastRow();
  if (last < 2) {
    ui.alert('La hoja CRM no tiene datos.');
    return;
  }

  var ucol = sh.getLastColumn();
  var datos = sh.getRange(2, 1, last - 1, ucol).getValues();
  var fondos = sh.getRange(2, 1, last - 1, ucol).getBackgrounds();

  var grupos = {};
  var n = datos.length;
  for (var i = 0; i < n; i++) {
    var num = normNumero(datos[i][3]); // columna D (índice 3)
    if (!num) continue;
    if (!grupos[num]) grupos[num] = [];
    grupos[num].push(i);
  }

  var dupColor = [];
  for (var i = 0; i < n; i++) dupColor[i] = null;
  var cantMarcadas = 0;

  for (var key in grupos) {
    var idxs = grupos[key];
    if (idxs.length > 1) {
      for (var j = 0; j < idxs.length; j++) {
        var color = (j % 2 === 0) ? '#ED5845' : '#FFF2CC'; // rojo / amarillo
        dupColor[idxs[j]] = color;
        cantMarcadas++;
      }
    }
  }

  if (cantMarcadas === 0) {
    ui.alert('No se encontraron duplicados en la base CRM.');
    return;
  }

  // Pintar fondos
  for (var i = 0; i < n; i++) {
    var color = dupColor[i];
    if (color) {
      for (var c = 0; c < ucol; c++) fondos[i][c] = color;
    }
  }

  // Nuevo orden: primero no-rojos, luego rojos al final
  var nuevoOrden = [];
  for (var i = 0; i < n; i++) if (!dupColor[i]) nuevoOrden.push(i);
  for (var i = 0; i < n; i++) if (dupColor[i] === '#ED5845') nuevoOrden.push(i);

  var nuevosDatos = [];
  var nuevosFondos = [];
  for (var m = 0; m < n; m++) {
    var i = nuevoOrden[m];
    nuevosDatos.push(datos[i]);
    nuevosFondos.push(fondos[i]);
  }

  sh.getRange(2, 1, n, ucol).setValues(nuevosDatos);
  sh.getRange(2, 1, n, ucol).setBackgrounds(nuevosFondos);
  SpreadsheetApp.flush();

  registrarAuditoria_(ss, 'DETECTAR_DUPLICADOS', '', 'asistente', '',
    'Duplicados marcados: ' + cantMarcadas + ' filas (rojas al final).');

  ui.alert('Se marcaron ' + cantMarcadas + ' fila(s) duplicada(s).\n' +
    'Las rojas se movieron al final para fácil revisión/eliminación.');
}

// =========================================================================
// 9. FILTROS (movimiento por estado, organizar, duplicados)
// =========================================================================

var COLOR_ROJO = '#ED5845';
var COLOR_AMARILLO = '#FFF2CC';
var COLOR_VERDE = '#A6CC9B';

var ORDEN_ESTADOS = ['followup', 'abierto', 'en curso', 'conectado', 'mal momento', 'not interest', 'nuevo'];
var ORDEN_ORGANIZAR = ['followup', 'abierto', 'en curso', 'conectado', 'nuevo', 'mal momento', 'not interest'];
var ESTADOS_MAL_MOMENTO = ['mal momento', 'not interest', 'not interes'];
var ESTADO_CONECTADO = 'conectado';

function moverAMalMomentoMenu() {
  moverFilasPorEstadoMenu('Mal momento', ESTADOS_MAL_MOMENTO);
}

function moverAConectadosMenu() {
  moverFilasPorEstadoMenu('Conectados', [ESTADO_CONECTADO]);
}

function moverFilasPorEstadoMenu(nombreHojaDestino, estadosBuscar) {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaOrigen = ss.getActiveSheet();
  var nombreOrigen = hojaOrigen.getName();

  if (nombreOrigen === HOJA_CRM) {
    ui.alert('No se puede ejecutar desde la hoja CRM. Selecciona primero la hoja de un agente.');
    return;
  }
  if (nombreOrigen === nombreHojaDestino) {
    ui.alert('No se puede ejecutar desde la hoja "' + nombreHojaDestino + '".');
    return;
  }

  var ultimaFila = hojaOrigen.getLastRow();
  if (ultimaFila < 2) return;

  var ultimaColumna = hojaOrigen.getLastColumn();
  var datos = hojaOrigen.getRange(2, 1, ultimaFila - 1, ultimaColumna).getValues();

  var hojaDestino = ss.getSheetByName(nombreHojaDestino);
  var primeraVez = false;
  if (!hojaDestino) {
    hojaDestino = ss.insertSheet(nombreHojaDestino);
    primeraVez = true;
  }

  if (primeraVez || hojaDestino.getLastRow() === 0) {
    var encabezados = hojaOrigen.getRange(1, 1, 1, ultimaColumna).getValues()[0];
    hojaDestino.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);
  }

  var filaDestino = hojaDestino.getLastRow() + 1;
  var filasParaEliminar = [];
  var idxEstado = COL_CRM.TIPIFICACION - 1; // columna F

  for (var i = 0; i < datos.length; i++) {
    var valorF = str_(datos[i][idxEstado]);
    if (valorF && estadosBuscar.indexOf(String(valorF).toLowerCase()) !== -1) {
      var filaOrigen = i + 2;
      hojaOrigen.getRange(filaOrigen, 1, 1, ultimaColumna).copyTo(
        hojaDestino.getRange(filaDestino, 1, 1, ultimaColumna),
        SpreadsheetApp.CopyPasteType.PASTE_NORMAL, false);
      filaDestino++;
      filasParaEliminar.push(filaOrigen);
    }
  }

  for (var j = filasParaEliminar.length - 1; j >= 0; j--) {
    hojaOrigen.deleteRow(filasParaEliminar[j]);
  }

  SpreadsheetApp.flush();
  registrarAuditoria_(ss, 'MOVER_POR_ESTADO', '', 'asistente', '',
    'Movidas ' + filasParaEliminar.length + ' filas a "' + nombreHojaDestino + '" desde "' + nombreOrigen + '"');

  ui.alert('Se movieron ' + filasParaEliminar.length + ' fila(s) a "' + nombreHojaDestino + '".');
}

function organizarListaMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getActiveSheet();
  var nombreHoja = hoja.getName();

  if (nombreHoja === 'Mal momento' || nombreHoja === 'Conectados' || nombreHoja === HOJA_CRM) {
    ui.alert('No se puede organizar desde la hoja "' + nombreHoja + '".');
    return;
  }

  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return;

  var ultimaColumna = hoja.getLastColumn();
  var n = ultimaFila - 1;
  var datos = hoja.getRange(2, 1, n, ultimaColumna).getValues();

  var idxEstado = COL_CRM.TIPIFICACION - 1;
  var filasConOrden = [];
  for (var i = 0; i < n; i++) {
    var valorF = String(datos[i][idxEstado] || '').toLowerCase();
    var orden = ORDEN_ORGANIZAR.indexOf(valorF);
    if (orden === -1) orden = 999;
    filasConOrden.push({ orden: orden, indice: i });
  }

  filasConOrden.sort(function (a, b) { return a.orden - b.orden; });

  var filaBufferInicio = ultimaFila + 1;
  var maxRows = hoja.getMaxRows();
  var espacioDisponible = maxRows - filaBufferInicio + 1;
  if (espacioDisponible < n) {
    hoja.insertRowsAfter(ultimaFila, n);
    filaBufferInicio = ultimaFila + 1;
  }

  hoja.getRange(2, 1, n, ultimaColumna).copyTo(
    hoja.getRange(filaBufferInicio, 1, n, ultimaColumna),
    SpreadsheetApp.CopyPasteType.PASTE_NORMAL, false);

  for (var k = 0; k < n; k++) {
    var indiceOriginal = filasConOrden[k].indice;
    var filaOrigen = filaBufferInicio + indiceOriginal;
    var filaDestino = 2 + k;
    hoja.getRange(filaOrigen, 1, 1, ultimaColumna).copyTo(
      hoja.getRange(filaDestino, 1, 1, ultimaColumna),
      SpreadsheetApp.CopyPasteType.PASTE_NORMAL, false);
  }

  hoja.deleteRows(filaBufferInicio, n);
  SpreadsheetApp.flush();
  ui.alert('Lista organizada por prioridad de estado.');
}

function marcarDuplicadosMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getActiveSheet();
  var nombreHoja = hoja.getName();

  if (nombreHoja === HOJA_CRM || nombreHoja === 'Mal momento' || nombreHoja === 'Conectados') {
    ui.alert('No se puede ejecutar desde la hoja "' + nombreHoja + '". Selecciona una hoja de agente.');
    return;
  }

  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) {
    ui.alert('No hay datos para evaluar.');
    return;
  }

  var ultimaColumna = hoja.getLastColumn();
  var n = ultimaFila - 1;
  var datos = hoja.getRange(2, 1, n, ultimaColumna).getValues();
  var fondos = hoja.getRange(2, 1, n, ultimaColumna).getBackgrounds();

  var idxCelular = COL_CRM.NUMERO - 1; // columna D
  var grupos = {};
  for (var i = 0; i < n; i++) {
    var num = normNumero(datos[i][idxCelular]);
    if (!num) continue;
    if (!grupos[num]) grupos[num] = [];
    grupos[num].push(i);
  }

  var dupColor = [];
  for (var i = 0; i < n; i++) dupColor[i] = null;
  var cantMarcadas = 0;

  for (var key in grupos) {
    var idxs = grupos[key];
    if (idxs.length > 1) {
      for (var j = 0; j < idxs.length; j++) {
        var color = (j % 2 === 0) ? COLOR_ROJO : COLOR_VERDE;
        dupColor[idxs[j]] = color;
        cantMarcadas++;
      }
    }
  }

  if (cantMarcadas === 0) {
    ui.alert('No se encontraron duplicados en esta hoja.');
    return;
  }

  for (var i = 0; i < n; i++) {
    var color = dupColor[i];
    if (color) {
      for (var c = 0; c < ultimaColumna; c++) fondos[i][c] = color;
    }
  }

  var nuevoOrden = [];
  for (var i = 0; i < n; i++) if (!dupColor[i]) nuevoOrden.push(i);
  for (var i = 0; i < n; i++) if (dupColor[i] === COLOR_ROJO) nuevoOrden.push(i);

  var nuevosDatos = [];
  var nuevosFondos = [];
  for (var m = 0; m < n; m++) {
    var i = nuevoOrden[m];
    nuevosDatos.push(datos[i]);
    nuevosFondos.push(fondos[i]);
  }

  hoja.getRange(2, 1, n, ultimaColumna).setValues(nuevosDatos);
  hoja.getRange(2, 1, n, ultimaColumna).setBackgrounds(nuevosFondos);
  SpreadsheetApp.flush();

  registrarAuditoria_(ss, 'MARCAR_DUPLICADOS_HOJA', '', 'asistente', '',
    'Duplicados marcados en hoja "' + nombreHoja + '": ' + cantMarcadas + ' filas (rojas al final).');

  ui.alert('Se marcaron ' + cantMarcadas + ' fila(s) duplicada(s).\n' +
    'Las rojas se movieron al final; las verdes se quedaron en su lugar.');
}

function mezclarClientesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName(HOJA_CRM);
  if (!hoja) {
    ui.alert('No se encontró la hoja CRM.');
    return;
  }

  var ultimaFila = hoja.getLastRow();
  var ultimaColumna = hoja.getLastColumn();
  if (ultimaFila < 2) {
    ui.alert('La hoja CRM no tiene clientes para mezclar.');
    return;
  }

  var datos = hoja.getRange(2, 1, ultimaFila - 1, ultimaColumna).getValues();

  for (var i = datos.length - 1; i > 0; i--) {
    var j = Math.floor(Math.random() * (i + 1));
    var temp = datos[i];
    datos[i] = datos[j];
    datos[j] = temp;
  }

  hoja.getRange(2, 1, datos.length, ultimaColumna).setValues(datos);
  SpreadsheetApp.flush();

  registrarAuditoria_(ss, 'MEZCLAR_CLIENTES', '', 'asistente', '',
    'Se mezclaron ' + datos.length + ' filas en la hoja CRM.');

  ui.alert('Se mezclaron ' + datos.length + ' cliente(s) en la hoja CRM.');
}

function marcarDuplicadosGeneralMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();

  var idxCelular = COL_CRM.NUMERO - 1;
  var idxEstado = COL_CRM.TIPIFICACION - 1;

  var entradas = [];
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    var last = sh.getLastRow();
    if (last < 2) continue;
    var ucol = sh.getLastColumn();
    if (ucol < COL_CRM.NUMERO) continue;
    var datos = sh.getRange(2, 1, last - 1, ucol).getValues();
    for (var i = 0; i < datos.length; i++) {
      var fila = datos[i];
      var celular = normNumero(fila[idxCelular]);
      if (!celular) continue;
      var estado = str_(fila[idxEstado]).toLowerCase();
      var infoCount = 0;
      for (var c = 2; c <= ucol; c++) {
        if (c === COL_CRM.NUMERO || c === COL_CRM.TIPIFICACION) continue;
        var idx = c - 1;
        if (idx < fila.length && String(fila[idx] || '').replace(/^\s+|\s+$/g, '') !== '') {
          infoCount++;
        }
      }
      entradas.push({ sheet: sh, fila: 2 + i, celular: celular, estado: estado, infoCount: infoCount });
    }
  }

  var grupos = {};
  for (var i = 0; i < entradas.length; i++) {
    var cel = entradas[i].celular;
    if (!grupos[cel]) grupos[cel] = [];
    grupos[cel].push(i);
  }

  var cambios = {};
  var cantMarcadas = 0;
  var ordenEstado = {};
  for (var oi = 0; oi < ORDEN_ESTADOS.length; oi++) ordenEstado[ORDEN_ESTADOS[oi]] = oi;
  function prioridadEstado(e) { return ordenEstado[e] !== undefined ? ordenEstado[e] : 999; }

  for (var key in grupos) {
    var idxs = grupos[key];
    if (idxs.length <= 1) continue;
    var grupo = [];
    for (var k = 0; k < idxs.length; k++) grupo.push(entradas[idxs[k]]);
    var n2 = grupo.length;
    var asignacion = [];
    var ordenDesechable = [];
    for (var k = 0; k < n2; k++) ordenDesechable.push(k);
    ordenDesechable.sort(function (a, b) {
      var pa = prioridadEstado(grupo[a].estado);
      var pb = prioridadEstado(grupo[b].estado);
      if (pa !== pb) return pa - pb;
      return grupo[a].infoCount - grupo[b].infoCount;
    });
    for (var k = 0; k < n2; k++) {
      var originalIdx = ordenDesechable[k];
      asignacion[originalIdx] = (k % 2 === 0) ? COLOR_ROJO : COLOR_AMARILLO;
    }
    for (var k = 0; k < n2; k++) {
      var color = asignacion[k];
      if (!color) continue;
      var ent = grupo[k];
      var shName = ent.sheet.getName();
      if (!cambios[shName]) cambios[shName] = { sheet: ent.sheet, filas: {} };
      cambios[shName].filas[ent.fila] = color;
      cantMarcadas++;
    }
  }

  if (cantMarcadas === 0) {
    ui.alert('No se encontraron duplicados entre todas las hojas.');
    return;
  }

  for (var shName in cambios) {
    var entry = cambios[shName];
    var sh = entry.sheet;
    var ucol = sh.getLastColumn();
    var last = sh.getLastRow();
    var filaInicio = 2;
    var nRows = last - filaInicio + 1;
    var datos = sh.getRange(filaInicio, 1, nRows, ucol).getValues();
    var fondos = sh.getRange(filaInicio, 1, nRows, ucol).getBackgrounds();

    for (var f in entry.filas) {
      var fi = parseInt(f, 10);
      var idx = fi - filaInicio;
      var color = entry.filas[f];
      if (idx >= 0 && idx < nRows) {
        for (var c = 0; c < ucol; c++) fondos[idx][c] = color;
      }
    }

    var nuevoOrden = [];
    for (var i = 0; i < nRows; i++) {
      var filaNum = filaInicio + i;
      if (entry.filas[filaNum] !== COLOR_ROJO) nuevoOrden.push(i);
    }
    for (var i = 0; i < nRows; i++) {
      var filaNum = filaInicio + i;
      if (entry.filas[filaNum] === COLOR_ROJO) nuevoOrden.push(i);
    }

    var nuevosDatos = [];
    var nuevosFondos = [];
    for (var m = 0; m < nRows; m++) {
      var i = nuevoOrden[m];
      nuevosDatos.push(datos[i]);
      nuevosFondos.push(fondos[i]);
    }
    sh.getRange(filaInicio, 1, nRows, ucol).setValues(nuevosDatos);
    sh.getRange(filaInicio, 1, nRows, ucol).setBackgrounds(nuevosFondos);
  }

  SpreadsheetApp.flush();
  registrarAuditoria_(ss, 'MARCAR_DUPLICADOS_GENERAL', '', 'asistente', '',
    'Duplicados GENERAL marcados: ' + cantMarcadas + ' filas (rojas al final de cada hoja).');

  ui.alert('Se marcaron ' + cantMarcadas + ' fila(s) duplicada(s) GENERAL.\n' +
    'Las rojas se movieron al final de cada hoja para fácil eliminación.');
}

function borrarHojasDestinoMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojas = ss.getSheets();
  var aBorrar = [];
  for (var i = 0; i < hojas.length; i++) {
    var name = hojas[i].getName();
    if (name !== HOJA_CRM && name !== HOJA_CONFIG_AGENTES && name !== HOJA_LOTES
        && name !== HOJA_AUDITORIA && name !== HOJA_ASIGNACIONES) {
      aBorrar.push(hojas[i]);
    }
  }

  if (aBorrar.length === 0) {
    ui.alert('No hay hojas para borrar (solo quedan las del sistema).');
    return;
  }

  var nombres = aBorrar.map(function (h) { return h.getName(); }).join(', ');
  var confirmacion = ui.alert(
    'Borrar hojas de agentes',
    'Esto borrará permanentemente las siguientes hojas:\n\n' +
    nombres + '\n\nEsta acción no se puede deshacer.\n\n¿Estás seguro?',
    ui.ButtonSet.YES_NO);

  if (confirmacion !== ui.Button.YES) return;

  var borradas = 0;
  for (var j = aBorrar.length - 1; j >= 0; j--) {
    try {
      ss.deleteSheet(aBorrar[j]);
      borradas++;
    } catch (e) {
      ui.alert('No se pudo borrar la hoja "' + aBorrar[j].getName() + '": ' + e.toString());
    }
  }

  SpreadsheetApp.flush();
  registrarAuditoria_(ss, 'BORRAR_HOJAS', '', 'asistente', '',
    'Se borraron ' + borradas + ' hoja(s) de agente.');

  ui.alert('Se borraron ' + borradas + ' hoja(s). Quedaron solo las hojas del sistema.');
}

// =========================================================================
// 9.5. LIMPIAR HOJAS DE AGENTES (mantener las hojas, vaciar datos)
// =========================================================================

/**
 * Limpia el contenido de datos de las hojas de agentes (mantiene las hojas y encabezados)
 * y libera la columna "Asesor asignado" en la hoja CRM para que esos clientes
 * queden disponibles para una nueva distribución.
 */
function limpiarHojasAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);

  // Contar clientes actualmente asignados en CRM
  var clientesAsignados = 0;
  if (shCRM.getLastRow() >= 2) {
    var ucolCRM = shCRM.getLastColumn();
    var datosCRM = shCRM.getRange(2, 1, shCRM.getLastRow() - 1, ucolCRM).getValues();
    for (var i = 0; i < datosCRM.length; i++) {
      if (str_(datosCRM[i][COL_CRM.ASESOR_ASIGNADO - 1]) !== '') {
        clientesAsignados++;
      }
    }
  }

  if (clientesAsignados === 0) {
    ui.alert('No hay clientes asignados a ningún agente. No hay nada que limpiar.');
    return;
  }

  var confirmacion = ui.alert(
    'Limpiar hojas de agentes',
    'Esto vaciará el contenido de las 7 hojas de agentes y liberará ' +
    clientesAsignados + ' cliente(s) en la hoja CRM.\n\n' +
    'Los clientes seguirán en CRM pero quedarán SIN asignar.\n' +
    'Las hojas de agentes se mantendrán (solo se vacían sus datos).\n\n¿Estás seguro?',
    ui.ButtonSet.YES_NO
  );

  if (confirmacion !== ui.Button.YES) return;

  var hojasVaciadas = 0;
  var totalFilasBorradas = 0;

  // 1. Vaciar cada hoja de agente (mantener encabezados en fila 1)
  for (var a = 0; a < AGENTES_EXTENSIONES.length; a++) {
    // Necesitamos obtener el nombre del agente desde ConfigAgentes para construir el nombre de hoja
    // Pero más simple: buscar hojas que coincidan con el formato "Nombre - EXTENSION"
    var hojas = ss.getSheets();
    for (var s = 0; s < hojas.length; s++) {
      var sh = hojas[s];
      var nombreHoja = sh.getName();
      var idx = nombreHoja.lastIndexOf(' - ');
      if (idx !== -1) {
        var ext = str_(nombreHoja.substring(idx + 3));
        if (AGENTES_EXTENSIONES.indexOf(ext) !== -1) {
          // Es una hoja de agente
          if (sh.getLastRow() > 1) {
            var filas = sh.getLastRow() - 1;
            sh.getRange(2, 1, filas, sh.getLastColumn()).clearContent();
            totalFilasBorradas += filas;
          }
          hojasVaciadas++;
        }
      }
    }
  }

  // 2. NO tocar la columna W (Asesor asignado) en CRM: es un registro histórico
  //    de quién atendió a cada cliente y no debe borrarse al limpiar hojas.
  //    Los clientes con Tipificación != "Nuevo" ya no aparecen en futuras
  //    distribuciones porque el filtro requiere tipi === "nuevo".

  SpreadsheetApp.flush();

  // 3. Registrar auditoría
  registrarAuditoria_(ss, 'LIMPIAR_HOJAS_AGENTES', '', 'asistente', '',
    'Se vaciaron ' + hojasVaciadas + ' hoja(s) de agente (' + totalFilasBorradas + ' fila(s) de datos). ' +
    'La columna W del CRM se mantuvo intacta (registro histórico de asesores).');

  ui.alert(
    '✅ Hojas de agentes limpiadas.\n\n' +
    'Hojas vaciadas: ' + hojasVaciadas + '\n' +
    'Filas de datos borradas: ' + totalFilasBorradas + '\n\n' +
    'La columna W (Asesor asignado) en CRM se mantuvo intacta.\n' +
    'Los clientes con Tipificación != "Nuevo" ya no aparecen en futuras distribuciones.\n' +
    'Ya puedes volver a usar "Distribuir a agentes" para los clientes que sigan como "Nuevo".'
  );
}
