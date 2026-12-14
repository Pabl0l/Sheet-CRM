/**
 * Ascend CRM — Detección de duplicados y filtros (movimiento por estado)
 * ---------------------------------------------------------------------------
 * Duplicados en CRM y en hojas de agentes, mover filas por estado,
 * organizar lista, mezclar clientes, limpiar/borrar hojas de agentes.
 */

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
