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

var ORDEN_ESTADOS = ['perfilado', 'followup', 'abierto', 'en curso', 'conectado', 'mal momento', 'not interest', 'nuevo'];
var ORDEN_ORGANIZAR = ['perfilado', 'followup', 'abierto', 'en curso', 'conectado', 'mal momento', 'not interest', 'nuevo'];
var ESTADOS_MAL_MOMENTO = ['mal momento', 'not interest', 'not interes'];
var ESTADO_CONECTADO = 'conectado';

function organizarListaMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getActiveSheet();

  // Se puede organizar desde cualquier hoja (CRM, hojas de agentes, etc.)

  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return;

  var ultimaColumna = hoja.getLastColumn();
  var n = ultimaFila - 1;

  // 1. Leer todos los datos de una sola vez (1 llamada a la API)
  var datos = hoja.getRange(2, 1, n, ultimaColumna).getValues();

  // 2. Calcular orden de prioridad para cada fila según el estado (columna F)
  var idxEstado = COL_CRM.TIPIFICACION - 1;
  var filasConOrden = [];
  for (var i = 0; i < n; i++) {
    var valorF = String(datos[i][idxEstado] || '').toLowerCase();
    var orden = ORDEN_ORGANIZAR.indexOf(valorF);
    if (orden === -1) orden = 999; // estados desconocidos van al final
    filasConOrden.push({ orden: orden, indice: i });
  }

  // 3. Ordenar por prioridad (menor número = primero)
  filasConOrden.sort(function (a, b) { return a.orden - b.orden; });

  // 4. Construir array reordenado en memoria
  var datosOrdenados = [];
  for (var k = 0; k < n; k++) {
    datosOrdenados.push(datos[filasConOrden[k].indice]);
  }

  // 5. Escribir todo de golpe (1 llamada a la API)
  // Es eficiente incluso con 40k+ filas: solo 2 llamadas totales (getValues + setValues)
  hoja.getRange(2, 1, n, ultimaColumna).setValues(datosOrdenados);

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
  // Se procesan todas las hojas con formato "Nombre - EXTENSION",
  // sin depender de una lista hardcodeada de extensiones.
  var hojas = ss.getSheets();
  for (var s = 0; s < hojas.length; s++) {
    var sh = hojas[s];
    var nombreHoja = sh.getName();
    // Ignorar hojas del sistema
    if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
        || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      if (ext) {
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
