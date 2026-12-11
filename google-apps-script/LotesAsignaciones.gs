/**
 * Ascend CRM — Lotes y Asignaciones
 * ---------------------------------------------------------------------------
 * Hoja Lotes (registro de cargas) y hoja Asignaciones (historial).
 */

// =========================================================================
// Lotes
// =========================================================================

function getHojaLotes_(ss) {
  var sh = ss.getSheetByName(HOJA_LOTES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_LOTES);
    sh.hideSheet();
    sh.getRange(1, 1, 1, 7).setValues([[
      'LoteID', 'Fecha', 'Archivo Origen', 'Registros Leídos', 'Registros Nuevos',
      'Duplicados', 'Estado'
    ]]);
  }
  return sh;
}

function registrarLote_(ss, loteId, archivoOrigen, registrosLeidos, registrosNuevos, duplicados, estado) {
  var sh = getHojaLotes_(ss);
  var fila = sh.getLastRow() + 1;
  sh.getRange(fila, 1).setValue(loteId);
  sh.getRange(fila, 2).setValue(fechaISO());
  sh.getRange(fila, 3).setValue(archivoOrigen);
  sh.getRange(fila, 4).setValue(registrosLeidos);
  sh.getRange(fila, 5).setValue(registrosNuevos);
  sh.getRange(fila, 6).setValue(duplicados);
  sh.getRange(fila, 7).setValue(estado);
  SpreadsheetApp.flush();
}

// =========================================================================
// Asignaciones (historial)
// =========================================================================

function getHojaAsignaciones_(ss) {
  var sh = ss.getSheetByName(HOJA_ASIGNACIONES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_ASIGNACIONES);
    sh.hideSheet();
    sh.getRange(1, 1, 1, 7).setValues([[
      'Teléfono', 'Agente', 'Oficina', 'Fecha Asignación', 'Estado', 'Motivo Reasignación', 'Historial Previo'
    ]]);
  }
  return sh;
}

function registrarAsignacion_(ss, telefono, agente, oficina, estado, motivo, historialPrevio) {
  var sh = getHojaAsignaciones_(ss);
  var fila = sh.getLastRow() + 1;
  sh.getRange(fila, 1).setValue(telefono);
  sh.getRange(fila, 2).setValue(agente);
  sh.getRange(fila, 3).setValue(oficina);
  sh.getRange(fila, 4).setValue(fechaISO());
  sh.getRange(fila, 5).setValue(estado);
  sh.getRange(fila, 6).setValue(motivo || '');
  sh.getRange(fila, 7).setValue(historialPrevio || '');
  SpreadsheetApp.flush();
}
