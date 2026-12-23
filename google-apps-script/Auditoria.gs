/**
 * Ascend CRM — Auditoría
 * ---------------------------------------------------------------------------
 * Hoja de auditoría, registro de operaciones y cambios de estado.
 */

// =========================================================================
// Auditoría
// =========================================================================

function getHojaAuditoria_(ss) {
  var sh = ss.getSheetByName(HOJA_AUDITORIA);
  if (!sh) {
    sh = ss.insertSheet(HOJA_AUDITORIA);
    sh.hideSheet();
    sh.getRange(1, 1, 1, 7).setValues([[
      'Fecha', 'Usuario', 'Acción', 'LoteID', 'Agente', 'Cliente (teléfono)', 'Detalles'
    ]]);
  }
  return sh;
}

function registrarAuditoria_(ss, accion, loteId, agente, telefono, detalles) {
  var sh = getHojaAuditoria_(ss);
  var usuario = Session.getEffectiveUser().getEmail() || 'desconocido';
  var fila = sh.getLastRow() + 1;
  sh.getRange(fila, 1).setValue(fechaISO());
  sh.getRange(fila, 2).setValue(usuario);
  sh.getRange(fila, 3).setValue(accion);
  sh.getRange(fila, 4).setValue(loteId || '');
  sh.getRange(fila, 5).setValue(agente || '');
  sh.getRange(fila, 6).setValue(telefono || '');
  sh.getRange(fila, 7).setValue(detalles || '');
  // Sin flush individual: el llamador es responsable de hacer flush al final de la operación
}

/**
 * Registra un cambio de estado de cliente para trazabilidad.
 */
function registrarCambioEstado_(ss, telefono, estadoAnterior, estadoNuevo, agente) {
  var sh = getHojaAuditoria_(ss);
  var fila = sh.getLastRow() + 1;
  sh.getRange(fila, 1).setValue(fechaISO());
  sh.getRange(fila, 2).setValue(Session.getEffectiveUser().getEmail() || 'sistema');
  sh.getRange(fila, 3).setValue('CAMBIO_ESTADO');
  sh.getRange(fila, 4).setValue('');
  sh.getRange(fila, 5).setValue(agente || '');
  sh.getRange(fila, 6).setValue(telefono || '');
  sh.getRange(fila, 7).setValue(
    'Estado cambió de "' + estadoAnterior + '" a "' + estadoNuevo + '"'
  );
  // Sin flush individual: el llamador es responsable de hacer flush al final de la operación
}

// =========================================================================
// Registro de Errores (hoja aparte)
// =========================================================================

/**
 * Obtiene (o crea) la hoja "Errores" para registrar errores del sistema.
 * Columnas: Fecha, FechaISO, Función, Agente, Teléfono, Mensaje, Detalles
 */
function getHojaErrores_(ss) {
  var sh = ss.getSheetByName(HOJA_ERRORES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_ERRORES);
    sh.hideSheet();
    sh.getRange(1, 1, 1, 7).setValues([[

      'Fecha', 'FechaISO', 'Función', 'Agente', 'Teléfono', 'Mensaje', 'Detalles'
    ]]);
  }
  return sh;
}

/**
 * Registra un error en la hoja "Errores" (hoja aparte de la Auditoría).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} nombreFuncion - Nombre de la función donde falló
 * @param {string} telefono - Teléfono del cliente (opcional)
 * @param {string} mensaje - Mensaje de error
 * @param {string} detalles - Detalles adicionales (opcional)
 */
function registrarError_(ss, nombreFuncion, telefono, mensaje, detalles) {
  var sh = getHojaErrores_(ss);
  var usuario = Session.getEffectiveUser().getEmail() || 'desconocido';
  var ahora = new Date();
  var fila = sh.getLastRow() + 1;
  // Escribir toda la fila en una sola operación setValues (atómica y eficiente)
  sh.getRange(fila, 1, 1, 7).setValues([[
    ahora,
    fechaISO(),
    nombreFuncion || '',
    usuario,
    telefono || '',
    mensaje || '',
    detalles || ''
  ]]);
  // Flush inmediato para asegurar que el error quede registrado incluso si
  // el llamador lanza una excepción inmediatamente después.
  SpreadsheetApp.flush();
}
