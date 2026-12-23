/**
 * Ascend CRM — Triggers automáticos y protección de hojas
 * ---------------------------------------------------------------------------
 * Configura triggers instalables (onEdit, onOpen) y protege las hojas del
 * sistema para evitar ediciones accidentales.
 */

// =========================================================================
// Triggers automáticos
// =========================================================================

/**
 * Configura los triggers automáticos del proyecto.
 * Ejecutar una vez tras el despliegue inicial.
 */
function configurarTriggersAutomaticos() {
  // Eliminar triggers existentes del mismo tipo para evitar duplicados
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }

  // Trigger onEdit para sincronización de hojas de agentes a CRM
  ScriptApp.newTrigger('onEdit')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onEdit()
    .create();

  // Trigger onOpen para inicialización del menú
  ScriptApp.newTrigger('onOpen')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onOpen()
    .create();

  SpreadsheetApp.getUi().alert(
    'Triggers automáticos configurados correctamente.\n\n' +
    '- onEdit: sincroniza columna W (Asesor asignado) del CRM a ConfigAgentes.\n' +
    '- onOpen: inicializa el menú Ascend CRM.\n\n' +
    'NOTA: La sincronización automática de hojas de agente -> CRM está DESACTIVADA.\n' +
    'Los cambios de agente solo se propagan al CRM al ejecutar "Limpiar Conectados"\n' +
    'o "Limpiar Mal momento y Not interest" desde el menú.');
}

/**
 * Elimina todos los triggers del proyecto.
 */
function eliminarTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }
  SpreadsheetApp.getUi().alert('Todos los triggers fueron eliminados.');
}

// =========================================================================
// Protección de hojas del sistema
// =========================================================================

/**
 * Protege las hojas del sistema (CRM, ConfigAgentes, Lotes, Auditoría,
 * Asignaciones) para evitar ediciones accidentales por parte de agentes.
 * Las hojas de agentes ("Nombre - EXTENSION") quedan editables.
 */
function configurarProteccionHojas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojasSistema = [HOJA_CRM, HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES];
  var protegidas = 0;

  for (var i = 0; i < hojasSistema.length; i++) {
    var sh = ss.getSheetByName(hojasSistema[i]);
    if (!sh) continue;

    var proteccion = sh.protect().setDescription('Hoja del sistema - Ascend CRM');
    // Solo el dueño del spreadsheet puede editar
    proteccion.removeEditors(proteccion.getEditors());
    if (proteccion.canDomainEdit()) {
      proteccion.setDomainEdit(false);
    }
    protegidas++;
  }

  SpreadsheetApp.getUi().alert(
    'Protección de hojas aplicada.\n\n' +
    'Hojas protegidas: ' + protegidas + '\n' +
    'Las hojas de agentes ("Nombre - EXTENSION") permanecen editables.'
  );
}

/**
 * Quita la protección de todas las hojas (usar con cuidado, solo para mantenimiento).
 */
function desactivarProteccionHojas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  var desprotegidas = 0;

  for (var i = 0; i < sheets.length; i++) {
    var protecciones = sheets[i].getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (var j = 0; j < protecciones.length; j++) {
      protecciones[j].remove();
      desprotegidas++;
    }
  }

  SpreadsheetApp.getUi().alert('Protección eliminada de ' + desprotegidas + ' hoja(s).');
}
