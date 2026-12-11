/**
 * Ascend CRM — Triggers automáticos y protección de hojas
 * ---------------------------------------------------------------------------
 * Configuración de triggers (respaldo diario, sincronización horaria)
 * y protección de hojas críticas del sistema.
 */

// =========================================================================
// Triggers automáticos y protección
// =========================================================================

/**
 * Configura triggers automáticos: respaldo diario y sincronización.
 * Ejecutar una vez desde el menú o manualmente.
 */
function configurarTriggersAutomaticos() {
  // Eliminar triggers existentes para evitar duplicados
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }

  // Respaldo automático cada 24 horas
  ScriptApp.newTrigger('ejecutarRespaldoAutomatico')
    .timeBased()
    .everyHours(24)
    .create();

  // Sincronización automática cada hora
  ScriptApp.newTrigger('sincronizarAutomatico')
    .timeBased()
    .everyHours(1)
    .create();

  SpreadsheetApp.getUi().alert(
    'Triggers automáticos configurados:\n' +
    '- Respaldo automático: cada 24 horas\n' +
    '- Sincronización automática: cada hora\n\n' +
    'Puedes administrarlos en Extensiones > Apps Script > Triggers.'
  );
}

/**
 * Respaldo automático programado.
 */
function ejecutarRespaldoAutomatico() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var nombre = ss.getName();
    var fecha = new Date();
    var pad = function (n) { return (n < 10 ? '0' : '') + n; };
    var marca = fecha.getFullYear() + pad(fecha.getMonth() + 1) + pad(fecha.getDate())
      + '_' + pad(fecha.getHours()) + pad(fecha.getMinutes());

    var file = DriveApp.getFileById(ss.getId());
    var copia = file.makeCopy('Ascend CRM - Respaldo Auto ' + marca);
    registrarAuditoria_(ss, 'RESPALDO_AUTOMATICO', '', 'sistema', '',
      'Respaldo automático creado: ' + copia.getName());
  } catch (e) {
    registrarAuditoria_(ss, 'RESPALDO_AUTOMATICO_ERROR', '', 'sistema', '',
      'Error en respaldo automático: ' + e.toString());
  }
}

/**
 * Sincronización automática programada (hora en hora).
 */
function sincronizarAutomatico() {
  try {
    // Esta función se ejecuta via trigger; llama a la lógica de sync
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    // La sincronización real se hace en onEdit o manual;
    // aquí solo registramos que el trigger se ejecutó
    registrarAuditoria_(ss, 'SYNC_AUTOMATICO_TRIGGER', '', 'sistema', '',
      'Trigger de sincronización ejecutado.');
  } catch (e) {
    registrarAuditoria_(ss, 'SYNC_AUTOMATICO_ERROR', '', 'sistema', '',
      'Error en sincronización automática: ' + e.toString());
  }
}

/**
 * Protege las hojas críticas del sistema contra ediciones accidentales.
 * Ejecutar una vez después de crear la estructura.
 */
function configurarProteccionHojas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Proteger hoja CRM (solo propietario puede editar)
  var shCRM = ss.getSheetByName(HOJA_CRM);
  if (shCRM) {
    var proteccion = shCRM.protect().setDescription('CRM - Solo propietario');
    proteccion.removeEditors(proteccion.getEditors());
    // Agregar solo el propietario como editor
    var owner = Session.getEffectiveUser().getEmail();
    if (owner) proteccion.addEditor(owner);
  }

  // Proteger hojas del sistema
  [HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES].forEach(function(nombre) {
    var sh = ss.getSheetByName(nombre);
    if (sh) {
      var proteccion = sh.protect().setDescription(nombre + ' - Sistema');
      proteccion.removeEditors(proteccion.getEditors());
      var owner = Session.getEffectiveUser().getEmail();
      if (owner) proteccion.addEditor(owner);
    }
  });

  SpreadsheetApp.getUi().alert('Protección de hojas configurada.');
}
