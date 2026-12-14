/**
 * Ascend CRM — Hojas de agentes: helpers
 * ---------------------------------------------------------------------------
 * Búsqueda de hoja por extensión y creación/aseguramiento de hoja de agente.
 */

// =========================================================================
// Hojas de agentes: helpers
// =========================================================================

/**
 * Encuentra la hoja de un agente por extensión (formato "Nombre - EXTENSION").
 */
function findSheetByExtension_(ss, extension) {
  var ext = str_(extension);
  if (!ext) return null;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    // Ignorar hojas del sistema
    if (name === HOJA_CRM || name === HOJA_CONFIG_AGENTES || name === HOJA_LOTES
        || name === HOJA_AUDITORIA || name === HOJA_ASIGNACIONES) continue;
    var idx = name.lastIndexOf(' - ');
    if (idx !== -1) {
      var hojaExt = str_(name.substring(idx + 3));
      if (hojaExt === ext) return sheets[i];
    }
  }
  return null;
}

/**
 * Obtiene todas las hojas de agente presentes en el spreadsheet.
 * Busca hojas con formato "Nombre - EXTENSION", ignorando hojas del sistema.
 * Retorna array de {nombre, extension, sheet}.
 * Esto permite agregar nuevos agentes simplemente creando una hoja nueva,
 * sin depender de una lista hardcodeada de extensiones.
 */
function obtenerHojasAgente_(ss) {
  var hojas = [];
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    // Ignorar hojas del sistema
    if (name === HOJA_CRM || name === HOJA_CONFIG_AGENTES || name === HOJA_LOTES
        || name === HOJA_AUDITORIA || name === HOJA_ASIGNACIONES) continue;
    var idx = name.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(name.substring(idx + 3));
      if (ext) {
        hojas.push({
          nombre: str_(name.substring(0, idx)),
          extension: ext,
          sheet: sheets[i]
        });
      }
    }
  }
  return hojas;
}

/**
 * Asegura que exista la hoja de un agente con el formato correcto y encabezados.
 * Oculta columnas G..T.
 */
function asegurarHojaAgente_(ss, nombre, extension) {
  var nombreHoja = nombre + ' - ' + extension;
  var sh = ss.getSheetByName(nombreHoja);
  if (!sh) {
    sh = ss.insertSheet(nombreHoja);
  }
  var last = sh.getLastRow();
  if (last === 0 || (last === 1 && sh.getRange(1, 1).isBlank())) {
    var enc = ['', 'Cliente', 'Correo', 'Numero', 'Pais', 'Tipificacion',
      'Entidad', 'Edad', 'Ocupacion', 'Monto', 'Como lo hizo', 'Hace cuanto',
      'Ultimo llamado', 'Bancos', 'App', 'Plataforma', 'Tarjeta de credito',
      'Wallet digital', 'Estado de animo', 'Tiempo de llamada', 'Comentarios'];
    sh.getRange(1, 1, 1, enc.length).setValues([enc]);
    // Ocultar columnas G..T (7 a 20)
    for (var c = 7; c <= 20; c++) {
      sh.hideColumns(c);
    }
  }
  return sh;
}
