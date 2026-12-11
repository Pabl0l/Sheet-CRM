/**
 * Ascend CRM — Configuración de agentes
 * ---------------------------------------------------------------------------
 * Hoja ConfigAgentes, lista de agentes activos y búsqueda de agentes.
 */

// =========================================================================
// Configuración de agentes
// =========================================================================

function getHojaConfigAgentes_(ss) {
  var sh = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_CONFIG_AGENTES);
    sh.hideSheet();
    sh.getRange(1, 1, 1, 7).setValues([[
      'Nombre', 'Extensión', 'Oficina', 'Hoja Destino', 'Capacidad Máx', 'Activo', 'Clientes CRM'
    ]]);
    // Insertar los 7 agentes por defecto (nombres actualizados según imagen)
    var filas = [];
    var nombres = ['VALENTINA MORETTI', 'SOFIA WILLIAMS', 'JHON MILLER', 'JOSE ANGEL', 'PAULA JOHNS', 'OSCAR BENAVIDES', 'Cyril'];
    for (var i = 0; i < AGENTES_EXTENSIONES.length; i++) {
      filas.push([nombres[i] || 'Agente ' + AGENTES_EXTENSIONES[i], AGENTES_EXTENSIONES[i], 'Oficina 1',
        nombres[i] ? (nombres[i] + ' - ' + AGENTES_EXTENSIONES[i]) : ('Agente - ' + AGENTES_EXTENSIONES[i]),
        50, 'Sí', 0]);
    }
    sh.getRange(2, 1, filas.length, 7).setValues(filas);
  } else {
    // Agregar columna "Clientes CRM" si no existe (hojas ya creadas)
    var encabezados = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    var tieneColClientes = false;
    for (var i = 0; i < encabezados.length; i++) {
      if (str_(encabezados[i]) === 'Clientes CRM') { tieneColClientes = true; break; }
    }
    if (!tieneColClientes) {
      var ultimaCol = sh.getLastColumn() + 1;
      sh.getRange(1, ultimaCol).setValue('Clientes CRM');
      // Llenar 0 en filas existentes
      var last = sh.getLastRow();
      if (last >= 2) {
        sh.getRange(2, ultimaCol, last - 1, 1).setValue(0);
      }
    }
  }
  return sh;
}

function obtenerAgentesActivos_(ss) {
  var sh = getHojaConfigAgentes_(ss);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var datos = sh.getRange(2, 1, last - 1, 6).getValues();
  var activos = [];
  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    var activo = str_(f[5]).toLowerCase();
    if (activo === 'sí' || activo === 'si' || activo === 'yes' || activo === '1' || activo === 'true') {
      activos.push({
        nombre: str_(f[0]),
        extension: str_(f[1]),
        oficina: str_(f[2]),
        hojaDestino: str_(f[3]),
        capacidad: parseInt(f[4], 10) || 50,
        activo: true
      });
    }
  }
  return activos;
}

/**
 * Devuelve todos los agentes (activos e inactivos) para uso en búsquedas.
 */
function obtenerAgentesParaBusqueda() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = getHojaConfigAgentes_(ss);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var datos = sh.getRange(2, 1, last - 1, 6).getValues();
  var agentes = [];
  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    agentes.push({
      nombre: str_(f[0]),
      extension: str_(f[1]),
      oficina: str_(f[2]),
      hojaDestino: str_(f[3]),
      capacidad: parseInt(f[4], 10) || 50,
        activo: str_(f[5]).toLowerCase() === 'sí' || str_(f[5]).toLowerCase() === 'si' ||
        str_(f[5]).toLowerCase() === 'yes' || str_(f[5]) === '1' || str_(f[5]).toLowerCase() === 'true'
    });
  }
  return agentes;
}

// =========================================================================
// Configuración de agente en PropertiesService
// =========================================================================

/**
 * Guarda configuración de un agente (capacidad, activo) en PropertiesService.
 */
function guardarConfigAgente(extension, capacidad, activo) {
  return guardarConfigAgente_(extension, capacidad, activo);
}

function guardarConfigAgente_(extension, capacidad, activo) {
  var scriptProps = PropertiesService.getScriptProperties();
  var config = {
    capacidad: parseInt(capacidad, 10) || 50,
    activo: activo === true || activo === 'true' || activo === '1'
  };
  scriptProps.setProperty('agente_config_' + str_(extension), JSON.stringify(config));
  return { ok: true };
}

/**
 * Obtiene configuración de un agente desde PropertiesService.
 */
function obtenerConfigAgente(extension) {
  return obtenerConfigAgente_(extension);
}

function obtenerConfigAgente_(extension) {
  var scriptProps = PropertiesService.getScriptProperties();
  var json = scriptProps.getProperty('agente_config_' + str_(extension));
  if (!json) return null;
  try {
    return JSON.parse(json);
  } catch (e) {
    return null;
  }
}
