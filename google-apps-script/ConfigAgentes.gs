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
    // ConfigAgentes se crea vacío: los agentes se agregan desde el menú
    // o automáticamente al detectar hojas "Nombre - EXTENSION" en el CRM.
    // No se insertan agentes hardcodeados.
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

// ============================================================================
// Contador pre-cargado de conectados CRM (para cargar rápido el diálogo)
// ============================================================================

/**
 * Cuenta en el CRM cuántos clientes tienen Tipificación = "Conectado"
 * (columna F) y guarda el total en PropertiesService para lectura rápida.
 * Se llama en onOpen y después de operaciones que cambian el CRM.
 */
function actualizarTotalConectadosCRM(ss) {
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  var total = 0;
  if (last >= 2) {
    // Leer solo columna F (Tipificación) — rápido
    var datos = shCRM.getRange(2, COL_CRM.TIPIFICACION, last - 1, 1).getValues();
    for (var i = 0; i < datos.length; i++) {
      if (str_(datos[i][0]).toLowerCase() === 'conectado') {
        total++;
      }
    }
  }
  var scriptProps = PropertiesService.getScriptProperties();
  scriptProps.setProperty('crm_total_conectados', String(total));
  return total;
}

/**
 * Obtiene el total pre-cargado de conectados CRM desde PropertiesService.
 * Si no existe, devuelve null para que el llamador lo calcule.
 */
function obtenerTotalConectadosCRMPreCargado(ss) {
  var scriptProps = PropertiesService.getScriptProperties();
  var val = scriptProps.getProperty('crm_total_conectados');
  if (val === null || val === undefined) return null;
  return parseInt(val, 10) || 0;
}

// ============================================================================
// Caché incremental de conteos de clientes por agente en PropertiesService
// ============================================================================

/**
 * Inicializa el caché de conteos de clientes por agente leyendo columna W del CRM.
 * Se ejecuta una sola vez (perezoso) si no existe caché previa.
 * Guarda crm_conteo_agente_<extension> = número de clientes asignados en CRM.
 */
function inicializarConteosAgentesCRM_(ss) {
  var scriptProps = PropertiesService.getScriptProperties();
  var yaInicializado = scriptProps.getProperty('crm_conteos_agentes_inicializado');
  if (yaInicializado === 'true') return;

  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  var conteos = {};
  if (last >= 2) {
    // Leer solo columna W (Asesor asignado)
    var colW = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, last - 1, 1).getValues();
    for (var i = 0; i < colW.length; i++) {
      var asesor = str_(colW[i][0]);
      if (!asesor) continue;
      var claveNorm = normalizarClaveAgente(asesor);
      var parsed = parseNombreExtension(claveNorm);
      var ext = str_(parsed.extension);
      var nombreBase = str_(parsed.nombre).toUpperCase();
      if (ext) {
        conteos[ext] = (conteos[ext] || 0) + 1;
      } else if (nombreBase) {
        // Si solo hay nombre (sin extensión), contar bajo clave de nombre base
        conteos['nombre:' + nombreBase] = (conteos['nombre:' + nombreBase] || 0) + 1;
      }
    }
  }

  for (var ext in conteos) {
    scriptProps.setProperty('crm_conteo_agente_' + ext, String(conteos[ext]));
  }
  scriptProps.setProperty('crm_conteos_agentes_inicializado', 'true');
}

/**
 * Obtiene el conteo en caché de clientes asignados a un agente en CRM.
 * Devuelve 0 si no hay caché o no se ha inicializado.
 */
function obtenerConteoAgenteCRM_(extension) {
  var scriptProps = PropertiesService.getScriptProperties();
  var val = scriptProps.getProperty('crm_conteo_agente_' + str_(extension));
  if (val === null || val === undefined) return 0;
  return parseInt(val, 10) || 0;
}

/**
 * Ajusta incrementalmente el caché de conteo de un agente en CRM.
 * @param {string} extension - Extensión del agente
 * @param {number} delta - +1 para asignar, -1 para desasignar
 */
function incrementarConteoAgenteCRM_(extension, delta) {
  var scriptProps = PropertiesService.getScriptProperties();
  var key = 'crm_conteo_agente_' + str_(extension);
  var actual = parseInt(scriptProps.getProperty(key), 10) || 0;
  var nuevo = Math.max(0, actual + delta);
  scriptProps.setProperty(key, String(nuevo));
  return nuevo;
}

/**
 * Invalida el caché de conteos de agentes (fuerza recálculo desde CRM en próxima llamada).
 */
function invalidarConteosAgentesCRM_() {
  var scriptProps = PropertiesService.getScriptProperties();
  scriptProps.setProperty('crm_conteos_agentes_inicializado', 'false');
}
