/**
 * Ascend CRM — Configuración de agentes
 * ---------------------------------------------------------------------------
 * Hoja ConfigAgentes, lista de agentes activos y búsqueda de agentes.
 * Columnas A-F son datos estáticos (Nombre, Extensión, Oficina, Hoja Destino, Activo, Clientes CRM).
 * Columnas G-M son fórmulas por estado (7 estados: Nuevo, Conectado, En curso, Abierto, Mal momento, Not interest, Perfilado).
 * Columnas N-Q son fórmulas por país (4 países: Perú, México, Chile, Otros).
 * Total: 17 columnas (A-Q).
 * Nota: 'Followup' se omite porque se considera equivalente a 'Perfilado'.
 */

// =========================================================================
// Configuración de agentes
// =========================================================================

// Encabezados de ConfigAgentes: A-F estáticos, G-Q fórmulas (17 columnas total)
var ENCABEZADOS_CONFIG_AGENTES = [
  'Nombre',                          // A
  'Extensión',                       // B
  'Oficina',                         // C
  'Hoja Destino',                    // D
  'Activo',                          // E
  'Clientes CRM',                    // F  (fórmula: conteo total por agente)
  'Nuevo',                           // G  (fórmula: conteo por estado)
  'Conectado',                       // H
  'En curso',                        // I
  'Abierto',                         // J
  'Mal momento',                     // K
  'Not interest',                    // L
  'Perfilado',                       // M
  'Perú',                            // N  (fórmula: conteo por país)
  'México',                          // O
  'Chile',                           // P
  'Otros'                            // Q
];

// Estados para fórmulas de conteo (columnas G-M) — SIN Followup (equivale a Perfilado)
var ESTADOS_FORMULA = ['Nuevo', 'Conectado', 'En curso', 'Abierto', 'Mal momento', 'Not interest', 'Perfilado'];

// Países permitidos para fórmulas de conteo (columnas N-Q)
var PAISES_FORMULA = ['Perú', 'México', 'Chile', 'Otros'];

/**
 * Obtiene o crea la hoja ConfigAgentes con encabezados y fórmulas.
 * Las columnas A-F son estáticas; G-Q son fórmulas CONTAR.SI/CONTAR.SI.CONJUNTO.
 */
function getHojaConfigAgentes_(ss) {
  var sh = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_CONFIG_AGENTES);
    sh.hideSheet();
    sh.getRange(1, 1, 1, ENCABEZADOS_CONFIG_AGENTES.length).setValues([ENCABEZADOS_CONFIG_AGENTES]);
    sh.getRange(1, 1, 1, ENCABEZADOS_CONFIG_AGENTES.length)
      .setFontWeight('bold')
      .setBackground('#f1f3f4')
      .setHorizontalAlignment('center');
  } else {
    // Agregar columnas faltantes si la hoja ya existe con menos columnas
    var encabezados = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    var columnasFaltantes = [];
    for (var c = 0; c < ENCABEZADOS_CONFIG_AGENTES.length; c++) {
      var existe = false;
      for (var e = 0; e < encabezados.length; e++) {
        if (str_(encabezados[e]) === ENCABEZADOS_CONFIG_AGENTES[c]) { existe = true; break; }
      }
      if (!existe) columnasFaltantes.push({ indice: c + 1, nombre: ENCABEZADOS_CONFIG_AGENTES[c] });
    }
    if (columnasFaltantes.length > 0) {
      var colInicio = encabezados.length + 1;
      for (var i = 0; i < columnasFaltantes.length; i++) {
        sh.getRange(1, colInicio + i).setValue(columnasFaltantes[i].nombre);
      }
      // Llenar fórmulas en filas existentes para las nuevas columnas (G-Q son fórmulas)
      var last = sh.getLastRow();
      if (last >= 2) {
        for (var r = 2; r <= last; r++) {
          // Saltar fila de TOTAL si existe
          var etiqueta = str_(sh.getRange(r, 1).getValue());
          if (etiqueta === 'TOTAL') continue;
          agregarFormulasFilaConfigAgentes_(sh, r);
        }
        // Agregar fila de TOTAL al final si no existe
        var tieneTotal = false;
        for (var r = 2; r <= last; r++) {
          if (str_(sh.getRange(r, 1).getValue()) === 'TOTAL') { tieneTotal = true; break; }
        }
        if (!tieneTotal) {
          var filaTotal = agregarFilaTotalConfigAgentes_(sh, last);
        }
        SpreadsheetApp.flush();
      }
    }
  }
  return sh;
}

/**
 * Recrea ConfigAgentes desde 0: borra todo el contenido y crea encabezados frescos.
 * Úsar cuando la hoja tenga datos corruptos o errores.
 */
function recrearConfigAgentesDesdeCero(ss) {
  var sh = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_CONFIG_AGENTES);
    sh.hideSheet();
  }
  // Borrar todo el contenido de la hoja
  sh.clearContents();
  // Escribir encabezados frescos
  sh.getRange(1, 1, 1, ENCABEZADOS_CONFIG_AGENTES.length).setValues([ENCABEZADOS_CONFIG_AGENTES]);
  sh.getRange(1, 1, 1, ENCABEZADOS_CONFIG_AGENTES.length)
    .setFontWeight('bold')
    .setBackground('#f1f3f4')
    .setHorizontalAlignment('center');
  SpreadsheetApp.flush();
  return sh;
}

/**
 * Agrega fórmulas a una fila específica de ConfigAgentes.
 * Columnas G-Q son fórmulas que leen de la hoja CRM.
 * Usa el nombre de función y separador según el locale del spreadsheet.
 */
function agregarFormulasFilaConfigAgentes_(sh, fila) {
  var fCountif = getFuncName_('COUNTIF');
  var fCountifs = getFuncName_('COUNTIFS');
  var sep = getFormulaSep_();

  // Columna F: Clientes CRM = CONTAR.SI(CRM!W:W;A<fila>)
  sh.getRange(fila, 6).setFormula('=' + fCountif + '(CRM!W:W' + sep + 'A' + fila + ')');
  // Columnas G-M: conteo por estado = CONTAR.SI.CONJUNTO(CRM!F:F;"<estado>";CRM!W:W;A<fila>)
  for (var e = 0; e < ESTADOS_FORMULA.length; e++) {
    var colEstado = 7 + e; // G=7, H=8, ..., M=13
    sh.getRange(fila, colEstado).setFormula(
      '=' + fCountifs + '(CRM!F:F' + sep + '"' + ESTADOS_FORMULA[e] + '"' + sep + 'CRM!W:W' + sep + 'A' + fila + ')'
    );
  }
  // Columnas N-Q: conteo por país = CONTAR.SI.CONJUNTO(CRM!E:E;"<pais>";CRM!W:W;A<fila>)
  for (var p = 0; p < PAISES_FORMULA.length; p++) {
    var colPais = 14 + p; // N=14, O=15, P=16, Q=17
    sh.getRange(fila, colPais).setFormula(
      '=' + fCountifs + '(CRM!E:E' + sep + '"' + PAISES_FORMULA[p] + '"' + sep + 'CRM!W:W' + sep + 'A' + fila + ')'
    );
  }
}

/**
 * Agrega una fila de TOTAL al final de ConfigAgentes.
 * Suma todas las columnas de conteo (F-Q) desde la fila 2 hasta la última fila de agente.
 */
function agregarFilaTotalConfigAgentes_(sh, ultimaFilaAgente) {
  var fSum = getFuncName_('SUM');
  var sep = getFormulaSep_();
  var filaTotal = ultimaFilaAgente + 1;
  // Columna A: etiqueta TOTAL
  sh.getRange(filaTotal, 1).setValue('TOTAL');
  sh.getRange(filaTotal, 1).setFontWeight('bold');
  sh.getRange(filaTotal, 1).setBackground('#d9ead3');

  // Columna F: SUMA de Clientes CRM
  sh.getRange(filaTotal, 6).setFormula('=' + fSum + '(F2:F' + ultimaFilaAgente + ')');
  sh.getRange(filaTotal, 6).setFontWeight('bold');
  sh.getRange(filaTotal, 6).setBackground('#d9ead3');

  // Columnas G-Q: SUMA de cada estado y país
  for (var c = 7; c <= 17; c++) {
    var colLetra = String.fromCharCode(64 + c); // G=7, H=8, ..., Q=17
    sh.getRange(filaTotal, c).setFormula('=' + fSum + '(' + colLetra + '2:' + colLetra + ultimaFilaAgente + ')');
    sh.getRange(filaTotal, c).setFontWeight('bold');
    sh.getRange(filaTotal, c).setBackground('#d9ead3');
  }
  SpreadsheetApp.flush();
  return filaTotal;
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

function inicializarConteosAgentesCRM_(ss) {
  var scriptProps = PropertiesService.getScriptProperties();
  var yaInicializado = scriptProps.getProperty('crm_conteos_agentes_inicializado');
  if (yaInicializado === 'true') return;

  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  var conteos = {};
  if (last >= 2) {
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
        conteos['nombre:' + nombreBase] = (conteos['nombre:' + nombreBase] || 0) + 1;
      }
    }
  }

  for (var ext in conteos) {
    scriptProps.setProperty('crm_conteo_agente_' + ext, String(conteos[ext]));
  }
  scriptProps.setProperty('crm_conteos_agentes_inicializado', 'true');
}

function obtenerConteoAgenteCRM_(extension) {
  var scriptProps = PropertiesService.getScriptProperties();
  var val = scriptProps.getProperty('crm_conteo_agente_' + str_(extension));
  if (val === null || val === undefined) return 0;
  return parseInt(val, 10) || 0;
}

function incrementarConteoAgenteCRM_(extension, delta) {
  var scriptProps = PropertiesService.getScriptProperties();
  var key = 'crm_conteo_agente_' + str_(extension);
  var actual = parseInt(scriptProps.getProperty(key), 10) || 0;
  var nuevo = Math.max(0, actual + delta);
  scriptProps.setProperty(key, String(nuevo));
  return nuevo;
}

function invalidarConteosAgentesCRM_() {
  var scriptProps = PropertiesService.getScriptProperties();
  scriptProps.setProperty('crm_conteos_agentes_inicializado', 'false');
}