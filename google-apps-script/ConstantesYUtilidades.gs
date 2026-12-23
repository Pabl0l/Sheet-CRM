/**
 * Ascend CRM — Constantes y utilidades base
 * ---------------------------------------------------------------------------
 * Constantes de hojas y columnas, normalización de texto/números,
 * fechas, IDs de lote, apertura de spreadsheet, detección de columnas
 * y estado por hoja.
 */

// =========================================================================
// Constantes generales
// =========================================================================

var HOJA_CRM = 'CRM';
var HOJA_CONFIG_AGENTES = 'ConfigAgentes';
var HOJA_LOTES = 'Lotes';
var HOJA_AUDITORIA = 'Auditoría';
var HOJA_ASIGNACIONES = 'Asignaciones';
var HOJA_PERFILADOS = 'PERFILADOS';
var HOJA_ERRORES = 'Errores';
var HOJA_DATOS = 'Datos';

// Estados válidos de cliente
var ESTADOS_VALIDOS = ['Nuevo', 'Conectado', 'En curso', 'Followup', 'Abierto', 'Mal momento', 'Not interest'];
var ESTADO_PERFILADO = 'Perfilado';

// Oficinas y rangos de extensión
var OFICINA_1 = 'Oficina 1';
var OFICINA_2 = 'Oficina 2';
var EXTENSIONES_OFICINA_1 = ['101', '102', '103', '104', '105', '106'];
var EXTENSIONES_OFICINA_2 = ['108', '109', '110', '111', '112', '113'];

/**
 * Devuelve la oficina de una extensión según los rangos definidos.
 * Extensiones 101-106 -> Oficina 1
 * Extensiones 108-113 -> Oficina 2
 * Cualquier otra -> cadena vacía (inactivo/sin oficina)
 */
function obtenerOficinaPorExtension(extension) {
  var ext = str_(extension);
  if (EXTENSIONES_OFICINA_1.indexOf(ext) !== -1) return OFICINA_1;
  if (EXTENSIONES_OFICINA_2.indexOf(ext) !== -1) return OFICINA_2;
  return '';
}

// Columnas de la hoja CRM (A se ignora, datos desde B)
// B=Cliente, C=Correo, D=Numero, E=Pais, F=Tipificacion,
// G..T = columnas ocultas (Entidad...Tiempo de llamada),
// U = Comentarios, V = Archivo de origen (oculta), W = Asesor asignado
var COL_CRM = {
  A_IGNORADA: 1,
  NOMBRE: 2,        // B
  CORREO: 3,        // C
  NUMERO: 4,        // D  (clave permanente)
  CELULAR: 4,       // D  (alias de NUMERO, usado en limpieza de hojas de agente)
  PAIS: 5,          // E
  TIPIFICACION: 6,  // F
  ENTIDAD: 7,       // G  (oculta)
  EDAD: 8,          // H  (oculta)
  OCUPACION: 9,     // I  (oculta)
  MONTO: 10,        // J  (oculta)
  COMO_LO_HIZO: 11, // K  (oculta)
  HACE_CUANTO: 12,  // L  (oculta)
  ULTIMO_LLAMADO: 13, // M (oculta)
  BANCOS: 14,       // N  (oculta)
  APP: 15,          // O  (oculta)
  PLATAFORMA: 16,   // P (oculta)
  TARJETA_CREDITO: 17, // Q (oculta)
  WALLET_DIGITAL: 18,  // R (oculta)
  ESTADO_ANIMO: 19,    // S (oculta)
  TIEMPO_LLAMADA: 20,  // T (oculta)
  COMENTARIOS: 21,     // U
  ARCHIVO_ORIGEN: 22,  // V (oculta)
  ASESOR_ASIGNADO: 23  // W
};

// Alias COL para compatibilidad con código que usa COL.CELULAR, COL.TIPIFICACION, etc.
var COL = COL_CRM;

// Columnas ocultas para configuración inicial
var COLUMNAS_OCULTAS_CRM = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 22]; // G..T y V
var COLUMNAS_OCULTAS_AGENTE = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20]; // G..T

var PRIMERA_FILA_DATOS = 2;

// Estados válidos de cliente
var ESTADOS_VALIDOS = ['Nuevo', 'Conectado', 'En curso', 'Followup', 'Abierto', 'Mal momento', 'Not interest'];

// Prioridad de estados: menor número = mayor prioridad.
// perfilado es el más importante, nuevo el menos importante.
var ESTADO_PRIORIDAD = {
  'perfilado': 0,
  'followup': 1,
  'follow up': 1,
  'abierto': 2,
  'en curso': 3,
  'conectado': 4,
  'mal momento': 5,
  'not interest': 6,
  'not interes': 6,
  'nuevo': 7
};

// Extensiones de agentes: se leen dinámicamente de ConfigAgentes.
// No hay array hardcodeado; usar obtenerAgentesExtensiones_(ss) u obtenerHojasAgente_(ss).

/**
 * Obtiene las extensiones de agente desde ConfigAgentes (hoja oculta).
 * Si ConfigAgentes no existe o está vacía, devuelve un array vacío.
 * Esto permite agregar/quitar agentes sin tocar el código.
 */
function obtenerAgentesExtensiones_(ss) {
  var shConfig = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  if (!shConfig || shConfig.getLastRow() < 2) return [];
  var datos = shConfig.getRange(2, 2, shConfig.getLastRow() - 1, 1).getValues(); // columna B = Extensión
  var exts = [];
  for (var i = 0; i < datos.length; i++) {
    var ext = str_(datos[i][0]);
    if (ext) exts.push(ext);
  }
  return exts;
}

// =========================================================================
// Detección de país por número de teléfono (prefijos E.164 / ITU-T)
// =========================================================================

/**
 * Mapa de prefijos E.164 (códigos de país ITU-T) -> nombre de país.
 * Los se prueban por longitud descendente para evitar falsos positivos:
 * ej. '+52' (México) no debe confundirse con un prefijo de un solo dígito.
 */
var PAISES_E164 = {
  '52': 'México',
  '56': 'Chile',
  '51': 'Perú'
};

/**
 * Detecta el país de un número de teléfono usando prefijos E.164.
 *
 * Estrategia robusta:
 * 1. Normaliza el número (solo dígitos, quita +, espacios, guiones, etc.)
 * 2. Si empieza con '00' (formato internacional alternativo), lo quita
 * 3. Prueba prefijos E.164 de mayor a menor longitud para evitar falsos positivos
 * 4. Si no hay prefijo reconocido, devuelve 'Desconocido' con confianza 'baja'
 *    (sin prefijo de país no es posible determinar el país con certeza)
 *
 * Devuelve { pais: string, confianza: 'alta'|'baja', metodo: string }
 */
function detectarPaisPorTelefono_(numero) {
  var num = normNumero(numero);
  if (!num) {
    return { pais: '', confianza: 'baja', metodo: 'número vacío' };
  }

  // Quitar prefijo internacional alternativo "00" al inicio
  if (num.substring(0, 2) === '00') {
    num = num.substring(2);
  }

  // Ordenar prefijos por longitud descendente (más específicos primero)
  var prefijos = Object.keys(PAISES_E164).sort(function(a, b) {
    return b.length - a.length;
  });

  for (var i = 0; i < prefijos.length; i++) {
    var pref = prefijos[i];
    if (num.substring(0, pref.length) === pref) {
      var resto = num.substring(pref.length);
      // El resto debe tener al menos 4 dígitos (número local mínimo razonable)
      if (resto.length >= 4) {
        return {
          pais: PAISES_E164[pref],
          confianza: 'alta',
          metodo: 'prefijo E.164 +' + pref
        };
      }
    }
  }

  // Fallback: sin prefijo E.164 reconocido o país no en la lista permitida.
  // Solo se permiten Perú, México y Chile. Cualquier otro va a "Otros".
  var largo = num.length;
  if (largo >= 4 && largo <= 15) {
    return {
      pais: 'Otros',
      confianza: 'baja',
      metodo: 'longitud ' + largo + ' (país no permitido, va a Otros)'
    };
  }

  return {
    pais: 'Otros',
    confianza: 'baja',
    metodo: 'longitud ' + largo + ' (inválido o demasiado corto, va a Otros)'
  };
}

// =========================================================================
// Normalización
// =========================================================================

function str_(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/^\s+|\s+$/g, '');
}

/**
 * Normaliza un número de teléfono para usarlo como clave permanente.
 * Quita +, espacios, guiones, paréntesis, puntos.
 */
function normNumero(v) {
  return str_(v).replace(/[^0-9]/g, '');
}

/**
 * Devuelve el índice de prioridad de un estado (menor = más importante).
 * Estados desconocidos reciben prioridad 999.
 */
function obtenerPrioridadEstado(estado) {
  var key = str_(estado || '').toLowerCase();
  return ESTADO_PRIORIDAD[key] !== undefined ? ESTADO_PRIORIDAD[key] : 999;
}

/**
 * Normaliza un estado de tipificación para evitar valores nulos/undefined
 * que rompan la validación de datos de la columna F del CRM.
 * Respeta los valores tal como están en la hoja (no fuerza mayúsculas
 * ni cambios de ortografía que podrían no coincidir con el desplegable).
 */
function normalizarEstado_(estado) {
  var e = str_(estado || '');
  return e === '' ? '' : e;
}

/**
 * Normaliza un estado de tipificación para escritura en la columna F del CRM,
 * asegurando que el valor coincida exactamente con uno de los valores válidos
 * de la validación de datos (dropdown):
 *   Perfilado, Nuevo, Abierto, En curso, Followup, Conectado, Mal momento, Not interest
 *
 * Cualquier variación (mayúsculas/minúsculas, espacios, sinónimos) se mapea
 * a la forma canónica exacta. Si no coincide con ningún valor válido, se devuelve
 * el valor tal como llegó (sin cambios).
 */
function normalizarEstadoParaEscritura_(estado) {
  var e = str_(estado || '').toLowerCase();
  if (e === 'perfilado') return 'Perfilado';
  if (e === 'nuevo') return 'Nuevo';
  if (e === 'abierto') return 'Abierto';
  if (e === 'en curso') return 'En curso';
  if (e === 'followup' || e === 'follow up') return 'Followup';
  if (e === 'conectado') return 'Conectado';
  if (e === 'mal momento') return 'Mal momento';
  if (e === 'not interest' || e === 'not interes') return 'Not interest';
  return str_(estado || '');
}

/**
 * Formatea un error con contexto revelador para facilitar la depuración.
 * Incluye nombre de función, mensaje original y detalles adicionales.
 *
 * @param {string} nombreFuncion - Nombre de la función donde falló
 * @param {Error|string} err - El error capturado o mensaje de error
 * @param {object} contexto - Objeto opcional con datos relevantes (agente, numero, fila, etc.)
 * @returns {string} Mensaje de error formateado y revelador
 */
function formatearError_(nombreFuncion, err, contexto) {
  var msg = 'Error en "' + nombreFuncion + '": ';
  if (err instanceof Error) {
    msg += err.message;
  } else {
    msg += String(err);
  }
  if (contexto) {
    var partes = [];
    for (var k in contexto) {
      if (contexto.hasOwnProperty(k)) {
        partes.push(k + '=' + String(contexto[k]));
      }
    }
    if (partes.length > 0) {
      msg += ' | Contexto: ' + partes.join(', ');
    }
  }
  return msg;
}

/**
 * Registra un error detallado en la hoja de Auditoría y lo relanza
 * con contexto revelador para que el usuario vea qué falló.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} nombreFuncion
 * @param {Error|string} err
 * @param {object} contexto
 * @returns {string} El mensaje de error formateado
 */
function registrarErrorDetallado_(ss, nombreFuncion, err, contexto) {
  var msg = formatearError_(nombreFuncion, err, contexto);
  try {
    registrarAuditoria_(ss, 'ERROR_' + nombreFuncion, '', 'sistema', '', msg);
  } catch (e2) {
    // Si falla escribir auditoría, ignorar para no bloquear el error principal
  }
  try {
    var telefono = contexto && contexto.telefono ? contexto.telefono : '';
    var detalles = contexto ? JSON.stringify(contexto) : '';
    registrarError_(ss, nombreFuncion, telefono, msg, detalles);
  } catch (e3) {
    // Si falla escribir en hoja de Errores, ignorar
  }
  throw new Error(msg);
}

// =========================================================================
// Fechas y LoteID
// =========================================================================

function ahora_() {
  return new Date();
}

function fechaISO(d) {
  if (!d) d = new Date();
  var pad = function (n) { return (n < 10 ? '0' : '') + n; };
  return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate())
    + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds());
}

function generarLoteID() {
  var d = new Date();
  var pad = function (n) { return (n < 10 ? '0' : '') + n; };
  return 'LOTE_' + d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate())
    + '_' + pad(d.getHours()) + pad(d.getMinutes()) + pad(d.getSeconds());
}

// =========================================================================
// Apertura de spreadsheet
// =========================================================================

function openSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No se pudo abrir el spreadsheet activo.');
  return ss;
}

// =========================================================================
// Helper para fórmulas según el locale del spreadsheet
// =========================================================================

/**
 * Devuelve el nombre de función de Google Sheets en el idioma del spreadsheet.
 * Ej: 'COUNTIF' -> 'CONTAR.SI' si el locale es español.
 */
function getFuncName_(nombreIngles) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var locale = ss.getSpreadsheetLocale ? ss.getSpreadsheetLocale() : '';
    if (locale.startsWith('es')) {
      var map = {
        'COUNTIF': 'CONTAR.SI',
        'COUNTIFS': 'CONTAR.SI.CONJUNTO',
        'SUM': 'SUMA',
        'AVERAGE': 'PROMEDIO'
      };
      return map[nombreIngles] || nombreIngles;
    }
  } catch (e) {
    // Si no se puede detectar el locale, usar inglés por defecto
  }
  return nombreIngles;
}

/**
 * Devuelve el separador de argumentos para fórmulas según el locale.
 * Ej: ';' para español, ',' para inglés.
 */
function getFormulaSep_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var locale = ss.getSpreadsheetLocale ? ss.getSpreadsheetLocale() : '';
    if (locale.startsWith('es')) return ';';
  } catch (e) {
    // Si no se puede detectar el locale, usar ',' por defecto
  }
  return ',';
}

// =========================================================================
// Detección de columnas y estado por hoja
// =========================================================================

/**
 * Detecta columnas disponibles en una fila de encabezados.
 */
function detectarColumnas(encabezados) {
  var cols = {};
  encabezados.forEach(function(h, idx) {
    var hLower = String(h || '').trim().toLowerCase();
    if (hLower === 'nombre' || hLower === 'cliente' || hLower === 'nombre completo') cols.nombre = idx;
    else if (hLower === 'correo' || hLower === 'email' || hLower === 'e-mail') cols.correo = idx;
    else if (hLower === 'telefono' || hLower === 'teléfono' || hLower === 'tel' || hLower === 'celular' || hLower === 'numero') cols.numero = idx;
    else if (hLower === 'pais' || hLower === 'país' || hLower === 'country') cols.pais = idx;
    else if (hLower === 'estado' || hLower === 'tipificacion' || hLower === 'tipificación') cols.estado = idx;
    else if (hLower === 'agente' || hLower === 'asesor') cols.agente = idx;
  });
  return cols;
}

/**
 * Detecta el estado por defecto según el nombre de la hoja.
 */
function detectarEstadoPorHoja(nombreHoja) {
  var ESTADO_POR_HOJA = {
    'general': 'DesdeColumna',
    'conectados': 'Conectado',
    'mal momento': 'Mal momento',
    'not interest': 'Not interest',
    'not interes': 'Not interest'
  };
  var key = String(nombreHoja || '').trim().toLowerCase();
  if (ESTADO_POR_HOJA[key] !== undefined) return ESTADO_POR_HOJA[key];
  return 'Nuevo';
}

/**
 * Normaliza un valor para usarlo como clave de comparación de agentes.
 * Convierte a mayúsculas, quita acentos, colapsa espacios y estandariza
 * el separador " - " entre nombre y extensión.
 */
function normalizarClaveAgente(valor) {
  var v = str_(valor || '').toUpperCase();
  // Quitar acentos (NFD + remover marcas diacríticas)
  if (v.normalize) {
    v = v.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }
  // Colapsar espacios múltiples y estandarizar " - "
  v = v.replace(/\s+/g, ' ')
       .replace(/\s*-\s*/g, ' - ')
       .trim();
  return v;
}

/**
 * Parsea una clave normalizada "NOMBRE - EXTENSION" (o solo "NOMBRE")
 * y devuelve {nombre, extension}.
 */
function parseNombreExtension(claveNorm) {
  var v = str_(claveNorm || '');
  var idx = v.lastIndexOf(' - ');
  if (idx !== -1) {
    return {
      nombre: str_(v.substring(0, idx)),
      extension: str_(v.substring(idx + 3))
    };
  }
  return {
    nombre: v,
    extension: ''
  };
}
