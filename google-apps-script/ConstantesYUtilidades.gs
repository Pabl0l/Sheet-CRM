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

// Estados válidos de cliente
var ESTADOS_VALIDOS = ['Nuevo', 'Conectado', 'En curso', 'Follow up', 'Abierto', 'Mal momento', 'Not Interest'];
var ESTADO_PERFILADO = 'Perfilado';

// Columnas de la hoja CRM (A se ignora, datos desde B)
// B=Cliente, C=Correo, D=Numero, E=Pais, F=Tipificacion,
// G..T = columnas ocultas (Entidad...Tiempo de llamada),
// U = Comentarios, V = Archivo de origen (oculta), W = Asesor asignado
var COL_CRM = {
  A_IGNORADA: 1,
  NOMBRE: 2,        // B
  CORREO: 3,        // C
  NUMERO: 4,        // D  (clave permanente)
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

var PRIMERA_FILA_DATOS = 2;

// Estados válidos de cliente
var ESTADOS_VALIDOS = ['Nuevo', 'Conectado', 'En curso', 'Follow up', 'Abierto', 'Mal momento', 'Not Interest'];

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
// Esta variable se mantiene solo como fallback para código legacy;
// las nuevas funciones deben usar obtenerAgentesExtensiones_(ss).
var AGENTES_EXTENSIONES = [];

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
    'not interest': 'Not Interest',
    'not interes': 'Not Interest'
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
