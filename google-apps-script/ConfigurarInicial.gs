/**
 * Ascend CRM — Configuración Inicial Completa
 * ---------------------------------------------------------------------------
 * Ejecutar ESTA función UNA SOLA VEZ sobre un Google Sheet en blanco.
 * Crea todas las hojas, encabezados, columnas ocultas, agentes por defecto
 * y deja todo listo para usar el menú "Ascend CRM".
 *
 * Cómo usar:
 * 1. Abre Extensiones > Apps Script en tu Google Sheet.
 * 2. Crea un nuevo archivo de script llamado "ConfigurarInicial.gs".
 * 3. Pega este código completo.
 * 4. Selecciona la función "configurarAscendCRMInicial" en el desplegable.
 * 5. Haz clic en Ejecutar (▶) y autoriza los permisos.
 * 6. Recarga la hoja de cálculo y aparecerá el menú "Ascend CRM".
 */

/** Constantes de hojas */
var HOJA_CRM = 'CRM';
var HOJA_CONFIG_AGENTES = 'ConfigAgentes';
var HOJA_LOTES = 'Lotes';
var HOJA_AUDITORIA = 'Auditoría';
var HOJA_ASIGNACIONES = 'Asignaciones';

/** Extensiones de los 7 agentes (nombres actualizados según imagen) */
var AGENTES = [
  { nombre: 'VALENTINA MORETTI', extension: '101', oficina: 'Oficina 1', capacidad: 50 },
  { nombre: 'SOFIA WILLIAMS',    extension: '102', oficina: 'Oficina 1', capacidad: 50 },
  { nombre: 'JHON MILLER',       extension: '103', oficina: 'Oficina 1', capacidad: 50 },
  { nombre: 'JOSE ANGEL',        extension: '104', oficina: 'Oficina 1', capacidad: 50 },
  { nombre: 'PAULA JOHNS',       extension: '105', oficina: 'Oficina 1', capacidad: 50 },
  { nombre: 'OSCAR BENAVIDES',   extension: '106', oficina: 'Oficina 1', capacidad: 50 },
  { nombre: 'Cyril',             extension: '113', oficina: 'Oficina 1', capacidad: 50 }
];

/** Encabezados de la hoja CRM (23 columnas: A ignorada, B..W) */
var ENCABEZADOS_CRM = [
  '',                          // A (ignorada)
  'Cliente',                   // B
  'Correo',                    // C
  'Numero',                    // D  (clave permanente)
  'Pais',                      // E
  'Tipificacion',              // F
  'Entidad',                   // G  (oculta)
  'Edad',                      // H  (oculta)
  'Ocupacion',                 // I  (oculta)
  'Monto',                     // J  (oculta)
  'Como lo hizo',              // K  (oculta)
  'Hace cuanto',               // L  (oculta)
  'Ultimo llamado',            // M  (oculta)
  'Bancos',                    // N  (oculta)
  'App',                       // O  (oculta)
  'Plataforma',                // P  (oculta)
  'Tarjeta de credito',        // Q  (oculta)
  'Wallet digital',            // R  (oculta)
  'Estado de animo',           // S  (oculta)
  'Tiempo de llamada',         // T  (oculta)
  'Comentarios',               // U
  'Archivo de origen',         // V  (oculta)
  'Asesor asignado'            // W
];

/** Encabezados de hojas de agentes (21 columnas: A ignorada, B..U) */
var ENCABEZADOS_AGENTE = [
  '',                          // A (ignorada)
  'Cliente',                   // B
  'Correo',                    // C
  'Numero',                    // D
  'Pais',                      // E
  'Tipificacion',              // F
  'Entidad',                   // G  (oculta)
  'Edad',                      // H  (oculta)
  'Ocupacion',                 // I  (oculta)
  'Monto',                     // J  (oculta)
  'Como lo hizo',              // K  (oculta)
  'Hace cuanto',               // L  (oculta)
  'Ultimo llamado',            // M  (oculta)
  'Bancos',                    // N  (oculta)
  'App',                       // O  (oculta)
  'Plataforma',                // P  (oculta)
  'Tarjeta de credito',        // Q  (oculta)
  'Wallet digital',            // R  (oculta)
  'Estado de animo',           // S  (oculta)
  'Tiempo de llamada',         // T  (oculta)
  'Comentarios'                // U
];

/** Columnas a ocultar en CRM: G..T (7-20) y V (22) */
var COLUMNAS_OCULTAS_CRM = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 22];

/** Columnas a ocultar en hojas de agentes: G..T (7-20) */
var COLUMNAS_OCULTAS_AGENTE = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20];

/**
 * Función principal: configura todo el sheet desde cero.
 */
function configurarAscendCRMInicial() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Renombrar el libro
  ss.setName('Ascend CRM');

  // 1. Crear o renombrar la primera hoja como CRM
  var shCRM = ss.getSheets()[0];
  shCRM.setName(HOJA_CRM);

  // 2. Configurar encabezados de CRM
  configurarEncabezados(shCRM, ENCABEZADOS_CRM);

  // 3. Ocultar columnas de CRM
  ocultarColumnas(shCRM, COLUMNAS_OCULTAS_CRM);

  // 4. Crear hojas de agentes
  for (var i = 0; i < AGENTES.length; i++) {
    var ag = AGENTES[i];
    var nombreHoja = ag.nombre + ' - ' + ag.extension;
    var shAgente = ss.getSheetByName(nombreHoja);
    if (!shAgente) {
      shAgente = ss.insertSheet(nombreHoja);
    }
    configurarEncabezados(shAgente, ENCABEZADOS_AGENTE);
    ocultarColumnas(shAgente, COLUMNAS_OCULTAS_AGENTE);
  }

  // 5. Crear hojas del sistema (ocultas)
  crearHojaSistema(ss, HOJA_CONFIG_AGENTES,
    [['Nombre', 'Extensión', 'Oficina', 'Hoja Destino', 'Capacidad Máx', 'Activo']],
    generarFilasAgentes()
  );

  crearHojaSistema(ss, HOJA_LOTES,
    [['LoteID', 'Fecha', 'Archivo Origen', 'Registros Leídos', 'Registros Nuevos', 'Duplicados', 'Estado']],
    []
  );

  crearHojaSistema(ss, HOJA_AUDITORIA,
    [['Fecha', 'Usuario', 'Acción', 'LoteID', 'Agente', 'Cliente (teléfono)', 'Detalles']],
    []
  );

  crearHojaSistema(ss, HOJA_ASIGNACIONES,
    [['Teléfono', 'Agente', 'Oficina', 'Fecha Asignación', 'Estado', 'Motivo Reasignación', 'Historial Previo']],
    []
  );

  // 7. Crear hoja PERFILADOS (lista negra): Cliente, Telefono, Agente
  var shPerfilados = ss.getSheetByName(HOJA_PERFILADOS);
  if (!shPerfilados) {
    shPerfilados = ss.insertSheet(HOJA_PERFILADOS);
  }
  if (shPerfilados.getLastRow() === 0 || (shPerfilados.getLastRow() === 1 && shPerfilados.getRange(1, 1).isBlank())) {
    shPerfilados.getRange(1, 1, 1, 3).setValues([['Cliente', 'Telefono', 'Agente']]);
    shPerfilados.getRange(1, 1, 1, 3)
      .setFontWeight('bold')
      .setBackground('#f1f3f4')
      .setHorizontalAlignment('center');
  }

  // 6. Mensaje final
  ui.alert(
    '✅ Ascend CRM configurado correctamente.\n\n' +
    'Hojas creadas:\n' +
    '- ' + HOJA_CRM + ' (base maestra)\n' +
    '- ' + AGENTES.length + ' hojas de agentes (Nombre - EXTENSION)\n' +
    '- ' + HOJA_CONFIG_AGENTES + ' (configuración de agentes)\n' +
    '- ' + HOJA_LOTES + ' (registro de cargas)\n' +
    '- ' + HOJA_AUDITORIA + ' (bitácora de operaciones)\n' +
    '- ' + HOJA_ASIGNACIONES + ' (historial de asignaciones)\n\n' +
    'AHORA: Ve al menú "Ascend CRM" y comienza a usar el sistema.\n' +
    'Primero usa "Cargar Excel de clientes" para integrar tu base de datos.'
  );
}

/**
 * Escribe encabezados en fila 1 y deja lista la hoja para datos desde fila 2.
 */
function configurarEncabezados(sh, encabezados) {
  sh.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);
  // Formato de encabezados: negrita y fondo gris claro
  sh.getRange(1, 1, 1, encabezados.length)
    .setFontWeight('bold')
    .setBackground('#f1f3f4')
    .setHorizontalAlignment('center');
  sh.getRange(1, 1, 1, encabezados.length).setWrap(true);
}

/**
 * Oculta columnas específicas (números de columna 1-based).
 */
function ocultarColumnas(sh, columnas) {
  for (var i = 0; i < columnas.length; i++) {
    sh.hideColumns(columnas[i]);
  }
}

/**
 * Crea una hoja del sistema oculta con encabezados y datos iniciales.
 */
function crearHojaSistema(ss, nombre, encabezados, filasIniciales) {
  var sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.hideSheet();
  }
  if (sh.getLastRow() === 0 || (sh.getLastRow() === 1 && sh.getRange(1, 1).isBlank())) {
    sh.getRange(1, 1, 1, encabezados[0].length).setValues([encabezados[0]]);
    sh.getRange(1, 1, 1, encabezados[0].length)
      .setFontWeight('bold')
      .setBackground('#f1f3f4');
  }
  if (filasIniciales.length > 0) {
    var ultima = sh.getLastRow();
    sh.getRange(ultima + 1, 1, filasIniciales.length, filasIniciales[0].length).setValues(filasIniciales);
  }
}

/**
 * Genera las filas iniciales de configuración de agentes.
 */
function generarFilasAgentes() {
  var filas = [];
  for (var i = 0; i < AGENTES.length; i++) {
    var ag = AGENTES[i];
    filas.push([
      ag.nombre,
      ag.extension,
      ag.oficina,
      ag.nombre + ' - ' + ag.extension,
      ag.capacidad,
      'Sí'
    ]);
  }
  return filas;
}

/**
 * Función de limpieza: borra TODO el contenido del sheet (usar con cuidado).
 * Solo borra datos, deja las hojas y encabezados.
 */
function limpiarDatosAscendCRM() {
  var ui = SpreadsheetApp.getUi();
  var confirm = ui.alert(
    '⚠️ LIMPIAR DATOS',
    'Esto borrará TODOS los datos de clientes, lotes, auditoría y asignaciones.\n' +
    'Las hojas y encabezados se mantendrán.\n\n¿Estás seguro?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = ss.getSheetByName(HOJA_CRM);
  if (shCRM && shCRM.getLastRow() > 1) {
    shCRM.getRange(2, 1, shCRM.getLastRow() - 1, shCRM.getLastColumn()).clearContent();
  }

  for (var i = 0; i < AGENTES.length; i++) {
    var nombreHoja = AGENTES[i].nombre + ' - ' + AGENTES[i].extension;
    var sh = ss.getSheetByName(nombreHoja);
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
    }
  }

  [HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES].forEach(function(nombre) {
    var sh = ss.getSheetByName(nombre);
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
    }
  });

  ui.alert('Datos limpiados. Las hojas y encabezados se mantienen intactos.');
}