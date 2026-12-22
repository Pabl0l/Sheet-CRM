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

// Los agentes se leen dinámicamente de ConfigAgentes (hoja oculta).
// Las constantes HOJA_* están definidas en ConstantesYUtilidades.gs.
// No hay agentes hardcodeados: se agregan desde el menú o al detectar
// hojas "Nombre - EXTENSION" en el spreadsheet.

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

/**
 * Columnas a ocultar en CRM: G..T (7-20) y V (22)
 * Definidas en ConstantesYUtilidades.gs (se reusan aquí).
 */

/**
 * Columnas a ocultar en hojas de agentes: G..T (7-20)
 * Definidas en ConstantesYUtilidades.gs (se reusan aquí).
 */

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

  // 4. Crear hojas de agentes desde ConfigAgentes (si existe)
  var shConfig = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  if (shConfig && shConfig.getLastRow() >= 2) {
    var datosConfig = shConfig.getRange(2, 1, shConfig.getLastRow() - 1, 7).getValues();
    for (var i = 0; i < datosConfig.length; i++) {
      var nombre = str_(datosConfig[i][0]);
      var extension = str_(datosConfig[i][1]);
      if (!nombre || !extension) continue;
      var nombreHoja = nombre + ' - ' + extension;
      var shAgente = ss.getSheetByName(nombreHoja);
      if (!shAgente) {
        shAgente = ss.insertSheet(nombreHoja);
      }
      configurarEncabezados(shAgente, ENCABEZADOS_AGENTE);
      ocultarColumnas(shAgente, COLUMNAS_OCULTAS_AGENTE);
    }
  }

  // 5. Crear hojas del sistema (ocultas)
  crearHojaSistema(ss, HOJA_CONFIG_AGENTES,
    [ENCABEZADOS_CONFIG_AGENTES],
    generarFilasAgentes()
  );

  // Agregar fórmulas en columnas G-R de ConfigAgentes (conteo por estado y país)
  var shConfigInit = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  if (shConfigInit && shConfigInit.getLastRow() >= 2) {
    var ultimaFilaInit = shConfigInit.getLastRow();
    for (var r = 2; r <= ultimaFilaInit; r++) {
      agregarFormulasFilaConfigAgentes_(shConfigInit, r);
    }
    SpreadsheetApp.flush();
  }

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

  // 8. Crear hoja ERRORES (registro de errores del sistema)
  crearHojaSistema(ss, HOJA_ERRORES,
    [['Fecha', 'FechaISO', 'Función', 'Agente', 'Teléfono', 'Mensaje', 'Detalles']],
    []
  );

  // 9. Crear hoja DATOS (RESUMEN CRM con fórmulas nativas)
  crearHojaSistema(ss, HOJA_DATOS,
    [['Etiqueta', 'Valor']],
    []
  );
  configurarResumenCRM_(ss.getSheetByName(HOJA_DATOS));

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
    '- Hojas de agentes (Nombre - EXTENSION) creadas desde ConfigAgentes\n' +
    '- ' + HOJA_CONFIG_AGENTES + ' (configuración de agentes)\n' +
    '- ' + HOJA_LOTES + ' (registro de cargas)\n' +
    '- ' + HOJA_AUDITORIA + ' (bitácora de operaciones)\n' +
    '- ' + HOJA_ASIGNACIONES + ' (historial de asignaciones)\n' +
    '- ' + HOJA_ERRORES + ' (registro de errores del sistema)\n' +
    '- ' + HOJA_DATOS + ' (resumen CRM con fórmulas)\n\n' +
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
 * Crea agentes para Oficina 1 (101-106) y Oficina 2 (108-113) con oficina asignada.
 */
function generarFilasAgentes() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shConfig = ss.getSheetByName(HOJA_CONFIG_AGENTES);
  if (shConfig && shConfig.getLastRow() >= 2) {
    // Si ya existe ConfigAgentes con datos, leer de ahí (solo columnas A-F estáticas)
    var datos = shConfig.getRange(2, 1, shConfig.getLastRow() - 1, 6).getValues();
    var filas = [];
    for (var i = 0; i < datos.length; i++) {
      filas.push([
        str_(datos[i][0]), // Nombre
        str_(datos[i][1]), // Extensión
        str_(datos[i][2]), // Oficina
        str_(datos[i][3]), // Hoja Destino
        str_(datos[i][5])  // Activo (columna E)
        // Columna F (Clientes CRM) se llena con fórmula después
        // Las columnas 7+ (G-R) son fórmulas, no se copian como valores
      ]);
    }
    return filas;
  }

  // Generar agentes por defecto con oficinas Oficina 1 y Oficina 2
  var agentes = [];

  // Oficina 1: extensiones 101-106
  var nombresOficina1 = ['Agente Oficina 1 101', 'Agente Oficina 1 102', 'Agente Oficina 1 103', 'Agente Oficina 1 104', 'Agente Oficina 1 105', 'Agente Oficina 1 106'];
  for (var i = 0; i < EXTENSIONES_OFICINA_1.length; i++) {
    var ext = EXTENSIONES_OFICINA_1[i];
    agentes.push([
      nombresOficina1[i],          // Nombre
      ext,                         // Extensión
      OFICINA_1,                   // Oficina
      nombresOficina1[i] + ' - ' + ext, // Hoja Destino
      'Sí',                        // Activo
      ''                           // Clientes CRM (fórmula se agrega después)
    ]);
  }

  // Oficina 2: extensiones 108-113
  var nombresOficina2 = ['Agente Oficina 2 108', 'Agente Oficina 2 109', 'Agente Oficina 2 110', 'Agente Oficina 2 111', 'Agente Oficina 2 112', 'Agente Oficina 2 113'];
  for (var i = 0; i < EXTENSIONES_OFICINA_2.length; i++) {
    var ext = EXTENSIONES_OFICINA_2[i];
    agentes.push([
      nombresOficina2[i],          // Nombre
      ext,                         // Extensión
      OFICINA_2,                   // Oficina
      nombresOficina2[i] + ' - ' + ext, // Hoja Destino
      'Sí',                        // Activo
      ''                           // Clientes CRM (fórmula se agrega después)
    ]);
  }

  return agentes;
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

  // Vaciar hojas de agente: todas las hojas con formato "Nombre - EXTENSION"
  var hojas = ss.getSheets();
  for (var s = 0; s < hojas.length; s++) {
    var sh = hojas[s];
    var nombreHoja = sh.getName();
    if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
        || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      if (ext) {
        if (sh.getLastRow() > 1) {
          sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
        }
      }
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