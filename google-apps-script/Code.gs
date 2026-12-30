/**
 * Ascend CRM — Menú, eventos y funciones de hoja
 * ---------------------------------------------------------------------------
 * Menú principal de Ascend CRM, onOpen, onEdit maestro (dispatcher),
 * sincronización MicroSIP desde menú y wrapper de lectura de Excel.
 */

// Referencias a funciones definidas en otros archivos .gs.
// En Apps Script todas las funciones son globales y se resuelven automáticamente.
// Estas declaraciones son solo para satisfacer al validador estático.
var distribuirMenu;                          // Definida en DistribucionAgentes.gs
var limpiarMalMomentoYNotInterestMenu;       // Definida en ForzarActualizacion.gs
var limpiarConectadosMenu;                   // Definida en ForzarActualizacion.gs
var limpiarConectadosConOficina;             // Definida en ForzarActualizacion.gs
var revolverConectadosEntreAgentesMenu;      // Definida en RedistribucionConectados.gs
var redistribuirConectadosMenu;              // Alias de compatibilidad (definida en RedistribucionConectados.gs)
var limpiarHojasAgentesMenu;                 // Definida en DuplicadosYFiltros.gs
var detectarDuplicadosEntreAgentesMenu;      // Definida en DuplicadosYFiltros.gs
var marcarDuplicadosEntreAgentesMenu;        // Definida en DuplicadosYFiltros.gs
var rellenarPaisesVacios_;                   // Definida en Code.gs
var crearHojaDatosMenu;                      // Definida en Datos.gs
var estadisticasMenu;                        // Definida en Datos.gs
var obtenerClientesCRM;                      // Definida en Datos.gs
var obtenerListaAgentesParaSeleccionar;      // Definida en PanelControlYAgentes.gs
var obtenerAgentesParaSeleccionarRapido;     // Definida en PanelControlYAgentes.gs
var obtenerAgentesOficinaConConectadosUI;    // Definida en RedistribucionConectados.gs
var ejecutarRevolverConectadosServidor;      // Definida en RedistribucionConectados.gs
var obtenerDatosEstadisticas;                // Definida en Datos.gs
var obtenerNombresEstandarConfigAgentes;     // Definida en ExportacionYEstandarizacion.gs
var obtenerNombresNoEstandarEnCRM;           // Definida en ExportacionYEstandarizacion.gs
var obtenerNombresNoEstandarEnPerfilados;    // Definida en ExportacionYEstandarizacion.gs

// =========================================================================
// onEdit: hoja de agente (sincroniza tipificación/comentarios a CRM)
// =========================================================================

function onEditHojaAgente_(e) {
  if (!e) return;
  var ss = e.source;
  var sh = e.range.getSheet();
  var nombreHoja = sh.getName();

  if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES
      || nombreHoja === HOJA_LOTES || nombreHoja === HOJA_AUDITORIA
      || nombreHoja === HOJA_ASIGNACIONES || nombreHoja === HOJA_ERRORES) return;

  var col = e.range.getColumn();
  // No sincronizar columna A (ignorada) ni columna D (Numero/clave permanente)
  if (col === COL_CRM.A_IGNORADA || col === COL_CRM.CELULAR) return;

  var valorNuevo = str_(e.value);
  var fila = e.range.getRow();
  var celdaNumero = sh.getRange(fila, COL.CELULAR).getValue();
  var numero = str_(celdaNumero);
  if (!numero) return;

  var idx = nombreHoja.lastIndexOf(' - ');
  var extension = idx !== -1 ? str_(nombreHoja.substring(idx + 3)) : '';
  if (!extension) return;

  try {
    var clave = normNumero(numero);
    var shCRM = ss.getSheetByName(HOJA_CRM);
    if (!shCRM) return;
    var last = shCRM.getLastRow();
    if (last < 2) return;

    // Buscar el número en la columna D de CRM usando TextFinder (mucho más rápido que bucle lineal en CRMs grandes)
    var target = -1;
    var estadoAnterior = '';
    var rangeD = shCRM.getRange(2, COL_CRM.NUMERO, last - 1, 1);
    var encontrado = rangeD.createTextFinder(clave).matchEntireCell(false).findNext();
    if (encontrado) {
      target = encontrado.getRow();
      estadoAnterior = str_(shCRM.getRange(target, COL_CRM.TIPIFICACION).getValue());
    }
    if (target > 0) {
      // Sincronizar la columna editada al CRM (misma columna, 1:1)
      if (valorNuevo !== '') {
        shCRM.getRange(target, col).setValue(valorNuevo);
      }

      // Registrar cambio de estado solo si se editó Tipificación
      if (col === COL_CRM.TIPIFICACION && estadoAnterior && estadoAnterior !== valorNuevo) {
        registrarCambioEstado_(ss, numero, estadoAnterior, valorNuevo, extension);
      }

      SpreadsheetApp.flush();
      registrarAuditoria_(ss, 'ONEDIT_SYNC_AGENTE', '', extension, numero,
        'Agente ' + extension + ' editó columna ' + col + ' en su hoja.');
    }
  } catch (err) {
    registrarAuditoria_(ss, 'ONEDIT_SYNC_ERROR', '', extension, numero,
      'Error al sincronizar desde onEdit: ' + String(err));
  }
}

/**
 * onEdit maestro: único punto de entrada para ediciones de celdas.
 *
 * NOTA: La sincronización automática de hojas de agente -> CRM ha sido
 * DESACTIVADA. Los cambios que un agente hace en su hoja ("Nombre - EXT")
 * NO se propagan al CRM hasta que el usuario ejecute manualmente:
 *   - "Limpiar Conectados"  (actualiza columna F..U en CRM y borra filas Conectado)
 *   - "Limpiar Mal momento y Not interest" (actualiza columna F..U en CRM y borra esas filas)
 *
 * Esto da al usuario control total sobre cuándo se modifican los datos del CRM.
 *
 * Dispatcha según la hoja editada:
 * - Hoja CRM, columna W (Asesor asignado) -> sincroniza ConfigAgentes
 */
function onEdit(e) {
  if (!e) return;
  var ss = e.source;
  var sh = e.range.getSheet();
  var nombreHoja = sh.getName();
  var col = e.range.getColumn();
  var fila = e.range.getRow();

  // 1. Detección pasiva de país: columna D (Numero) -> rellenar columna E (Pais)
  // Cuando se escribe un número y el país está vacío, se asigna automáticamente
  // según el prefijo telefónico (E.164). No propaga a CRM, solo rellena la hoja editada.
  if (col === COL_CRM.NUMERO) {
    var paisCol = COL_CRM.PAIS;
    var celdaPais = sh.getRange(fila, paisCol);
    var paisActual = str_(celdaPais.getValue());
    if (!paisActual) {
      var numero = str_(e.value);
      if (numero) {
        var det = detectarPaisPorTelefono_(numero);
        if (det.confianza === 'alta' && det.pais && det.pais !== 'Desconocido' && det.pais !== 'Otros') {
          celdaPais.setValue(det.pais);
        }
      }
    }
  }

  // 2. Edición en columna W de CRM -> sincronizar ConfigAgentes
  if (nombreHoja === 'CRM' && col === COL_CRM.ASESOR_ASIGNADO) {
    onEditColumnaW(e);
  }
}

// =========================================================================
// Menú principal
// =========================================================================

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Ascend CRM')
    .addItem('Importar nueva base', 'cargarExcelMenu')
    .addItem('Cargar clientes', 'seleccionarOficinaYEjecutar_distribuir')
    .addItem('Marcar perfilados', 'protegerPerfiladosMenu')
    .addItem('Limpiar Mal momento y Not interest', 'seleccionarOficinaYEjecutar_limpiarMalMomento')
    .addItem('Limpiar Conectados', 'seleccionarOficinaYEjecutar_limpiarConectados')
    .addItem('Revolver conectados entre agentes', 'seleccionarOficinaYEjecutar_revolverConectados')
    .addSubMenu(ui.createMenu('Organizar lista por estado')
      .addItem('Hoja actual', 'organizarListaHojaActualMenu')
      .addItem('Todos los agentes', 'organizarListaTodosAgentesMenu')
      .addItem('CRM', 'organizarListaCRMMenu'))
    .addSubMenu(ui.createMenu('Verificar Agentes')
      .addItem('Verificar Agentes en Perfilados', 'estandarizarPerfiladosMenu')
      .addItem('Verificar Agentes en CRM', 'estandarizarNombresAsesoresMenu'))
    .addItem('Estadísticas', 'estadisticasMenu')
    .addItem('Ver auditoría', 'verAuditoriaMenu')
    .addItem('Acerca de Ascend CRM', 'acercaMenu')
    .addToUi();

  // Nota: onOpen NO llama a actualizarTotalConectadosCRM ni a
  // sincronizarConfigAgentesConHojas para evitar lecturas costosas del CRM
  // (44k+ filas) en cada apertura de la hoja. Estas operaciones se ejecutan
  // solo cuando el usuario las invoca explícitamente desde el menú.
}

/**
 * Wrapper: ejecuta distribuirMenu (Cargar clientes) directamente.
 * No requiere seleccionar oficina porque se carga por agente individualmente.
 */
function seleccionarOficinaYEjecutar_distribuir() {
  distribuirMenu();
}

/**
 * Wrapper: abre el diálogo HTML para seleccionar oficina y ejecutar limpiarMalMomentoYNotInterest.
 */
function seleccionarOficinaYEjecutar_limpiarMalMomento() {
  var ui = SpreadsheetApp.getUi();
  try {
    var html = HtmlService.createHtmlOutputFromFile('SeleccionarOficina_LimpiarMalMomento')
      .setWidth(950)
      .setHeight(650);
    ui.showModalDialog(html, 'Limpiar Mal momento y Not interest');
  } catch (err) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    throw new Error(registrarErrorDetallado_(ss, 'seleccionarOficinaYEjecutar_limpiarMalMomento', err, {
      archivoHTML: 'SeleccionarOficina_LimpiarMalMomento.html'
    }));
  }
}

/**
 * Wrapper: abre el diálogo HTML para seleccionar oficina y ejecutar limpiarConectados.
 */
function seleccionarOficinaYEjecutar_limpiarConectados() {
  var ui = SpreadsheetApp.getUi();
  try {
    var html = HtmlService.createHtmlOutputFromFile('SeleccionarOficina_LimpiarConectados')
      .setWidth(950)
      .setHeight(650);
    ui.showModalDialog(html, 'Limpiar Conectados');
  } catch (err) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    throw new Error(registrarErrorDetallado_(ss, 'seleccionarOficinaYEjecutar_limpiarConectados', err, {
      archivoHTML: 'SeleccionarOficina_LimpiarConectados.html'
    }));
  }
}

/**
 * Wrapper: selecciona oficina y luego ejecuta revolverConectadosEntreAgentesMenu.
 */
function seleccionarOficinaYEjecutar_revolverConectados() {
  seleccionarOficinaYEjecutar('revolverConectadosEntreAgentesMenu');
}

/**
 * Wrapper: selecciona oficina y luego ejecuta limpiarHojasAgentesMenu.
 */
function seleccionarOficinaYEjecutar_limpiarHojas() {
  seleccionarOficinaYEjecutar('limpiarHojasAgentesMenu');
}

/**
 * Menú: recrea ConfigAgentes desde 0 (borra todo y crea encabezados frescos con fórmulas).
 */
function recrearConfigAgentesDesdeCeroMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var confirm = ui.alert(
    '⚠️ RECREAR CONFIGAGENTES DESDE 0',
    'Esto borrará TODA la configuración de agentes en ConfigAgentes.\n' +
    'Las hojas de agente (Nombre - EXTENSION) se mantendrán.\n' +
    'Se recrearán las filas con fórmulas CONTAR.SI/CONTAR.SI.CONJUNTO.\n\n¿Estás seguro?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;
  try {
    var sh = recrearConfigAgentesDesdeCero(ss);
    // Volver a poblar con agentes existentes desde hojas
    actualizarConteosAgentes(ss);
    ui.alert('✅ ConfigAgentes recreado desde 0.\n\n' +
      'Hoja: ' + sh.getName() + '\n' +
      'Columnas: A-R (18 columnas con fórmulas)\n' +
      'Países: Perú, México, Chile, Otros\n' +
      'Las fórmulas se calcularán automáticamente.');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'recrearConfigAgentesDesdeCeroMenu', err, {}));
  }
}

function acercaMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var html = HtmlService.createHtmlOutputFromFile('AcercaDe')
      .setWidth(640)
      .setHeight(560);
    ui.showModalDialog(html, 'Acerca de Ascend CRM');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'acercaMenu', err, {
      archivoHTML: 'AcercaDe.html'
    }));
  }
}

/**
 * Menú: abre/enfoca la hoja oculta "Auditoría" para ver la bitácora de operaciones.
 */
function verAuditoriaMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var sh = ss.getSheetByName(HOJA_AUDITORIA);
    if (!sh) {
      ui.alert('No se encontró la hoja "Auditoría".');
      return;
    }
    sh.showSheet();
    ss.setActiveSheet(sh);
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'verAuditoriaMenu', err, {
      hoja: HOJA_AUDITORIA
    }));
  }
}

/**
 * Menú: muestra diálogo para seleccionar oficina (FTD o RETE).
 */
function seleccionarOficinaMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var html = HtmlService.createHtmlOutputFromFile('SeleccionarOficina')
      .setWidth(450)
      .setHeight(350);
    ui.showModalDialog(html, 'Seleccionar Oficina');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'seleccionarOficinaMenu', err, {
      archivoHTML: 'SeleccionarOficina.html'
    }));
  }
}

/**
 * Guarda la oficina seleccionada en PropertiesService.
 * Si hay una función pendiente (guardada previamente), la ejecuta.
 */
function guardarOficinaSeleccionada(oficina) {
  var scriptProps = PropertiesService.getScriptProperties();
  scriptProps.setProperty('oficina_seleccionada', oficina);
  var funcionPendiente = scriptProps.getProperty('funcion_pendiente_oficina');
  if (funcionPendiente) {
    scriptProps.deleteProperty('funcion_pendiente_oficina');
    ejecutarFuncionConOficina(funcionPendiente, oficina);
  }
}

/**
 * Obtiene la oficina actualmente seleccionada.
 * Devuelve 'FTD' por defecto si no hay ninguna guardada.
 */
function obtenerOficinaSeleccionada() {
  var scriptProps = PropertiesService.getScriptProperties();
  var oficina = scriptProps.getProperty('oficina_seleccionada');
  return oficina || 'FTD';
}

/**
 * Abre directamente el HTML de la acción correspondiente.
 * Cada HTML ya tiene integrado el selector de oficina (FTD/RETE),
 * por lo que hay una sola interfaz por función.
 */
function seleccionarOficinaYEjecutar(nombreFuncion) {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var htmlFile = '';
  var ancho = 950;
  var alto = 650;

  switch (nombreFuncion) {
    case 'revolverConectadosEntreAgentesMenu':
      htmlFile = 'RedistribuirConectados';
      break;
    case 'limpiarHojasAgentesMenu':
      htmlFile = 'SeleccionarOficina_LimpiarHojas';
      break;
    default:
      htmlFile = 'SeleccionarOficina';
  }

  try {
    var html = HtmlService.createHtmlOutputFromFile(htmlFile)
      .setWidth(ancho)
      .setHeight(alto);
    ui.showModalDialog(html, nombreFuncion);
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'seleccionarOficinaYEjecutar', err, {
      archivoHTML: htmlFile,
      funcion: nombreFuncion
    }));
  }
}

/**
 * Guarda la oficina seleccionada en PropertiesService para que las funciones
 * de acción la lean (oficina_seleccionada y oficina_para_accion).
 * Se llama desde los botones de oficina integrados en cada HTML de acción.
 */
function guardarOficinaParaAccion(oficina) {
  var scriptProps = PropertiesService.getScriptProperties();
  scriptProps.setProperty('oficina_seleccionada', oficina);
  scriptProps.setProperty('oficina_para_accion', oficina);
}

/**
 * Ejecuta una función del menú pasando la oficina seleccionada.
 * La oficina se lee de PropertiesService (establecida por el diálogo).
 * Usa llamada dinámica para evitar referencias estáticas entre archivos.
 */
function ejecutarFuncionConOficina(nombreFuncion, oficina) {
  var scriptProps = PropertiesService.getScriptProperties();
  scriptProps.setProperty('oficina_para_accion', oficina);

  // Llamada dinámica: en Apps Script todas las funciones globales son accesibles
  // a través del objeto global (this). Esto evita dependencias estáticas entre archivos.
  var f = this[nombreFuncion];
  if (typeof f === 'function') {
    return f.call(this);
  }
  throw new Error('Función no encontrada para oficina: ' + nombreFuncion);
}

/**
 * Wrapper público para lectura de Excel desde el HTML.
 * Expone la función de servidor a google.script.run.
 */
function subirYLeerExcelWrapper(base64, nombreArchivo) {
  return subirYLeerExcel_(base64, nombreArchivo);
}

/**
 * Menú: empuja los cambios de CRM a las hojas de agentes (y viceversa).
 * En la práctica, WebAppMicroSIP.gs.doPost ya propaga cada cambio de agente a CRM.
 * Esta función asegura consistencia: CRM -> hojas de agentes para clientes
 * ya asignados que puedan tener datos actualizados en CRM.
 */
function sincronizarMicroSIPMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var shCRM = getHojaCRM_(ss);
    var last = shCRM.getLastRow();
    if (last < 2) {
      ui.alert('La hoja CRM no tiene datos.');
      return;
    }

    var ucol = shCRM.getLastColumn();
    var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();

    var sincronizados = 0;
    var sinHoja = 0;

    for (var i = 0; i < datos.length; i++) {
      var asesor = str_(datos[i][COL_CRM.ASESOR_ASIGNADO - 1]); // columna W
      var numero = str_(datos[i][COL_CRM.NUMERO - 1]);  // columna D
      var tipi = str_(datos[i][COL_CRM.TIPIFICACION - 1]);    // columna F
      var comentarios = str_(datos[i][COL_CRM.COMENTARIOS - 1]); // columna U

      if (!asesor || !numero) continue;

      // Extraer extensión del asesor ("Nombre - EXTENSION")
      var idx = asesor.lastIndexOf(' - ');
      var extension = idx !== -1 ? str_(asesor.substring(idx + 3)) : '';
      if (!extension) { sinHoja++; continue; }

      var shAgente = findSheetByExtension_(ss, extension);
      if (!shAgente) { sinHoja++; continue; }

      // Buscar el número en la hoja del agente y actualizar
      var lastAg = shAgente.getLastRow();
      if (lastAg < 2) continue;
      var claves = shAgente.getRange(2, COL_CRM.CELULAR, lastAg - 1, 1).getValues(); // columna D
      var clave = normNumero(numero);
      var target = -1;
      for (var k = 0; k < claves.length; k++) {
        if (normNumero(claves[k][0]) === clave && clave !== '') { target = 2 + k; break; }
      }
      if (target > 0) {
        shAgente.getRange(target, COL_CRM.TIPIFICACION).setValue(tipi);      // F Tipificación
        if (comentarios) shAgente.getRange(target, COL_CRM.COMENTARIOS).setValue(comentarios).setWrap(true); // U
        sincronizados++;
      }
    }

    SpreadsheetApp.flush();
    registrarAuditoria_(ss, 'SINCRONIZAR_MICROSIP', '', 'asistente', '',
      'Sincronizados: ' + sincronizados + ', sin hoja de agente: ' + sinHoja);

    ui.alert('Sincronización completada.\n' +
      'Clientes actualizados en hojas de agentes: ' + sincronizados + '\n' +
      'Sin hoja de agente correspondiente: ' + sinHoja);
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'sincronizarMicroSIPMenu', err, {
      filasCRM: last ? last - 1 : 0,
      sincronizados: sincronizados ? sincronizados : 0,
      sinHoja: sinHoja ? sinHoja : 0
    }));
  }
}

/**
 * Rellena la columna E (País) en el CRM para clientes que la tengan vacía.
 * Usa detección por prefijo E.164 (código de país). Solo rellena cuando la
 * detección tiene confianza alta (prefijo reconocido). Los números sin prefijo
 * de país se dejan vacíos porque son ambiguos.
 *
 * @param {Object} ss - SpreadsheetApp
 * @param {number} filaDesde - Fila inicial opcional para limitar el proceso
 * @param {number} filaHasta - Fila final opcional para limitar el proceso
 * @return {Object} { rellenados, desconocidos, yaTenianPais, sinNumero }
 */
function rellenarPaisesVacios_(ss, filaDesde, filaHasta) {
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) {
    return { rellenados: 0, desconocidos: 0, yaTenianPais: 0, sinNumero: 0 };
  }

  // Si se especifican filas, usar ese rango; si no, todo el CRM
  var inicioFila = filaDesde || 2;
  var finFila = filaHasta || last;

  // Leer solo columna D (Numero) y E (Pais) para optimizar lecturas
  var numCols = COL_CRM.PAIS - COL_CRM.NUMERO + 1; // 2 columnas
  var startRow = inicioFila;
  var numRows = finFila - inicioFila + 1;
  var datos = shCRM.getRange(startRow, COL_CRM.NUMERO, numRows, numCols).getValues();

  var cambios = []; // { fila, pais }
  var rellenados = 0;
  var desconocidos = 0;
  var yaTenianPais = 0;
  var sinNumero = 0;

  for (var i = 0; i < datos.length; i++) {
    var fila = datos[i];
    var numero = str_(fila[0]); // columna D (índice 0 dentro del rango)
    var paisActual = str_(fila[1]); // columna E (índice 1 dentro del rango)

    if (!numero) { sinNumero++; continue; }
    if (paisActual) { yaTenianPais++; continue; }

    var det = detectarPaisPorTelefono_(numero);
    if (det.confianza === 'alta' && det.pais !== 'Desconocido') {
      cambios.push({ fila: startRow + i, pais: det.pais });
      rellenados++;
    } else {
      desconocidos++;
    }
  }

  // Aplicar cambios en lote, agrupando filas contiguas para minimizar llamadas API
  if (cambios.length > 0) {
    cambios.sort(function(a, b) { return a.fila - b.fila; });
    var bloqueInicio = null;
    var bloqueFin = null;
    var bloqueValores = [];

    for (var c = 0; c < cambios.length; c++) {
      var fila = cambios[c].fila;
      if (bloqueInicio === null) {
        bloqueInicio = fila;
        bloqueFin = fila;
        bloqueValores = [[cambios[c].pais]];
      } else if (fila === bloqueFin + 1) {
        bloqueFin = fila;
        bloqueValores.push([cambios[c].pais]);
      } else {
        shCRM.getRange(bloqueInicio, COL_CRM.PAIS, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
        bloqueInicio = fila;
        bloqueFin = fila;
        bloqueValores = [[cambios[c].pais]];
      }
    }
    // Escribir último bloque
    if (bloqueInicio !== null) {
      shCRM.getRange(bloqueInicio, COL_CRM.PAIS, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
    }
    SpreadsheetApp.flush();
  }

  // Auditoría
  try {
    registrarAuditoria_(ss, 'RELLENAR_PAISES_VACIOS', '', 'asistente', '',
      'Rellenados: ' + rellenados + ', desconocidos: ' + desconocidos +
      ', ya tenían país: ' + yaTenianPais + ', sin número: ' + sinNumero);
  } catch (e) {}

  return {
    rellenados: rellenados,
    desconocidos: desconocidos,
    yaTenianPais: yaTenianPais,
    sinNumero: sinNumero
  };
}

/**
 * Rellenar países vacíos está integrado automáticamente en las funciones
 * de limpieza (Limpiar Conectados y Limpiar Mal momento y Not interest).
 * Ya no tiene menú propio.
 */

/**
 * Menú: abre el diálogo HTML para estandarizar nombres de agente en la
 * columna C de la hoja PERFILADOS usando ConfigAgentes como lista estándar.
 */
function estandarizarPerfiladosMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var sh = ss.getSheetByName(HOJA_PERFILADOS);
    if (!sh || sh.getLastRow() < 2) {
      ui.alert('La hoja PERFILADOS no existe o no tiene datos.');
      return;
    }

    var html = HtmlService.createHtmlOutputFromFile('EstandarizarPerfilados')
      .setWidth(720)
      .setHeight(560);
    ui.showModalDialog(html, 'Estandarizar agentes PERFILADOS');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'estandarizarPerfiladosMenu', err, {
      hoja: HOJA_PERFILADOS,
      archivoHTML: 'EstandarizarPerfilados.html'
    }));
  }
}
