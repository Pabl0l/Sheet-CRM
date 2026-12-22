/**
 * Ascend CRM — Carga de Excel de clientes
 * ---------------------------------------------------------------------------
 * Carga de Excel/CSV, integración a base maestra, detección de duplicados
 * contra el CRM y conteo de duplicados pre-importación.
 */

// =========================================================================
// 1. CARGA DE EXCEL DE CLIENTES
// =========================================================================

/**
 * Menú: abre el diálogo de carga de archivo (HTML) para subir Excel/CSV
 * de forma segura con previsualización antes de importar.
 */
function cargarExcelMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var html = HtmlService.createHtmlOutputFromFile('CargarExcel')
      .setWidth(700)
      .setHeight(650);
    ui.showModalDialog(html, 'Cargar base de clientes desde archivo');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'cargarExcelMenu', err, {
      archivoHTML: 'CargarExcel.html'
    }));
  }
}

/**
 * Procesa múltiples hojas de un archivo Excel y las integra a la base maestra CRM.
 * Cada hoja puede tener un estado implícito según su nombre (Conectados, Mal momento, Not interest)
 * o usar la columna ESTADO si existe (hoja General).
 *
 * @param {Array} hojas - Array de objetos { nombre, datos, estadoPorDefecto, tieneColumnaEstado, tieneColumnaAgente }
 * @param {string} archivoNombre - Nombre del archivo origen
 */
function procesarDatosArchivoMultHoja_(hojas, archivoNombre) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  if (!hojas || hojas.length === 0) {
    return { ok: false, error: 'No hay datos para importar.' };
  }

  var loteId = generarLoteID();
  var registrosLeidos = 0;
  var registrosNuevos = 0;
  var duplicados = 0;
  var errores = [];
  var detallePorHoja = {};

  var crmMapa = leerCRMIndexado_(ss);

  var filasParaCRM = [];
  var filasParaActualizar = []; // duplicados que ganan por prioridad de estado

  for (var h = 0; h < hojas.length; h++) {
    var hoja = hojas[h];
    var nombreHoja = hoja.nombre || 'Hoja ' + (h + 1);
    var estadoDefecto = hoja.estadoPorDefecto || 'Nuevo';
    var tieneEstado = hoja.tieneColumnaEstado === true;
    var tieneAgente = hoja.tieneColumnaAgente === true;
    var datosHoja = hoja.datos || [];

    detallePorHoja[nombreHoja] = { leidos: 0, nuevos: 0, duplicados: 0, sinTel: 0 };

    for (var i = 0; i < datosHoja.length; i++) {
      var reg = datosHoja[i];
      registrosLeidos++;
      detallePorHoja[nombreHoja].leidos++;

      var nombre = str_(reg.nombre || '');
      var correo = str_(reg.correo || '');
      var numero = str_(reg.numero || '');
      var pais = str_(reg.pais || '');
      var tipi = str_(reg.estado || estadoDefecto);
      var agente = str_(reg.agente || '');

      // Validación: sin número de teléfono → omitir
      if (!numero) {
        detallePorHoja[nombreHoja].sinTel++;
        errores.push('Hoja "' + nombreHoja + '" fila ' + (i + 1) + ': sin número de teléfono, se omite.');
        continue;
      }

      var clave = normNumero(numero);

      // Detección de duplicados contra CRM y dentro del mismo lote
      if (crmMapa[clave]) {
        duplicados++;
        detallePorHoja[nombreHoja].duplicados++;
        // Si el estado del archivo tiene mayor prioridad que el existente, actualizar CRM
        var estadoExistente = str_(crmMapa[clave].tipificacion || '');
        if (obtenerPrioridadEstado(tipi) < obtenerPrioridadEstado(estadoExistente)) {
          filasParaActualizar.push({ fila: crmMapa[clave].fila, estado: tipi });
        }
        continue;
      }

      // Validar estado contra estados válidos
      if (ESTADOS_VALIDOS.indexOf(tipi) === -1) tipi = 'Nuevo';

      // Construir fila para CRM (23 columnas: A ignorada, B..W)
      var filaCRM = [
        '',                          // A (ignorada)
        nombre,                      // B Cliente
        correo,                      // C Correo
        numero,                      // D Numero (clave permanente)
        pais,                        // E Pais
        tipi,                        // F Tipificacion
        '', '', '', '', '', '', '', '', '', '', '', '', '', '', // G..T (ocultas, vacías) - 14 columnas
        '',                          // U Comentarios
        'Lote ' + loteId + ' | ' + archivoNombre + ' | Hoja: ' + nombreHoja, // V Archivo de origen
        agente                       // W Asesor asignado (vacío si no hay columna AGENTE)
      ];

      filasParaCRM.push(filaCRM);
      crmMapa[clave] = { numero: numero }; // evitar duplicados dentro del mismo lote
      registrosNuevos++;
      detallePorHoja[nombreHoja].nuevos++;
    }
  }

  // Escritura del CRM en lotes para evitar timeouts con miles de filas
  try {
    var shCRM = getHojaCRM_(ss);
    var ultimaFila = shCRM.getLastRow();
    var inicio = ultimaFila + 1;
    var BATCH_SIZE = 10000;

    if (filasParaCRM.length > 0) {
      for (var b = 0; b < filasParaCRM.length; b += BATCH_SIZE) {
        var lote = filasParaCRM.slice(b, b + BATCH_SIZE);
        shCRM.getRange(inicio + b, 1, lote.length, lote[0].length).setValues(lote);
      }
    }
    SpreadsheetApp.flush();

    // Rellenar países vacíos automáticamente para los clientes recién importados
    // (basado en prefijo E.164 del número de teléfono)
    if (filasParaCRM.length > 0 && filaDesde && filaHasta) {
      try {
        var paisResult = rellenarPaisesVacios_(ss, filaDesde, filaHasta);
        registrarAuditoria_(ss, 'RELLENAR_PAISES_VACIOS_IMPORTACION', loteId, 'asistente', '',
          'Importación: ' + archivoNombre + '. Países rellenados: ' + paisResult.rellenados +
          ', desconocidos: ' + paisResult.desconocidos + ', ya tenían país: ' + paisResult.yaTenianPais);
      } catch (ePais) {
        // No bloquear la importación si falla el relleno de países
      }
    }

    // Aplicar actualizaciones de estado por prioridad (duplicados que ganan)
    if (filasParaActualizar.length > 0) {
      for (var u = 0; u < filasParaActualizar.length; u++) {
        shCRM.getRange(filasParaActualizar[u].fila, COL_CRM.TIPIFICACION).setValue(filasParaActualizar[u].estado);
      }
      SpreadsheetApp.flush();
    }

    // Registrar lote con detalle por hoja
    var detalleStr = '';
    for (var nh in detallePorHoja) {
      var d = detallePorHoja[nh];
      detalleStr += nh + ': ' + d.nuevos + ' nuevos, ' + d.duplicados + ' duplicados, ' + d.sinTel + ' sin tel; ';
    }

    // Calcular rango de filas escritas
    var filaDesde = null;
    var filaHasta = null;
    if (filasParaCRM.length > 0) {
      filaDesde = inicio;
      filaHasta = inicio + filasParaCRM.length - 1;
    }

    // Conteo por estado actualizado en CRM (para mostrar al usuario)
    var conteoEstado = {};
    var totalCRM = 0;
    var shCRMConteo = getHojaCRM_(ss);
    var lastConteo = shCRMConteo.getLastRow();
    if (lastConteo >= 2) {
      var datosEstado = shCRMConteo.getRange(2, COL_CRM.TIPIFICACION, lastConteo - 1, 1).getValues();
      for (var ei = 0; ei < datosEstado.length; ei++) {
        var est = str_(datosEstado[ei][0]);
        conteoEstado[est] = (conteoEstado[est] || 0) + 1;
        totalCRM++;
      }
    }

    registrarLote_(ss, loteId, archivoNombre, registrosLeidos, registrosNuevos, duplicados, 'Procesado');

    // Registrar auditoría
    registrarAuditoria_(ss, 'CARGA_ARCHIVO_MULTIHOJA', loteId, 'asistente', '',
      'Archivo: ' + archivoNombre + '. Registros leídos: ' + registrosLeidos +
      ', Nuevos: ' + registrosNuevos + ', Duplicados: ' + duplicados + '. Detalle: ' + detalleStr);

    // Actualizar conteos de clientes por agente en ConfigAgentes (hoja oculta)
    try { actualizarConteosAgentes(ss); } catch (e) {}

    return {
      ok: true,
      loteId: loteId,
      registrosLeidos: registrosLeidos,
      registrosNuevos: registrosNuevos,
      duplicados: duplicados,
      estadosActualizados: filasParaActualizar.length,
      errores: errores.length,
      filaDesde: filaDesde,
      filaHasta: filaHasta,
      totalCRM: totalCRM,
      conteoEstado: conteoEstado,
      detallePorHoja: detallePorHoja
    };
  } catch (err) {
    var msg = registrarErrorDetallado_(ss, 'procesarDatosArchivoMultHoja_', err, {
      archivo: archivoNombre,
      hojas: hojas ? hojas.length : 0,
      registrosLeidos: registrosLeidos ? registrosLeidos : 0
    });
    try { registrarAuditoria_(ss, 'ERROR_CARGA_ARCHIVO', loteId, 'sistema', '', msg); } catch (e2) {}
    return { ok: false, error: msg };
  }
}

/**
 * Cuenta cuántos números de teléfono ya existen en el CRM.
 * Se usa para mostrar duplicados ANTES de importar.
 *
 * @param {Array} numeros - Array de números de teléfono (strings)
 * @return {number} Cantidad de números que ya existen en el CRM
 */
function contarDuplicadosCRM_(numeros) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return 0;

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();

  var crmNumeros = {};
  for (var i = 0; i < datos.length; i++) {
    var num = normNumero(datos[i][COL.CELULAR - 1]);
    if (num) crmNumeros[num] = true;
  }

  var duplicados = 0;
  for (var j = 0; j < numeros.length; j++) {
    var n = normNumero(numeros[j]);
    if (n && crmNumeros[n]) duplicados++;
  }
  return duplicados;
}

/**
 * Wrapper público para google.script.run.
 * Procesa múltiples hojas de un archivo Excel y las integra a la base maestra CRM.
 * Expone la función interna procesarDatosArchivoMultHoja_ al cliente HTML.
 *
 * @param {Array} hojas - Array de objetos { nombre, datos, estadoPorDefecto, tieneColumnaEstado, tieneColumnaAgente }
 * @param {string} archivoNombre - Nombre del archivo origen
 */
function procesarDatosArchivoMultHoja(hojas, archivoNombre) {
  return procesarDatosArchivoMultHoja_(hojas, archivoNombre);
}

/**
 * Wrapper público para google.script.run.
 * Cuenta duplicados contra el CRM antes de importar.
 */
function contarDuplicadosCRM(numeros) {
  return contarDuplicadosCRM_(numeros);
}

function indiceColumna(encabezados, nombresPosibles) {
  for (var i = 0; i < encabezados.length; i++) {
    var h = encabezados[i].toLowerCase();
    for (var j = 0; j < nombresPosibles.length; j++) {
      if (h === nombresPosibles[j].toLowerCase()) return i;
    }
  }
  return -1;
}

/**
 * Wrapper público para google.script.run.
 * Lee varios archivos Excel/CSV en una sola llamada al servidor.
 * Recibe array de {base64, nombreArchivo} y devuelve array de resultados.
 * Cada resultado tiene la misma forma que subirYLeerExcelWrapper:
 * {ok: bool, hojas: [...], totalRegistros: n, totalValidos: n, totalSinTel: n, error?: string}
 */
function subirYLeerVariosArchivosWrapper(archivos) {
  var resultados = [];
  for (var i = 0; i < archivos.length; i++) {
    var a = archivos[i];
    try {
      var r = subirYLeerExcel_(a.base64, a.nombreArchivo);
      resultados.push(r);
    } catch (e) {
      resultados.push({
        ok: false,
        error: String(e),
        nombreArchivo: a.nombreArchivo,
        hojas: [],
        totalRegistros: 0,
        totalValidos: 0,
        totalSinTel: 0
      });
    }
  }
  return resultados;
}
