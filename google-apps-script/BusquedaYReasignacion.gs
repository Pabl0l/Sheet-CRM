/**
 * Ascend CRM — Búsqueda, filtrado y reasignación de clientes
 * ---------------------------------------------------------------------------
 * Búsqueda de clientes en CRM, resaltado de filas, lectura de Excel desde HTML,
 * limpieza de resaltado, y reasignación manual de cliente a otro agente.
 */

// =========================================================================
// 10. BÚSQUEDA Y FILTRADO DE CLIENTES
// =========================================================================

function buscarClientesMenu() {
  var ui = SpreadsheetApp.getUi();
  var html = HtmlService.createHtmlOutputFromFile('BuscarClientes')
    .setWidth(600)
    .setHeight(500);
  ui.showModalDialog(html, 'Buscar y filtrar clientes');
}

/**
 * Devuelve clientes del CRM que coincidan con el criterio de búsqueda.
 * Criterios: texto (nombre/correo/pais/telefono), estado, agente.
 */
function buscarClientes_(texto, estado, agente) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return { resultados: [], total: 0 };

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();

  var textoNorm = str_(texto).toLowerCase();
  var resultados = [];

  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    var nombre = str_(f[COL_CRM.NOMBRE - 1]).toLowerCase();
    var correo = str_(f[COL_CRM.CORREO - 1]).toLowerCase();
    var pais = str_(f[COL_CRM.PAIS - 1]).toLowerCase();
    var numero = str_(f[COL_CRM.NUMERO - 1]);
    var tipi = str_(f[COL_CRM.TIPIFICACION - 1]);
    var asesor = str_(f[COL_CRM.ASESOR_ASIGNADO - 1]);

    var coincide = true;

    if (textoNorm) {
      var busca = numero.toLowerCase().indexOf(textoNorm) !== -1 ||
                  nombre.indexOf(textoNorm) !== -1 ||
                  correo.indexOf(textoNorm) !== -1 ||
                  pais.indexOf(textoNorm) !== -1;
      if (!busca) coincide = false;
    }

    if (estado && coincide) {
      if (tipi.toLowerCase() !== estado.toLowerCase()) coincide = false;
    }

    if (agente && coincide) {
      if (asesor.toLowerCase().indexOf(agente.toLowerCase()) === -1) coincide = false;
    }

    if (coincide) {
      resultados.push({
        fila: 2 + i,
        nombre: str_(f[COL_CRM.NOMBRE - 1]),
        correo: str_(f[COL_CRM.CORREO - 1]),
        numero: numero,
        pais: pais,
        tipificacion: tipi,
        asesor: asesor,
        comentarios: str_(f[COL_CRM.COMENTARIOS - 1])
      });
    }
  }

  return { resultados: resultados, total: resultados.length };
}

/**
 * Highlight (colorea de azul) las filas del CRM que coincidan con los números de teléfono dados.
 */
function resaltarFilasCRM_(numeros) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return;

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();

  var filasResaltar = [];
  for (var i = 0; i < datos.length; i++) {
    var num = normNumero(datos[i][COL_CRM.NUMERO - 1]);
    if (numeros.indexOf(num) !== -1) {
      filasResaltar.push(2 + i);
    }
  }

  if (filasResaltar.length > 0) {
    var rangos = [];
    for (var k = 0; k < filasResaltar.length; k++) {
      rangos.push(shCRM.getRange(filasResaltar[k], 1, 1, ucol));
    }
    for (var k = 0; k < rangos.length; k++) {
      rangos[k].setBackground('#E2F0D9'); // verde claro
    }
    SpreadsheetApp.flush();
  }
}

/**
 * Recibe un archivo .xlsx como base64, lo sube a Google Drive, lo convierte
 * a Google Sheets automáticamente, lee todas las hojas y borra el temporal.
 * El usuario no nota nada de este proceso.
 *
 * @param {string} base64 - Contenido del archivo en base64
 * @param {string} nombreArchivo - Nombre original del archivo
 * @return {Object} { ok, hojas: [{nombre, datos, columnas, estadoPorDefecto, total, validos, sinTel}], error }
 */
function subirYLeerExcel_(base64, nombreArchivo) {
  try {
    // Decodificar base64 a bytes
    var bytes = Utilities.base64Decode(base64);
    var blob = Utilities.newBlob(bytes, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', nombreArchivo);

    // Crear carpeta temporal si no existe
    var carpetas = DriveApp.getFoldersByName('Ascend CRM - Temp');
    var carpeta;
    if (carpetas.hasNext()) {
      carpeta = carpetas.next();
    } else {
      carpeta = DriveApp.createFolder('Ascend CRM - Temp');
    }

    // Guardar archivo Excel temporal
    var fileExcel = carpeta.createFile(blob);
    var fileId = fileExcel.getId();

    try {
      // Convertir a Google Sheets (Drive lo hace automáticamente al crear un tipo de documento)
      var fileSheet = DriveApp.getFileById(fileId).makeCopy(nombreArchivo.replace('.xlsx', ''), carpeta);
      var sheetId = fileSheet.getId();

      // Abrir como Spreadsheet
      var ss = SpreadsheetApp.openById(sheetId);
      var hojas = ss.getSheets();

      var resultado = [];
      var totalRegistros = 0;
      var totalValidos = 0;
      var totalSinTel = 0;

      for (var h = 0; h < hojas.length; h++) {
        var sh = hojas[h];
        var nombreHoja = sh.getName();
        var lastRow = sh.getLastRow();
        var lastCol = sh.getLastColumn();

        if (lastRow < 2) continue;

        var datos = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
        var encabezados = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || '').trim(); });
        var columnas = detectarColumnas(encabezados);
        var estadoDefecto = detectarEstadoPorHoja(nombreHoja);

        var filas = [];
        var sinTel = 0;

        for (var i = 0; i < datos.length; i++) {
          var fila = datos[i];
          var registro = {};

          if (columnas.nombre !== undefined) registro.nombre = str_(fila[columnas.nombre]) || '';
          if (columnas.correo !== undefined) registro.correo = str_(fila[columnas.correo]) || '';
          if (columnas.numero !== undefined) registro.numero = str_(fila[columnas.numero]) || '';
          if (columnas.pais !== undefined) registro.pais = str_(fila[columnas.pais]) || '';
          if (columnas.estado !== undefined) registro.estado = str_(fila[columnas.estado]) || '';
          if (columnas.agente !== undefined) registro.agente = str_(fila[columnas.agente]) || '';

          if (columnas.estado === undefined) {
            registro.estado = estadoDefecto;
          }

          var tieneTel = registro.numero && String(registro.numero).trim() !== '';
          if (!tieneTel) sinTel++;

          registro._tieneTel = tieneTel;
          filas.push(registro);
        }

        var validos = filas.length - sinTel;
        totalRegistros += filas.length;
        totalValidos += validos;
        totalSinTel += sinTel;

        resultado.push({
          nombre: nombreHoja,
          datos: filas,
          columnas: columnas,
          estadoPorDefecto: estadoDefecto,
          total: filas.length,
          validos: validos,
          sinTel: sinTel
        });
      }

      // Limpiar archivos temporales
      try { fileExcel.setTrashed(true); } catch (e) {}
      try { fileSheet.setTrashed(true); } catch (e) {}

      return {
        ok: true,
        hojas: resultado,
        totalRegistros: totalRegistros,
        totalValidos: totalValidos,
        totalSinTel: totalSinTel
      };

    } catch (e) {
      // Limpiar en caso de error
      try { fileExcel.setTrashed(true); } catch (e2) {}
      throw e;
    }

  } catch (err) {
    return { ok: false, error: 'Error al procesar archivo Excel: ' + err.toString() };
  }
}

function limpiarResaltadoCRM_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = ss.getSheetByName(HOJA_CRM);
  if (!shCRM) return;
  var last = shCRM.getLastRow();
  if (last < 2) return;
  var ucol = shCRM.getLastColumn();
  shCRM.getRange(2, 1, last - 1, ucol).setBackground(null);
  SpreadsheetApp.flush();
}

// =========================================================================
// 11. REASIGNACIÓN MANUAL DE CLIENTE
// =========================================================================

function reasignarClienteMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var html = HtmlService.createHtmlOutputFromFile('ReasignarCliente')
    .setWidth(550)
    .setHeight(400);
  ui.showModalDialog(html, 'Reasignar cliente a otro agente');
}

/**
 * Reasigna un cliente (por número de teléfono) a un nuevo agente.
 * Conserva el historial de la asignación anterior en la hoja Asignaciones.
 */
function reasignarCliente_(numero, nuevoAgenteNombre, nuevoAgenteExtension, motivo) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var clave = normNumero(numero);
  if (!clave) return { ok: false, error: 'Número de teléfono requerido.' };

  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  if (last < 2) return { ok: false, error: 'La hoja CRM no tiene clientes.' };

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();

  var target = -1;
  var clienteActual = null;
  for (var i = 0; i < datos.length; i++) {
    if (normNumero(datos[i][COL_CRM.NUMERO - 1]) === clave) {
      target = 2 + i;
      clienteActual = {
        nombre: str_(datos[i][COL_CRM.NOMBRE - 1]),
        numero: str_(datos[i][COL_CRM.NUMERO - 1]),
        asesorAnterior: str_(datos[i][COL_CRM.ASESOR_ASIGNADO - 1]),
        estado: str_(datos[i][COL_CRM.TIPIFICACION - 1])
      };
      break;
    }
  }

  if (target < 0) return { ok: false, error: 'No se encontró el cliente con número ' + numero + '.' };

  var nuevoAsesor = nuevoAgenteNombre + ' - ' + nuevoAgenteExtension;
  var oficina = 'Oficina 1';
  var historialPrevio = clienteActual.asesorAnterior
    ? 'Asesor anterior: ' + clienteActual.asesorAnterior + ', Estado: ' + clienteActual.estado
    : 'Sin asignación previa';

  // Verificar que el nuevo agente existe y está activo
  var agentes = obtenerAgentesActivos_(ss);
  var agenteExiste = false;
  for (var a = 0; a < agentes.length; a++) {
    if (agentes[a].nombre === nuevoAgenteNombre && agentes[a].extension === nuevoAgenteExtension) {
      agenteExiste = true;
      break;
    }
  }
  if (!agenteExiste) return { ok: false, error: 'El agente destino no existe o no está activo.' };

  try {
    // 1. Actualizar CRM
    shCRM.getRange(target, COL_CRM.ASESOR_ASIGNADO).setValue(nuevoAsesor);

    // 2. Registrar en hoja de asignaciones (historial)
    registrarAsignacion_(ss, clienteActual.numero, nuevoAgenteNombre, oficina,
      clienteActual.estado, motivo || 'Reasignación manual', historialPrevio);

    // 3. Registrar auditoría
    registrarAuditoria_(ss, 'REASIGNACION', '', 'asistente', nuevoAgenteExtension,
      clienteActual.numero,
      'Reasignado de "' + clienteActual.asesorAnterior + '" a "' + nuevoAsesor + '". Motivo: ' + (motivo || 'no especificado'));

    SpreadsheetApp.flush();

    return { ok: true, cliente: clienteActual, nuevoAsesor: nuevoAsesor };
  } catch (e) {
    return { ok: false, error: e.toString() };
  }
}
