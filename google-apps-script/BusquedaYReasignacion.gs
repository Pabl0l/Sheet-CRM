/**
 * Ascend CRM — Búsqueda, filtrado y reasignación de clientes
 * ---------------------------------------------------------------------------
 * Búsqueda de clientes en CRM, resaltado de filas, lectura de Excel desde HTML,
 * limpieza de resaltado, y reasignación manual de cliente a otro agente.
 */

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
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var msg = registrarErrorDetallado_(ss, 'subirYLeerExcel_', err, {
      nombreArchivo: nombreArchivo
    });
    try { registrarAuditoria_(ss, 'ERROR_SUBIR_EXCEL', '', 'sistema', '', msg); } catch (e2) {}
    return { ok: false, error: msg };
  }
}

// =========================================================================
// 11. REASIGNACIÓN MANUAL DE CLIENTE (eliminada del menú)
// =========================================================================
