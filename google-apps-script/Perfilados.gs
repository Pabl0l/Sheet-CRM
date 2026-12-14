/**
 * Ascend CRM — PERFILADOS (Lista negra)
 * ---------------------------------------------------------------------------
 * Hoja "PERFILADOS" con columnas: Cliente (A), Telefono (B), Agente (C).
 *
 * Los números listados en PERFILADOS se marcan en la hoja CRM, columna F
 * (Tipificacion), como "Perfilado" y quedan en lista negra: no se
 * distribuyen a agentes ni se entregan a MicroSIP para ser llamados
 * nuevamente. Son clientes que ya funcionaron y no hay que volver a llamar.
 */

var HOJA_PERFILADOS = 'PERFILADOS';
var ESTADO_PERFILADO = 'Perfilado';

/**
 * Lee la hoja PERFILADOS y devuelve un mapa indexado por número normalizado:
 *  numeroNorm -> {fila, cliente, telefono, agente}
 * Si la hoja no existe o no tiene datos, devuelve {}.
 */
function leerPerfilados_(ss) {
  var sh = ss.getSheetByName(HOJA_PERFILADOS);
  if (!sh) return {};
  var last = sh.getLastRow();
  if (last < 2) return {};
  var ucol = sh.getLastColumn();
  var datos = sh.getRange(2, 1, last - 1, ucol).getValues();
  var mapa = {};
  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    var telefono = str_(f[1]); // columna B = Telefono
    var num = normNumero(telefono);
    if (!num) continue;
    mapa[num] = {
      fila: 2 + i,
      cliente: str_(f[0]), // columna A = Cliente
      telefono: str_(f[1]),
      agente: str_(f[2])   // columna C = Agente
    };
  }
  return mapa;
}

/**
 * Devuelve un objeto conjunto (set) de números normalizados que están en PERFILADOS.
 */
function obtenerNumerosPerfilados_(ss) {
  var mapa = leerPerfilados_(ss);
  var set = {};
  for (var k in mapa) {
    if (mapa.hasOwnProperty(k)) set[k] = true;
  }
  return set;
}

/**
 * Marca en CRM columna F (Tipificacion) como "Perfilado" todos los clientes
 * que aparecen en la hoja PERFILADOS y aún no tienen esa tipificación.
 * Devuelve { ok, totalPerfilados, marcados, yaEstaban, noEncontrados }.
 */
function marcarPerfiladosEnCRM_(ss) {
  var shCRM = ss.getSheetByName(HOJA_CRM);
  if (!shCRM) {
    shCRM = getHojaCRM_(ss);
    if (!shCRM) return { ok: false, error: 'No existe la hoja CRM.' };
  }

  var perfilados = leerPerfilados_(ss);
  var claves = Object.keys(perfilados);
  if (claves.length === 0) {
    return { ok: true, totalPerfilados: 0, marcados: 0, yaEstaban: 0, noEncontrados: [] };
  }

  var last = shCRM.getLastRow();
  var marcados = 0;
  var yaEstaban = 0;
  var cambios = [];
  var filasParaPintar = [];
  var numerosCRM = {};

  if (last >= 2) {
    var ucol = shCRM.getLastColumn();
    var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
    for (var i = 0; i < datos.length; i++) {
      var f = datos[i];
      var num = normNumero(f[COL_CRM.NUMERO - 1]);
      if (!num) continue;
      numerosCRM[num] = true;
      if (perfilados.hasOwnProperty(num)) {
        var tipiActual = str_(f[COL_CRM.TIPIFICACION - 1]);
        if (tipiActual.toLowerCase() === ESTADO_PERFILADO.toLowerCase()) {
          yaEstaban++;
        } else {
          cambios.push({ fila: 2 + i, columna: COL_CRM.TIPIFICACION, valor: ESTADO_PERFILADO });
          marcados++;
        }
        filasParaPintar.push(2 + i);
      }
    }
    for (var c = 0; c < cambios.length; c++) {
      var chg = cambios[c];
      shCRM.getRange(chg.fila, chg.columna).setValue(chg.valor);
    }
    // Pintar filas protegidas con fondo azul claro
    for (var p = 0; p < filasParaPintar.length; p++) {
      shCRM.getRange(filasParaPintar[p], 1, 1, ucol).setBackground('#90D5FF');
    }
    if (cambios.length > 0 || filasParaPintar.length > 0) SpreadsheetApp.flush();
  }

  // Números de PERFILADOS que no existen en CRM
  var noEncontrados = [];
  for (var k = 0; k < claves.length; k++) {
    if (!numerosCRM[claves[k]]) {
      noEncontrados.push(claves[k]);
    }
  }

  // Auditoría (resumen)
  try {
    registrarAuditoria_(ss, 'PERFILADOS_PROCESAR', '', 'asistente', '',
      'Perfilados procesados: ' + claves.length +
      ', marcados en CRM: ' + marcados +
      ', ya estaban: ' + yaEstaban +
      ', no encontrados en CRM: ' + noEncontrados.length);
  } catch (e) {}

  return {
    ok: true,
    totalPerfilados: claves.length,
    marcados: marcados,
    yaEstaban: yaEstaban,
    noEncontrados: noEncontrados
  };
}

/**
 * Menú: protege los clientes listados en PERFILADOS.
 * Marca en CRM columna F como "Perfilado" y pinta las filas con fondo azul claro.
 */
function protegerPerfiladosMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(HOJA_PERFILADOS);
  if (!sh) {
    ui.alert('No se encontró la hoja "PERFILADOS".\n\n' +
      'Créela con las columnas: Cliente, Telefono, Agente.');
    return;
  }
  var resultado = marcarPerfiladosEnCRM_(ss);
  var msg = 'Perfilados protegidos:\n' +
    '- Total en hoja PERFILADOS: ' + resultado.totalPerfilados + '\n' +
    '- Marcados como "Perfilado" en CRM (columna F): ' + resultado.marcados + '\n' +
    '- Filas pintadas (fondo azul claro): ' + (resultado.marcados + resultado.yaEstaban) + '\n' +
    '- Ya estaban perfilados en CRM: ' + resultado.yaEstaban + '\n' +
    '- No encontrados en CRM: ' + resultado.noEncontrados.length;
  if (resultado.noEncontrados.length > 0 && resultado.noEncontrados.length <= 15) {
    msg += '\n\nNúmeros no encontrados en CRM:\n- ' + resultado.noEncontrados.join('\n- ');
  }
  ui.alert(msg);

  try {
    registrarAuditoria_(ss, 'PERFILADOS_PROTEGER', '', 'asistente', '',
      'Usuario protegió PERFILADOS: ' + resultado.marcados + ' marcados, ' +
      resultado.yaEstaban + ' ya estaban, ' + resultado.noEncontrados.length + ' no encontrados.');
  } catch (e) {}
}
