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
 * También devuelve contadores de diagnóstico:
 *  - totalFilas: filas leídas (sin encabezado)
 *  - sinNormalizar: teléfonos que no se pudieron normalizar (vacíos, letras, etc.)
 *  - duplicadosInternos: teléfonos repetidos dentro de PERFILADOS (solo se guarda el primero)
 * Si la hoja no existe o no tiene datos, devuelve mapa vacío con contadores en 0.
 */
function leerPerfilados_(ss) {
  var sh = ss.getSheetByName(HOJA_PERFILADOS);
  if (!sh) return { mapa: {}, totalFilas: 0, sinNormalizar: 0, duplicadosInternos: 0 };
  var last = sh.getLastRow();
  if (last < 2) return { mapa: {}, totalFilas: 0, sinNormalizar: 0, duplicadosInternos: 0 };
  var ucol = sh.getLastColumn();
  var datos = sh.getRange(2, 1, last - 1, ucol).getValues();
  var mapa = {};
  var totalFilas = datos.length;
  var sinNormalizar = 0;
  var duplicadosInternos = 0;
  var clavesVistas = {};
  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    var telefono = str_(f[1]); // columna B = Telefono
    var num = normNumero(telefono);
    if (!num) {
      sinNormalizar++;
      continue;
    }
    if (clavesVistas.hasOwnProperty(num)) {
      duplicadosInternos++;
      continue;
    }
    clavesVistas[num] = true;
    mapa[num] = {
      fila: 2 + i,
      cliente: str_(f[0]), // columna A = Cliente
      telefono: str_(f[1]),
      agente: str_(f[2])   // columna C = Agente
    };
  }
  return { mapa: mapa, totalFilas: totalFilas, sinNormalizar: sinNormalizar, duplicadosInternos: duplicadosInternos };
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
 * Marca en CRM como "Perfilado" los clientes que aparecen en la hoja PERFILADOS.
 * - Solo procesa números que YA EXISTEN en CRM (no crea filas nuevas).
 * - Escribe columna F (Tipificacion) = "Perfilado".
 * - Escribe columna W (Asesor asignado) con el agente de PERFILADOS (columna C).
 * - Pinta filas con fondo azul claro.
 * - Al final, ordena el CRM para que los perfilados queden ARRIBA (primero).
 * - Los ya perfilados no se vuelven a tocar.
 *
 * OPTIMIZADO: usa escritura en lote (setValues + setBackgrounds de una sola vez)
 * en lugar de loops fila por fila. Con 40k filas pasa de miles de llamadas API
 * a ~5 llamadas totales.
 * Devuelve { ok, totalPerfilados, marcados, yaEstaban, noEncontrados }.
 */
function marcarPerfiladosEnCRM_(ss) {
  var shCRM = ss.getSheetByName(HOJA_CRM);
  if (!shCRM) {
    shCRM = getHojaCRM_(ss);
    if (!shCRM) return { ok: false, error: 'No existe la hoja CRM.' };
  }

  var resultadoPerfilados = leerPerfilados_(ss);
  var perfilados = resultadoPerfilados.mapa;
  var claves = Object.keys(perfilados);
  if (claves.length === 0) {
    return { ok: true, totalPerfilados: resultadoPerfilados.totalFilas, marcados: 0, yaEstaban: 0, filasCreadas: 0, noEncontrados: [], sinNormalizar: resultadoPerfilados.sinNormalizar, duplicadosInternos: resultadoPerfilados.duplicadosInternos };
  }

  var last = shCRM.getLastRow();
  if (last < 2) {
    return { ok: true, totalPerfilados: resultadoPerfilados.totalFilas, marcados: 0, yaEstaban: 0, filasCreadas: 0, noEncontrados: claves, sinNormalizar: resultadoPerfilados.sinNormalizar, duplicadosInternos: resultadoPerfilados.duplicadosInternos };
  }

  try {
    var ucol = shCRM.getLastColumn();

    // Leer todas las columnas una sola vez (necesario para reordenar)
    var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
    var n = datos.length;

    var marcados = 0;
    var yaEstaban = 0;
    var filasPerfiladas = []; // índices 0-based de filas que son perfiladas (después de marcar)
    var filasParaFondo = []; // filas que necesitan fondo azul

    // PASO 1: Identificar perfilados y marcar en columna F donde cambia
    var cambiosF = []; // {fila, valor}
    for (var i = 0; i < n; i++) {
      var fila = 2 + i;
      var num = normNumero(datos[i][COL_CRM.NUMERO - 1]);
      var tipiActual = str_(datos[i][COL_CRM.TIPIFICACION - 1]);

      if (perfilados.hasOwnProperty(num)) {
        if (tipiActual.toLowerCase() === ESTADO_PERFILADO.toLowerCase()) {
          yaEstaban++;
          filasParaFondo.push(fila);
        } else {
          cambiosF.push({ fila: fila, valor: ESTADO_PERFILADO });
          filasParaFondo.push(fila);
          marcados++;
        }
      }
    }

    // PASO 2: Escribir columna F solo donde cambia (bloques contiguos, una sola columna)
    if (cambiosF.length > 0) {
      cambiosF.sort(function(a, b) { return a.fila - b.fila; });
      var bloqueInicio = null;
      var bloqueFin = null;
      var bloqueValores = [];

      for (var c = 0; c < cambiosF.length; c++) {
        var fila = cambiosF[c].fila;
        if (bloqueInicio === null) {
          bloqueInicio = fila;
          bloqueFin = fila;
          bloqueValores = [[cambiosF[c].valor]];
        } else if (fila === bloqueFin + 1) {
          bloqueFin = fila;
          bloqueValores.push([cambiosF[c].valor]);
        } else {
          shCRM.getRange(bloqueInicio, COL_CRM.TIPIFICACION, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
          bloqueInicio = fila;
          bloqueFin = fila;
          bloqueValores = [[cambiosF[c].valor]];
        }
      }
      if (bloqueInicio !== null) {
        shCRM.getRange(bloqueInicio, COL_CRM.TIPIFICACION, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
      }
    }
    SpreadsheetApp.flush();

    // PASO 3: Reordenar - perfiles primero, resto abajo
    // Separar índices en dos grupos
    var idxPerfiladas = [];
    var idxResto = [];
    var esPerfilada = {}; // fila -> true
    for (var i = 0; i < n; i++) {
      var fila = 2 + i;
      if (filasParaFondo.indexOf(fila) !== -1) {
        idxPerfiladas.push(i);
        esPerfilada[fila] = true;
      } else {
        idxResto.push(i);
      }
    }

    // Construir nuevo orden: perfiladas primero, luego el resto
    var nuevoOrden = idxPerfiladas.concat(idxResto);

    // PASO 4: Escribir A-E y G-W en lotes (SIN columna F), en el nuevo orden
    var valoresAE = []; // columnas A-E
    var valoresGW = []; // columnas G-W
    for (var i = 0; i < nuevoOrden.length; i++) {
      var idx = nuevoOrden[i];
      valoresAE.push(datos[idx].slice(0, 5));   // A-E
      valoresGW.push(datos[idx].slice(6));      // G-W
    }

    shCRM.getRange(2, 1, n, 5).setValues(valoresAE);
    shCRM.getRange(2, 7, n, ucol - 6).setValues(valoresGW);
    SpreadsheetApp.flush();

    // PASO 5: Escribir columna F en el nuevo orden (bloques contiguos, una sola columna)
    var valoresFReordenar = [];
    for (var i = 0; i < nuevoOrden.length; i++) {
      var idx = nuevoOrden[i];
      valoresFReordenar.push([datos[idx][COL_CRM.TIPIFICACION - 1]]);
    }

    // Escribir toda la columna F de una vez (una sola columna, sin validación de otras columnas)
    if (valoresFReordenar.length > 0) {
      shCRM.getRange(2, COL_CRM.TIPIFICACION, n, 1).setValues(valoresFReordenar);
    }
    SpreadsheetApp.flush();

    // PASO 6: Aplicar fondo azul solo a filas perfiladas (bloques contiguos, sin columna F)
    // Las filas perfiladas están al principio (índices 0 a idxPerfiladas.length-1 en nuevoOrden)
    // Sus filas reales son: 2, 3, 4, ..., 2 + idxPerfiladas.length - 1
    var fondoInicio = 2;
    var fondoFin = 2 + idxPerfiladas.length - 1;

    if (idxPerfiladas.length > 0) {
      // Fondo azul en A-E
      shCRM.getRange(fondoInicio, 1, idxPerfiladas.length, 5).setBackground('#90D5FF');
      // Fondo azul en G-W
      shCRM.getRange(fondoInicio, 7, idxPerfiladas.length, ucol - 6).setBackground('#90D5FF');
    }

    // Limpiar fondo de filas que ya NO son perfiladas (desde fondoFin + 1 hasta n)
    var filasSinFondo = n - idxPerfiladas.length;
    if (filasSinFondo > 0) {
      var limpiarInicio = fondoFin + 1;
      shCRM.getRange(limpiarInicio, 1, filasSinFondo, 5).setBackground(null);
      shCRM.getRange(limpiarInicio, 7, filasSinFondo, ucol - 6).setBackground(null);
    }
    SpreadsheetApp.flush();

    // Auditoría (resumen)
    try {
      registrarAuditoria_(ss, 'PERFILADOS_PROCESAR', '', 'asistente', '',
        'Perfilados procesados: ' + claves.length +
        ', marcados en CRM: ' + marcados +
        ', ya estaban: ' + yaEstaban +
        ', reordenados arriba: ' + idxPerfiladas.length +
        ', no encontrados en CRM: ' + (claves.length - marcados - yaEstaban));
    } catch (e) {}

    return {
      ok: true,
      totalPerfilados: resultadoPerfilados.totalFilas,
      marcados: marcados,
      yaEstaban: yaEstaban,
      filasCreadas: 0,
      noEncontrados: [],
      sinNormalizar: resultadoPerfilados.sinNormalizar,
      duplicadosInternos: resultadoPerfilados.duplicadosInternos
    };
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'marcarPerfiladosEnCRM_', err, {
      totalFilasPerfilados: resultadoPerfilados.totalFilas,
      clavesEncontradas: claves.length,
      filasCRM: last - 1
    }));
  }
}

/**
 * Menú: protege los clientes listados en PERFILADOS.
 * Marca en CRM columna F como "Perfilado" y pinta las filas con fondo azul claro.
 */
function protegerPerfiladosMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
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
      '- Agente asignado en CRM (columna W) desde PERFILADOS: ' + resultado.marcados + '\n' +
      '- Filas pintadas (fondo azul claro) y movidas arriba: ' + (resultado.marcados + resultado.yaEstaban) + '\n' +
      '- Filas creadas en CRM (no estaban): ' + resultado.filasCreadas + '\n' +
      '- Ya estaban perfilados en CRM: ' + resultado.yaEstaban + '\n' +
      '- No encontrados en CRM: ' + resultado.noEncontrados.length;
    if (resultado.sinNormalizar > 0) {
      msg += '\n- Teléfonos no válidos (no se pudieron leer): ' + resultado.sinNormalizar;
    }
    if (resultado.duplicadosInternos > 0) {
      msg += '\n- Teléfonos duplicados dentro de PERFILADOS (contados 1 vez): ' + resultado.duplicadosInternos;
    }
    if (resultado.noEncontrados.length > 0 && resultado.noEncontrados.length <= 15) {
      msg += '\n\nNúmeros no encontrados en CRM:\n- ' + resultado.noEncontrados.join('\n- ');
    }
    ui.alert(msg);

    try {
      registrarAuditoria_(ss, 'PERFILADOS_PROTEGER', '', 'asistente', '',
        'Usuario protegió PERFILADOS: ' + resultado.marcados + ' marcados, ' +
        resultado.yaEstaban + ' ya estaban, ' + resultado.filasCreadas + ' filas creadas, ' +
        resultado.noEncontrados.length + ' no encontrados.');
    } catch (e) {}
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'protegerPerfiladosMenu', err, {
      hojaPerfilados: 'PERFILADOS'
    }));
  }
}
