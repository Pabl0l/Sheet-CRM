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

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
  var n = datos.length;

  var idxNumero = COL_CRM.NUMERO - 1;
  var idxTipo = COL_CRM.TIPIFICACION - 1;
  var idxAgente = COL_CRM.ASESOR_ASIGNADO - 1;

  var marcados = 0;
  var yaEstaban = 0;
  var esPerfiladoSet = {}; // fila -> true (lookup O(1), evita indexOf O(n))
  var numerosCRM = {};     // num -> fila

  // Matrices para escritura en lote
  var nuevosValores = []; // copia de datos con cambios aplicados
  var nuevosFondos = [];  // matriz de fondos (azul para perfilados, null para otros)

  for (var i = 0; i < n; i++) {
    var f = datos[i];
    var fila = 2 + i;
    var num = normNumero(f[idxNumero]);
    var filaVal = f.slice(); // copiar fila
    var filaBg = new Array(ucol); // fondo por defecto: null

    if (num && perfilados.hasOwnProperty(num)) {
      numerosCRM[num] = fila;
      esPerfiladoSet[fila] = true;

      var tipiActual = str_(f[idxTipo]);
      var agentePerfilado = str_(perfilados[num].agente);

      if (tipiActual.toLowerCase() === ESTADO_PERFILADO.toLowerCase()) {
        yaEstaban++;
        // Siempre rellenar columna W con el agente de PERFILADOS (columna C)
        if (agentePerfilado) {
          filaVal[idxAgente] = agentePerfilado;
        }
      } else {
        filaVal[idxTipo] = ESTADO_PERFILADO;
        if (agentePerfilado) {
          filaVal[idxAgente] = agentePerfilado;
        }
        marcados++;
      }
    }

    // Fondo azul claro para filas perfiladas, null para las demás
    if (esPerfiladoSet[fila]) {
      for (var c = 0; c < ucol; c++) filaBg[c] = '#90D5FF';
    } else {
      for (var c = 0; c < ucol; c++) filaBg[c] = null;
    }

    nuevosValores.push(filaVal);
    nuevosFondos.push(filaBg);
  }

  // Escribir valores modificados en lote (1 llamada API)
  shCRM.getRange(2, 1, n, ucol).setValues(nuevosValores);
  // Escribir fondos en lote (1 llamada API)
  shCRM.getRange(2, 1, n, ucol).setBackgrounds(nuevosFondos);
  SpreadsheetApp.flush();

  // --- REORDENAR: perfiles arriba, resto abajo (manteniendo orden relativo) ---
  var perfiladas = [];
  var resto = [];
  for (var i = 0; i < n; i++) {
    if (esPerfiladoSet[2 + i]) {
      perfiladas.push(nuevosValores[i]);
    } else {
      resto.push(nuevosValores[i]);
    }
  }
  var ordenFinal = perfiladas.concat(resto);
  // Reescribir todo el CRM con el nuevo orden (setValues borra formatos/fondos)
  shCRM.getRange(2, 1, ordenFinal.length, ucol).setValues(ordenFinal);

  // Re-aplicar fondos después del reorden (los fondos se pierden con setValues)
  var fondosOrdenados = [];
  for (var i = 0; i < n; i++) {
    var filaBg = new Array(ucol);
    if (esPerfiladoSet[2 + i]) {
      for (var c = 0; c < ucol; c++) filaBg[c] = '#90D5FF';
    } else {
      for (var c = 0; c < ucol; c++) filaBg[c] = null;
    }
    fondosOrdenados.push(filaBg);
  }
  shCRM.getRange(2, 1, n, ucol).setBackgrounds(fondosOrdenados);
  SpreadsheetApp.flush();

  // Números de PERFILADOS que no existen en CRM: CREAR filas nuevas
  var filasNuevas = [];
  var noEncontrados = [];
  var idxNombre = COL_CRM.NOMBRE - 1;   // columna B
  var idxNumero = COL_CRM.NUMERO - 1;   // columna D
  var idxTipo = COL_CRM.TIPIFICACION - 1; // columna F
  var idxAgente = COL_CRM.ASESOR_ASIGNADO - 1; // columna W

  for (var k = 0; k < claves.length; k++) {
    if (!numerosCRM[claves[k]]) {
      var p = perfilados[claves[k]];
      var filaNueva = new Array(ucol);
      filaNueva[idxNombre] = p.cliente;   // columna B = Nombre
      filaNueva[idxNumero] = p.telefono;  // columna D = Teléfono
      filaNueva[idxTipo] = ESTADO_PERFILADO; // columna F = "Perfilado"
      if (p.agente) {
        filaNueva[idxAgente] = p.agente;  // columna W = Agente de PERFILADOS
      }
      filasNuevas.push(filaNueva);
      noEncontrados.push(claves[k]);
    }
  }

  var filasCreadas = filasNuevas.length;

  // Agregar filas nuevas al final del CRM (1 llamada API)
  if (filasCreadas > 0) {
    var filaInicioNuevas = last + 1;
    shCRM.getRange(filaInicioNuevas, 1, filasCreadas, ucol).setValues(filasNuevas);
    // Pintar filas nuevas de fondo azul claro
    var fondosNuevos = [];
    for (var fn = 0; fn < filasCreadas; fn++) {
      var filaBg = new Array(ucol);
      for (var c = 0; c < ucol; c++) filaBg[c] = '#90D5FF';
      fondosNuevos.push(filaBg);
    }
    shCRM.getRange(filaInicioNuevas, 1, filasCreadas, ucol).setBackgrounds(fondosNuevos);
    SpreadsheetApp.flush();
  }

  // --- REORDENAR: perfiles arriba (incluyendo los recién creados), resto abajo ---
  var perfiladas = [];
  var resto = [];
  for (var i = 0; i < n; i++) {
    if (esPerfiladoSet[2 + i]) {
      perfiladas.push(nuevosValores[i]);
    } else {
      resto.push(nuevosValores[i]);
    }
  }
  // Los recién creados también son perfilados: van arriba
  var perfiladasConNuevas = perfiladas.concat(filasNuevas);
  var ordenFinal = perfiladasConNuevas.concat(resto);
  var totalOrdenadas = ordenFinal.length;
  // Reescribir todo el CRM con el nuevo orden (setValues borra formatos/fondos)
  shCRM.getRange(2, 1, totalOrdenadas, ucol).setValues(ordenFinal);

  // Re-aplicar fondos después del reorden (los fondos se pierden con setValues)
  var fondosOrdenados = [];
  for (var i = 0; i < totalOrdenadas; i++) {
    var filaBg = new Array(ucol);
    var esPerfilado = (i < perfiladasConNuevas.length);
    if (esPerfilado) {
      for (var c = 0; c < ucol; c++) filaBg[c] = '#90D5FF';
    } else {
      for (var c = 0; c < ucol; c++) filaBg[c] = null;
    }
    fondosOrdenados.push(filaBg);
  }
  shCRM.getRange(2, 1, totalOrdenadas, ucol).setBackgrounds(fondosOrdenados);
  SpreadsheetApp.flush();

  // Auditoría (resumen)
  try {
    registrarAuditoria_(ss, 'PERFILADOS_PROCESAR', '', 'asistente', '',
      'Perfilados procesados: ' + claves.length +
      ', marcados en CRM: ' + marcados +
      ', ya estaban: ' + yaEstaban +
      ', filas creadas en CRM: ' + filasCreadas +
      ', no encontrados: ' + noEncontrados.length +
      ', ordenados arriba en CRM.');
  } catch (e) {}

  return {
    ok: true,
    totalPerfilados: resultadoPerfilados.totalFilas,
    marcados: marcados,
    yaEstaban: yaEstaban,
    filasCreadas: filasCreadas,
    noEncontrados: noEncontrados,
    sinNormalizar: resultadoPerfilados.sinNormalizar,
    duplicadosInternos: resultadoPerfilados.duplicadosInternos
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
}
