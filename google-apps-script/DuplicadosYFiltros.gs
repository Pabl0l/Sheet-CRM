/**
 * Ascend CRM — Detección de duplicados y filtros (movimiento por estado)
 * ---------------------------------------------------------------------------
 * Duplicados en CRM y en hojas de agentes, mover filas por estado,
 * organizar lista, mezclar clientes, limpiar/borrar hojas de agentes.
 */

// =========================================================================
// 9. FILTROS (movimiento por estado, organizar, duplicados)
// =========================================================================

var COLOR_ROJO = '#ED5845';
var COLOR_AMARILLO = '#FFF2CC';
var COLOR_VERDE = '#A6CC9B';

var ORDEN_ESTADOS = ['perfilado', 'followup', 'abierto', 'en curso', 'conectado', 'mal momento', 'not interest', 'nuevo'];
var ORDEN_ORGANIZAR = ['perfilado', 'followup', 'abierto', 'en curso', 'conectado', 'nuevo', 'mal momento', 'not interest'];
var ESTADOS_MAL_MOMENTO = ['mal momento', 'not interest', 'not interes'];
var ESTADO_CONECTADO = 'conectado';

function organizarListaMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var hoja = ss.getActiveSheet();
    var nombreHoja = hoja.getName();

    // No organizar hojas del sistema ni de resumen (no tienen filas de clientes).
    if (nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
        || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES
        || nombreHoja === HOJA_ERRORES || nombreHoja === HOJA_DATOS) {
      ui.alert('No se puede organizar la hoja "' + nombreHoja + '".\n\nUsa esta opción desde la hoja CRM o desde una hoja de agente ("Nombre - EXTENSION").');
      return;
    }

    var ultimaFila = hoja.getLastRow();
    if (ultimaFila < 2) {
      ui.alert('La hoja "' + nombreHoja + '" no tiene datos para organizar.');
      return;
    }

    // Columnas reales de datos: B(2)..W(23). Columna A (1) se ignora.
    // Usar un rango fijo evita leer columnas vacías lejanas (getLastColumn)
    // que hincharían el rango y causarían timeout en CRMs grandes (44k+ filas).
    var COL_INICIO = 2;   // B
    var COL_FIN = COL_CRM.ASESOR_ASIGNADO; // W = 23
    var numCols = COL_FIN - COL_INICIO + 1; // 22 columnas
    var n = ultimaFila - 1;

    // 1. Leer todos los datos de una sola vez (1 llamada a la API)
    var datos = hoja.getRange(2, COL_INICIO, n, numCols).getValues();

    // 2. Separar filas con datos (tienen número en columna D -> índice 2 dentro del rango B..W)
    //    de las filas vacías. Las vacías se dejan al final y no se reordenan.
    var idxNumero = COL_CRM.NUMERO - COL_INICIO;   // 4 - 2 = 2
    var idxEstado = COL_CRM.TIPIFICACION - COL_INICIO; // 6 - 2 = 4

    var filasConDatos = [];
    var filasVacias = [];
    for (var i = 0; i < n; i++) {
      var numero = str_(datos[i][idxNumero]);
      if (numero) {
        filasConDatos.push(i);
      } else {
        filasVacias.push(i);
      }
    }

    if (filasConDatos.length === 0) {
      ui.alert('No hay filas con datos para organizar en la hoja "' + nombreHoja + '".');
      return;
    }

    // 3. Calcular orden de prioridad para cada fila según el estado (columna F)
    var filasConOrden = [];
    for (var x = 0; x < filasConDatos.length; x++) {
      var i = filasConDatos[x];
      var valorF = String(datos[i][idxEstado] || '').toLowerCase();
      var orden = ORDEN_ORGANIZAR.indexOf(valorF);
      if (orden === -1) orden = 999; // estados desconocidos van al final
      filasConOrden.push({ orden: orden, indice: i });
    }

    // 4. Ordenar por prioridad (menor número = primero)
    filasConOrden.sort(function (a, b) { return a.orden - b.orden; });

    // 5. Construir array reordenado en memoria: datos ordenados + filas vacías al final
    var datosOrdenados = [];
    for (var k = 0; k < filasConOrden.length; k++) {
      datosOrdenados.push(datos[filasConOrden[k].indice]);
    }
    for (var v = 0; v < filasVacias.length; v++) {
      datosOrdenados.push(datos[filasVacias[v]]);
    }

    // 6. Escribir en lotes pequeños para evitar el timeout de 30s de Apps Script.
    //    Un setValues de 44k+ filas x 22 columnas en una sola llamada supera el límite.
    var TAMANO_LOTE = 3000; // filas por llamada API
    var filasEscritas = 0;
    for (var loteIni = 0; loteIni < datosOrdenados.length; loteIni += TAMANO_LOTE) {
      var loteFin = Math.min(loteIni + TAMANO_LOTE, datosOrdenados.length);
      var loteDatos = datosOrdenados.slice(loteIni, loteFin);
      var filaInicioHoja = 2 + loteIni;
      hoja.getRange(filaInicioHoja, COL_INICIO, loteDatos.length, numCols).setValues(loteDatos);
      filasEscritas += loteDatos.length;
      // Liberar memoria entre lotes para evitar acumulación
      SpreadsheetApp.flush();
    }

    // 7. Limpiar filas sobrantes (quedaban entre medio y ahora todas las vacías van al final)
    var filasOcupadas = datosOrdenados.length;
    var filasSobrantes = n - filasOcupadas;
    if (filasSobrantes > 0) {
      hoja.getRange(2 + filasOcupadas, COL_INICIO, filasSobrantes, numCols).clearContent();
    }

    SpreadsheetApp.flush();
    ui.alert('Lista organizada por prioridad de estado.\n\nFilas ordenadas: ' + filasConDatos.length + '\nEscritas en lotes de ' + TAMANO_LOTE + '.\nHoja: ' + nombreHoja);
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'organizarListaMenu', err, {
      hoja: hoja ? hoja.getName() : 'desconocida',
      ultimaFila: ultimaFila ? ultimaFila : 0
    }));
  }
}

// =========================================================================
// 9.5. LIMPIAR HOJAS DE AGENTES (mantener las hojas, vaciar datos)
// =========================================================================

/**
 * Limpia el contenido de datos de las hojas de agentes (mantiene las hojas y encabezados)
 * y libera la columna "Asesor asignado" en la hoja CRM para que esos clientes
 * queden disponibles para una nueva distribución.
 */
function limpiarHojasAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var shCRM = getHojaCRM_(ss);

    // Contar clientes actualmente asignados en CRM
    var clientesAsignados = 0;
    if (shCRM.getLastRow() >= 2) {
      var ucolCRM = shCRM.getLastColumn();
      var datosCRM = shCRM.getRange(2, 1, shCRM.getLastRow() - 1, ucolCRM).getValues();
      for (var i = 0; i < datosCRM.length; i++) {
        if (str_(datosCRM[i][COL_CRM.ASESOR_ASIGNADO - 1]) !== '') {
          clientesAsignados++;
        }
      }
    }

    if (clientesAsignados === 0) {
      ui.alert('No hay clientes asignados a ningún agente. No hay nada que limpiar.');
      return;
    }

    var confirmacion = ui.alert(
      'Limpiar hojas de agentes',
      'Esto vaciará el contenido de las 7 hojas de agentes y liberará ' +
      clientesAsignados + ' cliente(s) en la hoja CRM.\n\n' +
      'Los clientes seguirán en CRM pero quedarán SIN asignar.\n' +
      'Las hojas de agentes se mantendrán (solo se vacían sus datos).\n\n¿Estás seguro?',
      ui.ButtonSet.YES_NO
    );

    if (confirmacion !== ui.Button.YES) return;

    var hojasVaciadas = 0;
    var totalFilasBorradas = 0;
    var numerosHojaAVaciar = []; // números de teléfono de hojas que se vaciarán

    // 1. Vaciar cada hoja de agente (mantener encabezados en fila 1)
    // Se procesan todas las hojas con formato "Nombre - EXTENSION",
    // sin depender de una lista hardcodeada de extensiones.
    var hojas = ss.getSheets();
    for (var s = 0; s < hojas.length; s++) {
      var sh = hojas[s];
      var nombreHoja = sh.getName();
      // Ignorar hojas del sistema
      if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
          || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES || nombreHoja === HOJA_ERRORES) continue;
      var idx = nombreHoja.lastIndexOf(' - ');
      if (idx !== -1) {
        var ext = str_(nombreHoja.substring(idx + 3));
        if (ext) {
          // Es una hoja de agente
          if (sh.getLastRow() > 1) {
            // Recolectar números antes de vaciar, para limpiar W en CRM después
            var datosHoja = sh.getRange(2, COL_CRM.NUMERO, sh.getLastRow() - 1, 1).getValues();
            for (var dh = 0; dh < datosHoja.length; dh++) {
              var numHoja = normNumero(str_(datosHoja[dh][0]));
              if (numHoja) numerosHojaAVaciar.push(numHoja);
            }
            var filas = sh.getLastRow() - 1;
            sh.getRange(2, 1, filas, sh.getLastColumn()).clearContent();
            totalFilasBorradas += filas;
          }
          hojasVaciadas++;
        }
      }
    }

    // 2. Limpiar columna W (Asesor asignado) en CRM para clientes que estaban
    //    en hojas de agente vaciadas. Evita huérfanos: asesor asignado en W
    //    pero sin hoja de agente activa (rompería la regla de una sola asignación).
    if (numerosHojaAVaciar.length > 0) {
      var lastCRM = shCRM.getLastRow();
      if (lastCRM >= 2) {
        var datosCRM = shCRM.getRange(2, COL_CRM.NUMERO, lastCRM - 1, COL_CRM.ASESOR_ASIGNADO - COL_CRM.NUMERO + 1).getValues();
        var cambiosW = []; // { fila, valor: '' }
        for (var i = 0; i < datosCRM.length; i++) {
          var numCRM = normNumero(str_(datosCRM[i][0]));
          var asesorActual = str_(datosCRM[i][COL_CRM.ASESOR_ASIGNADO - COL_CRM.NUMERO]);
          if (numCRM && asesorActual && numerosHojaAVaciar.indexOf(numCRM) !== -1) {
            cambiosW.push({ fila: 2 + i, valor: '' });
          }
        }
        if (cambiosW.length > 0) {
          cambiosW.sort(function(a, b) { return a.fila - b.fila; });
          var bloqueInicio = null;
          var bloqueFin = null;
          var bloqueValores = [];
          for (var c = 0; c < cambiosW.length; c++) {
            var fila = cambiosW[c].fila;
            if (bloqueInicio === null) {
              bloqueInicio = fila;
              bloqueFin = fila;
              bloqueValores = [['']];
            } else if (fila === bloqueFin + 1) {
              bloqueFin = fila;
              bloqueValores.push(['']);
            } else {
              shCRM.getRange(bloqueInicio, COL_CRM.ASESOR_ASIGNADO, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
              bloqueInicio = fila;
              bloqueFin = fila;
              bloqueValores = [['']];
            }
          }
          if (bloqueInicio !== null) {
            shCRM.getRange(bloqueInicio, COL_CRM.ASESOR_ASIGNADO, bloqueFin - bloqueInicio + 1, 1).setValues(bloqueValores);
          }
        }
      }
    }

    SpreadsheetApp.flush();

    // 3. Registrar auditoría
    registrarAuditoria_(ss, 'LIMPIAR_HOJAS_AGENTES', '', 'asistente', '',
      'Se vaciaron ' + hojasVaciadas + ' hoja(s) de agente (' + totalFilasBorradas + ' fila(s) de datos). ' +
      'Columna W de CRM limpiada para ' + numerosHojaAVaciar.length + ' número(s) de teléfono (huérfanos).');

    ui.alert(
      '✅ Hojas de agentes limpiadas.\n\n' +
      'Hojas vaciadas: ' + hojasVaciadas + '\n' +
      'Filas de datos borradas: ' + totalFilasBorradas + '\n\n' +
      'Columna W (Asesor asignado) en CRM limpiada para clientes huérfanos.\n' +
      'Los clientes con Tipificación != "Nuevo" ya no aparecen en futuras distribuciones.\n' +
    'Ya puedes volver a usar "Distribuir a agentes" para los clientes que sigan como "Nuevo".'
  );
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'limpiarHojasAgentesMenu', err, {
      hojasVaciadas: hojasVaciadas ? hojasVaciadas : 0,
      filasBorradas: totalFilasBorradas ? totalFilasBorradas : 0
    }));
  }
}

// =========================================================================
// 9.6. DETECTAR DUPLICADOS ENTRE HOJAS DE AGENTES
// =========================================================================

/**
 * Menú: detecta duplicados de teléfono SOLO entre las hojas de agentes
 * (no toca CRM ni Perfilados). Muestra un diálogo con los teléfonos
 * que aparecen en más de una hoja de agente.
 */
function detectarDuplicadosEntreAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var resultado = detectarDuplicadosEntreAgentesServidor(ss);
    var html = HtmlService.createHtmlOutputFromFile('DuplicadosEntreAgentes')
      .setWidth(700)
      .setHeight(500);
    // Pasar los resultados como parámetro mediante PropertiesService temporal
    var scriptProps = PropertiesService.getScriptProperties();
    scriptProps.setProperty('dup_entre_agentes_json', JSON.stringify(resultado));
    ui.showModalDialog(html, 'Duplicados entre hojas de agentes');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'detectarDuplicadosEntreAgentesMenu', err, {}));
  }
}

/**
 * Detecta teléfonos duplicados solo entre hojas de agentes (no CRM, no Perfilados).
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @return {Object} { totalHojas, totalTelefonos, totalDuplicados, grupos: [{numero, hojas: [{nombre, extension}], count}] }
 */
function detectarDuplicadosEntreAgentesServidor(ss) {
  var hojas = ss.getSheets();
  var hojasAgente = [];
  for (var s = 0; s < hojas.length; s++) {
    var sh = hojas[s];
    var nombreHoja = sh.getName();
    // Ignorar hojas del sistema
    if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
        || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      if (ext) {
        hojasAgente.push({ sheet: sh, nombre: nombreHoja, ext: ext });
      }
    }
  }

  // Indexar teléfonos -> lista de hojas donde aparecen
  var mapaTelefonos = {}; // numero normalizado -> [{nombre, extension, fila}]
  var totalTelefonos = 0;

  for (var h = 0; h < hojasAgente.length; h++) {
    var sh = hojasAgente[h].sheet;
    var lastAg = sh.getLastRow();
    if (lastAg < 2) continue;

    // Leer columna D (Numero) y columna B (Nombre) para contexto
    var datos = sh.getRange(2, COL_CRM.NOMBRE, lastAg - 1, COL_CRM.NUMERO).getValues();
    for (var i = 0; i < datos.length; i++) {
      var nombre = str_(datos[i][COL_CRM.NOMBRE - COL_CRM.NOMBRE]);
      var numero = normNumero(str_(datos[i][COL_CRM.NUMERO - COL_CRM.NOMBRE]));
      if (!numero) continue;

      totalTelefonos++;
      if (!mapaTelefonos[numero]) {
        mapaTelefonos[numero] = [];
      }
      mapaTelefonos[numero].push({
        hoja: hojasAgente[h].nombre,
        extension: hojasAgente[h].ext,
        fila: 2 + i,
        nombreCliente: nombre
      });
    }
  }

  // Filtrar solo los que aparecen en más de una hoja
  var grupos = [];
  for (var num in mapaTelefonos) {
    var apariciones = mapaTelefonos[num];
    if (apariciones.length > 1) {
      // Verificar que sean en hojas distintas (un mismo teléfono puede aparecer 2 veces en la misma hoja)
      var hojasDistintas = {};
      for (var a = 0; a < apariciones.length; a++) {
        hojasDistintas[apariciones[a].hoja] = true;
      }
      var clavesHoja = Object.keys(hojasDistintas);
      if (clavesHoja.length > 1) {
        grupos.push({
          numero: num,
          hojas: apariciones,
          count: clavesHoja.length
        });
      }
    }
  }

  // Ordenar por número de hojas (más duplicados primero)
  grupos.sort(function(a, b) { return b.count - a.count; });

  return {
    totalHojas: hojasAgente.length,
    totalTelefonos: totalTelefonos,
    totalDuplicados: grupos.length,
    grupos: grupos
  };
}

/**
 * Wrapper para que el HTML lea los resultados del duplicado desde PropertiesService.
 */
function obtenerDuplicadosEntreAgentesJSON() {
  var scriptProps = PropertiesService.getScriptProperties();
  var json = scriptProps.getProperty('dup_entre_agentes_json');
  scriptProps.deleteProperty('dup_entre_agentes_json');
  return json || null;
}

// =========================================================================
// 9.7. MARCAR DUPLICADOS ENTRE AGENTES
// =========================================================================

/**
 * Menú: marca duplicados de teléfono entre hojas de agentes.
 * El duplicado más importante se marca de verde, los demás de rojo y se mueven al final de su hoja.
 * Solo afecta hojas de agentes, no toca CRM ni Perfilados.
 */
function marcarDuplicadosEntreAgentesMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var resultado = marcarDuplicadosEntreAgentesServidor(ss);
    var scriptProps = PropertiesService.getScriptProperties();
    scriptProps.setProperty('marcar_dup_entre_agentes_json', JSON.stringify(resultado));
    var html = HtmlService.createHtmlOutputFromFile('MarcarDuplicadosEntreAgentes')
      .setWidth(700)
      .setHeight(500);
    ui.showModalDialog(html, 'Marcar duplicados entre agentes');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'marcarDuplicadosEntreAgentesMenu', err, {}));
  }
}

/**
 * Marca duplicados de teléfono entre hojas de agentes.
 * - El duplicado más importante (primera hoja alfabéticamente) se marca de VERDE.
 * - Los duplicados menos importantes se marcan de ROJO y se mueven al final de su hoja.
 * Solo afecta hojas de agentes, no CRM ni Perfilados.
 */
function marcarDuplicadosEntreAgentesServidor(ss) {
  var hojas = ss.getSheets();
  var hojasAgente = [];
  for (var s = 0; s < hojas.length; s++) {
    var sh = hojas[s];
    var nombreHoja = sh.getName();
    if (nombreHoja === HOJA_CRM || nombreHoja === HOJA_CONFIG_AGENTES || nombreHoja === HOJA_LOTES
        || nombreHoja === HOJA_AUDITORIA || nombreHoja === HOJA_ASIGNACIONES) continue;
    var idx = nombreHoja.lastIndexOf(' - ');
    if (idx !== -1) {
      var ext = str_(nombreHoja.substring(idx + 3));
      if (ext) hojasAgente.push({ sheet: sh, nombre: nombreHoja, ext: ext });
    }
  }

  // Ordenar hojas alfabéticamente para determinar cuál es "más importante"
  hojasAgente.sort(function(a, b) { return a.nombre.localeCompare(b.nombre); });

  // Indexar teléfonos -> lista de apariciones
  var mapaTelefonos = {}; // numero normalizado -> [{hoja, nombre, extension, fila, nombreCliente}]
  var totalTelefonos = 0;

  for (var h = 0; h < hojasAgente.length; h++) {
    var sh = hojasAgente[h].sheet;
    var lastAg = sh.getLastRow();
    if (lastAg < 2) continue;

    var datos = sh.getRange(2, COL_CRM.NOMBRE, lastAg - 1, COL_CRM.NUMERO).getValues();
    for (var i = 0; i < datos.length; i++) {
      var nombreCliente = str_(datos[i][COL_CRM.NOMBRE - COL_CRM.NOMBRE]);
      var numero = normNumero(str_(datos[i][COL_CRM.NUMERO - COL_CRM.NUMERO]));
      if (!numero) continue;

      totalTelefonos++;
      if (!mapaTelefonos[numero]) {
        mapaTelefonos[numero] = [];
      }
      mapaTelefonos[numero].push({
        hoja: hojasAgente[h].nombre,
        nombreHojaObj: hojasAgente[h],
        extension: hojasAgente[h].ext,
        fila: 2 + i,
        nombreCliente: nombreCliente
      });
    }
  }

  // Filtrar solo los que aparecen en más de una hoja DISTINTA
  var grupos = [];
  for (var num in mapaTelefonos) {
    var apariciones = mapaTelefonos[num];
    var hojasDistintas = {};
    for (var a = 0; a < apariciones.length; a++) {
      hojasDistintas[apariciones[a].hoja] = true;
    }
    var clavesHoja = Object.keys(hojasDistintas);
    if (clavesHoja.length > 1) {
      grupos.push({
        numero: num,
        hojas: apariciones,
        count: clavesHoja.length
      });
    }
  }

  // Ordenar por cantidad de hojas (más duplicados primero)
  grupos.sort(function(a, b) { return b.count - a.count; });

  // Colores
  var COLOR_VERDE = '#A6CC9B'; // más importante
  var COLOR_ROJO = '#ED5845';  // menos importante

  var totalMarcadosVerde = 0;
  var totalMarcadosRojo = 0;
  var totalMovidos = 0;

  // Procesar cada grupo de duplicados
  for (var g = 0; g < grupos.length; g++) {
    var grupo = grupos[g];
    var apariciones = grupo.hojas;

    // Ordenar apariciones por nombre de hoja (alfabéticamente)
    apariciones.sort(function(a, b) { return a.hoja.localeCompare(b.hoja); });

    // El primero es el más importante -> VERDE
    var primera = apariciones[0];
    try {
      primera.nombreHojaObj.sheet.getRange(primera.fila, 1, 1, 21).setBackground(COLOR_VERDE);
      totalMarcadosVerde++;
    } catch (e) {}

    // Los demás -> ROJO y marcar para mover al final
    for (var k = 1; k < apariciones.length; k++) {
      var ap = apariciones[k];
      try {
        ap.nombreHojaObj.sheet.getRange(ap.fila, 1, 1, 21).setBackground(COLOR_ROJO);
        totalMarcadosRojo++;
      } catch (e) {}
    }
  }

  // Ahora mover las filas marcadas de rojo al final de cada hoja
  // Recolectar filas a mover por hoja
  var filasMoverPorHoja = {}; // nombreHoja -> [filas]
  for (var g = 0; g < grupos.length; g++) {
    var grupo = grupos[g];
    var apariciones = grupo.hojas;
    for (var k = 1; k < apariciones.length; k++) {
      var ap = apariciones[k];
      if (!filasMoverPorHoja[ap.hoja]) filasMoverPorHoja[ap.hoja] = [];
      filasMoverPorHoja[ap.hoja].push(ap.fila);
    }
  }

  // Para cada hoja, reescribir moviendo filas marcadas al final
  for (var hojaNombre in filasMoverPorHoja) {
    var filasMover = filasMoverPorHoja[hojaNombre].sort(function(a, b) { return b - a; }); // descendente
    var sh = ss.getSheetByName(hojaNombre);
    if (!sh) continue;

    var lastAg = sh.getLastRow();
    if (lastAg < 2) continue;

    var numCols = sh.getLastColumn();
    var datos = sh.getRange(2, 1, lastAg - 1, numCols).getValues();

    var filasMantener = [];
    var filasMoverDatos = [];

    // Identificar qué filas son de mover (por número de fila original)
    var setFilasMover = {};
    for (var fm = 0; fm < filasMover.length; fm++) {
      setFilasMover[filasMover[fm]] = true;
    }

    for (var i = 0; i < datos.length; i++) {
      var filaReal = 2 + i;
      if (setFilasMover[filaReal]) {
        filasMoverDatos.push(datos[i]);
      } else {
        filasMantener.push(datos[i]);
      }
    }

    // Reescribir la hoja: primero las que se mantienen, luego las movidas al final
    sh.getRange(2, 1, filasMantener.length, numCols).setValues(filasMantener);
    if (filasMoverDatos.length > 0) {
      sh.getRange(filasMantener.length + 2, 1, filasMoverDatos.length, numCols).setValues(filasMoverDatos);
    }

    // Limpiar filas sobrantes si la hoja se quedó más corta
    var filasTotalesNuevas = filasMantener.length + filasMoverDatos.length;
    if (filasTotalesNuevas < lastAg - 1) {
      var filasVacias = lastAg - 1 - filasTotalesNuevas;
      sh.getRange(filasTotalesNuevas + 2, 1, filasVacias, numCols).clearContent();
    }

    totalMovidos += filasMoverDatos.length;
  }

  SpreadsheetApp.flush();

  return {
    totalHojas: hojasAgente.length,
    totalTelefonos: totalTelefonos,
    totalGrupos: grupos.length,
    totalMarcadosVerde: totalMarcadosVerde,
    totalMarcadosRojo: totalMarcadosRojo,
    totalMovidos: totalMovidos
  };
}

/**
 * Wrapper para leer resultados desde PropertiesService.
 */
function obtenerMarcarDuplicadosJSON() {
  var scriptProps = PropertiesService.getScriptProperties();
  var json = scriptProps.getProperty('marcar_dup_entre_agentes_json');
  scriptProps.deleteProperty('marcar_dup_entre_agentes_json');
  return json || null;
}
