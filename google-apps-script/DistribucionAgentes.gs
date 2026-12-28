/**
 * Ascend CRM — Distribución a agentes
 * ---------------------------------------------------------------------------
 * Distribución de clientes "Nuevo" sin asignar entre los agentes del CRM,
 * tanto manual como equitativa, con registro de lotes y auditoría.
 */

// =========================================================================
// 3. DISTRIBUCIÓN A AGENTES
// =========================================================================

/**
 * Menú: abre el diálogo HTML para configurar la distribución de clientes a agentes.
 * Solo se reparten clientes con Tipificación = "Nuevo" y columna W vacía.
 */
function distribuirMenu() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    // Limpiar oficina_residual de PropertiesService para no filtrar por oficina
    // (Cargar clientes se ejecuta en ambas oficinas, no requiere selección)
    var scriptProps = PropertiesService.getScriptProperties();
    scriptProps.deleteProperty('oficina_para_accion');
    scriptProps.deleteProperty('oficina_seleccionada');

    var html = HtmlService.createHtmlOutputFromFile('DistribuirAgentes')
      .setWidth(900)
      .setHeight(600);
    ui.showModalDialog(html, 'Distribuir a Agentes');
  } catch (err) {
    throw new Error(registrarErrorDetallado_(ss, 'distribuirMenu', err, {
      archivoHTML: 'DistribuirAgentes.html'
    }));
  }
}

/**
 * Obtiene datos para el diálogo de distribución:
 * - Agentes detectados (con tieneHoja para activo/inactivo)
 * - Clientes disponibles en CRM: columna F = "Nuevo" y columna W vacía
 */
function obtenerDatosDistribucion() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var agentes = obtenerAgentesDesdeHojas();

  var shCRM = getHojaCRM_(ss);
  var numerosPerfilados = obtenerNumerosPerfilados_(ss); // lista negra: no repartir
  var last = shCRM.getLastRow();
  var clientesDisponibles = 0;
  var clientesSinAsignar = [];

  if (last >= 2) {
    var ucol = shCRM.getLastColumn();
    var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
    for (var i = 0; i < datos.length; i++) {
      var tipi = str_(datos[i][COL_CRM.TIPIFICACION - 1]); // columna F
      var asesor = str_(datos[i][COL_CRM.ASESOR_ASIGNADO - 1]); // columna W
      var numero = normNumero(str_(datos[i][COL_CRM.NUMERO - 1])); // columna D
      if (tipi.toLowerCase() === 'nuevo' && !asesor && !numerosPerfilados.hasOwnProperty(numero)) {
        clientesDisponibles++;
        clientesSinAsignar.push({
          fila: 2 + i,
          nombre: str_(datos[i][COL_CRM.NOMBRE - 1]),
          numero: str_(datos[i][COL_CRM.NUMERO - 1]),
          pais: str_(datos[i][COL_CRM.PAIS - 1]),
          tipi: tipi
        });
      }
    }
  }

  return {
    agentes: agentes,
    clientesDisponibles: clientesDisponibles,
    clientesSinAsignar: clientesSinAsignar
  };
}

/**
 * Versión rápida de obtenerDatosDistribucion para la UI de distribución.
 * Solo devuelve agentes y conteo de clientes disponibles (sin lista de clientes),
 * para que el diálogo cargue rápido.
 *
 * ConfigAgentes es la fuente de verdad para la lista de agentes y sus conteos.
 * Se lee directamente desde ConfigAgentes (columna G "Clientes CRM") para mostrar
 * los valores inmediatamente sin depender de sincronizaciones previas.
 */
function obtenerDatosDistribucionRapido_(pais) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // El país es solo un parámetro de distribución, no de consulta.
  // El conteo rápido siempre muestra todos los clientes disponibles.

  // Usar ConfigAgentes (rápido) como fuente de verdad — lee directamente
  // la columna G "Clientes CRM" que ya contiene los valores actualizados.
  var agentes = obtenerAgentesDesdeConfigAgentes_();

  // Fallback: si ConfigAgentes sigue vacía, obtener directamente de hojas + columna W del CRM
  if (!agentes || agentes.length === 0) {
    agentes = obtenerAgentesDesdeHojas();
  }

  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();
  var clientesDisponibles = 0;

  // Leer clientes disponibles desde la hoja Datos (sección RESUMEN CRM)
  // (fórmula nativa: COUNTIFS(CRM!F:F;"Nuevo";CRM!W:W;""))

  try {
    clientesDisponibles = leerResumenCRM_(ss, 'Clientes disponibles (Nuevo + sin asignar)');
  } catch (e) {
    // Si no se puede leer, queda en 0
  }

  return {
    agentes: agentes,
    clientesDisponibles: clientesDisponibles
  };
}

function obtenerDatosDistribucionRapido(pais) {
  return obtenerDatosDistribucionRapido_();
}

/**
 * Obtiene conteos de clientes "Nuevo" sin asignar (columna W vacía) por país.
 * Lee columnas E (País), F (Tipificación), W (Asesor) en UNA sola llamada
 * al servidor para ser rápido en hojas grandes.
 * @returns {Object} { total: number, porPais: { Perú: n, México: n, Chile: n } }
 */
function obtenerConteosNuevosPorPais_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var shCRM = getHojaCRM_(ss);
  var last = shCRM.getLastRow();

  var resultado = {
    total: 0,
    porPais: {
      Perú: 0,
      México: 0,
      Chile: 0
    }
  };

  if (last < 2) {
    return resultado;
  }

  // Leer columnas E, F, W en UNA sola llamada al servidor
  var colStart = COL_CRM.PAIS;      // 5 (E)
  var colEnd   = COL_CRM.TIPIFICACION; // 6 (F)
  var colW     = COL_CRM.ASESOR_ASIGNADO; // 23 (W)

  // Leer rango E:F (país, tipi) en una llamada
  var datosEF = shCRM.getRange(2, colStart, last - 1, colEnd - colStart + 1).getValues();
  // Leer columna W en una segunda llamada (solo 1 columna)
  var datosW  = shCRM.getRange(2, colW, last - 1, 1).getValues();

  // Mapa de países normalizados (case-insensitive, sin espacios extra)
  var paisesValidos = {
    'perú': 'Perú',
    'peru': 'Perú',
    'méxico': 'México',
    'mexico': 'México',
    'chile': 'Chile'
  };

  for (var i = 0; i < datosEF.length; i++) {
    var tipi = str_(datosEF[i][colEnd - colStart]).toLowerCase(); // índice F dentro de datosEF
    var asesor = str_(datosW[i][0]);
    var pais = str_(datosEF[i][0]); // índice E dentro de datosEF

    if (tipi === 'nuevo' && !asesor) {
      resultado.total++;
      var paisNorm = pais ? pais.trim().toLowerCase() : '';
      var paisKey = paisesValidos[paisNorm];
      if (paisKey) {
        resultado.porPais[paisKey]++;
      }
    }
  }

  return resultado;
}

/**
 * Wrapper público para obtener conteos de nuevos por país.
 */
function obtenerConteosNuevosPorPais() {
  return obtenerConteosNuevosPorPais_();
}

/**
 * Ejecuta la distribución desde el servidor.
 * @param {Array} config - Array de {nombre, extension, cantidad} para distribución manual
 * @param {boolean} equitativo - Si true, distribuye equitativamente ignorando config
 */
function ejecutarDistribucionServidor(config, equitativo, pais) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  // Leer oficina seleccionada (FTD o RETE) para filtrar agentes.
  // Si no hay oficina seleccionada (ej. Cargar clientes), procesar todos los agentes de ambas oficinas.
  var scriptProps = PropertiesService.getScriptProperties();
  var oficinaSeleccionada = scriptProps.getProperty('oficina_para_accion');

  var agentes = obtenerAgentesDesdeHojas();
  var agentesActivos = agentes.filter(function(a) {
    if (!a.tieneHoja) return false;
    if (!oficinaSeleccionada) return true; // Sin filtro de oficina: todos los agentes
    var oficinaAgente = obtenerOficinaPorExtension(a.extension);
    return oficinaAgente === oficinaSeleccionada;
  });
  if (agentesActivos.length === 0) {
    return { ok: false, error: 'No hay agentes activos de la oficina "' + oficinaSeleccionada + '" para distribuir.' };
  }

  var shCRM = getHojaCRM_(ss);
  var numerosPerfilados = obtenerNumerosPerfilados_(ss); // lista negra: no repartir
  var last = shCRM.getLastRow();
  if (last < 2) {
    return { ok: false, error: 'La hoja CRM no tiene clientes.' };
  }

  // Leer solo columnas B-F (nombre, correo, numero, pais, tipi) y columna W (asesor)
  // en lugar de todo el rango del CRM. Reduce drásticamente el volumen de datos.
  var colStart = COL_CRM.NOMBRE;   // 2 (B)
  var colEnd   = COL_CRM.TIPIFICACION; // 6 (F)
  var numCols  = colEnd - colStart + 1; // 5 columnas
  var datosBase = shCRM.getRange(2, colStart, last - 1, numCols).getValues();
  var datosW    = shCRM.getRange(2, COL_CRM.ASESOR_ASIGNADO, last - 1, 1).getValues();

  // Filtrar clientes disponibles: Tipificación = "Nuevo", columna W vacía
  // y número NO esté en la lista negra PERFILADOS.
  // Si se indica país, solo se reparten clientes de ese país.
  var clientesDisponibles = [];
  var paisFiltro = pais ? (pais === 'TODOS' ? null : pais) : null;
  for (var i = 0; i < datosBase.length; i++) {
    var tipi = str_(datosBase[i][COL_CRM.TIPIFICACION - colStart]); // índice dentro de datosBase
    var asesor = str_(datosW[i][0]);
    var numero = normNumero(str_(datosBase[i][COL_CRM.NUMERO - colStart]));
    var p = str_(datosBase[i][COL_CRM.PAIS - colStart]);
    // Normalizar país: vacío -> 'Otros', case-insensitive
    var pNorm = p ? p.trim() : 'Otros';
    if (tipi.toLowerCase() === 'nuevo' && !asesor && !numerosPerfilados.hasOwnProperty(numero)) {
      if (!paisFiltro || pNorm.toLowerCase() === paisFiltro.toLowerCase()) {
        clientesDisponibles.push({
          fila: 2 + i,
          nombre: str_(datosBase[i][COL_CRM.NOMBRE - colStart]),
          numero: str_(datosBase[i][COL_CRM.NUMERO - colStart]),
          pais: pNorm,
          tipi: tipi
        });
      }
    }
  }

  var total = clientesDisponibles.length;
  if (total === 0) {
    var msgPais = paisFiltro ? ' de país "' + paisFiltro + '"' : '';
    return { ok: false, error: 'No hay clientes con Tipificación "Nuevo" y Asesor asignado vacío' + msgPais + '.' };
  }

  // Calcular cuántos clientes recibe cada agente
  var asignaciones = [];
  var inicio = 0;

  if (equitativo) {
    var nAgentes = agentesActivos.length;
    var base = Math.floor(total / nAgentes);
    var sobrante = total % nAgentes;
    for (var a = 0; a < nAgentes; a++) {
      var tam = base + (a < sobrante ? 1 : 0);
      var slice = clientesDisponibles.slice(inicio, inicio + tam);
      inicio += tam;
      asignaciones.push({ agente: agentesActivos[a], clientes: slice });
    }
  } else {
    // Distribución manual por agente
    var totalConfigurado = 0;
    for (var c = 0; c < config.length; c++) totalConfigurado += config[c].cantidad;

    var idxCliente = 0;
    for (var a = 0; a < agentesActivos.length; a++) {
      var ag = agentesActivos[a];
      var cfg = config.find(function(c) { return c.nombre === ag.nombre && c.extension === ag.extension; });
      var tam = cfg ? cfg.cantidad : 0;
      // No asignar más de los disponibles restantes
      if (idxCliente + tam > total) tam = total - idxCliente;
      if (tam < 0) tam = 0;
      var slice = clientesDisponibles.slice(idxCliente, idxCliente + tam);
      idxCliente += tam;
      asignaciones.push({ agente: ag, clientes: slice });
    }
    // Si sobran clientes sin asignar, se quedan sin asignar (columna W vacía)
  }

  // Ejecutar distribución (atómica y por lotes)
  try {
    var loteId = generarLoteID();
    var BATCH_SIZE = 2000;
    var filasAsignaciones = [];
    var totalAsignados = 0;
    var resumenPorAgente = []; // { nombre, cantidad }

    for (var a = 0; a < asignaciones.length; a++) {
      var ag = asignaciones[a].agente;
      var oficina = obtenerOficinaPorExtension(ag.extension); // oficina de cada agente
      var shAgente = asegurarHojaAgente_(ss, ag.nombre, ag.extension);

      var filasAgente = [];
      var cantidadAgente = 0;
      for (var c = 0; c < asignaciones[a].clientes.length; c++) {
        var cl = asignaciones[a].clientes[c];
        // Leer correo del CRM (columna C) desde datosBase (solo columnas B-F leídas)
        var filaIdx = cl.fila - 2;
        var correo = '';
        if (filaIdx >= 0 && filaIdx < datosBase.length) {
          correo = str_(datosBase[filaIdx][COL_CRM.CORREO - colStart]);
        }
        filasAgente.push([
          '', cl.nombre, correo, cl.numero, cl.pais, cl.tipi,
          '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', // G..T
          '' // U Comentarios
        ]);

        // Actualizar columna F y W del CRM solo en la fila asignada (setValue individual, no reescribir toda la columna)
        shCRM.getRange(cl.fila, COL_CRM.TIPIFICACION).setValue('Nuevo');
        shCRM.getRange(cl.fila, COL_CRM.ASESOR_ASIGNADO).setValue(toTitleCase(ag.nombre));

        filasAsignaciones.push([
          cl.numero, ag.nombre, oficina, '', // fecha se llena abajo
          cl.tipi, 'Distribución inicial', ''
        ]);
        totalAsignados++;
        cantidadAgente++;
      }

      resumenPorAgente.push({ nombre: ag.nombre, extension: ag.extension, cantidad: cantidadAgente });

      if (filasAgente.length > 0) {
        var lastAg = shAgente.getLastRow();
        for (var b = 0; b < filasAgente.length; b += BATCH_SIZE) {
          var loteAg = filasAgente.slice(b, b + BATCH_SIZE);
          shAgente.getRange(lastAg + 1 + b, 1, loteAg.length, loteAg[0].length).setValues(loteAg);
        }
        SpreadsheetApp.flush();
      }
    }

    // Historial de asignaciones
    if (filasAsignaciones.length > 0) {
      var shAsig = getHojaAsignaciones_(ss);
      var lastAsig = shAsig.getLastRow();
      var filaInicio = lastAsig + 1;
      var fechaNow = fechaISO();
      for (var k = 0; k < filasAsignaciones.length; k++) {
        filasAsignaciones[k][3] = fechaNow;
      }
      for (var b = 0; b < filasAsignaciones.length; b += BATCH_SIZE) {
        var loteAsig = filasAsignaciones.slice(b, b + BATCH_SIZE);
        shAsig.getRange(filaInicio + b, 1, loteAsig.length, loteAsig[0].length).setValues(loteAsig);
      }
      SpreadsheetApp.flush();
    }

    SpreadsheetApp.flush();

    var oficinaTexto = oficinaSeleccionada ? oficinaSeleccionada : 'todas las oficinas';

    registrarLote_(ss, loteId, 'Distribución a agentes (' + oficinaTexto + ')', total, totalAsignados, 0, 'Distribuido');
    registrarAuditoria_(ss, 'DISTRIBUCION', loteId, 'asistente', '',
      'Distribuidos ' + totalAsignados + ' clientes entre ' + agentesActivos.length + ' agente(s) de oficina ' + oficinaTexto + '.');

    // Construir mensaje de resumen por agente
    var partesResumen = [];
    for (var r = 0; r < resumenPorAgente.length; r++) {
      var ra = resumenPorAgente[r];
      if (ra.cantidad > 0) {
        partesResumen.push('• ' + ra.cantidad + ' cliente(s) al agente ' + ra.nombre);
      }
    }
    var mensajeResumen = partesResumen.length > 0
      ? 'Distribución completada:\n' + partesResumen.join('\n')
      : 'No se asignaron clientes.';

    // Alert nativo de Sheets (no alert del navegador)
    try { ui.alert(mensajeResumen); } catch (e) {}

    return {
      ok: true,
      mensaje: mensajeResumen,
      totalAsignados: totalAsignados,
      resumenPorAgente: resumenPorAgente
    };
  } catch (err) {
    var msg = registrarErrorDetallado_(ss, 'ejecutarDistribucionServidor', err, {
      totalClientesDisponibles: total,
      agentesActivos: agentesActivos.length,
      equitativo: equitativo
    });
    try { registrarAuditoria_(ss, 'ERROR_DISTRIBUCION', '', 'sistema', '', msg); } catch (e2) {}
    return { ok: false, error: msg };
  }
}

/**
 * Deshace la distribución de clientes a agentes.
 * - Recorre cada hoja de agente (excluyendo hojas del sistema).
 * - Busca clientes con Tipificación = "Nuevo" en columna F.
 * - Los elimina de la hoja del agente.
 * - Borra el nombre en columna W del CRM para desvincularlo de ese cliente.
 */
function deshacerDistribucionServidor() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    var shCRM = getHojaCRM_(ss);
    var lastCRM = shCRM.getLastRow();
    if (lastCRM < 2) {
      return { ok: false, error: 'La hoja CRM no tiene clientes.' };
    }

    var ucol = shCRM.getLastColumn();
    var datosCRM = shCRM.getRange(2, 1, lastCRM - 1, ucol).getValues();

    // Mapa: numero normalizado -> fila en CRM
    var mapaNumeroFila = {};
    for (var i = 0; i < datosCRM.length; i++) {
      var num = str_(datosCRM[i][COL_CRM.NUMERO - 1]);
      if (num) mapaNumeroFila[num] = 2 + i;
    }

    var sheets = ss.getSheets();
    var hojasSistema = [HOJA_CRM, HOJA_CONFIG_AGENTES, HOJA_LOTES, HOJA_AUDITORIA, HOJA_ASIGNACIONES];

    var totalDesvinculados = 0;
    var filasWABorrar = []; // { fila: filaCRM, col: COL_CRM.ASESOR_ASIGNADO }

    for (var s = 0; s < sheets.length; s++) {
      var nombreHoja = sheets[s].getName();
      if (hojasSistema.indexOf(nombreHoja) !== -1) continue;

      var sh = sheets[s];
      var last = sh.getLastRow();
      if (last < 2) continue;

      var ucolAg = sh.getLastColumn();
      var datos = sh.getRange(2, 1, last - 1, ucolAg).getValues();

      var filasParaEliminar = [];
      for (var i = 0; i < datos.length; i++) {
        var tipi = str_(datos[i][COL_CRM.TIPIFICACION - 1]); // columna F
        if (tipi.toLowerCase() === 'nuevo') {
          var numero = str_(datos[i][COL_CRM.NUMERO - 1]); // columna D
          if (numero) {
            var filaCRM = mapaNumeroFila[numero];
            if (filaCRM) {
              filasWABorrar.push({ fila: filaCRM, col: COL_CRM.ASESOR_ASIGNADO });
            }
          }
          filasParaEliminar.push(i + 2); // fila real en la hoja del agente
        }
      }

      // Eliminar filas de la hoja del agente reconstruyendo en memoria (1 escritura en lugar de N deleteRow)
      if (filasParaEliminar.length > 0) {
        var filasAEliminarSet = {};
        for (var f = 0; f < filasParaEliminar.length; f++) {
          filasAEliminarSet[filasParaEliminar[f]] = true;
        }
        var filasValidas = [];
        for (var i = 0; i < datos.length; i++) {
          var filaReal = i + 2;
          if (!filasAEliminarSet[filaReal]) {
            filasValidas.push(datos[i]);
          }
        }
        // Escribir filas válidas de una vez (encabezado se mantiene en fila 1)
        sh.getRange(2, 1, sh.getLastRow() - 1, ucolAg).clearContent();
        if (filasValidas.length > 0) {
          sh.getRange(2, 1, filasValidas.length, filasValidas[0].length).setValues(filasValidas);
        }
        totalDesvinculados += filasParaEliminar.length;
      }
    }

    // Borrar columna W en CRM para los clientes desvinculados
    if (filasWABorrar.length > 0) {
      for (var w = 0; w < filasWABorrar.length; w++) {
        shCRM.getRange(filasWABorrar[w].fila, filasWABorrar[w].col).setValue('');
      }
      SpreadsheetApp.flush();
    }

    return {
      ok: true,
      mensaje: totalDesvinculados + ' cliente(s) desvinculado(s) de las hojas de agentes.'
    };
  } catch (err) {
    var msg = registrarErrorDetallado_(ss, 'deshacerDistribucionServidor', err, {
      filasCRM: lastCRM ? lastCRM - 1 : 0,
      totalDesvinculados: totalDesvinculados ? totalDesvinculados : 0
    });
    try { registrarAuditoria_(ss, 'ERROR_DESHACER_DISTRIBUCION', '', 'sistema', '', msg); } catch (e2) {}
    return { ok: false, error: msg };
  }
}
