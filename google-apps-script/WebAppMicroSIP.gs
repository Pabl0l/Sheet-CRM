/**
 * Ascend CRM — Web App para MicroSIP
 * ---------------------------------------------------------------------------
 * Backend para MicroSIP (GET/POST por extensión).
 * Propaga cambios de agente a la hoja CRM maestra.
 */

var DEFAULT_SHEET_NAME = 'Ascend CRM';

// ID del spreadsheet del CRM (hoja maestra). Se abre por ID para asegurar
// que siempre se acceda al sheet correcto, sin importar el contexto de ejecución.
var SHEET_ID_CRM = '1AD1CEcZa9oYefVjlckh-o7haPo3mQK2j7Tl3Bwt_DC8';

var COL = COL_CRM; // Alias a COL_CRM definido en ConstantesYUtilidades.gs (mismas claves A=1..U=21)

var PRIMERA_FILA_DATOS = 2;

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function err_(msg) {
  return json_({ ok: false, error: String(msg) });
}

// norm_ es alias de normNumero (definida en ConstantesYUtilidades.gs).
// Se conserva solo por compatibilidad interna de este archivo.
function norm_(v) {
  return normNumero(v);
}

function openSpreadsheetWeb_() {
  var ss = SpreadsheetApp.openById(SHEET_ID_CRM);
  if (!ss) throw new Error('No se pudo abrir el spreadsheet del CRM (revisa SHEET_ID_CRM).');
  return ss;
}

function findSheetByExtensionWeb_(ss, extension) {
  var ext = str_(extension);
  if (!ext) return null;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    var idx = name.lastIndexOf(' - ');
    if (idx !== -1) {
      var hojaExt = str_(name.substring(idx + 3));
      if (hojaExt === ext) return sheets[i];
    }
  }
  return null;
}

function listSheets_() {
  var ss = openSpreadsheetWeb_();
  var sheets = ss.getSheets();
  var result = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    if (name === 'CRM' || name === 'ConfigAgentes' || name === 'Lotes'
        || name === 'Auditoría' || name === 'Asignaciones'
        || name === HOJA_PERFILADOS) continue;
    var idx = name.lastIndexOf(' - ');
    var extension = '';
    if (idx !== -1) extension = str_(name.substring(idx + 3));
    result.push({ name: name, extension: extension });
  }
  return result;
}

function readLeadsFromSheet_(sh, ss) {
  var last = sh.getLastRow();
  if (last < PRIMERA_FILA_DATOS) return { ok: true, leads: [] };
  var datos = sh.getRange(PRIMERA_FILA_DATOS, COL.NOMBRE,
    last - PRIMERA_FILA_DATOS + 1, COL.COMENTARIOS - COL.NOMBRE + 1)
    .getValues();
  var leads = [];
  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    var numero = str_(f[COL.CELULAR - COL.NOMBRE]);
    if (!numero) continue;
    leads.push({
      fila: PRIMERA_FILA_DATOS + i,
      numero: numero,
      nombre: str_(f[COL.NOMBRE - COL.NOMBRE]),
      email: str_(f[COL.EMAIL - COL.NOMBRE]),
      pais: str_(f[COL.PAIS - COL.NOMBRE]),
      tipificacion: str_(f[COL.TIPIFICACION - COL.NOMBRE]),
      entidad: str_(f[COL.ENTIDAD - COL.NOMBRE]),
      edad: str_(f[COL.EDAD - COL.NOMBRE]),
      ocupacion: str_(f[COL.OCUPACION - COL.NOMBRE]),
      monto: str_(f[COL.MONTO - COL.NOMBRE]),
      comoLoHizo: str_(f[COL.COMO_LO_HIZO - COL.NOMBRE]),
      haceCuanto: str_(f[COL.HACE_CUANTO - COL.NOMBRE]),
      ultimoLlamado: str_(f[COL.ULTIMO_LLAMADO - COL.NOMBRE]),
      bancos: str_(f[COL.BANCOS - COL.NOMBRE]),
      app: str_(f[COL.APP - COL.NOMBRE]),
      plataforma: str_(f[COL.PLATAFORMA - COL.NOMBRE]),
      tarjetaCredito: str_(f[COL.TARJETA_CREDITO - COL.NOMBRE]),
      walletDigital: str_(f[COL.WALLET_DIGITAL - COL.NOMBRE]),
      estadoAnimo: str_(f[COL.ESTADO_ANIMO - COL.NOMBRE]),
      tiempoLlamada: str_(f[COL.TIEMPO_LLAMADA - COL.NOMBRE]),
      comentarios: str_(f[COL.COMENTARIOS - COL.NOMBRE])
    });
  }

  // Lista negra: excluir leads cuyos números estén en la hoja PERFILADOS
  if (ss) {
    var numerosPerfilados = obtenerNumerosPerfilados_(ss);
    var leadsFiltrados = [];
    for (var l = 0; l < leads.length; l++) {
      if (!numerosPerfilados.hasOwnProperty(norm_(leads[l].numero))) {
        leadsFiltrados.push(leads[l]);
      }
    }
    leads = leadsFiltrados;
  }

  return { ok: true, leads: leads };
}

function doGet(e) {
  try {
    // ==========================================================
    // action=ping — keep-warm del cliente MicroSIP (cada 45 s).
    // NO abre el spreadsheet ni lee/escribe celdas: solo arranca
    // o mantiene caliente el entorno de ejecución de Apps Script
    // para que los POST posteriores no paguen un cold start de
    // 2-10 segundos. Debe ser la PRIMERA comprobación del doGet.
    // ==========================================================
    if (e && e.parameter && e.parameter.action === 'ping') {
      return json_({ ok: true, ts: new Date().getTime() });
    }

    var ss = openSpreadsheetWeb_();
    if (e && e.parameter && e.parameter.action === 'list_sheets') {
      return json_({ ok: true, sheets: listSheets_() });
    }

    // Endpoint: leer una celda específica (compatibilidad con MicroSIP_MOD)
    if (e && e.parameter && e.parameter.action === 'cell_read') {
      var extension = str_(e.parameter.extension);
      var cell = str_(e.parameter.cell) || 'A1';
      var sh;
      if (extension) {
        sh = findSheetByExtensionWeb_(ss, extension);
        if (!sh) {
          return err_('No se encontró hoja para la extensión "' + extension + '".');
        }
      } else {
        sh = DEFAULT_SHEET_NAME
          ? ss.getSheetByName(DEFAULT_SHEET_NAME)
          : ss.getSheets()[0];
        if (!sh) {
          return err_('No se encontró la hoja por defecto.');
        }
      }
      var valor = sh.getRange(cell).getValue();
      return json_({ ok: true, cell: cell, value: valor, extension: extension, sheet: sh.getName() });
    }

    var extension = e && e.parameter ? str_(e.parameter.extension) : '';
    var sh;
    if (extension) {
      sh = findSheetByExtensionWeb_(ss, extension);
      if (!sh) return err_('No se encontró hoja para la extensión "' + extension + '".');
    } else {
      sh = DEFAULT_SHEET_NAME
        ? ss.getSheetByName(DEFAULT_SHEET_NAME)
        : ss.getSheets()[0];
      if (!sh) return err_('No se encontró la hoja por defecto.');
    }
    var result = readLeadsFromSheet_(sh, ss);
    result.extension = extension;
    result.sheet = sh.getName();
    return json_(result);
  } catch (e) {
    return err_(e);
  }
}

function doPost(e) {
  try {
    var body = null;
    if (e && e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    }
    if (!body) return err_('Body JSON requerido.');

    // Endpoint: escribir en una celda específica (compatibilidad con MicroSIP_MOD)
    if (body.action === 'cell_write') {
      var extension = str_(body.extension);
      var cell = str_(body.cell) || 'A1';
      var value = str_(body.value);
      if (!value) {
        return err_('Falta "value".');
      }
      var ss = openSpreadsheetWeb_();
      var sh;
      if (extension) {
        sh = findSheetByExtensionWeb_(ss, extension);
        if (!sh) {
          return err_('No se encontró hoja para la extensión "' + extension + '".');
        }
      } else {
        sh = DEFAULT_SHEET_NAME
          ? ss.getSheetByName(DEFAULT_SHEET_NAME)
          : ss.getSheets()[0];
        if (!sh) {
          return err_('No se encontró la hoja por defecto.');
        }
      }
      sh.getRange(cell).setValue(value);
      return json_({ ok: true, cell: cell, value: value, extension: extension, sheet: sh.getName() });
    }

    // Endpoint: propagar datos de la hoja del agente a la hoja CRM maestra
    // Se invoca manualmente desde el botón "Actualizar datos al CRM" del agente
    if (body.action === 'propagar_a_crm') {
      var numPropagar = str_(body.numero);
      var extPropagar = str_(body.extension);
      if (!numPropagar) return err_('Falta "numero".');
      if (!extPropagar) return err_('Falta "extension".');

      var ssProp = openSpreadsheetWeb_();
      var shAg = findSheetByExtensionWeb_(ssProp, extPropagar);
      if (!shAg) {
        return err_('No se encontró hoja para la extensión "' + extPropagar + '".');
      }

      // Leer columnas F..U de la fila del agente (número en columna D)
      var lastAg = shAg.getLastRow();
      if (lastAg < PRIMERA_FILA_DATOS) return err_('La hoja del agente no tiene filas de datos.');
      var clavesAg = shAg.getRange(PRIMERA_FILA_DATOS, COL.CELULAR,
        lastAg - PRIMERA_FILA_DATOS + 1, 1).getValues();
      var claveAg = norm_(numPropagar);
      var filaAg = -1;
      for (var ia = 0; ia < clavesAg.length; ia++) {
        if (norm_(clavesAg[ia][0]) === claveAg && claveAg !== '') {
          filaAg = PRIMERA_FILA_DATOS + ia;
          break;
        }
      }
      if (filaAg < 0) return err_('No se encontró el número "' + numPropagar + '" en la columna D de la hoja del agente.');

      var datosAg = shAg.getRange(filaAg, COL.TIPIFICACION, 1, COL.COMENTARIOS - COL.TIPIFICACION + 1).getValues()[0];

      // Escribir en la hoja CRM maestra (buscar por número en columna D)
      var shCRM = ssProp.getSheetByName('CRM');
      if (!shCRM) return err_('No se encontró la hoja CRM.');
      var lastCRM = shCRM.getLastRow();
      if (lastCRM < 2) return err_('La hoja CRM no tiene filas de datos.');
      var datosCRM = shCRM.getRange(2, 1, lastCRM - 1, shCRM.getLastColumn()).getValues();
      var filaCRM = -1;
      for (var ic = 0; ic < datosCRM.length; ic++) {
        if (norm_(datosCRM[ic][3]) === claveAg && claveAg !== '') {
          filaCRM = 2 + ic;
          break;
        }
      }
      if (filaCRM < 0) return err_('No se encontró el número "' + numPropagar + '" en la hoja CRM.');

      var valoresCRM = [];
      for (var c = COL.TIPIFICACION; c <= COL.COMENTARIOS; c++) {
        valoresCRM.push(str_(datosAg[c - COL.TIPIFICACION] !== undefined ? datosAg[c - COL.TIPIFICACION] : ''));
      }
      shCRM.getRange(filaCRM, COL.TIPIFICACION, 1, valoresCRM.length).setValues([valoresCRM]);
      SpreadsheetApp.flush();

      registrarAuditoria_(ssProp, 'AGENTE_ACTUALIZA_CRM', '', extPropagar, numPropagar,
        'Agente ' + extPropagar + ' propagó datos al CRM (botón Actualizar datos al CRM).');

      return json_({
        ok: true,
        propagado: true,
        fila: filaCRM,
        numero: numPropagar,
        extension: extPropagar,
        sheet: 'CRM'
      });
    }

    var numero = str_(body.numero);
    if (!numero) return err_('Falta "numero".');

    var tipificacion = str_(body.tipificacion);
    var extension = str_(body.extension);
    if (!extension) return err_('Falta "extension".');

    var entidad = str_(body.entidad);
    var edad = str_(body.edad);
    var ocupacion = str_(body.ocupacion);
    var monto = str_(body.monto);
    var comoLoHizo = str_(body.comoLoHizo);
    var haceCuanto = str_(body.haceCuanto);
    var ultimoLlamado = str_(body.ultimoLlamado);
    var bancos = str_(body.bancos);
    var app = str_(body.app);
    var plataforma = str_(body.plataforma);
    var tarjetaCredito = str_(body.tarjetaCredito);
    var walletDigital = str_(body.walletDigital);
    var estadoAnimo = str_(body.estadoAnimo);
    var tiempoLlamada = str_(body.tiempoLlamada);
    var comentarios = str_(body.comentarios);

    if (!tipificacion && !entidad && !edad && !ocupacion && !monto && !comoLoHizo
        && !haceCuanto && !ultimoLlamado && !bancos && !app && !plataforma
        && !tarjetaCredito && !walletDigital && !estadoAnimo && !tiempoLlamada && !comentarios) {
      return err_('Nada que escribir.');
    }

    var ss = openSpreadsheetWeb_();
    var shAgente = findSheetByExtensionWeb_(ss, extension);
    if (!shAgente) return err_('No se encontró hoja para la extensión "' + extension + '".');

    var lastAgente = shAgente.getLastRow();
    if (lastAgente < PRIMERA_FILA_DATOS) return err_('La hoja del agente no tiene filas de datos.');

    // Leer SOLO la columna D (número) para localizar la fila — 1 llamada API
    var claves = shAgente.getRange(PRIMERA_FILA_DATOS, COL.CELULAR,
      lastAgente - PRIMERA_FILA_DATOS + 1, 1).getValues();
    var clave = norm_(numero);
    var target = -1;
    for (var i = 0; i < claves.length; i++) {
      if (norm_(claves[i][0]) === clave && clave !== '') {
        target = PRIMERA_FILA_DATOS + i;
        break;
      }
    }
    if (target < 0) return err_('No se encontró el número "' + numero + '" en la columna D.');

    // Construir valores para columnas F(6) a U(21) en una sola escritura por lotes
    var valoresFila = [];
    var hayCambios = false;
    for (var c = COL.TIPIFICACION; c <= COL.COMENTARIOS; c++) {
      var v = '';
      switch (c) {
        case COL.TIPIFICACION:      v = tipificacion; break;
        case COL.ENTIDAD:           v = entidad; break;
        case COL.EDAD:              v = edad; break;
        case COL.OCUPACION:         v = ocupacion; break;
        case COL.MONTO:             v = monto; break;
        case COL.COMO_LO_HIZO:      v = comoLoHizo; break;
        case COL.HACE_CUANTO:       v = haceCuanto; break;
        case COL.ULTIMO_LLAMADO:    v = ultimoLlamado; break;
        case COL.BANCOS:            v = bancos; break;
        case COL.APP:               v = app; break;
        case COL.PLATAFORMA:        v = plataforma; break;
        case COL.TARJETA_CREDITO:   v = tarjetaCredito; break;
        case COL.WALLET_DIGITAL:    v = walletDigital; break;
        case COL.ESTADO_ANIMO:      v = estadoAnimo; break;
        case COL.TIEMPO_LLAMADA:    v = tiempoLlamada; break;
        case COL.COMENTARIOS:       v = comentarios; break;
      }
      if (v !== '') { hayCambios = true; }
      valoresFila.push(str_(v !== undefined ? v : ''));
    }

    if (hayCambios) {
      shAgente.getRange(target, COL.TIPIFICACION, 1, valoresFila.length).setValues([valoresFila]);
    }
    SpreadsheetApp.flush();

    return json_({
      ok: true,
      actualizado: true,
      fila: target,
      numero: numero,
      tipificacion: tipificacion,
      extension: extension,
      sheet: shAgente.getName()
    });
  } catch (e2) {
    return err_(e2);
  }
}

function propagarACRM_(ss, numero, tipificacion, comentarios, entidad, edad, ocupacion, monto,
  comoLoHizo, haceCuanto, ultimoLlamado, bancos, app, plataforma,
  tarjetaCredito, walletDigital, estadoAnimo, tiempoLlamada, extension) {

  var shCRM = ss.getSheetByName('CRM');
  if (!shCRM) return;
  var last = shCRM.getLastRow();
  if (last < 2) return;

  var ucol = shCRM.getLastColumn();
  var datos = shCRM.getRange(2, 1, last - 1, ucol).getValues();
  var clave = norm_(numero);
  var target = -1;
  for (var i = 0; i < datos.length; i++) {
    if (norm_(datos[i][3]) === clave && clave !== '') {
      target = 2 + i;
      break;
    }
  }
  if (target < 0) return;

  var escribir = false;
  if (tipificacion) { shCRM.getRange(target, 6).setValue(tipificacion); escribir = true; }
  if (comentarios) { shCRM.getRange(target, 21).setValue(comentarios).setWrap(true); escribir = true; }
  if (entidad) { shCRM.getRange(target, 7).setValue(entidad); escribir = true; }
  if (edad) { shCRM.getRange(target, 8).setValue(edad); escribir = true; }
  if (ocupacion) { shCRM.getRange(target, 9).setValue(ocupacion); escribir = true; }
  if (monto) { shCRM.getRange(target, 10).setValue(monto); escribir = true; }
  if (comoLoHizo) { shCRM.getRange(target, 11).setValue(comoLoHizo); escribir = true; }
  if (haceCuanto) { shCRM.getRange(target, 12).setValue(haceCuanto); escribir = true; }
  if (ultimoLlamado) { shCRM.getRange(target, 13).setValue(ultimoLlamado); escribir = true; }
  if (bancos) { shCRM.getRange(target, 14).setValue(bancos); escribir = true; }
  if (app) { shCRM.getRange(target, 15).setValue(app); escribir = true; }
  if (plataforma) { shCRM.getRange(target, 16).setValue(plataforma); escribir = true; }
  if (tarjetaCredito) { shCRM.getRange(target, 17).setValue(tarjetaCredito); escribir = true; }
  if (walletDigital) { shCRM.getRange(target, 18).setValue(walletDigital); escribir = true; }
  if (estadoAnimo) { shCRM.getRange(target, 19).setValue(estadoAnimo); escribir = true; }
  if (tiempoLlamada) { shCRM.getRange(target, 20).setValue(tiempoLlamada); escribir = true; }

  if (escribir) {
    SpreadsheetApp.flush();
    registrarAuditoria_(ss, 'AGENTE_ACTUALIZA_CRM', '', extension, numero,
      'Agente ' + extension + ' actualizó tipificación/comentarios en CRM.');
  }
}

/// registrarAuditoriaCode_ eliminada: usar registrarAuditoria_ de Auditoria.gs
