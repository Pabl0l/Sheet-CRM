/**
 * Ascend CRM — Web App para MicroSIP
 * ---------------------------------------------------------------------------
 * Backend para MicroSIP (GET/POST por extensión).
 * Propaga cambios de agente a la hoja CRM maestra.
 */

var SHEET_ID = '1AD1CEcZa9oYefVjlckh-o7haPo3mQK2j7Tl3Bwt_DC8';
var DEFAULT_SHEET_NAME = 'Ascend CRM';

var COL = {
  A: 1,
  NOMBRE: 2,        // B
  EMAIL: 3,         // C
  CELULAR: 4,       // D (clave)
  PAIS: 5,          // E
  TIPIFICACION: 6,  // F
  ENTIDAD: 7,       // G (oculta)
  EDAD: 8,          // H (oculta)
  OCUPACION: 9,     // I (oculta)
  MONTO: 10,        // J (oculta)
  COMO_LO_HIZO: 11, // K (oculta)
  HACE_CUANTO: 12,  // L (oculta)
  ULTIMO_LLAMADO: 13, // M (oculta)
  BANCOS: 14,       // N (oculta)
  APP: 15,          // O (oculta)
  PLATAFORMA: 16,   // P (oculta)
  TARJETA_CREDITO: 17, // Q (oculta)
  WALLET_DIGITAL: 18,  // R (oculta)
  ESTADO_ANIMO: 19,    // S (oculta)
  TIEMPO_LLAMADA: 20,  // T (oculta)
  COMENTARIOS: 21      // U
};

var PRIMERA_FILA_DATOS = 2;

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function err_(msg) {
  return json_({ ok: false, error: String(msg) });
}

function norm_(v) {
  return str_(v).replace(/[^0-9]/g, '');
}

function openSpreadsheetWeb_() {
  var ss = SHEET_ID
    ? SpreadsheetApp.openById(SHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No se pudo abrir el spreadsheet (revisa SHEET_ID).');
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
    var ss = openSpreadsheetWeb_();
    if (e && e.parameter && e.parameter.action === 'list_sheets') {
      return json_({ ok: true, sheets: listSheets_() });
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

    if (tipificacion) shAgente.getRange(target, COL.TIPIFICACION).setValue(tipificacion);
    if (entidad) shAgente.getRange(target, COL.ENTIDAD).setValue(entidad);
    if (edad) shAgente.getRange(target, COL.EDAD).setValue(edad);
    if (ocupacion) shAgente.getRange(target, COL.OCUPACION).setValue(ocupacion);
    if (monto) shAgente.getRange(target, COL.MONTO).setValue(monto);
    if (comoLoHizo) shAgente.getRange(target, COL.COMO_LO_HIZO).setValue(comoLoHizo).setWrap(true);
    if (haceCuanto) shAgente.getRange(target, COL.HACE_CUANTO).setValue(haceCuanto);
    if (ultimoLlamado) shAgente.getRange(target, COL.ULTIMO_LLAMADO).setValue(ultimoLlamado);
    if (bancos) shAgente.getRange(target, COL.BANCOS).setValue(bancos);
    if (app) shAgente.getRange(target, COL.APP).setValue(app);
    if (plataforma) shAgente.getRange(target, COL.PLATAFORMA).setValue(plataforma);
    if (tarjetaCredito) shAgente.getRange(target, COL.TARJETA_CREDITO).setValue(tarjetaCredito);
    if (walletDigital) shAgente.getRange(target, COL.WALLET_DIGITAL).setValue(walletDigital);
    if (estadoAnimo) shAgente.getRange(target, COL.ESTADO_ANIMO).setValue(estadoAnimo);
    if (tiempoLlamada) shAgente.getRange(target, COL.TIEMPO_LLAMADA).setValue(tiempoLlamada);
    if (comentarios) shAgente.getRange(target, COL.COMENTARIOS).setValue(comentarios).setWrap(true);

    SpreadsheetApp.flush();

    try {
      propagarACRM_(ss, numero, tipificacion, comentarios, entidad, edad, ocupacion, monto,
        comoLoHizo, haceCuanto, ultimoLlamado, bancos, app, plataforma,
        tarjetaCredito, walletDigital, estadoAnimo, tiempoLlamada, extension);
    } catch (crmerr) {
      registrarAuditoriaCode_('SYNC_CRM_ERROR', extension, numero,
        'Error al propagar a CRM: ' + String(crmerr));
    }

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
    registrarAuditoriaCode_('AGENTE_ACTUALIZA_CRM', extension, numero,
      'Agente ' + extension + ' actualizó tipificación/comentarios en CRM.');
  }
}

function registrarAuditoriaCode_(accion, extension, telefono, detalles) {
  var ss = openSpreadsheetWeb_();
  var sh = ss.getSheetByName('Auditoría');
  if (!sh) {
    sh = ss.insertSheet('Auditoría');
    sh.hideSheet();
    sh.getRange(1, 1, 1, 7).setValues([['Fecha', 'Usuario', 'Acción', 'LoteID', 'Agente', 'Cliente (teléfono)', 'Detalles']]);
  }
  var fila = sh.getLastRow() + 1;
  sh.getRange(fila, 1).setValue(new Date().toISOString().replace('T', ' ').substring(0, 19));
  sh.getRange(fila, 2).setValue(Session.getEffectiveUser().getEmail() || 'sistema');
  sh.getRange(fila, 3).setValue(accion);
  sh.getRange(fila, 4).setValue('');
  sh.getRange(fila, 5).setValue(extension || '');
  sh.getRange(fila, 6).setValue(telefono || '');
  sh.getRange(fila, 7).setValue(detalles || '');
  SpreadsheetApp.flush();
}
