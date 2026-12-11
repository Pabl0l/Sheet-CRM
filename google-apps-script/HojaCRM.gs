/**
 * Ascend CRM — Hoja CRM: helpers de lectura/escritura
 * ---------------------------------------------------------------------------
 * Acceso a la hoja CRM maestra, ocultación de columnas y lectura indexada.
 */

// =========================================================================
// Hoja CRM: helpers de lectura/escritura
// =========================================================================

function getHojaCRM_(ss) {
  var sh = ss.getSheetByName(HOJA_CRM);
  if (!sh) {
    sh = ss.insertSheet(HOJA_CRM);
    // Encabezados
    var enc = ['', 'Cliente', 'Correo', 'Numero', 'Pais', 'Tipificacion',
      'Entidad', 'Edad', 'Ocupacion', 'Monto', 'Como lo hizo', 'Hace cuanto',
      'Ultimo llamado', 'Bancos', 'App', 'Plataforma', 'Tarjeta de credito',
      'Wallet digital', 'Estado de animo', 'Tiempo de llamada', 'Comentarios',
      'Archivo de origen', 'Asesor asignado'];
    sh.getRange(1, 1, 1, enc.length).setValues([enc]);
    // Ocultar columnas G..T y V (Archivo de origen)
    ocultarColumnasCRM_(sh);
  }
  return sh;
}

function ocultarColumnasCRM_(sh) {
  // Columnas ocultas: G(7) a T(20) y V(22)
  var ocultas = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 22];
  for (var i = 0; i < ocultas.length; i++) {
    sh.hideColumns(ocultas[i]);
  }
}

/**
 * Lee todos los clientes de la hoja CRM indexados por número normalizado.
 * Devuelve mapa: numeroNorm -> {fila, nombre, correo, pais, tipificacion, ..., asesor, archivoOrigen, rowData}
 */
function leerCRMIndexado_(ss) {
  var sh = getHojaCRM_(ss);
  var last = sh.getLastRow();
  if (last < PRIMERA_FILA_DATOS) return {};
  var ucol = sh.getLastColumn();
  var datos = sh.getRange(PRIMERA_FILA_DATOS, 1, last - PRIMERA_FILA_DATOS + 1, ucol).getValues();
  var mapa = {};
  for (var i = 0; i < datos.length; i++) {
    var f = datos[i];
    var num = normNumero(f[COL_CRM.NUMERO - 1]);
    if (!num) continue;
    mapa[num] = {
      fila: PRIMERA_FILA_DATOS + i,
      nombre: str_(f[COL_CRM.NOMBRE - 1]),
      correo: str_(f[COL_CRM.CORREO - 1]),
      numero: str_(f[COL_CRM.NUMERO - 1]),
      pais: str_(f[COL_CRM.PAIS - 1]),
      tipificacion: str_(f[COL_CRM.TIPIFICACION - 1]),
      entidad: str_(f[COL_CRM.ENTIDAD - 1]),
      edad: str_(f[COL_CRM.EDAD - 1]),
      ocupacion: str_(f[COL_CRM.OCUPACION - 1]),
      monto: str_(f[COL_CRM.MONTO - 1]),
      comoLoHizo: str_(f[COL_CRM.COMO_LO_HIZO - 1]),
      haceCuanto: str_(f[COL_CRM.HACE_CUANTO - 1]),
      ultimoLlamado: str_(f[COL_CRM.ULTIMO_LLAMADO - 1]),
      bancos: str_(f[COL_CRM.BANCOS - 1]),
      app: str_(f[COL_CRM.APP - 1]),
      plataforma: str_(f[COL_CRM.PLATAFORMA - 1]),
      tarjetaCredito: str_(f[COL_CRM.TARJETA_CREDITO - 1]),
      walletDigital: str_(f[COL_CRM.WALLET_DIGITAL - 1]),
      estadoAnimo: str_(f[COL_CRM.ESTADO_ANIMO - 1]),
      tiempoLlamada: str_(f[COL_CRM.TIEMPO_LLAMADA - 1]),
      comentarios: str_(f[COL_CRM.COMENTARIOS - 1]),
      archivoOrigen: str_(f[COL_CRM.ARCHIVO_ORIGEN - 1]),
      asesorAsignado: str_(f[COL_CRM.ASESOR_ASIGNADO - 1])
    };
  }
  return mapa;
}
