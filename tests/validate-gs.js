/**
 * Ascend CRM — Validador estático de archivos .gs (Google Apps Script)
 * Detecta:
 *   1. Funciones duplicadas entre archivos (comparten un solo namespace).
 *   2. Llamadas a funciones que no están definidas en ningún .gs (posibles referencias rotas).
 *   3. Funciones definidas pero nunca llamadas (código muerto, informativo).
 *
 * Ignora comentarios de línea y de bloque, y strings, para evitar
 * falsos positivos. Detecta funciones anidadas (var/const/let nombre = function).
 *
 * Ejecución: node tests/validate-gs.js
 */

'use strict';
const fs = require('fs');
const path = require('path');

const GS_DIR = path.join(__dirname, '..', 'google-apps-script');
const GS_FILES = [
  'ConstantesYUtilidades.gs',
  'Datos.gs',
  'Code.gs',
  'WebAppMicroSIP.gs',
  'HojaCRM.gs',
  'HojasAgentes.gs',
  'DistribucionAgentes.gs',
  'CargaExcel.gs',
  'Auditoria.gs',
  'LotesAsignaciones.gs',
  'ConfigAgentes.gs',
  'ConfigurarInicial.gs',
  'DuplicadosYFiltros.gs',
  'ExportacionYEstandarizacion.gs',
  'BusquedaYReasignacion.gs',
  'Perfilados.gs',
  'ForzarActualizacion.gs',
  'PanelControlYAgentes.gs',
  'TriggersYProteccion.gs',
];

// Funciones provistas por el entorno Apps Script / navegador / HTML (no necesitan definición en .gs)
const EXTERNAS = new Set([
  // Apps Script built-ins / clases globales
  'SpreadsheetApp', 'Session', 'ScriptApp', 'DriveApp', 'Utilities', 'HtmlService', 'ContentService', 'MimeType',
  'CopyPasteType', 'ButtonSet', 'MailApp', 'PropertiesService', 'DocumentApp', 'FormApp',
  'CalendarApp', 'GmailApp', 'GroupsApp', 'ContactsApp', 'Maps', 'Language', 'Lock',
  // Navegador / DOM / utilidades JS (llamadas desde .html o dentro de strings)
  'google', 'escapeHtml', 'resetearBoton', 'mostrarMensaje', 'leerArchivo', 'procesarCSV', 'importar', 'limpiar',
  'buscar', 'limpiarResaltado', 'cargarAgentes', 'reasignar', 'mostrarResumenHojas', 'mostrarPreview',
  'btoa', 'Uint8Array', 'ArrayBuffer', 'FileReader', 'document', 'console', 'setTimeout', 'setInterval',
  'HTML_SERVICE', 'google_dot_script_dot_run',
]);

function leerArchivo(archivo) {
  return fs.readFileSync(path.join(GS_DIR, archivo), 'utf8');
}

// Elimina strings (entre comillas simples y dobles) para evitar falsos positivos
function eliminarStrings(contenido) {
  return contenido
    // Strings simples: '...'
    .replace(/'(?:\\.|[^'\\])*'/g, ' ')
    // Strings dobles: "..."
    .replace(/"(?:\\.|[^"\\])*"/g, ' ');
}

// Elimina comentarios de línea // y de bloque /* */ para no capturar falsos positivos
function limpiarComentarios(contenido) {
  return contenido
    .replace(/\/\*[\s\S]*?\*\//g, ' ')   // bloque /* ... */
    .replace(/\/\/[^\n]*/g, ' ');         // línea // ...
}

// Extrae declaraciones de función: function nombre( ... )
// También detecta funciones anidadas: var/const/let nombre = function( ... )
// Soporta identificadores Unicode (letras acentuadas, p.ej. asegurarFórmulasPaísesDatos_)
function extraerFuncionesDefinidas(contenido) {
  const definiciones = new Map();
  const regex = /(?:function\s+([\p{L}\p{N}_$][\p{L}\p{N}_$]*)\s*\(|(?:var|const|let)\s+([\p{L}\p{N}_$][\p{L}\p{N}_$]*)\s*=\s*function\s*\()/gu;
  let m;
  while ((m = regex.exec(contenido)) !== null) {
    const nombre = m[1] || m[2];
    if (!definiciones.has(nombre)) definiciones.set(nombre, []);
    definiciones.get(nombre).push('definición');
  }
  return definiciones;
}

// Extrae llamadas: identificador seguido de (, no precedido por punto ni por otra palabra reservada
// Soporta identificadores Unicode (letras acentuadas). El límite de palabra también
// debe ser Unicode-aware ([^\p{L}\p{N}_$.]) para no "partir" nombres con acentos.
function extraerLlamadas(contenido) {
  const llamadas = new Set();
  const sinStrings = eliminarStrings(contenido);
  const limpio = limpiarComentarios(sinStrings);
  const regex = /(?:^|[^\p{L}\p{N}_$.])([\p{L}\p{N}_$][\p{L}\p{N}_$]*)\s*\(/gu;
  let m;
  const palabrasReservadas = new Set([
    'if', 'for', 'while', 'switch', 'function', 'return', 'new', 'typeof', 'instanceof',
    'delete', 'void', 'throw', 'try', 'catch', 'finally', 'do', 'else', 'var', 'let', 'const',
    'with', 'debugger', 'class', 'extends', 'super', 'import', 'export', 'default', 'case',
    'isNaN', 'isFinite', 'parseInt', 'parseFloat', 'encodeURI', 'decodeURI', 'encodeURIComponent',
    'decodeURIComponent', 'Math', 'JSON', 'Object', 'Array', 'String', 'Number', 'Boolean',
    'Date', 'RegExp', 'Error'
  ]);
  while ((m = regex.exec(limpio)) !== null) {
    const nombre = m[1];
    if (!palabrasReservadas.has(nombre) && !EXTERNAS.has(nombre)) {
      llamadas.add(nombre);
    }
  }
  return llamadas;
}

function main() {
  console.log('🔍 Validando archivos .gs de Ascend CRM...\n');

  const definicionesGlobales = new Map(); // nombre -> [archivos]
  const llamadasPorArchivo = new Map();   // archivo -> Set(nombres)

  for (const archivo of GS_FILES) {
    const contenido = leerArchivo(archivo);
    const defs = extraerFuncionesDefinidas(contenido);
    const calls = extraerLlamadas(contenido);
    llamadasPorArchivo.set(archivo, calls);

    for (const [nombre] of defs) {
      if (!definicionesGlobales.has(nombre)) definicionesGlobales.set(nombre, []);
      definicionesGlobales.get(nombre).push(archivo);
    }
  }

  let errores = 0;
  let advertencias = 0;

  // 1. Funciones duplicadas (CRÍTICO: comparten namespace)
  console.log('📋 Funciones duplicadas entre archivos:');
  let hayDuplicados = false;
  for (const [nombre, archivos] of definicionesGlobales) {
    if (archivos.length > 1) {
      errores++;
      hayDuplicados = true;
      console.error(`   ❌ "${nombre}" definido en: ${archivos.join(', ')}`);
    }
  }
  if (!hayDuplicados) console.log('   ✅ Ninguna función duplicada.');

  // 2. Llamadas a funciones no definidas
  console.log('\n📞 Llamadas a funciones no definidas en ningún .gs:');
  const todasDefinidas = new Set(definicionesGlobales.keys());
  let hayLlamadasRotas = false;
  for (const [archivo, llamadas] of llamadasPorArchivo) {
    const noDefinidas = [...llamadas].filter(n => !todasDefinidas.has(n));
    if (noDefinidas.length > 0) {
      errores++;
      hayLlamadasRotas = true;
      console.error(`   ❌ ${archivo}: ${noDefinidas.join(', ')}`);
    }
  }
  if (!hayLlamadasRotas) console.log('   ✅ Todas las llamadas resuelven a funciones definidas.');

  // 3. Funciones definidas pero nunca llamadas (informativo)
  console.log('\n💤 Funciones definidas pero sin llamadas detectadas (posible código muerto o handlers de UI):');
  const todasLlamadas = new Set();
  for (const llamadas of llamadasPorArchivo.values()) {
    for (const l of llamadas) todasLlamadas.add(l);
  }
  let hayMuertas = false;
  for (const [nombre, archivos] of definicionesGlobales) {
    // Los handlers de menú/triggers/web app se invocan desde la UI, no aparecen como llamadas en código
    const esHandlerUI = nombre.endsWith('Menu') || nombre === 'onOpen' || nombre === 'onEdit' ||
      nombre === 'doGet' || nombre === 'doPost' || nombre.startsWith('configurar') ||
      nombre === 'acercaMenu';
    if (!todasLlamadas.has(nombre) && !esHandlerUI) {
      advertencias++;
      hayMuertas = true;
      console.log(`   ⚠️  ${nombre} (${archivos.join(', ')})`);
    }
  }
  if (!hayMuertas) console.log('   ✅ Todas las funciones definidas son llamadas o son handlers de UI.');

  console.log(`\n📊 Resumen: ${errores} error(es), ${advertencias} advertencia(es).`);
  process.exit(errores > 0 ? 1 : 0);
}

main();
