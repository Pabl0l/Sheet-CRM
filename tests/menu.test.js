/**
 * Ascend CRM — Tests de validación del menú y referencias (Node.js)
 * Verifica que:
 *   1. Todas las funciones del menú existen en los archivos .gs
 *   2. No hay referencias a estados obsoletos ("Follow up", "Not Interest")
 *   3. El orden de prioridad de estados es correcto
 *   4. Las columnas ocultas están definidas correctamente
 *
 * Ejecución: node tests/menu.test.js
 */

'use strict';

const fs = require('fs');
const path = require('path');
const assert = require('assert');

const GS_DIR = path.join(__dirname, '..', 'google-apps-script');

let passed = 0;
let failed = 0;

function test(name, fn) {
  try {
    fn();
    passed++;
    console.log(`✅ ${name}`);
  } catch (err) {
    failed++;
    console.error(`❌ ${name}\n   ${err.message}`);
  }
}

function eq(actual, expected, msg) {
  assert.deepStrictEqual(actual, expected, msg || `${JSON.stringify(actual)} !== ${JSON.stringify(expected)}`);
}

function leerArchivo(nombre) {
  return fs.readFileSync(path.join(GS_DIR, nombre), 'utf8');
}

// ---------------------------------------------------------------------------
// 1. Verificar que todas las funciones del menú existen
// ---------------------------------------------------------------------------

const FUNCIONES_MENU = {
  'cargarExcelMenu': 'CargaExcel.gs',
  'distribuirMenu': 'DistribucionAgentes.gs',
  'protegerPerfiladosMenu': 'Perfilados.gs',
  'limpiarMalMomentoYNotInterestMenu': 'ForzarActualizacion.gs',
  'redistribuirConectadosMenu': 'RedistribucionConectados.gs',
  'revolverConectadosEntreAgentesMenu': 'RedistribucionConectados.gs',
  'organizarListaHojaActualMenu': 'DuplicadosYFiltros.gs',
  'organizarListaTodosAgentesMenu': 'DuplicadosYFiltros.gs',
  'organizarListaCRMMenu': 'DuplicadosYFiltros.gs',
  'limpiarHojasAgentesMenu': 'DuplicadosYFiltros.gs',
  'estandarizarPerfiladosMenu': 'Code.gs',
  'estandarizarNombresAsesoresMenu': 'ExportacionYEstandarizacion.gs',
  'verAuditoriaMenu': 'Code.gs',
  'acercaMenu': 'Code.gs',
  'estadisticasMenu': 'Datos.gs',
};

test('Todas las funciones del menú existen en sus respectivos archivos', () => {
  for (const [funcion, archivo] of Object.entries(FUNCIONES_MENU)) {
    const contenido = leerArchivo(archivo);
    const tieneFuncion = new RegExp(`function\\s+${funcion}\\s*\\(`).test(contenido);
    if (!tieneFuncion) {
      throw new Error(`Función "${funcion}" no encontrada en "${archivo}"`);
    }
  }
});

// ---------------------------------------------------------------------------
// 2. Verificar que no hay estados obsoletos
// ---------------------------------------------------------------------------

test('No hay "Follow up" (con espacio) en ningún archivo .gs', () => {
  const archivos = fs.readdirSync(GS_DIR).filter(f => f.endsWith('.gs'));
  for (const archivo of archivos) {
    const contenido = leerArchivo(archivo);
    // Buscar "Follow up" como palabra completa (con espacio)
    if (/\bFollow up\b/.test(contenido)) {
      throw new Error(`"${archivo}" contiene "Follow up" (debe ser "Followup")`);
    }
  }
});

test('No hay "Not Interest" (con I mayúscula) en ningún archivo .gs', () => {
  const archivos = fs.readdirSync(GS_DIR).filter(f => f.endsWith('.gs'));
  for (const archivo of archivos) {
    const contenido = leerArchivo(archivo);
    if (/\bNot Interest\b/.test(contenido)) {
      throw new Error(`"${archivo}" contiene "Not Interest" (debe ser "Not interest")`);
    }
  }
});

test('No hay "Follow up" ni "Not Interest" en archivos .html', () => {
  const archivos = fs.readdirSync(GS_DIR).filter(f => f.endsWith('.html'));
  for (const archivo of archivos) {
    const contenido = leerArchivo(archivo);
    if (/\bFollow up\b/.test(contenido)) {
      throw new Error(`"${archivo}" contiene "Follow up" (debe ser "Followup")`);
    }
    if (/\bNot Interest\b/.test(contenido)) {
      throw new Error(`"${archivo}" contiene "Not Interest" (debe ser "Not interest")`);
    }
  }
});

// ---------------------------------------------------------------------------
// 3. Verificar estados válidos y prioridad
// ---------------------------------------------------------------------------

test('ESTADOS_VALIDOS usa "Followup" y "Not interest" (sin espacios/case incorrecto)', () => {
  const contenido = leerArchivo('ConstantesYUtilidades.gs');
  const match = contenido.match(/var ESTADOS_VALIDOS = \[([^\]]+)\];/);
  if (!match) throw new Error('No se encontró ESTADOS_VALIDOS');
  const estadosStr = match[1];
  const estados = estadosStr.split(',').map(s => s.replace(/['"]/g, '').trim());
  eq(estados.includes('Followup'), true, 'Debe incluir "Followup"');
  eq(estados.includes('Not interest'), true, 'Debe incluir "Not interest"');
  eq(estados.includes('Follow up'), false, 'No debe incluir "Follow up"');
  eq(estados.includes('Not Interest'), false, 'No debe incluir "Not Interest"');
});

test('ORDEN_ORGANIZAR tiene el orden correcto (Nuevo antes que Mal momento y Not interest)', () => {
  const contenido = leerArchivo('DuplicadosYFiltros.gs');
  const match = contenido.match(/var ORDEN_ORGANIZAR = \[([^\]]+)\];/);
  if (!match) throw new Error('No se encontró ORDEN_ORGANIZAR');
  const ordenStr = match[1];
  const orden = ordenStr.split(',').map(s => s.replace(/['"]/g, '').trim());
  const idxConectado = orden.indexOf('conectado');
  const idxNuevo = orden.indexOf('nuevo');
  const idxMalMomento = orden.indexOf('mal momento');
  const idxNotInterest = orden.indexOf('not interest');
  eq(idxConectado < idxNuevo, true, 'Conectado debe ir antes que Nuevo');
  eq(idxNuevo < idxMalMomento, true, 'Nuevo debe ir antes que Mal momento');
  eq(idxNuevo < idxNotInterest, true, 'Nuevo debe ir antes que Not interest');
});

// ---------------------------------------------------------------------------
// 4. Verificar columnas ocultas
// ---------------------------------------------------------------------------

test('COLUMNAS_OCULTAS_CRM está definida con 15 columnas (G..T y V)', () => {
  const contenido = leerArchivo('ConstantesYUtilidades.gs');
  const match = contenido.match(/var COLUMNAS_OCULTAS_CRM = \[([^\]]+)\];/);
  if (!match) throw new Error('No se encontró COLUMNAS_OCULTAS_CRM');
  const cols = match[1].split(',').map(s => parseInt(s.trim(), 10));
  eq(cols.length, 15, 'Deben ser 15 columnas ocultas en CRM');
  eq(cols.includes(7), true);   // G
  eq(cols.includes(20), true);  // T
  eq(cols.includes(22), true);  // V
  eq(cols.includes(23), false); // W NO debe estar oculta
});

test('COLUMNAS_OCULTAS_AGENTE está definida con 14 columnas (G..T)', () => {
  const contenido = leerArchivo('ConstantesYUtilidades.gs');
  const match = contenido.match(/var COLUMNAS_OCULTAS_AGENTE = \[([^\]]+)\];/);
  if (!match) throw new Error('No se encontró COLUMNAS_OCULTAS_AGENTE');
  const cols = match[1].split(',').map(s => parseInt(s.trim(), 10));
  eq(cols.length, 14, 'Deben ser 14 columnas ocultas en agente');
  eq(cols.includes(7), true);   // G
  eq(cols.includes(20), true);  // T
});

// ---------------------------------------------------------------------------
// 5. Verificar ConfigAgentes: columnas, fórmulas y oficinas
// ---------------------------------------------------------------------------

test('ENCABEZADOS_CONFIG_AGENTES tiene 17 columnas (A-Q)', () => {
  const contenido = leerArchivo('ConfigAgentes.gs');
  const match = contenido.match(/var ENCABEZADOS_CONFIG_AGENTES = \[([^\]]+)\];/);
  if (!match) throw new Error('No se encontró ENCABEZADOS_CONFIG_AGENTES');
  const arrayContenido = match[1];
  // Verificar que cada encabezado esté presente (ignorando comentarios // )
  const encabezadosEsperados = [
    'Nombre', 'Extensión', 'Oficina', 'Hoja Destino', 'Activo', 'Clientes CRM',
    'Nuevo', 'Conectado', 'En curso', 'Abierto', 'Mal momento',
    'Not interest', 'Perfilado', 'Perú', 'México', 'Chile', 'Otros'
  ];
  for (const enc of encabezadosEsperados) {
    if (arrayContenido.indexOf("'" + enc + "'") === -1 && arrayContenido.indexOf('"' + enc + '"') === -1) {
      throw new Error('Falta el encabezado: ' + enc);
    }
  }
  // Verificar que NO incluya Followup
  if (arrayContenido.indexOf("'Followup'") !== -1 || arrayContenido.indexOf('"Followup"') !== -1) {
    throw new Error('No debe incluir el encabezado "Followup"');
  }
  // Contar cuántas cadenas entre comillas hay en el array
  const stringsEnArray = arrayContenido.match(/['"][^'"]+['"]/g) || [];
  eq(stringsEnArray.length, 17, 'Deben ser 17 columnas en ConfigAgentes (A-Q)');
});

test('obtenerOficinaPorExtension devuelve FTD para 101-106', () => {
  const contenido = leerArchivo('ConstantesYUtilidades.gs');
  if (!/function obtenerOficinaPorExtension/.test(contenido)) {
    throw new Error('No se encontró obtenerOficinaPorExtension');
  }
  if (!/OFICINA_1\s*=\s*['"]FTD['"]/.test(contenido)) {
    throw new Error('OFICINA_1 debe ser "FTD"');
  }
  if (!/OFICINA_2\s*=\s*['"]RETE['"]/.test(contenido)) {
    throw new Error('OFICINA_2 debe ser "RETE"');
  }
  if (!/EXTENSIONES_OFICINA_1/.test(contenido)) {
    throw new Error('Falta EXTENSIONES_OFICINA_1');
  }
  if (!/EXTENSIONES_OFICINA_2/.test(contenido)) {
    throw new Error('Falta EXTENSIONES_OFICINA_2');
  }
});

test('ConfigAgentes.gs tiene función agregarFormulasFilaConfigAgentes_', () => {
  const contenido = leerArchivo('ConfigAgentes.gs');
  if (!/function agregarFormulasFilaConfigAgentes_/.test(contenido)) {
    throw new Error('No se encontró agregarFormulasFilaConfigAgentes_');
  }
  if (!/getFuncName_\('COUNTIF'\)/.test(contenido)) {
    throw new Error('Falta uso de getFuncName_ para COUNTIF');
  }
  if (!/getFuncName_\('COUNTIFS'\)/.test(contenido)) {
    throw new Error('Falta uso de getFuncName_ para COUNTIFS');
  }
  if (!/getFormulaSep_\(\)/.test(contenido)) {
    throw new Error('Falta uso de getFormulaSep_ para separador de argumentos');
  }
});

test('ConfigAgentes.gs define ESTADOS_FORMULA y PAISES_FORMULA con 4 países', () => {
  const contenido = leerArchivo('ConfigAgentes.gs');
  if (!/var ESTADOS_FORMULA/.test(contenido)) {
    throw new Error('Falta ESTADOS_FORMULA');
  }
  if (!/var PAISES_FORMULA/.test(contenido)) {
    throw new Error('Falta PAISES_FORMULA');
  }
  // Verificar que incluye Perfilado como estado
  if (!/'Perfilado'/.test(contenido)) {
    throw new Error('ESTADOS_FORMULA debe incluir "Perfilado"');
  }
  // Verificar que NO incluye Followup (se considera equivalente a Perfilado)
  const estadosMatch = contenido.match(/var ESTADOS_FORMULA = \[([^\]]+)\];/);
  if (estadosMatch) {
    const estadosContenido = estadosMatch[1];
    if (/['"]Followup['"]/.test(estadosContenido)) {
      throw new Error('ESTADOS_FORMULA no debe incluir "Followup"');
    }
  }
  // Verificar que solo incluye 4 países: Perú, México, Chile, Otros
  if (!/'Perú'/.test(contenido)) {
    throw new Error('PAISES_FORMULA debe incluir "Perú"');
  }
  if (!/'México'/.test(contenido)) {
    throw new Error('PAISES_FORMULA debe incluir "México"');
  }
  if (!/'Chile'/.test(contenido)) {
    throw new Error('PAISES_FORMULA debe incluir "Chile"');
  }
  if (!/'Otros'/.test(contenido)) {
    throw new Error('PAISES_FORMULA debe incluir "Otros"');
  }
  // No debe incluir países eliminados en PAISES_FORMULA
  const paisesMatch = contenido.match(/var PAISES_FORMULA = \[([^\]]+)\];/);
  if (paisesMatch) {
    const paisesContenido = paisesMatch[1];
    if (/['"]Colombia['"]/.test(paisesContenido)) {
      throw new Error('PAISES_FORMULA no debe incluir Colombia');
    }
    if (/['"]Argentina['"]/.test(paisesContenido)) {
      throw new Error('PAISES_FORMULA no debe incluir Argentina');
    }
    if (/['"]Brasil['"]/.test(paisesContenido)) {
      throw new Error('PAISES_FORMULA no debe incluir Brasil');
    }
    if (/['"]Otros Países['"]/.test(paisesContenido)) {
      throw new Error('PAISES_FORMULA no debe incluir "Otros Países", debe ser "Otros"');
    }
  }
});

test('ConfigAgentes.gs tiene función agregarFilaTotalConfigAgentes_', () => {
  const contenido = leerArchivo('ConfigAgentes.gs');
  if (!/function agregarFilaTotalConfigAgentes_/.test(contenido)) {
    throw new Error('Falta función agregarFilaTotalConfigAgentes_');
  }
  if (!/getFuncName_\('SUM'\)/.test(contenido) && !/SUMA\(/.test(contenido) && !/SUM\(/.test(contenido)) {
    throw new Error('Falta fórmula SUMA para fila de TOTAL');
  }
  if (!/TOTAL/.test(contenido)) {
    throw new Error('Falta etiqueta TOTAL en fila de resumen');
  }
});

// ---------------------------------------------------------------------------
// 6. Verificar que verAuditoriaMenu no está duplicado
// ---------------------------------------------------------------------------

test('verAuditoriaMenu está definido en un solo archivo', () => {
  const archivos = fs.readdirSync(GS_DIR).filter(f => f.endsWith('.gs'));
  let count = 0;
  for (const archivo of archivos) {
    const contenido = leerArchivo(archivo);
    if (/\bfunction\s+verAuditoriaMenu\b/.test(contenido)) count++;
  }
  eq(count, 1, `verAuditoriaMenu definido ${count} veces, debe ser 1`);
});

// ---------------------------------------------------------------------------
// 6. Verificar que el menú en Code.gs tiene todos los ítems esperados
// ---------------------------------------------------------------------------

test('El menú en Code.gs contiene todos los ítems requeridos', () => {
  const contenido = leerArchivo('Code.gs');
  const itemsEsperados = [
    'Importar nueva base',
    'Cargar clientes',
    'Marcar perfilados',
    'Limpiar Mal momento y Not interest',
    'Revolver conectados entre agentes',
    'Organizar lista por estado',
    'Verificar Agentes',
    'Ver auditoría',
    'Acerca de Ascend CRM',
  ];
  for (const item of itemsEsperados) {
    if (contenido.indexOf(item) === -1) {
      throw new Error(`El menú no contiene el ítem: "${item}"`);
    }
  }
});

// ---------------------------------------------------------------------------
// Resumen
// ---------------------------------------------------------------------------
console.log(`\n📊 Resultados menú.test.js: ${passed} pasados, ${failed} fallados`);
process.exit(failed > 0 ? 1 : 0);
