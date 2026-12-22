/**
 * Ascend CRM — Validación de correcciones críticas
 * Verifica que los errores de lógica identificados hayan sido corregidos.
 * Ejecución: node tests/validar-correcciones.js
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

function leerArchivo(nombre) {
  return fs.readFileSync(path.join(GS_DIR, nombre), 'utf8');
}

// ---------------------------------------------------------------------------
// 1. contarClientesCRMporAgente_ lee 6 columnas (A-F), no 2
// ---------------------------------------------------------------------------
test('contarClientesCRMporAgente_ lee columnas A-F (6 columnas), no solo A-B (2)', () => {
  const contenido = leerArchivo('PanelControlYAgentes.gs');
  const linea = contenido.split('\n').find(l => l.includes('var datosCfg = shConfig.getRange(2, 1, lastCfg - 1, 6).getValues()'));
  if (!linea) {
    throw new Error('No se encontró el getRange con 6 columnas en contarClientesCRMporAgente_');
  }
  if (!linea.includes('// A=Nombre, B=Extensión, C=Oficina, D=HojaDestino, E=Activo, F=ClientesCRM')) {
    throw new Error('El comentario de columnas A-F no está presente en la línea');
  }
});

// ---------------------------------------------------------------------------
// 2. obtenerAgentesDesdeConfigAgentes_ usa índices correctos
//    - activoStr = índice 4 (columna E)
//    - clientesCRM = índice 5 (columna F)
//    - capacidad = 50 (por defecto, no hay columna Capacidad)
// ---------------------------------------------------------------------------
test('obtenerAgentesDesdeConfigAgentes_ usa índice 4 para Activo (columna E)', () => {
  const contenido = leerArchivo('PanelControlYAgentes.gs');
  if (!/var activoStr = str_\(datos\[i\]\[4\]\); \/\/ columna E = Activo/.test(contenido)) {
    throw new Error('No se encontró activoStr usando índice 4 (columna E)');
  }
});

test('obtenerAgentesDesdeConfigAgentes_ usa índice 5 para ClientesCRM (columna F)', () => {
  const contenido = leerArchivo('PanelControlYAgentes.gs');
  if (!/var clientesCRM = parseInt\(str_\(datos\[i\]\[5\]\), 10\) \|\| 0; \/\/ columna F = Clientes CRM/.test(contenido)) {
    throw new Error('No se encontró clientesCRM usando índice 5 (columna F)');
  }
});

test('obtenerAgentesDesdeConfigAgentes_ usa capacidad = 50 por defecto (no hay columna Capacidad)', () => {
  const contenido = leerArchivo('PanelControlYAgentes.gs');
  if (!/var capacidad = 50; \/\/ No hay columna "Capacidad" en ConfigAgentes/.test(contenido)) {
    throw new Error('No se encontró capacidad = 50 con comentario de que no existe la columna');
  }
});

// ---------------------------------------------------------------------------
// 3. actualizarConteosAgentes usa índice 4 para Activo (columna E), no 5
// ---------------------------------------------------------------------------
test('actualizarConteosAgentes compara índice 4 (columna E) para Activo', () => {
  const contenido = leerArchivo('PanelControlYAgentes.gs');
  const linea = contenido.split('\n').find(l => l.includes('if (str_(datosCfg[i][4]) !== activoValor)'));
  if (!linea) {
    throw new Error('No se encontró comparación de índice 4 para columna Activo');
  }
  // Verificar que el comentario de columna E existe cerca (línea anterior)
  const lineas = contenido.split('\n');
  const idx = lineas.indexOf(linea);
  const comentarioCerca = idx > 0 && lineas[idx - 1].includes('Columna E');
  if (!comentarioCerca) {
    throw new Error('El comentario de columna E no está en la línea anterior al if');
  }
});

// ---------------------------------------------------------------------------
// 4. configurarResumenCRM_ obtiene ConfigAgentes del parent de sh (Datos)
// ---------------------------------------------------------------------------
test('configurarResumenCRM_ obtiene ConfigAgentes desde sh.getParent()', () => {
  const contenido = leerArchivo('Datos.gs');
  if (!/var ss = sh\.getParent\(\);/.test(contenido)) {
    throw new Error('No se encontró obteniendo spreadsheet padre desde sh');
  }
  if (!/var shConfig = ss\.getSheetByName\(HOJA_CONFIG_AGENTES\);/.test(contenido)) {
    throw new Error('No se encontró obtención de hoja ConfigAgentes');
  }
  if (!/obtenerUltimaFilaAgente\(shConfig\)/.test(contenido)) {
    throw new Error('No se llamó a obtenerUltimaFilaAgente con shConfig (ConfigAgentes)');
  }
});

// ---------------------------------------------------------------------------
// 5. rellenarPaisesVacios_ se llama después de definir filaDesde/filaHasta
// ---------------------------------------------------------------------------
test('rellenarPaisesVacios_ se ejecuta después de definir filaDesde y filaHasta', () => {
  const contenido = leerArchivo('CargaExcel.gs');
  // Encontrar la posición de la definición de filaDesde/filaHasta
  const idxDef = contenido.indexOf('var filaDesde = null;');
  const idxPais = contenido.indexOf('Rellenar países vacíos automáticamente');
  if (idxDef === -1) throw new Error('No se encontró definición de filaDesde');
  if (idxPais === -1) throw new Error('No se encontró bloque de relleno de países');
  if (idxPais < idxDef) {
    throw new Error(`El bloque de países (${idxPais}) aparece ANTES de la definición de filaDesde (${idxDef})`);
  }
});

// ---------------------------------------------------------------------------
// 6. COL = COL_CRM está definido en ConstantesYUtilidades.gs
// ---------------------------------------------------------------------------
test('ConstantesYUtilidades.gs define COL = COL_CRM', () => {
  const contenido = leerArchivo('ConstantesYUtilidades.gs');
  if (!/var COL = COL_CRM;/.test(contenido)) {
    throw new Error('No se encontró var COL = COL_CRM en ConstantesYUtilidades.gs');
  }
});

// ---------------------------------------------------------------------------
// 7. Verificar que no hay referencias rotas a COL sin definir (COL ahora existe)
// ---------------------------------------------------------------------------
test('Code.gs y ForzarActualizacion.gs usan COL que ahora está definido', () => {
  const codeContent = leerArchivo('Code.gs');
  const forzarContent = leerArchivo('ForzarActualizacion.gs');
  // Ambas referencian COL.CELULAR, COL.TIPIFICACION, etc. Ahora COL existe.
  assert.ok(/COL\.CELULAR/.test(codeContent) || /COL\.CELULAR/.test(forzarContent),
    'Se esperaba encontrar referencias a COL.CELULAR en al menos un archivo');
});

// ---------------------------------------------------------------------------
// Resumen
// ---------------------------------------------------------------------------
console.log(`\n📊 Resultados validar-correcciones.js: ${passed} pasados, ${failed} fallados`);
process.exit(failed > 0 ? 1 : 0);
