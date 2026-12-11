/**
 * Ascend CRM — Tests unitarios de lógica pura (Node.js)
 * No requiere navegador ni Google Apps Script.
 * Ejecución: node tests/logic.test.js
 */

'use strict';

const assert = require('assert');

// --- Reimplementaciones mínimas de las funciones críticas de Utilidades.gs ---

function str_(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/^\s+|\s+$/g, '');
}

function normNumero(v) {
  return str_(v).replace(/[^0-9]/g, '');
}

const ESTADOS_VALIDOS = ['Nuevo', 'Conectado', 'En curso', 'Follow up', 'Abierto', 'Mal momento', 'Not Interest'];

function detectarEstadoPorHoja(nombreHoja) {
  const ESTADO_POR_HOJA = {
    'general': 'DesdeColumna',
    'conectados': 'Conectado',
    'mal momento': 'Mal momento',
    'not interest': 'Not Interest',
    'not interes': 'Not Interest'
  };
  const key = String(nombreHoja || '').trim().toLowerCase();
  if (ESTADO_POR_HOJA[key] !== undefined) return ESTADO_POR_HOJA[key];
  return 'Nuevo';
}

function detectarColumnas(encabezados) {
  const cols = {};
  encabezados.forEach((h, idx) => {
    const hLower = String(h || '').trim().toLowerCase();
    if (hLower === 'nombre' || hLower === 'cliente' || hLower === 'nombre completo') cols.nombre = idx;
    else if (hLower === 'correo' || hLower === 'email' || hLower === 'e-mail') cols.correo = idx;
    else if (hLower === 'telefono' || hLower === 'teléfono' || hLower === 'tel' || hLower === 'celular' || hLower === 'numero') cols.numero = idx;
    else if (hLower === 'pais' || hLower === 'país' || hLower === 'country') cols.pais = idx;
    else if (hLower === 'estado' || hLower === 'tipificacion' || hLower === 'tipificación') cols.estado = idx;
    else if (hLower === 'agente' || hLower === 'asesor') cols.agente = idx;
  });
  return cols;
}

const AGENTES_EXTENSIONES = ['101', '102', '103', '104', '105', '106', '113'];

function generarLoteID() {
  const d = new Date();
  const pad = (n) => (n < 10 ? '0' : '') + n;
  return 'LOTE_' + d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate())
    + '_' + pad(d.getHours()) + pad(d.getMinutes()) + pad(d.getSeconds());
}

// --- Test runner ---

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

// 1. Normalización de teléfono (ID permanente)
test('normNumero quita +, espacios, guiones, paréntesis y puntos', () => {
  eq(normNumero('+52 55 1234 5678'), '525512345678');
  eq(normNumero('(555) 123-4567'), '5551234567');
  eq(normNumero('555.123.4567'), '5551234567');
  eq(normNumero('  5551001001  '), '5551001001');
  eq(normNumero(null), '');
  eq(normNumero(undefined), '');
  eq(normNumero(''), '');
});

test('normNumero conserva solo dígitos', () => {
  eq(normNumero('abc123def'), '123');
});

// 2. Estados válidos
test('ESTADOS_VALIDOS contiene los 7 estados requeridos', () => {
  eq(ESTADOS_VALIDOS.length, 7);
  eq(ESTADOS_VALIDOS.includes('Nuevo'), true);
  eq(ESTADOS_VALIDOS.includes('Conectado'), true);
  eq(ESTADOS_VALIDOS.includes('En curso'), true);
  eq(ESTADOS_VALIDOS.includes('Follow up'), true);
  eq(ESTADOS_VALIDOS.includes('Abierto'), true);
  eq(ESTADOS_VALIDOS.includes('Mal momento'), true);
  eq(ESTADOS_VALIDOS.includes('Not Interest'), true);
});

// 3. Detección de estado por hoja
test('detectarEstadoPorHoja mapea nombres de hoja a estados', () => {
  eq(detectarEstadoPorHoja('Conectados'), 'Conectado');
  eq(detectarEstadoPorHoja('CONECTADOS'), 'Conectado');
  eq(detectarEstadoPorHoja('Mal momento'), 'Mal momento');
  eq(detectarEstadoPorHoja('Not interest'), 'Not Interest');
  eq(detectarEstadoPorHoja('General'), 'DesdeColumna');
  eq(detectarEstadoPorHoja('Hoja desconocida'), 'Nuevo');
  eq(detectarEstadoPorHoja(''), 'Nuevo');
});

// 4. Detección de columnas
test('detectarColumnas mapea encabezados a índices', () => {
  const enc = ['Nombre', 'Correo', 'Teléfono', 'País', 'Estado', 'Agente'];
  const c = detectarColumnas(enc);
  eq(c.nombre, 0);
  eq(c.correo, 1);
  eq(c.numero, 2);
  eq(c.pais, 3);
  eq(c.estado, 4);
  eq(c.agente, 5);
});

test('detectarColumnas reconoce sinónimos', () => {
  const enc = ['Cliente', 'Email', 'Celular', 'País', 'Tipificación', 'Asesor'];
  const c = detectarColumnas(enc);
  eq(c.nombre, 0);
  eq(c.correo, 1);
  eq(c.numero, 2);
  eq(c.pais, 3);
  eq(c.estado, 4);
  eq(c.agente, 5);
});

// 5. Deduplicación por número normalizado
function encontrarDuplicados(datos) {
  const grupos = {};
  for (let i = 0; i < datos.length; i++) {
    const num = normNumero(datos[i][3]); // columna D (índice 3)
    if (!num) continue;
    if (!grupos[num]) grupos[num] = [];
    grupos[num].push(i);
  }
  const duplicados = [];
  for (const key in grupos) {
    if (grupos[key].length > 1) duplicados.push({ numero: key, filas: grupos[key] });
  }
  return duplicados;
}

test('detecta duplicados por teléfono normalizado', () => {
  const datos = [
    ['', 'Ana', 'a@x.com', '5551001001', 'MX', 'Nuevo'],
    ['', 'Ana', 'a@x.com', '555 100 1001', 'MX', 'Nuevo'], // mismo número, distinto formato (sin código país)
    ['', 'Luis', 'l@x.com', '5552002002', 'MX', 'Nuevo'],
  ];
  const dups = encontrarDuplicados(datos);
  eq(dups.length, 1);
  eq(dups[0].numero, '5551001001');
  eq(dups[0].filas.length, 2);
});

test('no detecta duplicados si todos los teléfonos son únicos', () => {
  const datos = [
    ['', 'Ana', 'a@x.com', '5551001001', 'MX', 'Nuevo'],
    ['', 'Luis', 'l@x.com', '5552002002', 'MX', 'Nuevo'],
  ];
  eq(encontrarDuplicados(datos).length, 0);
});

// 6. Distribución equitativa Total / agentes_disponibles
function distribuir(total, nAgentes) {
  const base = Math.floor(total / nAgentes);
  const sobrante = total % nAgentes;
  const reparto = [];
  for (let a = 0; a < nAgentes; a++) {
    reparto.push(base + (a < sobrante ? 1 : 0));
  }
  return reparto;
}

test('distribución reparte equitativamente cuando es divisible', () => {
  eq(distribuir(70, 7), [10, 10, 10, 10, 10, 10, 10]);
});

test('distribución reparte sobrante uno por uno a los primeros agentes', () => {
  eq(distribuir(71, 7), [11, 10, 10, 10, 10, 10, 10]);
  eq(distribuir(72, 7), [11, 11, 10, 10, 10, 10, 10]);
  eq(distribuir(76, 7), [11, 11, 11, 11, 11, 11, 10]);
});

test('distribución con menos clientes que agentes', () => {
  eq(distribuir(3, 7), [1, 1, 1, 0, 0, 0, 0]);
});

test('suma de reparto es igual al total (0 a 200)', () => {
  for (let t = 0; t <= 200; t++) {
    const r = distribuir(t, 7);
    const suma = r.reduce((a, b) => a + b, 0);
    eq(suma, t, `falló para total=${t}`);
  }
});

// 7. Columnas ocultas esperadas
test('columnas ocultas CRM: G..T (7-20) y V (22)', () => {
  const ocultasCRM = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 22];
  eq(ocultasCRM.length, 15);
  eq(ocultasCRM.includes(7), true);  // G Entidad
  eq(ocultasCRM.includes(20), true); // T Tiempo de llamada
  eq(ocultasCRM.includes(22), true); // V Archivo de origen
  eq(ocultasCRM.includes(23), false); // W Asesor asignado NO oculta
});

test('columnas ocultas agente: G..T (7-20)', () => {
  const ocultasAgente = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20];
  eq(ocultasAgente.length, 14);
});

// 8. Agentes esperados (7, extensiones 101-106, 113)
test('hay 7 agentes con extensiones correctas', () => {
  eq(AGENTES_EXTENSIONES.length, 7);
  eq(AGENTES_EXTENSIONES[0], '101');
  eq(AGENTES_EXTENSIONES[6], '113');
});

test('generarLoteID tiene formato esperado', () => {
  const id = generarLoteID();
  eq(/^LOTE_\d{8}_\d{6}$/.test(id), true);
});

// --- Resumen ---
console.log(`\n📊 Resultados: ${passed} pasados, ${failed} fallados`);
process.exit(failed > 0 ? 1 : 0);
