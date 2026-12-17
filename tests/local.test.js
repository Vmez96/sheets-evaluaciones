// Prueba local: carga src/*.js en un contexto con mocks de Apps Script.
const fs = require('fs'), vm = require('vm'), assert = require('assert');
let props = {}, email = '';
const ctx = {
  console: { ...console, error() {}, warn() {}, log() {} }, Logger: { log() {} },
  SpreadsheetApp: { getActiveSpreadsheet: () => ({ getId: () => 'x' }) },
  CacheService: { getScriptCache: () => ({ get: () => null, put() {} }) },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null }) },
  Session: { getActiveUser: () => ({ getEmail: () => email }) },
  HtmlService: { createHtmlOutput: t => ({ t, setTitle() { return this; } }), XFrameOptionsMode: {} },
};
vm.createContext(ctx);
// Se concatena para que los const compartan ámbito, como en Apps Script (orden: Código, EXPORT, test).
const src = ['Código.js', 'Export.js', 'Regeneracion.js'].map(f => fs.readFileSync('src/' + f, 'utf8')).join('\n');
vm.runInContext(src, ctx);
const run = c => vm.runInContext(c, ctx);

// 1. Marcadores nuevos con encabezados reales de Forms (con tildes/espacios/mayúsculas distintas)
const datos = {
  'NOMBRE DEL EMPLEADO A EVALUAR': 'Ana', 'Periodo Evaluado': '2025-2',
  'Fecha de ingreso ': new Date(2023, 2, 5),
  'Fecha de vencimiento del contrato': '31/12/2026', FECHA: new Date(2026, 10, 23),
};
ctx.d = datos;
let m = run('construirMapaReemplazos(d, 80)');
assert.strictEqual(m['{{FECHA_INGRESO}}'], '5 de marzo de 2023');
assert.strictEqual(m['{{FECHA_VENCIMIENTO}}'], '31 de diciembre de 2026');
// 2. Vacío o columna inexistente -> 'No disponible'
ctx.d = { 'Fecha de ingreso': '' };
m = run('construirMapaReemplazos(d, 80)');
assert.strictEqual(m['{{FECHA_INGRESO}}'], 'No disponible');
assert.strictEqual(m['{{FECHA_VENCIMIENTO}}'], 'No disponible');
// 3. Acceso
props = {}; email = 'a@x.com';
assert.strictEqual(run('usuarioAutorizado_()'), false, 'sin propiedad = nadie');
props = { ALLOWED_USERS: ' Dev@empresa.test , rh@empresa.test ' };
email = 'DEV@empresa.test'; assert.strictEqual(run('usuarioAutorizado_()'), true);
email = 'rh@empresa.test'; assert.strictEqual(run('usuarioAutorizado_()'), true);
email = 'otro@empresa.test'; assert.strictEqual(run('usuarioAutorizado_()'), false);
email = ''; assert.strictEqual(run('usuarioAutorizado_()'), false);
email = 'otro@empresa.test';
assert.throws(() => run('exigirAcceso_()'), /no autorizado/);
assert.ok(run('getFilterOptions()').error.includes('no autorizado'));
assert.ok(run('getFilteredEvaluationData({})').error.includes('no autorizado'));
assert.ok(run('doGet({})').t.includes('no autorizado'));
console.log('OK: todas las pruebas pasaron');

// 3b. Columnas de resultado por encabezado (caso real: AK, AL, AM tras agregar 2 preguntas)
const base = Array.from({ length: 36 }, (_, i) => 'P' + i);
ctx.h = base.concat(['PUNTAJE TOTAL', 'URL PDF', 'CRITERIO']);
let cols = run('obtenerColumnasResultado(h)');
assert.deepStrictEqual([cols.PUNTUACION_TOTAL, cols.URL_PDF, cols.CRITERIO], [37, 38, 39]);
ctx.h = ['a', 'Criterio', 'x', 'puntuación total', 'url pdf'];
cols = run('obtenerColumnasResultado(h)');
assert.deepStrictEqual([cols.PUNTUACION_TOTAL, cols.URL_PDF, cols.CRITERIO], [4, 5, 2]);
ctx.h = ['a', 'b'];
cols = run('obtenerColumnasResultado(h)');
assert.deepStrictEqual([cols.PUNTUACION_TOTAL, cols.URL_PDF, cols.CRITERIO], [37, 38, 39], 'respaldo AK/AL/AM');

// 4. Estructura: sin funciones duplicadas y cada opción del menú tiene su función
const nombres = src.match(/^function \w+/gm).map(s => s.slice(9));
assert.deepStrictEqual(nombres.filter((n, i) => nombres.indexOf(n) !== i), [], 'funciones duplicadas');
const handlers = [...fs.readFileSync('src/Código.js', 'utf8').matchAll(/\.addItem\([^,]+,\s*'(\w+)'\)/g)].map(m => m[1]);
handlers.forEach(h => assert.ok(nombres.includes(h), 'menú sin función: ' + h));
console.log('OK estructura. Menú:', handlers.join(', '));
