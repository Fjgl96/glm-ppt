// Pruebas de GLM para PowerPoint sin PowerPoint ni modelo: servidor (rutas, seguridad, borrador, bitácora)
// y panel (panel.js con un PowerPoint y una página simulados).
import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHandler, getConfig, leerBorrador, mismoOrigen, ORIGEN } from '../server.mjs';
import { crearBitacora, leerLogs } from '../bitacora.mjs';
import { panelSimulado } from './panel-falso.mjs';
import { resumir, normalizarError } from '../scripts/ver-logs.mjs';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const CFG = { ...getConfig({ LLM_BASE_URL: 'https://prov.test/v1', LLM_MODEL: 'glm-prueba', LLM_API_KEY: 'k-secreta' }) };

function proveedor(respuesta, status = 200) {
  const llamadas = [];
  const f = async (url, init) => { llamadas.push({ url, init }); return { ok: status < 400, status, json: async () => respuesta }; };
  f.llamadas = llamadas;
  return f;
}
async function servidor(cfg, fetchImpl) {
  const handler = createHandler(cfg, fetchImpl);
  const s = await new Promise(ok => { const x = http.createServer(handler); x.listen(0, '127.0.0.1', () => ok(x)); });
  const pedir = (ruta, { method = 'GET', headers = {}, body } = {}) => new Promise((ok, mal) => {
    const req = http.request({ host: '127.0.0.1', port: s.address().port, path: ruta, method, headers: { host: 'localhost:3011', ...headers } }, res => {
      let d = ''; res.setEncoding('utf8'); res.on('data', c => d += c); res.on('end', () => ok({ status: res.statusCode, texto: d, json: (() => { try { return JSON.parse(d); } catch { return null; } })() }));
    });
    req.on('error', mal); if (body) req.write(body); req.end();
  });
  return { s, pedir, bit: handler.bitacora, cerrar: () => s.close() };
}

test('sirve el panel aunque Office agregue ?_host_Info, y bloquea lo demás', async () => {
  const x = await servidor(CFG, proveedor({}));
  try {
    assert.equal((await x.pedir('/')).status, 200);
    assert.equal((await x.pedir('/?_host_Info=PowerPoint$Win32$16.01$es-ES$$$$0')).status, 200);
    assert.equal((await x.pedir('/panel.js?v=2')).status, 200);
    assert.equal((await x.pedir('/otra')).status, 403);
    assert.equal((await x.pedir('/api/salud', { headers: { origin: 'https://otra-pagina.com' } })).status, 403);
    assert.equal((await x.pedir('/api/salud', { headers: { host: 'evil.com:3011' } })).status, 403);
    assert.equal((await x.pedir('/draft', { method: 'POST', body: 'x' })).status, 403, 'el borrador exige el origen del panel');
    assert.ok(x.bit.consultar({ tipo: 'bloqueado' }).length >= 3);
  } finally { x.cerrar(); }
});

test('/api/salud informa versión, modelo y si hay key, sin mostrar la key', async () => {
  const x = await servidor(CFG, proveedor({}));
  try {
    const r = await x.pedir('/api/salud');
    assert.equal(r.json.app, 'glm-ppt');
    assert.equal(r.json.modelo, 'glm-prueba');
    assert.equal(r.json.key, true);
    assert.ok(!r.texto.includes('k-secreta'));
  } finally { x.cerrar(); }
});

test('borrador: llama al proveedor, valida el JSON y registra la llamada sin el texto del pedido', async () => {
  const prov = proveedor({ choices: [{ message: { content: '```json\n{"title":"Ventas 2027","bullets":["S/ 1,2 millones","Margen 35 %"]}\n```' } }], usage: { prompt_tokens: 120, completion_tokens: 40 } });
  const x = await servidor(CFG, prov);
  try {
    const r = await x.pedir('/draft', { method: 'POST', headers: { origin: ORIGEN }, body: 'ventas 2027: S/ 1,2 millones, margen 35 %. Aumento en 3 puntos.' });
    assert.equal(r.status, 200);
    assert.deepEqual(r.json, { title: 'Ventas 2027', bullets: ['S/ 1,2 millones', 'Margen 35 %'] });
    assert.equal(prov.llamadas[0].url, 'https://prov.test/v1/chat/completions');
    assert.equal(prov.llamadas.length, 1);
    assert.equal(prov.llamadas[0].init.headers.Authorization, 'Bearer k-secreta');
    const ev = x.bit.consultar({ tipo: 'llamada_modelo' })[0];
    assert.equal(ev.ok, true); assert.equal(ev.tokens_entrada, 120); assert.equal(ev.puntos, 2);
    assert.equal(ev.pedido, undefined, 'sin texto del usuario con el nivel info');
    assert.ok(!JSON.stringify(x.bit.consultar()).includes('k-secreta'));
  } finally { x.cerrar(); }
});

test('borrador: errores del proveedor y respuestas mal formadas quedan como error en la bitácora', async () => {
  const x = await servidor(CFG, proveedor({ error: 'x' }, 401));
  try {
    const r = await x.pedir('/draft', { method: 'POST', headers: { origin: ORIGEN }, body: 'hola' });
    assert.equal(r.status, 502); assert.match(r.texto, /HTTP 401/);
    assert.equal(x.bit.consultar({ nivel: 'error' })[0].status, 401);
  } finally { x.cerrar(); }
  const y = await servidor(CFG, proveedor({ choices: [{ message: { content: 'no es json' } }] }));
  try {
    const r = await y.pedir('/draft', { method: 'POST', headers: { origin: ORIGEN }, body: 'hola' });
    assert.equal(r.status, 502); assert.match(r.texto, /No se pudo obtener el borrador/);
  } finally { y.cerrar(); }
  assert.throws(() => leerBorrador('{"title":"x","bullets":[]}'), /inválido/);
  assert.throws(() => leerBorrador('{"title":"x","bullets":["1","2","3","4","5"]}'), /inválido/);
});

test('borrador: reintenta una vez el formato o número de viñetas y devuelve el borrador válido', async () => {
  for (const inicial of ['sin JSON', JSON.stringify({ title: 'Caja', bullets: ['1', '2', '3', '4'] })]) {
    const aceptable = { title: 'Caja', bullets: ['Cierre S/ 110', 'Conciliar', 'Seguimiento'] };
    const respuestas = [inicial, JSON.stringify(aceptable)];
    const x = await servidor(CFG, async () => ({ status: 200, ok: true, json: async () => ({ choices: [{ message: { content: respuestas.shift() } }] }) }));
    try {
      const r = await x.pedir('/draft', { method: 'POST', headers: { origin: ORIGEN }, body: 'Usa exactamente tres viñetas.' });
      assert.equal(r.status, 200);
      assert.deepEqual(r.json, aceptable);
      const eventos = x.bit.consultar({ tipo: 'llamada_modelo' });
      assert.deepEqual(eventos.map(e => [e.intento, e.ok]), [[1, false], [2, true]]);
    } finally { x.cerrar(); }
  }
});

test('sin .env completo el borrador explica qué falta; pedidos vacíos o enormes se rechazan', async () => {
  const x = await servidor(getConfig({}), proveedor({}));
  try {
    const r = await x.pedir('/draft', { method: 'POST', headers: { origin: ORIGEN }, body: 'hola' });
    assert.equal(r.status, 500); assert.match(r.texto, /LLM_API_KEY/);
    assert.equal((await x.pedir('/draft', { method: 'POST', headers: { origin: ORIGEN }, body: '   ' })).status, 400);
    assert.equal((await x.pedir('/draft', { method: 'POST', headers: { origin: ORIGEN }, body: 'x'.repeat(20000) })).status, 413);
  } finally { x.cerrar(); }
});

test('bitácora: el panel manda eventos; se guardan en JSONL sin secretos y sin textos salvo en debug', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'glm-ppt-logs-'));
  const x = await servidor({ ...CFG, logsDir: dir }, proveedor({}));
  try {
    const r = await x.pedir('/api/log', { method: 'POST', headers: { origin: ORIGEN, 'content-type': 'application/json' },
      body: JSON.stringify({ eventos: [{ tipo: 'borrador', ok: true, ms: 900, pedido: 'texto privado', api_key: 'no' }, { tipo: 'mal tipo!' }, { tipo: 'insertar', ok: false, error: 'GeneralException' }] }) });
    assert.equal(r.json.registrados, 2);
    const ev = leerLogs(dir);
    assert.equal(ev.length, 2);
    assert.deepEqual(ev.map(e => [e.app, e.origen, e.tipo]), [['glm-ppt', 'panel', 'borrador'], ['glm-ppt', 'panel', 'insertar']]);
    assert.equal(ev[0].pedido, undefined); assert.equal(ev[0].api_key, undefined);
    const l = await x.pedir('/api/logs?tipo=insertar');
    assert.equal(l.json.eventos.length, 1);
  } finally { x.cerrar(); }
  const d = crearBitacora({ app: 'glm-ppt', version: '0', nivel: 'debug' });
  d.desdePanel({ eventos: [{ tipo: 'borrador', pedido: 'visible en debug' }] });
  assert.equal(d.consultar()[0].pedido, 'visible en debug');
  assert.equal(crearBitacora({ app: 'x', nivel: 'off' }).escribir({ tipo: 'y' }), null);
});

test('mismoOrigen: solo el host del servidor y el origen del panel', () => {
  assert.equal(mismoOrigen({ host: 'localhost:3011' }), true);
  assert.equal(mismoOrigen({ host: 'localhost:3011', origin: ORIGEN, 'sec-fetch-site': 'same-origin' }), true);
  assert.equal(mismoOrigen({ host: 'localhost:3011', origin: 'https://localhost:3000' }), false);
  assert.equal(mismoOrigen({ host: 'localhost:3011', 'sec-fetch-site': 'cross-site' }), false);
  assert.equal(mismoOrigen({ host: 'otro:3011' }), false);
});

// ---------- Panel (panel.js) con PowerPoint y página simulados ----------
test('panel: borrador, edición e inserción como diapositiva, con sus eventos en la bitácora', async () => {
  const p = panelSimulado({ respuesta: { ok: true, json: { accion: 'diapositivas', avisos: [], diapositivas: [{ title: 'Ventas 2027', bullets: ['S/ 1,2 millones', 'Margen 35 %'] }] } } });
  assert.equal(p.el('insert').disabled, false);
  p.el('pedido').value = 'ventas 2027';
  await p.el('generar').onclick();
  assert.equal(p.el('title').value, 'Ventas 2027');
  assert.equal(p.el('preview').hidden, false);
  p.el('body').value = 'S/ 1,2 millones\n\nMargen 35 %\nTres tiendas nuevas';
  await p.el('insert').onclick();
  // Va en los marcadores de la plantilla: las viñetas las pone PowerPoint.
  assert.deepEqual(p.llamadasPP.slice(0, 2), [{ texto: 'Ventas 2027', marcador: 'Title 1' }, { texto: 'S/ 1,2 millones\nMargen 35 %\nTres tiendas nuevas', marcador: 'Content Placeholder 2' }]);
  assert.match(p.el('status').textContent, /agregada/);
  await p.vaciar();
  assert.deepEqual(p.eventos.map(e => [e.tipo, e.ok]), [['panel_abierto', undefined], ['borrador', true], ['insertar', true], ['revision_vista', true]]);
  assert.equal(p.eventos[2].puntos, 3);
});

test('panel: inserta con plantillas en español y con plantillas sin diseño de título y contenido', async () => {
  const json = { accion: 'diapositivas', avisos: [], diapositivas: [{ title: 'Uno', bullets: ['a', 'b'] }, { title: 'Dos', bullets: ['c'] }] };
  const insertar = async opciones => {
    const p = panelSimulado({ respuesta: { ok: true, json }, inicial: [['Ya existía']], ...opciones });
    p.el('pedido').value = 'x';
    await p.el('generar').onclick();
    await p.el('insert').onclick();
    return p;
  };
  const es = await insertar({ disenos: ['Diapositiva de título', 'Título y objetos'] });
  assert.deepEqual(es.diapositivas, [['Ya existía'], ['Uno', 'a\nb'], ['Dos', 'c']]);
  const propia = await insertar({ disenos: ['Title Slide', 'Portada de la empresa'] });
  assert.deepEqual(propia.diapositivas, [['Ya existía'], ['Uno', '• a\n• b'], ['Dos', '• c']]);
  assert.deepEqual(propia.marcadoresDe(1), [], 'no quedan marcadores vacíos');
  const falla = await insertar({ disenos: ['Title Slide'], fallaAlDibujar: 'GeneralException' });
  assert.deepEqual(falla.diapositivas, [['Ya existía']], 'si falla no deja diapositivas a medias');
  assert.match(falla.el('status').textContent, /GeneralException/);
});

test('panel: la cabecera muestra el modelo y el servidor', async () => {
  const p = panelSimulado({ respuesta: { ok: true, json: {} } });
  await new Promise(r => setTimeout(r, 0));
  assert.equal(p.el('estado').textContent, 'glm-prueba · api.prueba');
  assert.equal(p.el('estado').className, 'estado ok');
  assert.equal(p.el('aviso-api').hidden, true, 'con PowerPointApi 1.4 no hay aviso');
});

test('panel: errores del servidor y de PowerPoint se muestran y se registran', async () => {
  const p = panelSimulado({ respuesta: { ok: false, texto: 'El proveedor respondió con HTTP 401' } });
  p.el('pedido').value = 'x';
  await p.el('generar').onclick();
  assert.match(p.el('status').textContent, /HTTP 401/);
  assert.equal(p.el('status').className, 'mal');
  assert.match(p.el('status').textContent, /Revisa la key/, 'el error trae la ayuda');
  assert.equal(p.el('reintentar').hidden, false, 'ofrece Reintentar');
  const q = panelSimulado({ respuesta: { ok: true, json: { accion: 'diapositivas', avisos: [], diapositivas: [{ title: 'T', bullets: ['uno'] }] } }, fallaPowerPoint: 'La API no está disponible' });
  q.el('pedido').value = 'x';
  await q.el('generar').onclick();
  await q.el('insert').onclick();
  assert.match(q.el('status').textContent, /^PowerPoint: La API/);
  await p.vaciar(); await q.vaciar();
  assert.equal(p.eventos.find(e => e.tipo === 'borrador').ok, false);
  const ins = q.eventos.find(e => e.tipo === 'insertar');
  assert.equal(ins.ok, false); assert.equal(ins.codigo, 'GeneralException'); assert.equal(ins.nivel, 'error');
});

test('resumen de logs (npm run logs): agrupa errores y genera señales', () => {
  const base = { app: 'glm-ppt', version: '0.2.0', sesion: 's1', origen: 'panel', nivel: 'info' };
  const ev = [
    { ...base, ts: '2026-12-06T10:00:00Z', tipo: 'borrador', ok: true, ms: 900 },
    { ...base, ts: '2026-12-06T10:01:00Z', tipo: 'insertar', ok: false, nivel: 'error', error: 'GeneralException en A1' },
    { ...base, ts: '2026-12-06T10:02:00Z', app: 'glm-excel', tipo: 'herramienta', nombre: 'dar_formato', ok: false, error: 'InvalidArgument 12' },
    { ...base, ts: '2026-12-06T10:03:00Z', app: 'glm-excel', tipo: 'herramienta', nombre: 'dar_formato', ok: false, error: 'InvalidArgument 13' },
    { ...base, ts: '2026-12-06T10:04:00Z', app: 'glm-excel', tipo: 'herramienta', nombre: 'dar_formato', ok: true },
  ];
  const r = resumir(ev);
  assert.equal(r.ppt.insertar.n - r.ppt.insertar.ok, 1);
  assert.equal(r.herramientas[0].nombre, 'dar_formato'); assert.equal(r.herramientas[0].pct_falla, 67);
  assert.deepEqual(r.herramientas[0].errores_frecuentes, ['2× InvalidArgument N']);
  assert.ok(r.senales.some(s => /dar_formato falla 67/.test(s)));
  assert.ok(r.senales.some(s => /PowerPoint: 1 de 1 «insertar»/.test(s)));
  assert.equal(normalizarError('No existe la hoja «Ventas» en B12:C40'), 'No existe la hoja «…» en <celda>');
});

test("resumen distingue bloqueos de prueba y estados de llamadas fallidas", () => {
  const eventos = [
    { tipo: "bloqueado", nivel: "aviso", de_prueba: true },
    { tipo: "bloqueado", nivel: "aviso" },
    { tipo: "llamada_modelo", nivel: "info", status: 200 },
    { tipo: "llamada_modelo", nivel: "error", status: 500 }
  ].map(e => ({ ...e, app: "glm-ppt", ts: "2026-12-06T12:00:00Z" }));
  const r = resumir(eventos);
  assert.equal(r.apps["glm-ppt"].avisos, 1);
  assert.equal(r.apps["glm-ppt"].de_prueba, 1);
  assert.equal(r.modelo["glm-ppt"].errores, 1);
  assert.deepEqual(r.modelo["glm-ppt"].status_error, [500]);
  assert.equal(r.errores.length, 2);
  assert.equal(r.apps["glm-ppt"].errores, 1);
  assert.ok(r.senales.some(s => s.includes("500") && !s.includes("200")));
});

test('resumen de logs: status_error solo con llamadas fallidas y los bloqueos de la prueba aparte (propuestas 3 y 5 de glm-excel)', () => {
  const base = { app: 'glm-ppt', version: '0.2.1', sesion: 's1', origen: 'servidor' };
  const r = resumir([
    { ...base, ts: '2026-12-07T10:00:00Z', tipo: 'llamada_modelo', nivel: 'info', ok: true, status: 200, ms: 800 },
    { ...base, ts: '2026-12-07T10:01:00Z', tipo: 'llamada_modelo', nivel: 'error', ok: false, status: 401, ms: 300 },
    { ...base, ts: '2026-12-07T10:02:00Z', tipo: 'bloqueado', nivel: 'aviso', de_prueba: true, ruta: '/draft' },
  ]);
  assert.deepEqual(r.modelo['glm-ppt'].status_error, [401]);
  assert.equal(r.apps['glm-ppt'].avisos, 0);
  assert.equal(r.apps['glm-ppt'].de_prueba, 1);
  assert.ok(!r.senales.some(s => /bloqueados/.test(s)));
});

// bitacora.mjs, scripts/prueba-integral.mjs y scripts/ver-logs.mjs deben ser iguales en los dos repositorios.
test('archivos compartidos idénticos en glm-ppt y glm-excel', { skip: !fs.existsSync(path.join(ROOT, '..', 'glm-excel', 'bitacora.mjs')) && 'glm-excel no está en ../glm-excel' }, () => {
  const leer = f => fs.readFileSync(f, 'utf8').replace(/\r\n/g, '\n');
  const distintos = ['bitacora.mjs', 'scripts/prueba-integral.mjs', 'scripts/ver-logs.mjs']
    .filter(f => !fs.existsSync(path.join(ROOT, '..', 'glm-excel', f)) || leer(path.join(ROOT, f)) !== leer(path.join(ROOT, '..', 'glm-excel', f)));
  assert.deepEqual(distintos, [], 'Copia estos archivos al otro repositorio en el mismo ciclo (AGENTS.md de glm-excel, regla 4): ' + distintos.join(', '));
});

test('GLM, OpenRouter y DeepSeek usan esfuerzo bajo salvo que haya uno fijo o se pida no enviarlo', () => {
  const ds = { LLM_BASE_URL: 'https://api.deepseek.com', LLM_MODEL: 'deepseek-flash', LLM_API_KEY: 'k' };
  for (const url of ['https://api.deepseek.com', 'https://api.z.ai/api/paas/v4', 'https://openrouter.ai/api/v1']) assert.equal(getConfig({ ...ds, LLM_BASE_URL: url }).esfuerzo, 'low', url);
  assert.equal(getConfig({ ...ds, LLM_REASONING_EFFORT: 'high' }).esfuerzo, 'high');
  assert.equal(getConfig({ ...ds, LLM_SEND_EFFORT: 'false' }).esfuerzo, '');
  assert.equal(getConfig({ ...ds, LLM_BASE_URL: 'https://prov.test/v1' }).esfuerzo, '');
});
