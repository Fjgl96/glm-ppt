import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import http from 'node:http';
import { mkdtempSync, mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { createHandler, getConfig, ORIGEN, LIBRO_PPT } from '../server.mjs';
import { crearBitacora } from '../bitacora.mjs';
import { panelSimulado } from './panel-falso.mjs';

const paquete = {
  version: 1, libro: 'Modelo sintético.xlsx', corte: '2028-12-31',
  metricas: [
    { id: 'margen', nombre: 'Margen operativo', periodo: '2028', escenario: 'Base', unidad: '%', valor: 25.75, fuente: "'Estado de resultados'!C4" },
    { id: 'caja', nombre: 'Caja final', periodo: '2028', escenario: 'Base', unidad: 'PEN', valor: -11, fuente: 'Caja!B9' },
  ],
  pendientes: ['Conciliar deuda con el cronograma.'],
};

// Excel falso: guarda lo que recibe y entrega los pedidos de la cola.
function excelFalso(pedidos = []) {
  const llamadas = [];
  const excel = async (ruta, { method = 'GET', body } = {}) => {
    llamadas.push({ ruta, method, body });
    if (ruta === '/api/paneles' && method === 'POST') return { status: 200, datos: { ok: true } };
    if (/\/pedidos$/.test(ruta)) return { status: 200, datos: { pedido: pedidos.shift() || null } };
    if (/\/respuesta$/.test(ruta)) return { status: 200, datos: { ok: true } };
    return { status: 404, datos: null };
  };
  return { excel, llamadas };
}

function servidor(excel) {
  const bitacora = crearBitacora({ dir: '', app: 'glm-ppt', version: 'prueba', nivel: 'info' });
  const handler = createHandler({ ...getConfig({}), excel, bitacora });
  return { handler, bitacora };
}

async function pedir(handler, metodo, ruta, cuerpo, headers = metodo === 'POST' ? { origin: ORIGEN } : {}) {
  const req = Object.assign(Readable.from(cuerpo === undefined ? [] : [JSON.stringify(cuerpo)]), {
    url: ruta, method: metodo, headers: { host: new URL(ORIGEN).host, ...headers },
  });
  let status, contenido;
  await handler(req, { writeHead(codigo) { status = codigo; }, setHeader() {}, end(texto) { contenido = texto; } });
  return { status, datos: contenido ? JSON.parse(contenido) : null };
}

test('el servidor registra el panel en Excel como PowerPoint, no como libro', async () => {
  const { excel, llamadas } = excelFalso();
  const { handler } = servidor(excel);
  const r = await pedir(handler, 'POST', '/api/excel/registrar', { id: 'abc<>12' });
  assert.deepEqual(r.datos, { conectado: true });
  assert.deepEqual(llamadas[0], { ruta: '/api/paneles', method: 'POST', body: { id: 'ppt-abc12', app: 'powerpoint', libro: LIBRO_PPT } });
});

test('sin GLM para Excel el panel queda desconectado sin error', async () => {
  const { handler } = servidor(async () => { throw Error('ECONNREFUSED'); });
  assert.deepEqual((await pedir(handler, 'POST', '/api/excel/registrar', { id: 'abc' })).datos, { conectado: false });
  assert.equal((await pedir(handler, 'GET', '/api/excel/pedidos?id=abc')).status, 502);
});

test('el relevo exige el origen del panel', async () => {
  const { excel, llamadas } = excelFalso();
  const { handler } = servidor(excel);
  assert.equal((await pedir(handler, 'POST', '/api/excel/registrar', { id: 'abc' }, {})).status, 403);
  assert.equal((await pedir(handler, 'POST', '/api/excel/registrar', { id: 'abc' }, { origin: 'https://localhost:3000' })).status, 403);
  assert.equal((await pedir(handler, 'GET', '/api/excel/pedidos?id=abc', undefined, { origin: 'https://otro.test' })).status, 403);
  assert.equal(llamadas.length, 0);
});

test('un paquete válido pasa al panel ya revisado y la respuesta la arma el servidor', async () => {
  const { excel, llamadas } = excelFalso([{ id: 'p1-x', herramienta: 'recibir_paquete', argumentos: { paquete } }]);
  const { handler, bitacora } = servidor(excel);
  const r = await pedir(handler, 'GET', '/api/excel/pedidos?id=abc');
  assert.equal(r.status, 200);
  assert.equal(r.datos.pedido.id, 'p1-x');
  assert.equal(r.datos.pedido.paquete.metricas.length, 2);
  assert.equal(llamadas[0].ruta, '/api/paneles/ppt-abc/pedidos');
  const resp = await pedir(handler, 'POST', '/api/excel/respuesta', { id: 'abc', pedido: 'p1-x', cargado: true, resultado: { ok: true, estado: 'otro texto' } });
  assert.deepEqual(resp.datos, { ok: true });
  const enviada = llamadas.at(-1);
  assert.equal(enviada.ruta, '/api/paneles/ppt-abc/respuesta');
  assert.equal(enviada.body.pedido, 'p1-x');
  assert.equal(enviada.body.resultado.ok, true);
  assert.match(enviada.body.resultado.estado, /No se insertó nada/);
  const ev = bitacora.consultar({ tipo: 'paquete_excel' });
  assert.equal(ev.length, 1);
  assert.equal(ev[0].metricas, 2);
  assert.ok(!JSON.stringify(ev).includes('Margen operativo'), 'la bitácora no guarda el contenido del paquete');
});

test('otras herramientas y paquetes inválidos se rechazan sin llegar al panel', async () => {
  const { excel, llamadas } = excelFalso([
    { id: 'p1', herramienta: 'escribir_rango', argumentos: { rango: 'A1', valores: [[1]] } },
    { id: 'p2', herramienta: 'recibir_paquete', argumentos: { paquete: { ...paquete, version: 2 } } },
  ]);
  const { handler } = servidor(excel);
  for (const id of ['p1', 'p2']) {
    const r = await pedir(handler, 'GET', '/api/excel/pedidos?id=abc');
    assert.deepEqual(r.datos, { pedido: null });
    const respuesta = llamadas.at(-1);
    assert.equal(respuesta.body.pedido, id);
    assert.ok(respuesta.body.resultado.error);
  }
});

test('el panel carga el paquete de Excel para revisión y no inserta nada', async () => {
  const respuestas = [];
  let entregado = false, abierto = false;
  let enviadoAlModelo;
  const panel = panelSimulado({
    inicial: [['Diapositiva que ya existía']],
    excel: async (url, init) => {
      if (url === '/api/excel/registrar') return { ok: true, status: 200, json: async () => ({ conectado: true }) };
      if (url.startsWith('/api/excel/pedidos')) {
        const pedido = !abierto || entregado ? null : { id: 'p1-x', paquete };
        if (pedido) entregado = true;
        return { ok: true, status: 200, json: async () => ({ pedido }) };
      }
      if (url === '/api/excel/respuesta') { respuestas.push(JSON.parse(init.body)); return { ok: true, status: 200, json: async () => ({ ok: true }) }; }
      throw Error('ruta inesperada ' + url);
    },
    presentacion: async body => { enviadoAlModelo = JSON.parse(body); return { ok: false, status: 502, text: async () => JSON.stringify({ error: 'sin modelo en la prueba' }) }; },
  });
  await new Promise(r => setTimeout(r, 0));
  assert.equal(panel.el('excel').hidden, false);
  assert.equal(respuestas.length, 0);
  // Estado inicial del panel real: una diapositiva, sin borradores a la vista.
  panel.el('modo').value = 'slide';
  panel.el('preview').hidden = true;
  panel.el('preview-deck').hidden = true;
  abierto = true;
  await panel.vaciar();
  await new Promise(r => setTimeout(r, 0));
  assert.equal(respuestas.length, 1);
  assert.equal(respuestas[0].pedido, 'p1-x');
  assert.equal(respuestas[0].cargado, true);
  assert.equal(panel.el('modo').value, 'ma');
  assert.equal(panel.el('recibido').hidden, false);
  assert.match(panel.el('recibido-texto').textContent, /Modelo sintético\.xlsx · corte 2028-12-31 · 2 cifras/);
  assert.match(panel.el('status').textContent, /nada se inserta sin tu revisión/);
  assert.equal(panel.diapositivas.length, 1);

  panel.el('prompt').value = 'Propuesta para el comité';
  await panel.el('generate').onclick();
  assert.deepEqual(enviadoAlModelo.paquete, paquete);
  assert.equal(panel.diapositivas.length, 1);

  panel.el('quitar-paquete').onclick();
  assert.equal(panel.el('recibido').hidden, true);
  await panel.el('generate').onclick();
  assert.equal(enviadoAlModelo.paquete, null);
});

test('una sola configuración: sin key propia usa la de glm-excel de la carpeta de al lado', async () => {
  const { cargarEntorno } = await import('../server.mjs');
  const dir = mkdtempSync(join(tmpdir(), 'glm-config-'));
  const ppt = join(dir, 'glm-ppt'), xl = join(dir, 'glm-excel');
  mkdirSync(ppt); mkdirSync(xl);
  writeFileSync(join(xl, '.env'), '﻿# comentario\r\nLLM_API_KEY="clave-excel"\r\nPORT=3005\r\nLLM_MAX_TOKENS=999\r\nLLM_TIMEOUT=5\r\n');
  let env = cargarEntorno({ raiz: ppt, entorno: {} });
  let cfg = getConfig(env);
  assert.equal(cfg.apiKey, 'clave-excel');
  assert.equal(cfg.baseUrl, 'https://api.z.ai/api/paas/v4');
  assert.equal(cfg.model, 'glm-5.4');
  assert.equal(cfg.excelPuerto, 3005);
  assert.equal(cfg.fuenteKey, 'glm-excel');
  assert.equal(env.LLM_TIMEOUT, undefined, 'de Excel solo se toman el proveedor, su puerto y la sección «Avanzado»');
  assert.equal(env.LLM_MAX_TOKENS, '999', 'el «Máximo de tokens» de Excel también vale aquí');
  assert.equal(cfg.salidaPresentacion, 8192, 'un máximo menor que 1024 no cuenta');

  writeFileSync(join(ppt, '.env'), 'LLM_BASE_URL=https://otro.test/v1\nLLM_MODEL=propio\nLLM_API_KEY=clave-ppt\n');
  cfg = getConfig(cargarEntorno({ raiz: ppt, entorno: {} }));
  assert.deepEqual([cfg.apiKey, cfg.model, cfg.baseUrl, cfg.fuenteKey], ['clave-ppt', 'propio', 'https://otro.test/v1', 'propio']);
  cfg = getConfig(cargarEntorno({ raiz: ppt, entorno: { LLM_MODEL: 'del-entorno' } }));
  assert.equal(cfg.model, 'del-entorno');
  const solo = join(mkdtempSync(join(tmpdir(), 'glm-solo-')), 'glm-ppt');
  mkdirSync(solo);
  assert.equal(getConfig(cargarEntorno({ raiz: solo, entorno: {} })).apiKey, '');
});

test('la sección «Avanzado» de Excel vale en PowerPoint: temperatura, esfuerzo fijo y techo de salida', async () => {
  const { cargarEntorno } = await import('../server.mjs');
  const dir = mkdtempSync(join(tmpdir(), 'glm-avanzado-'));
  const ppt = join(dir, 'glm-ppt'), xl = join(dir, 'glm-excel');
  mkdirSync(ppt); mkdirSync(xl);
  writeFileSync(join(xl, '.env'), 'LLM_BASE_URL=https://openrouter.ai/api/v1\nLLM_MODEL=deepseek/x\nLLM_API_KEY=k\nLLM_TEMPERATURE=0.3\nLLM_MAX_TOKENS=4096\nLLM_REASONING_EFFORT=high\nLLM_SEND_EFFORT=true\n');
  let cfg = getConfig(cargarEntorno({ raiz: ppt, entorno: {} }));
  assert.equal(cfg.temperatura, 0.3);
  assert.equal(cfg.esfuerzo, 'high');
  assert.equal(cfg.campoEsfuerzo, 'reasoning', 'OpenRouter lee reasoning.effort');
  assert.equal(cfg.salidaPresentacion, 4096, 'el máximo de Excel es un techo');
  assert.equal(cfg.techoSalida, 4096);
  writeFileSync(join(xl, '.env'), 'LLM_API_KEY=k\nLLM_MAX_TOKENS=32768\nLLM_REASONING_EFFORT=high\nLLM_SEND_EFFORT=false\n');
  cfg = getConfig(cargarEntorno({ raiz: ppt, entorno: {} }));
  assert.equal(cfg.temperatura, undefined);
  assert.equal(cfg.esfuerzo, '', '«No enviar» gana');
  assert.equal(cfg.campoEsfuerzo, 'reasoning_effort');
  assert.equal(cfg.salidaPresentacion, 8192, 'con un máximo alto, la presentación sigue empezando en 8192');
  assert.equal(cfg.techoSalida, 32768);
  writeFileSync(join(xl, '.env'), 'LLM_API_KEY=k\nLLM_SEND_EFFORT=true\n');
  assert.equal(getConfig(cargarEntorno({ raiz: ppt, entorno: {} })).esfuerzo, '', 'según «Velocidad» no aplica: PowerPoint no tiene ese selector');
});

test('el borrador envía los opcionales de «Avanzado», los quita si el proveedor los rechaza y toma los cambios sin reiniciar', async () => {
  const cuerpos = [];
  let rechazar = false;
  const f = async (url, init) => {
    const b = JSON.parse(init.body); cuerpos.push(b);
    if (rechazar && (b.temperature !== undefined || b.reasoning)) return { ok: false, status: 400, json: async () => ({ error: { message: 'unsupported' } }) };
    return { ok: true, status: 200, json: async () => ({ choices: [{ message: { content: '{"title":"T","bullets":["a","b"]}' } }] }) };
  };
  let env = { LLM_BASE_URL: 'https://openrouter.ai/api/v1', LLM_MODEL: 'm', LLM_API_KEY: 'k', LLM_TEMPERATURE: '0.2', LLM_REASONING_EFFORT: 'low', LLM_SEND_EFFORT: 'true' };
  const cfg = { ...getConfig(env), logsDir: '' };
  cfg.recargar = () => ({ ...getConfig(env), logsDir: '' });
  const handler = createHandler(cfg, f);
  const s = await new Promise(ok => { const x = http.createServer(handler); x.listen(0, '127.0.0.1', () => ok(x)); });
  const pedir = () => new Promise((ok, mal) => {
    const req = http.request({ host: '127.0.0.1', port: s.address().port, path: '/draft', method: 'POST', headers: { host: 'localhost:3011', origin: 'https://localhost:3011' } }, res => { let d = ''; res.on('data', c => d += c); res.on('end', () => ok({ status: res.statusCode, texto: d })); });
    req.on('error', mal); req.write('resume el trimestre'); req.end();
  });
  try {
    assert.equal((await pedir()).status, 200);
    assert.equal(cuerpos.at(-1).temperature, 0.2);
    assert.deepEqual(cuerpos.at(-1).reasoning, { effort: 'low' });
    assert.equal(cuerpos.at(-1).reasoning_effort, undefined);
    rechazar = true;
    assert.equal((await pedir()).status, 200, 'sigue sin los opcionales');
    assert.equal(cuerpos.at(-1).temperature, undefined);
    assert.equal(cuerpos.at(-1).reasoning, undefined);
    env = { LLM_BASE_URL: 'https://openrouter.ai/api/v1', LLM_MODEL: 'otro', LLM_API_KEY: 'k' };
    rechazar = false;
    await pedir();
    assert.equal(cuerpos.at(-1).model, 'otro', 'el cambio del .env vale sin reiniciar');
    assert.equal(cuerpos.at(-1).temperature, undefined);
  } finally { s.close(); }
});

test('herencia desde Excel: dentro de su carpeta, y nunca la key de Excel para otro proveedor', async () => {
  const { cargarEntorno } = await import('../server.mjs');
  // PowerPoint dentro de glm-excel (así viene en el paquete de Windows antiguo): hereda igual que de la carpeta de al lado.
  const xl = join(mkdtempSync(join(tmpdir(), 'glm-dentro-')), 'glm-excel');
  const ppt = join(xl, 'glm-ppt');
  mkdirSync(ppt, { recursive: true });
  writeFileSync(join(xl, 'package.json'), '{"name":"glm-excel"}');
  writeFileSync(join(xl, '.env'), 'LLM_API_KEY=clave-excel\nPORT=3007\nLLM_TEMPERATURE=0.4\n');
  let env = cargarEntorno({ raiz: ppt, entorno: {} });
  let cfg = getConfig(env);
  assert.deepEqual([cfg.apiKey, cfg.fuenteKey, cfg.excelPuerto, cfg.temperatura], ['clave-excel', 'glm-excel', 3007, 0.4]);
  assert.equal(cfg.archivoCompartido, join(xl, '.env'), 'el mensaje de inicio dice de dónde vino');
  // Configuración propia a medias: otra URL sin key propia. La key de Excel no viaja a ese proveedor.
  writeFileSync(join(ppt, '.env'), 'LLM_BASE_URL=https://otro-proveedor.test/v1\nLLM_MODEL=otro\n');
  env = cargarEntorno({ raiz: ppt, entorno: {} });
  cfg = getConfig(env);
  assert.equal(cfg.apiKey, '');
  assert.equal(cfg.sinKeyPorProveedor, true);
  // La misma URL que Excel (solo otro modelo) sí hereda la key.
  writeFileSync(join(ppt, '.env'), 'LLM_BASE_URL=https://api.z.ai/api/paas/v4/\nLLM_MODEL=glm-4.6\n');
  cfg = getConfig(cargarEntorno({ raiz: ppt, entorno: {} }));
  assert.deepEqual([cfg.apiKey, cfg.model], ['clave-excel', 'glm-4.6']);
});

test('si el .env cambia a una configuración incompleta a mitad de sesión, sigue la anterior y lo avisa una vez', async () => {
  const modelos = [];
  const f = async (url, init) => {
    modelos.push([url, JSON.parse(init.body).model, init.headers.Authorization]);
    return { ok: true, status: 200, json: async () => ({ choices: [{ message: { content: '{"title":"T","bullets":["a","b"]}' } }] }) };
  };
  let env = { LLM_BASE_URL: 'https://prov.test/v1', LLM_MODEL: 'm1', LLM_API_KEY: 'k1' };
  let falla = null;
  const bitacora = crearBitacora({ app: 'glm-ppt', version: 't' });
  const cfg = { ...getConfig(env), logsDir: '', bitacora };
  cfg.recargar = () => { if (falla) throw falla; return { ...getConfig(env), logsDir: '', bitacora }; };
  const handler = createHandler(cfg, f);
  const s = await new Promise(ok => { const x = http.createServer(handler); x.listen(0, '127.0.0.1', () => ok(x)); });
  const pedir = () => new Promise((ok, mal) => {
    const req = http.request({ host: '127.0.0.1', port: s.address().port, path: '/draft', method: 'POST', headers: { host: 'localhost:3011', origin: 'https://localhost:3011' } }, res => { let d = ''; res.on('data', c => d += c); res.on('end', () => ok({ status: res.statusCode, texto: d })); });
    req.on('error', mal); req.write('resume el trimestre'); req.end();
  });
  const log = console.log; console.log = () => {};
  try {
    assert.equal((await pedir()).status, 200);
    env = { LLM_BASE_URL: 'https://otro.test/v1', LLM_MODEL: 'm2', LLM_API_KEY: '' };
    assert.equal((await pedir()).status, 200, 'sigue funcionando con la anterior');
    await pedir();
    falla = new Error('No pude leer .env: EACCES');
    assert.equal((await pedir()).status, 200);
    assert.deepEqual(modelos.map(m => m[1]), ['m1', 'm1', 'm1', 'm1']);
    assert.ok(modelos.every(m => m[0].startsWith('https://prov.test/v1') && m[2] === 'Bearer k1'), 'ni la URL ni la key cambiaron');
    const avisos = bitacora.consultar({ tipo: 'config_recarga' });
    assert.equal(avisos.length, 2, 'un aviso por motivo, no uno por borrador');
    falla = null; env = { LLM_BASE_URL: 'https://prov.test/v1', LLM_MODEL: 'm3', LLM_API_KEY: 'k1' };
    await pedir();
    assert.equal(modelos.at(-1)[1], 'm3', 'una configuración completa se toma de nuevo');
  } finally { console.log = log; s.close(); }
});

function servidorBorrador(cfg, f) {
  const handler = createHandler(cfg, f);
  return new Promise(ok => { const x = http.createServer(handler); x.listen(0, '127.0.0.1', () => ok({ x, handler })); }).then(({ x, handler }) => ({
    handler,
    pedir: (texto = 'resume el trimestre') => new Promise((ok, mal) => {
      const req = http.request({ host: '127.0.0.1', port: x.address().port, path: '/draft', method: 'POST', headers: { host: 'localhost:3011', origin: 'https://localhost:3011' } }, res => { let d = ''; res.on('data', c => d += c); res.on('end', () => ok({ status: res.statusCode, texto: d })); });
      req.on('error', mal); req.write(texto); req.end();
    }),
    cerrar: () => x.close(),
  }));
}
const okBorrador = () => ({ ok: true, status: 200, json: async () => ({ choices: [{ message: { content: '{"title":"T","bullets":["a","b"]}' } }] }) });

test('dos borradores a la vez: el reintento del primero va a su proveedor aunque el segundo haya releído otro', async () => {
  const llamadas = [];
  let soltar; const espera = new Promise(r => { soltar = r; });
  const f = async (url, init) => {
    const b = JSON.parse(init.body);
    llamadas.push({ url, modelo: b.model, auth: init.headers.Authorization, contenido: b.messages[1].content });
    if (llamadas.length === 1) { await espera; return { ok: false, status: 503, headers: { get: () => '0' }, body: { cancel: async () => {} } }; }
    return okBorrador();
  };
  let env = { LLM_BASE_URL: 'https://prov-a.test/v1', LLM_MODEL: 'modelo-a', LLM_API_KEY: 'key-a' };
  const cfg = { ...getConfig(env), logsDir: '', esperar: async () => {} };
  cfg.recargar = () => ({ ...getConfig(env), logsDir: '', esperar: async () => {} });
  const s = await servidorBorrador(cfg, f);
  try {
    const a = s.pedir('contenido A');
    while (!llamadas.length) await new Promise(r => setTimeout(r, 5));
    env = { LLM_BASE_URL: 'https://prov-b.test/v1', LLM_MODEL: 'modelo-b', LLM_API_KEY: 'key-b' };
    assert.equal((await s.pedir('contenido B')).status, 200);
    soltar();
    assert.equal((await a).status, 200);
    const deA = llamadas.filter(l => l.contenido === 'contenido A');
    assert.equal(deA.length, 2);
    assert.ok(deA.every(l => l.url.startsWith('https://prov-a.test/v1') && l.modelo === 'modelo-a' && l.auth === 'Bearer key-a'), JSON.stringify(deA));
    const deB = llamadas.filter(l => l.contenido === 'contenido B');
    assert.ok(deB.every(l => l.url.startsWith('https://prov-b.test/v1') && l.auth === 'Bearer key-b'));
  } finally { s.cerrar(); }
});

test('la recarga rechaza una URL mal formada o http fuera de la PC, aunque los demás campos estén', async () => {
  const urls = [];
  const f = async (url) => { urls.push(url); return okBorrador(); };
  let env = { LLM_BASE_URL: 'https://prov.test/v1', LLM_MODEL: 'm', LLM_API_KEY: 'k' };
  const cfg = { ...getConfig(env), logsDir: '' };
  cfg.recargar = () => ({ ...getConfig(env), logsDir: '' });
  const s = await servidorBorrador(cfg, f);
  const log = console.log; console.log = () => {};
  try {
    for (const mala of ['no es una url', 'http://prov.test/v1', 'ftp://prov.test/v1']) {
      env = { LLM_BASE_URL: mala, LLM_MODEL: 'm', LLM_API_KEY: 'k' };
      assert.equal((await s.pedir()).status, 200);
    }
    assert.ok(urls.every(u => u.startsWith('https://prov.test/v1')), JSON.stringify(urls));
    assert.ok(s.handler.bitacora.consultar({ tipo: 'config_recarga' }).length >= 1);
  } finally { console.log = log; s.cerrar(); }
});

test('el mensaje al panel sale del estado HTTP, nunca del texto de un error aunque empiece como uno del proveedor', async () => {
  const f = async () => { throw new Error('El proveedor dijo: key-marcador-5555'); };
  const cfg = { ...getConfig({ LLM_BASE_URL: 'https://prov.test/v1', LLM_MODEL: 'm', LLM_API_KEY: 'key-marcador-5555' }), logsDir: '', esperar: async () => {} };
  const s = await servidorBorrador(cfg, f);
  try {
    const r = await s.pedir();
    assert.equal(r.status, 502);
    assert.ok(!r.texto.includes('key-marcador-5555') && !r.texto.includes('dijo'), r.texto);
    assert.match(r.texto, /no llegué al proveedor/);
  } finally { s.cerrar(); }
});
