import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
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
