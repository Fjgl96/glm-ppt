// La conversación: qué elige el modelo, cómo se revisa y qué hace el panel con varias diapositivas y correcciones.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { Readable } from 'node:stream';
import { createHandler, getConfig, ORIGEN } from '../server.mjs';
import { leerTurno, leerRespuestaTurno, pedidoPresentacion, MAX_PEDIDO } from '../conversacion.mjs';
import { panelSimulado } from './panel-falso.mjs';

const CFG = () => getConfig({ LLM_BASE_URL: 'https://proveedor.test/v1', LLM_MODEL: 'simulado', LLM_API_KEY: 'clave-de-prueba' });
const d = (title, ...bullets) => ({ title, bullets });
const chat = async (respuestas, cuerpo, headers = { origin: ORIGEN }) => {
  const llamadas = [];
  const handler = createHandler(CFG(), async (_u, init) => { llamadas.push(JSON.parse(init.body)); return Response.json({ choices: [{ message: { content: JSON.stringify(respuestas.shift()) } }] }); });
  const req = Object.assign(Readable.from([JSON.stringify(cuerpo)]), { url: '/api/chat', method: 'POST', headers: { host: new URL(ORIGEN).host, ...headers } });
  let status, texto;
  await handler(req, { writeHead(c) { status = c; }, end(t) { texto = t; } });
  return { status, llamadas, json: texto ? JSON.parse(texto) : null };
};

test('varias diapositivas en un pedido, con el historial en orden', async () => {
  const r = await chat([{ accion: 'diapositivas', diapositivas: [d('A', 'uno'), d('B', 'dos')] }],
    { pedido: 'Agrega otra', historial: [{ rol: 'usuario', texto: 'Haz una' }, { rol: 'asistente', texto: '{}' }] });
  assert.equal(r.status, 200);
  assert.equal(r.json.diapositivas.length, 2);
  assert.deepEqual(r.llamadas[0].messages.map(m => m.role), ['system', 'user', 'assistant', 'user']);
});

test('formato inválido: reintenta una vez; viñetas pedidas se cumplen; el chat exige el origen del panel', async () => {
  const r = await chat([{ nada: 1 }, { accion: 'conversar', respuesta: 'Listo' }], { pedido: 'Hola' });
  assert.equal(r.json.respuesta, 'Listo'); assert.equal(r.llamadas.length, 2);
  const v = await chat([{ accion: 'diapositivas', diapositivas: [d('A', 'uno')] }, { accion: 'diapositivas', diapositivas: [d('A', 'uno', 'dos')] }], { pedido: 'Resume el plan en dos viñetas' });
  assert.equal(v.json.diapositivas[0].bullets.length, 2);
  assert.equal((await chat([], { pedido: 'x' }, {})).status, 403);
  assert.equal((await chat([], { pedido: '' })).status, 400);
});

test('avisa las cifras que la persona no dio, también contra turnos anteriores', () => {
  const t = leerTurno({ pedido: 'Más corta', historial: [{ rol: 'usuario', texto: 'Ventas de S/ 1.200' }, { rol: 'asistente', texto: '{}' }] });
  const leer = x => leerRespuestaTurno(t, JSON.stringify({ accion: 'diapositivas', diapositivas: [d('Ventas', x)] })).avisos.length;
  assert.equal(leer('S/ 1.200'), 0);
  assert.equal(leer('S/ 1.900'), 1);
});

test('una corrección de la presentación lleva el borrador anterior y manda lo último', () => {
  const t = leerTurno({ pedido: 'Baja el tono del riesgo', historial: [{ rol: 'usuario', texto: 'P'.repeat(11000) }, { rol: 'asistente', texto: 'BORRADOR' }] });
  const p = pedidoPresentacion(t);
  assert.ok(p.length <= MAX_PEDIDO && p.includes('BORRADOR') && p.endsWith('Baja el tono del riesgo'));
});

test('panel: recorre, edita e inserta varias; después se puede seguir corrigiendo', async () => {
  const p = panelSimulado({ respuesta: { ok: true, json: { accion: 'diapositivas', avisos: [], diapositivas: [d('Uno', 'a'), d('Dos', 'b')] } } });
  p.el('pedido').value = 'Dos diapositivas';
  await p.el('generar').onclick();
  assert.equal(p.diapositivas.length, 0, 'nada se inserta sin revisar');
  assert.equal(p.el('posicion-d').textContent, '1 de 2');
  p.el('siguiente-d').onclick();
  p.el('title').value = 'Dos editada';
  await p.el('insert').onclick();
  assert.deepEqual(p.diapositivas.map(x => x[0]), ['Uno', 'Dos editada']);
  p.el('pedido').value = 'Cambia la segunda';
  await p.el('generar').onclick();
  const h = p.pedidos[1].historial;
  assert.deepEqual(h.map(m => m.rol), ['usuario', 'asistente']);
  assert.equal(JSON.parse(h[1].texto).diapositivas[1].title, 'Dos editada');
  assert.match(p.hilo[1].titulo, /Insertado: 2 diapositivas/);
});

test('cada elemento que usa el panel existe en la página, sin desplegables', () => {
  const js = fs.readFileSync(new URL('../panel.js', import.meta.url), 'utf8'), html = fs.readFileSync(new URL('../panel.html', import.meta.url), 'utf8');
  for (const [, id] of js.matchAll(/el\('([\w-]+)'\)/g)) assert.match(html, new RegExp(`id="${id}"`), id);
  assert.doesNotMatch(html, /<select/);
});
