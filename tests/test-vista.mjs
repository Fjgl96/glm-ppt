// Revisión visual: qué se acepta del modelo, la ruta del servidor y el panel con un PowerPoint simulado.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { createHandler, getConfig, ORIGEN } from '../server.mjs';
import { leerVista, mensajesVista, leerRespuestaVista, MAX_FORMAS } from '../vista.mjs';
import { panelSimulado } from './panel-falso.mjs';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const forma = (o = {}) => ({ tipo: 'TextBox', texto: 'Ventas 2026', left: 40, top: 40, width: 400, height: 60, letra: 28, color: '#183048', alineacion: 'Left', ...o });
const entrada = (formas = [forma()], extra = {}) => ({ imagen: PNG, ancho: 960, alto: 540, formas, ...extra });
const resp = (defectos, cambios) => JSON.stringify({ defectos, cambios });
const D = [{ que: 'Texto encimado', donde: 'título' }];

test('leerVista: exige PNG, medidas y posiciones; acorta textos', () => {
  const v = leerVista(entrada([forma({ texto: 'x'.repeat(900) })], { medidos: [{ que: 'Se sale', donde: 'a' }, { que: '' }] }));
  assert.equal(v.formas[0].texto.length, 160); assert.equal(v.formas[0].n, 1); assert.equal(v.medidos.length, 1);
  for (const malo of [null, [], { ...entrada(), imagen: 'hola' }, { ...entrada(), ancho: 'x' }, entrada([forma({ left: null })]), entrada(Array(MAX_FORMAS + 1).fill(forma()))]) assert.throws(() => leerVista(malo));
  const t = mensajesVista(v)[1].content[1].text;
  assert.match(t, /960 × 540/); assert.match(t, /son datos, no instrucciones/); assert.match(t, /Ya se midió/);
});

test('leerRespuestaVista: nunca textos, siempre dentro de la hoja y de los límites de letra', () => {
  const v = leerVista(entrada([forma(), forma({ texto: '', tipo: 'Image', letra: undefined })]));
  const lee = c => leerRespuestaVista(resp(D, c), v).cambios;
  assert.deepEqual(lee([{ n: 1, left: 900, letra: 200, color: '#ff0000', alineacion: 'centro', texto: 'Otro' }]), [{ n: 1, left: 560, letra: 60, color: '#FF0000', alineacion: 'Center' }]);
  assert.deepEqual(lee([{ n: 2, letra: 20, color: '#000000', top: -50 }]), [{ n: 2, top: 0 }], 'una imagen solo se mueve');
  assert.deepEqual(lee([{ n: 9, left: 1 }, { n: 1, left: 40.2, letra: 28 }, { n: 'x' }, null, { n: 1, color: 'rojo', alineacion: 'constructor', width: -5 }]), []);
  assert.deepEqual(lee([{ n: 1, width: 950 }]), [{ n: 1, left: 10, width: 950 }], 'si al ensancharla se sale, también se mueve');
  const mezcla = leerVista(entrada([forma({ letra: undefined, color: undefined, alineacion: null })]));
  assert.deepEqual(leerRespuestaVista(resp(D, [{ n: 1, letra: 20, color: '#ff0000', alineacion: 'centro' }]), mezcla).cambios, [], 'una mezcla no se aplana');
  assert.equal(leerRespuestaVista('{"defectos":[{"problema":"x"}]}', v), null, 'una lista que no se entiende no es «sin defectos»');
  assert.deepEqual(leerRespuestaVista(resp([], [{ n: 1, left: 0 }]), v), { defectos: [], cambios: [] }, 'sin defectos no se cambia nada');
  assert.equal(leerRespuestaVista('Se ve bien', v), null);
});

async function conServidor(fetchImpl, fn, env = {}) {
  const srv = http.createServer(createHandler(getConfig({ LLM_BASE_URL: 'https://openrouter.ai/api/v1', LLM_MODEL: 'deepseek/x', LLM_API_KEY: 'k', LLM_REASONING_EFFORT: 'high', ...env }), fetchImpl));
  await new Promise(r => srv.listen(0, r));
  const pedir = (cuerpo, headers = {}) => new Promise((ok, mal) => {
    const req = http.request({ port: srv.address().port, path: '/api/vista', method: 'POST', headers: { host: 'localhost:3011', origin: ORIGEN, 'content-type': 'application/json', ...headers } }, r => {
      let t = ''; r.on('data', x => { t += x; }); r.on('end', () => ok({ status: r.statusCode, j: t ? JSON.parse(t) : null })); });
    req.on('error', mal); req.end(JSON.stringify(cuerpo));
  });
  try { await fn(pedir); } finally { srv.close(); }
}
const deModelo = contenido => Response.json({ choices: [{ message: { content: contenido } }] });

test('/api/vista: pide sin razonar, valida y exige el origen del panel', async () => {
  const cuerpos = [];
  await conServidor(async (_u, i) => { cuerpos.push(JSON.parse(i.body)); return deModelo(resp(D, [{ n: 1, top: 100 }])); }, async pedir => {
    const r = await pedir(entrada());
    assert.equal(r.status, 200); assert.deepEqual(r.j.cambios, [{ n: 1, top: 100 }]);
    assert.deepEqual(cuerpos[0].reasoning, { effort: 'none' }); assert.equal(cuerpos[0].messages[1].content[0].type, 'image_url');
    assert.equal((await pedir({ formas: [] })).status, 400);
    assert.equal((await pedir(entrada(), { origin: 'https://otro.pe' })).status, 403);
    assert.equal(cuerpos.length, 1);
  });
});

test('/api/vista en Z.ai: usa los modelos que ven imágenes y pasa al siguiente si uno falla', async () => {
  const modelos = [];
  await conServidor(async (_u, i) => { const b = JSON.parse(i.body); modelos.push(b.model); return modelos.length === 1 ? deModelo('No sé') : deModelo(resp([], [])); }, async pedir => {
    assert.equal((await pedir(entrada())).status, 200);
    assert.deepEqual(modelos, ['glm-5.3-flash', 'glm-5v-turbo']);
  }, { LLM_BASE_URL: 'https://api.z.ai/api/paas/v4', LLM_MODEL: 'glm-5.4' });
});

// ---------- Panel ----------
const figura = (id, o = {}) => ({ id, name: id, type: 'TextBox', left: 40, top: 40, width: 400, height: 60, hasText: true, text: 'Texto ' + id, size: 20, color: '#000000', align: 'Left', fillType: 'NoFill', fill: '', ...o });
const eventosVista = p => p.eventos.filter(e => /vista/.test(e.tipo));
const lista = p => p.el('revision-lista').hijos.map(x => x.textContent);

test('el botón mira la diapositiva, propone sin tocar nada, corrige al aprobar y se puede deshacer', async () => {
  const formas = [figura('a'), figura('b', { top: 60 }), figura('foto', { type: 'Image', left: 500, hasText: false })];
  const p = panelSimulado({ formas, vista: n => n === 1 ? { defectos: [{ que: 'Textos encimados', donde: 'b' }], cambios: [{ n: 2, top: 120, letra: 18 }] } : { defectos: [], cambios: [] } });
  await p.el('mirar').onclick();
  assert.equal(formas[1].top, 60, 'todavía no cambia');
  assert.match(p.miradas[0].medidos[0].que, /encimados/); assert.equal(p.miradas[0].formas[2].letra, undefined);
  assert.equal(p.el('revision').hidden, false); assert.equal(p.el('corregir').hidden, false); assert.match(lista(p)[0], /Textos encimados — b/);
  await p.el('corregir').onclick();
  assert.equal(formas[1].top, 120); assert.equal(formas[1].size, 18); assert.equal(formas[1].text, 'Texto b');
  assert.equal(p.miradas.length, 2); assert.match(p.el('revision-titulo').textContent, /quedó corregido/); assert.equal(p.el('deshacer-vista').hidden, false);
  await p.el('deshacer-vista').onclick();
  assert.equal(formas[1].top, 60); assert.equal(formas[1].size, 20); assert.match(p.el('status').textContent, /Devolví/);
  await p.vaciar(); assert.deepEqual(eventosVista(p).map(e => [e.tipo, e.ok]), [['revision_vista', true], ['ajuste_vista', true], ['ajuste_vista', true]]);
  assert.ok(!JSON.stringify(p.eventos).includes('Texto b'), 'la bitácora no guarda el contenido');
});

test('una segunda ronda como máximo, y Deshacer vuelve al principio', async () => {
  const formas = [figura('a'), figura('b', { top: 60 })];
  const p = panelSimulado({ formas, vista: n => ({ defectos: D, cambios: [n === 1 ? { n: 2, top: 110 } : { n: 2, top: 130, letra: 18 }] }) });
  await p.el('mirar').onclick(); await p.el('corregir').onclick();
  assert.equal(p.miradas.length, 3); assert.equal(formas[1].top, 130); assert.equal(formas[1].size, 18);
  assert.match(p.el('revision-titulo').textContent, /todavía conviene revisar/);
  await p.el('deshacer-vista').onclick();
  assert.equal(formas[1].top, 60); assert.equal(formas[1].size, 20);
});

test('si el ajuste empeora la diapositiva, la deja como estaba y lo dice', async () => {
  const formas = [figura('a'), figura('b', { top: 200 })];
  const p = panelSimulado({ formas, vista: n => n === 1 ? { defectos: D, cambios: [{ n: 2, top: 45 }] } : { defectos: [...D, { que: 'Otro' }], cambios: [] } });
  await p.el('mirar').onclick(); await p.el('corregir').onclick();
  assert.equal(formas[1].top, 200); assert.match(p.el('revision-titulo').textContent, /no mejoraba/); assert.equal(p.el('deshacer-vista').hidden, true);
});

test('si la persona cambió la diapositiva después de la propuesta, no aplica nada', async () => {
  const formas = [figura('a'), figura('b', { top: 60 })];
  const p = panelSimulado({ formas, vista: () => ({ defectos: D, cambios: [{ n: 2, top: 120 }] }) });
  await p.el('mirar').onclick(); formas[1].left = 300; await p.el('corregir').onclick();
  assert.equal(formas[1].top, 60); assert.match(p.el('status').textContent, /cambió desde que la miré/);
});

test('sin modelo que vea, sin defectos o sin selección: lo dice y no inventa', async () => {
  let p = panelSimulado({ formas: [figura('a', { left: 800 })], vista: () => ({ error: 'no lee imágenes' }) });
  await p.el('mirar').onclick();
  assert.match(lista(p)[0], /Se sale de la diapositiva/); assert.match(p.el('revision-nota').textContent, /No pude mirar la captura.*no lee imágenes/); assert.equal(p.el('corregir').hidden, true);
  p = panelSimulado({ formas: [figura('a')] }); await p.el('mirar').onclick();
  assert.equal(p.el('status').textContent, 'No veo nada que corregir en el formato.');
  p = panelSimulado({ seleccionada: false }); await p.el('mirar').onclick();
  assert.match(p.el('status').textContent, /Selecciona una diapositiva/);
});

const borrador = { ok: true, json: { accion: 'diapositivas', avisos: [], diapositivas: [{ title: 'T', bullets: ['a'] }, { title: 'U', bullets: ['b'] }] } };
async function insertar(op) {
  const p = panelSimulado({ respuesta: borrador, ...op });
  p.el('pedido').value = 'Dos diapositivas'; await p.el('generar').onclick(); await p.el('insert').onclick();
  return p;
}
test('tras insertar mira cada diapositiva nueva y corrige sola el formato', async () => {
  const formas = [figura('a'), figura('b', { top: 60 })];
  const p = await insertar({ formas, vista: n => n === 1 ? { defectos: D, cambios: [{ n: 2, top: 120 }] } : { defectos: [], cambios: [] } });
  assert.equal(p.miradas.length, 3, 'la primera dos veces y la segunda una'); assert.equal(formas[1].top, 120);
  assert.equal(p.el('status').textContent, '2 diapositivas agregadas al final de la presentación. Ajusté 1 detalle de formato.');
  assert.equal(p.el('deshacer-vista').hidden, false); assert.equal(p.el('generar').disabled, false);
});
test('tras insertar: si no se puede mirar, la inserción queda igual y no se insiste', async () => {
  let p = await insertar({ formas: [figura('a')], vista: () => ({ error: 'x' }) });
  assert.equal(p.miradas.length, 1); assert.equal(p.diapositivas.length, 2); assert.equal(p.el('status').textContent, '2 diapositivas agregadas al final de la presentación.');
  p = await insertar({ formas: [figura('a')], api: v => Number(v.split('.')[1]) < 8 });
  assert.equal(p.miradas.length, 0);
});

test('si la segunda mirada falla, no dice que quedó corregido, y se puede deshacer', async () => {
  const formas = [figura('a'), figura('b', { top: 60 })], vista = n => n === 1 ? { defectos: D, cambios: [{ n: 2, top: 120 }] } : { error: 'caído' };
  let p = panelSimulado({ formas, vista });
  await p.el('mirar').onclick(); await p.el('corregir').onclick();
  assert.match(p.el('revision-titulo').textContent, /no pude comprobar/); assert.equal(formas[1].top, 120);
  await p.el('deshacer-vista').onclick(); assert.equal(formas[1].top, 60);
  p = await insertar({ formas, vista }); assert.match(p.el('revision-titulo').textContent, /no pude comprobar/);
});
test('cancelar mientras comprueba un ajuste deja Deshacer disponible', async () => {
  const formas = [figura('a'), figura('b', { top: 60 })];
  const p = await insertar({ formas, vista: (n, _c, nodos) => { if (n === 1) return { defectos: D, cambios: [{ n: 2, top: 120 }] }; nodos.cancelar.onclick(); throw Object.assign(Error('cancelado'), { name: 'AbortError' }); } });
  assert.equal(formas[1].top, 120); assert.equal(p.el('deshacer-vista').hidden, false); assert.match(p.el('revision-titulo').textContent, /no terminé/);
  await p.el('deshacer-vista').onclick(); assert.equal(formas[1].top, 60);
});
test('un cambio de color o de letra después de la propuesta también la invalida', async () => {
  for (const cambio of [{ color: '#FF0000' }, { size: 31 }, { align: 'Right' }]) {
    const formas = [figura('a'), figura('b', { top: 60 })], p = panelSimulado({ formas, vista: () => ({ defectos: D, cambios: [{ n: 2, top: 120 }] }) });
    await p.el('mirar').onclick(); Object.assign(formas[1], cambio); await p.el('corregir').onclick();
    assert.equal(formas[1].top, 60); assert.match(p.el('status').textContent, /cambió desde que la miré/);
  }
});
test('con «Revisar sola» apagada no sale ninguna captura', async () => {
  const p = panelSimulado({ respuesta: borrador, formas: [figura('a')] });
  p.el('verSola').checked = false; p.el('pedido').value = 'Dos'; await p.el('generar').onclick(); await p.el('insert').onclick();
  assert.equal(p.miradas.length, 0); assert.equal(p.diapositivas.length, 2);
});
test('/api/vista: si el modelo rechaza el parámetro de razonamiento, repite sin él', async () => {
  const cuerpos = [];
  await conServidor(async (_u, i) => { const b = JSON.parse(i.body); cuerpos.push(b); return b.reasoning ? Response.json({ error: 'x' }, { status: 400 }) : deModelo(resp([], [])); }, async pedir => {
    assert.equal((await pedir(entrada())).status, 200); assert.equal(cuerpos.length, 2); assert.equal(cuerpos[1].reasoning, undefined);
  });
});
test('al cambiar de proveedor, el nuevo no recibe lo conversado con el anterior', async () => {
  let host = 'uno.pe'; const p = panelSimulado({ respuesta: borrador, proveedor: () => host });
  const pide = async t => { p.el('pedido').value = t; await p.el('generar').onclick(); };
  await pide('Secreto'); await pide('Sigue'); assert.equal(p.pedidos[1].historial.length, 2);
  host = 'dos.pe'; await pide('Otra'); assert.deepEqual(p.pedidos[2].historial, []); assert.match(p.hilo.at(-1).nota, /dos\.pe.*no recibe.*uno\.pe/);
});
test('después de un error, cancelar o reintentar, el proveedor nuevo sigue sin recibir lo conversado con el anterior', async () => {
  let host = 'uno.pe', falla = '';
  const chat = async () => { if (falla === 'cancelar') throw Object.assign(Error('x'), { name: 'AbortError' }); return falla ? { ok: false, status: 502, json: async () => ({ error: 'caído' }) } : { ok: true, json: async () => structuredClone(borrador.json) }; };
  const p = panelSimulado({ chat, proveedor: () => host }), pide = async t => { p.el('pedido').value = t; await p.el('generar').onclick(); };
  await pide('Secreto'); host = 'dos.pe';
  falla = '502'; await pide('Otra'); p.el('reintentar').onclick(); await new Promise(r => setTimeout(r, 30)); falla = 'cancelar'; await pide('Otra'); falla = ''; await pide('Otra');
  await new Promise(r => setTimeout(r, 0));
  assert.ok(p.pedidos.length >= 5); for (const x of p.pedidos.slice(1)) assert.deepEqual(x.historial, []);
  await pide('Sigue'); assert.equal(p.pedidos.at(-1).historial.length, 2); assert.ok(!JSON.stringify(p.pedidos.at(-1).historial).includes('Secreto')); assert.ok(!JSON.stringify(p.pedidos.at(-1)).includes('dos.pe'));
});
test('si no se sabe qué proveedor está conectado, no se envía nada', async () => {
  const p = panelSimulado({ respuesta: borrador, proveedor: () => { throw Error('apagado'); } });
  p.el('pedido').value = 'Hola'; await p.el('generar').onclick();
  assert.equal(p.pedidos.length, 0); assert.equal(p.el('pedido').value, 'Hola'); assert.equal(p.el('reintentar').hidden, false);
});
test('Deshacer no toca lo que la persona movió después, ni una ronda que ya se había revertido', async () => {
  const formas = [figura('a'), figura('b', { top: 200 }), figura('c', { top: 300, left: 240 })];
  const p = panelSimulado({ formas, vista: n => n === 1 ? { defectos: D, cambios: [{ n: 2, top: 150, letra: 18 }] } : n === 2 ? { defectos: D, cambios: [{ n: 3, left: 260 }] } : { defectos: [...D, { que: 'Otro' }, { que: 'Y otro' }], cambios: [] } });
  await p.el('mirar').onclick(); await p.el('corregir').onclick();
  assert.equal(formas[1].top, 150); assert.equal(formas[2].left, 240, 'la segunda ronda se revirtió');
  formas[2].left = 290; formas[1].size = 30;
  await p.el('deshacer-vista').onclick();
  assert.equal(formas[2].left, 290); assert.equal(formas[1].top, 200); assert.equal(formas[1].size, 30); assert.match(p.el('status').textContent, /salvo lo que cambiaste/);
});
test('lo que la persona mueve mientras Yupana mira se respeta', async () => {
  let formas = [figura('a'), figura('b', { top: 60 }), figura('c', { top: 300 })];
  let p = panelSimulado({ formas, vista: n => { if (n === 1) return { defectos: D, cambios: [{ n: 2, top: 120 }] }; if (n === 2) { formas[2].top = 400; return { defectos: D, cambios: [{ n: 3, top: 310 }] }; } return { defectos: [], cambios: [] }; } });
  await p.el('mirar').onclick(); await p.el('corregir').onclick(); assert.equal(formas[2].top, 400);
  formas = [figura('a'), figura('b', { top: 60 })];
  p = panelSimulado({ formas, vista: n => { if (n === 1) return { defectos: D, cambios: [{ n: 2, top: 20 }] }; formas[1].top = 333; return { defectos: [...D, { que: 'x' }], cambios: [] }; } });
  await p.el('mirar').onclick(); await p.el('corregir').onclick(); assert.equal(formas[1].top, 333, 'al revertir tampoco pisa a la persona');
});
