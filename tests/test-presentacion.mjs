import vm from 'node:vm';
import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { createHandler, getConfig, ORIGEN } from '../server.mjs';
import { PERFILES, PISTAS_REINTENTO, leerPaquete, leerPresentacion } from '../presentacion.mjs';
import { panelSimulado } from './panel-falso.mjs';

const CFG = getConfig({ LLM_BASE_URL: 'https://proveedor.test/v1', LLM_MODEL: 'simulado', LLM_API_KEY: 'clave-de-prueba' });
const paquete = {
  version: 1, libro: 'Modelo sintético.xlsx', corte: '2028-12-31',
  metricas: [
    { id: 'margen_a', nombre: 'Margen operativo', periodo: '2027', escenario: 'Base', unidad: '%', valor: 20.5, fuente: "'Estado de resultados'!$B$4" },
    { id: 'margen_b', nombre: 'Margen operativo', periodo: '2028', escenario: 'Base', unidad: '%', valor: 25.75, fuente: "'Estado de resultados'!C4" },
    { id: 'caja', nombre: 'Caja final', periodo: '2028', escenario: 'Base', unidad: 'PEN', valor: -11, fuente: 'Caja!B9' },
  ],
  pendientes: ['Conciliar deuda con el cronograma.'],
};

function plan(perfil, conEvidencia = true) {
  return { diapositivas: Object.keys(PERFILES[perfil].secciones).map((seccion, i) => ({
    seccion, titulo: 'El margen mejora, pero el saldo de caja exige seguimiento',
    lectura: 'La evolución del margen apoya revisar la hipótesis operativa.',
    riesgo: 'La liquidez puede limitar el avance.',
    paso: 'Contrastar la caja con el cronograma antes del comité.',
    evidencia: !conEvidencia ? [] : i === 0 ? ['margen_a', 'margen_b'] : i === 1 ? ['caja'] : [],
  })) };
}

function proveedor(contenido) {
  return Response.json({ choices: [{ message: { content: JSON.stringify(contenido) } }], usage: { prompt_tokens: 20, completion_tokens: 15 } });
}

async function pedir(handler, body, headers = { origin: ORIGEN }, url = '/presentacion') {
  const req = Object.assign(Readable.from([body]), {
    url, method: 'POST', headers: { host: new URL(ORIGEN).host, ...headers },
  });
  let status, contenido;
  await handler(req, { writeHead(codigo) { status = codigo; }, end(texto) { contenido = texto; } });
  return new Response(contenido, { status });
}
// En el chat el modelo primero elige «presentacion» y su perfil, y luego llega el contenido.
function enChat(perfil) {
  let n = 0;
  const handler = createHandler(CFG, async () => proveedor(n++ % 2 ? plan(perfil) : { accion: 'presentacion', perfil }));
  return body => pedir(handler, body, { origin: ORIGEN }, '/api/chat');
}

test('los paquetes admiten celdas locales citables y rechazan duplicados, enlaces externos o texto en lugar de cifras', () => {
  assert.deepEqual(leerPaquete(paquete), paquete);
  const conMetrica = m => ({ ...paquete, metricas: [{ ...paquete.metricas[0], ...m }] });
  assert.throws(() => leerPaquete(conMetrica({ fuente: '[Otro.xlsx]Datos!B2' })), /fuente/);
  assert.throws(() => leerPaquete(conMetrica({ fuente: 'Modelo!XFE2' })), /límites/);
  assert.throws(() => leerPaquete(conMetrica({ fuente: 'Modelo!B2:B3' })), /fuente/);
  assert.throws(() => leerPaquete(conMetrica({ valor: '20,5' })), /numérico/);
  assert.throws(() => leerPaquete({ ...paquete, metricas: [paquete.metricas[0], paquete.metricas[0]] }), /repetido/);
});

test('la ruta financiera rechaza llamadas ajenas, nunca transmite localizadores y reintenta ante cifras inventadas', async () => {
  const llamadas = [];
  const inventado = plan('ma');
  inventado.diapositivas[0].titulo = 'Comprar por S/ 999';
  const handler = createHandler(CFG, async (_url, init) => {
    llamadas.push(JSON.parse(init.body));
    return proveedor(llamadas.length === 1 ? inventado : plan('ma'));
  });
  const body = JSON.stringify({ objetivo: 'ma', pedido: 'Revisar estructura para el comité', paquete });
  assert.equal((await pedir(handler, body, {})).status, 403);
  assert.equal((await pedir(handler, body, { origin: 'https://localhost:3000' })).status, 403);
  const erroneo = await pedir(handler, JSON.stringify({ objetivo: 'auditoria', pedido: 'X' }));
  assert.equal(erroneo.status, 400);
  assert.equal(llamadas.length, 0);
  const r = await pedir(handler, body);
  assert.equal(r.status, 200);
  const d = await r.json();
  assert.equal(llamadas.length, 2);
  const entrada = JSON.stringify(llamadas);
  assert.match(entrada, /margen_a/);
  assert.match(entrada, /20\.5/);
  assert.doesNotMatch(entrada, /Modelo sintético|Estado de resultados/);
  assert.equal(d.diapositivas[0].diseno, 'barras');
  assert.deepEqual(d.diapositivas[0].evidencia, paquete.metricas.slice(0, 2));
  assert.equal(d.diapositivas[1].diseno, 'cuadro');
  assert.equal(d.diapositivas[2].diseno, 'analisis');
  const eventos = handler.bitacora.consultar({ tipo: 'llamada_modelo' });
  assert.deepEqual(eventos.map(e => e.ok), [false, true]);
  assert.doesNotMatch(JSON.stringify(eventos), /999|Modelo sintético|Conciliar deuda/);
});

test('el servidor descarta IDs ajenos y permite un análisis sin paquete con sus vacíos explícitos', () => {
  const resultado = plan('estados', false);
  const salida = leerPresentacion(JSON.stringify(resultado), { perfil: 'estados', paquete: null });
  assert.equal(salida.libro, null);
  assert.equal(salida.diapositivas.length, 5);
  assert.ok(salida.diapositivas.every(d => d.evidencia.length === 0));
  resultado.diapositivas[0].evidencia = ['ajeno'];
  assert.throws(() => leerPresentacion(JSON.stringify(resultado), { perfil: 'estados', paquete }), /evidencia ajena/);
});

test('el panel conserva la colección hasta confirmar y agrega páginas, anexos y cifras editables', async () => {
  const panel = panelSimulado({ inicial: [['Diapositiva que ya existía']], chat: enChat('ma') });
  panel.el('pedido').value = 'Proponer alternativas para el comité';
  panel.el('paquete').files = [new Blob([JSON.stringify(paquete)])];
  panel.el('preview-deck').hidden = true;
  await panel.el('insert-deck').onclick();
  assert.equal(panel.diapositivas.length, 1);

  await panel.el('generar').onclick();
  assert.equal(panel.el('preview-deck').hidden, false);
  assert.equal(panel.diapositivas.length, 1);
  assert.match(panel.el('evidencia').textContent, /Estado de resultados/);
  assert.match(panel.el('estado-deck').textContent, /7 diapositivas/);
  // Un campo vacío en la diapositiva 2: el panel lleva ahí, nombra el campo y no inserta.
  panel.el('siguiente').onclick();
  panel.el('riesgo').value = '';
  panel.el('anterior').onclick();
  await panel.el('insert-deck').onclick();
  assert.equal(panel.diapositivas.length, 1);
  assert.match(panel.el('posicion').textContent, /^2 de/);
  assert.match(panel.el('status').textContent, /el riesgo de la diapositiva 2/);
  panel.el('riesgo').value = 'Riesgo revisado';
  assert.match(panel.el('c-riesgo').textContent, /^\d+\/150$/);
  panel.el('anterior').onclick();
  panel.el('titulo-deck').value = 'Decisión revisada por la persona';
  panel.el('siguiente').onclick();
  panel.el('anterior').onclick();
  assert.equal(panel.el('titulo-deck').value, 'Decisión revisada por la persona');
  await panel.el('insert-deck').onclick();
  assert.deepEqual(panel.diapositivas[0], ['Diapositiva que ya existía']);
  assert.equal(panel.diapositivas.length, 8);
  assert.ok(panel.diapositivas[1].includes('Decisión revisada por la persona'));
  assert.ok(panel.diapositivas[1].some(t => /25[,.]75 %/.test(t)));
  assert.ok(panel.diapositivas[6].some(t => /Estado de resultados.*B\$4/.test(t)));
  assert.ok(panel.diapositivas[7].includes(paquete.pendientes[0]));
  assert.ok(panel.llamadasPP.some(c => c.tipo === 'Rectangle' && c.pos.width < 168 * 4 / 3 && Math.abs(c.pos.height - 7 * 4 / 3) < 0.01));
  // El lienzo se lleva al tamaño real de la diapositiva (960 × 540) y la cubre entera.
  const cajas = panel.llamadasPP.filter(c => c.pos).map(c => c.pos);
  assert.ok(cajas.some(c => c.left === 0 && c.top === 0 && Math.round(c.width) === 960 && Math.round(c.height) === 540));
  for (const pos of cajas) assert.ok(pos.top >= 0 && pos.top + pos.height <= 540.01 && pos.left >= 0 && pos.left + pos.width <= 960.01);
  assert.deepEqual(panel.marcadoresDe(1), []);
  assert.equal(panel.hilo.at(-1).titulo, 'Insertado: 7 diapositivas', 'cuenta también los anexos');
  const escribir = unidad => vm.runInContext('cifrado(' + JSON.stringify({ valor: 120, unidad }) + ')', panel.ctx);
  assert.deepEqual(['S/ miles', 'S/', 'US$ millones', '%', 'x', 'días'].map(escribir), ['S/ 120 miles', 'S/ 120', 'US$ 120 millones', '120 %', '120 x', '120 días']);
});

test('el modo presentación pide espacio de salida explícito y avisa cuando la respuesta se corta por largo', async () => {
  const cuerpos = [];
  const cortada = () => Response.json({ choices: [{ finish_reason: 'length', message: { content: '{"diapositivas":[{"secc' } }], usage: { prompt_tokens: 20, completion_tokens: 8192 } });
  const handler = createHandler(CFG, async (_url, init) => { cuerpos.push(JSON.parse(init.body)); return cortada(); });
  const res = await pedir(handler, JSON.stringify({ objetivo: 'estados', pedido: 'Cierre anual para el directorio', paquete }));
  assert.equal(res.status, 502);
  assert.match((await res.json()).error, /se cortó por largo/);
  assert.equal(cuerpos.length, 2);
  assert.deepEqual(cuerpos.map(c => c.max_tokens), [8192, 16384]);
  assert.equal(getConfig({ LLM_MAX_SALIDA: '12000' }).salidaPresentacion, 12000);
  assert.equal(getConfig({ LLM_MAX_SALIDA: 'abc' }).salidaPresentacion, 8192);

  let n = 0;
  const recupera = createHandler(CFG, async () => (++n === 1 ? cortada() : proveedor(plan('estados'))));
  const ok = await pedir(recupera, JSON.stringify({ objetivo: 'estados', pedido: 'Cierre anual para el directorio', paquete }));
  assert.equal(ok.status, 200);
  assert.equal(n, 2);

  // La presentación no razona por encima de 'low'; si no hay esfuerzo fijo, no se envía ninguno.
  for (const [esfuerzo, esperado] of [['high', ['low', 'low']], ['low', ['low', 'low']], ['', [undefined, undefined]]]) {
    const niveles = [];
    const h = createHandler({ ...CFG, esfuerzo, campoEsfuerzo: 'reasoning_effort' }, async (_url, init) => { niveles.push(JSON.parse(init.body).reasoning_effort); return niveles.length === 1 ? cortada() : proveedor(plan('estados')); });
    assert.equal((await pedir(h, JSON.stringify({ objetivo: 'estados', pedido: 'Cierre anual para el directorio', paquete }))).status, 200);
    assert.deepEqual(niveles, esperado);
  }

  // Cortada, después incompleta: queda una oportunidad más, con la regla que falló. Y ahí termina.
  for (const [tercera, estado] of [[() => proveedor(plan('estados')), 200], [() => proveedor({ diapositivas: [] }), 502]]) {
    const pedidos = [];
    const h = createHandler(CFG, async (_url, init) => { pedidos.push(JSON.parse(init.body)); return [cortada, () => proveedor({ diapositivas: [] }), tercera][pedidos.length - 1](); });
    assert.equal((await pedir(h, JSON.stringify({ objetivo: 'estados', pedido: 'Cierre anual para el directorio', paquete }))).status, estado);
    assert.equal(pedidos.length, 3);
    assert.match(JSON.stringify(pedidos[2].messages), /no traía todas las secciones/);
    assert.doesNotMatch(pedidos[0].messages[0].content, /"seccion":"clave"/);
  }
});

test('el reintento de presentación dice qué regla rompió el primer borrador y el error la informa', async () => {
  const sistemas = [];
  const limites = [];
  const conCifras = plan('estados');
  conCifras.diapositivas[2].lectura = 'El flujo cayó 40 % frente al año anterior.';
  const largo = plan('estados');
  largo.diapositivas[0].riesgo = 'x'.repeat(151);
  const handler = createHandler(CFG, async (_url, init) => {
    const cuerpo = JSON.parse(init.body);
    sistemas.push(cuerpo.messages[0].content);
    limites.push(cuerpo.max_tokens);
    return proveedor(sistemas.length === 1 ? conCifras : largo);
  });
  const res = await pedir(handler, JSON.stringify({ objetivo: 'estados', pedido: 'Cierre anual para el directorio', paquete }));
  assert.equal(res.status, 502);
  const cuerpo = await res.json();
  assert.equal(cuerpo.regla, 'largo');
  assert.deepEqual(cuerpo.reglas, ['cifras', 'largo']);
  assert.ok(!sistemas[0].includes('La respuesta anterior'));
  assert.ok(sistemas[1].includes(PISTAS_REINTENTO.cifras));
  assert.deepEqual(limites, [8192, 16384]);

  let n = 0;
  const recupera = createHandler(CFG, async () => proveedor(++n === 1 ? largo : plan('estados')));
  assert.equal((await pedir(recupera, JSON.stringify({ objetivo: 'estados', pedido: 'Cierre anual para el directorio', paquete }))).status, 200);
  assert.throws(() => leerPresentacion('no es json', { perfil: 'estados', paquete: null }), e => e.regla === 'json');
});

test('el borrador acepta la sección por su nombre o abreviada y la ordena según el perfil', () => {
  const base = plan('ma', false);
  const nombres = { decision: 'Decisión', negocio: 'negocio', valoracion: 'Valoración y estructura', riesgos: 'RIESGOS', proceso: 'ejecucion' };
  const desordenado = { diapositivas: [...base.diapositivas].reverse().map(d => ({ ...d, seccion: nombres[d.seccion] })) };
  const salida = leerPresentacion(JSON.stringify(desordenado), { perfil: 'ma', paquete: null });
  assert.deepEqual(salida.diapositivas.map(d => d.seccion), Object.values(PERFILES.ma.secciones).map(([n]) => n));
  const repetida = { diapositivas: base.diapositivas.map((d, i) => ({ ...d, seccion: i === 4 ? 'decision' : d.seccion })) };
  assert.throws(() => leerPresentacion(JSON.stringify(repetida), { perfil: 'ma', paquete: null }), e => e.regla === 'secciones');
  const ambigua = { diapositivas: base.diapositivas.map((d, i) => ({ ...d, seccion: i === 0 ? 'xyz' : d.seccion })) };
  assert.throws(() => leerPresentacion(JSON.stringify(ambigua), { perfil: 'ma', paquete: null }), e => e.regla === 'secciones');
});

test('el texto narrativo admite años, trimestres y plazos, pero no montos ni porcentajes', () => {
  const solicitud = { perfil: 'ma', paquete: leerPaquete(paquete) };
  const con = (titulo) => { const p = plan('ma'); p.diapositivas[0].titulo = titulo; return JSON.stringify(p); };
  for (const titulo of ['La adquisición cierra en 2027', 'Los resultados del Q3 sostienen la tesis', 'El plan se ejecuta en 5 años', 'El 2T confirma la recuperación']) {
    assert.equal(leerPresentacion(con(titulo), solicitud).diapositivas[0].titulo, titulo, titulo);
  }
  for (const titulo of ['Comprar por S/ 999', 'El margen sube 20 %', 'Ventas de 12 millones', 'El precio de 8,5 veces EBITDA']) {
    assert.throws(() => leerPresentacion(con(titulo), solicitud), e => e.regla === 'cifras', titulo);
  }
});

test('un 429 o un 5xx del proveedor se reintenta con espera y el borrador sale igual', async () => {
  const esperas = [];
  let n = 0;
  const handler = createHandler({ ...CFG, esperar: async ms => { esperas.push(ms); } }, async () => {
    n++;
    if (n === 1) return new Response('{}', { status: 429, headers: { 'retry-after': '3' } });
    if (n === 2) return new Response('{}', { status: 502 });
    return proveedor(plan('ma'));
  });
  const r = await pedir(handler, JSON.stringify({ objetivo: 'ma', pedido: 'Revisar estructura para el comité', paquete }));
  assert.equal(r.status, 200);
  assert.equal(n, 3);
  assert.deepEqual(esperas, [3000, 3000]);
  assert.equal(handler.bitacora.consultar({ tipo: 'reintento_proveedor' }).length, 2);
});

test('un finish_reason inventado por el proveedor no llega a la bitácora de presentaciones', async () => {
  const handler = createHandler({ ...CFG, logsDir: '' }, async () => Response.json({ choices: [{ message: { content: JSON.stringify(plan('ma')) }, finish_reason: 'marcador-confidencial-fin' }] }));
  const r = await pedir(handler, JSON.stringify({ objetivo: 'ma', pedido: 'Revisar estructura para el comité', paquete }));
  assert.equal(r.status, 200);
  const todo = JSON.stringify(handler.bitacora.consultar({ n: 1000 }));
  assert.ok(!todo.includes('marcador-confidencial-fin') && todo.includes('"fin":"otro"'), todo);
});

for (const perfil of ['gestion', 'proyecto']) {
  test('vista previa sin insertar para ' + perfil, async () => {
    const panel = panelSimulado({ inicial: [['Anterior']], chat: enChat(perfil) });
    panel.el('pedido').value = 'Explicar el cierre al comité';
    panel.el('paquete').files = [new Blob([JSON.stringify(paquete)])];
    panel.el('preview-deck').hidden = true;
    await panel.el('generar').onclick();
    assert.equal(panel.el('preview-deck').hidden, false);
    assert.equal(panel.diapositivas.length, 1);
  });
}
