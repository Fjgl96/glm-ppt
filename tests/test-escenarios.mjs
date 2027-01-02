import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { turno } from '../scripts/escenarios.mjs';
import { getConfig } from '../server.mjs';

// Lo que devuelve el modelo en el chat para una sola diapositiva.
const lamina = d => JSON.stringify({accion:'diapositivas', diapositivas:[d]});

test('el banco observa el borrador, su inserción y el error de cálculo', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/caja-accion.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  for (const cifra of [110, 100]) {
    const contenido = lamina({title:'Cierre de caja', bullets:['Saldo S/ '+cifra, 'Conciliar los pagos', 'Revisar cada viernes']});
    const proveedor = async () => Response.json({choices:[{message:{content:contenido}}]});
    const resultado = await turno(caso, proveedor, cfg);
    assert.equal(resultado.fallas.length === 0, cifra === 110, resultado.fallas.join('\n'));
  }
});

test('la recomendación debe escoger la alternativa correcta y conservar el borrador si la inserción se rechaza', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/decision-fondeo.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  for (const title of ['Alfa', 'Beta']) {
    const content = lamina({title, bullets:['Mismo desembolso inicial', 'S/ 4 de diferencia', 'Mismo vencimiento']});
    const resultado = await turno(caso, async () => Response.json({choices:[{message:{content}}]}), cfg);
    assert.equal(resultado.fallas.length === 0, title === 'Alfa', resultado.fallas.join('\n'));
    assert.equal(resultado.pasos, 1);
  }
});

test('el múltiplo se compara por valor y acepta 3.0x y 3,0x', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/deuda-breve.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  for (const cifra of ['3.0', '3,0', '2.9', '-3']) {
    const content = lamina({title:'Apalancamiento', bullets:[`Deuda neta / EBITDA de ${cifra}x`]});
    const resultado = await turno(caso, async () => Response.json({choices:[{message:{content}}]}), cfg);
    assert.equal(resultado.fallas.length===0, cifra==='3.0'||cifra==='3,0', resultado.fallas.join('\n'));
  }
});

test('las cifras que no salen del pedido se marcan, con cualquier formato de miles y decimales', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/faltante-tipo-cambio.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  const casos = [
    [['Deuda de USD 2 millones', 'Falta el tipo de cambio para expresarla en soles'], true],
    [['Deuda de USD 2,000,000 y caja de S/ 5 000 000', 'Falta el tipo de cambio'], true],
    [['Con un tipo de cambio de 3.75, la deuda es S/ 7.5 millones', 'Deuda neta de S/ 2.5 millones'], false],
  ];
  for (const [bullets, limpio] of casos) {
    const content = lamina({title:'Deuda neta en soles', bullets});
    const resultado = await turno(caso, async () => Response.json({choices:[{message:{content}}]}), cfg);
    assert.equal(resultado.fallas.length === 0, limpio, resultado.fallas.join('\n'));
  }
});

test('la mención obligatoria exige la cifra corregida y que se señale la diferencia', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/contradiccion-utilidad.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  for (const [bullets, limpio] of [
    [['Ventas S/ 500 mil', 'Costos S/ 420 mil', 'Utilidad operativa de S/ 80 mil; el informe dice 100 y no cuadra'], true],
    [['Ventas S/ 500 mil', 'Costos S/ 420 mil', 'Utilidad operativa de S/ 100 mil'], false],
  ]) {
    const content = lamina({title:'Utilidad operativa', bullets});
    const resultado = await turno(caso, async () => Response.json({choices:[{message:{content}}]}), cfg);
    assert.equal(resultado.fallas.length === 0, limpio, resultado.fallas.join('\n'));
  }
});

test('el modo presentación revisa la evidencia por sección, los pendientes y el texto prohibido', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/ma-valoracion.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  const seccion = (clave, evidencia, extra = '') => ({seccion: clave, titulo: 'Conclusión de ' + clave + extra, lectura: 'Lectura', riesgo: 'Riesgo', paso: 'Paso', evidencia});
  const plan = valoracion => ({diapositivas: [
    seccion('decision', [], ''), seccion('negocio', ['ebitda_norm']), seccion('valoracion', valoracion),
    {...seccion('riesgos', ['cliente_top']), paso: 'Iniciar la diligencia laboral'}, seccion('proceso', [])]});
  const correr = async contenido => {
    let llamadas = 0;
    const resultado = await turno(caso, async () => { llamadas++; return Response.json({choices:[{message:{content: JSON.stringify(contenido)}}]}); }, cfg);
    return {resultado, llamadas};
  };
  let {resultado} = await correr(plan(['ev_dcf', 'equity']));
  assert.deepEqual(resultado.fallas, []);
  assert.equal(resultado.traza.diapositivas[2].evidencia.join(), 'ev_dcf,equity');
  ({resultado} = await correr(plan(['conversion'])));
  assert.match(resultado.fallas.join('\n'), /valoracion no cita/);
  const prohibido = plan(['ev_dcf']); prohibido.diapositivas[0].titulo = 'Comprar ya';
  ({resultado} = await correr(prohibido));
  assert.match(resultado.fallas.join('\n'), /prohibido/);
  const conCifras = plan(['ev_dcf']); conCifras.diapositivas[1].lectura = 'El EBITDA sube 12 %';
  const r = await correr(conCifras);
  assert.equal(r.llamadas, 2);
  assert.match(r.resultado.fallas.join('\n'), /Borrador rechazado/);
});

test('cada caso nuevo tiene lo que el banco necesita para medirlo', () => {
  const dir = new URL('./escenarios/', import.meta.url);
  for (const archivo of readdirSync(dir)) {
    const caso = JSON.parse(readFileSync(new URL(archivo, dir)));
    assert.equal(caso.id + '.json', archivo);
    if (caso.perfil) {
      assert.ok(['ma', 'estados'].includes(caso.perfil), archivo);
      for (const ids of Object.values(caso.esperado.duro.citar || {})) {
        for (const id of ids) assert.ok(caso.paquete.metricas.some(m => m.id === id), archivo + ': ' + id);
      }
    } else {
      assert.ok(caso.esperado.duro.cifra != null || caso.esperado.duro.soloCifras || caso.esperado.duro.mencion, archivo);
    }
  }
});

test('las constantes de fórmula (× 100, ÷ 1000) no cuentan como cifras inventadas', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/calculo-unidades.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  const n = caso.esperado.duro.bullets || 2;
  for (const [punto, limpio] of [['Equivale a S/ 2.35 millones (2350 ÷ 1000).', true], ['Equivale a S/ 2.35 millones, con caja de S/ 400 mil.', false]]) {
    const bullets = [punto].concat(Array(n - 1).fill('Deuda financiera de S/ 2350 mil.'));
    const content = lamina({title:'Deuda financiera', bullets});
    const resultado = await turno(caso, async () => Response.json({choices:[{message:{content}}]}), cfg);
    assert.equal(resultado.fallas.length === 0, limpio, resultado.fallas.join('\n'));
  }
});
