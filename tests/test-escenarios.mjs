import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { turno } from '../scripts/escenarios.mjs';
import { getConfig } from '../server.mjs';

test('el banco observa el borrador, su inserción y el error de cálculo', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/caja-accion.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  for (const cifra of [110, 100]) {
    const contenido = JSON.stringify({title:'Cierre de caja', bullets:['Saldo S/ '+cifra, 'Conciliar los pagos', 'Revisar cada viernes']});
    const proveedor = async () => Response.json({choices:[{message:{content:contenido}}]});
    const resultado = await turno(caso, proveedor, cfg);
    assert.equal(resultado.fallas.length === 0, cifra === 110, resultado.fallas.join('\n'));
  }
});

test('la recomendación debe escoger la alternativa correcta y conservar el borrador si la inserción se rechaza', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/decision-fondeo.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  for (const title of ['Alfa', 'Beta']) {
    const content = JSON.stringify({title, bullets:['Mismo desembolso inicial', 'S/ 4 de diferencia', 'Mismo vencimiento']});
    const resultado = await turno(caso, async () => Response.json({choices:[{message:{content}}]}), cfg);
    assert.equal(resultado.fallas.length === 0, title === 'Alfa', resultado.fallas.join('\n'));
    assert.equal(resultado.pasos, 1);
  }
});

test('el múltiplo se compara por valor y acepta 3.0x y 3,0x', async () => {
  const caso = JSON.parse(readFileSync(new URL('./escenarios/deuda-breve.json', import.meta.url)));
  const cfg = getConfig({LLM_API_KEY:'simulada', LLM_MODEL:'guion', LLM_BASE_URL:'https://simulado.invalid'});
  for (const cifra of ['3.0', '3,0', '2.9', '-3']) {
    const content = JSON.stringify({title:'Apalancamiento', bullets:[`Deuda neta / EBITDA de ${cifra}x`]});
    const resultado = await turno(caso, async () => Response.json({choices:[{message:{content}}]}), cfg);
    assert.equal(resultado.fallas.length===0, cifra==='3.0'||cifra==='3,0', resultado.fallas.join('\n'));
  }
});
