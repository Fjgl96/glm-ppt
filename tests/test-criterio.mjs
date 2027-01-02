import test from 'node:test';
import assert from 'node:assert/strict';
import { PERFILES, leerPaquete, leerPresentacion, leerSolicitudPresentacion } from '../presentacion.mjs';

function diapositivas(perfil, titulo, lectura, metricas) {
  const secciones = Object.keys(PERFILES[perfil].secciones);
  const paquete = leerPaquete({ version: 1, libro: 'Caso', corte: '2025', pendientes: [], metricas });
  const borrador = { diapositivas: secciones.map((seccion, i) => ({
    seccion, titulo: i ? 'Punto pendiente' : titulo, lectura: i ? 'Falta evidencia' : lectura,
    riesgo: 'Revisar el alcance', paso: 'Solicitar el detalle', evidencia: i ? [] : metricas.map(m => m.id),
  })) };
  return leerPresentacion(JSON.stringify(borrador), { perfil, paquete });
}

function p(id, titulo, regla = 'acepta', op = {}) {
  test(id, () => {
    const serie = (op.periodos || ['2024', '2025']).map((periodo, i) => ({
      periodo, valor: (op.valores || [18, 12])[i], id: 'm' + i, nombre: op.nombre || 'Margen EBITDA',
      escenario: i && op.mixto ? 'Proyectado' : 'Real', unidad: op.unidad || '%', fuente: 'Modelo!B' + (i + 1),
    }));
    if (op.invertir) serie.reverse();
    const ejecutar = () => diapositivas('estados', titulo, op.lectura || 'Revisar los supuestos', serie);
    if (regla === 'acepta') assert.doesNotThrow(ejecutar);
    else assert.throws(ejecutar, { regla });
  });
}

p('P01 dirección', 'El margen EBITDA mejora con fuerza en 2025', 'direccion');
p('P01 lectura', 'Revisar el cierre', 'direccion', {lectura: 'El margen aumentó en 2025'});
p('P01 trimestres', 'El margen sube', 'direccion', {periodos: ['Q4 2024', 'Q1 2025'], invertir:true});
p('P01 tendencia correcta', 'El margen se deteriora');
p('P01 sin inferencia', 'El margen se mantiene bajo presión');
p('P01 negación', 'El margen no mejora');
p('P01 condición', 'El margen podría mejorar si se ajustan los precios');
p('P01 deuda', 'La deuda baja', 'acepta', {nombre: 'Deuda', unidad: 'PEN'});
p('P02 múltiplo', 'La deuda se duplica', 'cifras', {nombre: 'Deuda', unidad: 'PEN', valores: [100,210]});
p('P02 proporción', 'La deuda supera el doble', 'cifras');
p('P02 porcentaje', 'El margen baja quince por ciento', 'cifras');
p('P02 fracción', 'El margen cae a la mitad', 'cifras');
p('P02 tiempo', 'Revisar el margen en Q1 de 2025');
p('P03 mezcla', 'El margen varía', 'escenarios', {mixto:true});
p('P03 mezcla identificada', 'Margen real frente al proyectado', 'acepta', {mixto:true});
p('cobertura', 'El DSCR se deteriora', 'direccion', {nombre: 'DSCR', unidad: 'veces', valores: [1.15,1.42]});
p('costos en descenso', 'Los costos caen', 'acepta', {nombre: 'Costos', unidad: 'PEN'});
p('verbo nuevo', 'Las ventas repuntan', 'direccion', {nombre: 'Ventas', unidad: 'PEN'});
p('crecimiento nulo', 'La deuda aumenta', 'direccion', {nombre: 'Deuda', unidad: 'USD', valores: [100,100]});
p('resumen de periodos', 'El margen mejora', 'direccion', {periodos: ['1S 2024', '1S 2025']});
p('pregunta condicional', 'Si el margen mejora habría espacio para invertir');
p('múltiplo en pasado', 'La deuda se duplicó', 'cifras');
p('serie que vuelve al punto de partida', 'El margen sube', 'acepta', { periodos: ['2023', '2024', '2025'], valores: [12, 18, 12] });

for (const perfil of ['gestion', 'proyecto']) {
  test('perfil de presentación ' + perfil, () => {
    const sol = leerSolicitudPresentacion(JSON.stringify({ objetivo: perfil, pedido: 'Decidir condiciones' }));
    const deck = diapositivas(sol.perfil, 'Pendientes del comité', 'Revisar la información', []);
    assert.equal(deck.diapositivas.length, 5);
  });
}
