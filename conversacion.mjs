// La conversación de Yupana para PowerPoint: qué se le pide al modelo en cada turno y cómo se revisa lo que devuelve.
// Módulo puro (sin red ni PowerPoint). El modelo devuelve solo JSON con una de estas acciones:
//   diapositivas → { diapositivas: [{ title, bullets }] }
//   presentacion → { perfil }: la estructura, las cifras y las fuentes las arma presentacion.mjs
//   conversar    → { respuesta }
import { PERFILES, leerPaquete } from './presentacion.mjs';
import { faltantes } from './core/cifras.mjs';

export const MAX_PEDIDO = 12000;
export const MAX_DIAPOSITIVAS = 10;
const MAX_TURNOS = 12, MAX_HISTORIAL = 40000;

export function leerTurno(cuerpo) {
  if (!cuerpo || typeof cuerpo !== 'object' || Array.isArray(cuerpo)) throw Error('Solicitud inválida.');
  const pedido = typeof cuerpo.pedido === 'string' ? cuerpo.pedido.trim() : '';
  if (!pedido) throw Error('Escribe qué necesitas.');
  if (pedido.length > MAX_PEDIDO) throw Error(`El pedido supera los ${MAX_PEDIDO} caracteres.`);
  const crudo = cuerpo.historial === undefined ? [] : cuerpo.historial;
  if (!Array.isArray(crudo) || crudo.some(m => !m || !['usuario', 'asistente'].includes(m.rol) || typeof m.texto !== 'string')) throw Error('Historial inválido.');
  const historial = [];
  let largo = 0;
  for (const m of crudo.slice(-MAX_TURNOS).reverse()) {
    largo += m.texto.length;
    if (largo > MAX_HISTORIAL) break;
    historial.unshift({ rol: m.rol, texto: m.texto });
  }
  while (historial.length && historial[0].rol !== 'usuario') historial.shift();
  return { pedido, historial, paquete: cuerpo.paquete == null ? null : leerPaquete(cuerpo.paquete) };
}

const PISTAS = {
  json: 'La respuesta anterior no cumplió el formato. Devuelve solo el objeto JSON de una acción.',
  cortada: 'La respuesta anterior se cortó por largo. Usa menos texto y cierra el JSON.',
  cantidad: 'La respuesta anterior no respetó la cantidad de viñetas pedida.',
};

export function mensajesTurno(t, regla = '') {
  const sistema = [
    'Eres Yupana para PowerPoint, un asistente que prepara diapositivas conversando con la persona. Responde en el idioma del pedido.',
    'En cada turno elige una acción y devuelve solo un objeto JSON válido, sin texto antes ni después.',
    `Acción "diapositivas", para una o varias diapositivas de título y viñetas: {"accion":"diapositivas","diapositivas":[{"title":"título breve con la conclusión","bullets":["1 a 4 textos breves"]}]}. Haz la cantidad que pidan (máximo ${MAX_DIAPOSITIVAS}); si no la dicen, una.`,
    'Acción "presentacion", solo si piden una presentación completa de uno de estos tipos, o usar las cifras adjuntas de Excel: {"accion":"presentacion","perfil":"clave"}. Claves: ' +
      Object.entries(PERFILES).map(([k, p]) => `${k} (${p.nombre})`).join(', ') + '. El contenido se prepara después.',
    'Acción "conversar", para saludar, aclarar o decir qué falta: {"accion":"conversar","respuesta":"..."}. Todavía no puedes leer ni cambiar las diapositivas que ya están en el archivo: si lo piden, dilo y ofrece preparar el texto si lo pegan.',
    'Si el pedido corrige o continúa tu resultado anterior, usa la misma acción y devuelve el resultado completo ya corregido.',
    'Si fijan una cantidad de viñetas entre 1 y 4, cúmplela. Conserva las cifras de la persona. Si pide un cálculo, verifica la operación y pon la unidad. Identifica las hipótesis y no inventes datos.',
    t.paquete ? 'Hay cifras de Excel adjuntas: para usarlas, elige "presentacion" con el perfil más cercano.' : '',
    PISTAS[regla] || '',
  ].filter(Boolean).join('\n');
  return [{ role: 'system', content: sistema }, ...t.historial.map(m => ({ role: m.rol === 'usuario' ? 'user' : 'assistant', content: m.texto })), { role: 'user', content: t.pedido }];
}

const fuera = (mensaje, regla = 'json') => Object.assign(Error(mensaje), { regla });
const dichos = t => [...t.historial.filter(m => m.rol === 'usuario').map(m => m.texto), t.pedido];

export function leerRespuestaTurno(t, content, cantidad) {
  let j;
  try { j = JSON.parse(String(content || '').trim().replace(/^\x60\x60\x60(?:json)?\s*|\s*\x60\x60\x60$/gi, '')); } catch { throw fuera('No es JSON.'); }
  if (j?.accion === 'conversar') {
    if (typeof j.respuesta !== 'string' || !j.respuesta.trim()) throw fuera('Falta la respuesta.');
    return { accion: 'conversar', respuesta: j.respuesta.trim(), avisos: [] };
  }
  if (j?.accion === 'presentacion') {
    if (!Object.hasOwn(PERFILES, j.perfil)) throw fuera('Perfil desconocido.');
    return { accion: 'presentacion', perfil: j.perfil };
  }
  if (j?.accion !== 'diapositivas' || !Array.isArray(j.diapositivas) || !j.diapositivas.length || j.diapositivas.length > MAX_DIAPOSITIVAS) throw fuera('Faltan las diapositivas.');
  const diapositivas = j.diapositivas.map(d => {
    if (typeof d?.title !== 'string' || !d.title.trim() || !Array.isArray(d.bullets) || !d.bullets.length || d.bullets.length > 4 ||
      !d.bullets.every(b => typeof b === 'string' && b.trim())) throw fuera('Diapositiva inválida.');
    return { title: d.title.trim(), bullets: d.bullets.map(b => b.trim()) };
  });
  if (cantidad && diapositivas.length === 1 && diapositivas[0].bullets.length !== cantidad) throw fuera('Cantidad de viñetas distinta.', 'cantidad');
  const avisos = [];
  const nuevas = faltantes(diapositivas.map(d => [d.title, ...d.bullets].join('\n')).join('\n'), dichos(t).join('\n'));
  if (nuevas.length) avisos.push({ tipo: 'cifras_nuevas', cifras: nuevas, mensaje: 'Hay cifras que no están en tu pedido: revísalas antes de insertar.' });
  if (t.paquete) avisos.push({ tipo: 'paquete_sin_usar', mensaje: 'No usé las cifras de Excel. Pide una presentación completa para incluirlas con sus fuentes.' });
  return { accion: 'diapositivas', diapositivas, avisos };
}

// El pedido para la presentación completa: lo conversado, el borrador anterior y la última indicación.
export function pedidoPresentacion(t) {
  if (!t.historial.length) return t.pedido;
  const previo = t.historial.filter(m => m.rol === 'asistente').at(-1)?.texto.slice(0, 6000) || '';
  const fin = (previo ? '\n\nTu borrador anterior (corrígelo según lo último y conserva lo demás):\n' + previo : '') + '\n\nLo último que pide la persona, que manda sobre lo anterior:\n' + t.pedido.slice(0, 5000);
  const antes = t.historial.filter(m => m.rol === 'usuario').map(m => m.texto).join('\n');
  return 'Pedidos anteriores:\n' + antes.slice(0, Math.max(0, MAX_PEDIDO - fin.length - 30)) + fin;
}
