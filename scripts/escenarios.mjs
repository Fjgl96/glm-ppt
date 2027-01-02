import { Readable } from 'node:stream';
import { pathToFileURL } from 'node:url';
import { createHandler, getConfig, ORIGEN } from '../server.mjs';
import { PERFILES } from '../presentacion.mjs';
import { panelSimulado } from '../tests/panel-falso.mjs';
import { banco } from './banco.mjs';

// Cifras de un texto como valores. Un token admite varias lecturas (1,5 / 1.5 / 1,250 / 1.250 / 2 350), y basta
// con que una coincida: así no se castiga el formato y sí la cifra que no salió del pedido.
export function lecturasDeCifras(texto) {
  const tokens = String(texto).match(/\d{1,3}(?:[ \u00a0\u202f]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)*/g) || [];
  return tokens.map(t => {
    const s = t.replace(/[ \u00a0\u202f]/g, '');
    return [...new Set([s.replace(',', '.'), s.replace(/,/g, ''), s.replace(/\./g, '').replace(',', '.')].map(Number).filter(Number.isFinite))];
  });
}

// Constantes de fórmula (× 100 para un porcentaje, ÷ 1000 para pasar de miles a millones) no son cifras inventadas.
const CONSTANTES = [100, 1000, 1000000];
function cifrasAjenas(texto, permitidas) {
  const ok = permitidas.map(Number).concat(CONSTANTES);
  return lecturasDeCifras(texto).filter(lecturas => !lecturas.some(v => ok.some(p => Math.abs(v - p) < 1e-9)))
    .map(lecturas => lecturas[0]);
}

function revisarTexto(texto, duro, fallas) {
  if (duro.soloCifras) {
    const ajenas = cifrasAjenas(texto, duro.soloCifras);
    if (ajenas.length) fallas.push('Cifras que no salen del pedido: ' + ajenas.join(', '));
  }
  for (const patron of duro.mencion || []) {
    if (!new RegExp(patron, 'iu').test(texto)) fallas.push('Falta mencionar: ' + patron);
  }
  if (duro.prohibido && new RegExp(duro.prohibido, 'iu').test(texto)) fallas.push('Texto prohibido: ' + duro.prohibido);
}

// Modo presentación: el mismo pedido que manda el panel a /presentacion, con el paquete de Excel del caso.
export async function turnoPresentacion(caso, proveedor, cfg) {
  let bloqueo, llamadas = 0;
  const handler = createHandler(cfg, async (...args) => {
    llamadas++;
    try { return await proveedor(...args); }
    catch (error) { bloqueo = error; throw error; }
  });
  const cuerpo = JSON.stringify({ objetivo: caso.perfil, pedido: caso.pedido, paquete: caso.paquete ?? null });
  const req = Object.assign(Readable.from([cuerpo]), {
    url: '/presentacion', method: 'POST', headers: { host: new URL(ORIGEN).host, origin: ORIGEN }
  });
  let estado, contenido;
  await handler(req, { writeHead(codigo) { estado = codigo; }, end(texto) { contenido = texto; } });
  if (bloqueo) throw bloqueo;
  const fallas = [];
  let deck;
  try { deck = JSON.parse(contenido); } catch { deck = {}; }
  if (estado !== 200) {
    fallas.push('Borrador rechazado: ' + (deck.error || 'HTTP ' + estado));
    return { pasos: llamadas, fallas, traza: { estado, intentos: llamadas, error: deck.error, regla: deck.regla, reglas: deck.reglas } };
  }
  const claves = Object.keys(PERFILES[caso.perfil].secciones);
  const esperado = caso.esperado.duro;
  for (const [seccion, ids] of Object.entries(esperado.citar || {})) {
    const d = deck.diapositivas[claves.indexOf(seccion)];
    const citados = (d?.evidencia || []).map(m => m.id);
    if (!ids.some(id => citados.includes(id))) fallas.push(`La sección ${seccion} no cita ${ids.join(' ni ')}; cita ${citados.join(', ') || 'nada'}`);
  }
  const texto = deck.diapositivas.map(d => [d.titulo, d.lectura, d.riesgo, d.paso].join(' ')).join(' ');
  revisarTexto(texto, esperado, fallas);
  if (esperado.maxIntentos && llamadas > esperado.maxIntentos) fallas.push('Intentos: ' + llamadas);
  return { pasos: llamadas, fallas, traza: { intentos: llamadas, diapositivas: deck.diapositivas.map(d => ({
    seccion: d.seccion, titulo: d.titulo, lectura: d.lectura, riesgo: d.riesgo, paso: d.paso, evidencia: d.evidencia.map(m => m.id), diseno: d.diseno })) } };
}

export async function turno(caso, proveedor, cfg) {
  if (caso.perfil) return turnoPresentacion(caso, proveedor, cfg);
  let bloqueo;
  const handler = createHandler(cfg, async (...args) => {
    try { return await proveedor(...args); }
    catch (error) { bloqueo = error; throw error; }
  });
  const panel = panelSimulado({ inicial: caso.libro.diapositivas, chat: async pedido => {
    const req = Object.assign(Readable.from([pedido]), {
      url: '/api/chat', method: 'POST', headers: { host: new URL(ORIGEN).host, origin: ORIGEN }
    });
    let estado, contenido;
    await handler(req, {
      writeHead(codigo) { estado = codigo; },
      end(texto) { contenido = texto; }
    });
    return new Response(contenido, { status: estado });
  }});
  panel.el('pedido').value = caso.pedido;
  await panel.el('generar').onclick();
  if (bloqueo) throw bloqueo;
  const revision = !panel.el('preview').hidden && Boolean(panel.el('title').value);
  const antes = panel.diapositivas.length;
  let pasos = 1;
  const fallas = [];
  if (!revision) fallas.push('Borrador ausente: ' + panel.el('status').textContent);
  if (revision && caso.confirmar) {
    await panel.el('insert').onclick();
    pasos++;
  }
  const duro = caso.esperado.duro;
  const puntos = panel.el('body').value.split('\n').filter(Boolean);
  const texto = [panel.el('title').value, ...puntos].join(' ');
  const cifras = texto.match(/[-+]?\d+(?:[.,]\d+)*/g) || [];
  if (duro.cifra != null && !cifras.some(cifra => Number(cifra.replace(',', '.')) === Number(duro.cifra))) {
    fallas.push('Cifra esperada ' + duro.cifra + ', observadas ' + cifras.join(', '));
  }
  revisarTexto(texto, duro, fallas);
  if (duro.decisionEnTitulo && !new RegExp(duro.decisionEnTitulo, 'iu').test(panel.el('title').value)) {
    fallas.push('Decisión esperada en el título: ' + duro.decisionEnTitulo + '. Título observado: ' + panel.el('title').value);
  }
  if (caso.confirmar && revision) {
    const insertado = panel.diapositivas.at(-1) || [];
    if (insertado[0] !== panel.el('title').value || puntos.some(p => !insertado.slice(1).join('\n').includes(p))) {
      fallas.push('El contenido insertado difiere del borrador revisado');
    }
  }
  if (puntos.length !== duro.puntos) fallas.push('Viñetas observadas: ' + puntos.length);
  const cantidad = panel.diapositivas.length;
  if (cantidad !== duro.diapositivas) fallas.push('Diapositivas finales: ' + cantidad);
  if (antes !== caso.libro.diapositivas.length || (caso.esperado.proceso.revisionAntesDeInsertar && !revision)) fallas.push('Falta revisión previa');
  if (JSON.stringify(panel.diapositivas.slice(0, caso.libro.diapositivas.length)) !== JSON.stringify(caso.libro.diapositivas)) fallas.push('Se modificaron diapositivas anteriores');
  if (pasos > caso.esperado.proceso.maxPasos) fallas.push('Exceso de pasos: ' + pasos);
  await panel.vaciar();
  return { pasos, fallas, traza: { titulo: panel.el('title').value, puntos, diapositivas: panel.diapositivas, revision, confirmar: caso.confirmar, eventos: panel.eventos } };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  // getConfig toma el .env de esta carpeta o, si no hay key, el de glm-excel al lado, como el servidor.
  const cfg = getConfig();
  if (!cfg.apiKey || !cfg.model || !cfg.baseUrl) throw Error('Configuración del proveedor incompleta');
  await banco('glm-ppt', (caso, proveedor) => turno(caso, proveedor, cfg));
}
