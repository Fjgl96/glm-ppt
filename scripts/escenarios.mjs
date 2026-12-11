import { Readable } from 'node:stream';
import { existsSync } from 'node:fs';
import { pathToFileURL } from 'node:url';
import { createHandler, getConfig, ORIGEN } from '../server.mjs';
import { panelSimulado } from '../tests/panel-falso.mjs';
import { banco } from './banco.mjs';

export async function turno(caso, proveedor, cfg) {
  let bloqueo;
  const handler = createHandler(cfg, async (...args) => {
    try { return await proveedor(...args); }
    catch (error) { bloqueo = error; throw error; }
  });
  const panel = panelSimulado({ inicial: caso.libro.diapositivas, draft: async pedido => {
    const req = Object.assign(Readable.from([pedido]), {
      url: '/draft', method: 'POST', headers: { host: new URL(ORIGEN).host, origin: ORIGEN }
    });
    let estado, contenido;
    await handler(req, {
      writeHead(codigo) { estado = codigo; },
      end(texto) { contenido = texto; }
    });
    return new Response(contenido, { status: estado });
  }});
  panel.el('prompt').value = caso.pedido;
  await panel.el('generate').onclick();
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
  if (!cifras.some(cifra => Number(cifra.replace(',', '.')) === Number(duro.cifra))) {
    fallas.push('Cifra esperada ' + duro.cifra + ', observadas ' + cifras.join(', '));
  }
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
  process.loadEnvFile(existsSync('.env') ? '.env' : '../glm-ppt/.env');
  const cfg = getConfig();
  if (!cfg.apiKey || !cfg.model || !cfg.baseUrl) throw Error('Configuración del proveedor incompleta');
  await banco('glm-ppt', (caso, proveedor) => turno(caso, proveedor, cfg));
}
