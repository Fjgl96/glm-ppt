import fs from 'node:fs';
import vm from 'node:vm';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
export function panelSimulado({ respuesta, fallaPowerPoint, draft, presentacion, excel, inicial = [] } = {}) {
  const diapositivas = structuredClone(inicial);
  const nodos = {}, eventos = [], llamadasPP = [];
  const el = id => (nodos[id] ||= { id, value: '', textContent: '', hidden: false, disabled: false, onclick: null });
  const fetchFalso = async (url, init) => {
    if (url === '/api/log') { eventos.push(...JSON.parse(init.body).eventos); return { ok: true, json: async () => ({}) }; }
    if (url === '/api/salud') return { ok: true, json: async () => ({ app: 'glm-ppt', version: '0', modelo: 'glm-prueba', proveedor: 'api.prueba', key: true }) };
    if (String(url).startsWith('/api/excel/')) {
      if (excel) return excel(url, init);
      return { ok: true, status: 200, json: async () => ({ conectado: false }) };
    }
    if (url === '/presentacion' && presentacion) return presentacion(init.body);
    if (url === '/draft' && draft) return draft(init.body);
    if (url === '/draft') return respuesta.ok ? { ok: true, json: async () => respuesta.json } : { ok: false, text: async () => respuesta.texto };
    throw Error('ruta inesperada ' + url);
  };
  const PowerPoint = { run: async fn => {
    if (fallaPowerPoint) { const e = Error(fallaPowerPoint); e.code = 'GeneralException'; throw e; }
    const ctx = { presentation: { slides: { add: () => {
      const slide = []; diapositivas.push(slide);
      return { shapes: {
        addTextBox(texto, pos) { slide.push(texto); llamadasPP.push({ texto, pos }); return { textFrame: { textRange: { font: {} } } }; },
        addGeometricShape(tipo, pos) { llamadasPP.push({ tipo, pos }); return { fill: { setSolidColor() {} }, lineFormat: {} }; },
      } };
    } } }, sync: async () => {} };
    return fn(ctx);
  } };
  let listo;
  const Office = { HostType: { PowerPoint: 'PowerPoint' }, onReady: f => { listo = f; }, context: { requirements: { isSetSupported: () => true }, diagnostics: { platform: 'PC', version: '16.0' } } };
  const timers = [];
  const ctx = { document: { getElementById: el }, Office, PowerPoint, fetch: fetchFalso, navigator: {}, Blob, JSON, Date, Math, String, Error, Promise,
    setTimeout: f => { timers.push(f); return timers.length; }, clearTimeout: () => {}, addEventListener: () => {} };
  vm.runInNewContext(fs.readFileSync(path.join(ROOT, 'panel.js'), 'utf8'), ctx);
  listo({ host: 'PowerPoint' });
  const vaciar = async () => { while (timers.length) timers.shift()(); await new Promise(r => setTimeout(r, 0)); };
  return { diapositivas, el, eventos, llamadasPP, vaciar };
}
