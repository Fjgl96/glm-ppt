import fs from 'node:fs';
import vm from 'node:vm';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
export function panelSimulado({ respuesta, fallaPowerPoint, chat, excel, inicial = [], disenos = ['Title Slide', 'Title and Content', 'Blank'], fallaAlDibujar, formas: figurasVista = [], vista, seleccionada = true, api = () => true, proveedor = () => 'api.prueba' } = {}) {
  const diapositivas = structuredClone(inicial);
  const nodos = {}, eventos = [], llamadasPP = [], pedidos = [], hilo = [];
  const YupanaHilo = { usuario: texto => hilo.push({ rol: 'usuario', texto }), archivar: (titulo, texto) => hilo.push({ rol: 'previa', titulo, texto }), nota: x => { hilo.at(-1).nota = x; }, quitarUltimo: () => hilo.pop(), limpiar: () => { hilo.length = 0; }, bajar() {} };
  const el = id => (nodos[id] ||= { id, value: '', textContent: '', hidden: false, disabled: false, onclick: null, hijos: [], appendChild(n) { this.hijos.push(n); } });
  const fetchFalso = async (url, init) => {
    if (url === '/api/log') { eventos.push(...JSON.parse(init.body).eventos); return { ok: true, json: async () => ({}) }; }
    if (url === '/api/salud') return { ok: true, json: async () => ({ app: 'glm-ppt', version: '0', modelo: 'glm-prueba', proveedor: proveedor(), key: true }) };
    if (String(url).startsWith('/api/excel/')) {
      if (excel) return excel(url, init);
      return { ok: true, status: 200, json: async () => ({ conectado: false }) };
    }
    if (url === '/api/chat') {
      const cuerpo = JSON.parse(init.body);
      pedidos.push(cuerpo);
      if (chat) return chat(init.body);
      return respuesta.ok ? { ok: true, json: async () => respuesta.json } : { ok: false, status: 502, json: async () => ({ error: respuesta.texto }) };
    }
    if (url === '/api/vista') {
      const cuerpo = JSON.parse(init.body);
      miradas.push(cuerpo);
      if (init.signal && init.signal.aborted) throw Object.assign(Error('cancelado'), { name: 'AbortError' });
      const r = vista ? vista(miradas.length, cuerpo, nodos) : { defectos: [], cambios: [] };
      return r.error ? { ok: false, status: 502, json: async () => r } : { ok: true, status: 200, json: async () => r };
    }
    throw Error('ruta inesperada ' + url);
  };
  // Como el PowerPoint real: add() no devuelve nada, las colecciones se leen solo tras load() y sync(), y cada
  // diapositiva nace con los marcadores de su diseño. Cada diapositiva de la prueba es la lista de sus textos.
  const MARCADORES = { 'Title Slide': ['Title 1', 'Subtitle 2'], 'Title and Content': ['Title 1', 'Content Placeholder 2'], 'Título y objetos': ['Título 1', 'Marcador de contenido 2'] };
  const ids = new Map(); let serie = 0;
  const marcadores = new Map();
  // Una forma existente, para la revisión visual: cada propiedad se lee solo tras load() y sync(); lo que se escribe
  // llega a la diapositiva en el sync(). Una forma sin texto (imagen) falla al leer su marco, como en PowerPoint.
  const miradas = [];
  function formaPP(f, pendientes) {
    const objeto = (campos, falla) => {
      const leidos = {}, o = { load(lista) { pendientes.push(() => { if (falla) throw Object.assign(Error('InvalidArgument'), { code: 'InvalidArgument' }); for (const k of lista.split(',')) leidos[k] = f[campos[k]]; }); } };
      for (const [k, real] of Object.entries(campos)) Object.defineProperty(o, k, {
        get() { if (!(k in leidos)) throw Error('PropertyNotLoaded ' + k); return leidos[k]; },
        set(v) { leidos[k] = v; pendientes.push(() => { f[real] = v; }); } });
      return o;
    };
    const sin = f.type === 'Image';
    const o = objeto({ id: 'id', name: 'name', type: 'type', left: 'left', top: 'top', width: 'width', height: 'height' });
    o.textFrame = objeto({ hasText: 'hasText' }, sin); o.fill = objeto({ type: 'fillType', foregroundColor: 'fill' }, sin);
    o.textFrame.textRange = objeto({ text: 'text' }, sin); o.textFrame.textRange.font = objeto({ size: 'size', color: 'color' }, sin);
    o.textFrame.textRange.paragraphFormat = objeto({ horizontalAlignment: 'align' }, sin);
    return o;
  }
  function diapositivaVista(id, pendientes) {
    let items;
    return { id, load() {}, getImageAsBase64() { const r = {}; pendientes.push(() => { r.value = 'iVBORw0KGgoAAA=='; }); return r; },
      shapes: { load(lista) { pendientes.push(() => { items = figurasVista.map(f => formaPP(f, pendientes)); items.forEach(x => x.load(lista.replaceAll('items/', ''))); }); }, get items() { if (!items) throw Error('PropertyNotLoaded'); return items; } } };
  }
  function contextoPP() {
    const pendientes = [];
    const coleccion = (leer, extra = {}) => {
      let items;
      return { load() { pendientes.push(() => { items = leer(); }); }, get items() { if (!items) throw Error('PropertyNotLoaded'); return items; }, ...extra };
    };
    const patron = { id: 'patron', load() {}, layouts: coleccion(() => disenos.map(name => ({ id: 'd-' + name, name }))) };
    const formas = slide => coleccion(() => (marcadores.get(slide) || []).map(m => m.figura), {
      addTextBox(texto, pos) {
        if (fallaAlDibujar) throw Error(fallaAlDibujar);
        slide.push(texto); llamadasPP.push({ texto, pos });
        return { textFrame: { textRange: { font: {} } } };
      },
      addGeometricShape(tipo, pos) { llamadasPP.push({ tipo, pos }); return { fill: { setSolidColor() {} }, lineFormat: {} }; },
    });
    const vistaSlide = slide => {
      if (!ids.has(slide)) ids.set(slide, 's' + ++serie);
      return { id: ids.get(slide), slideMaster: patron, shapes: formas(slide), delete() { diapositivas.splice(diapositivas.indexOf(slide), 1); } };
    };
    return {
      presentation: {
        getSelectedSlides() { const c = coleccion(() => (seleccionada ? [diapositivaVista('elegida', pendientes)] : [])); return c; },
        slides: coleccion(() => diapositivas.map(vistaSlide), {
          getItem: id => diapositivaVista(id, pendientes),
          add(o) {
            const nombre = o ? o.layoutId.slice(2) : disenos[0];
            const slide = []; diapositivas.push(slide);
            marcadores.set(slide, (MARCADORES[nombre] || []).map(name => {
              const m = { figura: { id: name, name, delete() { marcadores.set(slide, marcadores.get(slide).filter(x => x !== m)); },
                textFrame: { textRange: { set text(v) { slide.push(v); llamadasPP.push({ texto: v, marcador: name }); } } } } };
              return m;
            }));
          },
        }),
        slideMasters: coleccion(() => [patron]),
        pageSetup: { load() {}, slideWidth: 960, slideHeight: 540 },
        setSelectedSlides(lista) { llamadasPP.push({ seleccion: lista }); },
      },
      sync: async () => { while (pendientes.length) pendientes.shift()(); },
    };
  }
  const marcadoresDe = i => (marcadores.get(diapositivas[i]) || []).map(m => m.figura.name);
  const PowerPoint = { run: async fn => {
    if (fallaPowerPoint) { const e = Error(fallaPowerPoint); e.code = 'GeneralException'; throw e; }
    return fn(contextoPP());
  } };
  let listo;
  const Office = { HostType: { PowerPoint: 'PowerPoint' }, onReady: f => { listo = f; }, context: { requirements: { isSetSupported: (_set, v) => api(v) }, diagnostics: { platform: 'PC', version: '16.0' } } };
  const timers = [];
  const ctx = { document: { getElementById: el, createElement: () => ({ textContent: '' }) }, Office, PowerPoint, YupanaHilo, AbortController, fetch: fetchFalso, navigator: {}, Blob, JSON, Date, Math, String, Error, Promise,
    setTimeout: f => { timers.push(f); return timers.length; }, clearTimeout: () => {}, addEventListener: () => {} };
  vm.runInNewContext(fs.readFileSync(path.join(ROOT, 'panel.js'), 'utf8'), ctx);
  listo({ host: 'PowerPoint' });
  const vaciar = async () => { while (timers.length) timers.shift()(); await new Promise(r => setTimeout(r, 0)); };
  return { marcadoresDe, miradas, pedidos, hilo, ctx, diapositivas, el, eventos, llamadasPP, vaciar };
}
