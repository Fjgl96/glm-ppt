// Servidor local de Yupana para PowerPoint: sirve el panel por HTTPS (puerto 3011), redacta borradores con
// el proveedor OpenAI-compatible (la key queda en .env) y escribe la bitácora en logs/ (ver AGENTS.md).
import https from 'node:https';
import { readFileSync, existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { crearBitacora } from './bitacora.mjs';
import { leerPaquete, leerPresentacion, leerSolicitudPresentacion, mensajesPresentacion } from './presentacion.mjs';

const ROOT = dirname(fileURLToPath(import.meta.url));
export const VERSION = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8')).version;
export const PUERTO = 3011;
export const ORIGEN = 'https://localhost:' + PUERTO;
const HOSTS = new Set(['localhost:' + PUERTO, '127.0.0.1:' + PUERTO]);
const ARCHIVOS = new Map([['/', ['panel.html', 'text/html']], ['/panel.js', ['panel.js', 'text/javascript']]]);
const SISTEMA = [
  'Redacta una diapositiva en el idioma del pedido. Devuelve solo JSON con title (texto breve) y bullets (1 a 4 textos breves).',
  'Si el pedido fija una cantidad de viñetas entre 1 y 4, usa exactamente esa cantidad. Verifica la longitud de bullets antes de enviar el JSON y une las ideas relacionadas si hace falta.',
  'Conserva las cifras del usuario. Si pide un cálculo, verifica la operación y expresa el resultado con su unidad. Identifica las hipótesis como tales y evita inventar datos.',
].join(' ');

// Configuración: el entorno manda; luego el .env de esta carpeta; y si aquí no hay key, el .env de glm-excel
// en la carpeta de al lado, así los dos complementos usan la misma key sin copiarla. Del .env de Excel solo se
// toman el proveedor y su puerto. La key nunca sale del servidor ni se escribe en la bitácora.
export function leerEnv(archivo) {
  const out = {};
  if (!existsSync(archivo)) return out;
  for (const linea of readFileSync(archivo, 'utf8').replace(/^\uFEFF/, '').split(/\r?\n/)) {
    const m = /^\s*([\w.]+)\s*=\s*(.*?)\s*$/.exec(linea);
    if (m && !linea.trim().startsWith('#')) out[m[1]] = m[2].replace(/^(["'])(.*)\1$/, '$2');
  }
  return out;
}
export const AVANZADO_DE_EXCEL = ['LLM_TEMPERATURE', 'LLM_MAX_TOKENS', 'LLM_REASONING_EFFORT', 'LLM_SEND_EFFORT'];
export function cargarEntorno({ raiz = ROOT, entorno = process.env } = {}) {
  const propio = leerEnv(join(raiz, '.env'));
  const deExcel = leerEnv(join(raiz, '..', 'glm-excel', '.env'));
  const base = {};
  if (deExcel.PORT) base.EXCEL_PORT = deExcel.PORT;
  let fuente = propio.LLM_API_KEY || entorno.LLM_API_KEY ? 'propio' : '';
  if (!fuente && deExcel.LLM_API_KEY) {
    // Mismos valores por defecto que Yupana para Excel cuando su .env no fija la URL o el modelo.
    const url = deExcel.LLM_BASE_URL || 'https://api.z.ai/api/paas/v4';
    let zai = false; try { zai = /(^|\.)z\.ai$|bigmodel\.cn$/.test(new URL(url).host); } catch { /* URL inválida */ }
    Object.assign(base, { LLM_BASE_URL: url, LLM_API_KEY: deExcel.LLM_API_KEY, LLM_MODEL: deExcel.LLM_MODEL || (zai ? 'glm-5.4' : '') });
    // La sección «Avanzado» del panel de Excel (temperatura, máximo de tokens y esfuerzo) también vale aquí.
    for (const k of AVANZADO_DE_EXCEL) if (deExcel[k] !== undefined && deExcel[k] !== '') base[k] = deExcel[k];
    fuente = 'glm-excel';
  }
  const env = { ...base, ...propio, ...entorno };
  Object.defineProperty(env, 'fuenteKey', { value: fuente, enumerable: false });
  return env;
}

// Límite de salida para el modo presentación: holgado para cinco secciones y aceptado por los proveedores comunes.
// Se puede cambiar con LLM_MAX_SALIDA. Si la respuesta se corta, el reintento pide el doble.
export const SALIDA_PRESENTACION = 8192;

const ESFUERZOS = new Set(['none', 'minimal', 'low', 'medium', 'high', 'xhigh', 'max']);
export function getConfig(env = cargarEntorno()) {
  let host = ''; try { host = new URL(env.LLM_BASE_URL).host; } catch { /* URL inválida */ }
  const temperatura = String(env.LLM_TEMPERATURE ?? '').trim() === '' ? NaN : Number(env.LLM_TEMPERATURE);
  const maxTokens = Math.trunc(Number(env.LLM_MAX_TOKENS)) || 0;
  const nivel = String(env.LLM_REASONING_EFFORT || '').trim();
  return {
    // Opcionales del pedido. PowerPoint hace una sola llamada por borrador, así que solo envía un esfuerzo
    // cuando es un nivel fijo («Velocidad» es del panel de Excel). En OpenRouter va como reasoning.effort.
    temperatura: Number.isFinite(temperatura) && temperatura >= 0 && temperatura <= 2 ? temperatura : undefined,
    esfuerzo: ESFUERZOS.has(nivel) && String(env.LLM_SEND_EFFORT).toLowerCase() !== 'false' ? nivel : '',
    campoEsfuerzo: /(^|\.)openrouter\.ai$/.test(host) ? 'reasoning' : 'reasoning_effort',
    baseUrl: String(env.LLM_BASE_URL || '').replace(/\/+$/, ''), model: env.LLM_MODEL || '', apiKey: env.LLM_API_KEY || '',
    logsDir: env.LOGS_DIR ? resolve(env.LOGS_DIR) : process.env.NODE_TEST_CONTEXT ? '' : join(ROOT, 'logs'),
    logNivel: env.LOG_NIVEL || 'info',
    excelPuerto: Number(env.EXCEL_PORT) || 3000,
    fuenteKey: env.fuenteKey || '',
    // LLM_MAX_TOKENS (el «Máximo de tokens» de Excel) es un techo: el modo presentación empieza en 8192 y al
    // duplicarse por un corte no lo pasa. LLM_MAX_SALIDA sigue fijando el punto de partida propio de PowerPoint.
    salidaPresentacion: Math.min(Math.max(Math.trunc(Number(env.LLM_MAX_SALIDA)) || Math.min(SALIDA_PRESENTACION, maxTokens >= 1024 ? maxTokens : SALIDA_PRESENTACION), 1024), 65536),
    techoSalida: maxTokens >= 1024 ? Math.min(Math.max(maxTokens, Math.trunc(Number(env.LLM_MAX_SALIDA)) || 0), 65536) : 65536,
  };
}
const proveedor = cfg => { try { return new URL(cfg.baseUrl).host; } catch { return ''; } };

// Relevo con Yupana para Excel (https://localhost:3000/api/paneles). Este servidor se registra en nombre del panel
// como «powerpoint» y solo acepta el pedido recibir_paquete. La conexión es de servidor a servidor: el panel
// nunca habla con el puerto 3000 y la regla de origen de Excel no se relaja.
export const LIBRO_PPT = 'Presentación de PowerPoint';
const RECIBIDO = 'El paquete quedó en Yupana para PowerPoint para revisión. No se insertó nada: la persona elige las cifras y genera el borrador.';
let certsExcel;
export function pedirExcel(ruta, { method = 'GET', body, signal, puerto = 3000 } = {}) {
  if (certsExcel === undefined) {
    const dir = join(homedir(), '.office-addin-dev-certs');
    certsExcel = ['ca.crt', 'localhost.crt'].map(f => join(dir, f)).filter(f => existsSync(f)).map(f => readFileSync(f));
  }
  const datos = body === undefined ? undefined : JSON.stringify(body);
  return new Promise((resolve, reject) => {
    const req = https.request({
      host: 'localhost', port: puerto, path: ruta, method, signal, timeout: 40000, ca: certsExcel.length ? certsExcel : undefined,
      headers: datos ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(datos) } : {},
    }, res => {
      let texto = '';
      res.setEncoding('utf8');
      res.on('data', c => { texto += c; if (texto.length > 1000000) req.destroy(Error('Respuesta de Excel demasiado grande')); });
      res.on('end', () => { let j = null; try { j = JSON.parse(texto || 'null'); } catch { /* sin JSON */ } resolve({ status: res.statusCode, datos: j }); });
    });
    req.on('timeout', () => req.destroy(Error('Excel no respondió a tiempo')));
    req.on('error', reject);
    if (datos) req.write(datos);
    req.end();
  });
}
const idRelevo = s => { const id = String(s || '').replace(/[^\w-]/g, '').slice(0, 40); return id ? 'ppt-' + id : ''; };

// Mismo origen: el host es este servidor y, si el navegador declara de dónde viene el pedido, es el panel.
export function mismoOrigen(h = {}) {
  if (!HOSTS.has(String(h.host || '').toLowerCase())) return false;
  if (h.origin !== undefined && h.origin !== ORIGEN) return false;
  const sitio = h['sec-fetch-site'];
  return !sitio || sitio === 'same-origin' || sitio === 'none';
}

// Extrae el JSON del borrador (acepta ```json … ```) y valida su forma.
export function leerBorrador(content) {
  const draft = JSON.parse(String(content || '').trim().replace(/^\x60\x60\x60(?:json)?\s*|\s*\x60\x60\x60$/gi, ''));
  if (typeof draft.title !== 'string' || !draft.title.trim() || !Array.isArray(draft.bullets) || draft.bullets.length < 1 || draft.bullets.length > 4 ||
    !draft.bullets.every(x => typeof x === 'string' && x.trim())) throw Error('Formato de borrador inválido');
  return { title: draft.title, bullets: draft.bullets };
}

function cantidadSolicitada(pedido) {
  const cantidades = { un: 1, una: 1, dos: 2, tres: 3, cuatro: 4 };
  const instruccion = /\b(?:exactamente|usa|utiliza|(?:sustenta|resume|presenta|explica)[^.!?\r\n]{0,90}?\ben)\s+(un|una|dos|tres|cuatro|[1-4])\s+(?:viñetas?|puntos?)\b/gi;
  const coincidencias = Array.from(pedido.matchAll(instruccion));
  const distintas = new Set(coincidencias.map(m => cantidades[m[1].toLowerCase()] ?? Number(m[1])));
  return distintas.size === 1 ? distintas.values().next().value : undefined;
}

async function leerCuerpo(req, max) {
  let input = '';
  req.setEncoding('utf8');
  for await (const chunk of req) { input += chunk; if (input.length > max) return null; }
  return input;
}

// Reintento ante límites y caídas del proveedor: 429 y 5xx, o un fallo de red, se reintentan hasta 2 veces más,
// esperando lo que pida Retry-After (máximo 20 s) o 1 s y luego 3 s. Un 4xx distinto de 429 no se reintenta: no se
// arregla solo. Detener (signal) corta la espera. Irá a core/ en la etapa 2; hoy es igual en los tres servidores.
export const REINTENTABLES = new Set([429, 500, 502, 503, 504]);
export async function pedirConReintento(pedir, { esperar = (ms) => new Promise((r) => setTimeout(r, ms)), intentos = 3, alReintentar, signal } = {}) {
  for (let i = 1; ; i++) {
    let r;
    try { r = await pedir(); }
    catch (error) {
      if (i >= intentos || signal?.aborted || error?.name === 'AbortError' || error?.name === 'TimeoutError') throw error;
      if (alReintentar) alReintentar({ intento: i, motivo: 'red' });
      await esperar(i === 1 ? 1000 : 3000);
      continue;
    }
    if (!REINTENTABLES.has(r.status) || i >= intentos || signal?.aborted) return r;
    const pide = Number(r.headers?.get?.('retry-after'));
    try { await r.body?.cancel?.(); } catch { /* sin cuerpo */ }
    if (alReintentar) alReintentar({ intento: i, motivo: 'http ' + r.status });
    await esperar(Number.isFinite(pide) && pide > 0 ? Math.min(pide, 20) * 1000 : i === 1 ? 1000 : 3000);
    if (signal?.aborted) { const e = new Error('Detenido por el usuario'); e.name = 'AbortError'; throw e; }
  }
}

export function createHandler(cfg, fetchImpl = globalThis.fetch) {
  const bit = cfg.bitacora || crearBitacora({ dir: cfg.logsDir, app: 'glm-ppt', version: VERSION, nivel: cfg.logNivel });
  const json = (res, status, obj) => { res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' }); res.end(JSON.stringify(obj)); };
  const listo = () => cfg.baseUrl && cfg.model && cfg.apiKey;
  // Si el servidor lee la configuración de los .env, la vuelve a leer en cada borrador: así un cambio
  // hecho en el panel «Modelo» de Excel vale aquí sin reiniciar.
  const refrescar = () => { if (typeof cfg.recargar === 'function') { try { Object.assign(cfg, cfg.recargar()); } catch { /* sigue la anterior */ } } };
  // Opcionales de la sección «Avanzado»; el proveedor que rechace uno con 400 recibe el pedido sin ellos.
  const opcionales = () => {
    const o = {};
    if (cfg.temperatura !== undefined) o.temperature = cfg.temperatura;
    if (cfg.esfuerzo) { if (cfg.campoEsfuerzo === 'reasoning') o.reasoning = { effort: cfg.esfuerzo }; else o.reasoning_effort = cfg.esfuerzo; }
    return o;
  };
  // extra agrega campos estándar del pedido (por ejemplo max_tokens) sin tocar el resto.
  const pedirUna = (cuerpo) => pedirConReintento(() => fetchImpl(cfg.baseUrl + '/chat/completions', {
    method: 'POST', signal: AbortSignal.timeout(120000),
    headers: { Authorization: 'Bearer ' + cfg.apiKey, 'Content-Type': 'application/json' },
    body: JSON.stringify(cuerpo),
  }), { esperar: cfg.esperar, alReintentar: x => bit.escribir({ tipo: 'reintento_proveedor', nivel: 'aviso', modelo: cfg.model, intento: x.intento, motivo: x.motivo }) });
  async function pedirModelo(mensajes, extra = {}) {
    const op = opcionales();
    const respuesta = await pedirUna({ model: cfg.model, messages: mensajes, ...op, ...extra });
    if (respuesta.status !== 400 || !Object.keys(op).length) return respuesta;
    bit.escribir({ tipo: 'reintento_proveedor', nivel: 'aviso', modelo: cfg.model, intento: 1, motivo: 'parametro_opcional', parametros: Object.keys(op) });
    return pedirUna({ model: cfg.model, messages: mensajes, ...extra });
  }

  async function presentacion(req, res) {
    const texto = await leerCuerpo(req, 65536);
    if (texto === null) return json(res, 413, { error: 'El paquete supera el tamaño permitido.' });
    let solicitud;
    try { solicitud = leerSolicitudPresentacion(texto); }
    catch (error) { return json(res, 400, { error: error.message }); }
    refrescar();
    if (!listo()) return json(res, 500, { error: 'Completa la configuración del proveedor y reinicia el servidor.' });
    let cortadas = 0;
    let limite = cfg.salidaPresentacion || SALIDA_PRESENTACION;
    let regla = '';
    const reglas = [];
    for (let intento = 1; intento <= 2; intento++) {
      const t0 = Date.now();
      let status = 0, usage, validar = false, fin;
      // La regla que rompió el primer intento orienta el segundo.
      const previa = regla;
      regla = '';
      try {
        // Las cinco secciones en JSON no caben en el límite de salida por omisión de algunos proveedores,
        // sobre todo con modelos que razonan antes de responder: se pide espacio explícito.
        const response = await pedirModelo(mensajesPresentacion(solicitud, intento === 2 && (previa || true)), { max_tokens: limite });
        status = response.status;
        if (!response.ok) throw Error(`El proveedor respondió con HTTP ${status}.`);
        validar = true;
        const j = await response.json();
        usage = j.usage;
        fin = j.choices?.[0]?.finish_reason;
        if (fin === 'length') { cortadas++; limite = Math.min(limite * 2, cfg.techoSalida || 65536); regla = 'cortada'; throw Error('Respuesta cortada por el límite de salida'); }
        const draft = leerPresentacion(j.choices?.[0]?.message?.content, solicitud);
        bit.escribir({ tipo: 'llamada_modelo', modelo: cfg.model, ms: Date.now() - t0, status, ok: true, intento,
          tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens,
          modo: 'presentacion', perfil: solicitud.perfil, diapositivas: draft.diapositivas.length, fin, max_tokens: limite });
        return json(res, 200, draft);
      } catch (error) {
        if (validar && !regla) regla = error.regla || 'otra';
        if (regla) reglas.push(regla);
        const reintenta = validar && intento === 1;
        // El reintento es la última oportunidad: siempre recibe el doble de espacio, también cuando el
        // primer intento falló por otra regla (si fue por corte, el límite ya se duplicó arriba).
        if (reintenta && regla !== 'cortada') limite = Math.min(limite * 2, cfg.techoSalida || 65536);
        // Las etiquetas, las cifras y el contenido del paquete no se escriben en la bitácora.
        const motivo = validar ? 'Borrador de presentación fuera del contrato' : 'Error de comunicación con el proveedor';
        bit.escribir({ tipo: 'llamada_modelo', nivel: reintenta ? 'aviso' : 'error', modelo: cfg.model, ms: Date.now() - t0,
          status, ok: false, intento, error: motivo, tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens,
          modo: 'presentacion', perfil: solicitud.perfil, fin, regla: regla || undefined });
        if (reintenta) continue;
        const detalle = cortadas === 2 ? 'La respuesta del modelo se cortó por largo dos veces. Prueba un objetivo más acotado o un modelo con más salida.'
          : validar ? 'El modelo no devolvió todas las secciones con fuentes válidas. Revisa el objetivo y vuelve a generar.'
          : status ? `El proveedor respondió con HTTP ${status}.` : 'No se pudo conectar con el proveedor.';
        return json(res, 502, regla ? { error: detalle, regla, reglas } : { error: detalle });
      }
    }
  }

  const excel = cfg.excel || ((ruta, o = {}) => pedirExcel(ruta, { ...o, puerto: cfg.excelPuerto || 3000 }));
  // Revisa el pedido que llegó del relevo: solo pasa un paquete válido; lo demás se responde aquí mismo.
  async function pedidoDeExcel(id, p) {
    const responder = resultado => excel('/api/paneles/' + id + '/respuesta', { method: 'POST', body: { pedido: p.id, resultado } }).catch(() => {});
    if (p.herramienta !== 'recibir_paquete') {
      bit.escribir({ tipo: 'paquete_excel', nivel: 'aviso', ok: false, herramienta: String(p.herramienta || '').slice(0, 40), error: 'Pedido no admitido' });
      await responder({ error: 'Yupana para PowerPoint solo recibe paquetes de cifras de Excel.' });
      return null;
    }
    try {
      const paquete = leerPaquete(p.argumentos?.paquete);
      bit.escribir({ tipo: 'paquete_excel', ok: true, metricas: paquete.metricas.length, pendientes: paquete.pendientes.length });
      return { id: String(p.id), paquete };
    } catch (error) {
      // El contenido del paquete no se escribe en la bitácora.
      bit.escribir({ tipo: 'paquete_excel', nivel: 'aviso', ok: false, error: 'Paquete fuera del contrato' });
      await responder({ error: 'Yupana para PowerPoint no aceptó el paquete: ' + error.message });
      return null;
    }
  }

  async function relevo(req, res, ruta, url) {
    if (req.method === 'POST' && ruta === '/api/excel/registrar') {
      let cuerpo; try { cuerpo = JSON.parse((await leerCuerpo(req, 2000)) || '{}'); } catch { return json(res, 400, { error: 'JSON inválido' }); }
      const id = idRelevo(cuerpo?.id);
      if (!id) return json(res, 400, { error: 'Falta el id del panel.' });
      try {
        const r = await excel('/api/paneles', { method: 'POST', body: { id, app: 'powerpoint', libro: LIBRO_PPT } });
        return json(res, 200, { conectado: r.status === 200 });
      } catch { return json(res, 200, { conectado: false }); }
    }
    if (req.method === 'GET' && ruta === '/api/excel/pedidos') {
      const id = idRelevo(url.searchParams.get('id'));
      if (!id) return json(res, 400, { error: 'Falta el id del panel.' });
      const corte = new AbortController();
      res.on?.('close', () => corte.abort());
      let r;
      try { r = await excel('/api/paneles/' + id + '/pedidos', { signal: corte.signal }); }
      catch { if (res.destroyed || res.writableEnded) return; return json(res, 502, { error: 'Yupana para Excel no responde.' }); }
      if (res.destroyed || res.writableEnded) return;
      if (r.status === 404) return json(res, 404, { desconocido: true });
      if (r.status !== 200) return json(res, 502, { error: 'Yupana para Excel respondió con HTTP ' + r.status + '.' });
      const p = r.datos?.pedido;
      return json(res, 200, { pedido: p ? await pedidoDeExcel(id, p) : null });
    }
    if (req.method === 'POST' && ruta === '/api/excel/respuesta') {
      let cuerpo; try { cuerpo = JSON.parse((await leerCuerpo(req, 2000)) || '{}'); } catch { return json(res, 400, { error: 'JSON inválido' }); }
      const id = idRelevo(cuerpo?.id);
      if (!id || typeof cuerpo.pedido !== 'string') return json(res, 400, { error: 'Falta el pedido.' });
      // El texto de la respuesta lo arma el servidor: el panel solo dice si cargó el paquete.
      const resultado = cuerpo.cargado === true ? { ok: true, estado: RECIBIDO } : { error: 'El panel de PowerPoint no pudo cargar el paquete.' };
      try {
        const r = await excel('/api/paneles/' + id + '/respuesta', { method: 'POST', body: { pedido: cuerpo.pedido.slice(0, 80), resultado } });
        return json(res, 200, { ok: r.status === 200 });
      } catch { return json(res, 200, { ok: false }); }
    }
    res.writeHead(404); return res.end();
  }

  async function handler(req, res) {
    let ruta = '/';
    try {
      // Office abre el panel con parámetros (?_host_Info=PowerPoint$Win32…): se compara solo la ruta.
      const url = new URL(req.url, ORIGEN);
      ruta = url.pathname;
      if (req.method === 'GET' && ARCHIVOS.has(ruta)) {
        const [file, type] = ARCHIVOS.get(ruta);
        res.setHeader('Content-Type', type + '; charset=utf-8');
        res.setHeader('Cache-Control', 'no-store');
        return res.end(readFileSync(join(ROOT, file)));
      }
      if (!mismoOrigen(req.headers)) {
        bit.escribir({ tipo: 'bloqueado', nivel: 'aviso', de_prueba: !!req.headers['x-glm-prueba'] || undefined, ruta, origen_pedido: String(req.headers.origin || req.headers.host || '?').slice(0, 80) });
        res.writeHead(403); return res.end();
      }
      if (req.method === 'GET' && ruta === '/api/salud') {
        return json(res, 200, { app: 'glm-ppt', version: VERSION, modelo: cfg.model, proveedor: proveedor(cfg), key: !!cfg.apiKey, sesion: bit.sesion });
      }
      if (req.method === 'GET' && ruta === '/api/logs') {
        return json(res, 200, { app: 'glm-ppt', version: VERSION, sesion: bit.sesion, nivel: bit.nivel, carpeta: bit.dir || null, eventos: bit.consultar(Object.fromEntries(url.searchParams)) });
      }
      if (req.method === 'POST' && ruta === '/api/log') {
        const t = await leerCuerpo(req, 500000);
        let cuerpo; try { cuerpo = JSON.parse(t || '{}'); } catch { return json(res, 400, { error: 'JSON inválido' }); }
        return json(res, 200, { ok: true, registrados: bit.desdePanel(cuerpo) });
      }
      // Relevo con Excel: GET con la regla de mismo origen; un POST además declara el origen del panel.
      if (ruta.startsWith('/api/excel/') && (req.method === 'GET' || req.headers.origin === ORIGEN)) return await relevo(req, res, ruta, url);
      // El borrador solo lo pide el panel (el navegador siempre declara el origen en un POST).
      if (req.method !== 'POST' || !['/draft', '/presentacion'].includes(ruta) || req.headers.origin !== ORIGEN) {
        bit.escribir({ tipo: 'bloqueado', nivel: 'aviso', de_prueba: !!req.headers['x-glm-prueba'] || undefined, ruta, metodo: req.method });
        res.writeHead(403); return res.end();
      }
      if (ruta === '/presentacion') return await presentacion(req, res);
      const input = await leerCuerpo(req, 16000);
      if (input === null) { res.writeHead(413); return res.end(); }
      if (!input.trim()) { res.writeHead(400); return res.end(); }
      refrescar();
      if (!listo()) { res.writeHead(500); return res.end('Completa LLM_BASE_URL, LLM_MODEL y LLM_API_KEY en el archivo .env y reinicia «npm start».'); }
      const cantidad = cantidadSolicitada(input);
      const exacta = cantidad ? ` El arreglo bullets debe contener exactamente ${cantidad} elementos.` : '';
      for (let intento = 1; intento <= 2; intento++) {
        const t0 = Date.now();
        let status = 0, usage, revisarBorrador = false;
        try {
          const sistema = SISTEMA + exacta + (intento === 2 ? ' La respuesta anterior no cumplió el formato. Genera de nuevo solo el objeto JSON con title y bullets.' : '');
          const response = await pedirModelo([{ role: 'system', content: sistema }, { role: 'user', content: input }]);
          status = response.status;
          if (!response.ok) throw Error('El proveedor respondió con HTTP ' + response.status);
          revisarBorrador = true;
          const j = await response.json();
          usage = j.usage;
          const draft = leerBorrador(j.choices?.[0]?.message?.content);
          if (cantidad && draft.bullets.length !== cantidad) throw Error(`El borrador trajo ${draft.bullets.length} viñetas y se pidieron ${cantidad}.`);
          bit.escribir({ tipo: 'llamada_modelo', modelo: cfg.model, ms: Date.now() - t0, status, ok: true, intento, tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens,
            caracteres_pedido: input.length, puntos: draft.bullets.length, pedido: bit.debug ? input.slice(0, 500) : undefined });
          return json(res, 200, draft);
        } catch (error) {
          const reintenta = revisarBorrador && intento === 1;
          bit.escribir({ tipo: 'llamada_modelo', nivel: reintenta ? 'aviso' : 'error', modelo: cfg.model, ms: Date.now() - t0, status, ok: false, intento, error: String(error.message).slice(0, 300),
            tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens, pedido: bit.debug ? input.slice(0, 500) : undefined });
          if (reintenta) continue;
          res.writeHead(502);
          return res.end(error.message.startsWith('El proveedor') ? error.message : revisarBorrador
            ? 'No se pudo obtener el borrador: el modelo no respondió con el formato esperado. Prueba de nuevo o con otro modelo.'
            : 'No se pudo obtener el borrador: no llegué al proveedor. Revisa tu conexión y LLM_BASE_URL en el archivo .env.');
        }
      }
    } catch (error) {
      bit.escribir({ tipo: 'error_servidor', nivel: 'error', ruta, error: String(error.stack || error.message).slice(0, 800) });
      if (!res.headersSent) res.writeHead(500);
      res.end();
    }
  }
  handler.bitacora = bit;
  return handler;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const cfg = getConfig();
  cfg.recargar = () => getConfig(cargarEntorno());
  if (!cfg.baseUrl || !cfg.model || !cfg.apiKey) {
    console.error('Falta la configuración del proveedor. Si ya usas Yupana para Excel en la carpeta de al lado (../glm-excel), su .env basta.\n' +
      'Si no, copia .env.example como .env y completa LLM_BASE_URL, LLM_MODEL y LLM_API_KEY.');
    process.exit(1);
  }
  const dirCerts = join(homedir(), '.office-addin-dev-certs');
  if (!existsSync(join(dirCerts, 'localhost.key'))) { console.error('Faltan los certificados HTTPS de desarrollo. Ejecuta «npm run certs».'); process.exit(1); }
  const handler = createHandler(cfg);
  https.createServer({ key: readFileSync(join(dirCerts, 'localhost.key')), cert: readFileSync(join(dirCerts, 'localhost.crt')) }, handler)
    .on('error', error => {
      if (error.code !== 'EADDRINUSE') throw error;
      console.error('El puerto 3011 ya está en uso: probablemente Yupana para PowerPoint ya está corriendo en otra ventana.\n' +
        'Ciérrala (Ctrl+C) o, en PowerShell: Get-NetTCPConnection -LocalPort 3011 -State Listen | ForEach-Object { Stop-Process -Id $_.OwningProcess -Force }');
      process.exit(1);
    })
    .listen(PUERTO, 'localhost', () => {
      console.log(`Yupana para PowerPoint v${VERSION} listo en ${ORIGEN}`);
      console.log(`Proveedor: ${proveedor(cfg)} · modelo: ${cfg.model}`);
      if (cfg.fuenteKey === 'glm-excel') console.log('Configuración: la misma de Yupana para Excel (../glm-excel/.env).');
      pedirExcel('/api/paneles', { puerto: cfg.excelPuerto })
        .then(r => console.log(r.status === 200 ? 'Yupana para Excel: conectado. Los paquetes que envíes desde Excel llegan al panel.'
          : `Yupana para Excel respondió con HTTP ${r.status}. Actualízalo a la v0.11 o posterior para enviar paquetes.`))
        .catch(e => console.log(e.code === 'ECONNREFUSED' ? 'Yupana para Excel no está abierto. Cuando lo abras, el panel se conecta solo.'
          : `No pude conectar con Yupana para Excel (${e.code || e.message}). Si es por el certificado, ejecuta «npm run certs».`));
      if (handler.bitacora.dir) console.log(`Logs: ${handler.bitacora.dir} (nivel ${handler.bitacora.nivel}; resumen con «npm run logs»)`);
      handler.bitacora.escribir({ tipo: 'inicio', puerto: PUERTO, proveedor: proveedor(cfg), modelo: cfg.model, key: true, fuente_key: cfg.fuenteKey || undefined, node: process.version, plataforma: process.platform });
    });
}
