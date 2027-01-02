// Servidor local de Yupana para PowerPoint: sirve el panel por HTTPS (puerto 3011), redacta borradores con
// el proveedor OpenAI-compatible (la key queda en .env) y escribe la bitácora en logs/ (ver AGENTS.md).
import https from 'node:https';
import { readFileSync, existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { crearBitacora } from './bitacora.mjs';
import { leerEnv, cargarEntorno as cargarEntornoCore, CLAVES_AVANZADO } from './core/env-node.mjs';
import { REINTENTABLES, pedirConReintento } from './core/reintento.mjs';
import { errorDiagnostico } from './core/errores.mjs';
import { validarProveedor, normalizarFin, recibeEsfuerzo } from './core/proveedor.mjs';
import { leerPaquete, leerPresentacion, leerSolicitudPresentacion, mensajesPresentacion } from './presentacion.mjs';
import { leerTurno, mensajesTurno, leerRespuestaTurno, pedidoPresentacion } from './conversacion.mjs';
import { atenderConfig } from './core/config-node.mjs';
import { modelosVision, sinRazonar } from './core/vista.mjs';
import { leerVista, mensajesVista, leerRespuestaVista } from './vista.mjs';

const ROOT = dirname(fileURLToPath(import.meta.url));
export const VERSION = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8')).version;
export const PUERTO = 3011;
export const ORIGEN = 'https://localhost:' + PUERTO;
const HOSTS = new Set(['localhost:' + PUERTO, '127.0.0.1:' + PUERTO]);
const ARCHIVOS = new Map([['/', ['panel.html', 'text/html']], ['/panel.js', ['panel.js', 'text/javascript']],
  ['/panel.css', ['core/panel.css', 'text/css']], ['/panel-config.js', ['core/panel-config.js', 'text/javascript']], ['/panel-chat.js', ['core/panel-chat.js', 'text/javascript']],
  ...[16, 32, 64, 80].map(n => [`/icono-${n}.png`, [`img/icono-${n}.png`, 'image/png']])]);
const SISTEMA = [
  'Redacta una diapositiva en el idioma del pedido. Devuelve solo JSON con title (texto breve) y bullets (1 a 4 textos breves).',
  'Si el pedido fija una cantidad de viñetas entre 1 y 4, usa exactamente esa cantidad. Verifica la longitud de bullets antes de enviar el JSON y une las ideas relacionadas si hace falta.',
  'Conserva las cifras del usuario. Si pide un cálculo, verifica la operación y expresa el resultado con su unidad. Identifica las hipótesis como tales y evita inventar datos.',
].join(' ');

// Configuración: el entorno manda; luego el .env de esta carpeta; y si aquí no hay key, el .env de glm-excel
// en la carpeta de al lado, así los dos complementos usan la misma key sin copiarla. Del .env de Excel solo se
// toman el proveedor y su puerto. La key nunca sale del servidor ni se escribe en la bitácora.
// La lectura del .env viene de yupana-core (core/env-node.mjs), igual para las cuatro apps.
export { leerEnv };
export const AVANZADO_DE_EXCEL = CLAVES_AVANZADO;
export function cargarEntorno({ raiz = ROOT, entorno = process.env } = {}) {
  return cargarEntornoCore({ raiz, entorno, avanzado: true, puertoExcel: true });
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
    esfuerzo: ESFUERZOS.has(nivel) && String(env.LLM_SEND_EFFORT).toLowerCase() !== 'false' ? nivel
      // Sin indicación, GLM razona al máximo y DeepSeek en alto; para preparar diapositivas basta con poco.
      : !nivel && String(env.LLM_SEND_EFFORT).toLowerCase() !== 'false' && recibeEsfuerzo(env.LLM_BASE_URL) ? 'low' : '',
    campoEsfuerzo: /(^|\.)openrouter\.ai$/.test(host) ? 'reasoning' : 'reasoning_effort',
    baseUrl: String(env.LLM_BASE_URL || '').replace(/\/+$/, ''), model: env.LLM_MODEL || '', apiKey: env.LLM_API_KEY || '',
    visionModels: modelosVision(env.LLM_BASE_URL, env.LLM_MODEL, env.LLM_VISION_MODEL),
    logsDir: env.LOGS_DIR ? resolve(ROOT, env.LOGS_DIR) : process.env.NODE_TEST_CONTEXT ? '' : join(ROOT, 'logs'),
    logNivel: env.LOG_NIVEL || 'info',
    excelPuerto: Number(env.EXCEL_PORT) || 3000,
    fuenteKey: env.fuenteKey || '', keyProtegida: !!env.keyProtegida,
    archivoCompartido: env.archivoCompartido || '',
    sinKeyPorProveedor: !!env.sinKeyPorProveedor,
    urlInvalida: !!env.urlInvalida,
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
// arregla solo. Detener (signal) corta la espera. Viene de yupana-core (core/reintento.mjs).
export { REINTENTABLES, pedirConReintento };

export function createHandler(cfg, fetchImpl = globalThis.fetch) {
  const bit = cfg.bitacora || crearBitacora({ dir: cfg.logsDir, app: 'glm-ppt', version: VERSION, nivel: cfg.logNivel });
  const json = (res, status, obj) => { res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' }); res.end(JSON.stringify(obj)); };
  const listo = () => cfg.baseUrl && cfg.model && cfg.apiKey;
  // Si el servidor lee la configuración de los .env, la vuelve a leer en cada borrador: así un cambio
  // hecho en el panel «Modelo» de Excel vale aquí sin reiniciar.
  // Antes de cada borrador relee el .env (así un cambio en «Modelo» de Excel llega sin reiniciar). La configuración
  // nueva reemplaza a la activa solo si está completa: si el .env no se puede leer, o quedó a medias (por ejemplo,
  // otra URL sin key propia), sigue la anterior y queda un aviso en la bitácora y la consola, una vez por motivo.
  let ultimoAviso = '';
  const avisarRecarga = (motivo) => {
    if (motivo === ultimoAviso) return;
    ultimoAviso = motivo;
    console.log('Aviso: ' + motivo + ' Sigo con la configuración anterior.');
    bit.escribir({ tipo: 'config_recarga', nivel: 'aviso', motivo });
  };
  const refrescar = () => {
    if (typeof cfg.recargar !== 'function') return;
    let nuevo;
    try { nuevo = cfg.recargar(); }
    catch (error) { return avisarRecarga(errorDiagnostico(error, { secretos: secretos(), stack: false, largo: 200 }) + '.'); }
    if (nuevo.urlInvalida) return avisarRecarga('La URL del proveedor en el .env no es válida.');
    if (nuevo.sinKeyPorProveedor) return avisarRecarga('El .env de PowerPoint apunta a otro proveedor que el de Excel y no tiene key propia.');
    if (!nuevo.baseUrl || !nuevo.model || !nuevo.apiKey) return avisarRecarga('La configuración del .env quedó incompleta.');
    try { validarProveedor({ baseUrl: nuevo.baseUrl, model: nuevo.model, apiKey: nuevo.apiKey }); }
    catch (error) { return avisarRecarga('La configuración del .env no es válida: ' + error.message); }
    ultimoAviso = '';
    Object.assign(cfg, nuevo);
  };
  // Cada pedido se queda con la configuración que había al empezar (proveedor, modelo, key y «Avanzado»), también en
  // sus reintentos: si el .env cambia mientras tanto, o llega otro pedido que lo relee, solo lo usan los pedidos nuevos.
  // Las keys usadas se recuerdan (solo en memoria) para limpiarlas de cualquier error aunque ya no sean la actual.
  const keysUsadas = new Set();
  const congelar = () => { if (cfg.apiKey) keysUsadas.add(cfg.apiKey); return Object.freeze({ ...cfg }); };
  const secretos = () => [...keysUsadas, cfg.apiKey];
  // Opcionales de la sección «Avanzado»; el proveedor que rechace uno con 400 recibe el pedido sin ellos.
  // Tras una respuesta cortada se pide con esfuerzo bajo: lo que llenó el espacio fue el razonamiento, no el texto.
  const PIENSA_MUCHO = new Set(['medium', 'high', 'xhigh', 'max']);
  const trasCorte = (c, cortada) => cortada && PIENSA_MUCHO.has(c.esfuerzo) ? { ...c, esfuerzo: 'low' } : c;
  // La presentación es redacción con formato fijo. Medido con glm-5.4 (2027-01-02): con 'high' agota la salida
  // razonando (3 de 3, unos 90 s); con 'low' sale en 8 a 10 s. Por eso aquí el esfuerzo fijo no pasa de 'low'.
  const opcionales = (c) => {
    const o = {};
    if (c.temperatura !== undefined) o.temperature = c.temperatura;
    if (c.esfuerzo) { if (c.campoEsfuerzo === 'reasoning') o.reasoning = { effort: c.esfuerzo }; else o.reasoning_effort = c.esfuerzo; }
    return o;
  };
  // extra agrega campos estándar del pedido (por ejemplo max_tokens) sin tocar el resto.
  const pedirUna = (c, cuerpo) => pedirConReintento(() => fetchImpl(c.baseUrl + '/chat/completions', {
    // Con razonamiento alto, el doble de espacio del reintento no cabe en dos minutos.
    method: 'POST', signal: AbortSignal.timeout(240000),
    headers: { Authorization: 'Bearer ' + c.apiKey, 'Content-Type': 'application/json' },
    body: JSON.stringify(cuerpo),
  }), { esperar: c.esperar, alReintentar: x => bit.escribir({ tipo: 'reintento_proveedor', nivel: 'aviso', modelo: c.model, intento: x.intento, motivo: x.motivo }) });
  async function pedirModelo(c, mensajes, extra = {}) {
    const op = opcionales(c);
    const respuesta = await pedirUna(c, { model: c.model, messages: mensajes, ...op, ...extra });
    if (respuesta.status !== 400 || !Object.keys(op).length) return respuesta;
    bit.escribir({ tipo: 'reintento_proveedor', nivel: 'aviso', modelo: c.model, intento: 1, motivo: 'parametro_opcional', parametros: Object.keys(op) });
    return pedirUna(c, { model: c.model, messages: mensajes, ...extra });
  }

  async function presentacion(req, res) {
    const texto = await leerCuerpo(req, 65536);
    if (texto === null) return json(res, 413, { error: 'El paquete supera el tamaño permitido.' });
    let solicitud;
    try { solicitud = leerSolicitudPresentacion(texto); }
    catch (error) { return json(res, 400, { error: error.message }); }
    refrescar();
    if (!listo()) return json(res, 500, { error: 'Completa la configuración del proveedor y reinicia el servidor.' });
    const [status, respuesta] = await crearPresentacion(solicitud, congelar());
    return json(res, status, respuesta);
  }

  async function crearPresentacion(solicitud, c) {
    let cortadas = 0;
    let limite = c.salidaPresentacion || SALIDA_PRESENTACION;
    let regla = '';
    const reglas = [];
    // Una respuesta cortada no llega a revisarse: no gasta la oportunidad de corregir. Dos cortes sí terminan.
    for (let intento = 1; intento <= 2 + (cortadas === 1 ? 1 : 0); intento++) {
      const t0 = Date.now();
      let status = 0, usage, validar = false, fin;
      // La regla que rompió el primer intento orienta el segundo.
      const previa = regla;
      regla = '';
      try {
        // Las cinco secciones en JSON no caben en el límite de salida por omisión de algunos proveedores,
        // sobre todo con modelos que razonan antes de responder: se pide espacio explícito.
        const response = await pedirModelo(trasCorte(c, true), mensajesPresentacion(solicitud, intento > 1 && (previa || true)), { max_tokens: limite });
        status = response.status;
        if (!response.ok) throw Error(`El proveedor respondió con HTTP ${status}.`);
        validar = true;
        const j = await response.json();
        usage = j.usage;
        fin = normalizarFin(j.choices?.[0]?.finish_reason);   // a la bitácora solo van motivos conocidos
        if (fin === 'length') { cortadas++; limite = Math.min(limite * 2, c.techoSalida || 65536); regla = 'cortada'; throw Error('Respuesta cortada por el límite de salida'); }
        const draft = leerPresentacion(j.choices?.[0]?.message?.content, solicitud);
        bit.escribir({ tipo: 'llamada_modelo', modelo: c.model, ms: Date.now() - t0, status, ok: true, intento,
          tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens,
          modo: 'presentacion', perfil: solicitud.perfil, diapositivas: draft.diapositivas.length, fin, max_tokens: limite });
        return [200, draft];
      } catch (error) {
        if (validar && !regla) regla = error.regla || 'otra';
        if (regla) reglas.push(regla);
        const reintenta = validar && (intento === 1 || (intento === 2 && cortadas === 1));
        // El reintento es la última oportunidad: siempre recibe el doble de espacio, también cuando el
        // primer intento falló por otra regla (si fue por corte, el límite ya se duplicó arriba).
        if (reintenta && regla !== 'cortada') limite = Math.min(limite * 2, c.techoSalida || 65536);
        // Las etiquetas, las cifras y el contenido del paquete no se escriben en la bitácora.
        const motivo = validar ? 'Borrador de presentación fuera del contrato' : 'Error de comunicación con el proveedor';
        bit.escribir({ tipo: 'llamada_modelo', nivel: reintenta ? 'aviso' : 'error', modelo: c.model, ms: Date.now() - t0,
          status, ok: false, intento, error: motivo, tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens,
          modo: 'presentacion', perfil: solicitud.perfil, fin, regla: regla || undefined });
        if (reintenta) continue;
        const detalle = cortadas === 2 ? 'La respuesta del modelo se cortó por largo dos veces. Prueba un objetivo más acotado o un modelo con más salida.'
          : validar ? 'El modelo no devolvió todas las secciones con fuentes válidas. Revisa el objetivo y vuelve a generar.'
          : status ? `El proveedor respondió con HTTP ${status}.` : 'No se pudo conectar con el proveedor.';
        return [502, regla ? { error: detalle, regla, reglas } : { error: detalle }];
      }
    }
  }

  // Mira la captura de una diapositiva y propone ajustes de formato. La bitácora guarda solo cuántos, nunca el contenido.
  async function vista(req, res) {
    const texto = await leerCuerpo(req, 12000000);
    if (texto === null) return json(res, 413, { error: 'La captura de la diapositiva es demasiado grande.' });
    let v;
    try { v = leerVista(JSON.parse(texto || 'null')); }
    catch (error) { return json(res, 400, { error: error instanceof SyntaxError ? 'JSON inválido' : error.message }); }
    refrescar();
    if (!listo()) return json(res, 500, { error: 'Conecta tu modelo desde el botón de abajo.' });
    const c = congelar(), modelos = c.visionModels?.length ? c.visionModels : [c.model];
    let detalle = '';
    for (const model of modelos) {
      const t0 = Date.now();
      let status = 0, usage;
      try {
        // Sin esfuerzo: encontrar defectos en una captura no mejora con razonamiento y tarda el triple.
        const base = { model, messages: mensajesVista(v), max_tokens: 4096 }, sin = sinRazonar(c.baseUrl);
        let response = await pedirUna(c, { ...base, ...sin });
        if (response.status === 400 && Object.keys(sin).length) response = await pedirUna(c, base);
        status = response.status;
        if (!response.ok) throw Error(`El proveedor respondió con HTTP ${status}.`);
        const j = await response.json();
        usage = j.usage;
        const r = leerRespuestaVista(j.choices?.[0]?.message?.content, v);
        if (!r) throw Error('El modelo no respondió con el formato esperado.');
        bit.escribir({ tipo: 'llamada_modelo', modelo: model, ms: Date.now() - t0, status, ok: true, modo: 'vista', defectos: r.defectos.length, cambios: r.cambios.length,
          tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens });
        return json(res, 200, { ...r, modelo: model });
      } catch (error) {
        detalle = status ? error.message : 'No se pudo conectar con el proveedor.';
        bit.escribir({ tipo: 'llamada_modelo', nivel: 'aviso', modelo: model, ms: Date.now() - t0, status, ok: false, modo: 'vista', error: status === 200 ? 'Respuesta fuera del contrato' : 'Error de comunicación con el proveedor' });
      }
    }
    return json(res, 502, { error: detalle });
  }

  // Un turno de la conversación: diapositivas sueltas, una presentación con estructura o solo una respuesta. El modelo
  // elige; si es una presentación, la arma crearPresentacion con las cifras de Excel y sus fuentes.
  async function conversar(req, res) {
    const texto = await leerCuerpo(req, 200000);
    if (texto === null) return json(res, 413, { error: 'La conversación supera el tamaño permitido. Empieza una nueva.' });
    let t;
    try { t = leerTurno(JSON.parse(texto || 'null')); }
    catch (error) { return json(res, 400, { error: error instanceof SyntaxError ? 'JSON inválido' : error.message }); }
    refrescar();
    if (!listo()) return json(res, 500, { error: 'Conecta tu modelo desde el botón de abajo.' });
    const c = congelar();
    const cantidad = cantidadSolicitada(t.pedido);
    let regla = '';
    for (let intento = 1; intento <= 2; intento++) {
      const t0 = Date.now();
      let status = 0, usage, fin, validar = false;
      try {
        const response = await pedirModelo(trasCorte(c, regla === 'cortada'), mensajesTurno(t, regla), { max_tokens: Math.min((c.salidaPresentacion || SALIDA_PRESENTACION) * intento, c.techoSalida || 65536) });
        status = response.status;
        if (!response.ok) throw Error(`El proveedor respondió con HTTP ${status}.`);
        validar = true;
        const j = await response.json();
        usage = j.usage;
        fin = normalizarFin(j.choices?.[0]?.finish_reason);
        if (fin === 'length') throw Object.assign(Error('Respuesta cortada'), { regla: 'cortada' });
        const r = leerRespuestaTurno(t, j.choices?.[0]?.message?.content, cantidad);
        bit.escribir({ tipo: 'llamada_modelo', modelo: c.model, ms: Date.now() - t0, status, ok: true, intento, modo: 'chat', accion: r.accion, fin,
          tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens, diapositivas: r.diapositivas?.length });
        if (r.accion !== 'presentacion') return json(res, 200, r);
        const [estado, cuerpo] = await crearPresentacion({ perfil: r.perfil, pedido: pedidoPresentacion(t), paquete: t.paquete }, c);
        return json(res, estado, estado === 200 ? { accion: 'presentacion', avisos: [], presentacion: cuerpo } : cuerpo);
      } catch (error) {
        regla = validar ? error.regla || 'json' : '';
        const reintenta = validar && intento === 1;
        bit.escribir({ tipo: 'llamada_modelo', nivel: reintenta ? 'aviso' : 'error', modelo: c.model, ms: Date.now() - t0, status, ok: false, intento, modo: 'chat', regla: regla || undefined, fin,
          error: validar ? 'Respuesta fuera del contrato' : 'Error de comunicación con el proveedor', tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens });
        if (reintenta) continue;
        return json(res, 502, { error: regla === 'cortada' ? 'La respuesta del modelo se cortó por largo. Pide menos diapositivas a la vez.'
          : validar ? 'El modelo no devolvió el formato esperado. Vuelve a intentar o prueba otro modelo.'
          : status ? `El proveedor respondió con HTTP ${status}.` : 'No se pudo conectar con el proveedor.' });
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
        res.setHeader('Content-Type', type.startsWith('image/') ? type : type + '; charset=utf-8');
        // Office no muestra en la cinta los íconos servidos con no-store.
        res.setHeader('Cache-Control', /^\/icono[-.]/.test(ruta) ? 'public, max-age=3600' : 'no-store');
        return res.end(readFileSync(join(ROOT, file)));
      }
      if (!mismoOrigen(req.headers)) {
        bit.escribir({ tipo: 'bloqueado', nivel: 'aviso', de_prueba: !!req.headers['x-glm-prueba'] || undefined, ruta, origen_pedido: String(req.headers.origin || req.headers.host || '?').slice(0, 80) });
        res.writeHead(403); return res.end();
      }
      // Conexión con el modelo: la misma configuración de Excel. Cambiarla exige además el origen del panel.
      if ((ruta === '/api/config' && ['GET', 'POST'].includes(req.method)) || (ruta === '/api/config/probar' && req.method === 'POST')) {
        if (req.method === 'POST' && req.headers.origin !== ORIGEN) { res.writeHead(403); return res.end(); }
        let input = {};
        if (req.method === 'POST') { try { input = JSON.parse((await leerCuerpo(req, 10000)) || 'null'); } catch { return json(res, 400, { error: 'JSON inválido' }); } }
        else refrescar();
        const r = await atenderConfig({ metodo: req.method, ruta, input, cfg, raiz: cfg.raiz || ROOT, llavero: cfg.llavero, version: VERSION, fetchImpl, anotar: e => bit.escribir(e),
          leer: () => (cfg.recargar ? cfg.recargar() : getConfig()) });
        return json(res, r.status, r.cuerpo);
      }
      if (req.method === 'GET' && ruta === '/api/salud') {
        refrescar();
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
      if (req.method !== 'POST' || !['/draft', '/presentacion', '/api/chat', '/api/vista'].includes(ruta) || req.headers.origin !== ORIGEN) {
        bit.escribir({ tipo: 'bloqueado', nivel: 'aviso', de_prueba: !!req.headers['x-glm-prueba'] || undefined, ruta, metodo: req.method });
        res.writeHead(403); return res.end();
      }
      if (ruta === '/presentacion') return await presentacion(req, res);
      if (ruta === '/api/vista') return await vista(req, res);
      if (ruta === '/api/chat') return await conversar(req, res);
      const input = await leerCuerpo(req, 16000);
      if (input === null) { res.writeHead(413); return res.end(); }
      if (!input.trim()) { res.writeHead(400); return res.end(); }
      refrescar();
      if (!listo()) { res.writeHead(500); return res.end('Completa LLM_BASE_URL, LLM_MODEL y LLM_API_KEY en el archivo .env y reinicia «npm start».'); }
      const c = congelar();
      const cantidad = cantidadSolicitada(input);
      const exacta = cantidad ? ` El arreglo bullets debe contener exactamente ${cantidad} elementos.` : '';
      for (let intento = 1; intento <= 2; intento++) {
        const t0 = Date.now();
        let status = 0, usage, revisarBorrador = false;
        try {
          const sistema = SISTEMA + exacta + (intento === 2 ? ' La respuesta anterior no cumplió el formato. Genera de nuevo solo el objeto JSON con title y bullets.' : '');
          const response = await pedirModelo(c, [{ role: 'system', content: sistema }, { role: 'user', content: input }]);
          status = response.status;
          if (!response.ok) throw Error('El proveedor respondió con HTTP ' + response.status);
          revisarBorrador = true;
          const j = await response.json();
          usage = j.usage;
          const draft = leerBorrador(j.choices?.[0]?.message?.content);
          if (cantidad && draft.bullets.length !== cantidad) throw Error(`El borrador trajo ${draft.bullets.length} viñetas y se pidieron ${cantidad}.`);
          bit.escribir({ tipo: 'llamada_modelo', modelo: c.model, ms: Date.now() - t0, status, ok: true, intento, tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens,
            caracteres_pedido: input.length, puntos: draft.bullets.length, pedido: bit.debug ? input.slice(0, 500) : undefined });
          return json(res, 200, draft);
        } catch (error) {
          const reintenta = revisarBorrador && intento === 1;
          bit.escribir({ tipo: 'llamada_modelo', nivel: reintenta ? 'aviso' : 'error', modelo: c.model, ms: Date.now() - t0, status, ok: false, intento, error: revisarBorrador ? 'Borrador fuera del contrato' : errorDiagnostico(error, { secretos: secretos(), stack: false, largo: 300 }),
            tokens_entrada: usage?.prompt_tokens, tokens_salida: usage?.completion_tokens, pedido: bit.debug ? input.slice(0, 500) : undefined });
          if (reintenta) continue;
          // El mensaje sale del estado HTTP (un número) o es uno fijo: nunca del texto de un error.
          res.writeHead(502);
          return res.end(status && !revisarBorrador ? `El proveedor respondió con HTTP ${status}.` : revisarBorrador
            ? 'No se pudo obtener el borrador: el modelo no respondió con el formato esperado. Prueba de nuevo o con otro modelo.'
            : 'No se pudo obtener el borrador: no llegué al proveedor. Revisa tu conexión y LLM_BASE_URL en el archivo .env.');
        }
      }
    } catch (error) {
      bit.escribir({ tipo: 'error_servidor', nivel: 'error', ruta, error: errorDiagnostico(error, { secretos: secretos(), largo: 800 }) });
      if (!res.headersSent) res.writeHead(500);
      res.end();
    }
  }
  handler.bitacora = bit;
  return handler;
}

// Arranque: revisa la configuración y los certificados, y escucha en el puerto 3011. Lo usan «npm start» y
// el lanzador de Yupana (glm-excel/yupana.mjs), que abre Excel, Word y PowerPoint en un solo proceso, cada
// uno en su puerto: así cada panel sigue en su propio origen y no puede usar la API de otra app.
// Nunca cierra el proceso: devuelve { error } con el mensaje para la persona, o { server, handler } al escuchar.
export function revisarArranque(cfg) {
  if (cfg.urlInvalida) return { error: 'La URL del proveedor (LLM_BASE_URL) no es válida: tiene que empezar con https:// (o http://localhost para un modelo en tu PC).' };
  if (cfg.sinKeyPorProveedor) return { error: 'El .env de esta carpeta apunta a otro proveedor que el de Yupana para Excel, así que no uso la key de Excel.\n' +
    'Pon LLM_API_KEY en el .env de esta carpeta, o borra LLM_BASE_URL para usar el mismo proveedor que Excel.' };
  if (!cfg.baseUrl || !cfg.model || !cfg.apiKey) return { error: 'Falta la configuración del proveedor. Si ya usas Yupana para Excel en la carpeta de al lado (../glm-excel), su .env basta.\n' +
    'Si no, copia .env.example como .env y completa LLM_BASE_URL, LLM_MODEL y LLM_API_KEY.' };
  return {};
}

export function leerCerts(dir = join(homedir(), '.office-addin-dev-certs')) {
  if (!existsSync(join(dir, 'localhost.key')) || !existsSync(join(dir, 'localhost.crt'))) return null;
  return { key: readFileSync(join(dir, 'localhost.key')), cert: readFileSync(join(dir, 'localhost.crt')) };
}

// «releer» devuelve el entorno vigente antes de cada pedido.
export function arrancar({ entorno, releer, certs, puerto = PUERTO, crearServidor, dirCerts, log = console.log, avisarExcel = true } = {}) {
  let cfg;
  try {
    cfg = getConfig(entorno || cargarEntorno());
    // Con un entorno dado (pruebas), la recarga antes de cada borrador lee ese mismo entorno.
    cfg.recargar = releer ? () => getConfig(releer()) : entorno ? () => getConfig(entorno) : () => getConfig(cargarEntorno());
  } catch (error) { return Promise.resolve({ error: error.message + '. Revisa que el archivo no esté abierto en otro programa ni bloqueado.' }); }
  const { error } = revisarArranque(cfg);
  if (error) return Promise.resolve({ error });
  // Un certificado ilegible o dañado, o un puerto inválido, lanzan al leer, crear o escuchar: también vuelven como { error }.
  let handler, server;
  try {
    if (certs === undefined) certs = dirCerts ? leerCerts(dirCerts) : leerCerts();
    if (!certs && !crearServidor) return Promise.resolve({ error: 'Faltan los certificados HTTPS de desarrollo. Ejecuta «npm run certs».' });
    handler = createHandler(cfg);
    server = crearServidor ? crearServidor(handler) : https.createServer(certs, handler);
  } catch (e) { return Promise.resolve({ error: 'No pude abrir el servidor de PowerPoint (¿certificado dañado? Ejecuta «npm run certs»): ' + String(e && e.message || e).split('\n')[0] }); }
  return new Promise(resolver => {
    server.once('error', e => resolver({ error: e.code === 'EADDRINUSE'
      ? `El puerto ${puerto} ya está en uso: probablemente Yupana ya está abierto en otra ventana (la ventana «Yupana» atiende Excel, Word y PowerPoint).\n` +
        'Usa esa ventana, o ciérrala con Ctrl+C y vuelve a abrir Yupana.'
      : 'No pude abrir el servidor de PowerPoint: ' + e.message }));
    try { server.listen(puerto, 'localhost', escuchando); }
    catch (e) { resolver({ error: 'No pude abrir el servidor de PowerPoint: ' + String(e && e.message || e).split('\n')[0] }); }
    function escuchando() {
      log(`Yupana para PowerPoint v${VERSION} listo en ${ORIGEN}`);
      log(`Proveedor: ${proveedor(cfg)} · modelo: ${cfg.model}`);
      if (cfg.fuenteKey === 'glm-excel') log(`Configuración: la misma de Yupana para Excel (${cfg.archivoCompartido || 'su .env'}).`);
      if (avisarExcel) pedirExcel('/api/paneles', { puerto: cfg.excelPuerto })
        .then(r => log(r.status === 200 ? 'Yupana para Excel: conectado. Los paquetes que envíes desde Excel llegan al panel.'
          : `Yupana para Excel respondió con HTTP ${r.status}. Actualízalo a la v0.11 o posterior para enviar paquetes.`))
        .catch(e => log(e.code === 'ECONNREFUSED' ? 'Yupana para Excel no está abierto. Cuando lo abras, el panel se conecta solo.'
          : `No pude conectar con Yupana para Excel (${e.code || e.message}). Si es por el certificado, ejecuta «npm run certs».`));
      if (handler.bitacora.dir) log(`Logs: ${handler.bitacora.dir} (nivel ${handler.bitacora.nivel}; resumen con «npm run logs»)`);
      handler.bitacora.escribir({ tipo: 'inicio', puerto, proveedor: proveedor(cfg), modelo: cfg.model, key: true, fuente_key: cfg.fuenteKey || undefined, node: process.version, plataforma: process.platform });
      resolver({ server, handler });
    }
  });
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  arrancar().then(r => { if (r.error) { console.error(r.error); process.exit(1); } });
}
