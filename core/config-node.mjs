// Conectar el modelo desde el panel, igual en Excel, Word y PowerPoint: probar la conexión y guardar proveedor, modelo y
// key. Solo para los servidores locales (usa node:fs). La key nunca vuelve al panel.
import fs from 'node:fs';
import path from 'node:path';
import { escribirEnv, llaveroPorDefecto } from './env-node.mjs';
import { errorDiagnostico } from './errores.mjs';
import { sinSecreto, validarProveedor, hostDe } from './proveedor.mjs';

const CLAVES = ['LLM_BASE_URL', 'LLM_API_KEY', 'LLM_MODEL'];

// Pide una respuesta corta al proveedor para saber si la URL, el modelo y la key sirven.
export async function probarProveedor(fetchImpl, { baseUrl, model, apiKey, host }, timeoutMs = 25_000) {
  const esZai = /(^|\.)z\.ai$|bigmodel\.cn$/.test(host);
  const body = { model, messages: [{ role: "user", content: "Responde solo: ok" }], max_tokens: 64, stream: false };
  if (esZai) body.thinking = { type: "disabled" };
  const t0 = Date.now();
  const limpiar = (t) => sinSecreto(t, [apiKey], 240);
  let r;
  try {
    r = await fetchImpl(`${baseUrl}/chat/completions`, {
      method: "POST", headers: { "Content-Type": "application/json", Authorization: `Bearer ${apiKey}` },
      body: JSON.stringify(body), signal: AbortSignal.timeout(timeoutMs),
    });
  } catch (e) {
    return { ok: false, error: `No pude conectar con ${host}: ${limpiar(e && (e.cause?.code || e.message))}. Revisa la URL y tu internet.` };
  }
  const ms = Date.now() - t0;
  // Con 2xx basta: no se espera el cuerpo (un proveedor lento o que responde en streaming haría esperar de más).
  if (r.ok) {
    try { await r.body?.cancel(); } catch { /* ya cerrado */ }
    return { ok: true, ms, mensaje: `Conectado con ${model} en ${host} (${(ms / 1000).toFixed(1)} s).` };
  }
  let detalle = "";
  try { const j = await r.json(); detalle = j?.error?.message || j?.message || ""; } catch { /* sin cuerpo JSON */ }
  const d = detalle ? ` ${limpiar(detalle)}` : "";
  if (r.status === 401 || r.status === 403) return { ok: false, error: `${host} rechazó la key (HTTP ${r.status}).${d}` };
  if (r.status === 404) return { ok: false, error: `No encontré esa URL o ese modelo (HTTP 404). Revisa el nombre exacto del modelo.${d}` };
  if (r.status === 429) return { ok: false, error: `La key responde, pero la cuenta no tiene saldo o llegó a su límite (HTTP 429).${d}` };
  return { ok: false, error: `${host} respondió HTTP ${r.status}.${d}` };
}

// Guarda el proveedor. La key va al llavero (cifrada) y el .env queda sin ella. El llavero y el .env se guardan como una
// sola operación: antes se copian los dos, y si algo falla (el cifrado, el .env, o una variable de entorno que no deja
// usar la key) vuelven los dos a como estaban. Si el cifrado falla no se guarda nada: la key nunca cae al .env en texto
// plano sin que la persona lo pida. «leer» devuelve la configuración recién guardada ({ apiKey, urlInvalida,
// sinKeyPorProveedor… }). Devuelve { nuevo } o { status, error }.
export function guardarProveedor({ envFile, plantilla = '', llavero = llaveroPorDefecto(), datos, cambios = {}, secretos = [], leer, aceptar = () => '', anotar = () => {} }) {
  const conLlavero = Boolean(llavero && llavero.archivo && datos.apiKey);
  const limpiar = (e, largo = 160) => errorDiagnostico(e, { secretos: [datos.apiKey, ...secretos], stack: false, largo });
  let copiaEnv = null, copiaLlavero = null;
  try {
    copiaEnv = fs.existsSync(envFile) ? fs.readFileSync(envFile, 'utf8') : null;
    if (conLlavero) copiaLlavero = llavero.respaldo();
  } catch (e) { return { status: 500, error: 'No pude leer la configuración actual para guardarla con seguridad: ' + limpiar(e) + '. No cambié nada.' }; }
  const volverAtras = () => {
    const fallas = [];
    try { if (copiaEnv === null) fs.rmSync(envFile, { force: true }); else { fs.writeFileSync(envFile + '.tmp', copiaEnv, 'utf8'); fs.renameSync(envFile + '.tmp', envFile); } } catch (e) { fallas.push('.env: ' + limpiar(e, 80)); }
    try { if (conLlavero) llavero.restaurar(copiaLlavero); } catch (e) { fallas.push('key: ' + limpiar(e, 80)); }
    if (fallas.length) anotar({ tipo: 'config_vuelta_atras', nivel: 'error', error: fallas.join(' · ') });
    return fallas.length === 0;
  };
  if (conLlavero) {
    try { llavero.guardar({ baseUrl: datos.baseUrl, apiKey: datos.apiKey }); }
    catch (e) {
      anotar({ tipo: 'llavero_error', nivel: 'aviso', error: limpiar(e, 200) });
      return { status: 500, error: 'No pude guardar la key cifrada en esta PC (' + limpiar(e, 120) + '). No guardé nada y tu configuración anterior sigue igual. Vuelve a intentarlo en un momento.' };
    }
  }
  try { escribirEnv(envFile, { LLM_BASE_URL: datos.baseUrl, LLM_API_KEY: conLlavero ? '' : datos.apiKey, LLM_MODEL: datos.model, ...cambios }, plantilla); }
  catch (e) {
    const ok = volverAtras();
    return { status: 500, error: 'No pude guardar el archivo .env: ' + limpiar(e) + (ok ? '. No cambié nada.' : '. No pude volver todo atrás: revisa la configuración desde «Modelo».') };
  }
  let nuevo;
  try { nuevo = leer(); }
  catch (e) { volverAtras(); return { status: 500, error: 'No pude leer la configuración recién guardada: ' + limpiar(e) + '. Dejé la anterior.' }; }
  // Una variable de entorno puede mandar sobre el .env: si apunta a otro proveedor o a una URL que no sirve, la key
  // recién guardada no se usa con ella. Se vuelve atrás y se sigue con la configuración anterior.
  if (nuevo.urlInvalida || nuevo.sinKeyPorProveedor || (datos.apiKey && !nuevo.apiKey)) {
    volverAtras();
    return { status: 409, error: nuevo.urlInvalida
      ? 'No guardé el cambio: la variable de entorno LLM_BASE_URL tiene una URL que no sirve (tiene que ser https://). Quítala o corrígela y reinicia Yupana. Tu configuración anterior sigue igual.'
      : 'No guardé el cambio: la variable de entorno LLM_BASE_URL apunta a otro proveedor, así que esta key no se usaría con él. Quita esa variable o pon también LLM_API_KEY en el entorno, y reinicia Yupana. Tu configuración anterior sigue igual.' };
  }
  const motivo = aceptar(nuevo);
  if (motivo) { volverAtras(); return { status: 409, error: motivo }; }
  return { nuevo };
}

// Dónde guarda Word o PowerPoint: en el .env de Yupana para Excel si está al lado (así el cambio vale para todas las
// apps) y, si no, en el suyo.
export function envParaGuardar(raiz) {
  const excel = path.join(raiz, '..', 'glm-excel');
  const dir = fs.existsSync(path.join(excel, 'package.json')) ? excel : raiz;
  return { envFile: path.join(dir, '.env'), plantilla: path.join(dir, '.env.example') };
}

// Rutas /api/config y /api/config/probar de Word y PowerPoint. «cfg» es la configuración activa y se actualiza al
// guardar; «leer» la vuelve a cargar. Devuelve { status, cuerpo }.
export async function atenderConfig({ metodo, ruta, input, cfg, raiz, leer, fetchImpl, llavero = llaveroPorDefecto(), version = '', anotar = () => {} }) {
  const ver = () => ({ model: cfg.model, provider: hostDe(cfg.baseUrl), baseUrl: cfg.baseUrl, hasKey: !!cfg.apiKey, keyProtegida: !!cfg.keyProtegida,
    proteccionKey: llavero && llavero.archivo ? llavero.tipo : '', envManda: CLAVES.some((k) => process.env[k]), version });
  if (metodo === 'GET') return { status: 200, cuerpo: ver() };
  let datos;
  try { datos = validarProveedor(input, cfg); } catch (e) { return { status: 400, cuerpo: { error: e.message } }; }
  if (ruta === '/api/config/probar') {
    const r = await probarProveedor(fetchImpl, datos);
    anotar({ tipo: 'config_probar', nivel: r.ok ? 'info' : 'aviso', proveedor: datos.host, modelo: datos.model, ok: r.ok, error: r.ok ? undefined : sinSecreto(r.error, [datos.apiKey], 300) });
    return { status: 200, cuerpo: r };
  }
  const g = guardarProveedor({ ...envParaGuardar(raiz), llavero, datos, secretos: [cfg.apiKey], leer, anotar,
    aceptar: (n) => (n.baseUrl === datos.baseUrl && n.model === datos.model ? ''
      : 'No guardé el cambio: esta app tiene su propio .env (o una variable de entorno) con otro proveedor o modelo. Quita de ahí LLM_BASE_URL, LLM_MODEL y LLM_API_KEY para usar la configuración común.') });
  if (g.error) return { status: g.status, cuerpo: { error: g.error } };
  Object.assign(cfg, g.nuevo);
  anotar({ tipo: 'config_guardada', proveedor: datos.host, modelo: datos.model });
  return { status: 200, cuerpo: { ok: true, ...ver() } };
}
