// Configuración en Node: leer y escribir el .env, y decidir de dónde sale la key de cada app.
// Solo para los servidores locales (usa node:fs y node:path).
//
// Orden, el que ya seguían Word y PowerPoint: las variables de entorno mandan; luego el .env de la carpeta de la app;
// y si ahí no hay key, el .env de Yupana para Excel (carpeta hermana ../glm-excel, o la carpeta de arriba si la app
// vive dentro de glm-excel). Así todos usan la misma key sin copiarla.
//
// La key de Excel solo se hereda junto con SU proveedor: si la app fija otra URL (en su .env o en el entorno) y no
// trae key propia, no se usa la de Excel, porque esa key le llegaría a otro proveedor. La app queda sin key y lo dice.
import fs from 'node:fs';
import path from 'node:path';
import { parseEnv, actualizarEnv } from './env.mjs';
import { URL_POR_DEFECTO, modeloPorDefecto, origenProveedor, sinSecreto } from './proveedor.mjs';
import { crearLlavero, keyPara } from './llavero-node.mjs';

// Un solo llavero por proceso: guarda en memoria la key descifrada mientras el archivo no cambie.
let llaveroComun = null;
export function llaveroPorDefecto() { return llaveroComun || (llaveroComun = crearLlavero()); }

// Claves de la sección «Avanzado» del panel de Excel que también valen en las demás apps.
export const CLAVES_AVANZADO = ['LLM_TEMPERATURE', 'LLM_MAX_TOKENS', 'LLM_REASONING_EFFORT', 'LLM_SEND_EFFORT'];

// Un archivo que no existe da {}. Uno que existe y no se puede leer lanza el error: no es lo mismo «no hay
// configuración» que «hay una y no la pude leer», y en el segundo caso no se debe seguir con otra configuración.
export function leerEnv(archivo) {
  let texto;
  try { texto = fs.readFileSync(archivo, 'utf8'); }
  catch (e) { if (e && e.code === 'ENOENT') return {}; throw new Error(`No pude leer ${archivo}: ${e.code || e.message}`); }
  return parseEnv(texto);
}

// Escribe de forma atómica (archivo temporal y renombrar). Si el .env no existe, parte de la plantilla.
export function escribirEnv(archivo, cambios, plantilla = '') {
  const base = fs.existsSync(archivo) ? fs.readFileSync(archivo, 'utf8') : (plantilla && fs.existsSync(plantilla) ? fs.readFileSync(plantilla, 'utf8') : '');
  const texto = actualizarEnv(base, cambios);
  const tmp = archivo + '.tmp';
  let escrito = false;
  try {
    fs.writeFileSync(tmp, texto, 'utf8');
    escrito = true;
    fs.renameSync(tmp, archivo);
  } catch (e) {
    // Si el reemplazo falla (p. ej. un .env de solo lectura en Windows), no deja el temporal.
    if (escrito) { try { fs.rmSync(tmp, { force: true }); } catch { /* se intentó */ } }
    throw e;
  }
  return texto;
}

// Dónde está el .env de Yupana para Excel visto desde la carpeta de otra app, o '' si no hay.
export function envDeExcel(raiz) {
  const hermano = path.join(raiz, '..', 'glm-excel', '.env');
  if (fs.existsSync(hermano)) return hermano;
  try {
    const pkg = JSON.parse(fs.readFileSync(path.join(raiz, '..', 'package.json'), 'utf8'));
    if (pkg.name === 'glm-excel') return path.join(raiz, '..', '.env');
  } catch { /* no vive dentro de glm-excel */ }
  return '';
}

const lleno = (v) => v !== undefined && v !== null && String(v).trim() !== '';

// Junta la configuración de una app. Devuelve las variables, con propiedades no enumerables para la bitácora de
// inicio (nunca la key): fuenteKey ('propio', 'glm-excel' o ''), archivoCompartido (de dónde vino, si vino de Excel),
// sinKeyPorProveedor (había una key, pero para otro proveedor que el que usaría la app) y urlInvalida (la URL no es
// https, ni http de la misma PC, o no se entiende).
// Opciones: raiz (carpeta de la app), entorno (process.env), compartir (false en Yupana para Excel), avanzado
// (false si la app no usa la sección Avanzado de Excel), puertoExcel (true para copiar PORT como EXCEL_PORT).
// llavero: de dónde sale la key guardada fuera del .env (llavero-node.mjs). Por defecto, el de la carpeta de
// configuración del usuario; null para no usarlo. La key del llavero es la de Yupana para Excel: si el .env
// de Excel no trae key, vale la del llavero, y solo para el origen con el que se guardó.
// Una variable vacía cuenta como no puesta (el .env.example trae claves vacías).
//
// Regla: una key viaja solo al origen (protocolo, host y puerto) de la URL con la que vino. La de una capa (entorno,
// .env propio, .env de Excel) va con la URL de esa misma capa; si esa capa no trae URL, con la que habría sin ella
// (la de Excel, o la de Z.ai por defecto). Si la URL que la app va a usar tiene otro origen, la key no se usa.
export function cargarEntorno({ raiz, entorno = process.env, compartir = true, avanzado = true, puertoExcel = false, llavero = llaveroPorDefecto() } = {}) {
  const propio = leerEnv(path.join(raiz, '.env'));
  const archivoCompartido = compartir ? envDeExcel(raiz) : '';
  const deExcel = archivoCompartido ? { ...leerEnv(archivoCompartido) } : {};
  let llaveroError = '';
  let keyDelLlavero = false;
  let llaveroOtroOrigen = false;
  const env = {};
  for (const [k, v] of Object.entries(propio)) if (lleno(v)) env[k] = v;
  for (const [k, v] of Object.entries(entorno)) if (lleno(v)) env[k] = v;

  if (puertoExcel && lleno(deExcel.PORT) && !lleno(env.EXCEL_PORT)) env.EXCEL_PORT = deExcel.PORT;
  const urlDe = (capa) => (lleno(capa.LLM_BASE_URL) ? String(capa.LLM_BASE_URL).trim() : '');
  const urlExcel = urlDe(deExcel) || URL_POR_DEFECTO;
  const urlApp = urlDe(entorno) || urlDe(propio);
  // Sin key en los .env ni en el entorno, la del llavero: para otra app, como si estuviera en el .env de Excel;
  // para Excel, como su propia key. En los dos casos, solo para el origen con el que se guardó.
  // Si Excel no está al lado y la app tiene su propia URL, la key del llavero es la suya.
  const esPropia = !compartir || (!archivoCompartido && !!urlApp);
  if (llavero && !lleno(env.LLM_API_KEY) && !lleno(deExcel.LLM_API_KEY)) {
    const k = keyPara(llavero, !esPropia ? urlExcel : (urlApp || URL_POR_DEFECTO));
    if (k.error) llaveroError = k.error;
    // Excel sin key propia y con la del llavero guardada para otro proveedor (por ejemplo, una LLM_BASE_URL del
    // entorno que apunta a otro): se marca, para que el guardado del panel lo detecte y vuelva atrás.
    else if (k.otroOrigen && esPropia) llaveroOtroOrigen = true;
    else if (k.apiKey) {
      keyDelLlavero = true;
      if (!esPropia) deExcel.LLM_API_KEY = k.apiKey;
      else env.LLM_API_KEY = k.apiKey;
    }
  }
  let fuente = '';
  let sinKeyPorProveedor = llaveroOtroOrigen;
  let urlInvalida = !!urlApp && !origenProveedor(urlApp);

  if (lleno(env.LLM_API_KEY)) {
    // Key propia: la del entorno va con la URL del entorno; la del .env, con la URL del .env.
    const urlDeKey = lleno(entorno.LLM_API_KEY) ? (urlDe(entorno) || urlDe(propio) || urlExcel) : (urlDe(propio) || urlExcel);
    if (urlApp && (urlInvalida || origenProveedor(urlApp) !== origenProveedor(urlDeKey))) {
      delete env.LLM_API_KEY;
      sinKeyPorProveedor = !urlInvalida;
    } else fuente = keyDelLlavero ? 'llavero' : 'propio';
  } else if (lleno(deExcel.LLM_API_KEY)) {
    const urlUsada = urlApp || urlExcel;
    const origenExcel = origenProveedor(urlExcel);
    if (!urlApp && !origenExcel) urlInvalida = true;                 // la URL del .env de Excel no sirve
    else if (urlInvalida) { /* la URL propia no sirve: no se hereda nada */ }
    else if (origenProveedor(urlUsada) !== origenExcel) sinKeyPorProveedor = true;   // otro proveedor
    else {
      env.LLM_BASE_URL = urlUsada;
      env.LLM_API_KEY = deExcel.LLM_API_KEY;
      if (!lleno(env.LLM_MODEL)) env.LLM_MODEL = lleno(deExcel.LLM_MODEL) ? deExcel.LLM_MODEL : modeloPorDefecto(env.LLM_BASE_URL);
      if (avanzado) for (const k of CLAVES_AVANZADO) if (lleno(deExcel[k]) && !lleno(env[k])) env[k] = deExcel[k];
      fuente = 'glm-excel';
    }
  }
  Object.defineProperty(env, 'urlInvalida', { value: urlInvalida, enumerable: false });
  Object.defineProperty(env, 'fuenteKey', { value: fuente, enumerable: false });
  Object.defineProperty(env, 'archivoCompartido', { value: fuente === 'glm-excel' ? archivoCompartido : '', enumerable: false });
  Object.defineProperty(env, 'sinKeyPorProveedor', { value: sinKeyPorProveedor, enumerable: false });
  Object.defineProperty(env, 'keyProtegida', { value: keyDelLlavero && !!env.LLM_API_KEY, enumerable: false });
  Object.defineProperty(env, 'llaveroError', { value: llaveroError, enumerable: false });
  return env;
}

// Pasa la key del .env al llavero y la borra del .env. La usa Yupana para Excel al arrancar, para que las
// instalaciones anteriores dejen de tener la key en texto plano. Solo borra la línea del .env después de leer
// de vuelta la key guardada. Devuelve { movida: true, origen, proteccion }, { movida: false } si no había nada
// que mover, o { movida: false, error } si no se pudo (el .env queda como estaba).
export function moverKeyAlLlavero({ archivoEnv, llavero = llaveroPorDefecto() } = {}) {
  if (!llavero || !llavero.archivo) return { movida: false };
  const env = leerEnv(archivoEnv);
  if (!lleno(env.LLM_API_KEY)) return { movida: false };
  const url = lleno(env.LLM_BASE_URL) ? String(env.LLM_BASE_URL).trim() : URL_POR_DEFECTO;
  if (!origenProveedor(url)) return { movida: false, error: 'La URL del proveedor del .env no es válida: dejo la key donde está.' };
  const key = String(env.LLM_API_KEY).trim();
  const motivo = (e) => sinSecreto(String(e && e.message || e).split('\n')[0], [key], 160);
  // Copia del llavero tal como estaba: si después no se puede quitar la key del .env, vuelve a como estaba y la
  // configuración anterior sigue funcionando (la key del .env manda, como antes de migrar).
  const copia = typeof llavero.respaldo === 'function' ? llavero.respaldo() : undefined;
  let r;
  try { r = llavero.guardar({ baseUrl: url, apiKey: key }); }
  catch (e) { return { movida: false, error: 'No pude guardar la key protegida (' + motivo(e) + ').' }; }
  try { escribirEnv(archivoEnv, { LLM_API_KEY: '' }); }
  catch (e) {
    let restaurado = copia !== undefined;
    if (restaurado) { try { llavero.restaurar(copia); } catch { restaurado = false; } }
    return { movida: false, error: 'No pude quitar la key del .env (' + motivo(e) + ')' +
      (restaurado ? ': dejé la key protegida anterior como estaba.' : '.') };
  }
  return { movida: true, origen: r.origen, proteccion: r.proteccion };
}
