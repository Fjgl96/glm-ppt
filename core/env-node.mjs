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
import { URL_POR_DEFECTO, modeloPorDefecto, hostDe } from './proveedor.mjs';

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
  fs.writeFileSync(tmp, texto, 'utf8');
  fs.renameSync(tmp, archivo);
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
// inicio (nunca la key): fuenteKey ('propio', 'glm-excel' o ''), archivoCompartido (de dónde vino, si vino de Excel)
// y sinKeyPorProveedor (true si había key de Excel pero la app usa otro proveedor).
// Opciones: raiz (carpeta de la app), entorno (process.env), compartir (false en Yupana para Excel), avanzado
// (false si la app no usa la sección Avanzado de Excel), puertoExcel (true para copiar PORT como EXCEL_PORT).
// Una variable vacía cuenta como no puesta (el .env.example trae claves vacías).
export function cargarEntorno({ raiz, entorno = process.env, compartir = true, avanzado = true, puertoExcel = false } = {}) {
  const propio = leerEnv(path.join(raiz, '.env'));
  const archivoCompartido = compartir ? envDeExcel(raiz) : '';
  const deExcel = archivoCompartido ? leerEnv(archivoCompartido) : {};
  const env = {};
  for (const [k, v] of Object.entries(propio)) if (lleno(v)) env[k] = v;
  for (const [k, v] of Object.entries(entorno)) if (lleno(v)) env[k] = v;

  if (puertoExcel && lleno(deExcel.PORT) && !lleno(env.EXCEL_PORT)) env.EXCEL_PORT = deExcel.PORT;
  let fuente = lleno(env.LLM_API_KEY) ? 'propio' : '';
  let sinKeyPorProveedor = false;
  if (!fuente && lleno(deExcel.LLM_API_KEY)) {
    const urlExcel = lleno(deExcel.LLM_BASE_URL) ? deExcel.LLM_BASE_URL : URL_POR_DEFECTO;
    const urlApp = lleno(env.LLM_BASE_URL) ? env.LLM_BASE_URL : '';
    if (urlApp && hostDe(urlApp) !== hostDe(urlExcel)) {
      sinKeyPorProveedor = true;                     // otro proveedor: la key de Excel no viaja a él
    } else {
      env.LLM_BASE_URL = urlApp || urlExcel;
      env.LLM_API_KEY = deExcel.LLM_API_KEY;
      if (!lleno(env.LLM_MODEL)) env.LLM_MODEL = lleno(deExcel.LLM_MODEL) ? deExcel.LLM_MODEL : modeloPorDefecto(env.LLM_BASE_URL);
      if (avanzado) for (const k of CLAVES_AVANZADO) if (lleno(deExcel[k]) && !lleno(env[k])) env[k] = deExcel[k];
      fuente = 'glm-excel';
    }
  }
  Object.defineProperty(env, 'fuenteKey', { value: fuente, enumerable: false });
  Object.defineProperty(env, 'archivoCompartido', { value: fuente === 'glm-excel' ? archivoCompartido : '', enumerable: false });
  Object.defineProperty(env, 'sinKeyPorProveedor', { value: sinKeyPorProveedor, enumerable: false });
  return env;
}
