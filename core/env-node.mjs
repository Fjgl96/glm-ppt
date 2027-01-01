// Configuración en Node: leer y escribir el .env, y decidir de dónde sale la key de cada app.
// Solo para los servidores locales (usa node:fs y node:path).
//
// Orden, el que ya seguían Word y PowerPoint: las variables de entorno mandan; luego el .env de la carpeta de la app;
// y si ahí no hay key, el .env de Yupana para Excel (carpeta hermana ../glm-excel, o la carpeta de arriba si la app
// vive dentro de glm-excel). Así todos usan la misma key sin copiarla. La key nunca sale del servidor.
import fs from 'node:fs';
import path from 'node:path';
import { parseEnv, actualizarEnv } from './env.mjs';
import { URL_POR_DEFECTO, modeloPorDefecto } from './proveedor.mjs';

// Claves de la sección «Avanzado» del panel de Excel que también valen en las demás apps.
export const CLAVES_AVANZADO = ['LLM_TEMPERATURE', 'LLM_MAX_TOKENS', 'LLM_REASONING_EFFORT', 'LLM_SEND_EFFORT'];

export function leerEnv(archivo) {
  try { return fs.existsSync(archivo) ? parseEnv(fs.readFileSync(archivo, 'utf8')) : {}; }
  catch { return {}; }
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

// Junta la configuración de una app. Devuelve las variables, con «fuenteKey» ('propio', 'glm-excel' o '') y
// «archivoCompartido» como propiedades no enumerables (para la bitácora de inicio, nunca la key).
// Opciones: raiz (carpeta de la app), entorno (process.env), compartir (false en Yupana para Excel), avanzado
// (false si la app no usa la sección Avanzado de Excel), puertoExcel (true para copiar PORT como EXCEL_PORT).
export function cargarEntorno({ raiz, entorno = process.env, compartir = true, avanzado = true, puertoExcel = false } = {}) {
  const propio = leerEnv(path.join(raiz, '.env'));
  const archivoCompartido = compartir ? envDeExcel(raiz) : '';
  const deExcel = archivoCompartido ? leerEnv(archivoCompartido) : {};
  const base = {};
  if (puertoExcel && deExcel.PORT) base.EXCEL_PORT = deExcel.PORT;
  let fuente = propio.LLM_API_KEY || entorno.LLM_API_KEY ? 'propio' : '';
  if (!fuente && deExcel.LLM_API_KEY) {
    const url = deExcel.LLM_BASE_URL || URL_POR_DEFECTO;
    Object.assign(base, { LLM_BASE_URL: url, LLM_API_KEY: deExcel.LLM_API_KEY, LLM_MODEL: deExcel.LLM_MODEL || modeloPorDefecto(url) });
    if (avanzado) for (const k of CLAVES_AVANZADO) if (deExcel[k] !== undefined && deExcel[k] !== '') base[k] = deExcel[k];
    fuente = 'glm-excel';
  }
  const env = { ...base, ...propio, ...entorno };
  Object.defineProperty(env, 'fuenteKey', { value: fuente, enumerable: false });
  Object.defineProperty(env, 'archivoCompartido', { value: fuente === 'glm-excel' ? archivoCompartido : '', enumerable: false });
  return env;
}
