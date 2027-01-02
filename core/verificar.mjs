// Comprueba que la carpeta core/ de una app es una copia sin tocar de yupana-core.
// Se copia a cada app como core/verificar.mjs. Uso, desde la carpeta de la app:
//   node core/verificar.mjs                              las huellas de core/VERSION.json coinciden con los archivos
//   node core/verificar.mjs --contra ../yupana-core      además, el inventario y cada archivo (este verificador
//                                                        incluido) son iguales a los de esa copia de yupana-core
//   node ../yupana-core/scripts/verificar.mjs core --contra ../yupana-core   lo mismo, con el verificador del core
//                                                        (es lo que hace la CI: no depende del que trae la app)
// Sale con código 1 y dice qué no cuadra. No depende de nada más que Node.
//
//   node ../yupana-core/scripts/verificar.mjs core --contra ../yupana-core --procedencia
//                                                        además, el commit que declara VERSION.json existe en ese
//                                                        repositorio de yupana-core y la copia es igual a ese commit
//                                                        (necesita el historial de git: en la CI, fetch-depth 0)
//
// Sin --contra solo protege contra ediciones accidentales: alguien que edite un archivo Y su huella pasa. Con --contra
// se compara con el core de al lado; con --procedencia, también con el commit declarado, así un VERSION.json con un
// commit inventado o de otra versión no pasa.
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { execFileSync } from 'node:child_process';

export const SOLO_NODE = ['env-node.mjs', 'bitacora.mjs', 'llavero-node.mjs', 'config-node.mjs'];
// Diseño y guiones de los paneles de Office: se copian tal cual a las apps de Node (el navegador no los usa).
export const PANEL = ['panel.css', 'panel-config.js', 'panel-chat.js'];
const normal = (t) => String(t).replace(/\r\n/g, '\n');
const huella = (t) => crypto.createHash('sha256').update(normal(t)).digest('hex');
// La copia del navegador termina en .js: se compara con el original pasando sus import a .js.
const aJs = (texto) => String(texto).replace(/(from\s+['"]\.\/[\w-]+)\.mjs(['"])/g, '$1.js$2');
const esModulo = (f) => /\.(?:m?js|css)$/.test(f) && f !== 'verificar.mjs';

// Los archivos que debe tener una copia, según el yupana-core original.
export function inventarioEsperado(contra, navegador) {
  return fs.readdirSync(path.join(contra, 'src')).filter((f) => f.endsWith('.mjs') && !(navegador && SOLO_NODE.includes(f)))
    .map((f) => (navegador ? f.replace(/\.mjs$/, '.js') : f)).concat(navegador ? [] : PANEL).sort();
}

export function verificar(carpetaCore, { contra = '', procedencia = false } = {}) {
  const problemas = [];
  let info;
  try { info = JSON.parse(fs.readFileSync(path.join(carpetaCore, 'VERSION.json'), 'utf8')); }
  catch { return { ok: false, problemas: ['falta core/VERSION.json o no se puede leer'], version: '', commit: '' }; }
  const registrados = Object.keys(info.archivos || {}).sort();
  const presentes = fs.readdirSync(carpetaCore).filter(esModulo).sort();
  for (const f of registrados) {
    const ruta = path.join(carpetaCore, f);
    if (!fs.existsSync(ruta)) { problemas.push(`falta ${f}`); continue; }
    if (huella(fs.readFileSync(ruta, 'utf8')) !== info.archivos[f]) problemas.push(`${f} se editó a mano`);
  }
  for (const f of presentes) if (!registrados.includes(f)) problemas.push(`${f} no es parte de yupana-core`);
  if (!!info.navegador !== registrados.some((f) => f.endsWith('.js') && !PANEL.includes(f))) problemas.push('VERSION.json dice otra modalidad (navegador o Node) que la de sus archivos');
  if (contra) {
    const esperados = inventarioEsperado(contra, !!info.navegador);
    for (const f of esperados) if (!registrados.includes(f)) problemas.push(`${f} falta en la copia (está en yupana-core)`);
    for (const f of registrados) {
      if (!esperados.includes(f)) { problemas.push(`${f} ya no existe en yupana-core`); continue; }
      const js = f.endsWith('.js') && !PANEL.includes(f);
      let texto = fs.readFileSync(path.join(contra, 'src', js ? f.replace(/\.js$/, '.mjs') : f), 'utf8');
      if (js) texto = aJs(texto);
      const copia = path.join(carpetaCore, f);
      if (fs.existsSync(copia) && normal(texto) !== normal(fs.readFileSync(copia, 'utf8'))) problemas.push(`${f} es distinto del de yupana-core`);
    }
    const verificadorCopia = path.join(carpetaCore, 'verificar.mjs');
    if (!fs.existsSync(verificadorCopia)) problemas.push('falta verificar.mjs');
    else if (normal(fs.readFileSync(verificadorCopia, 'utf8')) !== normal(fs.readFileSync(path.join(contra, 'scripts', 'verificar.mjs'), 'utf8'))) problemas.push('verificar.mjs es distinto del de yupana-core');
    try {
      const versionCore = JSON.parse(fs.readFileSync(path.join(contra, 'package.json'), 'utf8')).version;
      if (versionCore !== info.version) problemas.push(`VERSION.json dice ${info.version} y yupana-core está en ${versionCore}`);
    } catch { problemas.push('no pude leer la versión de yupana-core'); }
  }
  if (contra && procedencia) problemas.push(...revisarProcedencia(carpetaCore, contra, info));
  return { ok: problemas.length === 0, problemas, version: info.version, commit: info.commit };
}

// El commit declarado existe en el repositorio de yupana-core y, en ese commit, cada archivo, el verificador y la versión
// son los de la copia.
export function revisarProcedencia(carpetaCore, contra, info) {
  const commit = String(info.commit || '');
  if (!/^[0-9a-f]{7,40}$/.test(commit)) return [`VERSION.json no declara un commit válido («${commit}»)`];
  const git = (...a) => execFileSync('git', ['-C', contra, ...a], { encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'] });
  try { git('cat-file', '-e', commit + '^{commit}'); }
  catch { return [`el commit ${commit} no existe en ${contra} (¿falta el historial? en la CI usa fetch-depth 0)`]; }
  const problemas = [];
  for (const f of Object.keys(info.archivos || {})) {
    const js = f.endsWith('.js') && !PANEL.includes(f);
    let original;
    try { original = git('show', `${commit}:src/${js ? f.replace(/\.js$/, '.mjs') : f}`); }
    catch { problemas.push(`${f} no existe en el commit ${commit}`); continue; }
    if (js) original = aJs(original);
    const copia = path.join(carpetaCore, f);
    if (fs.existsSync(copia) && normal(original) !== normal(fs.readFileSync(copia, 'utf8'))) problemas.push(`${f} no es el del commit ${commit}`);
  }
  try {
    if (normal(git('show', `${commit}:scripts/verificar.mjs`)) !== normal(fs.readFileSync(path.join(carpetaCore, 'verificar.mjs'), 'utf8'))) problemas.push(`verificar.mjs no es el del commit ${commit}`);
    if (JSON.parse(git('show', `${commit}:package.json`)).version !== info.version) problemas.push(`la versión no es la del commit ${commit}`);
  } catch { problemas.push(`no pude leer el commit ${commit}`); }
  return problemas;
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const i = args.indexOf('--contra');
  const contra = i >= 0 ? path.resolve(args[i + 1] || '') : '';
  const libres = args.filter((a, j) => !a.startsWith('--') && !(i >= 0 && j === i + 1));
  const carpeta = libres[0] ? path.resolve(libres[0]) : path.dirname(fileURLToPath(import.meta.url));
  const r = verificar(carpeta, { contra, procedencia: args.includes('--procedencia') });
  if (r.ok) console.log(`${carpeta} es una copia sin tocar de yupana-core ${r.version}${contra ? ', igual a ' + contra : ''}.`);
  else { console.error(`${carpeta} no cuadra con yupana-core:\n- ` + r.problemas.join('\n- ') + '\nVuelve a copiar con node scripts/sincronizar.mjs en yupana-core.'); process.exit(1); }
}
