// Comprueba que la carpeta core/ de una app es una copia sin tocar de yupana-core.
// Se copia a cada app como core/verificar.mjs. Uso, desde la carpeta de la app:
//   node core/verificar.mjs                       las huellas de core/VERSION.json coinciden con los archivos
//   node core/verificar.mjs --contra ../yupana-core   además, cada archivo es igual al de yupana-core
// Sale con código 1 y dice qué archivo no cuadra. No depende de nada más que Node.
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const normal = (t) => String(t).replace(/\r\n/g, '\n');
const huella = (t) => crypto.createHash('sha256').update(normal(t)).digest('hex');
// La copia del navegador termina en .js: se compara con el original pasando sus import a .js.
const aJs = (texto) => String(texto).replace(/(from\s+['"]\.\/[\w-]+)\.mjs(['"])/g, '$1.js$2');

export function verificar(carpetaCore, { contra = '' } = {}) {
  const problemas = [];
  const info = JSON.parse(fs.readFileSync(path.join(carpetaCore, 'VERSION.json'), 'utf8'));
  const esperados = Object.keys(info.archivos || {});
  for (const f of esperados) {
    const ruta = path.join(carpetaCore, f);
    if (!fs.existsSync(ruta)) { problemas.push(`falta ${f}`); continue; }
    if (huella(fs.readFileSync(ruta, 'utf8')) !== info.archivos[f]) problemas.push(`${f} se editó a mano`);
  }
  for (const f of fs.readdirSync(carpetaCore)) if (/\.m?js$/.test(f) && f !== 'verificar.mjs' && !esperados.includes(f)) problemas.push(`${f} no es parte de yupana-core`);
  if (contra) {
    for (const f of esperados) {
      const js = f.endsWith('.js');
      const original = path.join(contra, 'src', js ? f.replace(/\.js$/, '.mjs') : f);
      if (!fs.existsSync(original)) { problemas.push(`${f} ya no existe en yupana-core`); continue; }
      let texto = fs.readFileSync(original, 'utf8');
      if (js) texto = aJs(texto);
      if (normal(texto) !== normal(fs.readFileSync(path.join(carpetaCore, f), 'utf8'))) problemas.push(`${f} es distinto del de yupana-core`);
    }
  }
  return { ok: problemas.length === 0, problemas, version: info.version, commit: info.commit };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const i = args.indexOf('--contra');
  const contra = i >= 0 ? path.resolve(args[i + 1] || '') : '';
  const r = verificar(path.dirname(fileURLToPath(import.meta.url)), { contra });
  if (r.ok) console.log(`core/ es una copia sin tocar de yupana-core ${r.version}${contra ? ', igual a ' + contra : ''}.`);
  else { console.error('core/ no cuadra con yupana-core:\n- ' + r.problemas.join('\n- ') + '\nVuelve a copiar con node scripts/sincronizar.mjs en yupana-core.'); process.exit(1); }
}
