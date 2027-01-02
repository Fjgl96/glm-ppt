// Lectura del archivo .env como texto, sin tocar el disco (el disco está en env-node.mjs).
// Corre en Node y en el navegador: sin módulos de Node ni ?. ni ??.

// Convierte el texto de un .env en un objeto. Acepta la marca BOM que pone el Bloc de notas, comentarios con #,
// líneas vacías, «export CLAVE=valor» y valores entre comillas simples o dobles.
export function parseEnv(texto) {
  var out = {};
  var lineas = String(texto == null ? '' : texto).replace(/^\uFEFF/, '').split(/\r?\n/);
  for (var i = 0; i < lineas.length; i++) {
    var linea = lineas[i].trim();
    if (!linea || linea.charAt(0) === '#') continue;
    var m = /^(?:export\s+)?([\w.]+)\s*=\s*(.*)$/.exec(linea);
    if (!m) continue;
    var v = m[2].trim();
    if (v.length >= 2 && (v.charAt(0) === '"' || v.charAt(0) === "'") && v.charAt(v.length - 1) === v.charAt(0)) v = v.slice(1, -1);
    out[m[1]] = v;
  }
  return out;
}

// Cambia o agrega claves en el texto de un .env y deja igual el resto (comentarios, orden y fin de línea).
// Si una clave aparece varias veces, queda una sola línea, en el lugar de la última.
// Un valor con salto de línea se rechaza, para que nadie pueda colar otra clave.
export function actualizarEnv(texto, cambios) {
  var base = String(texto == null ? '' : texto);
  var bom = base.charAt(0) === '\uFEFF' ? '\uFEFF' : '';
  base = base.replace(/^\uFEFF/, '');
  var eol = base.indexOf('\r\n') >= 0 ? '\r\n' : '\n';
  var lineas = base ? base.split(/\r?\n/) : [];
  var claves = Object.keys(cambios || {});
  for (var c = 0; c < claves.length; c++) {
    var k = claves[c], v = String(cambios[k]);
    if (!/^[\w.]+$/.test(k)) throw new Error('Clave no válida: ' + k);
    if (/[\r\n]/.test(v)) throw new Error('Valor no válido para ' + k);
    var re = new RegExp('^\\s*(?:export\\s+)?' + k.replace(/\./g, '\\.') + '\\s*=');
    // parseEnv se queda con la ÚLTIMA aparición: se cambia esa y se quitan las anteriores, para que leer después
    // de guardar devuelva justo lo guardado.
    var idx = -1;
    for (var i = lineas.length - 1; i >= 0; i--) if (re.test(lineas[i])) { if (idx < 0) idx = i; else { lineas.splice(i, 1); idx--; } }
    if (idx >= 0) lineas[idx] = k + '=' + v;
    else if (lineas.length && lineas[lineas.length - 1] === '') lineas.splice(lineas.length - 1, 0, k + '=' + v);
    else lineas.push(k + '=' + v);
  }
  var out = lineas.join(eol);
  if (out.slice(-eol.length) !== eol) out += eol;
  return bom + out;
}
