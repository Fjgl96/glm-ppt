// Cifras: cada número de un texto se lee como VALOR, con su formato regional y su escala, y se compara por valor.
// «1,2 millones», «1.2 millones» y «1.200.000» son la misma cifra; «2,500» y «25», o «10 %» y «1 %», no.
// Sirve para revisar que un texto reescrito o resumido no pierda, cambie ni invente cifras.
// Es la regla que ya usaban Yupana para Word (acciones.mjs) y para el navegador (lib/cifras.js), ahora en un solo lugar.
// Corre en Node y en el navegador: sin módulos de Node ni ?. ni ?? (regla de los archivos que corren en Office).

var ESCALAS = [
  [/^mil\s+millones\b/i, 1e9], [/^(?:millones|mill[oó]n)\b/i, 1e6], [/^(?:MM|M)(?![\p{L}\d])/u, 1e6],
  [/^(?:miles|mil)\b/i, 1e3], [/^[kK](?![\p{L}\d])/u, 1e3], [/^bn\b/i, 1e9],
];
var NUMERO = /\d+(?:[.,\u00a0]\d+)*/g;

// Valor de una secuencia de dígitos con separadores. Con los dos separadores, el último es el decimal. Con uno solo:
// salvo con cero inicial, si se repite o lo siguen exactamente 3 dígitos es de miles (1.200 o 1,200 = 1200); si no, es el decimal (1,25 = 1.25).
export function valorNumero(s) {
  var t = String(s).replace(/\u00a0/g, ' ');
  var seps = t.match(/[.,]/g) || [];
  var entero = t, decimal = '';
  if (seps.length) {
    var ultimo = Math.max(t.lastIndexOf('.'), t.lastIndexOf(','));
    var unico = new Set(seps).size === 1;
    var miles = !/^0[.,]\d+$/.test(t) && unico && (seps.length > 1 || /^\d{3}$/.test(t.slice(ultimo + 1)));
    if (!miles) { entero = t.slice(0, ultimo); decimal = t.slice(ultimo + 1); }
  }
  return Number(entero.replace(/\D/g, '') + (decimal ? '.' + decimal.replace(/\D/g, '') : ''));
}

// Conserva repeticiones y posiciones para comparar el contexto de cada importe.
export function apariciones(t) {
  var s = String(t == null ? '' : t), out = [];
  var re = new RegExp(NUMERO.source, 'g'), m;
  while ((m = re.exec(s))) {
    // «2026 100» son dos cifras: solo el espacio duro (\u00a0) separa miles.
    var crudo = m[0].replace(/[.,\u00a0]+$/, '');
    var resto = s.slice(m.index + crudo.length).replace(/^[\s\u00a0]+/, '');
    var base = valorNumero(crudo);
    var valor = base, texto = crudo;
    for (var i = 0; i < ESCALAS.length; i++) {
      var e = ESCALAS[i][0].exec(resto);
      if (e) { valor *= ESCALAS[i][1]; texto += ' ' + e[0]; break; }
    }
    if (!Number.isFinite(valor)) continue;
    var clave = Number(valor.toPrecision(12));
    out.push({ texto: texto, valor: clave, base: Number(base.toPrecision(12)), inicio: m.index, fin: m.index + crudo.length });
  }
  return out;
}

// Lista de cifras del texto: { texto, valor, base }, sin repetir valores. «texto» es como se ve (con su escala), para
// los avisos; «base» es el número sin la escala (4,8 en «4,8 millones»), para los bancos de escenarios.
export function numeros(t) {
  var vistos = new Set(), out = [];
  for (const cifra of apariciones(t)) {
    if (vistos.has(cifra.valor)) continue;
    vistos.add(cifra.valor);
    out.push({ texto: cifra.texto, valor: cifra.valor, base: cifra.base });
  }
  return out;
}

// Las cifras como se ven en el texto, sin repetir valores.
export function cifras(t) { return numeros(t).map(function (n) { return n.texto; }); }

// Cifras de «origen» cuyo valor no aparece en «destino». Para «se perdió una cifra» se llama (original, nuevo);
// para «apareció una cifra que no estaba» se llama (nuevo, original).
export function faltantes(origen, destino) {
  var hay = new Set(numeros(destino).map(function (n) { return n.valor; }));
  return numeros(origen).filter(function (n) { return !hay.has(n.valor); }).map(function (n) { return n.texto; });
}

// Resumen de las dos direcciones a la vez: { perdidas, nuevas }.
export function compararCifras(original, nuevo) {
  return { perdidas: faltantes(original, nuevo), nuevas: faltantes(nuevo, original) };
}
