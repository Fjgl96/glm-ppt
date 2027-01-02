// Señales para revisar textos financieros en español. No intentan inferir una causa
// ni juzgar si un cambio beneficia a la empresa.
import { apariciones } from './cifras.mjs';

const normal = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
const negacion = s => /\b(?:no|nunca|sin|jamas)\b/.test(normal(s));
const MES = /\b(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|setiembre|octubre|noviembre|diciembre)\b/;
const CONCEPTO = /\b(?:ventas?|costos?|deuda|margen|ebitda|utilidad|gastos?|ingresos?|caja|pagos?|penalidad|interes|capex|opex|activos?|pasivos?|creditos?|bonos?|prestamos?|cuotas?|facturas?|contratos?)\b/g;

// Si la frase tiene señales contrapuestas se devuelve 0. En deuda, por ejemplo,
// «mejora» no necesariamente significa «aumenta».
export function direccionDeclarada(frase, valorar = true) {
  const t = normal(frase);
  const sube = /\b(suben?|subio|subieron|crecen?|crecio|crecieron|aumentan?|aumento|aumentaron|repuntan?|repuntaron|repunto|se elevan?)\b/.test(t)
    || (valorar && /\b(mejoran?|mejoro|se recuperan?)\b/.test(t));
  const baja = /\b(caen?|cayo|cayeron|bajan?|bajaron|disminuyen?|disminuyo|disminuyeron|se contraen?|retroceden?|retrocedio|se reducen?|se redujo)\b/.test(t)
    || (valorar && /\b(empeoran?|empeoro|se deterioran?)\b/.test(t)) || /\bbajó(?![\p{L}])/iu.test(frase);
  return Number(sube) - Number(baja);
}

const MONEDAS = { 'us$': 'usd', 's/': 'pen', '€': 'eur' };
const UNIDADES = { 'por ciento': '%', veces: 'x', 'puntos basicos': 'pb', 'puntos porcentuales': 'pp', 'p.b.': 'pb' };

function registros(texto) {
  const s = String(texto || '');
  let fin = 0;
  return apariciones(s).map(n => {
    // Cortar sobre el texto original para conservar posiciones y escalas como MM.
    const antes = s.slice(Math.max(fin, n.inicio - 80), n.inicio).replace(/s\/\.\s*$/i, 'S/').split(/[;\n.!?]/).pop();
    fin = n.fin;
    const izq = normal(antes);
    const der = normal(s.slice(fin, fin + 48));
    const divisa = izq.match(/(us\$|s\/|\busd|\bpen|\beur|[$€])\s*[-−]?$/) || der.match(/^(usd|pen|eur)\b/);
    const moneda = divisa ? divisa[1] : '';
    const medida = der.match(/^(%|p\.b\.|(?:pb|puntos basicos|puntos porcentuales|pp|x|veces|dias?|mes(?:es)?|anos?|por ciento)\b)/);
    const unidad = medida ? medida[1] : '';
    const conceptos = izq.match(CONCEPTO);
    const mes = MES.exec(izq.split(',').pop()) || MES.exec(der.split(/[,.;\n\d]/)[0]);
    // Un guion entre dígitos también separa fechas e intervalos.
    const negativo = /[-−]\s*(?:us\$|s\/|usd|pen|eur|[$€])?$/.test(izq)
      && !/\d-$/.test(s.slice(Math.max(0, n.inicio - 2), n.inicio));
    return {
      clave: JSON.stringify([negativo ? -n.valor : n.valor, MONEDAS[moneda] || moneda, UNIDADES[unidad] || unidad]),
      concepto: conceptos ? conceptos[conceptos.length - 1].replace(/s$/, '') : '',
      mes: mes ? mes[1].replace('setiembre', 'septiembre') : '',
      direccion: direccionDeclarada(antes), negada: negacion(izq),
    };
  });
}

function porImporte(texto) {
  const mapa = new Map();
  for (const r of registros(texto)) {
    if (!mapa.has(r.clave)) mapa.set(r.clave, []);
    mapa.get(r.clave).push(r);
  }
  return mapa;
}

function contradice(a, b) {
  return Boolean((a.concepto && b.concepto && a.concepto !== b.concepto) ||
    (a.mes && b.mes && a.mes !== b.mes) || a.direccion * b.direccion < 0 || a.negada !== b.negada);
}

// La presencia numérica en una cita es necesaria, pero no demuestra por sí sola la respuesta.
export function sinSustento(respuesta, citas) {
  const base = porImporte(citas);
  return registros(respuesta).some(r => {
    const candidatos = base.get(r.clave);
    return !candidatos || candidatos.every(c => contradice(c, r));
  });
}

export function cambioDeSentido(original, nuevo, resumen = false) {
  if (!resumen && (negacion(original) !== negacion(nuevo) ||
      direccionDeclarada(original) * direccionDeclarada(nuevo) < 0)) return true;
  const base = porImporte(original), destino = porImporte(nuevo);
  if (!resumen && destino.size !== base.size) return true;
  for (const [clave, lista] of destino) {
    const fuente = base.get(clave);
    if (!fuente || (!resumen && fuente.length !== lista.length)) return true;
    if (fuente.length === 1 && lista.length === 1 && contradice(fuente[0], lista[0])) return true;
    // Un resumen puede omitir partidas completas. Mencionar solo parte de una
    // serie de pagos idénticos merece una advertencia, sin calcular un total.
    if (resumen && lista.length < fuente.length && fuente.some(r => r.concepto === 'pago')) return true;
  }
  return false;
}
