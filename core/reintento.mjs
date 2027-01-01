// Reintento ante límites y caídas del proveedor. Es el que tenían, copiado, los servidores de Excel, PowerPoint y Word
// y la extensión del navegador; el de Excel y PowerPoint era el más completo (corta la espera con Detener).
//
// 429 y 5xx, o un fallo de red, se reintentan hasta 2 veces más, esperando lo que pida Retry-After (máximo 20 s)
// o 1 s y luego 3 s. Un 4xx distinto de 429 no se reintenta: no se arregla solo. Una cancelación no se reintenta.
// Corre en Node y en el navegador: sin módulos de Node ni ?. ni ??.

export var REINTENTABLES = new Set([429, 500, 502, 503, 504]);
export var ESPERA_MAXIMA_S = 20;

function cancelado(error) { return !!error && (error.name === 'AbortError' || error.name === 'TimeoutError'); }
function dormir(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

// Cuántos milisegundos esperar antes del intento i + 1. «retryAfter» es el valor de la cabecera, en segundos.
export function esperaPara(intento, retryAfter) {
  var pide = Number(retryAfter);
  if (Number.isFinite(pide) && pide > 0) return Math.min(pide, ESPERA_MAXIMA_S) * 1000;
  return intento === 1 ? 1000 : 3000;
}

// pedir: función que devuelve una Response (fetch). Opciones: esperar(ms) (para pruebas), intentos (3 en total),
// alReintentar({ intento, motivo }) para la bitácora, signal para cortar la espera si la persona pulsa Detener.
export async function pedirConReintento(pedir, opciones) {
  var o = opciones || {};
  var esperar = o.esperar || dormir, intentos = o.intentos || 3, alReintentar = o.alReintentar, signal = o.signal;
  for (var i = 1; ; i++) {
    var r;
    try { r = await pedir(); }
    catch (error) {
      if (i >= intentos || (signal && signal.aborted) || cancelado(error)) throw error;
      if (alReintentar) alReintentar({ intento: i, motivo: 'red' });
      await esperar(esperaPara(i));
      continue;
    }
    if (!REINTENTABLES.has(r.status) || i >= intentos || (signal && signal.aborted)) return r;
    var retryAfter = r.headers && typeof r.headers.get === 'function' ? r.headers.get('retry-after') : null;
    try { if (r.body && typeof r.body.cancel === 'function') await r.body.cancel(); } catch (e) { /* sin cuerpo */ }
    if (alReintentar) alReintentar({ intento: i, motivo: 'http ' + r.status });
    await esperar(esperaPara(i, retryAfter));
    if (signal && signal.aborted) { var e2 = new Error('Detenido por el usuario'); e2.name = 'AbortError'; throw e2; }
  }
}
