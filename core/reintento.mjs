// Reintento ante límites y caídas del proveedor. Es el que tenían, copiado, los servidores de Excel, PowerPoint y Word
// y la extensión del navegador; el de Excel y PowerPoint era el más completo (corta la espera con Detener).
//
// 429 y 5xx, o un fallo de red, se reintentan hasta 2 veces más, esperando lo que pida Retry-After (máximo 20 s)
// o 1 s y luego 3 s. Un 4xx distinto de 429 no se reintenta: no se arregla solo. Una cancelación no se reintenta.
// Corre en Node y en el navegador: sin módulos de Node ni ?. ni ??.

export var REINTENTABLES = new Set([429, 500, 502, 503, 504]);
export var ESPERA_MAXIMA_S = 20;

function cancelado(error) { return !!error && (error.name === 'AbortError' || error.name === 'TimeoutError'); }
// El error de una señal que se activó: si fue por tiempo (AbortSignal.timeout), un TimeoutError, para que la app diga
// «tardó demasiado» y no «cancelado»; si no, un AbortError (Detener).
function abortado(signal) {
  var r = signal && signal.reason;
  if (r && r.name === 'TimeoutError') { var t = new Error('Se agotó el tiempo de espera'); t.name = 'TimeoutError'; return t; }
  var e = new Error('Detenido por el usuario'); e.name = 'AbortError'; return e;
}

// Espera cancelable: si la señal se activa, termina en el acto (no espera los 20 s).
export function dormir(ms, signal) {
  return new Promise(function (resolver, rechazar) {
    if (signal && signal.aborted) { rechazar(abortado(signal)); return; }
    var alAbortar = function () { clearTimeout(id); rechazar(abortado(signal)); };
    var id = setTimeout(function () { if (signal) signal.removeEventListener('abort', alAbortar); resolver(); }, ms);
    if (signal) signal.addEventListener('abort', alAbortar, { once: true });
  });
}

// Cuántos milisegundos esperar antes del intento i + 1. «retryAfter» es el valor de la cabecera, en segundos.
export function esperaPara(intento, retryAfter) {
  var pide = Number(retryAfter);
  if (Number.isFinite(pide) && pide > 0) return Math.min(pide, ESPERA_MAXIMA_S) * 1000;
  return intento === 1 ? 1000 : 3000;
}

// pedir: función que devuelve una Response (fetch). Opciones: esperar(ms, signal) (para pruebas), intentos (3 en total;
// 0 o 1 hacen un solo intento, como antes), alReintentar({ intento, motivo }) para la bitácora, y signal: si la
// persona pulsa Detener, la espera termina en el acto y no se hace otro intento.
export async function pedirConReintento(pedir, opciones) {
  var o = opciones || {};
  var esperar = o.esperar || dormir, alReintentar = o.alReintentar, signal = o.signal;
  var intentos = o.intentos === undefined || o.intentos === null ? 3 : Number(o.intentos);
  for (var i = 1; ; i++) {
    if (signal && signal.aborted) throw abortado(signal);
    var r;
    try { r = await pedir(); }
    catch (error) {
      if (i >= intentos || (signal && signal.aborted) || cancelado(error)) throw error;
      if (alReintentar) alReintentar({ intento: i, motivo: 'red' });
      await esperar(esperaPara(i), signal);
      continue;
    }
    if (!REINTENTABLES.has(r.status) || i >= intentos || (signal && signal.aborted)) return r;
    var retryAfter = r.headers && typeof r.headers.get === 'function' ? r.headers.get('retry-after') : null;
    try { if (r.body && typeof r.body.cancel === 'function') await r.body.cancel(); } catch (e) { /* sin cuerpo */ }
    if (alReintentar) alReintentar({ intento: i, motivo: 'http ' + r.status });
    await esperar(esperaPara(i, retryAfter), signal);
  }
}
