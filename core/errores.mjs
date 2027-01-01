// Errores: qué se le muestra a la persona y qué se guarda para diagnóstico, siempre sin la key.
// Cada app pasa por aquí cualquier error antes de mandarlo al panel, a la consola o a la bitácora.
// Corre en Node y en el navegador: sin módulos de Node ni ?. ni ??.
import { sinSecreto, mensajeHttp, mensajeSinRespuesta } from './proveedor.mjs';

// Texto seguro para el panel: si el error trae un estado HTTP del proveedor, el mensaje sale de ese estado y nunca
// del cuerpo que mandó el proveedor. Si no, se usa el mensaje del error, limpio y corto.
export function errorPublico(error, opciones) {
  var o = opciones || {};
  var e = error || {};
  if (typeof e.status === 'number' && e.status >= 400) return mensajeHttp(e.status);
  if (e.name === 'AbortError' || e.name === 'TimeoutError' || /fetch failed|ECONNREFUSED|ENOTFOUND|network/i.test(String(e.message || ''))) return mensajeSinRespuesta(e, o.baseUrl);
  return sinSecreto(e.message || String(error || 'Error desconocido'), o.secretos, o.largo || 200);
}

// Texto para la bitácora o la consola: nombre, mensaje y unas líneas del stack, limpios. Nunca el cuerpo completo.
export function errorDiagnostico(error, opciones) {
  var o = opciones || {};
  var e = error || {};
  var partes = [];
  if (e.name && e.name !== 'Error') partes.push(e.name);
  partes.push(e.message || String(error || ''));
  if (o.stack !== false && typeof e.stack === 'string') partes.push(e.stack.split('\n').slice(1, 4).join(' | '));
  return sinSecreto(partes.join(': '), o.secretos, o.largo || 800);
}
