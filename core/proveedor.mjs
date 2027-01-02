// Lo común para hablar con un proveedor compatible con la API de OpenAI (GLM de Z.ai, DeepSeek, OpenRouter, Ollama,
// el servidor de una universidad…): validar la conexión, armar la URL y las cabeceras, leer la respuesta y traducir
// los errores a mensajes claros en español. La llamada en sí la hace cada app con su fetch y pedirConReintento.
// Corre en Node y en el navegador: sin módulos de Node ni ?. ni ??.

export var URL_POR_DEFECTO = 'https://api.z.ai/api/paas/v4';
export var MODELO_ZAI = 'glm-5.4';
var HOSTS_LOCALES = new Set(['localhost', '127.0.0.1', '[::1]', '::1']);

export function esHostLocal(host) { return HOSTS_LOCALES.has(String(host || '').toLowerCase().replace(/:\d+$/, '')); }
export function hostDe(url) { try { return new URL(url).host; } catch (e) { return ''; } }
// Origen (protocolo://host:puerto) de una URL de proveedor válida, o '' si no sirve: tiene que ser https, o http solo
// para un modelo en la misma PC. Es lo que decide a qué proveedor va una key: el host solo no basta (http y https
// del mismo host son orígenes distintos) y dos URL inválidas no son «el mismo proveedor».
export function origenProveedor(url) {
  try {
    var u = new URL(String(url == null ? '' : url).trim());
    if (!(u.protocol === 'https:' || (u.protocol === 'http:' && esHostLocal(u.hostname)))) return '';
    return u.origin;
  } catch (e) { return ''; }
}
export function esZai(url) { return /(^|\.)z\.ai$|bigmodel\.cn$/.test(hostDe(url)); }
export function esOpenRouter(url) { return /(^|\.)openrouter\.ai$/.test(hostDe(url)); }
// DeepSeek, en su API o a través de OpenRouter. Razona en alto si no se le indica otra cosa y, cuando el pedido lleva
// herramientas, exige recibir de vuelta el razonamiento de todos los turnos anteriores.
export function esDeepSeek(url, modelo) {
  return /(^|\.)deepseek\.com$/.test(hostDe(url)) || (esOpenRouter(url) && /^~?deepseek\//i.test(String(modelo || '')));
}
// Proveedores a los que se les indica cuánto razonar aunque no se haya fijado un nivel: sin indicación usan el alto o el
// máximo. OpenRouter ignora el parámetro en los modelos que no razonan.
export function recibeEsfuerzo(url) { return esZai(url) || esOpenRouter(url) || esDeepSeek(url); }
// Proveedores que piden de vuelta el razonamiento de todos los turnos con herramientas. En OpenRouter lo piden varios
// modelos (DeepSeek, Kimi, Qwen, MiniMax). Z.ai permite descartarlo, y así la entrada no crece.
export function pideRazonamiento(url) { return esOpenRouter(url) || esDeepSeek(url); }
export function urlChat(baseUrl) { return String(baseUrl || '').replace(/\/+$/, '') + '/chat/completions'; }

// Modelo por defecto cuando la configuración no trae uno: solo en Z.ai se conoce un buen valor.
export function modeloPorDefecto(baseUrl) { return esZai(baseUrl) ? MODELO_ZAI : ''; }

// Hay lo necesario para llamar: URL, modelo y key (un modelo local no pide key).
export function listo(cfg) {
  return !!(cfg && cfg.baseUrl && cfg.model && (cfg.apiKey || esHostLocal(hostDe(cfg.baseUrl))));
}

export function cabeceras(apiKey) {
  var h = { 'Content-Type': 'application/json' };
  if (apiKey) h.Authorization = 'Bearer ' + apiKey;
  return h;
}

// Valida lo que la persona escribe en «Modelo». «actual» es la configuración guardada: si la URL es del mismo
// proveedor y no pegó key, se mantiene la guardada. Lanza un Error con un mensaje para mostrar tal cual.
export function validarProveedor(input, actual) {
  var i = input || {}, a = actual || {};
  var url = String(i.baseUrl || '').trim().replace(/\/+$/, '');
  var u;
  try { u = new URL(url); } catch (e) { throw new Error('La URL del proveedor no es válida. Debe empezar con https://'); }
  if (url.length > 300 || /\s/.test(url)) throw new Error('La URL del proveedor no es válida.');
  var local = esHostLocal(u.hostname);
  if (!(u.protocol === 'https:' || (u.protocol === 'http:' && local))) throw new Error('La URL tiene que empezar con https:// (o http://localhost para un modelo en tu PC).');
  var model = String(i.model || '').trim();
  if (!/^[\w.:/@+-]{1,120}$/.test(model)) throw new Error('Escribe el nombre exacto del modelo, sin espacios (p. ej. glm-5.4).');
  var apiKey = String(i.apiKey || '').trim();
  if (apiKey && !/^[\x21-\x7e]{1,512}$/.test(apiKey)) throw new Error('La API key tiene caracteres no válidos o espacios.');
  if (!apiKey) {
    // La key guardada se mantiene solo si el proveedor es el mismo: mismo origen (protocolo, host y puerto).
    if (a.apiKey && origenProveedor(a.baseUrl) && origenProveedor(a.baseUrl) === origenProveedor(url)) apiKey = a.apiKey;
    else if (local) apiKey = 'ollama';
    else throw new Error('Pega la API key de tu proveedor.');
  }
  return { baseUrl: url, model: model, apiKey: apiKey, host: u.host };
}

// finish_reason tal como llega del proveedor va a la bitácora y a la consola: solo se aceptan los motivos conocidos de
// las API compatibles con OpenAI; cualquier otro texto se guarda como «otro», para que un proveedor no pueda meter lo
// que quiera en los logs.
var FINES = ['stop', 'length', 'tool_calls', 'content_filter', 'function_call', 'end_turn', 'max_tokens', 'eos', 'network_error', 'sensitive', 'model_context_window_exceeded'];
export function normalizarFin(fin) {
  if (fin === undefined || fin === null || fin === '') return undefined;
  var f = String(fin).toLowerCase();
  return FINES.indexOf(f) >= 0 ? f : 'otro';
}

// Mensaje para la persona según el estado HTTP del proveedor.
export function mensajeHttp(status) {
  if (status === 401 || status === 403) return 'El proveedor rechazó la key (HTTP ' + status + '). Revísala en «Modelo».';
  if (status === 404) return 'El proveedor no encontró la URL o el modelo (HTTP 404). Revisa la URL de la API y el nombre del modelo.';
  if (status === 429) return 'El proveedor está limitando las llamadas o tu saldo se acabó (HTTP 429). Espera un momento o revisa tu cuenta.';
  if (status >= 500) return 'El proveedor tuvo un problema (HTTP ' + status + '). Vuelve a intentar en un momento.';
  return 'El proveedor respondió con HTTP ' + status + '.';
}

// Mensaje para un fallo sin respuesta (red, tiempo de espera, cancelación).
export function mensajeSinRespuesta(error, baseUrl) {
  var nombre = error && error.name;
  if (nombre === 'AbortError') return 'Cancelado.';
  if (nombre === 'TimeoutError') return 'El proveedor tardó demasiado en responder.';
  return 'No se pudo conectar con el proveedor. Revisa la URL de la API y tu conexión.' +
    (esHostLocal(hostDe(baseUrl)) ? ' Si usas Ollama, revisa que esté abierto.' : '');
}

// Quita la key (o varias) de un texto antes de mostrarlo o guardarlo, y después lo acorta (primero se limpia, así un
// recorte nunca deja media key a la vista). Una key de 4 caracteres o más se reemplaza donde aparezca. Una de 1 a 3
// se reemplaza cuando no está pegada a letras, números o «_» (antes de un punto o un guion también se tapa); dentro de
// otra palabra se deja, porque reemplazar «k» en «unknown» rompería el mensaje y no revela nada. También tapa lo que
// venga después de «Bearer», «api_key=», «token:», «password» o «authorization».
function escaparRe(t) { return t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
export function sinSecreto(texto, secretos, largo) {
  var t = String(texto == null ? '' : texto);
  // Sin repetidas y de la más larga a la más corta: si una key es el comienzo de otra (al rotarla), primero se tapa la
  // larga entera; al revés quedaría su final a la vista.
  var lista = (Array.isArray(secretos) ? secretos : [secretos]).map(function (k) { return k == null ? '' : String(k); })
    .filter(function (k, i, todas) { return k && todas.indexOf(k) === i; })
    .sort(function (a, b) { return b.length - a.length; });
  for (var i = 0; i < lista.length; i++) {
    var k = lista[i];
    if (!k || t.indexOf(k) < 0) continue;
    if (k.length >= 4) t = t.split(k).join('…');
    else t = t.replace(new RegExp('(^|[^A-Za-z0-9_])' + escaparRe(k) + '(?=$|[^A-Za-z0-9_])', 'g'), '$1…');
  }
  t = t.replace(/Bearer\s+[\x21-\x7e]+/gi, 'Bearer …')
    .replace(/((?:api[_-]?key|x-api-key|token|authorization|password|secret)["']?\s*[:=]\s*["']?)[^\s"',;}]+/gi, '$1…')
    .replace(/\s+/g, ' ').trim();
  var max = largo || 240;
  return t.length > max ? t.slice(0, max) + '…' : t;
}

// Lee una respuesta de /chat/completions sin streaming: { contenido, razonamiento, fin, usage, herramientas }.
export function leerEleccion(j) {
  var c = j && Array.isArray(j.choices) && j.choices[0] ? j.choices[0] : {};
  var m = c.message || {};
  return {
    contenido: typeof m.content === 'string' ? m.content : '',
    razonamiento: typeof m.reasoning_content === 'string' ? m.reasoning_content : (typeof m.reasoning === 'string' ? m.reasoning : ''),
    herramientas: Array.isArray(m.tool_calls) ? m.tool_calls : [],
    fin: c.finish_reason || '',
    usage: (j && j.usage) || null,
  };
}

// Campos del cuerpo para temperatura, máximo de salida y esfuerzo de razonamiento, según el proveedor.
// OpenRouter pide reasoning.effort; los demás, reasoning_effort. Un valor vacío no se manda.
export var ESFUERZOS = ['none', 'minimal', 'low', 'medium', 'high', 'xhigh', 'max'];
export function camposAvanzados(baseUrl, av) {
  var a = av || {}, out = {};
  var t = a.temperatura === '' || a.temperatura == null ? NaN : Number(a.temperatura);
  if (Number.isFinite(t) && t >= 0 && t <= 2) out.temperature = t;
  var mx = a.maxTokens === '' || a.maxTokens == null ? NaN : Number(a.maxTokens);
  if (Number.isInteger(mx) && mx > 0) out.max_tokens = mx;
  if (a.esfuerzo && ESFUERZOS.indexOf(a.esfuerzo) >= 0) {
    if (esOpenRouter(baseUrl)) out.reasoning = { effort: a.esfuerzo };
    else out.reasoning_effort = a.esfuerzo;
  }
  return out;
}
