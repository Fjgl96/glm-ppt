const el = id => document.getElementById(id);
// Mensaje bajo el botón: normal, «trabajando» (con spinner) o «mal» (error con borde rojo).
const statusText = (message, clase = '') => { el('status').textContent = message; el('status').className = clase; };
// Ayuda según el error, con el mismo criterio que Yupana para Excel.
function ayudaPara(msg) {
  if (/Failed to fetch|NetworkError|Load failed/i.test(msg)) return 'El servidor local no responde. Abre «Abrir-GLM-PowerPoint.cmd» (o ejecuta npm start en esta carpeta) y pulsa Reintentar.';
  if (/LLM_API_KEY|\b40[13]\b|api[ _-]?key|unauthori|authenticat/i.test(msg)) return 'Revisa la key en el botón del modelo, abajo.';
  if (/\b429\b|rate|quota|insufficient|balance|saldo|cuota/i.test(msg)) return 'El proveedor limitó las llamadas o no hay saldo. Espera un momento o revisa tu cuenta.';
  if (/formato esperado/i.test(msg)) return 'Suele pasar con modelos pequeños: prueba de nuevo o cambia de modelo en el botón de abajo.';
  if (/model/i.test(msg) && /not|exist|invalid|no existe/i.test(msg)) return 'Revisa el modelo en el botón de abajo: tiene que ser el nombre exacto que da tu proveedor.';
  return '';
}
const mostrarError = (prefijo, msg) => { const ayuda = ayudaPara(msg); statusText(prefijo + msg + (ayuda ? ' ' + ayuda : ''), 'mal'); };
// Bitácora: eventos del panel al servidor (logs/glm-ppt-AAAA-MM-DD.jsonl). Ver AGENTS.md.
const panelId = 'p' + Math.random().toString(36).slice(2, 10);
const cola = [];
let timer = null;
function bitacora(tipo, datos = {}) {
  cola.push({ tipo, ts: new Date().toISOString(), panel: panelId, ...datos });
  if (cola.length > 200) cola.shift();
  if (!timer) timer = setTimeout(vaciar, 1500);
}
function vaciar(alCerrar) {
  clearTimeout(timer); timer = null;
  if (!cola.length) return;
  const body = JSON.stringify({ eventos: cola.splice(0) });
  try {
    if (alCerrar && navigator.sendBeacon) navigator.sendBeacon('/api/log', new Blob([body], { type: 'application/json' }));
    else fetch('/api/log', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body, keepalive: true }).catch(() => {});
  } catch { /* sin servidor */ }
}
const textoError = e => String(e?.message || e?.reason?.message || e || '').slice(0, 500);
addEventListener('error', e => bitacora('error_panel', { nivel: 'error', error: textoError(e), donde: (e.filename || '').split('/').pop() + ':' + (e.lineno || '') }));
addEventListener('unhandledrejection', e => bitacora('error_panel', { nivel: 'error', error: textoError(e.reason) }));
addEventListener('pagehide', () => vaciar(true));
let soportado = false;
let deck = null;
let pagina = 0;
let ocupado = false;
let paqueteExcel = null;
let controlador = null;
let ultimo = null;        // { accion, ... }: el resultado que se está revisando
let historial = [];       // turnos anteriores: { rol: 'usuario' | 'asistente', texto }
let laminas = [];         // borrador de diapositivas sueltas: [{ title, bullets }]
let lamina = 0;
const SIN_HILO = { usuario() {}, archivar() {}, nota() {}, quitarUltimo() {}, limpiar() {}, bajar() {} };
const hilo = () => globalThis.YupanaHilo || SIN_HILO;
// Estado del servidor local y del modelo en la cabecera, como en Yupana para Excel.
async function verSalud() {
  const e = el('estado');
  try {
    const r = await fetch('/api/salud', { cache: 'no-store' });
    const j = await r.json();
    proveedorActual = j.proveedor || '';
    if (globalThis.yupanaSalud) globalThis.yupanaSalud(j);
    if (j.key) { e.textContent = (j.modelo || 'modelo') + (j.proveedor ? ' · ' + j.proveedor : ''); e.className = 'estado ok'; }
    else { e.textContent = 'falta conectar tu modelo'; e.className = 'estado mal'; }
    e.title = 'Yupana para PowerPoint' + (j.version ? ' v' + j.version : '');
    return true;
  } catch {
    e.textContent = 'servidor local apagado: ábrelo con Abrir-GLM-PowerPoint.cmd'; e.className = 'estado mal';
    return false;
  }
}
// Lo conversado con un proveedor no se reenvía a otro: si cambió desde el último pedido, el hilo que recibe empieza de nuevo.
// Cada turno lleva el proveedor con el que se conversó (de), y solo se envían los del proveedor actual: vale también al
// reintentar después de un error o de cancelar.
let proveedorActual = '';
async function turnosPropios(todos) {
  if (!(await verSalud())) throw Error('no pude comprobar qué proveedor está conectado, así que no envié nada. Revisa que Yupana siga abierta.');
  const propios = todos.filter(t => t.de === proveedorActual), otro = todos.find(t => t.de !== proveedorActual);
  if (otro) hilo().nota('Ahora respondes con ' + proveedorActual + ': no recibe lo conversado con ' + otro.de);
  return propios;
}
const sinMarca = turnos => turnos.map(({ rol, texto }) => ({ rol, texto }));

Office.onReady(info => {
  soportado = info.host === Office.HostType.PowerPoint && Office.context.requirements.isSetSupported('PowerPointApi', '1.4');
  el('insert').disabled = el('mirar').disabled = !soportado;
  el('aviso-api').hidden = soportado;
  verSalud();
  const d = Office.context?.diagnostics || {};
  bitacora('panel_abierto', { nivel: soportado ? 'info' : 'aviso', host: String(info.host || ''), plataforma: d.platform, version_office: d.version, powerpoint_api_1_4: soportado });
  if (info.host === Office.HostType.PowerPoint) escucharExcel();
});

globalThis.yupanaRefrescar = verSalud;

// Relevo con Yupana para Excel: el servidor local registra este panel como «powerpoint» y le pasa solo paquetes
// ya validados. El paquete queda para revisión: nunca se genera ni se inserta nada sin que la persona lo pida.
const pausa = ms => new Promise(r => setTimeout(r, ms));
function marcarExcel(conectado) { el('excel').hidden = !conectado; }
function mostrarPaqueteExcel() {
  el('recibido').hidden = !paqueteExcel;
  el('recibido-texto').textContent = paqueteExcel ? 'Cifras de Excel: ' + paqueteExcel.libro + ' · corte ' + paqueteExcel.corte +
    ' · ' + paqueteExcel.metricas.length + (paqueteExcel.metricas.length === 1 ? ' cifra.' : ' cifras.') : '';
}
el('quitar-paquete').onclick = () => { paqueteExcel = null; mostrarPaqueteExcel(); };
el('paquete').onchange = () => {
  const archivo = el('paquete').files?.[0];
  if (archivo) { paqueteExcel = null; mostrarPaqueteExcel(); }
  el('detalleY').textContent = archivo ? 'Cifras adjuntas: ' + archivo.name : '';
};

async function recibirPaquete(pedido) {
  paqueteExcel = pedido.paquete;
  el('paquete').value = '';
  mostrarPaqueteExcel();
  if (!ocupado) statusText('Llegaron cifras de Excel. Pide la presentación que necesitas: nada se inserta sin tu revisión.');
  await fetch('/api/excel/respuesta', { method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ id: panelId, pedido: pedido.id, cargado: true }) });
}

async function escucharExcel() {
  let fallos = 0, vueltas = 0;
  for (;;) {
    const t0 = Date.now();
    try {
      if (vueltas++ % 10 === 0) {
        const r = await fetch('/api/excel/registrar', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ id: panelId }) });
        const j = r.ok ? await r.json() : {};
        marcarExcel(Boolean(j.conectado));
        if (!j.conectado) throw Error('Excel cerrado');
      }
      const r = await fetch('/api/excel/pedidos?id=' + panelId);
      if (r.status === 404) vueltas = 0; // Excel se reinició: volver a registrarse
      else if (!r.ok) throw Error('HTTP ' + r.status);
      else {
        const j = await r.json();
        if (j.pedido) await recibirPaquete(j.pedido);
      }
      fallos = 0;
    } catch {
      fallos++;
      vueltas = 0;
      marcarExcel(false);
    }
    // Sin Excel se reintenta con calma; con Excel, el servidor retiene cada consulta hasta que hay un pedido.
    if (fallos) await pausa(Math.min(30000, 2000 * 2 ** Math.min(fallos, 4)));
    else if (Date.now() - t0 < 1000) await pausa(1000);
  }
}

const delimitado = (t, max) => t.length > max ? t.slice(0, max - 1).trimEnd() + '…' : t;
const formatoValor = new Intl.NumberFormat('es-PE', { maximumSignificantDigits: 21 });
// «S/ 120 miles», no «120 S/ miles»: la moneda va delante y la escala detrás.
const cifrado = m => {
  const [, moneda = '', resto = m.unidad] = /^(S\/\.?|US\$|\$|€|PEN|USD|EUR)(?:\s+(.*))?$/i.exec(m.unidad) || [];
  return [moneda, formatoValor.format(m.valor), moneda && resto === m.unidad ? '' : resto].filter(Boolean).join(' ');
};
const contextoMetrica = m => [m.periodo, m.escenario].join(' · ');
const evidenciaVisible = m => m.nombre + ' | ' + contextoMetrica(m) + ' | ' + cifrado(m) + ' | ' + m.fuente;

function ocupacion(estado) {
  ocupado = estado;
  el('reintentar').hidden = true;
  el('generar').disabled = estado;
  el('paquete').disabled = estado;
  el('insert').disabled = estado || !soportado;
  el('insert-deck').disabled = estado || !soportado || !deck;
  el('mirar').disabled = el('corregir').disabled = el('deshacer-vista').disabled = estado || !soportado;
}

async function leerPaqueteLocal() {
  const file = el('paquete').files?.[0];
  if (!file) return paqueteExcel;
  if (file.size > 65536) throw Error('El paquete de Excel supera el tamaño permitido.');
  try { return JSON.parse((await file.text()).replace(/^\uFEFF/, '')); }
  catch { throw Error('Elige un paquete JSON exportado desde Yupana para Excel.'); }
}

const camposDeck = { titulo: 'titulo-deck', lectura: 'lectura', riesgo: 'riesgo', paso: 'paso' };
const grupos = (xs, n) => Array.from({ length: Math.ceil(xs.length / n) }, (_, i) => xs.slice(i * n, i * n + n));
const todasLasFuentes = borrador => [...new Map(borrador.diapositivas.flatMap(d => d.evidencia).map(m => [m.id, m])).values()];
const numeroDiapositivas = borrador => borrador.diapositivas.length +
  Math.ceil(todasLasFuentes(borrador).length / 4) + Math.ceil(borrador.pendientes.length / 3);

function editarPagina() {
  if (!deck) return;
  const d = deck.diapositivas[pagina];
  for (const [campo, id] of Object.entries(camposDeck)) d[campo] = el(id).value.trim();
}

function mostrarPagina() {
  const d = deck.diapositivas[pagina];
  el('posicion').textContent = (pagina + 1) + ' de ' + deck.diapositivas.length;
  el('anterior').disabled = pagina === 0;
  el('siguiente').disabled = pagina === deck.diapositivas.length - 1;
  el('seccion').textContent = d.seccion;
  for (const [campo, id] of Object.entries(camposDeck)) el(id).value = d[campo];
  el('evidencia').textContent = d.evidencia.length ? d.evidencia.map(evidenciaVisible).join('\n') : 'Sin cifra vinculada a esta página.';
  for (const id of ['lectura', 'riesgo', 'paso']) contar(id);
  for (const id of Object.values(camposDeck)) marcarInvalido(id, false);
}

function navegar(direccion) {
  if (!deck || ocupado) return;
  const destino = pagina + direccion;
  if (destino < 0 || destino >= deck.diapositivas.length) return;
  editarPagina();
  pagina = destino;
  mostrarPagina();
}

function contar(id) { const c = el('c-' + id); if (c) c.textContent = el(id).value.length + '/150'; }
for (const id of ['lectura', 'riesgo', 'paso']) el(id).oninput = () => { contar(id); marcarInvalido(id, false); };
el('titulo-deck').oninput = () => marcarInvalido('titulo-deck', false);
function marcarInvalido(id, malo) {
  const n = el(id);
  if (!n.setAttribute) return;
  if (malo) n.setAttribute('aria-invalid', 'true'); else n.removeAttribute('aria-invalid');
}

el('anterior').onclick = () => navegar(-1);
el('siguiente').onclick = () => navegar(1);

function mostrarPresentacion(borrador) {
  deck = borrador;
  pagina = 0;
  el('estado-deck').textContent = (todasLasFuentes(deck).length ? 'Borrador con datos de Excel' : 'Preliminar · sin cifras vinculadas') +
    ' · ' + numeroDiapositivas(deck) + ' diapositivas, incluidos los anexos.';
  el('bloque-pendientes').hidden = !deck.pendientes.length;
  el('pendientes').textContent = deck.pendientes.map(p => '• ' + p).join('\n');
  mostrarPagina();
  el('preview-deck').hidden = false;
}

// ---------- Diapositivas sueltas ----------
function editarLamina() {
  if (!laminas.length) return;
  laminas[lamina] = { title: el('title').value.trim(), bullets: el('body').value.split('\n').map(s => s.trim()).filter(Boolean) };
}
function mostrarLamina() {
  const d = laminas[lamina];
  el('title').value = d.title;
  el('body').value = d.bullets.join('\n');
  el('nav-diapositivas').hidden = laminas.length < 2;
  el('posicion-d').textContent = (lamina + 1) + ' de ' + laminas.length;
  el('anterior-d').disabled = lamina === 0;
  el('siguiente-d').disabled = lamina === laminas.length - 1;
  el('insert').textContent = laminas.length > 1 ? 'Insertar las ' + laminas.length + ' diapositivas' : 'Insertar en PowerPoint';
}
function irALamina(n) {
  if (ocupado || n < 0 || n >= laminas.length) return;
  editarLamina(); lamina = n; mostrarLamina();
}
el('anterior-d').onclick = () => irALamina(lamina - 1);
el('siguiente-d').onclick = () => irALamina(lamina + 1);

// ---------- Conversación ----------
const VISTAS = { diapositivas: 'preview', presentacion: 'preview-deck', conversar: 'vista-respuesta' };
function ocultarResultados() {
  for (const id of Object.values(VISTAS)) el(id).hidden = true;
  el('avisos').textContent = '';
}
function mostrarAvisos(avisos) {
  el('avisos').textContent = (avisos || []).map(a => a.mensaje + (a.cifras && a.cifras.length ? ' (' + a.cifras.join('; ') + ')' : '')).join('\n');
  el('avisos').className = el('avisos').textContent ? 'aviso' : '';
}
// El último resultado, tal como lo dejó la persona, para que el modelo pueda corregirlo en el turno siguiente.
function comoAsistente() {
  if (ultimo.accion === 'diapositivas') { editarLamina(); return { accion: 'diapositivas', diapositivas: laminas }; }
  if (ultimo.accion === 'presentacion') {
    editarPagina();
    return { accion: 'presentacion', perfil: deck.perfil, diapositivas: deck.diapositivas.map(({ seccion, titulo, lectura, riesgo, paso }) => ({ seccion, titulo, lectura, riesgo, paso })) };
  }
  return { accion: 'conversar', respuesta: ultimo.respuesta };
}
function archivar(nota) {
  const a = comoAsistente();
  const texto = a.respuesta || a.diapositivas.map((d, i) => (i + 1) + '. ' + (d.title ? [d.title, ...d.bullets.map(b => '• ' + b)] : [d.titulo, d.lectura, d.riesgo, d.paso]).join('\n')).join('\n\n');
  const n = a.respuesta ? 0 : deck ? numeroDiapositivas(deck) : a.diapositivas.length; // con los anexos
  hilo().archivar(a.respuesta ? 'Respuesta' : nota + (n === 1 ? ': 1 diapositiva' : ': ' + n + ' diapositivas'), texto);
  return { rol: 'asistente', texto: JSON.stringify(a), de: ultimo.de };
}
// Después de insertar, el borrador queda en el hilo: se puede seguir pidiendo cambios sobre él.
function cerrarInsertado() {
  if (ultimo) historial.push(archivar('Insertado'));
  ultimo = null; deck = null; laminas = []; lamina = 0;
  ocultarResultados();
}

el('generar').onclick = async () => {
  if (ocupado) return;
  const pedido = el('pedido').value.trim();
  if (!pedido) return statusText('Escribe qué necesitas.');
  const previo = ultimo && archivar('Borrador');
  const avisosPrevios = ultimo && ultimo.avisos;
  hilo().usuario(pedido);
  el('pedido').value = '';
  ocultarResultados(); cerrarRevision();
  ocupacion(true);
  const t0 = Date.now();
  controlador = typeof AbortController === 'function' ? new AbortController() : null;
  el('cancelar').hidden = !controlador;
  statusText('Pensando…', 'trabajando');
  const reloj = () => { if (ocupado && el('status').className === 'trabajando') { statusText('Pensando… ' + Math.round((Date.now() - t0) / 1000) + ' s', 'trabajando'); setTimeout(reloj, 1000); } };
  setTimeout(reloj, 1000);
  try {
    const paquete = await leerPaqueteLocal();
    if (paquete) hilo().nota('Con las cifras de Excel');
    const turnos = await turnosPropios(previo ? [...historial, previo] : historial), de = proveedorActual;
    const solicitud = { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ pedido, historial: sinMarca(turnos), paquete }) };
    if (controlador) solicitud.signal = controlador.signal;
    const response = await fetch('/api/chat', solicitud);
    let r = null;
    try { r = await response.json(); } catch { /* sin JSON */ }
    if (!response.ok) throw Error((r && r.error) || 'El servidor respondió con HTTP ' + response.status + '.');
    historial = [...turnos, { rol: 'usuario', texto: pedido, de }];
    ultimo = { ...r, de }; deck = null; laminas = []; lamina = 0;
    mostrarAvisos(r.avisos);
    if (r.accion === 'presentacion') mostrarPresentacion(r.presentacion);
    else if (r.accion === 'diapositivas') { laminas = r.diapositivas; mostrarLamina(); }
    else el('respuesta').textContent = r.respuesta;
    el(VISTAS[r.accion]).hidden = false;
    statusText(r.accion === 'conversar' ? '' : 'Revísalo antes de insertarlo, o pide un cambio abajo.');
    bitacora('borrador', { ok: true, ms: Date.now() - t0, caracteres: pedido.length, modo: r.accion, turno: historial.length,
      diapositivas: deck ? numeroDiapositivas(deck) : laminas.length || undefined });
  } catch (error) {
    // Nada se pierde: el pedido vuelve a la caja y el borrador anterior sigue ahí.
    hilo().quitarUltimo();
    if (previo) hilo().quitarUltimo();
    el('pedido').value = pedido;
    if (ultimo) { el(VISTAS[ultimo.accion]).hidden = false; mostrarAvisos(avisosPrevios); }
    if (error.name === 'AbortError') statusText('Cancelado. No se envió nada a PowerPoint.');
    else { mostrarError('No pude completar el pedido. ', error.message); el('reintentar').hidden = false; }
    bitacora('borrador', { nivel: error.name === 'AbortError' ? 'info' : 'error', ok: false, ms: Date.now() - t0, caracteres: pedido.length, error: textoError(error) });
  }
  finally {
    controlador = null;
    el('cancelar').hidden = true;
    const mostrarReintentar = !el('reintentar').hidden;
    ocupacion(false);
    el('reintentar').hidden = !mostrarReintentar;
    hilo().bajar();
  }
};
globalThis.yupanaNueva = () => {
  ultimo = null; deck = null; laminas = []; lamina = 0; historial = [];
  ocultarResultados(); statusText(''); el('reintentar').hidden = true;
  hilo().limpiar(); cerrarRevision();
};
el('cancelar').onclick = () => { if (controlador) controlador.abort(); };
el('reintentar').onclick = () => { el('reintentar').hidden = true; el('generar').onclick(); };
// ---------- Escribir en PowerPoint ----------
// slides.add() no devuelve la diapositiva: se agregan, se sincroniza y se buscan las que antes no estaban. Nacen con los
// marcadores de su diseño («Haga clic para agregar título»), que se llenan o se quitan. Si algo falla a mitad, se retiran
// las diapositivas nuevas para no dejar una inserción a medias.
const apiPP = v => Office.context.requirements.isSetSupported('PowerPointApi', v);
const DISENO = { contenido: /^(title and content|t[ií]tulo y (objetos|contenido))$/i, vacio: /^(blank|en blanco)$/i };
async function conDiapositivasNuevas(context, cantidad, diseno, dibujar) {
  const slides = context.presentation.slides, patrones = context.presentation.slideMasters;
  slides.load('items/id'); patrones.load('items/id');
  await context.sync();
  const antes = new Set(slides.items.map(s => s.id));
  // El mismo patrón que la última diapositiva, para seguir la plantilla de la persona.
  const patron = slides.items.length ? slides.items[slides.items.length - 1].slideMaster : patrones.items[0];
  patron.load('id'); patron.layouts.load('items/id,items/name');
  await context.sync();
  const elegido = patron.layouts.items.find(l => DISENO[diseno].test(l.name.trim()));
  let nuevas = [];
  try {
    for (let i = 0; i < cantidad; i++) slides.add(elegido ? { layoutId: elegido.id, slideMasterId: patron.id } : undefined);
    await context.sync();
    slides.load('items/id');
    await context.sync();
    nuevas = slides.items.filter(s => !antes.has(s.id));
    if (nuevas.length !== cantidad) throw Error('no se pudieron agregar las diapositivas');
    for (const s of nuevas) s.shapes.load('items/id,items/name');
    let ancho = 960, alto = 540; // tamaño panorámico de PowerPoint
    const hoja = apiPP('1.10') ? context.presentation.pageSetup : null;
    if (hoja) hoja.load('slideWidth,slideHeight');
    await context.sync();
    if (hoja) { ancho = hoja.slideWidth; alto = hoja.slideHeight; }
    nuevas.forEach((s, i) => dibujar(s.shapes, i, lienzo(s.shapes, ancho, alto)));
    if (apiPP('1.5')) context.presentation.setSelectedSlides([nuevas[0].id]);
    await context.sync();
    return nuevas.map(s => s.id);
  } catch (error) {
    try { for (const s of nuevas) s.delete(); await context.sync(); } catch { /* el error original es el que importa */ }
    throw error;
  }
}

// Las medidas del panel son de un lienzo de 720 × 405: aquí se llevan al tamaño real de la diapositiva.
function lienzo(shapes, ancho, alto) {
  const escala = Math.min(ancho / 720, alto / 405), x = (ancho - 720 * escala) / 2, y = (alto - 405 * escala) / 2;
  const caja = p => ({ left: x + p.left * escala, top: y + p.top * escala, width: p.width * escala, height: p.height * escala });
  return {
    escala,
    addTextBox: (texto, p) => shapes.addTextBox(texto, caja(p)),
    addGeometricShape: (tipo, p) => shapes.addGeometricShape(tipo, caja(p)),
  };
}

function dibujarSimple(shapes, { title, bullets }, hoja) {
  const titulo = shapes.items.find(s => /^(title|t[ií]tulo)\b/i.test(s.name));
  const cuerpo = shapes.items.find(s => s !== titulo && /content|contenido|objeto/i.test(s.name));
  if (titulo && cuerpo) {
    // Marcadores nativos: heredan la letra, las viñetas y los colores de la plantilla.
    titulo.textFrame.textRange.text = title;
    cuerpo.textFrame.textRange.text = bullets.join('\n');
    return;
  }
  for (const s of shapes.items) s.delete();
  cajaTexto(hoja, title, 32, 24, 650, 82, { tamano: 26, negrita: true });
  cajaTexto(hoja, bullets.map(t => '• ' + t).join('\n'), 32, 116, 650, 250, { tamano: 17 });
}

el('insert').onclick = async () => {
  if (ocupado || !soportado) return;
  editarLamina();
  const incompleta = laminas.findIndex(d => !d.title || !d.bullets.length);
  if (!laminas.length || incompleta >= 0) {
    if (incompleta >= 0) { lamina = incompleta; mostrarLamina(); }
    return statusText('Completa el título y al menos un punto.');
  }
  ocupacion(true);
  const t0 = Date.now();
  const puntos = laminas.reduce((n, d) => n + d.bullets.length, 0);
  try {
    const ids = await PowerPoint.run(context => conDiapositivasNuevas(context, laminas.length, 'contenido', (shapes, i, hoja) => dibujarSimple(shapes, laminas[i], hoja)));
    const n = laminas.length;
    cerrarInsertado();
    const hecho = n === 1 ? 'Diapositiva agregada al final de la presentación.' : n + ' diapositivas agregadas al final de la presentación.';
    statusText(hecho);
    bitacora('insertar', { ok: true, ms: Date.now() - t0, diapositivas: n, puntos });
    await revisarInsertadas(ids, hecho);
  } catch (error) {
    statusText('PowerPoint: ' + error.message, 'mal');
    bitacora('insertar', { nivel: 'error', ok: false, ms: Date.now() - t0, puntos, error: textoError(error), codigo: error.code });
  }
  finally { ocupacion(false); hilo().bajar(); }
};

// ---------- Revisar cómo se ve ----------
// 1. Se leen las formas y se mide lo que se puede calcular. 2. Un modelo mira la captura y propone ajustes. 3. Se aplican
// solo cambios de formato. 4. Se vuelve a mirar, con dos rondas como máximo, y, si quedó peor, se devuelve como estaba.
// En lo que Yupana acaba de insertar se corrige sola; en una diapositiva de la persona, propone y espera «Corregir».
const CON_TEXTO = new Set(['GeometricShape', 'TextBox', 'Placeholder']);
async function leerDiapositiva(context, slide) {
  slide.load('id'); slide.shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
  const hoja = apiPP('1.10') ? context.presentation.pageSetup : null;
  if (hoja) hoja.load('slideWidth,slideHeight');
  await context.sync();
  const formas = slide.shapes.items.slice(0, 60);
  // Un marcador que contiene una imagen o una tabla no tiene texto y su lectura falla: se lee cada uno por separado.
  for (const f of formas) if (CON_TEXTO.has(f.type)) {
    try {
      f.textFrame.load('hasText'); f.textFrame.textRange.load('text'); f.textFrame.textRange.font.load('size,color');
      f.textFrame.textRange.paragraphFormat.load('horizontalAlignment'); f.fill.load('type,foregroundColor');
      await context.sync();
      f.conTexto = true;
    } catch { f.conTexto = false; }
  }
  return { slide, formas, ancho: hoja ? hoja.slideWidth : 960, alto: hoja ? hoja.slideHeight : 540 };
}
const textoDe = f => (f.conTexto && f.textFrame.hasText ? f.textFrame.textRange.text.trim() : '');
const nombreForma = f => { const t = textoDe(f).replace(/\s+/g, ' '); return t ? '«' + delimitado(t, 40) + '»' : f.name; };
function medirDiapositiva({ formas, ancho, alto }) {
  const r = [], conTexto = formas.filter(textoDe);
  for (const f of formas) {
    if (f.left < -2 || f.top < -2 || f.left + f.width > ancho + 2 || f.top + f.height > alto + 2) r.push({ que: 'Se sale de la diapositiva', donde: nombreForma(f) });
  }
  for (const f of conTexto) {
    const letra = f.textFrame.textRange.font.size;
    if (!letra) continue;
    const porLinea = Math.max(1, f.width / (letra * 0.5));
    const lineas = f.textFrame.textRange.text.split(/[\r\n\v]+/).reduce((n, t) => n + Math.max(1, Math.ceil(t.length / porLinea)), 0);
    if (lineas * letra * 1.2 > f.height * 1.35 && lineas > 1) r.push({ que: 'El texto no entra en su caja', donde: nombreForma(f) });
  }
  conTexto.forEach((a, i) => conTexto.slice(i + 1).forEach(b => {
    const x = Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left), y = Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top);
    if (x > 0 && y > 0 && x * y > 0.2 * Math.min(a.width * a.height, b.width * b.height)) r.push({ que: 'Dos textos están encimados', donde: nombreForma(a) + ' y ' + nombreForma(b) });
  }));
  return r;
}
const hex = c => (/^#[0-9a-f]{6}$/i.test(c || '') ? c : undefined);
async function mirarDiapositiva(context, slide) {
  const d = await leerDiapositiva(context, slide);
  const medidos = medirDiapositiva(d);
  if (!apiPP('1.8')) return { ...d, defectos: medidos, medidos: medidos.length, cambios: [], vista: false };
  try {
    const img = slide.getImageAsBase64({ width: 1100 });
    await context.sync();
    const r = await fetch('/api/vista', { method: 'POST', headers: { 'Content-Type': 'application/json' }, signal: controlador ? controlador.signal : undefined,
      body: JSON.stringify({ imagen: img.value, ancho: d.ancho, alto: d.alto, medidos, formas: d.formas.map(f => {
        const fuente = f.conTexto && f.textFrame.textRange.font;
        return { tipo: f.type, texto: textoDe(f), left: f.left, top: f.top, width: f.width, height: f.height, letra: (fuente && fuente.size) || undefined,
          color: hex(fuente && fuente.color), alineacion: (f.conTexto && f.textFrame.textRange.paragraphFormat.horizontalAlignment) || undefined, relleno: f.conTexto && f.fill.type === 'Solid' ? hex(f.fill.foregroundColor) : undefined };
      }) }) });
    const j = await r.json();
    if (!r.ok) throw Error(j.error || 'HTTP ' + r.status);
    // Lo que se midió ya va en el pedido: el modelo lo repite con sus palabras, así que su lista reemplaza a la medida.
    return { ...d, defectos: j.defectos.length ? j.defectos : medidos, medidos: medidos.length, cambios: j.cambios, vista: true };
  } catch (error) {
    if (error.name === 'AbortError') throw error;
    return { ...d, defectos: medidos, medidos: medidos.length, cambios: [], vista: false, falla: textoError(error) };
  }
}
function ponerFormato(f, c) {
  for (const k of ['left', 'top', 'width', 'height']) if (c[k] !== undefined) f[k] = c[k];
  if (!f.conTexto) return;
  const t = f.textFrame.textRange;
  if (c.letra) t.font.size = c.letra;
  if (c.color) t.font.color = c.color;
  if (c.alineacion) t.paragraphFormat.horizontalAlignment = c.alineacion;
}
const copia = x => JSON.parse(JSON.stringify(x));
const MEDIDAS = ['left', 'top', 'width', 'height'];
function formatoDe(f) {
  const r = {}, t = f.conTexto && f.textFrame.textRange;
  for (const k of MEDIDAS) r[k] = f[k];
  if (t) Object.assign(r, { letra: t.font.size, color: t.font.color, alineacion: t.paragraphFormat.horizontalAlignment });
  return r;
}
// PowerPoint redondea las medidas al guardarlas.
const igual = (a, b) => (typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) < 0.6 : String(a ?? '').toLowerCase() === String(b ?? '').toLowerCase());
// Devuelve cada propiedad a como estaba, solo si todavía tiene el valor que le puso Yupana. Lo que la persona cambió después
// se respeta. Dice cuántas propiedades respetó.
async function restaurar(context, slide, cambios) {
  const d = await leerDiapositiva(context, slide);
  let respetadas = 0;
  for (const x of cambios) {
    const f = d.formas.find(y => y.id === x.id);
    if (!f) continue;
    const ahora = formatoDe(f), vuelve = {};
    for (const [k, { antes, puesto }] of Object.entries(x.props)) {
      if (igual(ahora[k], antes)) continue;
      if (igual(ahora[k], puesto)) vuelve[k] = antes; else respetadas++;
    }
    ponerFormato(f, vuelve);
  }
  await context.sync();
  return respetadas;
}
// Aplica los cambios y vuelve a mirar. Devuelve lo que quedó pendiente; si la segunda mirada todavía propone algo, hay una
// ronda más, la última. En «registro» queda, por forma y propiedad, cómo estaba y qué valor le puso Yupana: se anota antes de
// volver a mirar, para que Deshacer siga disponible si se cancela o falla, y sale de ahí si la ronda se revierte.
async function ajustar(context, d, registro, ronda = 1) {
  // Mirar tarda unos segundos: lo que la persona movió mientras tanto no se toca.
  const actual = await leerDiapositiva(context, d.slide), de = c => actual.formas.find(f => f.id === d.formas[c.n - 1].id);
  const cambios = d.cambios.filter(c => { const f = de(c), x = formatoDe(d.formas[c.n - 1]); return f && Object.entries(formatoDe(f)).every(([k, v]) => igual(v, x[k])); });
  if (!cambios.length) return { quedan: d.defectos, revertido: true };
  const previas = new Map(actual.formas.map(f => [f.id, formatoDe(f)]));
  const hechos = cambios.map(c => {
    const f = de(c), antes = previas.get(f.id), props = {};
    for (const k of [...MEDIDAS, 'letra', 'color', 'alineacion']) if (c[k] !== undefined && (antes[k] ?? '') !== '') props[k] = { antes: antes[k], puesto: c[k] };
    return { id: f.id, props };
  });
  let hoja = registro.find(r => r.slide === d.slide.id);
  if (!hoja) registro.push(hoja = { slide: d.slide.id, formas: [] });
  const base = copia(hoja.formas);
  // Para deshacer vale cómo estaba antes de la primera ronda, y el último valor puesto.
  const anotar = () => {
    const formas = copia(base);
    for (const x of hechos) {
      const p = formas.find(y => y.id === x.id);
      if (!p) formas.push(copia(x));
      else for (const [k, v] of Object.entries(x.props)) p.props[k] = { antes: p.props[k] ? p.props[k].antes : v.antes, puesto: v.puesto };
    }
    hoja.formas = formas;
  };
  for (const c of cambios) ponerFormato(de(c), c);
  anotar();
  await context.sync();
  // Cambiar la letra puede cambiar también el alto de la caja: se anota lo que PowerPoint dejó, no solo lo que se pidió.
  const puestas = await leerDiapositiva(context, d.slide);
  for (const x of hechos) {
    const f = puestas.formas.find(y => y.id === x.id), antes = previas.get(x.id);
    if (!f) continue;
    for (const [k, v] of Object.entries(formatoDe(f))) if ((antes[k] ?? '') !== '' && !igual(v, antes[k])) x.props[k] = { antes: antes[k], puesto: v };
  }
  anotar();
  const luego = await mirarDiapositiva(context, d.slide);
  // Sin una segunda mirada no se sabe si mejoró: se conserva solo si lo medido no empeoró.
  const peor = luego.medidos > d.medidos || (luego.vista && luego.defectos.length > d.defectos.length);
  if (!peor) {
    const hecho = { ajustado: true, quedan: luego.defectos, sinComprobar: !luego.vista };
    if (ronda > 1 || !luego.cambios.length) return hecho;
    const otra = await ajustar(context, luego, registro, 2);
    return otra.revertido ? hecho : otra;
  }
  await restaurar(context, d.slide, hechos);
  hoja.formas = base;
  if (!base.length) registro.splice(registro.indexOf(hoja), 1);
  return { quedan: d.defectos, revertido: true };
}

let revision = null;      // { slide, cambios, defectos, medidos }: lo que se propuso y espera «Corregir»
let ajustes = [];         // cómo estaban las formas antes del último ajuste
function cerrarRevision() { revision = null; ajustes = []; el('revision').hidden = true; }
function mostrarRevision(titulo, defectos, nota) {
  el('revision-titulo').textContent = titulo;
  el('revision-lista').textContent = '';
  for (const d of defectos) { const li = document.createElement('li'); li.textContent = d.que + (d.donde ? ' — ' + d.donde : ''); el('revision-lista').appendChild(li); }
  el('revision-nota').textContent = nota || '';
  el('corregir').hidden = !revision;
  el('deshacer-vista').hidden = !ajustes.length;
  el('cerrar-revision').textContent = revision ? 'Dejar así' : 'Cerrar';
  el('revision').hidden = false;
  hilo().bajar();
}
// Revisar sola es una opción: la captura de la diapositiva sale hacia el proveedor de IA.
try { el('verSola').checked = localStorage.getItem('yupana-ppt-ver-sola') !== 'no'; } catch { /* sin almacenamiento */ }
el('verSola').onchange = () => { try { localStorage.setItem('yupana-ppt-ver-sola', el('verSola').checked ? 'si' : 'no'); } catch { /* dura esta sesión */ } };
el('cerrar-revision').onclick = () => { cerrarRevision(); statusText(''); };
const SIN_COMPROBAR = 'Apliqué el ajuste, pero no pude comprobar cómo quedó';
const detalles = n => n + (n === 1 ? ' detalle' : ' detalles') + ' de formato';

// Después de insertar: mira lo nuevo y lo corrige. Si no puede mirar, la inserción ya está hecha y no se molesta a nadie.
async function revisarInsertadas(ids, hecho) {
  if (!apiPP('1.8') || !ids || !ids.length || el('verSola').checked === false) return;
  const t0 = Date.now();
  cerrarRevision();
  controlador = typeof AbortController === 'function' ? new AbortController() : null;
  el('cancelar').hidden = !controlador;
  let corregidos = 0, vistas = 0, sinComprobar = 0;
  const pendientes = [], guardados = [];
  try {
    for (const id of ids.slice(0, 12)) {
      statusText(hecho + ' Reviso cómo se ve' + (ids.length > 1 ? ' (' + (vistas + 1) + ' de ' + Math.min(ids.length, 12) + ')' : '') + '…', 'trabajando');
      const r = await PowerPoint.run(async context => {
        const d = await mirarDiapositiva(context, context.presentation.slides.getItem(id));
        if (!d.cambios.length) return { vista: d.vista, quedan: d.defectos, habia: d.defectos.length };
        return { vista: d.vista, habia: d.defectos.length, ...(await ajustar(context, d, guardados)) };
      });
      vistas++;
      if (r.sinComprobar) sinComprobar++;
      if (r.ajustado) { corregidos += Math.max(1, r.habia - r.quedan.length); }
      pendientes.push(...r.quedan);
      if (!r.vista) break; // el modelo no ve imágenes: no se insiste con las demás
    }
    ajustes = guardados;
    statusText(hecho + (corregidos ? ' Ajusté ' + detalles(corregidos) + '.' : ''));
    if (corregidos || pendientes.length) mostrarRevision(sinComprobar ? SIN_COMPROBAR : pendientes.length ? 'Conviene que revises' : 'Ajusté ' + detalles(corregidos), pendientes.slice(0, 6), corregidos ? 'Solo cambié posición, tamaño, letra o color: ningún texto ni cifra.' : '');
    bitacora('revision_vista', { ok: true, automatica: true, ms: Date.now() - t0, diapositivas: vistas, corregidos, pendientes: pendientes.length });
  } catch (error) {
    ajustes = guardados;
    statusText(hecho + (ajustes.length ? ' Hice ajustes de formato, pero no terminé de revisarlos.' : ''));
    if (ajustes.length) mostrarRevision('Hice ajustes, pero no terminé de revisarlos', pendientes.slice(0, 6), 'Mira cómo quedaron o pulsa «Deshacer ajustes».');
    bitacora('revision_vista', { nivel: 'aviso', ok: false, automatica: true, ms: Date.now() - t0, error: textoError(error), codigo: error.code });
  } finally { controlador = null; el('cancelar').hidden = true; }
}

// El botón: mira la diapositiva seleccionada y propone. No cambia nada.
el('mirar').onclick = async () => {
  if (ocupado || !soportado) return;
  const t0 = Date.now();
  cerrarRevision();
  ocupacion(true);
  controlador = typeof AbortController === 'function' ? new AbortController() : null;
  el('cancelar').hidden = !controlador;
  statusText('Mirando la diapositiva…', 'trabajando');
  try {
    if (!apiPP('1.5')) throw Error('esta versión no permite saber qué diapositiva está seleccionada.');
    const d = await PowerPoint.run(async context => {
      const elegidas = context.presentation.getSelectedSlides();
      elegidas.load('items/id');
      await context.sync();
      if (!elegidas.items.length) return null;
      const x = await mirarDiapositiva(context, elegidas.items[0]);
      return { slide: elegidas.items[0].id, defectos: x.defectos, cambios: x.cambios, medidos: x.medidos, vista: x.vista, falla: x.falla, firma: firmaDe(x.formas) };
    });
    if (!d) return statusText('Selecciona una diapositiva y vuelve a intentar.');
    const sinVer = d.vista ? '' : 'No pude mirar la captura' + (d.falla ? ' (' + delimitado(d.falla, 120) + ')' : '') + '; revisé solo posiciones y tamaños.';
    bitacora('revision_vista', { ok: true, ms: Date.now() - t0, vista: d.vista, defectos: d.defectos.length, cambios: d.cambios.length });
    if (!d.defectos.length) return statusText(d.vista ? 'No veo nada que corregir en el formato.' : sinVer);
    revision = d.cambios.length ? d : null;
    statusText('Esto vi en la diapositiva seleccionada.');
    mostrarRevision(d.cambios.length ? 'Corregiría ' + detalles(d.defectos.length) : 'Conviene que revises', d.defectos,
      sinVer || (d.cambios.length ? 'Solo cambio posición, tamaño, letra o color: ningún texto ni cifra.' : ''));
  } catch (error) {
    if (error.name === 'AbortError') statusText('Cancelado.');
    else statusText('PowerPoint: ' + error.message, 'mal');
    bitacora('revision_vista', { nivel: 'aviso', ok: false, ms: Date.now() - t0, error: textoError(error), codigo: error.code });
  } finally { controlador = null; el('cancelar').hidden = true; ocupacion(false); }
};
// Si la persona movió algo entre la propuesta y «Corregir», los números de las formas ya no valen.
const firmaDe = formas => JSON.stringify(formas.map(f => [f.id, Math.round(f.left), Math.round(f.top), Math.round(f.width), Math.round(f.height), textoDe(f),
  ...(f.conTexto ? [f.textFrame.textRange.font.size, f.textFrame.textRange.font.color, f.textFrame.textRange.paragraphFormat.horizontalAlignment, f.fill.type, f.fill.foregroundColor] : [])]));
el('corregir').onclick = async () => {
  if (ocupado || !revision) return;
  const t0 = Date.now(), pedida = revision, registro = [];
  ocupacion(true);
  statusText('Corrigiendo el formato…', 'trabajando');
  try {
    const r = await PowerPoint.run(async context => {
      const d = await leerDiapositiva(context, context.presentation.slides.getItem(pedida.slide));
      if (firmaDe(d.formas) !== pedida.firma) return null;
      return ajustar(context, { ...d, cambios: pedida.cambios, defectos: pedida.defectos, medidos: pedida.medidos }, registro);
    });
    cerrarRevision();
    if (!r) return statusText('La diapositiva cambió desde que la miré. Pulsa otra vez «Revisar cómo se ve».');
    ajustes = registro;
    statusText(r.revertido ? 'La diapositiva quedó como estaba.' : 'Ajusté el formato de la diapositiva.');
    if (r.revertido) mostrarRevision('Probé los ajustes, pero no mejoraba y lo dejé como estaba', r.quedan);
    else mostrarRevision(r.sinComprobar ? SIN_COMPROBAR : r.quedan.length ? 'Listo, pero todavía conviene revisar' : 'Listo, quedó corregido', r.quedan);
    bitacora('ajuste_vista', { ok: true, ms: Date.now() - t0, cambios: pedida.cambios.length, quedan: r.quedan.length, revertido: !!r.revertido });
  } catch (error) {
    cerrarRevision(); ajustes = registro;
    if (ajustes.length) mostrarRevision('El ajuste quedó a medias', [], 'Pulsa «Deshacer ajustes» para volver a como estaba.');
    statusText('PowerPoint: ' + error.message, 'mal');
    bitacora('ajuste_vista', { nivel: 'error', ok: false, ms: Date.now() - t0, error: textoError(error), codigo: error.code });
  } finally { ocupacion(false); }
};
el('deshacer-vista').onclick = async () => {
  if (ocupado || !ajustes.length) return;
  ocupacion(true);
  try {
    let respetadas = 0;
    await PowerPoint.run(async context => {
      for (const a of ajustes) respetadas += await restaurar(context, context.presentation.slides.getItem(a.slide), a.formas);
    });
    cerrarRevision();
    statusText('Devolví el formato que tenía' + (respetadas ? ', salvo lo que cambiaste tú después.' : '.'));
    bitacora('ajuste_vista', { ok: true, deshecho: true });
  } catch (error) { statusText('PowerPoint: ' + error.message, 'mal'); }
  finally { ocupacion(false); }
};

// Las formas y la tipografía son nativas de PowerPoint. Layout de referencia de 720 × 405 pt.
const COLORES = { tinta: '#183048', secundario: '#3F5870', acento: '#126361', tenue: '#E5F0F1', borde: '#D7E4ED', blanco: '#FFFFFF' };

function rectangulo(shapes, left, top, width, height, color) {
  if (!shapes.addGeometricShape || width <= 0) return;
  const figura = shapes.addGeometricShape('Rectangle', { left, top, width, height });
  figura.fill.setSolidColor(color);
  figura.lineFormat.visible = false;
}

function cajaTexto(shapes, texto, left, top, width, height, opciones = {}) {
  const figura = shapes.addTextBox(texto, { left, top, width, height });
  const marco = figura.textFrame;
  marco.leftMargin = 0;
  marco.rightMargin = 0;
  marco.topMargin = 0;
  marco.bottomMargin = 0;
  marco.wordWrap = true;
  marco.autoSizeSetting = 'AutoSizeTextToFitShape';
  const fuente = marco.textRange.font;
  fuente.name = 'Aptos';
  fuente.size = Math.round((opciones.tamano || 14) * (shapes.escala || 1));
  fuente.bold = Boolean(opciones.negrita);
  fuente.color = opciones.color || COLORES.tinta;
  return figura;
}

function encabezado(shapes, seccion, titulo, pie, pagina) {
  rectangulo(shapes, 0, 0, 720, 405, COLORES.blanco);
  rectangulo(shapes, 34, 26, 42, 3, COLORES.acento);
  cajaTexto(shapes, seccion.toUpperCase(), 34, 35, 600, 17, { tamano: 11, color: COLORES.acento, negrita: true });
  cajaTexto(shapes, titulo, 34, 60, 650, 67, { tamano: 25, negrita: true });
  rectangulo(shapes, 34, 370, 650, 1, COLORES.borde);
  cajaTexto(shapes, delimitado(pie, 105), 34, 379, 600, 15, { tamano: 9, color: COLORES.secundario });
  cajaTexto(shapes, String(pagina).padStart(2, '0'), 660, 378, 25, 15, { tamano: 10, color: COLORES.acento, negrita: true });
}

function comentario(shapes, etiqueta, cuerpo, x, y, ancho, grande = false) {
  cajaTexto(shapes, etiqueta.toUpperCase(), x, y, ancho, 16, { tamano: 10, color: COLORES.acento, negrita: true });
  cajaTexto(shapes, cuerpo, x, y + 18, ancho, 52, { tamano: grande ? 19 : 13, color: COLORES.tinta });
}

function mostrarCuadro(shapes, evidencia) {
  evidencia.forEach((m, i) => {
    const y = 161 + 48 * i;
    rectangulo(shapes, 372, y + 42, 310, 1, COLORES.borde);
    cajaTexto(shapes, delimitado(m.nombre, 55), 383, y, 292, 16, { tamano: 12, negrita: true });
    cajaTexto(shapes, delimitado(contextoMetrica(m), 43), 383, y + 20, 168, 20, { tamano: 9, color: COLORES.secundario });
    cajaTexto(shapes, cifrado(m), 550, y + 20, 125, 22, { tamano: 13, negrita: true, color: COLORES.acento });
  });
}

function mostrarBarras(shapes, evidencia) {
  const maximo = Math.max(...evidencia.map(m => m.valor));
  evidencia.forEach((m, i) => {
    const y = 162 + 45 * i;
    const largo = 168 * (m.valor / maximo);
    cajaTexto(shapes, delimitado(contextoMetrica(m), 48), 382, y, 265, 18, { tamano: 10, color: COLORES.secundario });
    rectangulo(shapes, 383, y + 21, 168, 7, COLORES.tenue);
    rectangulo(shapes, 383, y + 21, largo, 7, COLORES.acento);
    cajaTexto(shapes, cifrado(m), 557, y + 15, 118, 21, { tamano: 13, negrita: true, color: COLORES.acento });
  });
}

function renderizarAnalisis(shapes, d, pagina) {
  const pie = d.evidencia.length ? 'Borrador · Fuentes Excel: ' + d.evidencia.map(m => m.fuente).join(', ')
    : 'Borrador · Sin cifra vinculada a esta diapositiva';
  encabezado(shapes, d.seccion, d.titulo, pie, pagina);
  if (d.diseno === 'analisis') {
    rectangulo(shapes, 34, 133, 650, 93, COLORES.tenue);
    comentario(shapes, 'Lectura', d.lectura, 47, 146, 625, true);
    comentario(shapes, 'Riesgo o límite', d.riesgo, 47, 253, 300);
    comentario(shapes, 'Siguiente paso', d.paso, 370, 253, 300);
    return;
  }
  comentario(shapes, 'Lectura', d.lectura, 34, 138, 316);
  comentario(shapes, 'Riesgo o límite', d.riesgo, 34, 214, 316);
  comentario(shapes, 'Siguiente paso', d.paso, 34, 290, 316);
  rectangulo(shapes, 365, 123, 319, 236, '#F1F6FA');
  const cuadro = d.diseno === 'barras' ? d.evidencia[0].nombre : 'Indicadores aportados';
  cajaTexto(shapes, delimitado(cuadro, 59), 383, 134, 285, 26, { tamano: 12, negrita: true });
  if (d.diseno === 'barras') mostrarBarras(shapes, d.evidencia);
  else mostrarCuadro(shapes, d.evidencia);
}

function renderizarFuentes(shapes, metricas, borrador, pagina) {
  encabezado(shapes, 'Anexo de evidencia', 'Fuentes de los indicadores', 'Borrador · Conciliar las celdas con el libro antes de circular', pagina);
  cajaTexto(shapes, borrador.libro + ' · Corte ' + borrador.corte, 34, 111, 650, 55, { tamano: 11, color: COLORES.secundario });
  metricas.forEach((m, i) => {
    const y = 166 + 46 * i;
    cajaTexto(shapes, m.id + ' · ' + m.nombre, 35, y, 645, 20, { tamano: 11, negrita: true });
    cajaTexto(shapes, [contextoMetrica(m), cifrado(m), m.fuente].join(' | '), 35, y + 19, 645, 27,
      { tamano: 10, color: COLORES.secundario });
  });
}

function renderizarPendientes(shapes, pendientes, pagina) {
  encabezado(shapes, 'Anexo de diligencia', 'Evidencia pendiente del modelo', 'Borrador · Resolver los pendientes materiales antes de circular', pagina);
  pendientes.forEach((p, i) => {
    const y = 134 + 75 * i;
    rectangulo(shapes, 34, y + 6, 4, 28, COLORES.acento);
    cajaTexto(shapes, p, 46, y, 633, 65, { tamano: 13 });
  });
}

el('insert-deck').onclick = async () => {
  if (!deck || ocupado || !soportado || el('preview-deck').hidden) return;
  editarPagina();
  const borrador = deck;
  const incompleta = borrador.diapositivas.findIndex(d => Object.keys(camposDeck).some(k => !d[k]));
  if (incompleta >= 0) {
    // Lleva a la primera diapositiva incompleta y marca el campo que falta.
    const nombres = { titulo: 'el título', lectura: 'la lectura', riesgo: 'el riesgo', paso: 'el siguiente paso' };
    const campo = Object.keys(camposDeck).find(k => !borrador.diapositivas[incompleta][k]);
    pagina = incompleta;
    mostrarPagina();
    marcarInvalido(camposDeck[campo], true);
    if (el(camposDeck[campo]).focus) el(camposDeck[campo]).focus();
    return statusText('Completa ' + nombres[campo] + ' de la diapositiva ' + (incompleta + 1) + ' (y los campos vacíos de las demás) antes de insertar.', 'mal');
  }
  const t0 = Date.now();
  ocupacion(true);
  try {
    const dibujos = [
      ...borrador.diapositivas.map(d => (hoja, n) => renderizarAnalisis(hoja, d, n)),
      ...grupos(todasLasFuentes(borrador), 4).map(ms => (hoja, n) => renderizarFuentes(hoja, ms, borrador, n)),
      ...grupos(borrador.pendientes, 3).map(ps => (hoja, n) => renderizarPendientes(hoja, ps, n)),
    ];
    const ids = await PowerPoint.run(context => conDiapositivasNuevas(context, dibujos.length, 'vacio', (shapes, i, hoja) => {
      for (const s of shapes.items) s.delete();
      dibujos[i](hoja, i + 1);
    }));
    const n = numeroDiapositivas(borrador);
    cerrarInsertado();
    const hecho = 'Se agregaron ' + n + ' diapositivas editables al final de la presentación.';
    statusText(hecho);
    bitacora('insertar', { ok: true, ms: Date.now() - t0, modo: 'presentacion', diapositivas: n });
    await revisarInsertadas(ids, hecho);
  } catch (error) {
    statusText('PowerPoint: ' + error.message + '. No quedó ninguna diapositiva a medias: puedes reintentar.', 'mal');
    bitacora('insertar', { nivel: 'error', ok: false, ms: Date.now() - t0, modo: 'presentacion', error: 'No se pudo insertar la presentación', codigo: error.code });
  } finally { ocupacion(false); }
};
