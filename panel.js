const el = id => document.getElementById(id);
const statusText = message => { el('status').textContent = message; };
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
Office.onReady(info => {
  soportado = info.host === Office.HostType.PowerPoint && Office.context.requirements.isSetSupported('PowerPointApi', '1.4');
  el('insert').disabled = !soportado;
  const d = Office.context?.diagnostics || {};
  bitacora('panel_abierto', { nivel: soportado ? 'info' : 'aviso', host: String(info.host || ''), plataforma: d.platform, version_office: d.version, powerpoint_api_1_4: soportado });
  if (info.host === Office.HostType.PowerPoint) escucharExcel();
});

// Relevo con Yupana para Excel: el servidor local registra este panel como «powerpoint» y le pasa solo paquetes
// ya validados. El paquete queda para revisión: nunca se genera ni se inserta nada sin que la persona lo pida.
const pausa = ms => new Promise(r => setTimeout(r, ms));
function marcarExcel(conectado) { el('excel').hidden = !conectado; }
function mostrarPaqueteExcel() {
  el('recibido').hidden = !paqueteExcel;
  el('recibido-texto').textContent = paqueteExcel ? 'Paquete recibido de Excel: ' + paqueteExcel.libro + ' · corte ' + paqueteExcel.corte +
    ' · ' + paqueteExcel.metricas.length + (paqueteExcel.metricas.length === 1 ? ' cifra.' : ' cifras.') : '';
}
el('quitar-paquete').onclick = () => { paqueteExcel = null; mostrarPaqueteExcel(); };
el('paquete').onchange = () => { if (el('paquete').files?.length) { paqueteExcel = null; mostrarPaqueteExcel(); } };

async function recibirPaquete(pedido) {
  paqueteExcel = pedido.paquete;
  el('paquete').value = '';
  if (!ocupado && !deck && el('preview').hidden && !esPresentacion(el('modo').value)) {
    el('modo').value = 'ma';
    el('modo').onchange();
  }
  mostrarPaqueteExcel();
  statusText(esPresentacion(el('modo').value)
    ? 'Llegó el paquete de Excel. Escribe el objetivo y genera el borrador: nada se inserta sin tu revisión.'
    : 'Llegó un paquete de Excel. Elige una propuesta o un análisis para usarlo cuando termines esta diapositiva.');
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

const esPresentacion = modo => modo === 'ma' || modo === 'estados';
const delimitado = (t, max) => t.length > max ? t.slice(0, max - 1).trimEnd() + '…' : t;
const formatoValor = new Intl.NumberFormat('es-PE', { maximumSignificantDigits: 21 });
const cifrado = m => [formatoValor.format(m.valor), m.unidad].join(' ');
const contextoMetrica = m => [m.periodo, m.escenario].join(' · ');
const evidenciaVisible = m => m.nombre + ' | ' + contextoMetrica(m) + ' | ' + cifrado(m) + ' | ' + m.fuente;

function ocupacion(estado) {
  ocupado = estado;
  el('generate').disabled = estado;
  el('modo').disabled = estado;
  el('paquete').disabled = estado;
  el('insert').disabled = estado || !soportado;
  el('insert-deck').disabled = estado || !soportado || !deck;
}

el('modo').onchange = () => {
  deck = null;
  el('preview').hidden = true;
  el('preview-deck').hidden = true;
  el('entrada-paquete').hidden = !esPresentacion(el('modo').value);
  statusText('');
};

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
}

function navegar(direccion) {
  if (!deck || ocupado) return;
  const destino = pagina + direccion;
  if (destino < 0 || destino >= deck.diapositivas.length) return;
  editarPagina();
  pagina = destino;
  mostrarPagina();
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

el('generate').onclick = async () => {
  if (ocupado) return;
  const prompt = el('prompt').value.trim();
  if (!prompt) return statusText('Escribe el contenido o la instrucción.');
  const objetivo = el('modo').value;
  const presentacion = esPresentacion(objetivo);
  ocupacion(true);
  el('preview').hidden = true;
  el('preview-deck').hidden = true;
  deck = null;
  statusText('Preparando borrador…');
  const t0 = Date.now();
  try {
    const solicitud = presentacion ? {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ objetivo, pedido: prompt, paquete: await leerPaqueteLocal() }),
    } : { method: 'POST', body: prompt };
    const response = await fetch(presentacion ? '/presentacion' : '/draft', solicitud);
    if (!response.ok) {
      let detalle = await response.text();
      if (presentacion) { try { detalle = JSON.parse(detalle).error; } catch { /* mensaje HTTP */ } }
      throw Error(detalle || 'Error al generar el borrador.');
    }
    const draft = await response.json();
    if (presentacion) {
      mostrarPresentacion(draft);
      statusText('Revisa las conclusiones, cifras y pendientes antes de insertar.');
      bitacora('borrador', { ok: true, ms: Date.now() - t0, caracteres: prompt.length, modo: 'presentacion',
        perfil: objetivo, diapositivas: numeroDiapositivas(deck) });
      return;
    }
    el('title').value = draft.title;
    el('body').value = draft.bullets.join('\n');
    el('preview').hidden = false;
    statusText('Revisa el texto antes de insertarlo.');
    bitacora('borrador', { ok: true, ms: Date.now() - t0, caracteres: prompt.length, puntos: draft.bullets.length, pedido: prompt.slice(0, 500) });
  } catch (error) {
    statusText(error.message);
    bitacora('borrador', { nivel: 'error', ok: false, ms: Date.now() - t0, caracteres: prompt.length,
      error: presentacion ? 'No se pudo preparar la presentación' : textoError(error),
      pedido: presentacion ? undefined : prompt.slice(0, 500) });
  }
  finally { ocupacion(false); }
};
el('insert').onclick = async () => {
  if (ocupado || !soportado) return;
  const title = el('title').value.trim();
  const points = el('body').value.split('\n').map(s => s.trim()).filter(Boolean);
  if (!title || !points.length) return statusText('Completa el título y al menos un punto.');
  ocupacion(true);
  const t0 = Date.now();
  try {
    await PowerPoint.run(async context => {
      const slide = context.presentation.slides.add();
      const heading = slide.shapes.addTextBox(title, {left:32, top:24, width:650, height:82});
      heading.textFrame.textRange.font.size = 30;
      heading.textFrame.textRange.font.bold = true;
      const body = slide.shapes.addTextBox(points.map(p => '• ' + p).join('\n'), {left:32, top:116, width:650, height:250});
      body.textFrame.textRange.font.size = 20;
      await context.sync();
    });
    el('preview').hidden = true;
    statusText('Diapositiva agregada al final de la presentación.');
    bitacora('insertar', { ok: true, ms: Date.now() - t0, puntos: points.length, caracteres_titulo: title.length });
  } catch (error) {
    statusText('PowerPoint: ' + error.message);
    bitacora('insertar', { nivel: 'error', ok: false, ms: Date.now() - t0, puntos: points.length, error: textoError(error), codigo: error.code });
  }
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
  fuente.size = opciones.tamano || 14;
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
  cajaTexto(shapes, cuerpo, x, y + 20, ancho, 52, { tamano: grande ? 19 : 14, color: COLORES.tinta });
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
  if (borrador.diapositivas.some(d => Object.keys(camposDeck).some(k => !d[k]))) {
    return statusText('Completa el título, la lectura, el riesgo y el siguiente paso de cada diapositiva.');
  }
  const t0 = Date.now();
  ocupacion(true);
  try {
    await PowerPoint.run(async context => {
      const slides = context.presentation.slides;
      let n = 0;
      for (const d of borrador.diapositivas) renderizarAnalisis(slides.add().shapes, d, ++n);
      for (const ms of grupos(todasLasFuentes(borrador), 4)) renderizarFuentes(slides.add().shapes, ms, borrador, ++n);
      for (const ps of grupos(borrador.pendientes, 3)) renderizarPendientes(slides.add().shapes, ps, ++n);
      await context.sync();
    });
    const n = numeroDiapositivas(borrador);
    el('preview-deck').hidden = true;
    deck = null;
    statusText('Se agregaron ' + n + ' diapositivas editables al final de la presentación.');
    bitacora('insertar', { ok: true, ms: Date.now() - t0, modo: 'presentacion', diapositivas: n });
  } catch (error) {
    statusText('PowerPoint: ' + error.message + '. Revisa las diapositivas agregadas antes de reintentar.');
    bitacora('insertar', { nivel: 'error', ok: false, ms: Date.now() - t0, modo: 'presentacion', error: 'No se pudo insertar la presentación', codigo: error.code });
  } finally { ocupacion(false); }
};
