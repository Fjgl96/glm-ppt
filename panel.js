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
Office.onReady(info => {
  const soportado = info.host === Office.HostType.PowerPoint && Office.context.requirements.isSetSupported('PowerPointApi', '1.4');
  el('insert').disabled = !soportado;
  const d = Office.context?.diagnostics || {};
  bitacora('panel_abierto', { nivel: soportado ? 'info' : 'aviso', host: String(info.host || ''), plataforma: d.platform, version_office: d.version, powerpoint_api_1_4: soportado });
});
el('generate').onclick = async () => {
  const prompt = el('prompt').value.trim();
  if (!prompt) return statusText('Escribe el contenido o la instrucción.');
  el('generate').disabled = true;
  el('preview').hidden = true;
  statusText('Preparando borrador…');
  const t0 = Date.now();
  try {
    const response = await fetch('/draft', {method:'POST', body:prompt});
    if (!response.ok) throw Error(await response.text() || 'Error al generar el borrador.');
    const draft = await response.json();
    el('title').value = draft.title;
    el('body').value = draft.bullets.join('\n');
    el('preview').hidden = false;
    statusText('Revisa el texto antes de insertarlo.');
    bitacora('borrador', { ok: true, ms: Date.now() - t0, caracteres: prompt.length, puntos: draft.bullets.length, pedido: prompt.slice(0, 500) });
  } catch (error) {
    statusText(error.message);
    bitacora('borrador', { nivel: 'error', ok: false, ms: Date.now() - t0, caracteres: prompt.length, error: textoError(error), pedido: prompt.slice(0, 500) });
  }
  finally { el('generate').disabled = false; }
};
el('insert').onclick = async () => {
  const title = el('title').value.trim();
  const points = el('body').value.split('\n').map(s => s.trim()).filter(Boolean);
  if (!title || !points.length) return statusText('Completa el título y al menos un punto.');
  el('insert').disabled = true;
  el('generate').disabled = true;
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
  finally { el('insert').disabled = false; el('generate').disabled = false; }
};
