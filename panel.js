const el = id => document.getElementById(id);
const statusText = message => { el('status').textContent = message; };
Office.onReady(info => {
  el('insert').disabled = info.host !== Office.HostType.PowerPoint || !Office.context.requirements.isSetSupported('PowerPointApi', '1.4');
});
el('generate').onclick = async () => {
  const prompt = el('prompt').value.trim();
  if (!prompt) return statusText('Escribe el contenido o la instrucción.');
  el('generate').disabled = true;
  el('preview').hidden = true;
  statusText('Preparando borrador…');
  try {
    const response = await fetch('/draft', {method:'POST', body:prompt});
    if (!response.ok) throw Error(await response.text() || 'Error al generar el borrador.');
    const draft = await response.json();
    el('title').value = draft.title;
    el('body').value = draft.bullets.join('\n');
    el('preview').hidden = false;
    statusText('Revisa el texto antes de insertarlo.');
  } catch (error) { statusText(error.message); }
  finally { el('generate').disabled = false; }
};
el('insert').onclick = async () => {
  const title = el('title').value.trim();
  const points = el('body').value.split('\n').map(s => s.trim()).filter(Boolean);
  if (!title || !points.length) return statusText('Completa el título y al menos un punto.');
  el('insert').disabled = true;
  el('generate').disabled = true;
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
  } catch (error) { statusText('PowerPoint: ' + error.message); }
  finally { el('insert').disabled = false; el('generate').disabled = false; }
};
