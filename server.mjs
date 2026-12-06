import https from 'node:https';
import { readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

const cert = name => readFileSync(join(homedir(), '.office-addin-dev-certs', name));
const origin = 'https://localhost:3011';
const assets = new Map([['/', ['panel.html', 'text/html']], ['/panel.js', ['panel.js', 'text/javascript']]]);
const { LLM_BASE_URL, LLM_API_KEY, LLM_MODEL } = process.env;
if (!LLM_BASE_URL || !LLM_MODEL || !LLM_API_KEY) throw Error('Completa las variables LLM de .env.');
https.createServer({ key: cert('localhost.key'), cert: cert('localhost.crt') }, async (req, res) => {
  try {
    // Office abre el panel con parámetros (?_host_Info=PowerPoint$Win32…): se compara solo la ruta.
    const ruta = new URL(req.url, origin).pathname;
    if (req.method === 'GET' && assets.has(ruta)) {
      const [file, type] = assets.get(ruta);
      res.setHeader('Content-Type', type + '; charset=utf-8');
      return res.end(readFileSync(new URL(file, import.meta.url)));
    }
    if (req.method !== 'POST' || ruta !== '/draft' || req.headers.origin !== origin || req.headers.host !== 'localhost:3011') {
      res.writeHead(403);
      return res.end();
    }
    let input = '';
    req.setEncoding('utf8');
    for await (const chunk of req) {
      input += chunk;
      if (input.length > 16000) { res.writeHead(413); return res.end(); }
    }
    if (!input.trim()) { res.writeHead(400); return res.end(); }
    const response = await fetch(LLM_BASE_URL.replace(/\/$/, '') + '/chat/completions', {
      method: 'POST', signal: AbortSignal.timeout(120000),
      headers: { Authorization: 'Bearer ' + LLM_API_KEY, 'Content-Type': 'application/json' },
      body: JSON.stringify({ model: LLM_MODEL, messages: [
        {role:'system', content:'Redacta una diapositiva en el idioma del pedido. Devuelve solo JSON con title (texto breve) y bullets (1 a 4 textos breves). Conserva las cifras del usuario y evita inventar datos.'},
        {role:'user', content:input}
      ]})
    });
    if (!response.ok) throw Error('El proveedor respondió con HTTP ' + response.status);
    const content = (await response.json()).choices?.[0]?.message?.content;
    const draft = JSON.parse(content.trim().replace(/^\x60\x60\x60(?:json)?\s*|\s*\x60\x60\x60$/gi, ''));
    if (typeof draft.title !== 'string' || !draft.title.trim() || !Array.isArray(draft.bullets) || draft.bullets.length < 1 || draft.bullets.length > 4 || !draft.bullets.every(x => typeof x === 'string' && x.trim())) throw Error('Formato de borrador inválido');
    res.setHeader('Content-Type','application/json');
    res.end(JSON.stringify(draft));
  } catch (error) {
    res.writeHead(502);
    res.end(error.message.startsWith('El proveedor') ? error.message : 'No se pudo obtener el borrador. Revisa la conexión y vuelve a intentar.');
  }
}).on('error', error => {
  if (error.code !== 'EADDRINUSE') throw error;
  console.error('El puerto 3011 ya está en uso: probablemente GLM para PowerPoint ya está corriendo en otra ventana.\n' +
    'Ciérrala (Ctrl+C) o, en PowerShell: Get-NetTCPConnection -LocalPort 3011 -State Listen | ForEach-Object { Stop-Process -Id $_.OwningProcess -Force }');
  process.exit(1);
}).listen(3011, 'localhost', () => console.log('GLM para PowerPoint listo en ' + origin));
