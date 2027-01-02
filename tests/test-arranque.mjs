// Arranque sin cerrar el proceso: lo usa el lanzador de Yupana (glm-excel/yupana.mjs), que abre Excel, Word
// y PowerPoint en un solo proceso. Un error de PowerPoint tiene que volver como mensaje, no tumbar a los demás.
import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { arrancar, revisarArranque, PUERTO } from '../server.mjs';

const BUENO = { LLM_BASE_URL: 'https://prov.test/v1', LLM_MODEL: 'glm-prueba', LLM_API_KEY: 'k-secreta', LOGS_DIR: '' };
const silencio = () => {};

test('revisarArranque: cada configuración incompleta o peligrosa devuelve su mensaje', () => {
  assert.match(revisarArranque({ baseUrl: 'x', model: 'm', apiKey: 'k', urlInvalida: true }).error, /no es válida/);
  assert.match(revisarArranque({ baseUrl: 'x', model: 'm', apiKey: 'k', sinKeyPorProveedor: true }).error, /otro proveedor/);
  assert.match(revisarArranque({ baseUrl: 'x' }).error, /Falta la configuración/);
  assert.equal(revisarArranque({ baseUrl: 'x', model: 'm', apiKey: 'k' }).error, undefined);
});

test('arrancar: sin certificados devuelve el error en vez de cerrar el proceso', async () => {
  const r = await arrancar({ entorno: BUENO, certs: null, log: silencio, avisarExcel: false });
  assert.match(r.error, /certificados/);
});

test('arrancar: escucha y sirve el panel; un puerto ocupado vuelve como mensaje', async () => {
  const uno = await arrancar({ entorno: BUENO, puerto: 0, crearServidor: h => http.createServer(h), log: silencio, avisarExcel: false });
  assert.ok(uno.server, uno.error);
  const puerto = uno.server.address().port;
  const r = await fetch(`http://localhost:${puerto}/`);
  assert.equal(r.status, 200);
  assert.match(await r.text(), /<html/i);
  const dos = await arrancar({ entorno: BUENO, puerto, crearServidor: h => http.createServer(h), log: silencio, avisarExcel: false });
  assert.match(dos.error, new RegExp(`puerto ${puerto} ya está en uso`));
  await new Promise(ok => uno.server.close(ok));
  assert.equal(PUERTO, 3011);
});
test('arrancar: un certificado dañado o un puerto inválido vuelven como mensaje, sin excepción', async () => {
  const malo = await arrancar({ entorno: BUENO, certs: { key: 'no es un certificado', cert: 'tampoco' }, log: silencio, avisarExcel: false });
  assert.match(malo.error, /certificado dañado/);
  const puerto = await arrancar({ entorno: BUENO, puerto: 99999, crearServidor: h => http.createServer(h), log: silencio, avisarExcel: false });
  assert.match(puerto.error, /No pude abrir el servidor/);
});

test('un LOGS_DIR relativo se resuelve desde la carpeta de PowerPoint, no desde donde se lanzó', async () => {
  const { getConfig } = await import('../server.mjs');
  const path = await import('node:path');
  const { fileURLToPath } = await import('node:url');
  const raiz = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
  assert.equal(getConfig({ LOGS_DIR: 'mis-logs' }).logsDir, path.join(raiz, 'mis-logs'));
});

test('package.json declara la versión 1 del contrato de arranque que busca el lanzador de Yupana', async () => {
  const fs = await import('node:fs');
  const pkg = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
  assert.equal(pkg.name, 'glm-ppt');
  assert.deepEqual(pkg.yupana, { arranque: 1 });
  assert.equal(typeof arrancar, 'function');
});

test('arrancar: un certificado que existe pero no se puede leer vuelve como mensaje, sin excepción', async () => {
  const fs = await import('node:fs');
  const os = await import('node:os');
  const path = await import('node:path');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'certs-'));
  fs.mkdirSync(path.join(dir, 'localhost.key'));          // existe, pero es una carpeta: leerla lanza EISDIR
  fs.writeFileSync(path.join(dir, 'localhost.crt'), 'x');
  const r = await arrancar({ entorno: BUENO, dirCerts: dir, log: silencio, avisarExcel: false });
  assert.match(r.error, /certificado/);
});
