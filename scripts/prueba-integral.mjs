// Prueba integral de glm-excel y glm-ppt con los servidores REALES corriendo en esta PC.
// MISMO ARCHIVO EN AMBOS REPOSITORIOS. Antes: «npm start» en cada carpeta (Excel en 3000, PowerPoint en 3011).
//
// Uso:  npm run prueba-integral                    todo, con llamadas reales al modelo (gasta pocos tokens)
//       npm run prueba-integral -- --sin-modelo    sin llamar al modelo
//       npm run prueba-integral -- --solo excel    (o --solo ppt)
//       npm run prueba-integral -- --guardar       además escribe docs/pruebas/AAAA-MM-DD-prueba-integral.md
// Cada resultado queda también en la bitácora (logs/, origen «prueba»), así «npm run logs» lo muestra.
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import https from "node:https";
import http from "node:http";
import { fileURLToPath } from "node:url";
import { crearBitacora, fechaLocal } from "../bitacora.mjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const PKG = JSON.parse(fs.readFileSync(path.join(ROOT, "package.json"), "utf8"));
const args = process.argv.slice(2);
const opt = (n) => { const i = args.indexOf("--" + n); return i < 0 ? false : (args[i + 1] && !args[i + 1].startsWith("--") ? args[i + 1] : true); };
const SIN_MODELO = !!opt("sin-modelo");
const SOLO = opt("solo");
const REPOS = { "glm-excel": path.resolve(ROOT, "..", "glm-excel"), "glm-ppt": path.resolve(ROOT, "..", "glm-ppt") };
REPOS[PKG.name] = ROOT;
const DIR_CERTS = path.join(os.homedir(), ".office-addin-dev-certs");
const CA = ["ca.crt", "localhost.crt"].map((f) => path.join(DIR_CERTS, f)).find((f) => fs.existsSync(f));

function leerEnv(dir) {
  const f = path.join(dir, ".env");
  if (!fs.existsSync(f)) return null;
  const o = {};
  for (const l of fs.readFileSync(f, "utf8").split(/\r?\n/)) { const m = /^\s*([\w.]+)\s*=\s*(.*)\s*$/.exec(l); if (m) o[m[1]] = m[2].replace(/^["']|["']$/g, ""); }
  return o;
}
// Pedido HTTPS local que confía en el certificado de desarrollo de Office (o, si no está, en cualquiera: es localhost).
function pedir(url, { method = "GET", headers = {}, body, timeout = 90000 } = {}) {
  headers = { "X-Glm-Prueba": "1", ...headers };  // los servidores marcan estos pedidos como de prueba en la bitácora
  return new Promise((ok) => {
    const u = new URL(url), mod = u.protocol === "https:" ? https : http, t0 = Date.now();
    const req = mod.request(u, { method, headers, timeout, ...(u.protocol === "https:" ? (CA ? { ca: fs.readFileSync(CA) } : { rejectUnauthorized: false }) : {}) }, (res) => {
      let d = ""; res.setEncoding("utf8"); res.on("data", (c) => (d += c));
      res.on("end", () => { let json = null; try { json = JSON.parse(d); } catch { /* texto */ } ok({ status: res.statusCode, texto: d, json, ms: Date.now() - t0 }); });
    });
    req.on("timeout", () => req.destroy(new Error("tiempo agotado")));
    req.on("error", (e) => {
      // Certificado no confiable para Node: reintenta sin validar (sigue siendo localhost) y lo informa.
      if (/self.signed|certificate|unable to verify/i.test(e.message) && !headers["x-sin-validar"]) {
        const h = { ...headers, "x-sin-validar": "1" };
        const r2 = mod.request(u, { method, headers: h, timeout, rejectUnauthorized: false }, (res) => {
          let d = ""; res.setEncoding("utf8"); res.on("data", (c) => (d += c));
          res.on("end", () => { let json = null; try { json = JSON.parse(d); } catch { /* texto */ } ok({ status: res.statusCode, texto: d, json, ms: Date.now() - t0, certificadoNoValidado: true }); });
        });
        r2.on("error", (e2) => ok({ status: 0, error: e2.message, ms: Date.now() - t0 }));
        if (body) r2.write(body);
        r2.end();
        return;
      }
      ok({ status: 0, error: e.message, ms: Date.now() - t0 });
    });
    if (body) req.write(body);
    req.end();
  });
}

const resultados = [];
const bit = crearBitacora({ dir: path.join(ROOT, "logs"), app: PKG.name, version: PKG.version });
function marcar(grupo, nombre, estado, detalle = "", ayuda = "") {
  resultados.push({ grupo, nombre, estado, detalle, ayuda });
  bit.escribir({ origen: "prueba", tipo: "prueba_integral", nivel: estado === "falla" ? "error" : estado === "aviso" ? "aviso" : "info", grupo, nombre, estado, detalle: String(detalle).slice(0, 300) });
  const icono = { ok: "✓", falla: "✗", aviso: "!", omitida: "–" }[estado];
  console.log(`  ${icono} ${nombre}${detalle ? " · " + detalle : ""}${estado === "falla" && ayuda ? "\n      → " + ayuda : ""}`);
}

async function entorno() {
  console.log("\nEntorno");
  const v = Number(process.versions.node.split(".")[0]);
  marcar("entorno", "Node.js " + process.version, v >= 20 ? "ok" : "falla", "", "Instala Node.js 20 o posterior.");
  marcar("entorno", "Certificados de desarrollo de Office", fs.existsSync(path.join(DIR_CERTS, "localhost.crt")) ? "ok" : "falla", DIR_CERTS, "Ejecuta «npm run certs» en cualquiera de los dos repositorios.");
  for (const [app, dir] of Object.entries(REPOS)) {
    if (SOLO && !app.endsWith(SOLO)) continue;
    if (!fs.existsSync(dir)) { marcar("entorno", `${app}: carpeta`, "aviso", `no está en ${dir}`, "Clona los dos repositorios en la misma carpeta (proyectos/glm-excel y proyectos/glm-ppt)."); continue; }
    const env = leerEnv(dir);
    if (!env) marcar("entorno", `${app}: .env`, "falla", "no existe", `En ${dir}: Copy-Item .env.example .env y completa LLM_API_KEY.`);
    else marcar("entorno", `${app}: .env`, env.LLM_API_KEY ? "ok" : "falla", `key ${env.LLM_API_KEY ? "cargada" : "VACÍA"} · modelo ${env.LLM_MODEL || "(por defecto)"}`, "Completa LLM_API_KEY en .env.");
    try { const p = JSON.parse(fs.readFileSync(path.join(dir, "package.json"), "utf8")); marcar("entorno", `${app}: versión en disco`, "ok", p.version); } catch { /* sin package */ }
  }
}

async function excel() {
  console.log("\nGLM para Excel (servidor)");
  const env = leerEnv(REPOS["glm-excel"]) || {};
  const puerto = Number(env.PORT || 3000);
  let base = `https://localhost:${puerto}`;
  let r = await pedir(base + "/api/config");
  if (r.status === 0) { const r2 = await pedir(`http://localhost:${puerto}/api/config`); if (r2.status) { base = `http://localhost:${puerto}`; r = r2; } }
  if (r.status !== 200) return marcar("excel", "Servidor en el puerto " + puerto, "falla", r.error || "HTTP " + r.status, "Abre una ventana en glm-excel y ejecuta «npm start».");
  const c = r.json || {};
  marcar("excel", "Servidor en " + base, base.startsWith("https") ? "ok" : "aviso", `v${c.version} · ${c.provider} · ${c.model}${r.certificadoNoValidado ? " · certificado no validado por Node" : ""}`, "Excel necesita HTTPS: ejecuta «npm run certs».");
  marcar("excel", "Key del proveedor", c.hasKey ? "ok" : "falla", "", "Completa LLM_API_KEY en glm-excel/.env y reinicia «npm start».");
  marcar("excel", "Python", c.python?.disponible ? "ok" : "aviso", c.python?.disponible ? c.python.version : "no encontrado (ejecutar_python no funcionará)");
  const enDisco = JSON.parse(fs.readFileSync(path.join(REPOS["glm-excel"], "package.json"), "utf8")).version;
  marcar("excel", "Servidor actualizado", c.version === enDisco ? "ok" : "falla", `corre v${c.version}, en disco v${enDisco}`, "Cierra la ventana del servidor y vuelve a ejecutar «npm start».");
  const pag = await pedir(base + "/taskpane.html?_host_Info=Excel$Win32$16.01$es-ES$$$$0");
  marcar("excel", "Panel (taskpane.html con ?_host_Info)", pag.status === 200 ? "ok" : "falla", "HTTP " + pag.status);
  const g = await pedir(base + "/api/guias"), s = await pedir(base + "/api/skills");
  marcar("excel", "Guías y skills", g.status === 200 && s.status === 200 ? "ok" : "falla", `${(g.json || []).length} guías · ${(s.json || []).length} skills`);
  const p = await pedir(base + "/api/paneles");
  if (p.status === 200) {
    const ps = p.json.paneles || [];
    marcar("excel", "Paneles abiertos (trabajo entre libros)", ps.length ? "ok" : "aviso", ps.length ? ps.map((x) => `${x.libro} (${x.app})`).join(", ") : "ninguno: abre el panel de GLM en Excel para probar el relevo");
  } else marcar("excel", "Relevo entre libros", "falla", "HTTP " + p.status, "Servidor anterior a v0.8: reinicia «npm start».");
  const l = await pedir(base + "/api/logs?n=1");
  marcar("excel", "Bitácora del servidor", l.status === 200 && l.json?.carpeta ? "ok" : "falla", l.json?.carpeta ? `${l.json.carpeta} (nivel ${l.json.nivel})` : "HTTP " + l.status, "Servidor sin bitácora: actualiza (git pull) y reinicia.");
  const bloq = await pedir(base + "/api/config", { headers: { Origin: "https://otra-pagina.com" } });
  marcar("excel", "Bloquea otras páginas (regla de origen)", bloq.status === 403 ? "ok" : "falla", "HTTP " + bloq.status, "La regla de origen no está activa: revisa origenPermitido en server.mjs.");
  if (SIN_MODELO) return marcar("excel", "Llamada real al modelo", "omitida", "--sin-modelo");
  const m = await pedir(base + "/api/chat", { method: "POST", headers: { "Content-Type": "application/json" }, timeout: 180000,
    body: JSON.stringify({ messages: [{ role: "user", content: "Prueba de conexión. Responde solo: OK" }], stream: false, max_tokens: 2000 }) });
  const txt = m.json?.choices?.[0]?.message?.content || "";
  marcar("excel", "Llamada real al modelo", m.status === 200 && txt ? "ok" : "falla", m.status === 200 ? `${(m.ms / 1000).toFixed(1)} s · «${txt.trim().slice(0, 40)}» · ${m.json?.usage?.total_tokens ?? "?"} tokens` : (m.json?.error || m.error || "HTTP " + m.status) + (m.json?.detail ? " · " + String(m.json.detail).slice(0, 160) : ""),
    "Revisa la key, el modelo y LLM_BASE_URL en glm-excel/.env; el detalle trae la respuesta del proveedor.");
}

async function ppt() {
  console.log("\nGLM para PowerPoint (servidor)");
  const base = "https://localhost:3011", origen = { Origin: base };
  const r = await pedir(base + "/?_host_Info=PowerPoint$Win32$16.01$es-ES$$$$0");
  if (r.status === 0) return marcar("ppt", "Servidor en el puerto 3011", "falla", r.error, "Abre una ventana en glm-ppt y ejecuta «npm start».");
  marcar("ppt", "Panel (/?_host_Info)", r.status === 200 ? "ok" : "falla", "HTTP " + r.status, "Actualiza glm-ppt (git pull) y reinicia: versiones anteriores daban 403 con ?_host_Info.");
  const s = await pedir(base + "/api/salud");
  if (s.status !== 200) marcar("ppt", "Estado del servidor (/api/salud)", "falla", "HTTP " + s.status, "glm-ppt anterior a v0.2: haz git pull y reinicia «npm start».");
  else {
    const enDisco = fs.existsSync(path.join(REPOS["glm-ppt"], "package.json")) ? JSON.parse(fs.readFileSync(path.join(REPOS["glm-ppt"], "package.json"), "utf8")).version : s.json.version;
    marcar("ppt", "Servidor", s.json.version === enDisco ? "ok" : "falla", `v${s.json.version} (en disco v${enDisco}) · ${s.json.proveedor} · ${s.json.modelo}`, "Cierra la ventana del servidor y vuelve a ejecutar «npm start».");
    marcar("ppt", "Key del proveedor", s.json.key ? "ok" : "falla", "", "Completa LLM_API_KEY en glm-ppt/.env y reinicia.");
    const l = await pedir(base + "/api/logs?n=1");
    marcar("ppt", "Bitácora del servidor", l.status === 200 && l.json?.carpeta ? "ok" : "falla", l.json?.carpeta || "HTTP " + l.status);
  }
  const ajeno = await pedir(base + "/draft", { method: "POST", headers: { Origin: "https://otra-pagina.com" }, body: "x" });
  marcar("ppt", "Bloquea otras páginas (regla de origen)", ajeno.status === 403 ? "ok" : "falla", "HTTP " + ajeno.status);
  if (SIN_MODELO) return marcar("ppt", "Borrador real con el modelo", "omitida", "--sin-modelo");
  const d = await pedir(base + "/draft", { method: "POST", headers: { ...origen, "Content-Type": "text/plain; charset=utf-8" }, timeout: 180000,
    body: "Diapositiva de prueba: ventas 2027 de S/ 1,2 millones, margen bruto 35 %, tres tiendas nuevas." });
  const ok = d.status === 200 && d.json && typeof d.json.title === "string" && Array.isArray(d.json.bullets);
  marcar("ppt", "Borrador real con el modelo", ok ? "ok" : "falla", ok ? `${(d.ms / 1000).toFixed(1)} s · «${d.json.title.slice(0, 50)}» · ${d.json.bullets.length} puntos` : (d.texto || d.error || "").slice(0, 200),
    "Revisa la key y el modelo en glm-ppt/.env; el detalle trae el error.");
  if (ok) marcar("ppt", "El borrador conserva las cifras", /1,2|35/.test(JSON.stringify(d.json)) ? "ok" : "aviso", /1,2|35/.test(JSON.stringify(d.json)) ? "" : "el modelo no repitió «1,2» ni «35»");
}

async function integracion() {
  console.log("\nIntegración Excel ↔ PowerPoint");
  marcar("integracion", "PowerPoint registrado en el relevo de Excel", "omitida", "pendiente: GLM-ppt aún no se registra como panel (siguiente etapa)");
}

function informe() {
  const n = (e) => resultados.filter((r) => r.estado === e).length;
  const L = [`# Prueba integral · ${new Date().toLocaleString("es-PE")}`, "", `Ejecutada desde ${PKG.name} v${PKG.version}${SIN_MODELO ? " (sin modelo)" : ""}. ✓ ${n("ok")} · ✗ ${n("falla")} · ! ${n("aviso")} · – ${n("omitida")}`, "",
    "| Grupo | Prueba | Resultado | Detalle | Qué hacer |", "|---|---|---|---|---|"];
  for (const r of resultados) L.push(`| ${r.grupo} | ${r.nombre} | ${{ ok: "✓", falla: "✗", aviso: "!", omitida: "–" }[r.estado]} | ${String(r.detalle).replace(/\|/g, "/")} | ${r.estado === "falla" ? r.ayuda : ""} |`);
  return L.join("\n") + "\n";
}

console.log(`Prueba integral (${PKG.name} v${PKG.version})${SIN_MODELO ? " · sin modelo" : ""}`);
await entorno();
if (!SOLO || SOLO === "excel") await excel();
if (!SOLO || SOLO === "ppt") await ppt();
if (!SOLO) await integracion();
const fallas = resultados.filter((r) => r.estado === "falla").length;
console.log(`\n${fallas ? "✗ " + fallas + " prueba(s) fallaron" : "✓ Todo en orden"} · ${resultados.length} pruebas · resultados también en logs/ (npm run logs)`);
if (opt("guardar")) {
  const dir = path.join(ROOT, "docs", "pruebas"); fs.mkdirSync(dir, { recursive: true });
  const f = path.join(dir, `${fechaLocal()}-prueba-integral.md`);
  fs.writeFileSync(f, informe(), "utf8");
  console.log("Guardado: " + path.relative(ROOT, f));
}
process.exitCode = fallas ? 1 : 0;
