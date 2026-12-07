// Errores y avisos excluyen eventos de_prueba; estos se cuentan por separado.
// Resumen de los logs de glm-excel y glm-ppt juntos, para pruebas integrales y para que un agente
// (Zcode, OpenCode, Claude) proponga mejoras con evidencia.
// MISMO ARCHIVO EN AMBOS REPOSITORIOS. Lee logs/ de este repo y de la carpeta hermana (../glm-excel, ../glm-ppt).
//
// Uso:  npm run logs                       resumen de hoy
//       npm run logs -- --dias 7           últimos 7 días
//       npm run logs -- --sesion           solo la última sesión de cada servidor
//       npm run logs -- --json             salida en JSON (para agentes)
//       npm run logs -- --guardar          además escribe docs/pruebas/AAAA-MM-DD-resumen-logs.md (sin textos del usuario)
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { leerLogs, fechaLocal } from "../bitacora.mjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const args = process.argv.slice(2);
const opt = (n, def) => { const i = args.indexOf("--" + n); return i < 0 ? def : (args[i + 1] && !args[i + 1].startsWith("--") ? args[i + 1] : true); };
const dias = Number(opt("dias", 1)) || 1;
const carpetas = [...new Set([path.join(ROOT, "logs"), path.join(ROOT, "..", "glm-excel", "logs"), path.join(ROOT, "..", "glm-ppt", "logs")].map((d) => path.resolve(d)))];

export function resumir(eventos, { soloUltimaSesion = false } = {}) {
  if (soloUltimaSesion) {
    const ultima = {};
    for (const e of eventos) ultima[e.app] = e.sesion;
    eventos = eventos.filter((e) => ultima[e.app] === e.sesion);
  }
  const prom = (xs) => (xs.length ? Math.round(xs.reduce((a, b) => a + b, 0) / xs.length) : null);
  const p90 = (xs) => (xs.length ? [...xs].sort((a, b) => a - b)[Math.floor(xs.length * 0.9)] : null);
  const num = (xs) => xs.filter((x) => typeof x === "number" && isFinite(x));
  const r = { desde: eventos[0]?.ts, hasta: eventos.at(-1)?.ts, total: eventos.length, apps: {}, modelo: {}, turnos: {}, herramientas: [], ppt: {}, entre_libros: {}, errores: [], senales: [] };
  for (const e of eventos) {
    const a = (r.apps[e.app] ||= { eventos: 0, sesiones: new Set(), versiones: new Set(), errores: 0, avisos: 0, de_prueba: 0 });
    a.eventos++; a.sesiones.add(e.sesion); a.versiones.add(e.version);
    if (e.de_prueba) a.de_prueba++;
    else if (e.nivel === "error") a.errores++;
    else if (e.nivel === "aviso") a.avisos++;
  }
  for (const k of Object.keys(r.apps)) { r.apps[k].sesiones = r.apps[k].sesiones.size; r.apps[k].versiones = [...r.apps[k].versiones]; }

  for (const app of Object.keys(r.apps)) {
    const ll = eventos.filter((e) => e.app === app && e.tipo === "llamada_modelo");
    if (!ll.length) continue;
    const ms = num(ll.map((e) => e.ms));
    r.modelo[app] = {
      llamadas: ll.length, errores: ll.filter((e) => e.nivel === "error").length, cortadas: ll.filter((e) => e.cortado).length,
      ms_promedio: prom(ms), ms_p90: p90(ms), mas_de_60s: ms.filter((x) => x > 60000).length,
      tokens_entrada: num(ll.map((e) => e.tokens_entrada)).reduce((a, b) => a + b, 0), tokens_salida: num(ll.map((e) => e.tokens_salida)).reduce((a, b) => a + b, 0),
      modelos: [...new Set(ll.map((e) => e.modelo).filter(Boolean))], status_error: [...new Set(ll.filter((e) => e.nivel === "error" && e.status).map((e) => e.status))],
    };
  }
  const turnos = eventos.filter((e) => e.tipo === "turno");
  for (const t of turnos) {
    const m = (r.turnos[t.modo || "error"] ||= { n: 0, ok: 0, fallidos: 0, detenidos: 0, limite: 0, segundos: [], pasos: [], herramientas_fallidas: 0 });
    m.n++;
    if (t.ok) m.ok++; else if (t.detenido) m.detenidos++; else m.fallidos++;
    if (t.limite) m.limite++;
    if (typeof t.segundos === "number") m.segundos.push(t.segundos);
    if (typeof t.pasos === "number") m.pasos.push(t.pasos);
    m.herramientas_fallidas += t.fallidas || 0;
  }
  for (const m of Object.values(r.turnos)) {
    m.segundos_promedio = m.segundos.length ? Math.round(m.segundos.reduce((a, b) => a + b, 0) / m.segundos.length) : null;
    m.pasos_promedio = m.pasos.length ? Math.round(m.pasos.reduce((a, b) => a + b, 0) / m.pasos.length * 10) / 10 : null;
    delete m.segundos; delete m.pasos;
  }
  const porHerr = {};
  for (const e of eventos.filter((x) => x.tipo === "herramienta")) {
    const h = (porHerr[e.nombre] ||= { nombre: e.nombre, usos: 0, fallas: 0, ms: [], errores: {} });
    h.usos++;
    if (typeof e.ms === "number") h.ms.push(e.ms);
    if (!e.ok) { h.fallas++; const k = normalizarError(e.error); h.errores[k] = (h.errores[k] || 0) + 1; }
  }
  r.herramientas = Object.values(porHerr).map((h) => ({
    nombre: h.nombre, usos: h.usos, fallas: h.fallas, pct_falla: Math.round(h.fallas / h.usos * 100), ms_promedio: prom(h.ms),
    errores_frecuentes: Object.entries(h.errores).sort((a, b) => b[1] - a[1]).slice(0, 3).map(([k, v]) => `${v}× ${k}`),
  })).sort((a, b) => b.fallas - a.fallas || b.usos - a.usos);
  const pp = eventos.filter((e) => e.app === "glm-ppt");
  for (const tipo of ["borrador", "insertar", "panel_abierto"]) {
    const xs = pp.filter((e) => e.tipo === tipo);
    if (xs.length) r.ppt[tipo] = { n: xs.length, ok: xs.filter((e) => e.ok !== false).length, ms_promedio: prom(num(xs.map((e) => e.ms))), errores: [...new Set(xs.filter((e) => e.ok === false).map((e) => normalizarError(e.error)))].slice(0, 5) };
  }
  const el = eventos.filter((e) => e.tipo === "entre_libros");
  if (el.length) r.entre_libros = { pedidos: el.length, fallidos: el.filter((e) => !e.ok).length, ms_promedio: prom(num(el.map((e) => e.ms))), herramientas: [...new Set(el.map((e) => e.herramienta))] };
  r.errores = eventos.filter((e) => (e.nivel === "error" || (e.nivel === "aviso" && e.tipo !== "herramienta")) && !e.de_prueba).slice(-20)
    .map((e) => ({ ts: e.ts, app: e.app, origen: e.origen, tipo: e.tipo, detalle: String(e.error || e.mensaje || e.cortado || (e.nombre ? e.nombre + (e.detalle ? ": " + e.detalle : "") : "") || e.ruta || e.status || "").slice(0, 200) }));

  // Señales para mejorar: heurísticas simples, cada una con su evidencia.
  for (const h of r.herramientas) if (h.usos >= 3 && h.pct_falla >= 20) r.senales.push(`La herramienta ${h.nombre} falla ${h.pct_falla} % (${h.fallas}/${h.usos}). Errores: ${h.errores_frecuentes.join(" | ")}`);
  for (const [modo, m] of Object.entries(r.turnos)) {
    if (m.limite) r.senales.push(`${m.limite} turno(s) de ${modo} llegaron al límite de pasos.`);
    if (m.fallidos) r.senales.push(`${m.fallidos} turno(s) de ${modo} terminaron con error.`);
  }
  for (const [app, m] of Object.entries(r.modelo)) {
    if (m.errores) r.senales.push(`${app}: ${m.errores} llamada(s) al modelo con error (status ${m.status_error.join(", ") || "?"}).`);
    if (m.mas_de_60s) r.senales.push(`${app}: ${m.mas_de_60s} llamada(s) al modelo tardaron más de 60 s (p90 ${Math.round(m.ms_p90 / 1000)} s).`);
    if (m.cortadas) r.senales.push(`${app}: ${m.cortadas} respuesta(s) del modelo se cortaron.`);
  }
  const js = eventos.filter((e) => e.tipo === "error_panel");
  if (js.length) r.senales.push(`${js.length} error(es) de JavaScript en los paneles: ${[...new Set(js.map((e) => normalizarError(e.error)))].slice(0, 3).join(" | ")}`);
  for (const [tipo, x] of Object.entries(r.ppt)) if (x.n - x.ok) r.senales.push(`PowerPoint: ${x.n - x.ok} de ${x.n} «${tipo}» fallaron: ${x.errores.join(" | ")}`);
  if (r.entre_libros.fallidos) r.senales.push(`Entre libros: ${r.entre_libros.fallidos} de ${r.entre_libros.pedidos} pedidos fallaron.`);
  const bloq = eventos.filter((e) => e.tipo === "bloqueado" && !e.de_prueba);
  if (bloq.length) r.senales.push(`${bloq.length} pedido(s) bloqueados por la regla de origen (rutas: ${[...new Set(bloq.map((e) => e.ruta))].slice(0, 5).join(", ")}).`);
  return r;
}
// Agrupa errores parecidos: quita números, celdas y textos entre comillas.
export function normalizarError(s) {
  return String(s || "sin mensaje").replace(/«[^»]*»|"[^"]*"|'[^']*'/g, "«…»").replace(/\b[A-Z]{1,3}\d+(:[A-Z]{1,3}\d+)?\b/g, "<celda>").replace(/\d+(\.\d+)?/g, "N").slice(0, 120);
}

function texto(r) {
  const L = [];
  L.push(`# Resumen de logs (${r.desde ? r.desde.slice(0, 16).replace("T", " ") : "—"} → ${r.hasta ? r.hasta.slice(0, 16).replace("T", " ") : "—"} UTC)`, "");
  if (!r.total) { L.push("Sin eventos. Usa los complementos (o corre «npm run prueba-integral») y vuelve a intentar."); return L.join("\n"); }
  L.push("## Aplicaciones", "| App | Versión | Sesiones | Eventos | Errores | Avisos | De prueba |", "|---|---|---|---|---|---|---|");
  for (const [k, a] of Object.entries(r.apps)) L.push(`| ${k} | ${a.versiones.join(", ")} | ${a.sesiones} | ${a.eventos} | ${a.errores} | ${a.avisos} | ${a.de_prueba} |`);
  L.push("", "## Señales para mejorar");
  L.push(...(r.senales.length ? r.senales.map((s) => "- " + s) : ["- Ninguna señal automática."]));
  if (Object.keys(r.modelo).length) {
    L.push("", "## Llamadas al modelo", "| App | Llamadas | Errores | Cortadas | Prom. s | p90 s | Tokens entrada | Tokens salida | Modelos |", "|---|---|---|---|---|---|---|---|---|");
    for (const [k, m] of Object.entries(r.modelo)) L.push(`| ${k} | ${m.llamadas} | ${m.errores} | ${m.cortadas} | ${m.ms_promedio != null ? (m.ms_promedio / 1000).toFixed(1) : "—"} | ${m.ms_p90 != null ? (m.ms_p90 / 1000).toFixed(1) : "—"} | ${m.tokens_entrada} | ${m.tokens_salida} | ${m.modelos.join(", ")} |`);
  }
  if (Object.keys(r.turnos).length) {
    L.push("", "## Turnos del panel de Excel", "| Modo | Turnos | OK | Con error | Detenidos | Al límite | Prom. s | Prom. pasos | Herramientas fallidas |", "|---|---|---|---|---|---|---|---|---|");
    for (const [k, m] of Object.entries(r.turnos)) L.push(`| ${k} | ${m.n} | ${m.ok} | ${m.fallidos} | ${m.detenidos} | ${m.limite} | ${m.segundos_promedio ?? "—"} | ${m.pasos_promedio ?? "—"} | ${m.herramientas_fallidas} |`);
  }
  if (r.herramientas.length) {
    L.push("", "## Herramientas", "| Herramienta | Usos | Fallas | % | Prom. ms | Errores frecuentes |", "|---|---|---|---|---|---|");
    for (const h of r.herramientas) L.push(`| ${h.nombre} | ${h.usos} | ${h.fallas} | ${h.pct_falla} | ${h.ms_promedio ?? "—"} | ${h.errores_frecuentes.join("<br>")} |`);
  }
  if (Object.keys(r.ppt).length) {
    L.push("", "## PowerPoint", "| Acción | Veces | OK | Prom. ms | Errores |", "|---|---|---|---|---|");
    for (const [k, x] of Object.entries(r.ppt)) L.push(`| ${k} | ${x.n} | ${x.ok} | ${x.ms_promedio ?? "—"} | ${x.errores.join("<br>")} |`);
  }
  if (r.entre_libros.pedidos) L.push("", `## Entre libros`, `${r.entre_libros.pedidos} pedidos, ${r.entre_libros.fallidos} fallidos, ${r.entre_libros.ms_promedio} ms promedio (${r.entre_libros.herramientas.join(", ")}).`);
  if (r.errores.length) {
    L.push("", "## Últimos errores y avisos", "| Hora (UTC) | App | Origen | Tipo | Detalle |", "|---|---|---|---|---|");
    for (const e of r.errores) L.push(`| ${e.ts.slice(5, 19).replace("T", " ")} | ${e.app} | ${e.origen} | ${e.tipo} | ${e.detalle.replace(/\|/g, "/").replace(/\n/g, " ")} |`);
  }
  return L.join("\n");
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const eventos = leerLogs(carpetas, { dias });
  const r = resumir(eventos, { soloUltimaSesion: !!opt("sesion", false) });
  if (opt("json", false)) console.log(JSON.stringify(r, null, 2));
  else {
    console.log(texto(r));
    console.log("\nCarpetas leídas: " + carpetas.filter((d) => fs.existsSync(d)).join(" · "));
  }
  if (opt("guardar", false)) {
    const dir = path.join(ROOT, "docs", "pruebas");
    fs.mkdirSync(dir, { recursive: true });
    const f = path.join(dir, `${fechaLocal()}-resumen-logs.md`);
    fs.writeFileSync(f, texto(r) + "\n", "utf8");
    console.log("Guardado: " + path.relative(ROOT, f));
  }
}
