// Bitácora: logs estructurados (JSONL, una línea por evento) compartidos por glm-excel y glm-ppt.
// MISMO ARCHIVO EN AMBOS REPOSITORIOS: si lo cambias en uno, cópialo al otro.
//
// Archivo: logs/<app>-AAAA-MM-DD.jsonl (fecha local). Cada evento lleva siempre:
//   ts (ISO), app, version, sesion (id de este arranque del servidor), origen (servidor | panel | prueba),
//   tipo (p. ej. llamada_modelo, herramienta, turno), nivel (error | aviso | info | debug)
// y los campos propios del tipo (ver AGENTS.md, sección «Logs»).
// Nivel con LOG_NIVEL en .env: off | error | info (por defecto) | debug (agrega textos de pedidos, recortados).
// Nunca se guardan keys ni encabezados de autorización.
import fs from "node:fs";
import path from "node:path";

export const NIVELES = { off: 0, error: 1, aviso: 2, info: 2, debug: 3 };
const SECRETO = /api_?key|apikey|password|contrase|secret|authorization|bearer|cookie/i;

// Copia segura y acotada de un objeto: sin secretos, textos de hasta 1000 caracteres, listas de hasta 50.
export function limpiar(v, prof = 0) {
  if (v == null || typeof v === "number" || typeof v === "boolean") return v;
  if (typeof v === "string") return v.length > 1000 ? v.slice(0, 1000) + "…" : v;
  if (prof > 3) return "[…]";
  if (Array.isArray(v)) return v.slice(0, 50).map((x) => limpiar(x, prof + 1));
  if (typeof v === "object") {
    const o = {};
    for (const k of Object.keys(v).slice(0, 60)) if (!SECRETO.test(k)) o[k] = limpiar(v[k], prof + 1);
    return o;
  }
  return String(v);
}

export function fechaLocal(d = new Date()) { return d.toLocaleDateString("sv-SE"); }

export function crearBitacora({ dir, app, version, nivel = "info", memoria = 1000, consola = false } = {}) {
  const umbral = NIVELES[nivel] ?? NIVELES.info;
  const sesion = fechaLocal().replace(/-/g, "") + "-" + new Date().toTimeString().slice(0, 8).replace(/:/g, "") + "-" + Math.random().toString(36).slice(2, 6);
  const ultimos = [];
  let avisado = false;
  function escribir(ev = {}) {
    const nivelEv = NIVELES[ev.nivel] !== undefined && ev.nivel !== "off" ? ev.nivel : "info";
    if (!umbral || NIVELES[nivelEv] > umbral) return null;
    const ahora = new Date();
    const reg = { ts: ahora.toISOString(), app, version, sesion, origen: "servidor", ...limpiar(ev), nivel: nivelEv };
    ultimos.push(reg);
    if (ultimos.length > memoria) ultimos.shift();
    if (consola && nivelEv === "error") console.error(`[log] ${reg.tipo}: ${reg.mensaje || reg.error || ""}`);
    if (dir) {
      try {
        fs.mkdirSync(dir, { recursive: true });
        fs.appendFileSync(path.join(dir, `${app}-${fechaLocal(ahora)}.jsonl`), JSON.stringify(reg) + "\n", "utf8");
      } catch (e) {
        if (!avisado) { avisado = true; console.error(`No pude escribir el log en ${dir}: ${e.message}`); }
      }
    }
    return reg;
  }
  // Eventos que manda un panel (POST /api/log): se aceptan solo con tipo y se marcan como origen «panel».
  function desdePanel(cuerpo) {
    const lista = Array.isArray(cuerpo?.eventos) ? cuerpo.eventos : [cuerpo];
    let n = 0;
    for (const ev of lista.slice(0, 100)) {
      if (!ev || typeof ev !== "object" || typeof ev.tipo !== "string" || !/^[\w.-]{1,40}$/.test(ev.tipo)) continue;
      const { ts, app: _a, version: _v, sesion: _s, origen: _o, ...resto } = ev;
      // Los textos del usuario (pedido, respuesta) solo se guardan con LOG_NIVEL=debug.
      if (umbral < NIVELES.debug) { delete resto.pedido; delete resto.respuesta; delete resto.texto; }
      if (escribir({ ...resto, origen: "panel", ts_panel: typeof ts === "string" ? ts.slice(0, 30) : undefined })) n++;
    }
    return n;
  }
  function consultar({ n = 200, tipo, nivel: nv, origen, desde } = {}) {
    return ultimos.filter((e) => (!tipo || e.tipo === tipo) && (!nv || e.nivel === nv) && (!origen || e.origen === origen) && (!desde || e.ts >= desde))
      .slice(-Math.min(Math.max(Number(n) || 200, 1), 1000));
  }
  return { escribir, desdePanel, consultar, sesion, dir, nivel, debug: umbral >= NIVELES.debug };
}

// Lee los logs de una o varias carpetas (para scripts): eventos de los últimos `dias` días, ordenados.
export function leerLogs(dirs, { dias = 1 } = {}) {
  const limite = new Date(Date.now() - dias * 86400000).toISOString();
  const out = [];
  for (const dir of [].concat(dirs).filter(Boolean)) {
    if (!fs.existsSync(dir)) continue;
    for (const f of fs.readdirSync(dir).filter((x) => /^[\w-]+-\d{4}-\d{2}-\d{2}\.jsonl$/.test(x))) {
      for (const l of fs.readFileSync(path.join(dir, f), "utf8").split(/\r?\n/)) {
        if (!l.trim()) continue;
        try { const e = JSON.parse(l); if (e.ts >= limite) out.push(e); } catch { /* línea incompleta */ }
      }
    }
  }
  return out.sort((a, b) => (a.ts < b.ts ? -1 : a.ts > b.ts ? 1 : 0));
}
