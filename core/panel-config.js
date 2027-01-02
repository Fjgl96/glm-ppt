/* Conectar el modelo desde el panel, igual en Excel, Word y PowerPoint: proveedor, URL, modelo y API key.
   Guarda en el .env del servidor local (POST /api/config) y prueba la conexión (POST /api/config/probar).
   La key viaja solo al servidor local, que nunca la devuelve. Se abre sola si falta la key. */
(function () {
  "use strict";

  var PROVEEDORES = [
    { id: "zai", nombre: "Z.ai (GLM)", url: "https://api.z.ai/api/paas/v4", modelo: "glm-5.4",
      nota: "Usa la API general de pago por uso de Z.ai, no el GLM Coding Plan: su política no permite usarlo aquí." },
    { id: "deepseek", nombre: "DeepSeek", url: "https://api.deepseek.com/v1", modelo: "deepseek-flash",
      nota: "«deepseek-flash» es siempre la última V4.1 Flash y también lee imágenes. La key se saca en platform.deepseek.com." },
    { id: "openrouter", nombre: "OpenRouter", url: "https://openrouter.ai/api/v1", modelo: "deepseek/deepseek-v4.1-flash-1214",
      nota: "Una sola key para muchos modelos: para cambiar, escribe otro nombre tal como sale en openrouter.ai/models. Tiene que aceptar herramientas («tools»)." },
    { id: "ollama", nombre: "Ollama en tu PC", url: "http://localhost:11434/v1", modelo: "qwen2.5:14b",
      nota: "No necesita key. Los modelos locales pequeños pueden fallar al usar herramientas." },
    { id: "otro", nombre: "Otro compatible con OpenAI", url: "", modelo: "", nota: "Cualquier proveedor con /chat/completions y tool calling." },
  ];

  // Esfuerzo de razonamiento: valor que guarda el servidor y texto del selector.
  var ESFUERZOS = [["", "Por defecto del proveedor"], ["auto", "Según «Velocidad» (Opciones)"], ["low", "Bajo, siempre"],
    ["medium", "Medio, siempre"], ["high", "Alto, siempre"], ["no", "No enviar"]];
  var NOTAS_ESFUERZO = {
    "": "Con Z.ai, OpenRouter y DeepSeek cada paso pide el suyo según «Velocidad»; a los demás proveedores no se les envía.",
    auto: "Cada paso usa el nivel de «Velocidad» y sube cuando corrige un error.",
    low: "Fijo en todos los pasos: «Velocidad» deja de cambiar cuánto piensa el modelo.",
    medium: "Fijo en todos los pasos: «Velocidad» deja de cambiar cuánto piensa el modelo.",
    high: "Fijo en todos los pasos: «Velocidad» deja de cambiar cuánto piensa el modelo. Tarda más y gasta más tokens.",
    no: "No se envía: el modelo razona como venga por defecto.",
  };

  var estado = { config: null, autoAbierto: false, ocupado: false };
  function $(id) { return document.getElementById(id); }

  function proveedorDeUrl(url) {
    url = String(url || "").replace(/\/+$/, "");
    for (var i = 0; i < PROVEEDORES.length; i++) if (PROVEEDORES[i].url && PROVEEDORES[i].url === url) return PROVEEDORES[i];
    if (/localhost:11434/.test(url)) return PROVEEDORES[3];
    return PROVEEDORES[4];
  }

  function construir() {
    var sec = $("config");
    if (!sec || sec.dataset.listo) return sec;
    sec.dataset.listo = "1";
    // «Avanzado» se ajusta en Excel; Word y PowerPoint solo eligen proveedor y modelo, que valen para los tres.
    estado.simple = !document.body.classList.contains("excel");
    sec.innerHTML =
      '<div class="cf-barra"><strong id="cfTitulo">Conecta tu modelo</strong><span class="espacio"></span>' +
      '<button type="button" id="cfCerrar" class="sec chico" title="Cerrar" aria-label="Cerrar">×</button></div>' +
      '<form id="cfForm" class="cf-form" novalidate>' +
      '<p id="cfIntro" class="muted cf-intro">Yupana es gratis: usa tu propia cuenta de IA. La key se guarda solo en tu PC.</p>' +
      '<label for="cfProveedor">Proveedor</label>' +
      '<select id="cfProveedor">' + PROVEEDORES.map(function (p) { return '<option value="' + p.id + '">' + p.nombre + "</option>"; }).join("") + "</select>" +
      '<p id="cfNota" class="muted cf-nota"></p>' +
      '<label for="cfUrl">URL de la API</label><input type="text" id="cfUrl" autocomplete="off" spellcheck="false" placeholder="https://…/v1">' +
      '<label for="cfModelo">Modelo</label><input type="text" id="cfModelo" autocomplete="off" spellcheck="false" placeholder="glm-5.4">' +
      '<label for="cfKey">API key</label><input type="password" id="cfKey" autocomplete="off" spellcheck="false">' +
      '<details id="cfAvanzado" class="cf-avanzado"><summary>Avanzado</summary>' +
      '<label for="cfTemperatura">Temperatura</label>' +
      '<input type="number" id="cfTemperatura" min="0" max="2" step="0.1" inputmode="decimal" placeholder="La del proveedor">' +
      '<p class="muted cf-nota">De 0 a 2. Más baja, respuestas más estables; vacío usa la que recomienda el proveedor.</p>' +
      '<label for="cfMaxTokens">Máximo de tokens por respuesta</label>' +
      '<input type="number" id="cfMaxTokens" min="1024" max="131072" step="1024" inputmode="numeric" placeholder="32768">' +
      '<p class="muted cf-nota">Incluye lo que el modelo razona antes de responder. Vacío: 32768.</p>' +
      '<label for="cfEsfuerzo">Esfuerzo de razonamiento</label>' +
      '<select id="cfEsfuerzo">' + ESFUERZOS.map(function (e) { return '<option value="' + e[0] + '">' + e[1] + "</option>"; }).join("") + "</select>" +
      '<p id="cfNotaEsfuerzo" class="muted cf-nota"></p>' +
      '<p id="cfAvisoEsfuerzo" class="cf-aviso" role="status" aria-live="polite" hidden></p>' +
      '<button type="button" id="cfDefecto" class="sec chico">Volver a los valores por defecto</button>' +
      "</details>" +
      '<div class="cf-botones"><button type="button" id="cfProbar" class="sec">Probar conexión</button><button type="submit" id="cfGuardar">Guardar</button></div>' +
      '<p id="cfResultado" class="cf-resultado" role="status" aria-live="polite"></p>' +
      "</form>";
    $("cfAvanzado").hidden = estado.simple;
    $("cfProveedor").addEventListener("change", function () { aplicarProveedor(this.value, true); });
    $("cfCerrar").addEventListener("click", cerrar);
    $("cfProbar").addEventListener("click", function () { enviar("/api/config/probar"); });
    $("cfForm").addEventListener("submit", function (e) { e.preventDefault(); enviar("/api/config"); });
    $("cfEsfuerzo").addEventListener("change", notaEsfuerzo);
    $("cfDefecto").addEventListener("click", function () {
      $("cfTemperatura").value = ""; $("cfMaxTokens").value = ""; $("cfEsfuerzo").value = "";
      notaEsfuerzo(); avisoEsfuerzo("");
      resultado("Valores por defecto listos: pulsa Guardar para aplicarlos.", "");
    });
    return sec;
  }

  function aplicarProveedor(id, rellenar) {
    var p = PROVEEDORES.filter(function (x) { return x.id === id; })[0] || PROVEEDORES[4];
    $("cfNota").textContent = p.nota;
    $("cfNota").hidden = !p.nota;
    if (rellenar) { $("cfUrl").value = p.url; $("cfModelo").value = p.modelo; }
    actualizarPlaceholderKey();
  }

  function actualizarPlaceholderKey() {
    var c = estado.config || {};
    var host = "";
    try { host = new URL($("cfUrl").value.trim()).host; } catch (e) { /* URL incompleta */ }
    var local = /^(localhost|127\.0\.0\.1)(:\d+)?$/.test(host);
    $("cfKey").placeholder = local ? "No hace falta para un modelo en tu PC" : (c.hasKey && host && host === c.provider ? (c.keyProtegida ? (c.proteccionKey === "dpapi" ? "Ya hay una key guardada y cifrada en esta PC; déjalo vacío para mantenerla" : "Ya hay una key guardada y protegida en esta PC; déjalo vacío para mantenerla") : "Ya hay una key guardada; déjalo vacío para mantenerla") : "Pega aquí tu API key");
  }

  function notaEsfuerzo() { $("cfNotaEsfuerzo").textContent = NOTAS_ESFUERZO[$("cfEsfuerzo").value] || ""; }
  function avisoEsfuerzo(texto) {
    var a = $("cfAvisoEsfuerzo");
    a.textContent = texto ? "Ojo: " + texto : "";
    a.hidden = !texto;
    if (texto) $("cfAvanzado").open = true;
  }
  function leerAvanzado() { return { temperatura: $("cfTemperatura").value, maxTokens: $("cfMaxTokens").value, esfuerzo: $("cfEsfuerzo").value }; }
  function ponerAvanzado(a) {
    a = a || {};
    $("cfTemperatura").value = a.temperatura || "";
    $("cfMaxTokens").value = a.maxTokens || "";
    $("cfEsfuerzo").value = ESFUERZOS.some(function (e) { return e[0] === a.esfuerzo; }) ? a.esfuerzo : "";
    notaEsfuerzo();
    // Se abre solo si algo está fijado, para que se vea que no son los valores por defecto.
    $("cfAvanzado").open = !!(a.temperatura || a.maxTokens || a.esfuerzo);
  }

  function resultado(texto, clase) { var r = $("cfResultado"); r.textContent = texto; r.className = "cf-resultado " + (clase || ""); }

  async function enviar(ruta) {
    if (estado.ocupado) return;
    estado.ocupado = true;
    var guardar = ruta === "/api/config";
    $("cfProbar").disabled = $("cfGuardar").disabled = true;
    resultado(guardar ? "Guardando…" : "Probando con una pregunta corta…", "");
    try {
      var r = await fetch(ruta, { method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ baseUrl: $("cfUrl").value, model: $("cfModelo").value, apiKey: $("cfKey").value, avanzado: estado.simple ? undefined : leerAvanzado() }) });
      var j = await r.json().catch(function () { return {}; });
      if (!r.ok) { resultado(j.error || "No se pudo (HTTP " + r.status + ").", "mal"); return; }
      avisoEsfuerzo(j.avisoEsfuerzo || "");
      if (!guardar) { resultado(j.ok ? j.mensaje : j.error, j.ok ? "ok" : "mal"); return; }
      if (j.avanzado) ponerAvanzado(j.avanzado);
      $("cfKey").value = "";
      estado.config = Object.assign({}, estado.config || {}, j);
      actualizarPlaceholderKey();
      resultado("Listo: Yupana usa " + j.model + " de " + j.provider + "." + (j.aviso ? " " + j.aviso : ""), j.aviso ? "mal" : "ok");
      document.dispatchEvent(new CustomEvent("yupana-config-guardada", { detail: j }));
      if (!j.aviso && !j.avisoEsfuerzo) setTimeout(function () { if ($("cfResultado").className.indexOf("ok") >= 0) cerrar(); }, 2500);
    } catch (e) {
      resultado("El servidor local no responde. Ábrelo con el acceso directo de Yupana y vuelve a intentar.", "mal");
    } finally {
      estado.ocupado = false;
      $("cfProbar").disabled = $("cfGuardar").disabled = false;
    }
  }

  function abrir(config, automatico) {
    if (config) estado.config = config;
    if (automatico) { if (estado.autoAbierto) return; estado.autoAbierto = true; }
    var sec = construir();
    if (!sec) return;
    var c = estado.config || {};
    var p = c.baseUrl ? proveedorDeUrl(c.baseUrl) : PROVEEDORES[0];
    $("cfProveedor").value = p.id;
    aplicarProveedor(p.id, false);
    $("cfUrl").value = c.baseUrl || p.url;
    $("cfModelo").value = c.model || p.modelo;
    $("cfTitulo").textContent = c.hasKey ? "Tu modelo" : "Conecta tu modelo";
    var guarda = c.proteccionKey === "dpapi" ? "cifrada para tu usuario de Windows"
      : c.proteccionKey === "archivo" ? "en un archivo que solo tu usuario puede leer" : "";
    // Distingue la protección que hay en esta PC de dónde está la key de ahora: si la migración no pudo, la key
    // actual sigue sin cifrar aunque esta PC sí pueda cifrarla.
    $("cfIntro").textContent = "Vale para Excel, Word y PowerPoint. Usa tu propia cuenta de IA. " + (!guarda
      ? "La key se guarda solo en tu PC, en el archivo .env."
      : c.hasKey && !c.keyProtegida
        ? "Tu key de ahora está sin cifrar (en el .env o en una variable de entorno). Pégala otra vez y guarda para que quede " + guarda + "."
        : "La key se guarda solo en tu PC, " + guarda + ".");
    ponerAvanzado(c.avanzado);
    avisoEsfuerzo(c.avisoEsfuerzo || "");
    actualizarPlaceholderKey();
    resultado(c.envManda ? "Una variable de entorno de Windows manda sobre el .env: lo que guardes aquí no tendrá efecto hasta borrarla." : "", c.envManda ? "mal" : "");
    sec.hidden = false;
    setTimeout(function () { (c.hasKey ? $("cfModelo") : $("cfKey")).focus(); }, 0);
  }
  function cerrar() { var sec = $("config"); if (sec) sec.hidden = true; }

  document.addEventListener("DOMContentLoaded", function () {
    var b = $("verConfig");
    if (b) b.addEventListener("click", function () { var sec = $("config"); if (sec && !sec.hidden) cerrar(); else abrir(null, false); });
    document.addEventListener("input", function (e) { if (e.target && e.target.id === "cfUrl") actualizarPlaceholderKey(); });
  });

  window.YupanaConfig = { abrir: abrir, cerrar: cerrar, actualizar: function (c) { estado.config = c; }, PROVEEDORES: PROVEEDORES };
})();
