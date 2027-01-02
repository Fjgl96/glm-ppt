/* Conversación de los paneles de Word y PowerPoint: el hilo, la caja del pedido, los atajos, las opciones y la conexión.
   Lo propio de cada programa (leer, pedir, insertar) está en su panel.js, que avisa aquí por YupanaHilo. */
(function () {
  "use strict";
  function $(id) { return document.getElementById(id); }
  var campo = $("pedido"), enviar = $("generar"), hilo = $("hilo"), principal = $("contenidoY");
  var vistas = Array.prototype.slice.call(document.querySelectorAll("#vistaY > section"));
  var salud = null;

  function hayVista() { return vistas.some(function (v) { return !v.hidden; }); }
  function bajar() { requestAnimationFrame(function () { principal.scrollTop = principal.scrollHeight; }); }
  function actualizar() {
    var ocupado = enviar.disabled;
    $("inicioY").hidden = ocupado || hayVista() || !!hilo.children.length || !!$("status").textContent.trim();
    campo.placeholder = hilo.children.length ? "Pide un cambio o algo nuevo…" : campo.dataset.inicio;
    campo.disabled = $("masY").disabled = $("nuevoY").disabled = $("verConfig").disabled = ocupado;
    $("verConfig").hidden = ocupado || !$("reintentar").hidden;
    if (ocupado) cerrar();
    alto();
  }

  // ---------- Hilo ----------
  function burbuja(texto, nota) {
    var d = document.createElement("div");
    d.className = "dicho";
    d.textContent = texto;
    if (nota) { var s = document.createElement("small"); s.textContent = nota; d.appendChild(s); }
    hilo.appendChild(d);
    actualizar(); bajar();
  }
  // Un resultado anterior queda plegado en el hilo; el último es el único que se edita y se inserta.
  function archivar(titulo, texto) {
    var d = document.createElement("details"), s = document.createElement("summary"), p = document.createElement("pre");
    d.className = "previa"; s.textContent = titulo; p.textContent = texto;
    d.appendChild(s); d.appendChild(p); hilo.appendChild(d);
  }
  window.YupanaHilo = {
    usuario: burbuja, archivar: archivar, bajar: bajar,
    nota: function (t) { var n = hilo.lastElementChild; if (n && n.className === "dicho") { var s = document.createElement("small"); s.textContent = t; n.appendChild(s); } },
    quitarUltimo: function () { if (hilo.lastElementChild) hilo.lastElementChild.remove(); actualizar(); },
    limpiar: function () { hilo.replaceChildren(); actualizar(); },
  };

  // ---------- Conexión: el mismo formulario y la misma configuración de Excel ----------
  function leerConfig() {
    return fetch("/api/config", { cache: "no-store" }).then(function (r) { return r.json(); })
      .then(function (c) { window.YupanaConfig.actualizar(c); return c; }).catch(function () { return null; });
  }
  window.yupanaSalud = function (j) {
    salud = j;
    $("modeloY").textContent = j.key && j.modelo ? j.modelo : "Conectar modelo";
    $("verConfig").title = j.key ? (j.proveedor || "") + " · " + j.modelo + " · Cambiar de proveedor o modelo" : "Conectar tu modelo";
    $("verConfig").classList.toggle("activo", !!j.key);
    $("estado").classList.toggle("soloY", !!j.key);
    leerConfig().then(function (c) { if (c && !c.hasKey) window.YupanaConfig.abrir(c, true); });
  };
  function refrescar() { if (window.yupanaRefrescar) window.yupanaRefrescar(); }
  document.addEventListener("yupana-config-guardada", refrescar);
  window.addEventListener("focus", function () { if ($("config").hidden && !enviar.disabled) refrescar(); });

  // ---------- Opciones, atajos y caja ----------
  function cerrar() {
    $("extrasY").hidden = true; $("config").hidden = true;
    $("masY").setAttribute("aria-expanded", "false");
  }
  $("masY").onclick = function () {
    var ver = $("extrasY").hidden;
    cerrar();
    $("extrasY").hidden = !ver;
    $("masY").setAttribute("aria-expanded", String(ver));
  };
  $("menosY").onclick = function () { cerrar(); $("masY").focus(); };
  $("verConfig").addEventListener("click", function () { $("extrasY").hidden = true; });
  document.addEventListener("click", function (e) { if (e.target.isConnected && !e.target.closest("#config,#extrasY,#masY,#verConfig")) cerrar(); });
  document.addEventListener("keydown", function (e) { if (e.key === "Escape") { cerrar(); campo.focus(); } });
  function alto() { campo.style.height = "auto"; campo.style.height = Math.min(120, Math.max(55, campo.scrollHeight)) + "px"; }
  window.yupanaEscribir = function (t) { campo.value = t; alto(); campo.focus(); };
  Array.prototype.forEach.call(document.querySelectorAll("[data-texto]"), function (b) {
    b.onclick = function () {
      window.yupanaEscribir(b.dataset.texto);
      // Lo que falta completar queda seleccionado para escribir encima.
      var i = campo.value.indexOf("…");
      if (i >= 0) campo.setSelectionRange(i, i + 1);
    };
  });
  $("nuevoY").onclick = function () {
    if ((hayVista() || campo.value) && !confirm("¿Empezar una conversación nueva? El borrador que no insertaste se descarta.")) return;
    window.yupanaNueva();
    window.yupanaEscribir("");
    cerrar(); actualizar();
  };
  campo.addEventListener("keydown", function (e) {
    if (e.key === "Enter" && !e.shiftKey && !e.isComposing && !e.repeat) { e.preventDefault(); if (!enviar.disabled) enviar.click(); }
  });
  campo.addEventListener("input", alto);

  var obs = new MutationObserver(function () { actualizar(); });
  vistas.concat([enviar, $("reintentar"), $("status")]).forEach(function (n) {
    obs.observe(n, { attributes: true, attributeFilter: ["hidden", "disabled"], childList: n.id === "status" });
  });
  actualizar();
})();
