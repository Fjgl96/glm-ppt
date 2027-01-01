// Política de confirmación común: qué se hace solo, qué se hace con Deshacer, qué se pregunta antes y qué no se hace.
// Cada app traduce sus acciones a estos tipos (Excel sus herramientas, Word e inserciones, el navegador sus clics) y
// decide con la misma tabla. Así «pregunta antes de borrar» significa lo mismo en las cuatro.
// Corre en Node y en el navegador: sin módulos de Node ni ?. ni ??.
//
// Niveles:
//   libre      se hace sin preguntar (leer, buscar, mostrar un borrador).
//   deshacer   se hace sin preguntar y queda un Deshacer (escribir en celdas vacías, dar formato, insertar un borrador
//              que la persona ya vio).
//   confirmar  se pregunta antes, salvo en el modo «nunca» (sobrescribir datos, ordenar, borrar, ejecutar código
//              que cambia cosas).
//   siempre    se pregunta antes en cualquier modo (enviar un formulario o un mensaje, descargar, guardar una
//              preferencia que queda para siempre, ejecutar código que borra o sale a internet).
//   bloqueado  no se hace nunca, lo pida quien lo pida (escribir contraseñas, códigos o datos de tarjeta, pagar).

export var NIVELES = ['libre', 'deshacer', 'confirmar', 'siempre', 'bloqueado'];
export var MODOS = ['riesgosas', 'siempre', 'nunca'];

var TABLA = {
  leer: 'libre', buscar: 'libre', borrador: 'libre', navegar: 'libre', desplazar: 'libre', mostrar: 'libre',
  escribir: 'deshacer', formato: 'deshacer', insertar: 'deshacer', crear: 'deshacer', escribir_campo: 'deshacer',
  navegar_otro_dominio: 'confirmar',
  sobrescribir: 'confirmar', ordenar: 'confirmar', reemplazar: 'confirmar', mover: 'confirmar', combinar: 'confirmar',
  borrar: 'confirmar', codigo: 'confirmar', otro_documento: 'confirmar',
  enviar: 'siempre', descargar: 'siempre', preferencia: 'siempre', codigo_riesgoso: 'siempre', compartir: 'siempre',
  desconocida: 'siempre',
  credencial: 'bloqueado', pagar: 'bloqueado',
};

var MOTIVOS = {
  sobrescribir: 'Cambia datos que ya estaban.', ordenar: 'Cambia el orden de datos que ya estaban.',
  reemplazar: 'Reemplaza texto o datos en varios lugares.', mover: 'Mueve datos que ya estaban.',
  combinar: 'Combina celdas y puede perder valores.', borrar: 'Borra contenido.', codigo: 'Ejecuta código que cambia el archivo.',
  otro_documento: 'Cambia otro archivo abierto.', enviar: 'Envía información fuera de la página o del documento.',
  descargar: 'Descarga un archivo a tu PC.', preferencia: 'Queda guardado para las próximas conversaciones.',
  codigo_riesgoso: 'Ejecuta código que borra archivos o se conecta a internet.', compartir: 'Comparte contenido con otras personas.',
  navegar_otro_dominio: 'Lleva a otro sitio web.', desconocida: 'No se sabe qué hace esta acción: se pregunta antes, en cualquier modo.',
  credencial: 'Yupana nunca escribe contraseñas, códigos de acceso ni datos de tarjeta.', pagar: 'Yupana nunca paga ni confirma compras.',
};

// Acciones que las apps pueden deshacer (Excel guarda una instantánea; Word y el navegador, el texto anterior).
var REVERSIBLES = { escribir: 1, formato: 1, insertar: 1, crear: 1, escribir_campo: 1, sobrescribir: 1, ordenar: 1, reemplazar: 1, mover: 1, combinar: 1, borrar: 1 };

var propio = function (o, k) { return Object.prototype.hasOwnProperty.call(o, k); };

// Un clic vale según lo que hace. Sin «efecto» conocido, se trata como desconocido: un botón puede publicar, enviar,
// comprar o borrar, y no siempre se puede deshacer.
var EFECTO_CLIC = { mostrar: 'mostrar', navegar: 'navegar', enviar: 'enviar', borrar: 'borrar', descargar: 'descargar', pagar: 'pagar', compartir: 'compartir', publicar: 'compartir' };

// Nivel de una acción. «accion» es { tipo, sobreDatos, campo, efecto, otroDominio } donde:
//   tipo       uno de los de la tabla; uno desconocido pasa a «desconocida», que se pregunta en cualquier modo.
//   efecto     en un clic: mostrar, navegar, enviar, borrar, descargar, pagar, compartir o publicar. Sin efecto, desconocida.
//   otroDominio en «navegar»: true si lleva a otro sitio (se confirma).
//   sobreDatos true si una escritura cae sobre celdas o texto que no estaban vacíos (pasa a «sobrescribir»).
//   campo      en el navegador, el tipo del campo de la página: password, tarjeta o código de un solo uso bloquean.
export function nivelDe(accion) {
  var a = accion || {};
  var tipo = String(a.tipo || '');
  if (a.campo && /password|contrase|tarjeta|card|cc-|cvv|cvc|otp|one-time/i.test(String(a.campo))) tipo = 'credencial';
  else if (tipo === 'clic') tipo = propio(EFECTO_CLIC, String(a.efecto || '')) ? EFECTO_CLIC[a.efecto] : 'desconocida';
  else if ((tipo === 'escribir' || tipo === 'escribir_campo' || tipo === 'insertar') && a.sobreDatos) tipo = 'sobrescribir';
  if (tipo === 'navegar' && a.otroDominio) tipo = 'navegar_otro_dominio';
  if (!propio(TABLA, tipo)) tipo = 'desconocida';
  var nivel = TABLA[tipo];
  return { nivel: nivel, tipo: tipo, motivo: propio(MOTIVOS, tipo) ? MOTIVOS[tipo] : '' };
}

// ¿Hay que preguntar antes? Según el nivel y el modo que eligió la persona en el panel:
//   riesgosas (por defecto) pregunta en «confirmar» y «siempre»; siempre pregunta en todo lo que escribe;
//   nunca solo pregunta en «siempre». «bloqueado» no se pregunta: no se hace.
export function hayQuePreguntar(nivel, modo) {
  var m = MODOS.indexOf(modo) >= 0 ? modo : 'riesgosas';
  if (nivel === 'bloqueado' || nivel === 'libre') return false;
  if (nivel === 'siempre') return true;
  if (m === 'nunca') return false;
  if (m === 'siempre') return true;
  return nivel === 'confirmar';
}

// Decisión completa para una acción: { nivel, motivo, preguntar, permitido, deshacer }.
export function decidir(accion, modo) {
  var d = nivelDe(accion);
  return {
    nivel: d.nivel, tipo: d.tipo, motivo: d.motivo,
    permitido: d.nivel !== 'bloqueado',
    preguntar: hayQuePreguntar(d.nivel, modo),
    deshacer: propio(REVERSIBLES, d.tipo),
  };
}
