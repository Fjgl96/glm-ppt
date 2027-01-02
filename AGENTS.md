# AGENTS.md: guía para agentes de código (Zcode, OpenCode, Claude Code…)

Este repositorio es **Yupana para PowerPoint** (glm-ppt, antes «GLM para PowerPoint»): un complemento de PowerPoint que redacta un borrador de diapositiva con un modelo GLM, u otro compatible con la API de OpenAI, y lo inserta como diapositiva editable. Su repositorio hermano es **glm-excel** (`../glm-excel`), que es el proyecto principal: su `AGENTS.md` trae la arquitectura completa, las reglas y el ciclo de mejora. **Léelo también.** Aquí está solo lo propio de PowerPoint.

Todo se escribe en español. La persona usa Windows con PowerShell.

## Archivos
| Archivo | Qué hace |
|---|---|
| `server.mjs` | Servidor HTTPS local en el puerto 3011. Sirve el panel y responde `POST /api/chat` (un turno de la conversación, ver `conversacion.mjs`), `/api/config` y `/api/config/probar` (proveedor, modelo y key, comunes con Excel: `core/config-node.mjs`), `POST /draft` (borrador con el modelo, solo desde el panel), `GET /api/salud` (versión, modelo, si hay key), `POST /api/log` y `GET /api/logs` (bitácora), y el relevo con Excel en `/api/excel/*` (ver Reglas propias). `createHandler(cfg, fetch)` se puede probar sin red; `cfg.excel` reemplaza la conexión con Excel en las pruebas. `arrancar()` abre el servidor sin cerrar nunca el proceso ni lanzar (devuelve `{ error }`, también con un certificado dañado o un puerto inválido): lo usan `npm start` y el lanzador de Yupana (`glm-excel/yupana.mjs`), que abre las tres apps en un solo proceso, cada una en su puerto. |
| `conversacion.mjs` | Módulo puro del chat: valida el turno, arma los mensajes y revisa la acción que elige el modelo (`diapositivas`, `presentacion` o `conversar`). |
| `vista.mjs` | Módulo puro de la revisión visual: valida la captura y las formas, arma los mensajes y revisa los ajustes que propone el modelo (solo posición, tamaño, letra, color y alineación). Lo usa `POST /api/vista`. |
| `panel.html`, `panel.js` | Panel: conversación → borrador de una o varias diapositivas, o una presentación con estructura → edición → inserción con `PowerPoint.run` (PowerPointApi 1.4). El diseño, el formulario de conexión y el hilo vienen de `core/panel.css`, `core/panel-config.js` y `core/panel-chat.js`. Manda sus eventos a la bitácora. |
| `manifest.xml` | Manifiesto del complemento (apunta a `https://localhost:3011/`). |
| `core/` | **Copia de [yupana-core](https://github.com/Fjgl96/yupana-core)**: reintentos, lectura del `.env` y lo común de las cuatro apps. No se edita aquí: se cambia en yupana-core y se copia con `node scripts/sincronizar.mjs ../glm-ppt`. `tests/test-core.mjs` falla si alguien la edita a mano. |
| `bitacora.mjs`, `scripts/prueba-integral.mjs`, `scripts/ver-logs.mjs` | **Son los mismos archivos en glm-excel.** Si cambias uno, copia el cambio al otro repositorio. La última prueba de `tests/test.mjs` lo comprueba cuando glm-excel está en la carpeta de al lado. |
| `tests/test.mjs` | Pruebas del servidor (rutas, seguridad, borrador, bitácora) y del panel con un PowerPoint simulado. |
| `tests/test-chat.mjs` | La conversación: qué elige el modelo, correcciones, cifras nuevas y varias diapositivas. |
| `tests/test-vista.mjs` | Revisión visual: ajustes aceptados, ruta, y el panel que propone, corrige, revierte y deshace. |
| `tests/test-relevo-excel.mjs` | Relevo con Excel: registro como PowerPoint, regla de origen, paquetes válidos e inválidos, y el panel que carga el paquete sin insertar. |

## Comandos
| Comando | Para qué |
|---|---|
| `npm test` | Pruebas sin PowerPoint ni modelo. **Deben pasar siempre.** |
| `npm start` | Servidor real (necesita `npm run certs` y una key: el `.env` propio o, si no hay, el de `../glm-excel`). |
| `npm run sideload` | Carga el complemento en PowerPoint de escritorio. |
| `npm run prueba-integral` | Revisa los dos servidores reales y hace una llamada real al modelo. Opciones: `-- --sin-modelo`, `-- --solo ppt`, `-- --guardar`. |
| `npm run logs` | Resumen de los logs de los dos complementos. Opciones: `-- --dias 7`, `-- --json`, `-- --guardar`. |

## Logs
Los logs se guardan en `logs/glm-ppt-AAAA-MM-DD.jsonl`, con el mismo formato que glm-excel (ver la tabla en su `AGENTS.md`). Tipos propios:

| tipo | origen | Campos |
|---|---|---|
| `inicio` | servidor | puerto, proveedor, modelo, node, fuente_key (`propio` o `glm-excel`, nunca la key) |
| `llamada_modelo` | servidor | modelo, ms, status, ok, tokens, caracteres_pedido, puntos, error |
| `reintento_proveedor` | servidor | modelo, intento, motivo (`http 429`, `http 503`, `red`…): el proveedor limitó o falló y se reintentó con espera |
| `bloqueado` | servidor | ruta y origen del pedido rechazado (`de_prueba` si lo provocó la prueba integral) |
| `panel_abierto` | panel | host, plataforma, version_office, powerpoint_api_1_4 |
| `borrador` | panel | ok, ms, caracteres, puntos, error |
| `insertar` | panel | ok, ms, puntos, error y código del error de PowerPoint |
| `revision_vista` | panel | ok, ms, error; con el botón: vista, defectos, cambios; tras insertar (`automatica`): diapositivas, corregidos, pendientes |
| `ajuste_vista` | panel | ok, ms, cambios, quedan, revertido, deshecho, error. Nunca textos de la diapositiva |
| `error_panel` | panel | error de JavaScript y dónde ocurrió |
| `paquete_excel` | servidor | ok, metricas, pendientes; si se rechazó, error y la herramienta pedida. Nunca el contenido del paquete |

## Prueba manual en PowerPoint (lo que los scripts no pueden hacer)
1. Arranca `npm start` y abre el panel en PowerPoint.
2. Pide un borrador con cifras, edítalo e insértalo.
3. Pide un borrador vacío, y otro con el servidor apagado.
4. Corre `npm run logs`: deben aparecer `panel_abierto`, `borrador` e `insertar`, con sus errores si los hubo.

## Reglas propias
- `/draft` solo acepta pedidos con `Origin: https://localhost:3011`. El resto de las rutas de API exige el mismo origen (`mismoOrigen`). No se relaja.
- El relevo con Excel (`/api/excel/registrar`, `/api/excel/pedidos`, `/api/excel/respuesta`) lo hace el servidor contra `https://localhost:3000/api/paneles`, nunca el panel. Solo pasa `recibir_paquete` con un paquete que valida `leerPaquete`; lo demás se responde con error sin llegar al panel. El texto de la respuesta a Excel lo arma el servidor.
- La revisión visual corrige sola únicamente las diapositivas que Yupana acaba de insertar. En las demás propone y espera **Corregir**. Nunca cambia textos ni cifras.
- El panel nunca inserta sin que la persona revise el borrador. Las cifras del usuario se conservan: si el modelo las cambia, es un error.
- Las propuestas que afecten solo a PowerPoint van en `docs/propuestas/` de este repositorio; las que afecten a los dos, en glm-excel. La plantilla está en `../glm-excel/docs/propuestas/README.md`.

## Pendientes
1. ~~Registrarse en el relevo de glm-excel (`app: "powerpoint"`)~~: hecho en v0.3 para recibir el paquete de cifras. Falta pedir «crea una diapositiva con…» desde el chat de Excel, con confirmación.
2. Más diseños: tabla, gráfico, dos columnas. Hoy solo hay título y viñetas.
3. Un solo servidor para los dos complementos.

## PowerPoint real frente a la simulación

- `slides.add()` no devuelve la diapositiva. `conDiapositivasNuevas` agrega, sincroniza, busca las nuevas por id y, si algo falla, las retira. No vuelvas a encadenar `slides.add().shapes`.
- Las diapositivas nacen con los marcadores de su diseño: los borradores simples los llenan («Título y contenido») y las presentaciones los quitan y dibujan a escala del tamaño real (`lienzo`, de 720 × 405 al de la hoja).
- `tests/panel-falso.mjs` imita ese comportamiento, incluido que una colección no se lee sin `load()` y `sync()`. Mantenlo así de estricto.
- La presentación con estructura se pide con esfuerzo `low` como tope, límites en palabras y una sección real en el ejemplo. Con `high` fijo, glm-5.4 agotaba la salida razonando. Si cambias esas instrucciones, mide varias llamadas reales antes de darlas por buenas.
