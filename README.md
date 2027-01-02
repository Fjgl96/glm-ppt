# Yupana para PowerPoint

*Antes «GLM para PowerPoint».*

Complemento local para generar un borrador, editar su título y puntos e insertarlo como diapositiva editable. Solo la instrucción escrita en el panel se envía al proveedor.

## Inicio en Windows
Con Node.js 20.6 o posterior y PowerPoint de escritorio con PowerPointApi 1.4, la forma corta es hacer doble clic en `Abrir-GLM-PowerPoint.cmd`: arranca el servidor si no está corriendo y carga el complemento en PowerPoint. Si la carpeta está junto a `glm-excel`, arranca Yupana completo: Excel, Word y PowerPoint en un solo proceso y una sola ventana. La primera vez ejecuta antes `npm run certs` en PowerShell, en esta carpeta.

Una sola configuración: si `glm-excel` está en la carpeta de al lado y ya tiene su `.env`, el servidor usa esa misma key, URL y modelo, y no hace falta otro `.env`. Si quieres una configuración distinta para PowerPoint, crea la tuya:

```powershell
Copy-Item .env.example .env
notepad .env
```

Lo que pongas en el `.env` propio (o en las variables de entorno) manda sobre lo de `glm-excel`. También vale la sección «Avanzado» del panel «Modelo» de Excel: la temperatura, el esfuerzo de razonamiento cuando es un nivel fijo (en OpenRouter va como `reasoning.effort`) y el máximo de tokens como techo del modo presentación. El servidor vuelve a leer los `.env` en cada borrador, así que un cambio hecho en Excel vale aquí sin reiniciar. Al arrancar, el servidor dice de dónde tomó la configuración y si el servidor de Excel (puerto 3000, o el `PORT` del `.env` de `glm-excel`) está abierto. A mano: `npm start` en una terminal y `npm run sideload` en otra. El servidor utiliza HTTPS local en el puerto 3011.

## Pruebas y logs
- `npm test`: pruebas del servidor y del panel, sin PowerPoint ni modelo.
- `npm run prueba-integral`: con los servidores de PowerPoint (3011) y Excel (3000) abiertos, revisa los dos y hace una llamada real al modelo. Con `-- --sin-modelo` no gasta tokens.
- `npm run logs`: resumen de los logs de los dos complementos. Los logs están en `logs/` y no se suben a git.

Para agentes de código (Zcode, OpenCode, Claude Code): ver `AGENTS.md`.


## Banco de escenarios con el modelo real

El banco tiene 63 casos: 51 de una diapositiva (acción, brevedad, directorio, revisión, riesgo y decisión) y 12 más exigentes desde el 11 de diciembre de 2026: cálculos de varios pasos, datos que faltan o no cuadran, y el modo presentación con paquete de Excel. Las expectativas `soloCifras`, `mencion`, `prohibido` y `citar` están en [la propuesta](docs/propuestas/2026-12-11-casos-dificiles.md).

`npm run escenarios -- --repeticiones 1 --presupuesto 2000000` depura el banco. La medición normal usa tres repeticiones y un presupuesto de 900 000 tokens. Filtros: `--caso <id>` y `--categoria <categoria>`. El presupuesto limita la suma de entrada y salida; se reserva un margen por petición (hasta dos corridas aisladas; ESCENARIOS_CONCURRENCIA=1 fuerza ejecución secuencial; reintentos acotados ante HTTP 429). La key se carga desde el servidor original y nunca se copia al libro, al informe ni al log.

Cada JSON fija el pedido, estado inicial, respuestas humanas y expectativas duras/de proceso antes de medir. El informe acumulativo de Lima queda en `docs/pruebas/AAAA-MM-DD-escenarios.md`, con trazas sintéticas JSON, hash de expectativas y commit. Cada corrida escribe `origen: prueba`, `tipo: escenario` en la bitácora. Un fallo de expectativa termina con código 1; una interrupción del proveedor o presupuesto se identifica separadamente y deja informe parcial. No es una medición del Office real: usa sus interfaces simuladas y el servidor y modelo reales.

Al restablecerse el proveedor, `--reanudar docs/pruebas/<detalle-de-corrida>.json` conserva aciertos y fallos ya medidos y ejecuta las repeticiones pendientes. Usa el mismo código del agente, modelo, filtros y cantidad de repeticiones. El presupuesto sigue incluyendo los tokens ya registrados.

## Presentaciones financieras

Elige una diapositiva o uno de cuatro perfiles financieros. Puedes preparar una propuesta de M&A, un análisis de estados financieros, resultados para directorio o un comité de financiamiento de proyectos. Los cuatro perfiles crean un borrador de cinco secciones con evidencia del paquete de Excel, anexos de fuentes y pendientes. Revisa y edita el borrador antes de insertar. [Criterios y pasos](docs/referencias-presentaciones.md).

Al generar, Yupana revisa el título y la lectura contra la evidencia. En series comparables de una sola métrica detecta contradicciones como «el margen mejora» cuando cae. Si se mezclan escenarios, exige nombrarlos. También reconoce algunas cantidades en palabras, como «se duplicó». Revisa personalmente las causas, las hipótesis y las series con cambios de dirección.

## Revisar cómo se ve

El botón del ojo captura la diapositiva seleccionada, busca textos encimados o cortados, letra muy chica y poco contraste, y propone arreglos. Nada cambia hasta que pulses **Corregir**; después puedes deshacerlo, y lo que tú hayas cambiado mientras tanto se respeta. Las diapositivas que Yupana acaba de insertar se revisan y ajustan solas.

Solo cambia posición, tamaño, letra, color y alineación. Si el ajuste empeora la diapositiva, la deja como estaba. La captura y los textos de la diapositiva van a tu proveedor de IA. Necesita un modelo que vea imágenes y un PowerPoint que permita capturar diapositivas (PowerPointApi 1.8). Después de insertar revisa sola; se apaga en «Cifras de Excel y opciones» (el clip). Si en una caja hay letras, colores o alineaciones mezcladas, no los toca.

## Paquete desde Excel (v0.3)

Con Yupana para Excel v0.11 abierto en el mismo equipo, el panel muestra «Conectado con Yupana para Excel». En Excel, la tarjeta del paquete para presentaciones trae **Enviar a PowerPoint**: las cifras llegan a este panel sin descargar ni adjuntar el archivo. El panel muestra «Paquete recibido de Excel», pasa a «Propuesta de M&A» si estabas en una diapositiva sin borrador, y espera a que escribas el objetivo y generes. Nada se inserta sin tu revisión. «Quitar paquete» lo descarta; si adjuntas un archivo, manda el archivo.

El servidor (3011) habla con el de Excel (3000) de servidor a servidor, con los certificados de `npm run certs`. Solo acepta paquetes de cifras: cualquier otro pedido de Excel se rechaza sin llegar al panel.
