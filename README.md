# GLM para PowerPoint
Complemento local para generar un borrador, editar su título y puntos e insertarlo como diapositiva editable. Solo la instrucción escrita en el panel se envía al proveedor.

## Inicio en Windows
Con Node.js 20.6 o posterior y PowerPoint de escritorio con PowerPointApi 1.4, abre PowerShell en esta carpeta y ejecuta:

```powershell
Copy-Item .env.example .env
notepad .env
npm run certs
npm start
```

Completa el modelo, la URL base y la clave de tu proveedor en el archivo de configuración antes de iniciar. En otra terminal de esta carpeta ejecuta `npm run sideload` para cargar el complemento en PowerPoint. El servidor utiliza HTTPS local en el puerto 3011. Puedes mover la carpeta completa a otro proyecto.

## Pruebas y logs
- `npm test`: pruebas del servidor y del panel, sin PowerPoint ni modelo.
- `npm run prueba-integral`: con los servidores de PowerPoint (3011) y Excel (3000) abiertos, revisa los dos y hace una llamada real al modelo. Con `-- --sin-modelo` no gasta tokens.
- `npm run logs`: resumen de los logs de los dos complementos. Los logs están en `logs/` y no se suben a git.

Para agentes de código (Zcode, OpenCode, Claude Code): ver `AGENTS.md`.


## Banco de escenarios con el modelo real

`npm run escenarios -- --repeticiones 1 --presupuesto 2000000` depura el banco. La medición normal usa tres repeticiones y un presupuesto de 900 000 tokens. Filtros: `--caso <id>` y `--categoria <categoria>`. El presupuesto limita la suma de entrada y salida; se reserva un margen por petición (hasta dos corridas aisladas; ESCENARIOS_CONCURRENCIA=1 fuerza ejecución secuencial; reintentos acotados ante HTTP 429). La key se carga desde el servidor original y nunca se copia al libro, al informe ni al log.

Cada JSON fija el pedido, estado inicial, respuestas humanas y expectativas duras/de proceso antes de medir. El informe acumulativo de Lima queda en `docs/pruebas/AAAA-MM-DD-escenarios.md`, con trazas sintéticas JSON, hash de expectativas y commit. Cada corrida escribe `origen: prueba`, `tipo: escenario` en la bitácora. Un fallo de expectativa termina con código 1; una interrupción del proveedor o presupuesto se identifica separadamente y deja informe parcial. No es una medición del Office real: usa sus interfaces simuladas y el servidor y modelo reales.

Al restablecerse el proveedor, `--reanudar docs/pruebas/<detalle-de-corrida>.json` conserva aciertos y fallos ya medidos y ejecuta las repeticiones pendientes. Usa el mismo código del agente, modelo, filtros y cantidad de repeticiones. El presupuesto sigue incluyendo los tokens ya registrados.

## Presentaciones financieras

Elige una diapositiva, una propuesta de M&A o un análisis de estados financieros. Los dos perfiles financieros crean un borrador de cinco secciones con evidencia del paquete de Excel, anexos de fuentes y pendientes. Revisa y edita el borrador antes de insertar. [Criterios y pasos](docs/referencias-presentaciones.md).
