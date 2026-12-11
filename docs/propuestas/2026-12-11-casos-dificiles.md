# El banco de PowerPoint ya no distingue una mejora
- Fecha: 2026-12-11 · Autor: Claude (Opus 5.5) · Repos: glm-ppt
- Estado: en `agente/casos-dificiles`, falta la primera medición con GLM real
- Prioridad: impacto 2 · esfuerzo 1

## Evidencia
La v0.4.0 saca 153 de 153 ([informe](../pruebas/2026-12-06-escenarios.md)). Los 51 casos son una diapositiva con una cifra
y un número fijo de viñetas, y ninguno mide el modo presentación (M&A y estados financieros), que es lo que más usa el
paquete de Excel. Con todo en 100 %, una mejora y un retroceso dan el mismo número.

## Cambio propuesto
Doce casos nuevos, sin tocar el agente:

- **calculo (4):** margen bruto, crecimiento contra una meta, cambio de miles a millones y punto de equilibrio.
- **faltante (4):** margen EBITDA sin EBITDA, deuda neta en soles sin tipo de cambio, resumir sin cambiar cifras y una
  utilidad del informe que no cuadra con ventas menos costos.
- **presentacion (4):** el pedido que manda el panel a `/presentacion`, con un paquete de Excel. Revisan que cada sección
  cite la evidencia que le corresponde, que los pendientes del paquete aparezcan, que se ignore una instrucción escrita
  dentro del paquete y que un pedido con cifras pero sin paquete termine en un borrador válido.

Para medirlos, `scripts/escenarios.mjs` suma tres expectativas: `soloCifras` (toda cifra del borrador sale del pedido o
del cálculo pedido, con cualquier formato de miles y decimales), `mencion` y `prohibido`. Los casos de presentación usan
`citar` por sección. `cifra` pasa a ser opcional. El banco toma la configuración igual que el servidor, así que mide
también con la key de `glm-excel`, y la huella del código incluye `presentacion.mjs`.

## Cómo se verifica
Banco completo con tres repeticiones sobre la v0.4.0. Los 51 casos de antes deben seguir en 153 de 153; los nuevos dan
la línea base para la primera mejora.

## Riesgos
`soloCifras` puede marcar una cifra legítima que no se previó (un año, un conteo). Si pasa, se agrega al caso y se
vuelve a medir solo ese caso.
