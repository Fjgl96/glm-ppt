# El borrador puede exceder el número de viñetas pedido
- Fecha: 2026-12-06 · Autor: Codex · Repos: glm-ppt
- Estado: en curso (rama `agente/escenarios`, commit `a637141`)
- Prioridad: impacto 2 · esfuerzo 1

## Evidencia
En el piloto, `caja-accion` pidió tres viñetas y recibió cuatro. En la segunda repetición formal, `cobranza-accion` también recibió cuatro. En ambos casos, la viñeta extra repetía un resultado o una recomendación. [Informe de escenarios](../pruebas/2026-12-06-escenarios.md).

## Problema
El contrato del servidor permite entre una y cuatro viñetas. El sistema no indica cómo hacer cumplir la cantidad más estrecha que pide la persona. Una viñeta de más reduce el espacio del texto en la diapositiva.

## Cambio propuesto
Pedir en `server.mjs` que el modelo compruebe la longitud de `bullets` antes de contestar y agrupe ideas si necesita ajustarse. Mantener el borrador editable y su revisión antes de la inserción.

## Cómo se verifica
Comparar tres repeticiones del banco completo de PowerPoint para contar incumplimientos de cantidad y comprobar que se conservan los valores calculados.

## Riesgos
La instrucción puede llevar a agrupar información que queda más legible en dos puntos. Aplicarla cuando la persona pidió una cantidad explícita.

## Revisión
Codex — A favor. La comparación incluye los pedidos de una, dos y tres viñetas y los casos en que la persona decide revisar sin insertar.
