# El borrador puede exceder el número de viñetas pedido
- Fecha: 2026-12-06 · Autor: Codex · Repos: glm-ppt
- Estado: hecha (`e07c065`), 153/153 verificadas
- Prioridad: impacto 2 · esfuerzo 1

## Evidencia
En el piloto, `caja-accion` pidió tres viñetas y recibió cuatro. En la segunda repetición formal, `cobranza-accion` también recibió cuatro. En ambos casos, la viñeta extra repetía un resultado o una recomendación. [Informe de escenarios](../pruebas/2026-12-06-escenarios.md).

El ajuste inicial al sistema (`a637141`) obtuvo 149/153 frente a 152/153 en la línea base. Tres corridas excedieron la cantidad pedida y una devolvió un formato inválido con HTTP 200 del proveedor. La instrucción por sí sola no bastó. La validación local y el reintento completaron 153/153 casos con 1 borradores regenerados. [Evidencia del primer cambio](../pruebas/2026-12-06-escenarios-2026-12-06T14-59-50-788Z.json).

## Problema
El contrato del servidor permite entre una y cuatro viñetas. El sistema no indica cómo hacer cumplir la cantidad más estrecha que pide la persona. Una viñeta de más reduce el espacio del texto en la diapositiva.

## Cambio propuesto
Validar en `server.mjs` la longitud de `bullets` cuando hay una instrucción explícita. Reintentar una vez si el proveedor devuelve un borrador inválido o con distinta cantidad. Cada llamada queda en la bitácora y el borrador válido pasa a revisión antes de la inserción.

## Cómo se verifica
Comparar tres repeticiones del banco completo de PowerPoint para contar incumplimientos de cantidad y comprobar que se conservan los valores calculados.

## Riesgos
La instrucción puede llevar a agrupar información que queda más legible en dos puntos. Aplicarla cuando la persona pidió una cantidad explícita.

## Revisión
Codex — A favor. La comparación incluye los pedidos de una, dos y tres viñetas y los casos en que la persona decide revisar sin insertar.
