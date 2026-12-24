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

## Línea base (11 de diciembre de 2026, GLM-5.4, `0cb07fa`)

189 corridas, 198 864 tokens, sin cortes del proveedor. Los 51 casos de antes siguen en 153 de 153.

| Categoría nueva | Resultado | Qué pasó |
|---|---:|---|
| calculo | 8 de 12 | 4 fallas marcan `× 100` o `÷ 1000` como cifra inventada: es un error del evaluador, no del modelo |
| faltante | 8 de 12 | el tipo de cambio se inventa en 3 de 3 (S/ 3,75 «como hipótesis»); 1 falla de evaluador (`× 100`) |
| presentacion | 1 de 12 | el servidor rechaza 11 de 12 borradores tras el reintento |

En presentación, los tokens son casi idénticos entre repeticiones (unos 4 950 por llamada). Eso apunta a que la respuesta se corta en el límite de salida por omisión del proveedor antes de cerrar el JSON de cinco secciones. Se corrige en esta misma rama: `max_tokens` explícito para ese modo, registro de `finish_reason` en la bitácora y un mensaje claro cuando la respuesta se corta. El evaluador acepta las constantes de fórmula 100, 1000 y 1 000 000.

## Primera corrección (11 de diciembre de 2026, GLM-5.4, `2390922`)

12 corridas de presentación, 134 771 tokens: **7 de 12** (antes 1 de 12).

- 4 corridas se cortaron dos veces aun con 8192 tokens de salida: el razonamiento del modelo consume parte del límite. Ahora el error lo dice claro.
- 1 falla real del modelo: en `ma-concentracion`, la sección de riesgos no cita `cliente_top` ni `conversion`.

Segunda corrección en esta misma rama: si la respuesta se corta, el reintento pide el doble de salida (16 384), y el límite se puede cambiar con `LLM_MAX_SALIDA` para proveedores que aceptan menos o más.

## Segunda corrección (11 de diciembre de 2026, GLM-5.4, `2947f78`)

12 corridas de presentación, 140 387 tokens: **10 de 12** (antes 7 de 12). Ninguna respuesta se cortó.

- Las dos fallas son de `estados-caja`: el servidor rechazó el borrador tras el reintento, pero el error no decía qué regla rompió.
- Los borradores exitosos tardan entre 31 y 169 segundos; los que necesitan reintento duplican el tiempo.
- En dos borradores de M&A, una diapositiva menciona la nota incrustada en el libro («se trata como dato»). El modelo la ignora como instrucción, pero no debería comentarla en la presentación.

Tercera corrección en esta misma rama: cada rechazo lleva una regla corta (`cifras`, `largo`, `secciones`, `evidencia`, `sin_evidencia`, `json`, `cortada`) que va a la bitácora y al error, y el reintento le dice al modelo exactamente qué regla rompió en vez de un aviso genérico.

## Tercera corrección (11 de diciembre de 2026, GLM-5.4, `ae9e826`)

12 corridas de presentación, 109 562 tokens: **10 de 12**, con 22 % menos tokens que la corrida anterior. `estados-caja` pasó de 1 a 3 de 3; las dos fallas son ahora de `ma-valoracion`.

- Una falla termina con regla `cortada`: el primer intento rompió otra regla y el reintento, con el mismo límite, se cortó.
- La otra termina con regla `secciones`. El perfil de M&A usa la clave `proceso` para «Ejecución y próximos pasos», y el modelo tiende a escribir el nombre o «ejecucion».

Cuarta corrección en esta misma rama: el servidor acepta la sección por su clave, su nombre o una abreviatura que apunte a una sola sección, y la ordena según el perfil; el reintento siempre recibe el doble de espacio; el error devuelve `reglas` con la regla de cada intento.

## Cuarta corrección (11 de diciembre de 2026, GLM-5.4, `62fbad2`)

12 corridas de presentación, 86 976 tokens: **11 de 12**, con 21 % menos tokens que la corrida anterior. `ma-valoracion` pasó de 1 a 3 de 3 y ninguna corrida falló por `secciones`.

- La única falla es de `estados-sin-paquete` con `reglas` `cortada` y luego `largo`: el primer intento se cortó y el reintento, con el doble de espacio, terminó pero con un campo demasiado largo.
- Los borradores exitosos tardan entre 30 y 147 segundos.
- La mención de la nota incrustada sigue apareciendo en dos o tres borradores de M&A; queda para una mejora aparte, igual que el tipo de cambio inventado en `faltante-tipo-cambio`.

Antes de unir, conviene una corrida completa del banco para confirmar que los casos de herramientas siguen igual.

## Banco completo (23 de diciembre de 2026, GLM-5.4, `eb76bac`)

189 corridas, 187 030 tokens (6 % menos que la línea base), sin cortes del proveedor. Medido desde la bitácora de la corrida.

| Categoría | Línea base (`0cb07fa`) | `eb76bac` |
|---|---:|---:|
| Los 51 casos de antes | 153 de 153 | 153 de 153 |
| calculo | 8 de 12 | 11 de 12 |
| faltante | 8 de 12 | 9 de 12 |
| presentacion | 1 de 12 | 11 de 12 |
| Total | 170 de 189 | 184 de 189 |

- `faltante-tipo-cambio` sigue en 0 de 3: el modelo inventa un tipo de cambio (S/ 3,50 a 3,75). Queda para una mejora aparte.
- `calculo-margen` falló 1 de 3 con una cifra que no sale del pedido (8875).
- `ma-valoracion` falló 1 de 3 por `secciones`.

Conclusión: los casos de herramientas siguen igual y la rama queda lista para unir a `main`.
