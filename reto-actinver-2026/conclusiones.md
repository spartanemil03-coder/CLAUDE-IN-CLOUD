# Mi primer portafolio: conclusiones del Reto Actinver 2026

**Proyecto cerrado.** El reto terminó el 13 de noviembre de 2026 y no quedan operaciones pendientes. Se conserva como precedente para los portafolios que sigan.

## Conclusión

El portafolio perdió 27.5% y quedó en el lugar 1,117 de 1,118. Se armó para ganar, no para cuidar el dinero: como el premio por rendimiento era solo para los tres primeros, 91% se puso en Micron e Intel, las dos acciones con las que el modelo veía más posibilidades de subir mucho. Las dos cayeron. Intel perdió 28.6% en un día por su reporte y una semana después se desplomó todo el sector de semiconductores.

El modelo había avisado que una pérdida así era posible, con cerca de 5% de probabilidad. Por eso el problema no fue solo mala suerte: fue haber aceptado ese riesgo sin límite de pérdida y sin repartir el dinero entre sectores. Las opciones más tranquilas que se descartaron habrían terminado mucho mejor: el portafolio balanceado casi en cero y la idea original en -9.3%.

Queda un aprendizaje útil para cuando el dinero sea de verdad: tener cinco acciones no es diversificar si casi todo depende de lo mismo, y conviene decidir cuánto se está dispuesto a perder antes de comprar, no después.

Resultado del portafolio comprado el 8 de octubre y conservado sin cambios hasta el cierre del reto, el 13 de noviembre de 2026.

## Resultado

**Resultado en el ranking de la plataforma: -$275,058.41 (-27.5%), lugar 1,117 de los 1,118 de la lista.** Equivale a una valuación de $724,941.59.

El dato viene de una captura del 17 de noviembre, cuando el ranking ya no se movía con el mercado. Coincide con el estimado propio al cierre del 13 de noviembre: $725,979 (`scripts/05_resultado_final.py`), una diferencia de ~$1,000. Ese mismo día la sección "Tu inversión" mostraba $658,198.36 (-34.18%), porque siguió valuándose después del cierre del reto; no es el resultado.

**Los tres primeros lugares ganaron $160,787, $159,062 y $153,912** (+16.1%, +15.9% y +15.4%). El décimo ganó $105,999 (+10.6%).

| Emisora | Precio, 8 oct a 13 nov | Resultado en pesos |
|---|---|---|
| INTC | -44.3% (USD) | -$176,000 |
| MU | -24.9% (USD) | -$109,000 |
| PINFRA, GFNORTE y BOLSA | +12.8%, +8.1%, +10.4% | +$9,300 en conjunto |

En el mismo periodo: índice de semiconductores (SOX) -19.6%, S&P 500 -2.6%, IPC +9.6%.

**Días decisivos**
- **30 de octubre:** Intel cayó 28.6% tras su reporte. El portafolio perdió ~$119,000 en un día.
- **5 de noviembre:** el SOX cayó 12.2% y MU 17.5%. Mínimo del reto: ~$640,000 (-36%).

## Qué habría pasado con las otras opciones

Mismos precios, sin costos de operar:

| Portafolio | Resultado |
|---|---|
| Elegido (MU 50, INTC 41, relleno 9) | -28.3% |
| Idea original (NVDA + Banorte) | -9.3% |
| Balanceado de 5 (MU, LAB B, CEMEX, GCC, BABA) | -0.1% |

Las dos alternativas descartadas salieron mucho mejor. Es un solo resultado y no demuestra cuál era mejor de antemano, pero sí muestra lo que costó concentrar.

## Qué se hizo mal

1. **Se optimizó un solo objetivo.** Se buscó la probabilidad de superar +20%, y con ese criterio el modelo siempre prefiere lo más volátil. El pronóstico casi no influía: sin él ganaba el mismo portafolio.
2. **No era diversificación.** Había 5 emisoras, pero 91% estaba en dos acciones del mismo sector. Las otras tres solo cumplían la regla.
3. **"Probabilidad de top 3" estaba mal nombrada.** Era la probabilidad de superar +20%, umbral tomado de una sola nota de prensa sobre otra edición. El umbral resultó equivocado: el tercer lugar entró con +15.4% y ninguno de los tres llegó a +20%. La probabilidad real de quedar entre los 3 primeros de más de 1,100 participantes no se calculó.
4. **Las señales nunca se probaron con datos pasados.** El potencial según analistas, el momento y el valor IC = 0.05 fueron supuestos. MU llegaba de subir ~366% en 12 meses, y eso contó a favor.
5. **No hubo regla de salida.** La propuesta decía no mover nada. Se mencionó fijar un límite de pérdida, pero no se definió ninguno.
6. **Se mantuvo INTC en su reporte.** Ya se había calculado que cayó en 9 de sus últimos 15 reportes, con un movimiento promedio de ~10%. Aun así se conservó ~40% del portafolio en ella.

## Qué sí funcionó

- **El riesgo estaba medido.** El modelo daba 5% de probabilidad a perder $274,000 o más, y el resultado quedó justo ahí. Un caso no valida el modelo, pero la pérdida estaba dentro de lo que advertía. Falló la decisión de aceptar ese riesgo.
- **Las órdenes limitadas** evitaron pagar toda la diferencia entre compra y venta en MU.
- **Los datos y cálculos son reproducibles** con los scripts de esta carpeta.

## Track del Inversionista

- **Semanas 1 y 2:** operaciones hechas (acciones y fondo ACTIGOB). La evaluación de la semana 2 se contestó.
- **Semanas 3 a 5 (ETF, acción y operación libre):** no hay registro, y todo indica que no se hicieron. El poder de compra fue exactamente $32,724.93 en todas las capturas del 15 de octubre al 17 de noviembre; cualquier compra lo habría bajado.
- **Semana 6 y resultado del premio por avance:** sin información. Si faltaron operaciones, el track quedó incompleto y no compite por los 48 premios, según las bases.

## Para la próxima vez

1. Limitar el peso por **sector**, no solo por emisora.
2. Definir antes de comprar una pérdida máxima y qué se hará al llegar a ella.
3. Decidir antes de cada reporte de resultados si se conserva la posición, y de qué tamaño.
4. Probar las señales con datos históricos antes de usarlas para elegir.
5. Comparar siempre contra algo simple, como el IPC: +9.6% en este periodo.
6. En un concurso, cuidar primero los premios que dependen del esfuerzo propio.

Con dinero real, esta concentración no habría sido razonable.
