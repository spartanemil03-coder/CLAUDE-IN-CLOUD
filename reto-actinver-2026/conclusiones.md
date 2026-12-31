# Conclusiones: Reto Actinver 2026

Resultado del portafolio comprado el 8 de octubre y conservado sin cambios hasta el cierre del reto, el 13 de noviembre de 2026.

## Resultado

**Valuación final estimada: ~$726,000 (-27.4%, unos -$274,000).** Se calcula con cierres de Yahoo Finance (`scripts/05_resultado_final.py`). La cifra y la posición oficiales no están registradas aquí. La última captura de la plataforma es del 9 de noviembre: $697,343.73 (-30.27%), lugar 1,117. El estimado difiere menos de 1% de las capturas del 16 de octubre, 19 de octubre y 9 de noviembre.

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
3. **"Probabilidad de top 3" estaba mal nombrada.** Era la probabilidad de superar +20%, umbral tomado de una sola nota de prensa sobre otra edición. La probabilidad real de quedar entre los 3 primeros de más de 1,100 participantes no se calculó.
4. **Las señales nunca se probaron con datos pasados.** El potencial según analistas, el momento y el valor IC = 0.05 fueron supuestos. MU llegaba de subir ~366% en 12 meses, y eso contó a favor.
5. **No hubo regla de salida.** La propuesta decía no mover nada. Se mencionó fijar un límite de pérdida, pero no se definió ninguno.
6. **Se mantuvo INTC en su reporte.** Ya se había calculado que cayó en 9 de sus últimos 15 reportes, con un movimiento promedio de ~10%. Aun así se conservó ~40% del portafolio en ella.

## Qué sí funcionó

- **El riesgo estaba medido.** El modelo daba 5% de probabilidad a perder $274,000 o más, y el resultado quedó justo ahí. Un caso no valida el modelo, pero la pérdida estaba dentro de lo que advertía. Falló la decisión de aceptar ese riesgo.
- **Las órdenes limitadas** evitaron pagar toda la diferencia entre compra y venta en MU.
- **Los datos y cálculos son reproducibles** con los scripts de esta carpeta.

## Track del Inversionista

- **Semanas 1 y 2:** operaciones hechas (acciones y fondo ACTIGOB). La evaluación de la semana 2 se contestó.
- **Semanas 3 a 5 (ETF, acción y operación libre):** no hay registro, y todo indica que no se hicieron. El poder de compra fue exactamente $32,724.93 del 15 de octubre al 9 de noviembre; cualquier compra lo habría bajado.
- **Semana 6 y resultado del premio por avance:** sin información.

## Para la próxima vez

1. Limitar el peso por **sector**, no solo por emisora.
2. Definir antes de comprar una pérdida máxima y qué se hará al llegar a ella.
3. Decidir antes de cada reporte de resultados si se conserva la posición, y de qué tamaño.
4. Probar las señales con datos históricos antes de usarlas para elegir.
5. Comparar siempre contra algo simple, como el IPC: +9.6% en este periodo.
6. En un concurso, cuidar primero los premios que dependen del esfuerzo propio.

Con dinero real, esta concentración no habría sido razonable.
