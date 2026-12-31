# Ejemplo de clase: tabla transversal abreviada, España 2011, varones

`TC_TablaTransversal.xlsx` es el archivo de ejemplo de la clase. La `Hoja1` reproduce con fórmulas la tabla de varones del Cuadro 4.3. **Los datos son de España, no de México.**

- `Tabla de mortalidad`: Cuadro 4.1 (generación francesa de 1899), como imagen.
- `Tabla transversales abreviadas`: insumos del Cuadro 4.2 (defunciones y población de España en 2011, INE).
- `Hoja1`: la tabla calculada (nmx, nqx, npx, lx, ndx, nAx, nLx, Tx, ex, nZx) para las edades 0, 1-4, 5-9, ..., 95-99 y 100+.

Resultado: **e0 = 79.17 años**, igual que en el Cuadro 4.3. Un cálculo independiente en Python coincide en toda la columna ex.

## Columna nZx

Es la probabilidad de que un grupo de edad llegue vivo al grupo siguiente cinco años después:

- Nacimientos a 0-4 años (fila 0): `(L0 + 4L1) / (5·l0)`.
- 0-4 a 5-9 (fila 1): `5L5 / (L0 + 4L1)`.
- Resto: `nLx+5 / nLx`.
- 95 años y más (fila 95): `T100 / T95`. La fila 100+ queda vacía, igual que en el cuadro.

Coincide con el Cuadro 4.3 a seis decimales hasta los 80 años. En 85, 90 y 95 difiere en menos de 0.00004, por el redondeo de los datos publicados.

La tarea [`tarea-inegi-tablas-transversales/`](../tarea-inegi-tablas-transversales/) usa estas mismas fórmulas con datos de México 2025.
