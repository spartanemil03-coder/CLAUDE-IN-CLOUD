# Ejemplo de clase: tabla transversal abreviada, España 2011, varones

`TC_TablaTransversal.xlsx` es el archivo de ejemplo de la clase. La `Hoja1` reproduce con fórmulas la tabla de varones del Cuadro 4.3. **Los datos son de España, no de México.**

- `Tabla de mortalidad`: Cuadro 4.1 (generación francesa de 1899), como imagen.
- `Tabla transversales abreviadas`: insumos del Cuadro 4.2 (defunciones y población de España en 2011, INE).
- `Hoja1`: la tabla calculada (nmx, nqx, npx, lx, ndx, nAx, nLx, Tx, ex) para las edades 0, 1-4, 5-9, ..., 95-99 y 100+.

Resultado: **e0 = 79.17 años**, igual que en el Cuadro 4.3. Un cálculo independiente en Python coincide en toda la columna ex.

**Pendiente:** la columna `nZx` tiene encabezado, pero está vacía. El Cuadro 4.3 sí la trae.

La tarea [`tarea-inegi-tablas-transversales/`](../tarea-inegi-tablas-transversales/) usa estas mismas fórmulas con datos de México 2025.
