# Directorio de archivos BCS

Aquí se colocan los archivos CSV de BCS que se van a importar. El proceso de
importación elegirá automáticamente el más reciente según el formato.

## Convención de nombres

```
BCS-f014-aaaaMMdd.csv
BCS-f025-aaaaMMdd.csv
```

- `f014` / `f025`: formato OPC-VS al que pertenece el archivo.
- `aaaaMMdd`: fecha del archivo (por ejemplo, `20261127` = 27/11/2026).

Ejemplos actuales:

- `BCS-f014-20261127.csv`
- `BCS-f025-20261127.csv`

Cuando haya varios archivos de un mismo formato, se tomará el de fecha mayor.
Los archivos originales no se modifican: se trabaja sobre una copia
normalizada al formato oficial antes de cargarlos o exportarlos.

El nombre de los archivos exportados lleva el BCS de origen: con un solo
archivo se usa su nombre (`BCS-f014-20261127.pdf`); con el modo "todos" se usa
un rango (`BCS-f014-20260101-20261231.pdf`).
