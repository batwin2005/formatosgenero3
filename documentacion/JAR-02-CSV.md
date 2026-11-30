# JAR 02 — XLSM/XLSX a CSV

Convierte el libro activo a CSV (útil también para el fallback cuando no hay BCS).

**JAR:** `convertidores/02-xlsm-a-csv/convertidor-xlsm-csv.jar`

## Sintaxis

```
java -jar convertidor-xlsm-csv.jar <entrada.xlsm> [salida.csv]
```

- `entrada.xlsm`: libro `.xlsm` o `.xlsx`.
- `salida.csv`: opcional; por defecto `<entrada>-csv.csv`.

## Windows (CMD)

```bat
java -jar "E:\repos\formatosgenero\convertidores\02-xlsm-a-csv\convertidor-xlsm-csv.jar" ^
  "E:\repos\formatosgenero\data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-025.xlsm" ^
  "E:\repos\formatosgenero\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-025.csv"
```

## Linux

```bash
java -jar /ruta/al/repo/convertidores/02-xlsm-a-csv/convertidor-xlsm-csv.jar \
  "/ruta/al/repo/data_importada/EXCEL/XLSM/ENTRADA OPC-VS-F-025.xlsm" \
  "/ruta/al/repo/genero/datos/IMPORTAR/CSV/ENTRADA OPC-VS-F-025.csv"
```

## Salida esperada

```
Convertido: ...\ENTRADA OPC-VS-F-025.csv
```

Nota: este es el JAR que usa el simulador cuando **no hay BCS** y se cae al XLSM/XLSX legacy.
