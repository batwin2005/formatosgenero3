# BCS a XLSX

Toma los CSV BCS de un directorio, elige el más reciente de un formato,
normaliza los datos a la estructura de la plantilla CSV y genera un libro XLSX
con el diseño de la plantilla vacía.

```powershell
java -jar ".\convertidores\06-bcs-a-xlsx\convertidor-bcs-xlsx.jar" `
  ".\data_importada\BCS" "F-014" `
  ".\genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-014.csv" `
  ".\genero\formatos\plantillas\EXCEL\PLANTILLA OPC-VS-F-014.xlsx" `
  ".\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-014.csv" `
  ".\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-014.xlsx"
```

Los archivos BCS deben llamarse `BCS-f014-aaaaMMdd.csv` o
`BCS-f025-aaaaMMdd.csv`. Se selecciona el de fecha mayor.

La normalización incluye:

- fechas `aaaa/MM/dd` → `dd-MM-aaaa`;
- códigos DANE completos (`11` + `001` → `11001`);
- Direcciones en mayúsculas sin tildes, con `#` y numeración `n - n`;
- textos en mayúsculas y códigos sin ceros a la izquierda;
- en F-025, encabezado `TIPO DE IDENTIFICACION EMPRESA` y filas de metadatos
  (la FECHA se toma del nombre del archivo).

El libro se genera con el JAR 05, por lo que conserva estilos, anchos y hojas
de la plantilla; solo cambian los datos.

Agrega `--sin-validaciones` antes del directorio BCS para importar todas las
filas sin rechazar direcciones ni aplicar reglas (es el modo que usa `main.4gl`
con las plantillas `.xlsx`). Sin ese parámetro, las direcciones que no se
pueden normalizar se rechazan y se detallan en `*-rechazados.csv`.

Agrega `--todos` para procesar **todos** los BCS del formato en la carpeta,
ordenados por fecha, y concatenarlos en un solo libro. En ese modo el reporte
`*-rechazados.csv` incluye una columna `Archivo BCS` que identifica el archivo
de origen de cada fila. Requiere Java 8+.
