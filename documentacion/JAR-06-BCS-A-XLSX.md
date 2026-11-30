# JAR 06 — BCS a XLSX (normalización e importación)

Normaliza los CSV BCS y genera el libro XLSX que luego usan los JARs 01–05.

**JAR:** `convertidores/06-bcs-a-xlsx/convertidor-bcs-xlsx.jar`

## Sintaxis

```
java -jar convertidor-bcs-xlsx.jar [--sin-validaciones] [--todos] <directorioBCS> <F-014|F-025> <plantilla.csv> <plantilla.xlsx> <csvNormalizado> <salida.xlsx>
```

| Argumento | Descripción |
|---|---|
| `--sin-validaciones` | Opcional. Desactiva validaciones (lo usa el simulador y la app). |
| `--todos` | Opcional. Procesa todos los BCS del formato concatenados (importación masiva). |
| `directorioBCS` | `data_importada/BCS`. |
| `F-014\|F-025` | Formato. |
| `plantilla.csv` | `genero/formatos/plantillas/CSV/ENTRADA OPC-VS-<formato>.csv`. |
| `plantilla.xlsx` | `genero/formatos/plantillas/EXCEL/PLANTILLA OPC-VS-<formato>.xlsx`. |
| `csvNormalizado` | `genero/datos/IMPORTAR/CSV/ENTRADA OPC-VS-<formato>.csv`. |
| `salida.xlsx` | `genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-<formato>.xlsx`. |

## Windows (CMD)

```bat
java -jar "E:\repos\formatosgenero\convertidores\06-bcs-a-xlsx\convertidor-bcs-xlsx.jar" ^
  --sin-validaciones ^
  "E:\repos\formatosgenero\data_importada\BCS" F-025 ^
  "E:\repos\formatosgenero\genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "E:\repos\formatosgenero\genero\formatos\plantillas\EXCEL\PLANTILLA OPC-VS-F-025.xlsx" ^
  "E:\repos\formatosgenero\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "E:\repos\formatosgenero\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx"
```

Para masiva, agregar `--todos` después de `--sin-validaciones`.

## Linux

```bash
java -jar /ruta/al/repo/convertidores/06-bcs-a-xlsx/convertidor-bcs-xlsx.jar \
  --sin-validaciones \
  /ruta/al/repo/data_importada/BCS F-025 \
  "/ruta/al/repo/genero/formatos/plantillas/CSV/ENTRADA OPC-VS-F-025.csv" \
  "/ruta/al/repo/genero/formatos/plantillas/EXCEL/PLANTILLA OPC-VS-F-025.xlsx" \
  "/ruta/al/repo/genero/datos/IMPORTAR/CSV/ENTRADA OPC-VS-F-025.csv" \
  "/ruta/al/repo/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx"
```

## Salida esperada

```
Procesado: BCS-f025-20261127.csv (5 filas)
Convertido: ...\ENTRADA OPC-VS-F-025.xlsx
Hoja: xl/worksheets/sheet2.xml; registros importados: 5; columnas relacionadas: 10
Validaciones: desactivadas (--sin-validaciones).
Archivos BCS procesados: 1
Filas normalizadas: 5
CSV normalizado: ...\ENTRADA OPC-VS-F-025.csv
```

## Base de exportación

- `simple`: nombre del último BCS (`BCS-f025-20261127`).
- `masiva` con 2 o más archivos: `BCS-f025-<fechaMin>-<fechaMax>`.
- Sin BCS: se usa el fallback XLSM/XLSX legacy (JAR 02).
