# JAR 05 — CSV a XLSM (plantilla con macros)

Carga un CSV normalizado dentro de la plantilla de macros y genera el XLSM con validaciones activas.

**JAR:** `convertidores/05-csv-a-xlsm/convertidor-csv-xlsm.jar`

## Sintaxis

```
java -jar convertidor-csv-xlsm.jar [--sin-validaciones] <plantilla.xlsm> <datos.csv> [salida.xlsm]
```

- `--sin-validaciones`: opcional; desactiva las validaciones (no se usa en la exportación EXCEL).
- `plantilla.xlsm`: `genero/formatos/macros/MACROS OPC-VS-<formato>.xlsm`.
- `datos.csv`: CSV normalizado de `genero/datos/IMPORTAR/CSV/`.
- `salida.xlsm`: opcional.

## Windows (CMD)

```bat
java -jar "E:\repos\formatosgenero\convertidores\05-csv-a-xlsm\convertidor-csv-xlsm.jar" ^
  "E:\repos\formatosgenero\genero\formatos\macros\MACROS OPC-VS-F-025.xlsm" ^
  "E:\repos\formatosgenero\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "E:\repos\formatosgenero\genero\datos\EXPORTAR\EXCEL\XLSM\BCS-f025-20261127.xlsm"
```

## Linux

```bash
java -jar /ruta/al/repo/convertidores/05-csv-a-xlsm/convertidor-csv-xlsm.jar \
  "/ruta/al/repo/genero/formatos/macros/MACROS OPC-VS-F-025.xlsm" \
  "/ruta/al/repo/genero/datos/IMPORTAR/CSV/ENTRADA OPC-VS-F-025.csv" \
  "/ruta/al/repo/genero/datos/EXPORTAR/EXCEL/XLSM/BCS-f025-20261127.xlsm"
```

## Salida esperada

```
Convertido: ...\BCS-f025-20261127.xlsm
Hoja: xl/worksheets/sheet4.xml; registros importados: 5; columnas relacionadas: 10
Validaciones: ningún dato rechazado.
```

Si hay filas rechazadas se genera `<base>-rechazados.csv` junto al XLSM.
