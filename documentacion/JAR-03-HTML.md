# JAR 03 — XLSM/XLSX a HTML

Genera una vista HTML del libro activo, con los mismos estilos (bordes, colores y metadatos).

**JAR:** `convertidores/03-xlsm-a-html/convertidor-xlsm-html.jar`

## Sintaxis

```
java -jar convertidor-xlsm-html.jar <entrada.xlsm> [salida.html]
```

## Windows (CMD)

```bat
java -jar "E:\repos\formatosgenero\convertidores\03-xlsm-a-html\convertidor-xlsm-html.jar" ^
  "E:\repos\formatosgenero\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "E:\repos\formatosgenero\genero\datos\EXPORTAR\HTML\BCS-f025-20261127.html"
```

## Linux

```bash
java -jar /ruta/al/repo/convertidores/03-xlsm-a-html/convertidor-xlsm-html.jar \
  "/ruta/al/repo/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
  "/ruta/al/repo/genero/datos/EXPORTAR/HTML/BCS-f025-20261127.html"
```

## Salida esperada

```
Convertido: ...\BCS-f025-20261127.html
```

El HTML incluye logo, encabezado azul, metadatos y las filas de detalle.
