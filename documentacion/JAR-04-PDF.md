# JAR 04 — XLSM/XLSX a PDF

Genera el PDF con el diseño oficial F-014/F-025 (logo, recuadro del título, metadatos subrayados, banda azul y tabla con bordes).

**JAR:** `convertidores/04-xlsm-a-pdf/convertidor-xlsm-pdf.jar`

## Sintaxis

```
java -jar convertidor-xlsm-pdf.jar <entrada.xlsm> [salida.pdf]
```

## Windows (CMD)

```bat
java -jar "E:\repos\formatosgenero\convertidores\04-xlsm-a-pdf\convertidor-xlsm-pdf.jar" ^
  "E:\repos\formatosgenero\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "E:\repos\formatosgenero\genero\datos\EXPORTAR\PDF\BCS-f025-20261127.pdf"
```

## Linux

```bash
java -jar /ruta/al/repo/convertidores/04-xlsm-a-pdf/convertidor-xlsm-pdf.jar \
  "/ruta/al/repo/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
  "/ruta/al/repo/genero/datos/EXPORTAR/PDF/BCS-f025-20261127.pdf"
```

## Salida esperada

```
Convertido: ...\BCS-f025-20261127.pdf
Hojas: 1; celdas con contenido: 69
```

## Notas importantes

- El PDF usa colores de trazo en **RGB** (no escala de grises) para que funcione en Chrome y Edge.
- Incluye `/ID` en el trailer y `/Length` exacto en los streams (compatible con visores estrictos).
- Bordes laterales del bloque de metadatos cerrados.
- Verificado con Java 11 (Amazon Corretto) y Java 17.
