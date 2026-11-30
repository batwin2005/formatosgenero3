# Guia rapida de los convertidores

## Requisito

Instala Java 8 o superior (los JAR se compilan con `--release 8`). Para comprobarlo, abre PowerShell y ejecuta:

```powershell
java -version
```

Los comandos de esta guia se ejecutan desde la carpeta
`convertidor-xlsm-xml2003`. En cada herramienta:

- Copia los archivos originales en `entrada`.
- Encuentra el resultado en `salida`.
- Los comandos indican explicitamente el nombre y la ubicacion del resultado.
- Los conversores no modifican el archivo original.
- Usa comillas en las rutas si contienen espacios.
- Para una prueba, puedes copiar `test-data\archivo-ejemplo.xlsm` a la carpeta
  `entrada` del convertidor que quieras probar.

## Herramientas

| Carpeta | JAR | Convierte |
|---|---|---|
| `01-xlsm-a-xml2003` | `convertidor-xlsm-xml2003.jar` | XLSM/XLSX a XML Spreadsheet 2003 |
| `02-xlsm-a-csv` | `convertidor-xlsm-csv.jar` | XLSM/XLSX a CSV |
| `03-xlsm-a-html` | `convertidor-xlsm-html.jar` | XLSM/XLSX a HTML |
| `04-xlsm-a-pdf` | `convertidor-xlsm-pdf.jar` | XLSM/XLSX a PDF |
| `05-csv-a-xlsm` | `convertidor-csv-xlsm.jar` | CSV a una plantilla XLSM/XLSX |
| `06-bcs-a-xlsx` | `convertidor-bcs-xlsx.jar` | CSV BCS a XLSX con la plantilla vacía |

## 1. XLSM/XLSX a XML Spreadsheet 2003

Pon el libro que vas a convertir dentro de `01-xlsm-a-xml2003\entrada`. Desde
PowerShell, ejecuta:

```powershell
java -jar ".\convertidores\01-xlsm-a-xml2003\convertidor-xlsm-xml2003.jar" `
  ".\convertidores\01-xlsm-a-xml2003\entrada\libro.xlsm" `
  ".\convertidores\01-xlsm-a-xml2003\salida\libro-xml.xml"
```

Cambia `libro.xlsm` por el nombre real del archivo. Acepta `.xlsm` y `.xlsx`.
Exporta las hojas visibles. El XML no conserva las macros VBA.

## 2. XLSM/XLSX a CSV

Pon el libro en `02-xlsm-a-csv\entrada` y ejecuta:

```powershell
java -jar ".\convertidores\02-xlsm-a-csv\convertidor-xlsm-csv.jar" `
  ".\convertidores\02-xlsm-a-csv\entrada\libro.xlsm" `
  ".\convertidores\02-xlsm-a-csv\salida\libro-csv.csv"
```

Usa punto y coma como separador. Este conversor requiere que el libro tenga
una sola hoja visible.

## 3. XLSM/XLSX a HTML

Pon el libro en `03-xlsm-a-html\entrada` y ejecuta:

```powershell
java -jar ".\convertidores\03-xlsm-a-html\convertidor-xlsm-html.jar" `
  ".\convertidores\03-xlsm-a-html\entrada\libro.xlsm" `
  ".\convertidores\03-xlsm-a-html\salida\libro-html.html"
```

Exporta las hojas visibles a tablas HTML.

## 4. XLSM/XLSX a PDF

Pon el libro en `04-xlsm-a-pdf\entrada` y ejecuta:

```powershell
java -jar ".\convertidores\04-xlsm-a-pdf\convertidor-xlsm-pdf.jar" `
  ".\convertidores\04-xlsm-a-pdf\entrada\libro.xlsm" `
  ".\convertidores\04-xlsm-a-pdf\salida\libro-pdf.pdf"
```

Este conversor requiere que el libro tenga una sola hoja visible.

## 5. CSV a XLSM

Pon en `05-csv-a-xlsm\entrada` tanto la plantilla (`.xlsm` o `.xlsx`) como el CSV. El CSV
debe incluir una fila de encabezados que coincidan con los de la plantilla.
Ejecuta:

```powershell
java -jar ".\convertidores\05-csv-a-xlsm\convertidor-csv-xlsm.jar" `
  ".\convertidores\05-csv-a-xlsm\entrada\plantilla.xlsm" `
  ".\convertidores\05-csv-a-xlsm\entrada\datos.csv" `
  ".\convertidores\05-csv-a-xlsm\salida\resultado.xlsm"
```

El programa crea el XLSM de salida y, junto a este, un archivo
`resultado-rechazados.csv`. Cada fila inválida queda fuera del XLSM y el
reporte explica cuál campo falló y por qué.

Para las columnas `DIRECCION`, `DIRECCION1`, `DIRECCION2` o encabezados iguales
con `*` al final, se verifican las reglas OPC de dirección. Por ejemplo,
`CALLE 13 # 8 - 50 SUR` y `CALLE 13 # 8-50 SUR` son válidas. Una dirección
como `AAA` se rechaza con el motivo y una sugerencia de corrección.

## Ayuda

Cada subcarpeta de herramienta incluye su propio `LEEME.md`. El archivo
`..\README.md` contiene detalles adicionales, notas de formatos y compilacion.
