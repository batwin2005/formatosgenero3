# XLSM/XLSX a XML Spreadsheet 2003

1. Copia el libro de origen en `entrada`.
2. Abre PowerShell en la carpeta principal del proyecto
   `convertidor-xlsm-xml2003`.
3. Ejecuta, sustituyendo `libro.xlsm` por el nombre de tu archivo:

```powershell
java -jar ".\convertidores\01-xlsm-a-xml2003\convertidor-xlsm-xml2003.jar" `
  ".\convertidores\01-xlsm-a-xml2003\entrada\libro.xlsm" `
  ".\convertidores\01-xlsm-a-xml2003\salida\libro-xml.xml"
```

El resultado aparece en `salida`. Acepta `.xlsm` y `.xlsx`. Exporta hojas
visibles y no incluye macros, imágenes ni objetos gráficos. Requiere Java 14+.
Consulta `..\LEEME-PRIMERO.md` para la guía general.
