# XLSM/XLSX a PDF

1. Copia el libro de origen en `entrada`.
2. Abre PowerShell en la carpeta principal del proyecto
   `convertidor-xlsm-xml2003`.
3. Ejecuta, sustituyendo `libro.xlsm` por el nombre de tu archivo:

```powershell
java -jar ".\convertidores\04-xlsm-a-pdf\convertidor-xlsm-pdf.jar" `
  ".\convertidores\04-xlsm-a-pdf\entrada\libro.xlsm" `
  ".\convertidores\04-xlsm-a-pdf\salida\libro-pdf.pdf"
```

El PDF se guarda en `salida`. El conversor usa la única hoja visible,
excluyendo las hojas de ayuda (AYUDA) y no altera el libro original.
Requiere Java 14+. Consulta `..\LEEME-PRIMERO.md` para la guía general.
