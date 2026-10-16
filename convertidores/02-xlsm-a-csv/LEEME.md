# XLSM/XLSX a CSV

1. Copia el libro de origen en `entrada`.
2. Abre PowerShell en la carpeta principal del proyecto
   `convertidor-xlsm-xml2003`.
3. Ejecuta, sustituyendo `libro.xlsm` por el nombre de tu archivo:

```powershell
java -jar ".\convertidores\02-xlsm-a-csv\convertidor-xlsm-csv.jar" `
  ".\convertidores\02-xlsm-a-csv\entrada\libro.xlsm" `
  ".\convertidores\02-xlsm-a-csv\salida\libro-csv.csv"
```

El resultado aparece en `salida`, usa `;` y está codificado en UTF-8. El
conversor usa la única hoja visible, excluyendo las hojas de ayuda (AYUDA).
No altera el libro original. Requiere Java 14+.
Consulta `..\LEEME-PRIMERO.md` para la guía general.
