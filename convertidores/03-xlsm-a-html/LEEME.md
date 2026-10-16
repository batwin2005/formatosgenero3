# XLSM/XLSX a HTML

1. Copia el libro de origen en `entrada`.
2. Abre PowerShell en la carpeta principal del proyecto
   `convertidor-xlsm-xml2003`.
3. Ejecuta, sustituyendo `libro.xlsm` por el nombre de tu archivo:

```powershell
java -jar ".\convertidores\03-xlsm-a-html\convertidor-xlsm-html.jar" `
  ".\convertidores\03-xlsm-a-html\entrada\libro.xlsm" `
  ".\convertidores\03-xlsm-a-html\salida\libro-html.html"
```

El HTML se guarda en `salida` e incluye tablas de las hojas visibles. No
altera el libro original. Requiere Java 14+.
Consulta `..\LEEME-PRIMERO.md` para la guía general.
