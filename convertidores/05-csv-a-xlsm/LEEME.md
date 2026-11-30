# CSV a XLSM

1. Copia la plantilla `.xlsm` o `.xlsx` y el CSV con encabezados en `entrada`.
2. Abre PowerShell en la carpeta principal del proyecto
   `convertidor-xlsm-xml2003`.
3. Ejecuta, cambiando los nombres por los de tus archivos:

```powershell
java -jar ".\convertidores\05-csv-a-xlsm\convertidor-csv-xlsm.jar" `
  ".\convertidores\05-csv-a-xlsm\entrada\plantilla.xlsm" `
  ".\convertidores\05-csv-a-xlsm\entrada\datos.csv" `
  ".\convertidores\05-csv-a-xlsm\salida\resultado.xlsm"
```

El libro generado conserva la extensión de la plantilla (`.xlsm` o `.xlsx`), su diseño y sus estilos; solo cambian los datos de la hoja. El reporte `resultado-rechazados.csv` aparece en `salida`.

Agrega `--sin-validaciones` antes de la plantilla para importar todas las filas sin aplicar reglas ni validar direcciones (útil con plantillas `.xlsx`, que no tienen validaciones). Las
columnas `DIRECCION`, `DIRECCION1` y `DIRECCION2` validan las direcciones OPC;
los registros inválidos se excluyen y el reporte explica el motivo. Requiere
Java 8+. Consulta `..\LEEME-PRIMERO.md` para la guía general.
