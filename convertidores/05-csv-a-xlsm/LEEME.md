# CSV a XLSM

1. Copia la plantilla `.xlsm` y el CSV con encabezados en `entrada`.
2. Abre PowerShell en la carpeta principal del proyecto
   `convertidor-xlsm-xml2003`.
3. Ejecuta, cambiando los nombres por los de tus archivos:

```powershell
java -jar ".\convertidores\05-csv-a-xlsm\convertidor-csv-xlsm.jar" `
  ".\convertidores\05-csv-a-xlsm\entrada\plantilla.xlsm" `
  ".\convertidores\05-csv-a-xlsm\entrada\datos.csv" `
  ".\convertidores\05-csv-a-xlsm\salida\resultado.xlsm"
```

El XLSM generado y `resultado-rechazados.csv` aparecen en `salida`. Las
columnas `DIRECCION`, `DIRECCION1` y `DIRECCION2` validan las direcciones OPC;
los registros inválidos se excluyen y el reporte explica el motivo. Requiere
Java 14+. Consulta `..\LEEME-PRIMERO.md` para la guía general.
