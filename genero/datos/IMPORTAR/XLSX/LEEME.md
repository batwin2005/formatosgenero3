# Libros XLSX generados desde los BCS

Esta carpeta guarda los archivos `ENTRADA OPC-VS-F-014.xlsx` y
`ENTRADA OPC-VS-F-025.xlsx` que se generan al importar un BCS.

El flujo es:

```
data_importada\BCS\BCS-<formato>-aaaaMMdd.csv
   → CSV normalizado (estructura de plantillas\CSV)
   → JAR 05 con plantillas\EXCEL\PLANTILLA OPC-VS-<formato>.xlsx
   → esta carpeta
```

`main.4gl` guarda la ruta del último libro generado en `g_archivo_activo`.
`transformar_xlsm()` lo usa como entrada antes que el XLSM legacy de
`data_importada\EXCEL\XLSM`. Si no hay libro activo, se mantiene el flujo
anterior.

El nombre debe ser exactamente `ENTRADA OPC-VS-<formato>.xlsx`.
