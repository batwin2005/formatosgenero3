# Exportación EXCEL

Al elegir **EXCEL** en la pantalla de exportación se generan dos archivos con
el mismo nombre base (el BCS de origen o el libro legacy):

```
EXCEL\XLSX\<nombre>.xlsx
EXCEL\XLSM\<nombre>.xlsm
```

- **XLSX**: copia del libro activo generado desde el BCS (o del XLSM/XLSX
  legacy si no hay BCS).
- **XLSM**: se genera con el JAR 05 usando la plantilla
  `genero\formatos\macros\MACROS OPC-VS-<formato>.xlsm` y el CSV normalizado,
  por lo que conserva macros, validaciones y catálogos.

Si no hay CSV normalizado, se genera solo el XLSX y se registra el aviso en
`genero\datos\log.txt`.
