# Documentación de JARs y conversiones

Para el flujo completo **manual, sin scripts y sin Genero**, ver [MANUAL-CONSOLA.md](../MANUAL-CONSOLA.md).

Cada JAR se documenta por separado con su sintaxis, ejemplos en Windows/Linux y salida esperada:

| JAR | Documento | Función |
|---|---|---|
| 01 | [JAR-01-XML.md](JAR-01-XML.md) | XLSM/XLSX → XML 2003 |
| 02 | [JAR-02-CSV.md](JAR-02-CSV.md) | XLSM/XLSX → CSV (fallback sin BCS) |
| 03 | [JAR-03-HTML.md](JAR-03-HTML.md) | XLSM/XLSX → HTML |
| 04 | [JAR-04-PDF.md](JAR-04-PDF.md) | XLSM/XLSX → PDF (diseño F-014/F-025) |
| 05 | [JAR-05-CSV-A-XLSM.md](JAR-05-CSV-A-XLSM.md) | CSV → XLSM con macros y validaciones |
| 06 | [JAR-06-BCS-A-XLSX.md](JAR-06-BCS-A-XLSX.md) | BCS → XLSX (normalización e importación) |

## Uso general

- Todos los JARs son compatibles con **Java 8+** (bytecode `major version 52`); probados con Java 11 y 17.
- Las rutas con espacios van entre comillas.
- La carpeta de destino debe existir previamente.
- Si Java no está en `PATH`, define `JAVA_HOME` o usa la ruta completa al `java.exe`.

## Scripts de ayuda (en la raíz del proyecto)

- `convertir.py` — lógica compartida Windows/Linux.
- `convertir.bat` — envoltorio Windows.
- `convertir.sh` — envoltorio Linux/macOS.
- `CONSOLA-LEEME.md` — comandos `importar`, `exportar`, `todo` y `limpiar`.

Ejemplo rápido:

```bat
convertir.bat todo F-025 PDF
```

```bash
./convertir.sh todo F-025 PDF
```
