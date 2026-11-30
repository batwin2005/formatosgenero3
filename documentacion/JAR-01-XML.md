# JAR 01 — XLSM/XLSX a XML 2003

Convierte el libro activo (`.xlsm` o `.xlsx`) a XML 2003.

**JAR:** `convertidores/01-xlsm-a-xml2003/convertidor-xlsm-xml2003.jar`

## Sintaxis

```
java -jar convertidor-xlsm-xml2003.jar <entrada.xlsm> [salida.xml]
```

- `entrada.xlsm`: libro generado por el JAR 6 (o XLSM/XLSX legacy).
- `salida.xml`: opcional. Si se omite, se crea junto a la entrada con el mismo nombre y extensión `.xml`.

## Windows (CMD)

```bat
java -jar "E:\repos\formatosgenero\convertidores\01-xlsm-a-xml2003\convertidor-xlsm-xml2003.jar" ^
  "E:\repos\formatosgenero\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "E:\repos\formatosgenero\genero\datos\EXPORTAR\XML\BCS-f025-20261127.xml"
```

## Linux

```bash
java -jar /ruta/al/repo/convertidores/01-xlsm-a-xml2003/convertidor-xlsm-xml2003.jar \
  "/ruta/al/repo/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
  "/ruta/al/repo/genero/datos/EXPORTAR/XML/BCS-f025-20261127.xml"
```

## Salida esperada

```
Convertido: ...\BCS-f025-20261127.xml
```

Requisitos: Java 8+ (bytecode 52). La carpeta de destino debe existir.
