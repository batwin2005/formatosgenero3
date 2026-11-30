# Manual de conversiones por consola (sin Genero, sin scripts)

Este manual permite ejecutar **todas las conversiones manualmente**, sin abrir el simulador ni el programa Genero. Solo se necesita una terminal y Java 8 o superior (probado con Java 11 y 17).

Convención: en los ejemplos se usa `REPO` como la ruta donde está clonado el proyecto.

- **Windows:** `set REPO=E:\repos\formatosgenero`
- **Linux:** `REPO=/ruta/al/repo`

Si Java no está en `PATH`, reemplaza `java` por la ruta completa, por ejemplo:
`C:\tools\jdk-17\bin\java.exe` en Windows o `/usr/lib/jvm/java-11/bin/java` en Linux.

---

## Antes de empezar: abrir la terminal en la carpeta del proyecto

Abre una terminal (CMD en Windows, Terminal en Linux) y **cambia al directorio del proyecto**. El nombre de la carpeta es `formatosgenero`.

### Windows (CMD)

```bat
cd /d E:\repos\formatosgenero
```

`cd /d` cambia de unidad (`E:`) y de carpeta a la vez. Para comprobar que estás ahí:

```bat
cd
dir convertidores
```

Debes ver las carpetas `01-xlsm-a-xml2003`, `02-xlsm-a-csv`, etc.

### Linux

```bash
cd /ruta/al/repo/formatosgenero
```

Para comprobar:

```bash
pwd
ls convertidores
```

### Nombre exacto de cada JAR

Los JARs están dentro de `convertidores/<carpeta>/` y se llaman así:

| JAR | Ruta desde la raíz del proyecto | Nombre del archivo |
|---|---|---|
| 01 | `convertidores\01-xlsm-a-xml2003\` | `convertidor-xlsm-xml2003.jar` |
| 02 | `convertidores\02-xlsm-a-csv\` | `convertidor-xlsm-csv.jar` |
| 03 | `convertidores\03-xlsm-a-html\` | `convertidor-xlsm-html.jar` |
| 04 | `convertidores\04-xlsm-a-pdf\` | `convertidor-xlsm-pdf.jar` |
| 05 | `convertidores\05-csv-a-xlsm\` | `convertidor-csv-xlsm.jar` |
| 06 | `convertidores\06-bcs-a-xlsx\` | `convertidor-bcs-xlsx.jar` |

En los comandos de este manual se usa la ruta completa desde `REPO`, así que **no es necesario entrar a cada subcarpeta**: basta con estar en la raíz del proyecto (o usar `REPO`).

Si prefieres entrar a la carpeta del JAR y usar solo el nombre:

```bat
cd /d E:\repos\formatosgenero\convertidores\06-bcs-a-xlsx
java -jar convertidor-bcs-xlsx.jar --sin-validaciones ...
```

Pero ojo: los argumentos de rutas (plantillas, CSV, salidas) entonces deben escribirse completos o relativos a esa carpeta. Por eso es más fácil quedarse en la raíz y usar `%REPO%`.

---

## Paso 1 — Importar los BCS (JAR 6)

Este paso normaliza los CSV de `data_importada/BCS` y genera el libro de trabajo que usarán los demás JARs.

### Windows (CMD)

```bat
set REPO=E:\repos\formatosgenero

java -jar "%REPO%\convertidores\06-bcs-a-xlsx\convertidor-bcs-xlsx.jar" --sin-validaciones ^
  "%REPO%\data_importada\BCS" F-025 ^
  "%REPO%\genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "%REPO%\genero\formatos\plantillas\EXCEL\PLANTILLA OPC-VS-F-025.xlsx" ^
  "%REPO%\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "%REPO%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx"
```

### Linux

```bash
REPO=/ruta/al/repo

java -jar "$REPO/convertidores/06-bcs-a-xlsx/convertidor-bcs-xlsx.jar" --sin-validaciones \
  "$REPO/data_importada/BCS" F-025 \
  "$REPO/genero/formatos/plantillas/CSV/ENTRADA OPC-VS-F-025.csv" \
  "$REPO/genero/formatos/plantillas/EXCEL/PLANTILLA OPC-VS-F-025.xlsx" \
  "$REPO/genero/datos/IMPORTAR/CSV/ENTRADA OPC-VS-F-025.csv" \
  "$REPO/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx"
```

**Importación masiva:** agregar `--todos` después de `--sin-validaciones`.

**Resultado:** se crean
`genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-025.csv` y
`genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx`.

El nombre base del BCS (por ejemplo `BCS-f025-20261127`) se usa para nombrar las exportaciones del paso 2.

---

## Paso 2 — Exportar a XML (JAR 1)

### Windows

```bat
java -jar "%REPO%\convertidores\01-xlsm-a-xml2003\convertidor-xlsm-xml2003.jar" ^
  "%REPO%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "%REPO%\genero\datos\EXPORTAR\XML\BCS-f025-20261127.xml"
```

### Linux

```bash
java -jar "$REPO/convertidores/01-xlsm-a-xml2003/convertidor-xlsm-xml2003.jar" \
  "$REPO/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
  "$REPO/genero/datos/EXPORTAR/XML/BCS-f025-20261127.xml"
```

---

## Paso 3 — Exportar a CSV (JAR 2)

### Windows

```bat
java -jar "%REPO%\convertidores\02-xlsm-a-csv\convertidor-xlsm-csv.jar" ^
  "%REPO%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "%REPO%\genero\datos\EXPORTAR\CSV\BCS-f025-20261127.csv"
```

### Linux

```bash
java -jar "$REPO/convertidores/02-xlsm-a-csv/convertidor-xlsm-csv.jar" \
  "$REPO/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
  "$REPO/genero/datos/EXPORTAR/CSV/BCS-f025-20261127.csv"
```

---

## Paso 4 — Exportar a HTML (JAR 3)

### Windows

```bat
java -jar "%REPO%\convertidores\03-xlsm-a-html\convertidor-xlsm-html.jar" ^
  "%REPO%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "%REPO%\genero\datos\EXPORTAR\HTML\BCS-f025-20261127.html"
```

### Linux

```bash
java -jar "$REPO/convertidores/03-xlsm-a-html/convertidor-xlsm-html.jar" \
  "$REPO/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
  "$REPO/genero/datos/EXPORTAR/HTML/BCS-f025-20261127.html"
```

---

## Paso 5 — Exportar a PDF (JAR 4)

### Windows

```bat
java -jar "%REPO%\convertidores\04-xlsm-a-pdf\convertidor-xlsm-pdf.jar" ^
  "%REPO%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "%REPO%\genero\datos\EXPORTAR\PDF\BCS-f025-20261127.pdf"
```

### Linux

```bash
java -jar "$REPO/convertidores/04-xlsm-a-pdf/convertidor-xlsm-pdf.jar" \
  "$REPO/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
  "$REPO/genero/datos/EXPORTAR/PDF/BCS-f025-20261127.pdf"
```

El PDF queda con el diseño oficial: logo, recuadro del título, metadatos subrayados, banda azul, tabla con bordes y las 5 filas de datos.

---

## Paso 6 — Exportar a EXCEL (XLSX + XLSM)

### 6a. XLSX: copiar el libro activo

**Windows**

```bat
copy /Y ^
  "%REPO%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "%REPO%\genero\datos\EXPORTAR\EXCEL\XLSX\BCS-f025-20261127.xlsx"
```

**Linux**

```bash
cp "$REPO/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
   "$REPO/genero/datos/EXPORTAR/EXCEL/XLSX/BCS-f025-20261127.xlsx"
```

### 6b. XLSM: JAR 5 con plantilla de macros y validaciones

**Windows**

```bat
java -jar "%REPO%\convertidores\05-csv-a-xlsm\convertidor-csv-xlsm.jar" ^
  "%REPO%\genero\formatos\macros\MACROS OPC-VS-F-025.xlsm" ^
  "%REPO%\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "%REPO%\genero\datos\EXPORTAR\EXCEL\XLSM\BCS-f025-20261127.xlsm"
```

**Linux**

```bash
java -jar "$REPO/convertidores/05-csv-a-xlsm/convertidor-csv-xlsm.jar" \
  "$REPO/genero/formatos/macros/MACROS OPC-VS-F-025.xlsm" \
  "$REPO/genero/datos/IMPORTAR/CSV/ENTRADA OPC-VS-F-025.csv" \
  "$REPO/genero/datos/EXPORTAR/EXCEL/XLSM/BCS-f025-20261127.xlsm"
```

---

## Resumen de rutas

| Qué | Ruta |
|---|---|
| BCS de entrada | `data_importada/BCS/BCS-f025-20261127.csv` |
| CSV normalizado | `genero/datos/IMPORTAR/CSV/ENTRADA OPC-VS-F-025.csv` |
| Libro activo | `genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx` |
| XML | `genero/datos/EXPORTAR/XML/<base>.xml` |
| CSV | `genero/datos/EXPORTAR/CSV/<base>.csv` |
| HTML | `genero/datos/EXPORTAR/HTML/<base>.html` |
| PDF | `genero/datos/EXPORTAR/PDF/<base>.pdf` |
| XLSX | `genero/datos/EXPORTAR/EXCEL/XLSX/<base>.xlsx` |
| XLSM | `genero/datos/EXPORTAR/EXCEL/XLSM/<base>.xlsm` |

## Notas

1. Las carpetas `EXPORTAR\<FORMATO>` deben existir; créalas si hace falta (`mkdir` en Windows/Linux).
2. Para F-014 cambia `F-025` por `F-014` y el nombre base por `BCS-f014-20261127`.
3. Si no hay BCS, el JAR 2 puede convertir el XLSM legacy de `data_importada/EXCEL/XLSM` al CSV normalizado (fallback).
4. Todos los JARs son Java 8 bytecode (52); funcionan con Java 8, 11 y 17.
5. Los documentos individuales de cada JAR están en `documentacion/`.

## Cómo pegar los comandos en CMD sin que falle

Cuando pegues un bloque de varios renglones en la consola de Windows:

- **`^` es el continuador de línea.** Debe ser el **último carácter** del renglón, sin espacio ni tabulador después. Si le dejas un espacio, CMD no une las líneas y sale `Error: Unable to access jarfile ...`.
- Pega el bloque **completo de una vez**. Si lo pegas línea por línea, CMD ejecutará cada línea por separado y fallará.
- El `set REPO=...` debe ejecutarse **en esa misma ventana de CMD**. Si abres otra ventana, vuelve a ponerlo.
- Si el jarfile no se encuentra, revisa que `REPO` apunte a la carpeta donde está `convertidores` (aquí `E:\repos\formatosgenero`).
- Para comprobarlo: `echo %REPO%` debe mostrar la ruta del proyecto.

En Linux el continuador es `\` y tampoco debe tener espacio después. El `REPO=...` se mantiene mientras la terminal siga abierta.

### Error común: "no se reconoce como un comando interno o externo"

Si pegas `cd /d ...`, los `if not exist` y el `java` **juntos en una sola línea**, CMD los une y marca ese error. Un ejemplo de lo que NO se debe hacer:

```bat
cd /d E:\repos\formatosgeneroif not exist "%cd%\genero\datos\IMPORTAR\CSV" mkdir ...
```

La regla es: **una línea = un Enter**. Hazlo en este orden:

**1. Entrar a la carpeta (Enter):**

```bat
cd /d E:\repos\formatosgenero
```

**2. Crear las carpetas de salida (Enter en cada una):**

```bat
if not exist "%cd%\genero\datos\IMPORTAR\CSV" mkdir "%cd%\genero\datos\IMPORTAR\CSV"
```

```bat
if not exist "%cd%\genero\datos\IMPORTAR\XLSX" mkdir "%cd%\genero\datos\IMPORTAR\XLSX"
```

**3. Pegar el bloque del JAR completo de una sola vez (Enter al final):**

```bat
java -jar "%cd%\convertidores\06-bcs-a-xlsx\convertidor-bcs-xlsx.jar" --sin-validaciones ^
  "%cd%\data_importada\BCS" F-025 ^
  "%cd%\genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "%cd%\genero\formatos\plantillas\EXCEL\PLANTILLA OPC-VS-F-025.xlsx" ^
  "%cd%\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "%cd%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx"
```

Solo el bloque del `java` se pega completo (porque usa `^`). El `cd` y los `mkdir` van por separado.

## Qué hace cada JAR (resumen rápido)

| JAR | Entrada | Salida |
|---|---|---|
| 06 | CSV BCS + plantillas | XLSX en `IMPORTAR\XLSX` y CSV normalizado |
| 01 | XLSX activo | XML 2003 |
| 02 | XLSX activo | CSV |
| 03 | XLSX activo | HTML con estilos |
| 04 | XLSX activo | PDF con diseño oficial |
| 05 | CSV normalizado + plantilla macros | XLSM con validaciones |

Orden correcto: **primero el JAR 6, luego cualquiera de los demás**. Sin el JAR 6 no existe el archivo `ENTRADA OPC-VS-F-025.xlsx` que los demás necesitan.

## Ejemplo completo de una sola vez (F-025 a PDF)

Windows (pegar todo junto en CMD):

```bat
set REPO=E:\repos\formatosgenero
java -jar "%REPO%\convertidores\06-bcs-a-xlsx\convertidor-bcs-xlsx.jar" --sin-validaciones ^
  "%REPO%\data_importada\BCS" F-025 ^
  "%REPO%\genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "%REPO%\genero\formatos\plantillas\EXCEL\PLANTILLA OPC-VS-F-025.xlsx" ^
  "%REPO%\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-025.csv" ^
  "%REPO%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx"
java -jar "%REPO%\convertidores\04-xlsm-a-pdf\convertidor-xlsm-pdf.jar" ^
  "%REPO%\genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-F-025.xlsx" ^
  "%REPO%\genero\datos\EXPORTAR\PDF\BCS-f025-20261127.pdf"
```

Linux:

```bash
REPO=/ruta/al/repo
java -jar "$REPO/convertidores/06-bcs-a-xlsx/convertidor-bcs-xlsx.jar" --sin-validaciones \
  "$REPO/data_importada/BCS" F-025 \
  "$REPO/genero/formatos/plantillas/CSV/ENTRADA OPC-VS-F-025.csv" \
  "$REPO/genero/formatos/plantillas/EXCEL/PLANTILLA OPC-VS-F-025.xlsx" \
  "$REPO/genero/datos/IMPORTAR/CSV/ENTRADA OPC-VS-F-025.csv" \
  "$REPO/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx"
java -jar "$REPO/convertidores/04-xlsm-a-pdf/convertidor-xlsm-pdf.jar" \
  "$REPO/genero/datos/IMPORTAR/XLSX/ENTRADA OPC-VS-F-025.xlsx" \
  "$REPO/genero/datos/EXPORTAR/PDF/BCS-f025-20261127.pdf"
```

Con esto el usuario obtiene el PDF final sin abrir Genero ni el simulador.
