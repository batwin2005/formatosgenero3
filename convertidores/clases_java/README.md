# Convertidor XLSM a XML Spreadsheet 2003

Aplicaciones de consola en Java que convierten archivos `.xlsm` o `.xlsx` a
XML Spreadsheet 2003, CSV, HTML o PDF. No requieren bibliotecas externas y
funcionan con Java 14 o superior. Las fechas se muestran como `dd-MM-yyyy`
en CSV, HTML y PDF; XML conserva el formato de fecha y hora estándar.

## Uso

```powershell
java -jar ".\convertidores\01-xlsm-a-xml2003\convertidor-xlsm-xml2003.jar" `
    ".\convertidores\01-xlsm-a-xml2003\entrada\libro.xlsm" `
    ".\convertidores\01-xlsm-a-xml2003\salida\libro.xml"
```

Si no se indica la ruta de salida, el archivo se crea junto al original y
agrega el formato al nombre, por ejemplo `libro-xml.xml`, `libro-csv.csv`,
`libro-html.html` o `libro-pdf.pdf`. Para mantener ordenados los resultados,
indica la ruta dentro de la carpeta `salida` como en el comando anterior.

```powershell
java -jar convertidor-xlsm-xml2003.jar "C:\ruta\libro.xlsm" "C:\salida\libro.xml"
```

El convertidor exporta las hojas visibles y conserva sus valores almacenados, los estilos
básicos, las dimensiones de filas y columnas, y las celdas combinadas. Las
fórmulas se exportan como sus últimos resultados guardados. El formato de
salida no admite macros VBA; tampoco se exportan imágenes ni objetos gráficos.
Las celdas vacías y las filas que solo tienen formato se omiten para evitar
exportar miles de filas de plantilla sin datos. Las hojas ocultas y muy ocultas
no se exportan.

## Compilar el JAR

Con un JDK instalado, ejecutar desde PowerShell:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\build.ps1
```

Cada JAR se crea en su propia carpeta dentro de `convertidores\`. Consulta
`convertidores\LEEME-PRIMERO.md` para usarlo. Los archivos de compilación
permanecen en `build\`.

## Convertir a CSV

El convertidor CSV exporta la única hoja visible (excluyendo las hojas de ayuda
`AYUDA`), usa `;` como separador y genera un archivo UTF-8 compatible con Excel.
Si no se indica una salida, se crea junto al original como `libro-csv.csv`.

```powershell
java -jar ".\convertidores\02-xlsm-a-csv\convertidor-xlsm-csv.jar" `
    ".\convertidores\02-xlsm-a-csv\entrada\libro.xlsm" `
    ".\convertidores\02-xlsm-a-csv\salida\libro.csv"
```

Las filas y celdas vacías se conservan solo donde haga falta mantener la
posición de las columnas; las filas vacías y hojas ocultas no se exportan.
El CSV no admite macros ni formato de Excel.

## Convertir a HTML

El HTML exporta todas las hojas visibles en tablas con colores, fuentes,
bordes, celdas combinadas y anchos de columna ajustados al contenido, evitando
cortar palabras a mitad. Las celdas con correo se muestran como texto normal
de 8 pt, sin subrayado. Si no se indica una salida, se crea junto al original
como `libro-html.html`.

```powershell
java -jar ".\convertidores\03-xlsm-a-html\convertidor-xlsm-html.jar" `
    ".\convertidores\03-xlsm-a-html\entrada\libro.xlsm" `
    ".\convertidores\03-xlsm-a-html\salida\libro.html"
```

## Importar CSV a XLSM

El importador utiliza una plantilla XLSM y un CSV con encabezados. Relaciona
las columnas por el nombre del encabezado, aunque estén en distinto orden.
Reemplaza los datos existentes en la tabla, conserva la plantilla original
y sus estilos, y escribe el resultado en otro archivo. Reconoce CSV delimitado
por `;`, `,` o tabuladores. Antes de importar, comprueba los datos contra las
validaciones de la plantilla: las filas que tienen errores se excluyen del
XLSM y se detallan en un archivo `-rechazados.csv`, con fila de origen,
encabezado, valor y causa. El reporte se genera junto al XLSM de salida;
si no hay rechazos, contiene solo los encabezados.

Los encabezados `DIRECCION`, `DIRECCION1` y `DIRECCION2` (también con `*`
final) aplican las mismas reglas de direcciones que los libros OPC: vía
permitida al inicio, mayúsculas, sin tildes ni caracteres fuera de letras,
números, espacios, `#` y guion, y numeración completa a ambos lados de `#`.
La numeración secundaria acepta tanto `8-50` como `8 - 50`. Los errores se
explican en la columna de causa del reporte de rechazados. Los JAR que exportan
a CSV, HTML, PDF o XML solo representan los datos existentes; no los alteran
ni los rechazan durante la conversion.

```powershell
java -jar ".\convertidores\05-csv-a-xlsm\convertidor-csv-xlsm.jar" `
    ".\convertidores\05-csv-a-xlsm\entrada\plantilla.xlsm" `
    ".\convertidores\05-csv-a-xlsm\entrada\datos.csv" `
    ".\convertidores\05-csv-a-xlsm\salida\resultado.xlsm"
```

Si no se indica una salida, se genera `plantilla-importado.xlsm` junto a la
plantilla, junto con `plantilla-importado-rechazados.csv`.

## Archivos de trabajo y pruebas

- Para ejecutar las cinco conversiones con los archivos de prueba, ejecuta
  `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\genero\probar-conversiones.ps1`
  desde la carpeta principal del proyecto. Los resultados se guardan en
  `genero\salida`.
- `src\main\java`: fuentes Java de los cinco conversores y del validador de
  direcciones compartido.
- `src\test\java`: pruebas de las reglas de direcciones.
- `test-data\prueba-importacion`: CSV y plantilla conservados para pruebas
  manuales del importador.
- `test-data\archivo-ejemplo.xlsm`: libro de muestra para ensayar los
  convertidores de salida.
- `ejemplos\archivo-filtrado.xml`: salida XML de ejemplo conservada.
- Cada JAR está en su propia carpeta dentro de `convertidores\`.
- `build\` es solo salida de compilación temporal; `build.ps1` la recrea.

## Convertir a PDF

El PDF exporta la tabla de la única hoja visible (excluyendo las hojas de ayuda
`AYUDA`) en orientación horizontal, sin agregar el nombre de la hoja como
título. Aplica los estilos y celdas
combinadas de la plantilla, ajusta las columnas al ancho de página y reduce
automáticamente el texto cuando una palabra larga no cabe.
Agrega páginas verticales cuando se necesitan y repite los encabezados de
columnas. Si no se indica una salida, se crea junto al original como
`libro-pdf.pdf`. No requiere software de oficina ni bibliotecas externas.

```powershell
java -jar ".\convertidores\04-xlsm-a-pdf\convertidor-xlsm-pdf.jar" `
    ".\convertidores\04-xlsm-a-pdf\entrada\libro.xlsm" `
    ".\convertidores\04-xlsm-a-pdf\salida\libro.pdf"
```
