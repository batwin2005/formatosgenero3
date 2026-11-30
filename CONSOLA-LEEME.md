# Conversiones por consola (Windows y Linux)

Para hacerlo **manualmente, sin scripts y sin Genero**, ver [MANUAL-CONSOLA.md](MANUAL-CONSOLA.md).
Para comandos directos de **cada JAR**, ver [documentacion/LEEME.md](documentacion/LEEME.md).

Estos scripts ejecutan **los mismos JARs que el simulador**, así que el resultado es idéntico al de la app real. No necesitas Genero ni el navegador.

## Requisitos

- **Java 8 o superior** (se probó con Java 11 y 17). El bytecode de los JARs es Java 8 (`major version 52`).
- Python 3 (para `convertir.py`). En Windows usa `python`; en Linux `python3`.
- Opcional: variable `JAVA_HOME` apuntando al JDK/JRE. Si no está, se busca `C:\tools\jdk-17\bin\java.exe` en Windows o `java` en PATH.

## Archivos creados

| Archivo | Uso |
|---|---|
| `convertir.py` | Lógica compartida (Windows y Linux) |
| `convertir.bat` | Envoltorio para Windows |
| `convertir.sh` | Envoltorio para Linux/macOS |

## Comandos

### Windows

```bat
convertir.bat importar F-025 simple
convertir.bat importar F-025 masiva
convertir.bat exportar F-025 PDF BCS-f025-20261127
convertir.bat exportar F-025 EXCEL BCS-f025-20261127
convertir.bat todo F-025 PDF
convertir.bat limpiar
```

### Linux / macOS

```bash
chmod +x convertir.sh
./convertir.sh importar F-025 simple
./convertir.sh importar F-025 masiva
./convertir.sh exportar F-025 PDF BCS-f025-20261127
./convertir.sh exportar F-025 EXCEL BCS-f025-20261127
./convertir.sh todo F-025 PDF
./convertir.sh limpiar
```

También puedes llamar directamente a Python desde cualquier sistema:

```bash
python convertir.py importar F-014 simple
```

## Qué hace cada comando

- `importar F-014|F-025 simple` → toma el BCS más reciente del formato y genera `genero\datos\IMPORTAR\XLSX\ENTRADA OPC-VS-<codigo>.xlsx` y su CSV normalizado.
- `importar F-014|F-025 masiva` → concatena todos los BCS del formato ordenados por fecha; la base de salida será `BCS-<formato>-<fechaMin>-<fechaMax>`.
- `exportar <codigo> <formato> [base]` → formatos válidos: `XML`, `CSV`, `HTML`, `PDF`, `XLSX`, `EXCEL`.
  - `EXCEL` genera **XLSX** (copia del libro activo) y **XLSM** (con la plantilla de macros y validaciones activas).
  - Si no pasas `base`, se usa la del último BCS importado.
- `todo <codigo> <formato> [simple|masiva]` → importa y exporta en un solo paso.
- `limpiar` → borra los generados en `IMPORTAR`/`EXPORTAR`; conserva `LEEME.md`, `data_importada/BCS` y `archivos/`.

## Regla de fallback

Si no hay archivos BCS para el formato, se usa automáticamente el XLSM/XLSX legacy de `data_importada\EXCEL`. Si tampoco existe, el script termina con el error `No hay BCS ni XLSM/XLSX de entrada para <codigo>`.

## Salidas

Las exportaciones quedan en:

```
genero\datos\EXPORTAR\<FORMATO>\<base>.<extension>
genero\datos\EXPORTAR\EXCEL\XLSX\<base>.xlsx
genero\datos\EXPORTAR\EXCEL\XLSM\<base>.xlsm
```

## Nota sobre la app real

El `.per` y el `.4gl` ya tienen el mismo flujo, pero sus compilados (`.42f`, `.42m`) están desactualizados. Al instalar Genero, recompila desde `genero/`:

```bat
fglform plantilla_f014.per
fglform plantilla_f025.per
fglform seleccion_formato.per
fglform seleccion_plantilla.per
fglform menu_banco.per
fglcomp main.4gl
```
