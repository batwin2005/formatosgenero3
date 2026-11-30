#!/usr/bin/env python3
"""Ejecuta las conversiones de formatos OPC-VS por consola.

Funciona igual en Windows y Linux. Usa los MISMOS JARs que el simulador,
por lo que el resultado es idéntico al de la app real.

Uso:
    python convertir.py importar F-025 simple
    python convertir.py importar F-025 masiva
    python convertir.py exportar F-025 PDF BCS-f025-20261127
    python convertir.py exportar F-025 EXCEL BCS-f025-20261127
    python convertir.py todo F-025 PDF
    python convertir.py limpiar
"""

import os
import pathlib
import shutil
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parent
CONV = ROOT / "convertidores"
JARS = {
    "XML": CONV / "01-xlsm-a-xml2003" / "convertidor-xlsm-xml2003.jar",
    "CSV": CONV / "02-xlsm-a-csv" / "convertidor-xlsm-csv.jar",
    "HTML": CONV / "03-xlsm-a-html" / "convertidor-xlsm-html.jar",
    "PDF": CONV / "04-xlsm-a-pdf" / "convertidor-xlsm-pdf.jar",
    "EXCEL": CONV / "05-csv-a-xlsm" / "convertidor-csv-xlsm.jar",
    "BCS": CONV / "06-bcs-a-xlsx" / "convertidor-bcs-xlsx.jar",
}
EXT = {"XML": ".xml", "CSV": ".csv", "HTML": ".html", "PDF": ".pdf",
       "XLSX": ".xlsx"}
DATOS = ROOT / "genero" / "datos"
PLANTILLAS = ROOT / "genero" / "formatos" / "plantillas"


def java():
    """Devuelve el ejecutable de Java disponible."""
    candidatos = []
    if os.environ.get("JAVA_HOME"):
        bin_dir = pathlib.Path(os.environ["JAVA_HOME"]) / "bin"
        candidatos += [bin_dir / "java.exe", bin_dir / "java"]
    if os.name == "nt":
        candidatos.append(pathlib.Path(r"C:\tools\jdk-17\bin\java.exe"))
    candidatos.append(pathlib.Path("java"))
    for c in candidatos:
        if pathlib.Path(c).exists() or shutil.which(str(c)):
            return str(c)
    raise SystemExit("No se encontró Java. Instale Java 8+ o defina JAVA_HOME.")


def ejecutar(jar, argumentos):
    cmd = [java(), "-jar", str(jar)] + [str(a) for a in argumentos]
    print("> " + " ".join('"%s"' % c if " " in c else c for c in cmd))
    proc = subprocess.run(cmd, capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    salida = (proc.stdout or "") + (proc.stderr or "")
    try:
        print(salida.strip())
    except UnicodeError:
        print(salida.encode("ascii", "replace").decode("ascii").strip())
    if proc.returncode != 0:
        raise SystemExit("Error %d al ejecutar %s" % (proc.returncode, jar.name))
    return salida


def fecha(ruta):
    nombre = ruta.stem
    return nombre[nombre.rfind("-") + 1:]


def prefijo(codigo):
    return codigo.lower().replace("-", "")


def importar(codigo, modo="simple"):
    """Importa BCS (o usa fallback XLSM/XLSX) y deja el libro activo."""
    if codigo not in ("F-014", "F-025"):
        raise SystemExit("Código no soportado: " + codigo)

    bcs_dir = ROOT / "data_importada" / "BCS"
    csv_norm = DATOS / "IMPORTAR" / "CSV" / ("ENTRADA OPC-VS-" + codigo + ".csv")
    xlsx = DATOS / "IMPORTAR" / "XLSX" / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
    for d in (csv_norm.parent, xlsx.parent):
        d.mkdir(parents=True, exist_ok=True)

    archivos = sorted(bcs_dir.glob("BCS-" + prefijo(codigo) + "-*.csv"))
    if not archivos:
        xlsm_dir = ROOT / "data_importada" / "EXCEL" / "XLSM"
        xlsx_dir = ROOT / "data_importada" / "EXCEL" / "XLS_XLSX"
        entrada = xlsm_dir / ("ENTRADA OPC-VS-" + codigo + ".xlsm")
        if not entrada.exists():
            entrada = xlsx_dir / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
        if not entrada.exists():
            raise SystemExit("No hay BCS ni XLSM/XLSX de entrada para " + codigo)
        print("Sin BCS: usando fallback " + str(entrada))
        ejecutar(JARS["CSV"], [entrada, csv_norm])
        return None, csv_norm

    todos = modo == "masiva"
    argumentos = ["--sin-validaciones"]
    if todos:
        argumentos.append("--todos")
    argumentos += [
        bcs_dir, codigo,
        PLANTILLAS / "CSV" / ("ENTRADA OPC-VS-" + codigo + ".csv"),
        PLANTILLAS / "EXCEL" / ("PLANTILLA OPC-VS-" + codigo + ".xlsx"),
        csv_norm, xlsx,
    ]
    ejecutar(JARS["BCS"], argumentos)

    if todos and len(archivos) >= 2:
        base = "BCS-" + prefijo(codigo) + "-" + fecha(archivos[0]) + "-" + fecha(archivos[-1])
    else:
        base = archivos[-1].stem
    print("Base de exportación: " + base)
    return base, xlsx


def exportar(codigo, formato, base=None, activo=None):
    """Exporta el libro activo al formato indicado."""
    if formato not in EXT and formato != "EXCEL":
        raise SystemExit("Formato no soportado: " + formato)

    if activo is None or not pathlib.Path(activo).exists():
        activo = DATOS / "IMPORTAR" / "XLSX" / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
    if not pathlib.Path(activo).exists():
        xlsm_dir = ROOT / "data_importada" / "EXCEL" / "XLSM"
        xlsx_dir = ROOT / "data_importada" / "EXCEL" / "XLS_XLSX"
        activo = xlsm_dir / ("ENTRADA OPC-VS-" + codigo + ".xlsm")
        if not activo.exists():
            activo = xlsx_dir / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
        if not activo.exists():
            raise SystemExit("No hay libro activo. Importe primero.")
    activo = pathlib.Path(activo)
    base = base or activo.stem

    if formato == "EXCEL":
        raiz = DATOS / "EXPORTAR" / "EXCEL"
        d_xlsx = raiz / "XLSX"
        d_xlsm = raiz / "XLSM"
        d_xlsx.mkdir(parents=True, exist_ok=True)
        d_xlsm.mkdir(parents=True, exist_ok=True)
        dest_xlsx = d_xlsx / (base + ".xlsx")
        shutil.copyfile(str(activo), str(dest_xlsx))
        print("Copiado: " + str(dest_xlsx))
        csv_norm = DATOS / "IMPORTAR" / "CSV" / ("ENTRADA OPC-VS-" + codigo + ".csv")
        macro = ROOT / "genero" / "formatos" / "macros" / ("MACROS OPC-VS-" + codigo + ".xlsm")
        if csv_norm.exists() and macro.exists():
            ejecutar(JARS["EXCEL"], [macro, csv_norm, d_xlsm / (base + ".xlsm")])
        else:
            print("Aviso: sin CSV o sin plantilla de macros; solo XLSX.")
        return [str(dest_xlsx)]

    dest_dir = DATOS / "EXPORTAR" / formato
    dest_dir.mkdir(parents=True, exist_ok=True)
    destino = dest_dir / (base + EXT[formato])
    if formato == "XLSX":
        shutil.copyfile(str(activo), str(destino))
        print("Copiado: " + str(destino))
    else:
        ejecutar(JARS[formato], [activo, destino])
    return [str(destino)]


def limpiar():
    extensiones = {".csv", ".xlsx", ".xlsm", ".xml", ".html", ".pdf", ".png"}
    borrados = 0
    for ruta in (DATOS / "IMPORTAR").rglob("*"):
        if ruta.is_file() and ruta.suffix.lower() in extensiones:
            ruta.unlink()
            borrados += 1
    for ruta in (DATOS / "EXPORTAR").rglob("*"):
        if ruta.is_file() and ruta.suffix.lower() in extensiones:
            ruta.unlink()
            borrados += 1
    print("Archivos generados eliminados: %d" % borrados)
    print("Conservados: LEEME.md, data_importada/BCS y archivos/")


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return
    comando = sys.argv[1].lower()

    if comando == "limpiar":
        limpiar()
        return
    if comando == "importar":
        if len(sys.argv) < 3:
            raise SystemExit("Uso: importar F-014|F-025 [simple|masiva]")
        codigo = sys.argv[2].upper()
        modo = sys.argv[3].lower() if len(sys.argv) > 3 else "simple"
        importar(codigo, modo)
        return
    if comando == "exportar":
        if len(sys.argv) < 4:
            raise SystemExit("Uso: exportar F-014|F-025 FORMATO [base]")
        codigo = sys.argv[2].upper()
        formato = sys.argv[3].upper()
        base = sys.argv[4] if len(sys.argv) > 4 else None
        exportar(codigo, formato, base)
        return
    if comando == "todo":
        if len(sys.argv) < 4:
            raise SystemExit("Uso: todo F-014|F-025 FORMATO [simple|masiva]")
        codigo = sys.argv[2].upper()
        formato = sys.argv[3].upper()
        modo = sys.argv[4].lower() if len(sys.argv) > 4 else "simple"
        base, activo = importar(codigo, modo)
        exportar(codigo, formato, base, activo)
        return
    print(__doc__)


if __name__ == "__main__":
    main()
