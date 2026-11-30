"""Puente local para que simulador.html pueda ejecutar los JARs reales.

Uso:
    py servidor_simulador.py
Luego abrir http://localhost:8765/simulador.html
"""
import csv
import json
import pathlib
import shutil
import subprocess
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

ROOT = pathlib.Path(__file__).resolve().parent
JAVA = r"C:\tools\jdk-17\bin\java.exe"
if not pathlib.Path(JAVA).exists():
    JAVA = "java"

JARS = {
    "XML": "01-xlsm-a-xml2003/convertidor-xlsm-xml2003.jar",
    "CSV": "02-xlsm-a-csv/convertidor-xlsm-csv.jar",
    "HTML": "03-xlsm-a-html/convertidor-xlsm-html.jar",
    "PDF": "04-xlsm-a-pdf/convertidor-xlsm-pdf.jar",
}
JAR05 = "05-csv-a-xlsm/convertidor-csv-xlsm.jar"
EXT = {"XML": ".xml", "CSV": ".csv", "HTML": ".html", "PDF": ".pdf",
       "XLSX": ".xlsx"}

# Equivale a g_archivo_activo / g_base_exportar de main.4gl.
ESTADO = {"codigo": None, "activo": None, "base": None}


def leer_metadatos(ruta):
    """Lee filas ;;CLAVE;VALOR del preámbulo del CSV F-025."""
    resultado = {}
    if not ruta or not pathlib.Path(ruta).exists():
        return resultado
    with open(ruta, "r", encoding="utf-8-sig", newline="") as archivo:
        filas = list(csv.reader(archivo, delimiter=";"))
    cabecera = len(filas)
    for i, fila in enumerate(filas):
        if any("TIPO DE IDENTIFICACION EMPRESA" in campo.upper() for campo in fila):
            cabecera = i
            break
    for fila in filas[:cabecera]:
        for i, campo in enumerate(fila[:-1]):
            clave = campo.strip().upper()
            if clave in ("CIUDAD", "FECHA", "ENTIDAD SOLICITANTE",
                         "NOMBRE FUNCIONARIO", "CARGO", "DEPENDENCIA"):
                resultado[clave] = fila[i + 1].strip()
    return resultado


def leer_filas(ruta, codigo):
    """Lee el CSV igual que leer_csv_f014 / leer_csv_f025 del .4gl."""
    if not ruta or not pathlib.Path(ruta).exists():
        return []
    with open(ruta, "r", encoding="utf-8-sig", newline="") as archivo:
        filas = [fila for fila in csv.reader(archivo, delimiter=";") if any(fila)]
    inicio = None
    base = 0
    if codigo == "F-014":
        for i, fila in enumerate(filas):
            if fila and fila[0].strip().startswith("FECHA SOLICITUD"):
                inicio = i + 1
                break
        cantidad = 26
    else:
        for i, fila in enumerate(filas):
            for j, campo in enumerate(fila):
                if "TIPO DE IDENTIFICACION EMPRESA" in campo.upper():
                    inicio = i + 1
                    base = j
                    break
            if inicio is not None:
                break
        cantidad = 9
    if inicio is None:
        return []
    resultado = []
    for fila in filas[inicio:]:
        if not any(fila):
            continue
        resultado.append([fila[base + k].strip() if base + k < len(fila) else ""
                          for k in range(cantidad)])
    return resultado


def copiar_seguro(origen, destino):
    with open(origen, "rb") as entrada, open(destino, "wb") as salida:
        salida.write(entrada.read())


def ejecutar(jar_rel, argumentos):
    jar = ROOT / "convertidores" / jar_rel
    proceso = subprocess.run(
        [JAVA, "-jar", str(jar)] + argumentos,
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    salida = (proceso.stdout + "\n" + proceso.stderr).strip()
    return proceso.returncode, salida


def importar(datos):
    codigo = datos.get("codigo", "F-014")
    todos = bool(datos.get("todos", False))
    if codigo not in ("F-014", "F-025"):
        return {"ok": False, "error": "Formato no soportado"}

    ESTADO.update({"codigo": codigo, "activo": None, "base": None})

    bcs = ROOT / "data_importada" / "BCS"
    plantillas = ROOT / "genero" / "formatos" / "plantillas"
    csv_norm = ROOT / "genero" / "datos" / "IMPORTAR" / "CSV" / ("ENTRADA OPC-VS-" + codigo + ".csv")
    xlsx = ROOT / "genero" / "datos" / "IMPORTAR" / "XLSX" / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
    for ruta in (bcs, csv_norm.parent, xlsx.parent):
        ruta.mkdir(parents=True, exist_ok=True)

    pref = codigo.lower().replace("-", "")
    archivos = sorted(bcs.glob("BCS-" + pref + "-*.csv"))

    # Misma regla que main.4gl: sin BCS se cae al XLSM/XLSX legacy.
    if not archivos:
        xlsm_dir = ROOT / "data_importada" / "EXCEL" / "XLSM"
        xlsx_dir = ROOT / "data_importada" / "EXCEL" / "XLS_XLSX"
        entrada = xlsm_dir / ("ENTRADA OPC-VS-" + codigo + ".xlsm")
        if not entrada.exists():
            entrada = xlsx_dir / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
        if not entrada.exists():
            return {
                "ok": False,
                "error": "No hay XLSM/XLSX de entrada en " + str(xlsm_dir),
                "origen": "FALLBACK",
                "csv": None, "xlsx": None, "base": None, "archivos": 0,
                "filas": [],
            }
        codigo_salida, salida = ejecutar("02-xlsm-a-csv/convertidor-xlsm-csv.jar",
                                         [str(entrada), str(csv_norm)])
        return {
            "ok": codigo_salida == 0 and csv_norm.exists(),
            "salida": salida,
            "origen": "FALLBACK",
            "csv": str(csv_norm),
            "xlsx": None,
            "base": None,
            "archivos": 0,
            "filas": leer_filas(csv_norm, codigo),
            "metadatos": leer_metadatos(csv_norm),
        }

    argumentos = ["--sin-validaciones"]
    if todos:
        argumentos.append("--todos")
    argumentos += [
        str(bcs), codigo,
        str(plantillas / "CSV" / ("ENTRADA OPC-VS-" + codigo + ".csv")),
        str(plantillas / "EXCEL" / ("PLANTILLA OPC-VS-" + codigo + ".xlsx")),
        str(csv_norm), str(xlsx),
    ]
    codigo_salida, salida = ejecutar("06-bcs-a-xlsx/convertidor-bcs-xlsx.jar", argumentos)

    if todos and len(archivos) >= 2:
        base = "BCS-" + pref + "-" + fecha(archivos[0]) + "-" + fecha(archivos[-1])
    else:
        base = archivos[-1].stem

    if codigo_salida == 0 and xlsx.exists():
        ESTADO["activo"] = str(xlsx)
        ESTADO["base"] = base

    return {
        "ok": codigo_salida == 0 and xlsx.exists(),
        "salida": salida,
        "origen": "BCS",
        "csv": str(csv_norm),
        "xlsx": str(xlsx),
        "base": base,
        "archivos": len(archivos),
        "filas": leer_filas(csv_norm, codigo),
        "metadatos": leer_metadatos(csv_norm),
    }


def fecha(ruta):
    nombre = ruta.stem
    return nombre[nombre.rfind("-") + 1:]


def exportar(datos):
    codigo = datos.get("codigo", "F-014")
    formato = datos.get("formato", "PDF")
    if formato not in JARS and formato not in ("XLSX", "EXCEL"):
        return {"ok": False, "error": "Formato no soportado"}

    activo = ESTADO.get("activo") if ESTADO.get("codigo") == codigo else None
    if activo and pathlib.Path(activo).exists():
        entrada = pathlib.Path(activo)
        base = datos.get("base") or ESTADO.get("base") or entrada.stem
    else:
        xlsm_dir = ROOT / "data_importada" / "EXCEL" / "XLSM"
        xlsx_dir = ROOT / "data_importada" / "EXCEL" / "XLS_XLSX"
        entrada = xlsm_dir / ("ENTRADA OPC-VS-" + codigo + ".xlsm")
        if not entrada.exists():
            entrada = xlsx_dir / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
        if not entrada.exists():
            return {"ok": False, "error": "No hay XLSM/XLSX de entrada en " + str(xlsm_dir)}
        base = entrada.stem

    if formato == "EXCEL":
        raiz_excel = ROOT / "genero" / "datos" / "EXPORTAR" / "EXCEL"
        dir_xlsx = raiz_excel / "XLSX"
        dir_xlsm = raiz_excel / "XLSM"
        dir_xlsx.mkdir(parents=True, exist_ok=True)
        dir_xlsm.mkdir(parents=True, exist_ok=True)

        destino_xlsx = dir_xlsx / (base + ".xlsx")
        copiar_seguro(entrada, destino_xlsx)
        archivos = [str(destino_xlsx)]

        csv_norm = ROOT / "genero" / "datos" / "IMPORTAR" / "CSV" / ("ENTRADA OPC-VS-" + codigo + ".csv")
        macro = ROOT / "genero" / "formatos" / "macros" / ("MACROS OPC-VS-" + codigo + ".xlsm")
        aviso = ""
        rechazados = 0
        archivo_rechazados = None
        if csv_norm.exists() and macro.exists():
            destino_xlsm = dir_xlsm / (base + ".xlsm")
            codigo_xlsm, salida_xlsm = ejecutar(
                JAR05, [str(macro), str(csv_norm), str(destino_xlsm)])
            if codigo_xlsm == 0 and destino_xlsm.exists():
                archivos.append(str(destino_xlsm))
                reporte = dir_xlsm / (base + "-rechazados.csv")
                if reporte.exists():
                    with open(reporte, "r", encoding="utf-8-sig", newline="") as manejador:
                        filas_rechazo = list(csv.reader(manejador, delimiter=";"))
                    rechazados = max(0, len(filas_rechazo) - 1)
                    archivo_rechazados = str(reporte)
            else:
                aviso = " No se genero el XLSM: " + salida_xlsm[:200]
        else:
            aviso = " No hay CSV normalizado o plantilla de macros; solo XLSX."
        return {
            "ok": destino_xlsx.exists(),
            "salida": "Copiado: " + str(destino_xlsx) + aviso,
            "archivos": archivos,
            "archivo": str(destino_xlsx),
            "formato": formato,
            "rechazados": rechazados,
            "archivo_rechazados": archivo_rechazados,
        }

    destino_dir = ROOT / "genero" / "datos" / "EXPORTAR" / formato
    destino_dir.mkdir(parents=True, exist_ok=True)
    destino = destino_dir / (base + EXT[formato])

    if formato == "XLSX":
        copiar_seguro(entrada, destino)
        codigo_salida, salida = 0, "Copiado: " + str(destino)
    else:
        codigo_salida, salida = ejecutar(JARS[formato], [str(entrada), str(destino)])
    return {
        "ok": codigo_salida == 0 and destino.exists(),
        "salida": salida,
        "archivos": [str(destino)],
        "archivo": str(destino),
        "formato": formato,
    }


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def do_POST(self):
        longitud = int(self.headers.get("Content-Length", 0))
        try:
            datos = json.loads(self.rfile.read(longitud) or b"{}")
        except ValueError:
            datos = {}
        try:
            if self.path == "/api/importar":
                resultado = importar(datos)
            elif self.path == "/api/exportar":
                resultado = exportar(datos)
            else:
                resultado = {"ok": False, "error": "Ruta desconocida"}
        except Exception as exc:
            resultado = {"ok": False, "error": "Error interno: " + str(exc)}
        cuerpo = json.dumps(resultado, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(cuerpo)))
        self.end_headers()
        self.wfile.write(cuerpo)


if __name__ == "__main__":
    print("Servidor del simulador: http://localhost:8765/simulador.html")
    ThreadingHTTPServer(("127.0.0.1", 8765), Handler).serve_forever()
