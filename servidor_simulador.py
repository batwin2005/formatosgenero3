"""Puente local para que simulador.html pueda ejecutar los JARs reales.

Uso:
    py servidor_simulador.py
Luego abrir http://localhost:8765/simulador.html
"""
import json
import pathlib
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
EXT = {"XML": ".xml", "CSV": ".csv", "HTML": ".html", "PDF": ".pdf"}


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

    bcs = ROOT / "data_importada" / "BCS"
    plantillas = ROOT / "genero" / "formatos" / "plantillas"
    csv_norm = ROOT / "genero" / "datos" / "IMPORTAR" / "CSV" / ("ENTRADA OPC-VS-" + codigo + ".csv")
    xlsx = ROOT / "genero" / "datos" / "IMPORTAR" / "XLSX" / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
    for ruta in (bcs, csv_norm.parent, xlsx.parent):
        ruta.mkdir(parents=True, exist_ok=True)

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

    archivos = sorted(bcs.glob("BCS-" + codigo.lower().replace("-", "") + "-*.csv"))
    pref = codigo.lower().replace("-", "")
    if todos and len(archivos) >= 2:
        base = "BCS-" + pref + "-" + fecha(archivos[0]) + "-" + fecha(archivos[-1])
    elif archivos:
        base = archivos[-1].stem
    else:
        base = None

    return {
        "ok": codigo_salida == 0 and xlsx.exists(),
        "salida": salida,
        "csv": str(csv_norm),
        "xlsx": str(xlsx),
        "base": base,
        "archivos": len(archivos),
    }


def fecha(ruta):
    nombre = ruta.stem
    return nombre[nombre.rfind("-") + 1:]


def exportar(datos):
    codigo = datos.get("codigo", "F-014")
    formato = datos.get("formato", "PDF")
    base = datos.get("base") or ("ENTRADA OPC-VS-" + codigo)
    if formato not in JARS:
        return {"ok": False, "error": "Formato no soportado"}

    entrada = ROOT / "genero" / "datos" / "IMPORTAR" / "XLSX" / ("ENTRADA OPC-VS-" + codigo + ".xlsx")
    if not entrada.exists():
        return {"ok": False, "error": "No existe el XLSX generado: " + str(entrada)}
    destino_dir = ROOT / "genero" / "datos" / "EXPORTAR" / formato
    destino_dir.mkdir(parents=True, exist_ok=True)
    destino = destino_dir / (base + EXT[formato])

    codigo_salida, salida = ejecutar(JARS[formato], [str(entrada), str(destino)])
    return {
        "ok": codigo_salida == 0 and destino.exists(),
        "salida": salida,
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
        if self.path == "/api/importar":
            resultado = importar(datos)
        elif self.path == "/api/exportar":
            resultado = exportar(datos)
        else:
            resultado = {"ok": False, "error": "Ruta desconocida"}
        cuerpo = json.dumps(resultado, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(cuerpo)))
        self.end_headers()
        self.wfile.write(cuerpo)


if __name__ == "__main__":
    print("Servidor del simulador: http://localhost:8765/simulador.html")
    ThreadingHTTPServer(("127.0.0.1", 8765), Handler).serve_forever()
