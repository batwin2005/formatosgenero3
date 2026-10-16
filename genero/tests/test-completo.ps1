$ErrorActionPreference = "Stop"

$ROOT   = "E:\repos\formatosgenero"
$GEN    = Join-Path $ROOT "genero"
$JARS   = @{
    XML  = (Join-Path $ROOT "convertidores\01-xlsm-a-xml2003\convertidor-xlsm-xml2003.jar")
    CSV  = (Join-Path $ROOT "convertidores\02-xlsm-a-csv\convertidor-xlsm-csv.jar")
    HTML = (Join-Path $ROOT "convertidores\03-xlsm-a-html\convertidor-xlsm-html.jar")
    PDF  = (Join-Path $ROOT "convertidores\04-xlsm-a-pdf\convertidor-xlsm-pdf.jar")
}
$EXT    = @{ XML = ".xml"; CSV = ".csv"; HTML = ".html"; PDF = ".pdf" }
$HOJAS  = @{ "F-014" = "VINCULACION MASIVA COMERCIOS"; "F-025" = "DESVINCULACION DEL DIRECTORIO" }
$JAVA   = "C:\tools\jdk-17\bin\java.exe"
if (-not (Test-Path $JAVA)) { $JAVA = "java" }

$SANDBOX  = Join-Path $env:TEMP "opencode\sim-datos"
$IMP_EXCEL = Join-Path $SANDBOX "IMPORTAR\EXCEL"
$IMP_CSV   = Join-Path $SANDBOX "IMPORTAR\CSV"
$EXP       = Join-Path $SANDBOX "EXPORTAR"
$LOGFILE   = Join-Path $SANDBOX "log.txt"

$script:Results = @()
$script:Codigo = ""
$script:F014 = @()
$script:F025 = @()
$script:Filas = 0
$script:Pagina = 1
$script:Paginas = 1

function Test($nombre, $cond, $detalle) {
    $r = [pscustomobject]@{ Prueba = $nombre; Resultado = $(if ($cond) { "PASS" } else { "FAIL" }); Detalle = [string]$detalle }
    $script:Results += $r
    $color = if ($cond) { "Green" } else { "Red" }
    Write-Host ("  [{0}] {1}  -- {2}" -f $(if ($cond) { "PASS" } else { "FAIL" }), $nombre, $detalle) -ForegroundColor $color
}

# ---------------------------------------------------------------- LOG
function Log-Info($m) { $line = "{0}  INFO   {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $m; Add-Content -LiteralPath $LOGFILE -Value $line -Encoding UTF8 }
function Log-Err($m)  { $line = "{0}  ERROR  {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $m; Add-Content -LiteralPath $LOGFILE -Value $line -Encoding UTF8 }
function Log-Clear()  { Remove-Item -LiteralPath $LOGFILE -ErrorAction SilentlyContinue }

# ---------------------------------------------------------------- simulacion de main.4gl
function RutaJar($fmt) { if ($JARS.ContainsKey($fmt)) { $JARS[$fmt] } else { $null } }

function PrimerArchivo($dir, $pat) {
    $f = Get-ChildItem -Path (Join-Path $dir $pat) -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($f) { $f.FullName } else { $null }
}

function EjecutarJava($jar, $entrada, $salida) {
    $script:CmdOutput = ""
    $prev = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    $out = & $JAVA -jar $jar $entrada $salida 2>&1
    $code = $LASTEXITCODE
    $ErrorActionPreference = $prev
    $script:CmdOutput = (($out | ForEach-Object { $_.ToString() }) -join "`n")
    if ($code -ne 0) {
        Log-Err ("El comando termino con error: java -jar " + (Split-Path $jar -Leaf) + " " + (Split-Path $entrada -Leaf) + " " + (Split-Path $salida -Leaf))
        Log-Err ("Salida del comando: " + $script:CmdOutput.Trim())
        return $false
    }
    return $true
}

function TransformarXlsm($fmt, $dirSalida) {
    $jar = RutaJar $fmt
    if (-not $jar) { Log-Err ("Formato no soportado: " + $fmt); return $null }
    if (-not (Test-Path -LiteralPath $jar)) { Log-Err ("No se encontro el convertidor: " + $jar); return $null }

    $in = PrimerArchivo $IMP_EXCEL ("*" + $script:Codigo + "*.xlsm")
    if (-not $in) { Log-Err ("No hay XLSM de entrada en " + $IMP_EXCEL); return $null }

    try { New-Item -ItemType Directory -Force -Path $dirSalida | Out-Null } catch { }
    $out = Join-Path $dirSalida (([System.IO.Path]::GetFileNameWithoutExtension($in)) + $EXT[$fmt])
    Log-Info ("Convertir " + $in + " -> " + $out)

    if (-not (EjecutarJava $jar $in $out)) { Log-Err ("Fallo la conversion a " + $out); return $null }
    if (-not (Test-Path -LiteralPath $out)) { Log-Err ("No se creo el archivo de salida: " + $out); return $null }
    Log-Info ("Creado: " + $out)
    return $out
}

function LeerCsvF014($csv) {
    $script:F014 = @(); $datos = $false; $base = 1
    foreach ($lin in Get-Content -LiteralPath $csv) {
        if (-not $datos) {
            if ($lin -match "NOMBRE COMERCIO") {
                $datos = $true
                $c = @($lin.Split(";"))
                for ($i = 0; $i -lt $c.Length; $i++) { if ($c[$i] -match "NOMBRE COMERCIO") { $base = $i } }
            }
            continue
        }
        $c = @($lin.Split(";"))
        while ($c.Length -lt ($base + 26)) { $c += "" }
        $vacio = $true
        foreach ($x in $c) { if ($x -ne "") { $vacio = $false; break } }
        if ($vacio) { continue }
        $b = $base
        $script:F014 += [pscustomobject]@{
            f01 = $c[$b];     f02 = $c[$b + 1]; f03 = $c[$b + 2]; f04 = $c[$b + 3]; f05 = $c[$b + 4]; f06 = $c[$b + 5]
            f07 = $c[$b + 6]; f08 = $c[$b + 7]; f09 = $c[$b + 8]; f10 = $c[$b + 9]; f11 = $c[$b + 10]; f12 = $c[$b + 11]
            f26 = $c[$b + 12]; f13 = $c[$b + 13]; f14 = $c[$b + 14]; f15 = $c[$b + 15]; f16 = $c[$b + 16]; f17 = $c[$b + 17]
            f18 = $c[$b + 18]; f19 = $c[$b + 19]; f25 = $c[$b + 20]; f20 = $c[$b + 21]; f21 = $c[$b + 22]; f22 = $c[$b + 23]
            f23 = $c[$b - 1]; f24 = $c[$b + 24]
        }
    }
}

function LeerCsvF025($csv) {
    $script:F025 = @(); $datos = $false; $base = 1
    foreach ($lin in Get-Content -LiteralPath $csv) {
        if (-not $datos) {
            if ($lin -match "TIPO DE IDENTIFICACION EMPRESA") {
                $datos = $true
                $c = @($lin.Split(";"))
                for ($i = 0; $i -lt $c.Length; $i++) { if ($c[$i] -match "TIPO DE IDENTIFICACION EMPRESA") { $base = $i } }
            }
            continue
        }
        $c = @($lin.Split(";"))
        while ($c.Length -lt ($base + 9)) { $c += "" }
        if ($c[$base] -ne "" -or $c[$base + 4] -ne "") {
            $script:F025 += [pscustomobject]@{
                t01 = $c[$base];     t02 = $c[$base + 1]; t03 = $c[$base + 2]; t04 = $c[$base + 3]; t05 = $c[$base + 4]
                t06 = $c[$base + 5]; t07 = $c[$base + 6]; t08 = $c[$base + 7]; t09 = $c[$base + 8]
            }
        }
    }
}

function RecalcularPaginas {
    $n = if ($script:Codigo -eq "F-014") { $script:F014.Count } else { $script:F025.Count }
    $script:Filas = $n
    $script:Paginas = if ($n -lt 1) { 1 } else { [math]::Ceiling($n / 10) }
    $script:Pagina = 1
}

function ImportarF014 {
    Log-Info "Importar F-014: inicio"
    $csv = TransformarXlsm "CSV" $IMP_CSV
    if (-not $csv) { Log-Err "Importar F-014: no se genero el CSV"; return $null }
    LeerCsvF014 $csv
    RecalcularPaginas
    Log-Info ("Importar F-014: " + $script:Filas + " registros")
    return $csv
}

function ImportarF025 {
    Log-Info "Importar F-025: inicio"
    $csv = TransformarXlsm "CSV" $IMP_CSV
    if (-not $csv) { Log-Err "Importar F-025: no se genero el CSV"; return $null }
    LeerCsvF025 $csv
    RecalcularPaginas
    Log-Info ("Importar F-025: " + $script:Filas + " registros")
    return $csv
}

# ---------------------------------------------------------------- utilidades de libro
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Edit-Xlsm($src, $dst, $transform) {
    Copy-Item -LiteralPath $src -Destination $dst -Force
    $zip = [System.IO.Compression.ZipFile]::Open($dst, "Update")
    $e = $zip.GetEntry("xl/workbook.xml")
    $sr = New-Object System.IO.StreamReader($e.Open())
    $xml = $sr.ReadToEnd(); $sr.Close()
    $xml = & $transform $xml
    $e.Delete()
    $ne = $zip.CreateEntry("xl/workbook.xml")
    $sw = New-Object System.IO.StreamWriter($ne.Open())
    $sw.Write($xml); $sw.Close()
    $zip.Dispose()
}

# ================================================================ FASE 1: COMPILACION SIMULADA
Write-Host ""
Write-Host "===== FASE 1: COMPILACION SIMULADA =====" -ForegroundColor Cyan
$src = Join-Path $GEN "main.4gl"
$text = Get-Content -LiteralPath $src -Raw
$textN = $text -replace "DISPLAY\s+FORM", "DISPLAYFORM" -replace "DISPLAY\s+BY\s+NAME", "DISPLAYBYNAME"
$srcOk = Test "main.4gl existe" (Test-Path $src) $src

$funcs = [regex]::Matches($text, "(?m)^FUNCTION\s+(\w+)") | ForEach-Object { $_.Groups[1].Value }
$calls = [regex]::Matches($text, "\bCALL\s+(\w+)\s*\(") | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique
$builtins = @("MESSAGE", "ERROR", "SFMT", "NVL", "TO_CHAR")
foreach ($c in $calls) {
    if ($builtins -contains $c) { continue }
    Test ("CALL " + $c + " -> funcion definida") ($funcs -contains $c) $(if ($funcs -contains $c) { "si" } else { "FALTA" })
}

$forms = [regex]::Matches($text, 'OPEN FORM \w+ FROM "([^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique
foreach ($f in $forms) {
    Test ("OPEN FORM " + $f + " -> existe .per") (Test-Path (Join-Path $GEN ($f + ".per"))) (Join-Path $GEN ($f + ".per"))
}

$pairs = @(
    @("FUNCTION", "END FUNCTION"), @("WHILE", "END WHILE"), @("FOR", "END FOR"),
    @("DIALOG", "END DIALOG"), @("INPUT", "END INPUT"), @("TRY", "END TRY"),
    @("IF", "END IF")
)
foreach ($p in $pairs) {
    $o = ([regex]::Matches($textN, "(?m)^\s*" + $p[0] + "\b")).Count
    $c = ([regex]::Matches($textN, "(?m)^\s*" + $p[1] + "\b")).Count
    Test ("balance " + $p[0] + "/" + $p[1]) ($o -eq $c) ("abre=$o cierra=$c")
}

foreach ($f in $forms) {
    $pt = Get-Content -LiteralPath (Join-Path $GEN ($f + ".per")) -Raw
    Test ($f + ".per tiene LAYOUT") ($pt -match "LAYOUT") ""
    Test ($f + ".per tiene ATTRIBUTES") ($pt -match "ATTRIBUTES") ""
}
Test "plantilla_f014.per tiene SCREEN RECORD sr_datos" ((Get-Content (Join-Path $GEN "plantilla_f014.per") -Raw) -match "SCREEN RECORD sr_datos") ""
Test "plantilla_f025.per tiene SCREEN RECORD sr_detalle" ((Get-Content (Join-Path $GEN "plantilla_f025.per") -Raw) -match "SCREEN RECORD sr_detalle") ""
Test "datos\IMPORTAR\EXCEL existe" (Test-Path (Join-Path $GEN "datos\IMPORTAR\EXCEL")) ""
Test "datos\IMPORTAR\CSV existe" (Test-Path (Join-Path $GEN "datos\IMPORTAR\CSV")) ""
Test "datos\EXPORTAR\XML existe" (Test-Path (Join-Path $GEN "datos\EXPORTAR\XML")) ""
Test "datos\EXPORTAR\CSV existe" (Test-Path (Join-Path $GEN "datos\EXPORTAR\CSV")) ""
Test "datos\EXPORTAR\HTML existe" (Test-Path (Join-Path $GEN "datos\EXPORTAR\HTML")) ""
Test "datos\EXPORTAR\PDF existe" (Test-Path (Join-Path $GEN "datos\EXPORTAR\PDF")) ""

# ================================================================ FASE 2: PRUEBAS CON ARCHIVOS
Write-Host ""
Write-Host "===== FASE 2: PRUEBAS CON ARCHIVOS (JAR reales) =====" -ForegroundColor Cyan

Remove-Item -LiteralPath $SANDBOX -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $IMP_EXCEL, $IMP_CSV, (Join-Path $EXP "XML"), (Join-Path $EXP "CSV"), (Join-Path $EXP "HTML"), (Join-Path $EXP "PDF") | Out-Null
Log-Clear
Log-Info "Inicio del programa"

$D14 = Join-Path $ROOT "data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-014.xlsm"
$D25 = Join-Path $ROOT "data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-025.xlsm"
$M14 = Join-Path $GEN "formatos\macros\MACROS OPC-VS-F-014.xlsm"
$M25 = Join-Path $GEN "formatos\macros\MACROS OPC-VS-F-025.xlsm"

function Clear-Entrada { Get-ChildItem -LiteralPath $IMP_EXCEL -File -ErrorAction SilentlyContinue | Remove-Item -Force }

# --- S1 Importar F-014 con datos
Clear-Entrada
Copy-Item -LiteralPath $D14 -Destination (Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-014.xlsm")
$script:Codigo = "F-014"
$csv = ImportarF014
Test "S1 Importar F-014: CSV generado" ($csv -and (Test-Path $csv)) $csv
Test "S1 Importar F-014: 5 registros" ($script:F014.Count -eq 5) $script:F014.Count
Test "S1 Importar F-014: f01 NOMBRE COMERCIO" ($script:F014[0].f01 -eq "TIENDA LA 80") $script:F014[0].f01
Test "S1 Importar F-014: f23 FECHA (col 1)" ($script:F014[0].f23 -eq "01-10-2026") $script:F014[0].f23
Test "S1 Importar F-014: f20 CORREO (col 23)" ($script:F014[0].f20 -eq "JUAN.PEREZ@GMAIL.COM") $script:F014[0].f20
Test "S1 Importar F-014: f25 CELULAR (col 22)" ($script:F014[0].f25 -eq "3001234567") $script:F014[0].f25
Test "S1 Importar F-014: 1 pagina" ($script:Paginas -eq 1) $script:Paginas
Test "S1 Importar F-014: log OK" ((Get-Content $LOGFILE -Raw) -match "Creado:") ""

# --- S2 Importar F-025 con datos
Clear-Entrada
Copy-Item -LiteralPath $D25 -Destination (Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-025.xlsm")
$script:Codigo = "F-025"
$csv25 = ImportarF025
Test "S2 Importar F-025: CSV generado" ($csv25 -and (Test-Path $csv25)) $csv25
Test "S2 Importar F-025: 5 registros" ($script:F025.Count -eq 5) $script:F025.Count
Test "S2 Importar F-025: t01 TIPO" ($script:F025[0].t01 -eq "NATURAL") $script:F025[0].t01
Test "S2 Importar F-025: t05 CODIGO UNICO" ($script:F025[1].t05 -eq "2222222") $script:F025[1].t05
Test "S2 Importar F-025: log OK" ((Get-Content $LOGFILE -Raw) -match "Importar F-025: 5 registros") ""

# --- S3 Exportar F-014 a 4 formatos (con macros = 2 hojas visibles)
Clear-Entrada
Copy-Item -LiteralPath $M14 -Destination (Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-014.xlsm")
$script:Codigo = "F-014"
foreach ($fmt in @("XML", "CSV", "HTML", "PDF")) {
    $out = TransformarXlsm $fmt (Join-Path $EXP $fmt)
    Test ("S3 Exportar F-014 -> " + $fmt) ($out -and (Test-Path $out)) $(if ($out) { (Split-Path $out -Leaf) } else { "NO GENERADO" })
}
Test "S3 log: hoja usada excluye AYUDA" ($script:CmdOutput -match "Hoja usada") ""

# --- S4 Exportar F-025 a 4 formatos
Clear-Entrada
Copy-Item -LiteralPath $M25 -Destination (Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-025.xlsm")
$script:Codigo = "F-025"
foreach ($fmt in @("XML", "CSV", "HTML", "PDF")) {
    $out = TransformarXlsm $fmt (Join-Path $EXP $fmt)
    Test ("S4 Exportar F-025 -> " + $fmt) ($out -and (Test-Path $out)) $(if ($out) { (Split-Path $out -Leaf) } else { "NO GENERADO" })
}

# --- S5 Sin archivo de entrada
Clear-Entrada
$script:Codigo = "F-014"
$r = TransformarXlsm "CSV" $IMP_CSV
Test "S5 Sin entrada: no genera archivo" ($r -eq $null) $r
Test "S5 Sin entrada: log ERROR" ((Get-Content $LOGFILE -Raw) -match "No hay XLSM de entrada") ""

# --- S6 Formato no soportado
$script:Codigo = "F-014"
$r = TransformarXlsm "XYZ" (Join-Path $EXP "XYZ")
Test "S6 Formato no soportado: devuelve null" ($r -eq $null) $r
Test "S6 Formato no soportado: log ERROR" ((Get-Content $LOGFILE -Raw) -match "Formato no soportado") ""

# --- S7 Entrada con extension invalida
Clear-Entrada
Copy-Item -LiteralPath $D14 -Destination (Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-014.xls")
$script:Codigo = "F-014"
$r = TransformarXlsm "CSV" $IMP_CSV
Test "S7 Extension invalida: no genera archivo" ($r -eq $null) $r
Test "S7 Extension invalida: log ERROR" ((Get-Content $LOGFILE -Raw) -match "Salida del comando") ""

# --- S8 Varias hojas de datos (AYUDA renombrada -> 2 hojas sin AYUDA)
Clear-Entrada
$alt = Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-014.xlsm"
Edit-Xlsm $M14 $alt { param($x) [regex]::Replace($x, 'name="AYUDA"', 'name="DATOS2"') }
$script:Codigo = "F-014"
$r = TransformarXlsm "CSV" $IMP_CSV
Test "S8 Varias hojas de datos: no genera archivo" ($r -eq $null) $r
Test "S8 Varias hojas de datos: log ERROR" ((Get-Content $LOGFILE -Raw) -match "una sola hoja de datos") ""

# --- S9 Mas de 10 filas -> varias paginas
$many = Join-Path $env:TEMP "opencode\muchas.csv"
$lines = @("PLANTILLA X;;;;", "V;;;;", "FECHA SOLICITUD;NOMBRE COMERCIO;CODIGO UNICO;DEPTO1;CIUDAD1;ID COMERCIO;RAZON SOCIAL;DIRECCION1;MDR;VP;VNP;CATEGORIA;TIPO EMPRESA;TIPO ID COMERCIO;CIUDAD2;DEPTO2;DIRECCION2;TIPO ID R.P.;ID R.P.;NOMBRES ;APELLIDOS ; CELULAR;CORREO ;TIPO CUENTA ;NUMERO DE CUENTA;TIPO DE SOLICITUD QR")
for ($i = 1; $i -le 12; $i++) { $lines += ("0$i/10/2026;COMERCIO $i;90000000$i;5;5001;1000$i;RAZON $i;CALLE 1;100$i;VP;VNP;A;NATURAL;1;5002;5;CARRERA 1;1;1234567890;NOMBRE $i;APELLIDO $i;3001234567;A@B.COM;10;12345678901;DIGITAL") }
Set-Content -LiteralPath $many -Value $lines -Encoding UTF8
$script:Codigo = "F-014"
LeerCsvF014 $many
RecalcularPaginas
Test "S9 12 filas: 12 registros" ($script:F014.Count -eq 12) $script:F014.Count
Test "S9 12 filas: 2 paginas" ($script:Paginas -eq 2) $script:Paginas

# --- S10 Libro sin hojas visibles
Clear-Entrada
$hid = Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-014.xlsm"
Edit-Xlsm $M14 $hid { param($x) [regex]::Replace($x, '<sheet\b(?![^>]*\bstate=)([^>]*?)/>', '<sheet$1 state="hidden"/>') }
$script:Codigo = "F-014"
$r = TransformarXlsm "CSV" $IMP_CSV
Test "S10 Sin hojas visibles: no genera archivo" ($r -eq $null) $r
Test "S10 Sin hojas visibles: log ERROR" ((Get-Content $LOGFILE -Raw) -match "Salida del comando") ""

# --- S11 Convertidor faltante
Clear-Entrada
Copy-Item -LiteralPath $D14 -Destination (Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-014.xlsm")
$script:Codigo = "F-014"
$jarBak = $JARS["CSV"]
$tmpJar = $jarBak + ".bak"
Move-Item -LiteralPath $jarBak -Destination $tmpJar -Force
try {
    $r = TransformarXlsm "CSV" $IMP_CSV
    Test "S11 Convertidor faltante: devuelve null" ($r -eq $null) $r
    Test "S11 Convertidor faltante: log ERROR" ((Get-Content $LOGFILE -Raw) -match "No se encontro el convertidor") ""
} finally {
    Move-Item -LiteralPath $tmpJar -Destination $jarBak -Force
}
Test "S11 Convertidor restaurado" (Test-Path $jarBak) $jarBak

# --- S12 Libro vacio (0 registros)
Clear-Entrada
Copy-Item -LiteralPath $M14 -Destination (Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-014.xlsm")
$script:Codigo = "F-014"
$csv = ImportarF014
Test "S12 Libro vacio: CSV generado" ($csv -and (Test-Path $csv)) $csv
Test "S12 Libro vacio: 0 registros" ($script:F014.Count -eq 0) $script:F014.Count
Test "S12 Libro vacio: 1 pagina" ($script:Paginas -eq 1) $script:Paginas

# --- S13 La salida no se puede crear (carpeta EXPORTAR\PDF es un archivo)
Clear-Entrada
Copy-Item -LiteralPath $D14 -Destination (Join-Path $IMP_EXCEL "ENTRADA OPC-VS-F-014.xlsm")
$script:Codigo = "F-014"
Remove-Item -LiteralPath (Join-Path $EXP "PDF") -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType File -Path (Join-Path $EXP "PDF") -Force | Out-Null
$r = TransformarXlsm "PDF" (Join-Path $EXP "PDF")
Test "S13 Salida no se puede crear: devuelve null" ($r -eq $null) $r
Test "S13 Salida no se puede crear: log ERROR" ((Get-Content $LOGFILE -Raw) -match "Fallo la conversion") ""
New-Item -ItemType Directory -Force -Path (Join-Path $EXP "PDF") | Out-Null

# ================================================================ REPORTE
$total = $script:Results.Count
$pass = ($script:Results | Where-Object { $_.Resultado -eq "PASS" }).Count
$fail = $total - $pass
Write-Host ""
Write-Host ("===== RESUMEN: {0} pruebas, {1} PASS, {2} FAIL =====" -f $total, $pass, $fail) -ForegroundColor $(if ($fail -eq 0) { "Green" } else { "Red" })

function Html($s) { return (($s -replace '&', '&amp;') -replace '<', '&lt;') -replace '>', '&gt;' }

$html = @"
<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><title>Reporte de pruebas</title>
<style>body{font-family:Consolas,monospace;background:#070b18;color:#e2e8f0;margin:0;padding:20px}
h1{font-size:16px;color:#38bdf8}table{border-collapse:collapse;width:100%}th,td{border:1px solid #1f2c46;padding:6px 8px;text-align:left;font-size:12px}
th{background:#122040;color:#7dd3fc}.PASS{color:#4ade80}.FAIL{color:#f87171}.sum{color:#facc15}</style></head><body>
<h1>Reporte de pruebas - Sistema de Formatos</h1>
<p class="sum">Total: $total | PASS: $pass | FAIL: $fail</p>
<table><tr><th>#</th><th>Prueba</th><th>Resultado</th><th>Detalle</th></tr>
"@
$i = 0
foreach ($r in $script:Results) {
    $i++
    $html += "<tr><td>$i</td><td>$(Html $r.Prueba)</td><td class='$($r.Resultado)'>$($r.Resultado)</td><td>$(Html $r.Detalle)</td></tr>"
}
$html += "</table></body></html>"
$rep = Join-Path $GEN "tests\reporte.html"
Set-Content -LiteralPath $rep -Value $html -Encoding UTF8
Write-Host ("Reporte: " + $rep)
Start-Process $rep
