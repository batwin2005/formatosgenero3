$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

$ROOT = "E:\repos\formatosgenero"
$J  = "C:\tools\jdk-17\bin\java.exe"
$JAR02 = Join-Path $ROOT "convertidores\02-xlsm-a-csv\convertidor-xlsm-csv.jar"
$BAK = Join-Path $env:TEMP "opencode\csv-backup"
New-Item -ItemType Directory -Force -Path $BAK | Out-Null

# ---------- 1. agregar "VERSION 4" a B2 de la macro 014 ----------
$macro = Join-Path $ROOT "genero\formatos\macros\MACROS OPC-VS-F-014.xlsm"
$zip = [System.IO.Compression.ZipFile]::Open($macro, "Update")

$e = $zip.GetEntry("xl/sharedStrings.xml")
$sr = New-Object System.IO.StreamReader($e.Open()); $ssXml = $sr.ReadToEnd(); $sr.Close()
$ss = [xml]$ssXml
$idx = -1
for ($i = 0; $i -lt $ss.sst.si.Count; $i++) {
    $val = $ss.sst.si[$i].t
    if ($val -eq "VERSION 4") { $idx = $i }
}
if ($idx -lt 0) {
    $si = $ss.CreateElement("si")
    $t = $ss.CreateElement("t"); $t.InnerText = "VERSION 4"; $si.AppendChild($t) | Out-Null
    $ss.sst.AppendChild($si) | Out-Null
    $idx = $ss.sst.si.Count - 1
    $ss.sst.SetAttribute("count", [string]([int]$ss.sst.GetAttribute("count") + 1))
    $ss.sst.SetAttribute("uniqueCount", [string]([int]$ss.sst.GetAttribute("uniqueCount") + 1))
}
$e.Delete()
$ne = $zip.CreateEntry("xl/sharedStrings.xml")
$sw = New-Object System.IO.StreamWriter($ne.Open()); $sw.Write($ss.OuterXml); $sw.Close()

$e2 = $zip.GetEntry("xl/worksheets/sheet3.xml")
$sr2 = New-Object System.IO.StreamReader($e2.Open()); $shXml = $sr2.ReadToEnd(); $sr2.Close()
$sh = [xml]$shXml
$row2 = $sh.worksheet.sheetData.row | Where-Object { $_.r -eq "2" }
$b2 = $row2.c | Where-Object { $_.r -eq "B2" }
if (-not $b2) {
    $b2 = $sh.CreateElement("c"); $b2.SetAttribute("r", "B2")
    $inserted = $false
    foreach ($c in @($row2.c)) {
        if ($c.r -eq "A2") { $row2.InsertAfter($b2, $c) | Out-Null; $inserted = $true; break }
    }
    if (-not $inserted) { $row2.AppendChild($b2) | Out-Null }
}
$b2.SetAttribute("t", "s")
$v = $sh.CreateElement("v"); $v.InnerText = [string]$idx; $b2.AppendChild($v) | Out-Null
$e2.Delete()
$ne2 = $zip.CreateEntry("xl/worksheets/sheet3.xml")
$sw2 = New-Object System.IO.StreamWriter($ne2.Open()); $sw2.Write($sh.OuterXml); $sw2.Close()
$zip.Dispose()
Write-Output "VERSION 4 agregado a macro 014 (indice $idx)"

# ---------- 2. regenerar CSV desde los libros ----------
$pairs = @(
    @{ libro = (Join-Path $ROOT "genero\formatos\macros\MACROS OPC-VS-F-014.xlsm");    csv = (Join-Path $ROOT "genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-014.csv") },
    @{ libro = (Join-Path $ROOT "genero\formatos\macros\MACROS OPC-VS-F-025.xlsm");    csv = (Join-Path $ROOT "genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-025.csv") },
    @{ libro = (Join-Path $ROOT "data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-014.xlsm"); csv = (Join-Path $ROOT "data_importada\CSV\ENTRADA OPC-VS-F-014.csv") },
    @{ libro = (Join-Path $ROOT "data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-025.xlsm"); csv = (Join-Path $ROOT "data_importada\CSV\ENTRADA OPC-VS-F-025.csv") }
)
foreach ($p in $pairs) {
    Copy-Item -LiteralPath $p.csv -Destination (Join-Path $BAK ([System.IO.Path]::GetFileName($p.csv))) -Force -ErrorAction SilentlyContinue
    & $J -jar $JAR02 $p.libro $p.csv 2>&1 | Out-Null
    Write-Output ("regenerado: " + $p.csv)
}

# ---------- 3. verificar importacion CSV -> XLSM (JAR 05) ----------
Write-Output ""
Write-Output "===== verificacion JAR 05 (CSV -> XLSM) ====="
$cases = @(
    @{ n = "macro014 + dataCSV014"; t = (Join-Path $ROOT "genero\formatos\macros\MACROS OPC-VS-F-014.xlsm"); c = (Join-Path $ROOT "data_importada\CSV\ENTRADA OPC-VS-F-014.csv") },
    @{ n = "macro025 + dataCSV025"; t = (Join-Path $ROOT "genero\formatos\macros\MACROS OPC-VS-F-025.xlsm"); c = (Join-Path $ROOT "data_importada\CSV\ENTRADA OPC-VS-F-025.csv") },
    @{ n = "macro014 + plantillaCSV014"; t = (Join-Path $ROOT "genero\formatos\macros\MACROS OPC-VS-F-014.xlsm"); c = (Join-Path $ROOT "genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-014.csv") },
    @{ n = "macro025 + plantillaCSV025"; t = (Join-Path $ROOT "genero\formatos\macros\MACROS OPC-VS-F-025.xlsm"); c = (Join-Path $ROOT "genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-025.csv") }
)
foreach ($c in $cases) {
    $sal = Join-Path $env:TEMP ("opencode\ver-" + ($c.n -replace '\W','') + ".xlsm")
    Write-Output "--- $($c.n)"
    & $J -jar (Join-Path $ROOT "convertidores\05-csv-a-xlsm\convertidor-csv-xlsm.jar") $c.t $c.c $sal 2>&1 | ForEach-Object { "   $_" }
}
Write-Output ""
Write-Output ("backup de los CSV originales: " + $BAK)
