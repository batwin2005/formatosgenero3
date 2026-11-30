$ErrorActionPreference = "Continue"

$ROOT = "E:\repos\formatosgenero"
$JD   = "C:\Users\DarkWins\AppData\Local\Temp\opencode\jdks"
$OUT  = "C:\Users\DarkWins\AppData\Local\Temp\opencode\prueba-javas"
New-Item -ItemType Directory -Force -Path $OUT | Out-Null

$javas = @()
foreach ($v in @(8, 9, 10, 12, 13, 14)) {
    $dir = Join-Path $JD "v$v"
    if (Test-Path -LiteralPath $dir) {
        $exe = Get-ChildItem -LiteralPath $dir -Recurse -Filter java.exe |
               Select-Object -First 1
        if ($exe) { $javas += [pscustomobject]@{ Version = $v; Exe = $exe.FullName } }
    }
}
$javas += [pscustomobject]@{ Version = 11; Exe = "java" }
$javas += [pscustomobject]@{ Version = 17; Exe = "C:\tools\jdk-17\bin\java.exe" }

$jars = @(
    [pscustomobject]@{ Num = "01"; Jar = "$ROOT\convertidores\01-xlsm-a-xml2003\convertidor-xlsm-xml2003.jar"; Args = @("$ROOT\data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-014.xlsm", "$OUT\v.xml") },
    [pscustomobject]@{ Num = "02"; Jar = "$ROOT\convertidores\02-xlsm-a-csv\convertidor-xlsm-csv.jar"; Args = @("$ROOT\data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-014.xlsm", "$OUT\v.csv") },
    [pscustomobject]@{ Num = "03"; Jar = "$ROOT\convertidores\03-xlsm-a-html\convertidor-xlsm-html.jar"; Args = @("$ROOT\data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-014.xlsm", "$OUT\v.html") },
    [pscustomobject]@{ Num = "04"; Jar = "$ROOT\convertidores\04-xlsm-a-pdf\convertidor-xlsm-pdf.jar"; Args = @("$ROOT\data_importada\EXCEL\XLSM\ENTRADA OPC-VS-F-014.xlsm", "$OUT\v.pdf") },
    [pscustomobject]@{ Num = "05"; Jar = "$ROOT\convertidores\05-csv-a-xlsm\convertidor-csv-xlsm.jar"; Args = @("--sin-validaciones", "$ROOT\genero\formatos\plantillas\EXCEL\PLANTILLA OPC-VS-F-014.xlsx", "$ROOT\genero\datos\IMPORTAR\CSV\ENTRADA OPC-VS-F-014.csv", "$OUT\v05.xlsx") },
    [pscustomobject]@{ Num = "06"; Jar = "$ROOT\convertidores\06-bcs-a-xlsx\convertidor-bcs-xlsx.jar"; Args = @("--sin-validaciones", "$ROOT\data_importada\BCS", "F-014", "$ROOT\genero\formatos\plantillas\CSV\ENTRADA OPC-VS-F-014.csv", "$ROOT\genero\formatos\plantillas\EXCEL\PLANTILLA OPC-VS-F-014.xlsx", "$OUT\v06.csv", "$OUT\v06.xlsx") }
)

$resultados = @()
foreach ($j in $javas) {
    $verLine = (& $j.Exe -version 2>&1 | Select-Object -First 1) -join " "
    Write-Host "===== Java $($j.Version): $verLine =====" -ForegroundColor Cyan
    $versionOut = Join-Path $OUT ("java" + $j.Version)
    New-Item -ItemType Directory -Force -Path $versionOut | Out-Null
    foreach ($k in $jars) {
        $argsVersion = @($k.Args | ForEach-Object { $_.Replace($OUT, $versionOut) })
        $salida = & $j.Exe -jar $k.Jar @argsVersion 2>&1
        $code = $LASTEXITCODE
        $ok = ($code -eq 0) -and ($salida -match "Convertido")
        $resultados += [pscustomobject]@{
            Java = $j.Version; JAR = $k.Num
            Resultado = $(if ($ok) { "PASS" } else { "FAIL" })
            Detalle = (($salida | Select-Object -First 1) -join " ")
        }
        Write-Host ("  [{0}] JAR {1}" -f $(if ($ok) { "PASS" } else { "FAIL" }), $k.Num) -ForegroundColor $(if ($ok) { "Green" } else { "Red" })
    }
}

Write-Host ""
Write-Host "===== RESUMEN =====" -ForegroundColor Cyan
$resultados | Format-Table -AutoSize
$fail = @($resultados | Where-Object { $_.Resultado -eq "FAIL" }).Count
Write-Host ("Total: {0} | FAIL: {1}" -f $resultados.Count, $fail) -ForegroundColor $(if ($fail -eq 0) { "Green" } else { "Red" })
