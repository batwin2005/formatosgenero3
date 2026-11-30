$ErrorActionPreference = "Stop"

function Get-JdkHome {
    $candidates = New-Object System.Collections.Generic.List[string]
    if ($env:JAVA_HOME) { $candidates.Add($env:JAVA_HOME) }
    $settings = & $env:ComSpec /c 'java -XshowSettings:properties -version 2>&1'
    $homeLine = $settings | Select-String '^\s*java\.home\s*=' | Select-Object -First 1
    if ($homeLine) {
        $candidates.Add(($homeLine.ToString() -replace '^\s*java\.home\s*=\s*', '').Trim())
    }
    $roots = @(
        "C:\tools",
        "C:\Program Files\Java",
        "C:\Program Files\Eclipse Adoptium",
        "C:\Program Files\Amazon Corretto",
        "C:\Program Files\Android\openjdk",
        "C:\Program Files\Microsoft",
        "C:\Program Files\Zulu",
        (Join-Path $env:USERPROFILE ".jdks")
    )
    foreach ($root in $roots) {
        if (Test-Path -LiteralPath $root) {
            Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue |
                ForEach-Object {
                    if (Test-Path -LiteralPath (Join-Path $_.FullName 'bin\javac.exe')) {
                        $candidates.Add($_.FullName)
                    }
                }
        }
    }
    foreach ($jdkHome in $candidates) {
        $javac = Join-Path $jdkHome 'bin\javac.exe'
        if (-not (Test-Path -LiteralPath $javac)) { continue }
        $version = & $javac -version 2>&1
        if ($version -match 'javac (\d+)') {
            if ([int]$Matches[1] -ge 14) { return $jdkHome }
        }
    }
    throw "Se requiere un JDK 9 o superior para compilar con --release 8."
}

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$convertersDir = Split-Path -Parent $projectRoot
$javaHome = Get-JdkHome
$javac = Join-Path $javaHome 'bin\javac.exe'
$jarTool = Join-Path $javaHome 'bin\jar.exe'

$source = Join-Path $projectRoot 'src\main\java\ConvertidorXlsmXml2003.java'
$csvSource = Join-Path $projectRoot 'src\main\java\ConvertidorXlsmCsv.java'
$htmlSource = Join-Path $projectRoot 'src\main\java\ConvertidorXlsmHtml.java'
$pdfSource = Join-Path $projectRoot 'src\main\java\ConvertidorXlsmPdf.java'
$importSource = Join-Path $projectRoot 'src\main\java\ConvertidorCsvXlsm.java'
$addressValidatorSource = Join-Path $projectRoot 'src\main\java\ValidadorDireccion.java'
$bcsSource = Join-Path $projectRoot 'src\main\java\ProcesadorBcs.java'
$buildDir = Join-Path $projectRoot 'build'
$classesDir = Join-Path $buildDir 'classes'
$xmlManifest = Join-Path $buildDir 'MANIFEST-XML.MF'
$csvManifest = Join-Path $buildDir 'MANIFEST-CSV.MF'
$htmlManifest = Join-Path $buildDir 'MANIFEST-HTML.MF'
$pdfManifest = Join-Path $buildDir 'MANIFEST-PDF.MF'
$importManifest = Join-Path $buildDir 'MANIFEST-IMPORT.MF'
$bcsManifest = Join-Path $buildDir 'MANIFEST-BCS.MF'
$xmlDir = Join-Path $convertersDir '01-xlsm-a-xml2003'
$csvDir = Join-Path $convertersDir '02-xlsm-a-csv'
$htmlDir = Join-Path $convertersDir '03-xlsm-a-html'
$pdfDir = Join-Path $convertersDir '04-xlsm-a-pdf'
$importDir = Join-Path $convertersDir '05-csv-a-xlsm'
$bcsDir = Join-Path $convertersDir '06-bcs-a-xlsx'
$xmlJar = Join-Path $xmlDir 'convertidor-xlsm-xml2003.jar'
$csvJar = Join-Path $csvDir 'convertidor-xlsm-csv.jar'
$htmlJar = Join-Path $htmlDir 'convertidor-xlsm-html.jar'
$pdfJar = Join-Path $pdfDir 'convertidor-xlsm-pdf.jar'
$importJar = Join-Path $importDir 'convertidor-csv-xlsm.jar'
$bcsJar = Join-Path $bcsDir 'convertidor-bcs-xlsx.jar'

Write-Output "JDK: $javaHome ($(& $javac -version 2>&1))"
New-Item -ItemType Directory -Path $classesDir -Force | Out-Null
foreach ($directory in @($xmlDir, $csvDir, $htmlDir, $pdfDir, $importDir, $bcsDir)) {
    New-Item -ItemType Directory -Path $directory -Force | Out-Null
}
& $javac --release 8 -encoding UTF-8 -d $classesDir `
    $source $csvSource $htmlSource $pdfSource $importSource $addressValidatorSource $bcsSource
if ($LASTEXITCODE -ne 0) {
    throw "Falló la compilación de Java."
}

@(
    'Manifest-Version: 1.0'
    'Main-Class: ConvertidorXlsmXml2003'
    ''
) | Set-Content -LiteralPath $xmlManifest -Encoding Ascii

@(
    'Manifest-Version: 1.0'
    'Main-Class: ConvertidorXlsmCsv'
    ''
) | Set-Content -LiteralPath $csvManifest -Encoding Ascii

@(
    'Manifest-Version: 1.0'
    'Main-Class: ConvertidorXlsmHtml'
    ''
) | Set-Content -LiteralPath $htmlManifest -Encoding Ascii

@(
    'Manifest-Version: 1.0'
    'Main-Class: ConvertidorXlsmPdf'
    ''
) | Set-Content -LiteralPath $pdfManifest -Encoding Ascii

@(
    'Manifest-Version: 1.0'
    'Main-Class: ConvertidorCsvXlsm'
    ''
) | Set-Content -LiteralPath $importManifest -Encoding Ascii

@(
    'Manifest-Version: 1.0'
    'Main-Class: ProcesadorBcs'
    ''
) | Set-Content -LiteralPath $bcsManifest -Encoding Ascii

& $jarTool --create --file $xmlJar --manifest $xmlManifest -C $classesDir .
if ($LASTEXITCODE -ne 0) {
    throw "Falló la creación del JAR XML."
}

& $jarTool --create --file $csvJar --manifest $csvManifest -C $classesDir .
if ($LASTEXITCODE -ne 0) {
    throw "Falló la creación del JAR CSV."
}

& $jarTool --create --file $htmlJar --manifest $htmlManifest -C $classesDir .
if ($LASTEXITCODE -ne 0) {
    throw "Falló la creación del JAR HTML."
}

& $jarTool --create --file $pdfJar --manifest $pdfManifest -C $classesDir .
if ($LASTEXITCODE -ne 0) {
    throw "Falló la creación del JAR PDF."
}

& $jarTool --create --file $importJar --manifest $importManifest -C $classesDir .
if ($LASTEXITCODE -ne 0) {
    throw "Falló la creación del JAR de importación CSV a XLSM."
}

& $jarTool --create --file $bcsJar --manifest $bcsManifest -C $classesDir .
if ($LASTEXITCODE -ne 0) {
    throw "Falló la creación del JAR de BCS a XLSX."
}

Write-Output "JAR XML creado: $xmlJar"
Write-Output "JAR CSV creado: $csvJar"
Write-Output "JAR HTML creado: $htmlJar"
Write-Output "JAR PDF creado: $pdfJar"
Write-Output "JAR de importación CSV a XLSM creado: $importJar"
Write-Output "JAR de BCS a XLSX creado: $bcsJar"
