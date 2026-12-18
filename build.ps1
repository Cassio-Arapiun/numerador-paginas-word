$ErrorActionPreference = "Stop"

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
    throw "Compilador C# (.NET Framework 4.x) não encontrado em: $csc"
}

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$outExe = Join-Path $root "NumeradorWord.exe"
$srcFiles = @(
    (Join-Path $root "src\AssemblyInfo.cs"),
    (Join-Path $root "src\Models.cs"),
    (Join-Path $root "src\AppSettings.cs"),
    (Join-Path $root "src\TitleDetector.cs"),
    (Join-Path $root "src\NumberingCalculator.cs"),
    (Join-Path $root "src\WordComService.cs"),
    (Join-Path $root "src\OpenXmlFallbackService.cs"),
    (Join-Path $root "src\ModernControls.cs"),
    (Join-Path $root "src\PagePreviewControl.cs"),
    (Join-Path $root "src\MainForm.cs"),
    (Join-Path $root "src\Program.cs")
)

$icoPath = Join-Path $root "assets\app.ico"
$argsList = @(
    "/nologo",
    "/target:winexe",
    "/platform:anycpu",
    "/optimize+",
    "/utf8output",
    "/out:$outExe",
    "/reference:System.dll",
    "/reference:System.Core.dll",
    "/reference:System.Drawing.dll",
    "/reference:System.Windows.Forms.dll",
    "/reference:System.Xml.dll",
    "/reference:System.Xml.Linq.dll",
    "/reference:System.IO.Compression.dll",
    "/reference:System.IO.Compression.FileSystem.dll",
    "/reference:Microsoft.CSharp.dll"
)
if (Test-Path $icoPath) {
    $argsList += "/win32icon:$icoPath"
}
$argsList += $srcFiles

Write-Host "Compilando NumeradorWord.exe..."
& $csc @argsList
if ($LASTEXITCODE -ne 0) {
    throw "Falha na compilação (exit code $LASTEXITCODE)."
}

Write-Host "Compilação concluída com sucesso: $outExe"
