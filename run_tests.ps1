$ErrorActionPreference = "Stop"

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
    throw "Compilador C# (.NET Framework 4.x) não encontrado em: $csc"
}

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$exePath = Join-Path $root "NumeradorWord.exe"
if (-not (Test-Path $exePath)) {
    & (Join-Path $root "build.ps1")
}

$testRunner = Join-Path $root "TestRunner.exe"
$testSource = Join-Path $root "tests\UnitTests.cs"

Write-Host "Compilando suíte de testes unitários..."
& $csc /nologo /target:exe /platform:anycpu /utf8output `
    "/out:$testRunner" `
    "/reference:$exePath" `
    "/reference:System.dll" `
    "/reference:System.Core.dll" `
    "/reference:System.Drawing.dll" `
    "/reference:System.Windows.Forms.dll" `
    "/reference:System.IO.Compression.dll" `
    "/reference:System.IO.Compression.FileSystem.dll" `
    "$testSource"

if ($LASTEXITCODE -ne 0) {
    throw "Falha ao compilar testes (exit code $LASTEXITCODE)."
}

Write-Host "Executando testes unitários...`n"
& $testRunner
$exitCode = $LASTEXITCODE
Remove-Item -Path $testRunner -Force -ErrorAction SilentlyContinue
exit $exitCode
