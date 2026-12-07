<#
.SYNOPSIS
    Compile Gaselia.Gpao.SapAddon en Release|x64 et genere dist\Gaselia.Gpao.SapAddon.zip
    pret a deployer sur le serveur SAP Business One.
#>
$ErrorActionPreference = "Stop"

$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ProjectPath = Join-Path $RootDir "src\Gaselia.Gpao.SapAddon\Gaselia.Gpao.SapAddon.csproj"
$OutputDir = Join-Path $RootDir "src\Gaselia.Gpao.SapAddon\bin\Release\net48"
$DistDir = Join-Path $RootDir "dist"
$ZipPath = Join-Path $DistDir "Gaselia.Gpao.SapAddon.zip"

Write-Host "=== 1. Verification du SDK SAP Business One ===" -ForegroundColor Cyan
$SapLibCandidates = @(
    "$env:ProgramFiles\SAP\SAP Business One SDK\Lib",
    "${env:ProgramFiles(x86)}\SAP\SAP Business One SDK\Lib",
    (Join-Path $RootDir "lib")
)
$SapLibDir = $SapLibCandidates | Where-Object { Test-Path (Join-Path $_ "SAPbouiCOM.dll") } | Select-Object -First 1

if (-not $SapLibDir) {
    Write-Warning "SAPbouiCOM.dll introuvable dans les chemins standards. Tentative de build avec les references du projet..."
} else {
    Write-Host "SDK SAP B1 trouve : $SapLibDir" -ForegroundColor Green
}

Write-Host "=== 2. Build Release | x64 ===" -ForegroundColor Cyan
$BuildArgs = @("build", $ProjectPath, "-c", "Release", "-p:PlatformTarget=x64")
if ($SapLibDir) {
    $BuildArgs += "-p:ReferencePath=$SapLibDir"
}

& dotnet @BuildArgs
if ($LASTEXITCODE -ne 0) {
    throw "Echec de la compilation (code $LASTEXITCODE)."
}

Write-Host "=== 3. Packaging ZIP ===" -ForegroundColor Cyan
if (-not (Test-Path $DistDir)) {
    New-Item -ItemType Directory -Path $DistDir | Out-Null
}
if (Test-Path $ZipPath) {
    Remove-Item $ZipPath -Force
}

$FilesToPack = Get-ChildItem -Path $OutputDir -File | Where-Object { $_.Extension -in ".exe", ".dll", ".config" }
if (-not $FilesToPack) {
    throw "Aucun fichier compile trouve dans $OutputDir."
}

Compress-Archive -Path $FilesToPack.FullName -DestinationPath $ZipPath -Force

Write-Host "=== Termine ! ===" -ForegroundColor Green
Write-Host "Package genere : $ZipPath" -ForegroundColor Green
