<#
    Genera el ZIP de una acción PowerShell de vRO con un módulo externo incluido.
    Equivalente a build-zip.sh, para Windows con PowerShell 7.

    Uso:
      ./build-zip.ps1 -Module ImportExcel -Version 7.8.10 -HandlerDir 01-zip
      ./build-zip.ps1 -Module ImportExcel -Version 7.8.10 -HandlerDir 01-zip -Offline

    Estructura del ZIP (handler.ps1 y Modules/ en la raíz, rutas internas con '/'):
      handler.ps1
      Modules/<Modulo>/<Version>/<Modulo>.psd1

    Origen del módulo:
      - Si existe <HandlerDir>/Modules/<Modulo>, se usa esa copia local y debe contener
        Modules/<Modulo>/<Version>/<Modulo>.psd1 (la versión pedida).
      - Si no existe y no se usa -Offline: Save-Module -RequiredVersion (incluye dependencias).
      - Las demás carpetas de <HandlerDir>/Modules (dependencias) también se incluyen.

    Salida en dist/: <carpeta>-<Modulo>-<Version>.zip, .zip.sha256 y .manifest.txt
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string]$Module,
    [Parameter(Mandatory)] [string]$Version,
    [Parameter(Mandatory)] [string]$HandlerDir,
    [switch]$Offline
)
$ErrorActionPreference = 'Stop'

if (-not (Test-Path $HandlerDir -PathType Container)) { throw "No existe la carpeta $HandlerDir" }
$HandlerDir = (Resolve-Path $HandlerDir).Path
if (-not (Test-Path (Join-Path $HandlerDir 'handler.ps1'))) { throw "No existe $HandlerDir/handler.ps1" }

$outDir = Join-Path $PSScriptRoot 'dist'
$name = "$(Split-Path $HandlerDir -Leaf)-$Module-$Version"
$out = Join-Path $outDir "$name.zip"
$stage = Join-Path ([IO.Path]::GetTempPath()) ("build-zip-" + [guid]::NewGuid().ToString('N'))
$stageModules = Join-Path $stage 'Modules'

try {
    New-Item -ItemType Directory -Path $stageModules, $outDir -Force | Out-Null
    Copy-Item (Join-Path $HandlerDir 'handler.ps1') $stage

    # Módulos locales (copia sin Internet y dependencias)
    $localModules = Join-Path $HandlerDir 'Modules'
    if (Test-Path $localModules) {
        Copy-Item (Join-Path $localModules '*') $stageModules -Recurse
    }

    $moduleDir = Join-Path $stageModules $Module
    if (Test-Path $moduleDir) {
        Write-Host ">> Usando copia local: $localModules/$Module"
        if (-not (Test-Path (Join-Path $moduleDir "$Version/$Module.psd1"))) {
            $found = (Get-ChildItem $moduleDir -Directory).Name -join ' '
            throw "La copia local no tiene Modules/$Module/$Version/$Module.psd1. Versiones encontradas: $found"
        }
        # Solo la versión pedida: con varias, Import-Module cargaría la más alta
        Get-ChildItem $moduleDir | Where-Object Name -ne $Version | ForEach-Object {
            Write-Warning "Se excluye $Module $($_.Name) del ZIP (se pidió $Version)."
            Remove-Item $_.FullName -Recurse -Force
        }
    }
    elseif ($Offline) {
        throw "Modo -Offline y no existe $localModules/$Module. En una máquina con Internet ejecute: " +
              "Save-Module $Module -RequiredVersion $Version -Path <carpeta>/Modules"
    }
    else {
        Write-Host ">> Descargando $Module $Version con Save-Module (incluye dependencias)"
        Save-Module -Name $Module -RequiredVersion $Version -Path $stageModules
        if (-not (Test-Path (Join-Path $moduleDir "$Version/$Module.psd1"))) {
            throw "Save-Module no dejó Modules/$Module/$Version/$Module.psd1."
        }
    }

    # ZIP con handler.ps1 y Modules/ en la raíz; las rutas internas usan '/'
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    if (Test-Path $out) { Remove-Item $out -Force }
    $zip = [IO.Compression.ZipFile]::Open($out, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($file in Get-ChildItem $stage -Recurse -File) {
            $entry = [IO.Path]::GetRelativePath($stage, $file.FullName).Replace('\', '/')
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $file.FullName, $entry)
        }
    }
    finally {
        $zip.Dispose()
    }

    # Hash con nombre relativo, mismo formato que sha256sum (verificable con sha256sum -c)
    $hash = (Get-FileHash $out -Algorithm SHA256).Hash.ToLowerInvariant()
    [IO.File]::WriteAllText("$out.sha256", "$hash  $name.zip`n")

    # Manifiesto: un módulo por línea, "<Nombre> <Version>"
    $modules = foreach ($dir in Get-ChildItem $stageModules -Directory) {
        foreach ($ver in Get-ChildItem $dir.FullName -Directory) {
            if (Test-Path (Join-Path $ver.FullName "$($dir.Name).psd1")) { "$($dir.Name) $($ver.Name)" }
        }
    }
    $manifest = @(
        "# Manifiesto de $name.zip"
        "# Generado (UTC): $((Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ'))"
        "# Modulo principal: $Module $Version"
    ) + @($modules | Sort-Object -Unique)
    [IO.File]::WriteAllText((Join-Path $outDir "$name.manifest.txt"), ($manifest -join "`n") + "`n")

    Write-Host ">> ZIP generado: $out ($([math]::Round((Get-Item $out).Length / 1KB)) KB)"
    Write-Host ">> Hash:         $out.sha256"
    Write-Host ">> Manifiesto:   $(Join-Path $outDir "$name.manifest.txt")"
    $modules | Sort-Object -Unique | ForEach-Object { Write-Host $_ }
}
finally {
    Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue
}
