#!/usr/bin/env bash
# Construye el ZIP de la acción PowerShell com.tam.excel/generateExcelReport
#
#   generateExcelReport.zip
#   ├── handler.ps1
#   └── Modules/ImportExcel/<version>/...
#
# Origen del módulo ImportExcel (en este orden):
#   1. ../../vROExcel.zip del repositorio (ya contiene Modules/ImportExcel/7.8.10)
#   2. Descarga desde PowerShell Gallery (IMPORTEXCEL_VERSION, default 7.8.10)
#
# Uso:  ./build/build-bundle.sh            (genera dist/generateExcelReport.zip)
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
REPO_DIR="$(cd "$PROJECT_DIR/.." && pwd)"
ACTION_DIR="$PROJECT_DIR/actions/com.tam.excel/generateExcelReport"
DIST_DIR="$PROJECT_DIR/dist"
VERSION="${IMPORTEXCEL_VERSION:-7.8.10}"
OUT="$DIST_DIR/generateExcelReport.zip"

WORK="$(mktemp -d)"
trap 'rm -rf "$WORK"' EXIT

mkdir -p "$WORK/bundle/Modules/ImportExcel" "$DIST_DIR"
cp "$ACTION_DIR/handler.ps1" "$WORK/bundle/handler.ps1"

if [[ -f "$REPO_DIR/vROExcel.zip" ]] && unzip -l "$REPO_DIR/vROExcel.zip" | grep -q "Modules/ImportExcel/.*/ImportExcel.psd1"; then
    echo ">> Usando ImportExcel incluido en vROExcel.zip"
    unzip -q "$REPO_DIR/vROExcel.zip" 'Modules/*' -d "$WORK/src"
    cp -r "$WORK/src/Modules/ImportExcel/." "$WORK/bundle/Modules/ImportExcel/"
else
    echo ">> Descargando ImportExcel $VERSION desde PowerShell Gallery"
    curl -fsSL -o "$WORK/importexcel.nupkg" \
        "https://www.powershellgallery.com/api/v2/package/ImportExcel/$VERSION"
    mkdir -p "$WORK/bundle/Modules/ImportExcel/$VERSION"
    unzip -q "$WORK/importexcel.nupkg" -d "$WORK/bundle/Modules/ImportExcel/$VERSION"
    # Quitar metadatos del paquete NuGet
    rm -rf "$WORK/bundle/Modules/ImportExcel/$VERSION/_rels" \
           "$WORK/bundle/Modules/ImportExcel/$VERSION/package" \
           "$WORK/bundle/Modules/ImportExcel/$VERSION/[Content_Types].xml" \
           "$WORK/bundle/Modules/ImportExcel/$VERSION/"*.nuspec
fi

rm -f "$OUT"
(cd "$WORK/bundle" && zip -qr -X "$OUT" handler.ps1 Modules)

echo ">> Generado: $OUT ($(du -h "$OUT" | cut -f1))"
unzip -l "$OUT" | grep -E "handler.ps1|ImportExcel.psd1"
