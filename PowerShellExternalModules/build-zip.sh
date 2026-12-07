#!/usr/bin/env bash
# Genera el ZIP de una acción PowerShell de vRO con un módulo externo incluido.
#
# Uso:
#   ./build-zip.sh <Modulo> <Version> <carpeta-del-handler>
#   ./build-zip.sh ImportExcel 7.8.10 01-zip
#
# Estructura del ZIP (handler.ps1 y Modules/ en la raíz, sin carpeta extra):
#   handler.ps1
#   Modules/<Modulo>/<Version>/<Modulo>.psd1
#
# Origen del módulo:
#   - Si existe <carpeta>/Modules/<Modulo> se usa esa copia local (sin Internet).
#     Créela en una máquina con acceso:  Save-Module <Modulo> -RequiredVersion <Version> -Path <carpeta>/Modules
#   - Si no existe, se descarga el paquete de PowerShell Gallery.
#   - Cualquier otra carpeta dentro de <carpeta>/Modules (dependencias) también se incluye.
set -euo pipefail

if [[ $# -ne 3 ]]; then
    echo "Uso: $0 <Modulo> <Version> <carpeta-del-handler>" >&2
    exit 1
fi

MODULE="$1"
VERSION="$2"
HANDLER_DIR="$(cd "$3" && pwd)"
OUT_DIR="$(cd "$(dirname "$0")" && pwd)/dist"
OUT="$OUT_DIR/$(basename "$HANDLER_DIR")-$MODULE-$VERSION.zip"

[[ -f "$HANDLER_DIR/handler.ps1" ]] || { echo "ERROR: no existe $HANDLER_DIR/handler.ps1" >&2; exit 1; }

STAGE="$(mktemp -d)"
trap 'rm -rf "$STAGE"' EXIT
mkdir -p "$STAGE/Modules" "$OUT_DIR"
cp "$HANDLER_DIR/handler.ps1" "$STAGE/"

# Módulos locales (copia sin Internet y dependencias)
if [[ -d "$HANDLER_DIR/Modules" ]]; then
    cp -r "$HANDLER_DIR/Modules/." "$STAGE/Modules/"
fi

if [[ -d "$STAGE/Modules/$MODULE" ]]; then
    echo ">> Usando copia local: $HANDLER_DIR/Modules/$MODULE"
else
    echo ">> Descargando $MODULE $VERSION desde PowerShell Gallery"
    DEST="$STAGE/Modules/$MODULE/$VERSION"
    mkdir -p "$DEST"
    curl -fsSL -o "$STAGE/module.nupkg" "https://www.powershellgallery.com/api/v2/package/$MODULE/$VERSION"
    unzip -q "$STAGE/module.nupkg" -d "$DEST"

    # Avisar de dependencias declaradas (deben agregarse en <carpeta>/Modules)
    grep -o '<dependency id="[^"]*" version="[^"]*"' "$DEST"/*.nuspec 2>/dev/null |
        sed 's/<dependency id="\([^"]*\)" version="\([^"]*\)"/\1 \2/' |
        while read -r dep range; do
            [[ -d "$STAGE/Modules/$dep" ]] || echo "AVISO: $MODULE depende de '$dep' ($range); agréguelo en $HANDLER_DIR/Modules"
        done

    # Quitar los metadatos del paquete NuGet, que no forman parte del módulo
    rm -rf "$DEST/_rels" "$DEST/package" "$DEST/[Content_Types].xml" "$DEST"/*.nuspec

    # Los .nupkg codifican algunos nombres (espacios = %20); Save-Module sí los decodifica
    if find "$DEST" -name '*%*' | grep -q .; then
        echo "AVISO: hay archivos con '%' en el nombre; use Save-Module y la carpeta Modules local."
    fi
fi

# Validar que el manifiesto del módulo esté donde PowerShell lo busca
if ! find "$STAGE/Modules/$MODULE" -maxdepth 2 -name "$MODULE.psd1" | grep -q .; then
    echo "ERROR: no se encontró $MODULE.psd1 en Modules/$MODULE/<Version>/" >&2
    exit 1
fi

rm -f "$OUT"
(cd "$STAGE" && zip -qr -X "$OUT" handler.ps1 Modules)
echo ">> ZIP generado: $OUT ($(du -h "$OUT" | cut -f1))"
unzip -l "$OUT" | awk 'NR>3 {print $4}' | grep -E '^(handler\.ps1|Modules/[^/]+/[^/]+/[^/]+\.psd1)$' || true
