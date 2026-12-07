#!/usr/bin/env bash
# Genera el ZIP de una acción PowerShell de vRO con un módulo externo incluido.
#
# Uso:
#   ./build-zip.sh [--offline] <Modulo> <Version> <carpeta-del-handler>
#   ./build-zip.sh ImportExcel 7.8.10 01-zip
#   ./build-zip.sh --offline ImportExcel 7.8.10 01-zip
#
# Estructura del ZIP (handler.ps1 y Modules/ en la raíz, sin carpeta extra):
#   handler.ps1
#   Modules/<Modulo>/<Version>/<Modulo>.psd1
#
# Origen del módulo:
#   - Si existe <carpeta>/Modules/<Modulo>, se usa esa copia local y debe contener
#     Modules/<Modulo>/<Version>/<Modulo>.psd1 (la versión pedida).
#     Créela en una máquina con Internet:
#       Save-Module <Modulo> -RequiredVersion <Version> -Path <carpeta>/Modules
#   - Si no existe y no se usa --offline, se descarga de PowerShell Gallery.
#   - Las demás carpetas de <carpeta>/Modules (dependencias) también se incluyen.
#
# Salida en dist/:
#   <carpeta>-<Modulo>-<Version>.zip
#   <carpeta>-<Modulo>-<Version>.zip.sha256    (verificable con: sha256sum -c)
#   <carpeta>-<Modulo>-<Version>.manifest.txt  (módulos incluidos y sus versiones)
set -euo pipefail

OFFLINE=0
ARGS=()
for arg in "$@"; do
    if [[ "$arg" == "--offline" ]]; then OFFLINE=1; else ARGS+=("$arg"); fi
done

if [[ ${#ARGS[@]} -ne 3 ]]; then
    echo "Uso: $0 [--offline] <Modulo> <Version> <carpeta-del-handler>" >&2
    exit 1
fi

MODULE="${ARGS[0]}"
VERSION="${ARGS[1]}"
[[ -d "${ARGS[2]}" ]] || { echo "ERROR: no existe la carpeta ${ARGS[2]}" >&2; exit 1; }
HANDLER_DIR="$(cd "${ARGS[2]}" && pwd)"
OUT_DIR="$(cd "$(dirname "$0")" && pwd)/dist"
NAME="$(basename "$HANDLER_DIR")-$MODULE-$VERSION"
OUT="$OUT_DIR/$NAME.zip"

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
    if [[ ! -f "$STAGE/Modules/$MODULE/$VERSION/$MODULE.psd1" ]]; then
        echo "ERROR: la copia local no tiene Modules/$MODULE/$VERSION/$MODULE.psd1." >&2
        echo "       Versiones encontradas: $(ls "$STAGE/Modules/$MODULE" | tr '\n' ' ')" >&2
        exit 1
    fi
    # Solo la versión pedida: con varias, Import-Module cargaría la más alta
    for dir in "$STAGE/Modules/$MODULE"/*; do
        if [[ "$(basename "$dir")" != "$VERSION" ]]; then
            echo "AVISO: se excluye $MODULE $(basename "$dir") del ZIP (se pidió $VERSION)."
            rm -rf "$dir"
        fi
    done
elif [[ $OFFLINE -eq 1 ]]; then
    echo "ERROR: modo --offline y no existe $HANDLER_DIR/Modules/$MODULE." >&2
    echo "       En una máquina con Internet ejecute:" >&2
    echo "       Save-Module $MODULE -RequiredVersion $VERSION -Path <carpeta>/Modules" >&2
    exit 1
else
    echo ">> Descargando $MODULE $VERSION desde PowerShell Gallery"
    DEST="$STAGE/Modules/$MODULE/$VERSION"
    mkdir -p "$DEST"
    curl -fsSL -o "$STAGE/module.nupkg" "https://www.powershellgallery.com/api/v2/package/$MODULE/$VERSION"
    unzip -q "$STAGE/module.nupkg" -d "$DEST"

    # Avisar de dependencias declaradas (deben agregarse en <carpeta>/Modules)
    { grep -o '<dependency id="[^"]*" version="[^"]*"' "$DEST"/*.nuspec 2>/dev/null || true; } |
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

    if [[ ! -f "$DEST/$MODULE.psd1" ]]; then
        echo "ERROR: el paquete descargado no contiene $MODULE.psd1." >&2
        exit 1
    fi
fi

# ZIP con handler.ps1 y Modules/ en la raíz
rm -f "$OUT"
(cd "$STAGE" && zip -qr -X "$OUT" handler.ps1 Modules)

# Hash con nombre relativo: se verifica en dist/ con  sha256sum -c <archivo>.sha256
(cd "$OUT_DIR" && sha256sum "$NAME.zip" > "$NAME.zip.sha256")

# Manifiesto: un módulo por línea, "<Nombre> <Version>"
{
    echo "# Manifiesto de $NAME.zip"
    echo "# Generado (UTC): $(date -u +%Y-%m-%dT%H:%M:%SZ)"
    echo "# Modulo principal: $MODULE $VERSION"
    for psd1 in "$STAGE"/Modules/*/*/*.psd1; do
        [[ -f "$psd1" ]] || continue
        mod="$(basename "$(dirname "$(dirname "$psd1")")")"
        [[ "$(basename "$psd1" .psd1)" == "$mod" ]] || continue
        echo "$mod $(basename "$(dirname "$psd1")")"
    done | sort -u
} > "$OUT_DIR/$NAME.manifest.txt"

echo ">> ZIP generado: $OUT ($(du -h "$OUT" | cut -f1))"
echo ">> Hash:         $OUT.sha256"
echo ">> Manifiesto:   $OUT_DIR/$NAME.manifest.txt"
grep -v '^#' "$OUT_DIR/$NAME.manifest.txt"
