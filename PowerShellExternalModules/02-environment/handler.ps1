<#
    Acción de ejemplo: usar un módulo externo de PowerShell (ImportExcel) en vRO.
    Entry handler : handler.Handler
    Input         : dataJson (string) arreglo JSON de objetos, ej. [{"Nombre":"VM01","CPU":4}]
    Return type   : string (archivo .xlsx en Base64)
    Variante      : el módulo lo instala un Environment de vRO (ver README).
#>
function Handler($context, $inputs) {
    $ErrorActionPreference = 'Stop'

    # 1. Cargar el módulo: el Environment ya lo instaló, se carga por nombre
    Import-Module ImportExcel

    # 2. Leer inputs
    if ([string]::IsNullOrWhiteSpace($inputs.dataJson)) {
        throw "El input 'dataJson' es obligatorio."
    }
    $rows = @($inputs.dataJson | ConvertFrom-Json)
    if ($rows.Count -eq 0) {
        throw "El input 'dataJson' no contiene filas."
    }

    # 3. Usar el módulo: generar el Excel en un archivo temporal
    $path = Join-Path ([IO.Path]::GetTempPath()) ("reporte_" + [guid]::NewGuid().ToString('N') + ".xlsx")
    try {
        $rows | Export-Excel -Path $path -WorksheetName 'Datos' -AutoFilter -BoldTopRow -FreezeTopRow

        # 4. Devolver el resultado: vRO recibe el archivo como texto Base64
        $bytes = [IO.File]::ReadAllBytes($path)
        Write-Host "Excel generado: $($bytes.Length) bytes, $($rows.Count) filas."
        return [Convert]::ToBase64String($bytes)
    }
    finally {
        Remove-Item $path -Force -ErrorAction SilentlyContinue
    }
}
