<#
    Acción vRO : com.tam.excel/generateExcelReport
    Runtime    : PowerShell 7.4 (Aria Orchestrator Polyglot)
    Tipo       : ZIP (handler.ps1 + Modules/ImportExcel)
    Entry      : handler.Handler

    Inputs:
        dataJson      (string)  Obligatorio. Puede ser:
                                  a) Un arreglo de objetos  -> una sola hoja
                                     [ {"Name":"VM01","CPU":4}, {"Name":"VM02","CPU":8} ]
                                  b) Un objeto { "NombreHoja": [ ...filas... ], ... } -> varias hojas
        fileName      (string)  Opcional. Nombre del archivo (.xlsx). Default: Reporte_yyyyMMdd_HHmmss.xlsx
        worksheetName (string)  Opcional. Nombre de la hoja cuando dataJson es un arreglo. Default: Datos
        title         (string)  Opcional. Título que se escribe en la fila 1 de cada hoja.
        tableStyle    (string)  Opcional. Estilo de tabla de Excel (Light1..21, Medium1..28, Dark1..11). Default: Medium2

    Output (Properties):
        fileName   (string) Nombre final del archivo
        base64     (string) Contenido del .xlsx en Base64
        sizeBytes  (number) Tamaño del archivo en bytes
        sheets     (Array/string) Hojas generadas
        rowCount   (number) Total de filas de datos escritas
#>

function Get-InputValue($inputs, [string]$name, $default = $null) {
    $value = $inputs.$name
    if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) {
        return $default
    }
    return $value
}

function ConvertTo-SafeSheetName([string]$name, [int]$index) {
    # Excel: máx. 31 caracteres y sin : \ / ? * [ ]
    $clean = ($name -replace '[:\\/\?\*\[\]]', '_').Trim()
    if ([string]::IsNullOrWhiteSpace($clean)) { $clean = "Hoja$index" }
    if ($clean.Length -gt 31) { $clean = $clean.Substring(0, 31) }
    return $clean
}

function ConvertTo-SafeTableName([string]$name) {
    # Nombre de tabla: sin espacios ni caracteres especiales, no puede iniciar con número
    $clean = $name -replace '[^A-Za-z0-9_]', '_'
    if ($clean -notmatch '^[A-Za-z_]') { $clean = "T_$clean" }
    return $clean
}

function ConvertTo-Rows($rows) {
    # Normaliza cualquier entrada (PSCustomObject, hashtable, valores simples) a PSCustomObject
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($row in @($rows)) {
        if ($null -eq $row) { continue }
        if ($row -is [System.Collections.IDictionary]) {
            $obj = [ordered]@{}
            foreach ($key in $row.Keys) {
                $value = $row[$key]
                # Objetos/arreglos anidados se escriben como JSON en la celda
                if ($value -is [System.Collections.IDictionary] -or
                    ($value -is [System.Collections.IEnumerable] -and $value -isnot [string])) {
                    $value = ConvertTo-Json -InputObject $value -Depth 10 -Compress
                }
                $obj[[string]$key] = $value
            }
            $result.Add([PSCustomObject]$obj)
        }
        elseif ($row -is [string] -or $row.GetType().IsPrimitive) {
            $result.Add([PSCustomObject]@{ Valor = $row })
        }
        else {
            $result.Add($row)
        }
    }
    return , $result.ToArray()
}

function Set-ManualColumnWidth($worksheet) {
    # En Linux (contenedor de vRO) EPPlus no puede usar AutoFit sin libgdiplus.
    # Se calcula un ancho aproximado según el texto más largo de cada columna.
    if ($null -eq $worksheet.Dimension) { return }
    $startRow = $worksheet.Dimension.Start.Row
    $endRow = $worksheet.Dimension.End.Row
    $endCol = $worksheet.Dimension.End.Column
    $maxRowsToScan = [Math]::Min($endRow, $startRow + 500)

    for ($col = 1; $col -le $endCol; $col++) {
        $maxLength = 8
        for ($r = $startRow; $r -le $maxRowsToScan; $r++) {
            $text = [string]$worksheet.Cells[$r, $col].Text
            if ($worksheet.Cells[$r, $col].Merge) { continue }
            if ($text.Length -gt $maxLength) { $maxLength = $text.Length }
        }
        $worksheet.Column($col).Width = [Math]::Min($maxLength + 3, 80)
    }
}

function Handler($context, $inputs) {
    $ErrorActionPreference = 'Stop'
    $path = $null

    try {
        # --- Cargar ImportExcel incluido en el ZIP de la acción ---
        $manifest = Get-ChildItem -Path $PSScriptRoot -Filter 'ImportExcel.psd1' -Recurse |
            Select-Object -First 1
        if (-not $manifest) {
            throw "No se encontró el módulo ImportExcel dentro del paquete de la acción (Modules/ImportExcel)."
        }
        Import-Module $manifest.FullName -ErrorAction Stop -WarningAction SilentlyContinue

        # --- Inputs ---
        $dataJson = [string](Get-InputValue $inputs 'dataJson')
        if ([string]::IsNullOrWhiteSpace($dataJson)) {
            throw "El input 'dataJson' es obligatorio."
        }

        $fileName = [string](Get-InputValue $inputs 'fileName' ("Reporte_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + ".xlsx"))
        $fileName = ($fileName.Trim() -replace '[\\/:\*\?"<>\|]', '_')
        if ($fileName -notmatch '\.xlsx$') { $fileName = "$fileName.xlsx" }

        $defaultSheet = [string](Get-InputValue $inputs 'worksheetName' 'Datos')
        $title = [string](Get-InputValue $inputs 'title' '')
        $tableStyle = [string](Get-InputValue $inputs 'tableStyle' 'Medium2')

        # --- Parsear JSON ---
        try {
            $parsed = ConvertFrom-Json -InputObject $dataJson -AsHashtable -Depth 20 -NoEnumerate
        }
        catch {
            throw "El input 'dataJson' no es un JSON válido: $($_.Exception.Message)"
        }

        # Mapa ordenado NombreHoja -> filas
        $sheetsData = [ordered]@{}
        if ($parsed -is [System.Collections.IDictionary]) {
            foreach ($key in $parsed.Keys) {
                $sheetsData[[string]$key] = $parsed[$key]
            }
        }
        else {
            $sheetsData[$defaultSheet] = $parsed
        }

        if ($sheetsData.Count -eq 0) {
            throw "El input 'dataJson' no contiene datos."
        }

        # --- Generar Excel en un archivo temporal ---
        $path = Join-Path ([System.IO.Path]::GetTempPath()) ("vro_excel_" + [guid]::NewGuid().ToString('N') + ".xlsx")
        $sheetNames = New-Object System.Collections.Generic.List[string]
        $totalRows = 0
        $index = 0

        foreach ($sheet in $sheetsData.Keys) {
            $index++
            $sheetName = ConvertTo-SafeSheetName $sheet $index
            $rows = ConvertTo-Rows $sheetsData[$sheet]

            if ($rows.Count -eq 0) {
                $rows = @([PSCustomObject]@{ Mensaje = 'Sin datos' })
            }

            $exportParams = @{
                Path          = $path
                WorksheetName = $sheetName
                TableName     = ConvertTo-SafeTableName "Tabla_$sheetName"
                TableStyle    = $tableStyle
                AutoSize      = $true
                FreezeTopRow  = $true
                BoldTopRow    = $true
                PassThru      = $true
                ErrorAction   = 'Stop'
                WarningAction = 'SilentlyContinue'
            }

            if (-not [string]::IsNullOrWhiteSpace($title)) {
                $exportParams['Title'] = $title
                $exportParams['TitleBold'] = $true
                $exportParams['TitleSize'] = 14
                $exportParams.Remove('FreezeTopRow')
                $exportParams['FreezePane'] = @(3, 1)
            }

            $package = $rows | Export-Excel @exportParams
            try {
                if ($env:NoAutoSize) {
                    Set-ManualColumnWidth $package.Workbook.Worksheets[$sheetName]
                }
            }
            finally {
                Close-ExcelPackage $package
            }

            $sheetNames.Add($sheetName)
            $totalRows += $rows.Count
        }

        # --- Convertir a Base64 ---
        $bytes = [System.IO.File]::ReadAllBytes($path)

        Write-Host "Excel generado: $fileName ($($bytes.Length) bytes, hojas: $($sheetNames -join ', '), filas: $totalRows)"

        return @{
            fileName  = $fileName
            base64    = [Convert]::ToBase64String($bytes)
            sizeBytes = $bytes.Length
            sheets    = $sheetNames.ToArray()
            rowCount  = $totalRows
        }
    }
    catch {
        throw "Error generando Excel: $($_.Exception.Message)"
    }
    finally {
        if ($path -and (Test-Path $path)) {
            Remove-Item $path -Force -ErrorAction SilentlyContinue
        }
    }
}
