<#
    Acción vRO : com.tam/generateExcelReport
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

function New-NameSet {
    # Conjunto de nombres sin distinguir mayúsculas (Excel compara hojas y tablas así)
    return New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
}

function Get-UniqueName([string]$base, [int]$maxLength, $usedNames) {
    # Devuelve $base o $base_2, $base_3... sin repetir y sin superar $maxLength
    if ($base.Length -gt $maxLength) { $base = $base.Substring(0, $maxLength) }
    $candidate = $base
    $n = 1
    while ($usedNames.Contains($candidate)) {
        $n++
        $suffix = "_$n"
        $prefix = $base
        if ($prefix.Length + $suffix.Length -gt $maxLength) {
            $prefix = $prefix.Substring(0, $maxLength - $suffix.Length)
        }
        $candidate = "$prefix$suffix"
    }
    [void]$usedNames.Add($candidate)
    return $candidate
}

function ConvertTo-SafeSheetName([string]$name, [int]$index, $usedNames) {
    # Excel: máx. 31 caracteres, sin : \ / ? * [ ] y únicos sin distinguir mayúsculas
    $clean = ($name -replace '[:\\/\?\*\[\]]', '_').Trim().Trim("'")
    if ([string]::IsNullOrWhiteSpace($clean)) { $clean = "Hoja$index" }
    if ($clean.Length -gt 31) { $clean = $clean.Substring(0, 31).Trim() }
    return Get-UniqueName $clean 31 $usedNames
}

function ConvertTo-SafeTableName([string]$name, $usedNames) {
    # Nombre de tabla: sin espacios ni caracteres especiales, no puede iniciar con número
    # y debe ser único en el libro ("A B" y "A_B" generan el mismo nombre limpio)
    $clean = $name -replace '[^A-Za-z0-9_]', '_'
    if ($clean -notmatch '^[A-Za-z_]') { $clean = "T_$clean" }
    return Get-UniqueName $clean 250 $usedNames
}

function ConvertTo-Rows($rows) {
    # Normaliza cualquier entrada (PSCustomObject, hashtable, valores simples) a PSCustomObject
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($row in @($rows)) {
        if ($null -eq $row) { continue }
        if ($row -is [System.Collections.IDictionary]) {
            $obj = [ordered]@{}
            $usedColumns = New-NameSet
            foreach ($key in $row.Keys) {
                $value = $row[$key]
                # Objetos/arreglos anidados se escriben como JSON en la celda
                if ($value -is [System.Collections.IDictionary] -or
                    ($value -is [System.Collections.IEnumerable] -and $value -isnot [string])) {
                    $value = ConvertTo-Json -InputObject $value -Depth 10 -Compress
                }
                # Claves que solo difieren en mayúsculas ("Name"/"name") no se sobrescriben
                $columnName = Get-UniqueName ([string]$key) 255 $usedColumns
                $obj[$columnName] = $value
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

function Restore-LiteralText($worksheet, $rows, [int]$headerRow) {
    # Export-Excel convierte cualquier texto que empieza con '=' en fórmula
    # (Public/Export-Excel.ps1: elseif ($v[0] -eq '=') { ...Formula = ... }).
    # Aquí se reescriben esas celdas como texto literal antes de guardar el paquete.
    if ($null -eq $worksheet.Dimension) { return 0 }

    $columns = @{}
    for ($col = 1; $col -le $worksheet.Dimension.End.Column; $col++) {
        $header = [string]$worksheet.Cells[$headerRow, $col].Value
        if ($header -and -not $columns.ContainsKey($header)) { $columns[$header] = $col }
    }

    $fixed = 0
    for ($i = 0; $i -lt $rows.Count; $i++) {
        foreach ($property in $rows[$i].PSObject.Properties) {
            $value = $property.Value
            if ($value -isnot [string] -or -not $value.StartsWith('=')) { continue }
            if (-not $columns.ContainsKey($property.Name)) { continue }

            $cell = $worksheet.Cells[$headerRow + 1 + $i, $columns[$property.Name]]
            $cell.Formula = ''
            $cell.Value = $value
            if (-not [string]::IsNullOrEmpty($cell.Formula)) {
                throw "No se pudo escribir como texto el valor '$value' (fila $($i + 1), columna '$($property.Name)')."
            }
            $fixed++
        }
    }
    return $fixed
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

        # Lista ordenada de hojas (Name/Rows). No se usa [ordered]@{} porque no distingue
        # mayúsculas: las claves "VMs" y "vms" se sobrescribirían y se perderían datos.
        $sheetsData = New-Object System.Collections.Generic.List[object]
        if ($parsed -is [System.Collections.IDictionary]) {
            foreach ($key in $parsed.Keys) {
                $sheetsData.Add([PSCustomObject]@{ Name = [string]$key; Rows = $parsed[$key] })
            }
        }
        else {
            $sheetsData.Add([PSCustomObject]@{ Name = $defaultSheet; Rows = $parsed })
        }

        if ($sheetsData.Count -eq 0) {
            throw "El input 'dataJson' no contiene datos."
        }

        # --- Generar Excel en un archivo temporal ---
        $path = Join-Path ([System.IO.Path]::GetTempPath()) ("vro_excel_" + [guid]::NewGuid().ToString('N') + ".xlsx")
        $sheetNames = New-Object System.Collections.Generic.List[string]
        $usedSheetNames = New-NameSet
        $usedTableNames = New-NameSet
        $totalRows = 0
        $index = 0

        foreach ($sheet in $sheetsData) {
            $index++
            $sheetName = ConvertTo-SafeSheetName $sheet.Name $index $usedSheetNames
            $rows = ConvertTo-Rows $sheet.Rows
            $dataRowCount = $rows.Count

            if ($dataRowCount -eq 0) {
                # La hoja muestra "Sin datos" pero no suma filas a rowCount
                $rows = @([PSCustomObject]@{ Mensaje = 'Sin datos' })
            }

            $exportParams = @{
                Path          = $path
                WorksheetName = $sheetName
                TableName          = ConvertTo-SafeTableName "Tabla_$sheetName" $usedTableNames
                TableStyle         = $tableStyle
                # Los textos ("00123") no se convierten a número; los números del JSON
                # llegan como tipos numéricos y Export-Excel los escribe como número.
                NoNumberConversion = '*'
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

            $headerRow = 1
            if (-not [string]::IsNullOrWhiteSpace($title)) { $headerRow = 2 }

            $package = $rows | Export-Excel @exportParams
            try {
                $worksheet = $package.Workbook.Worksheets[$sheetName]
                $literalCount = Restore-LiteralText $worksheet $rows $headerRow
                if ($literalCount -gt 0) {
                    Write-Host "Hoja '$sheetName': $literalCount valores que empiezan con '=' se escribieron como texto."
                }
                if ($env:NoAutoSize) {
                    Set-ManualColumnWidth $worksheet
                }
            }
            finally {
                Close-ExcelPackage $package
            }

            $sheetNames.Add($sheetName)
            $totalRows += $dataRowCount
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
