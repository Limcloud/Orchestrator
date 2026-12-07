<#
    Acción de diagnóstico: muestra qué ve una acción PowerShell dentro de vRO.
    Úsela antes de integrar un módulo para saber versión, sistema operativo y módulos disponibles.
    Entry handler : handler.Handler   (como ZIP; si se pega como script inline: VALIDAR EN LAB)
    Inputs        : ninguno
    Return type   : string (JSON)
#>
function Handler($context, $inputs) {
    $ErrorActionPreference = 'Stop'

    $modules = Get-Module -ListAvailable |
        Sort-Object Name, Version -Unique |
        ForEach-Object { "$($_.Name) $($_.Version)" }

    $result = [ordered]@{
        powershellVersion = $PSVersionTable.PSVersion.ToString()
        powershellEdition = $PSVersionTable.PSEdition
        sistemaOperativo  = [System.Runtime.InteropServices.RuntimeInformation]::OSDescription
        esLinux           = [bool]$IsLinux
        psModulePath      = @($env:PSModulePath -split [IO.Path]::PathSeparator)
        modulosDisponibles = @($modules)
    }

    # El log de la ejecución muestra lo mismo que se devuelve
    $json = $result | ConvertTo-Json -Depth 3
    Write-Host $json
    return $json
}
